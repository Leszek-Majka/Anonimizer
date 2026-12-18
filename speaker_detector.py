"""Wykrywanie uczestników spotkania w transkrypcie Microsoft Teams.

Transkrypt Teams ma powtarzalną strukturę: wiersz z nazwą mówcy
i znacznikiem czasu (``Nowak Marek 0:03``), po którym następuje treść
wypowiedzi. Komunikaty systemowe mają postać
``Nowak Marek rozpoczęto transkrypcję`` / ``... zatrzymano transkrypcję``.

Moduł nie modyfikuje dokumentu – jedynie analizuje jego tekst.
"""

from __future__ import annotations

import re
from collections import Counter, OrderedDict
from dataclasses import dataclass, field

from name_forms import (
    PARTICLES,
    NameDictionary,
    is_initial,
    load_dictionary,
    looks_like_surname,
    surname_initials,
    surname_lemma,
)
from ooxml import ParagraphText, iter_paragraphs

ROLE_SPEAKER = "speaker"
ROLE_MENTIONED = "mentioned"

TIMESTAMP_PATTERN = r"\d{1,2}:\d{2}(?::\d{2})?"
SPEAKER_LINE_RE = re.compile(
    rf"^[ \t\u00A0]*(?P<name>\S.*?)[ \t\u00A0]+(?P<ts>{TIMESTAMP_PATTERN})[ \t\u00A0]*$"
)
SYSTEM_MESSAGE_RE = re.compile(
    r"^[ \t\u00A0]*(?P<name>\S.*?)[ \t\u00A0]+(?P<msg>"
    r"(?:rozpocz\w*|zatrzyma\w*|zakończy\w*|uruchomi\w*|wstrzyma\w*|wznowi\w*|"
    r"started|stopped|ended|paused|resumed)"
    r"[ \t\u00A0]+(?:\w+[ \t\u00A0]+)?(?:transkrypcj\w*|transcription|nagrywani\w*|recording)\b.*)$",
    re.IGNORECASE,
)
_SUFFIX_RE = re.compile(r"[ \t\u00A0]*(\([^()]{1,60}\))[ \t\u00A0]*$")
_TOKEN_RE = re.compile(
    r"^(?:[^\W\d_](?:[^\W\d_]|['’.\-](?=[^\W\d_]))*\.?|[^\W\d_]\.(?:-[^\W\d_]\.)*)$"
)

ORDER_FIRST_NAME_FIRST = "imie_nazwisko"
ORDER_SURNAME_FIRST = "nazwisko_imie"


@dataclass
class ParsedLabel:
    """Wynik analizy samej nazwy uczestnika."""

    original: str
    tokens: list[str]
    suffix: str = ""
    comma_split: int | None = None  # liczba tokenów przed przecinkiem ("Nowak, Marek")


@dataclass
class Participant:
    """Uczestnik spotkania wykryty w transkrypcie."""

    original: str
    tokens: list[str]
    first_tokens: list[str]
    surname_tokens: list[str]
    display: str
    count: int = 0
    system_mentions: int = 0
    needs_review: bool = False
    reasons: list[str] = field(default_factory=list)
    include: bool = True
    suffix: str = ""
    gender: str | None = None
    role: str = ROLE_SPEAKER
    # Formy nazwiska zaobserwowane w treści (forma -> przypadek), uzupełniają odmianę
    observed_forms: dict = field(default_factory=dict)
    guest_suffix: str = ""
    # Słowo stojące w treści przed nazwiskiem, które może być imieniem spoza słownika
    # (np. „Bożydara” w „Bożydara Kamińskiego”); pozostaje w tekście bez zmian.
    first_hint: str = ""

    @property
    def detected_first_name(self) -> str:
        return " ".join(self.first_tokens)

    def display_for(self, keep_initial: bool) -> str:
        """Domyślna nazwa po anonimizacji: ``Marek N.`` albo ``Marek``."""
        parts = []
        if self.first_tokens:
            parts.append(" ".join(self.first_tokens))
        initials = surname_initials(self.surname_tokens)
        if (keep_initial or not self.first_tokens) and initials:
            parts.append(initials)
        if self.guest_suffix:
            parts.append(self.guest_suffix)
        return " ".join(parts)

    def display_first_tokens(self) -> list[str]:
        """Człony imienia w nazwie po anonimizacji (bez inicjałów i dopisku w nawiasie)."""
        text = re.sub(r"\s*\([^()]*\)\s*$", "", self.display).strip()
        return [t for t in text.split() if not is_initial(t)]

    def resolved_tokens(self) -> tuple[list[str], list[str]]:
        """Zwraca (imiona, nazwiska) z uwzględnieniem ręcznej poprawki imienia."""
        display_tokens = self.display_first_tokens()
        if display_tokens and all(t in self.tokens for t in display_tokens):
            surnames = [t for t in self.tokens if t not in display_tokens and not is_initial(t)]
            return display_tokens, surnames
        if display_tokens and self.first_hint and not self.first_tokens:
            # Użytkownik wpisał imię osoby, której imienia nie było w słowniku
            return display_tokens, [t for t in self.surname_tokens if not is_initial(t)]
        return list(self.first_tokens), [t for t in self.surname_tokens if not is_initial(t)]


@dataclass
class SpeakerTurn:
    """Pojedyncza wypowiedź – nazwa mówcy i znacznik czasu."""

    name: str
    timestamp: str


@dataclass
class DetectionResult:
    participants: list[Participant]
    turns: list[SpeakerTurn]
    system_messages: int
    order: str
    warnings: list[str]
    mentioned: list[Participant] = field(default_factory=list)

    def participant_by_original(self) -> dict[str, Participant]:
        return {p.original: p for p in self.participants}

    @property
    def all_persons(self) -> list[Participant]:
        return self.participants + self.mentioned


def normalize_spaces(text: str) -> str:
    return re.sub(r"[ \t\u00A0]+", " ", text).strip()


def parse_label(name: str, dictionary: NameDictionary | None = None) -> ParsedLabel | None:
    """Sprawdza, czy tekst wygląda na nazwę osoby i dzieli go na tokeny."""
    dictionary = dictionary or load_dictionary()
    original = normalize_spaces(name)
    if not original or len(original) > 80:
        return None
    rest, suffix = original, ""
    match = _SUFFIX_RE.search(rest)
    if match:
        suffix = match.group(1)
        rest = rest[: match.start()].strip()
    comma_split = None
    if rest.count(",") == 1:
        before, after = (part.strip() for part in rest.split(","))
        if not before or not after:
            return None
        comma_split = len(before.split())
        rest = f"{before} {after}"
    elif "," in rest:
        return None
    tokens = rest.split()
    if not 1 <= len(tokens) <= 5:
        return None
    for index, token in enumerate(tokens):
        if token.lower() in PARTICLES and 0 < index < len(tokens) - 1:
            continue
        if not _TOKEN_RE.match(token) or not token[0].isupper():
            return None
    if any(t.lower() in dictionary.non_name_words for t in tokens):
        return None
    return ParsedLabel(original=original, tokens=tokens, suffix=suffix, comma_split=comma_split)


def _split_tokens(
    label: ParsedLabel, dictionary: NameDictionary, order: str | None
) -> tuple[list[str], list[str], list[str], str | None]:
    """Dzieli tokeny na imiona i nazwiska.

    Zwraca (imiona, nazwiska, powody_weryfikacji, wykryta_kolejność).
    Kolejność jest zwracana tylko dla przypadków jednoznacznych.
    """
    tokens = label.tokens
    reasons: list[str] = []
    n = len(tokens)
    is_name = [dictionary.is_first_name(t) and t.lower() not in PARTICLES for t in tokens]

    if label.comma_split:
        before, after = tokens[: label.comma_split], tokens[label.comma_split :]
        if any(is_name[: label.comma_split]) and not any(is_name[label.comma_split :]):
            return before, after, reasons, ORDER_FIRST_NAME_FIRST
        if not any(is_name[label.comma_split :]):
            reasons.append("imię nie występuje w słowniku")
        return after, before, reasons, ORDER_SURNAME_FIRST

    if n == 1:
        if not is_name[0]:
            reasons.append("nie rozpoznano imienia w słowniku – może to być nazwisko")
        return tokens, [], reasons, None

    leading = 0
    while leading < n and is_name[leading]:
        leading += 1
    trailing = 0
    while trailing < n and is_name[n - 1 - trailing]:
        trailing += 1

    if leading == n:
        reasons.append("wszystkie człony występują w słowniku imion – sprawdź, który jest nazwiskiem")
        if order == ORDER_SURNAME_FIRST:
            return tokens[1:], tokens[:1], reasons, None
        return tokens[:1], tokens[1:], reasons, None
    if leading and not trailing:
        return tokens[:leading], tokens[leading:], reasons, ORDER_FIRST_NAME_FIRST
    if trailing and not leading:
        return tokens[n - trailing :], tokens[: n - trailing], reasons, ORDER_SURNAME_FIRST
    if leading and trailing:
        reasons.append("imiona na początku i na końcu nazwy – kolejność niejednoznaczna")
        if order == ORDER_SURNAME_FIRST:
            return tokens[n - trailing :], tokens[: n - trailing], reasons, None
        return tokens[:leading], tokens[leading:], reasons, None

    # Żaden człon nie występuje w słowniku – heurystyka końcówek nazwisk
    reasons.append("imię nie występuje w słowniku")
    first_like = looks_like_surname(tokens[0])
    last_like = looks_like_surname(tokens[-1])
    if first_like and not last_like:
        return tokens[-1:], tokens[:-1], reasons, None
    if last_like and not first_like:
        return tokens[:1], tokens[1:], reasons, None
    if order == ORDER_SURNAME_FIRST:
        return tokens[-1:], tokens[:-1], reasons, None
    return tokens[:1], tokens[1:], reasons, None


def iter_lines(root):
    """Zwraca kolejne wiersze tekstu dokumentu (akapity podzielone na ``w:br``)."""
    for paragraph in iter_paragraphs(root):
        text = ParagraphText(paragraph).text
        if not text:
            continue
        for line in text.split("\n"):
            yield line


def match_speaker_line(line: str, dictionary: NameDictionary | None = None):
    """Zwraca (ParsedLabel, znacznik_czasu) dla wiersza z nazwą mówcy lub ``None``."""
    match = SPEAKER_LINE_RE.match(line)
    if not match:
        return None
    label = parse_label(match.group("name"), dictionary)
    if label is None:
        return None
    return label, match.group("ts")


def match_system_message(line: str, dictionary: NameDictionary | None = None):
    match = SYSTEM_MESSAGE_RE.match(line)
    if not match:
        return None
    label = parse_label(match.group("name"), dictionary)
    if label is None:
        return None
    return label, match.group("msg")


def extract_turns(root, dictionary: NameDictionary | None = None) -> tuple[list[SpeakerTurn], list[ParsedLabel]]:
    """Wyodrębnia wypowiedzi oraz uczestników wymienionych w komunikatach systemowych."""
    dictionary = dictionary or load_dictionary()
    turns: list[SpeakerTurn] = []
    system_labels: list[ParsedLabel] = []
    for line in iter_lines(root):
        speaker = match_speaker_line(line, dictionary)
        if speaker:
            label, timestamp = speaker
            turns.append(SpeakerTurn(label.original, timestamp))
            continue
        system = match_system_message(line, dictionary)
        if system:
            system_labels.append(system[0])
    return turns, system_labels


def detect_participants(
    root,
    dictionary: NameDictionary | None = None,
    keep_initial: bool = True,
    extra_roots=(),
) -> DetectionResult:
    """Wykrywa uczestników (mówców) oraz inne osoby wymienione w treści.

    ``root`` – główna część dokumentu, ``extra_roots`` – nagłówki, stopki, przypisy.
    ``keep_initial`` – czy nazwa po anonimizacji zawiera pierwszą literę nazwiska.
    """
    dictionary = dictionary or load_dictionary()
    turns, system_labels = extract_turns(root, dictionary)

    labels: "OrderedDict[str, ParsedLabel]" = OrderedDict()
    counts: Counter = Counter()
    system_counts: Counter = Counter()
    for turn in turns:
        if turn.name not in labels:
            labels[turn.name] = parse_label(turn.name, dictionary)
        counts[turn.name] += 1
    for label in system_labels:
        labels.setdefault(label.original, label)
        system_counts[label.original] += 1

    # Ustal dominującą konwencję zapisu (Imię Nazwisko / Nazwisko Imię)
    votes: Counter = Counter()
    for label in labels.values():
        _, _, _, detected_order = _split_tokens(label, dictionary, None)
        if detected_order:
            votes[detected_order] += 1
    if votes[ORDER_SURNAME_FIRST] > votes[ORDER_FIRST_NAME_FIRST]:
        order = ORDER_SURNAME_FIRST
    else:
        order = ORDER_FIRST_NAME_FIRST

    participants: list[Participant] = []
    for original, label in labels.items():
        first, surnames, reasons, _ = _split_tokens(label, dictionary, order)
        count = counts[original]
        if count == 0:
            reasons = reasons + ["występuje tylko w komunikatach systemowych"]
        gender = dictionary.gender(first[0]) if first else None
        suffix = label.suffix
        if suffix and dictionary.is_guest_marker(suffix):
            display_suffix = suffix
        else:
            display_suffix = ""
            if suffix:
                reasons = reasons + [f"dopisek {suffix} zostanie usunięty"]
        participant = Participant(
            original=original,
            tokens=label.tokens,
            first_tokens=first,
            surname_tokens=surnames,
            display="",
            count=count,
            system_mentions=system_counts[original],
            needs_review=bool(reasons),
            reasons=reasons,
            suffix=suffix,
            gender=gender,
            guest_suffix=display_suffix,
        )
        participant.display = participant.display_for(keep_initial)
        participants.append(participant)

    lines = list(iter_lines(root))
    for extra in extra_roots:
        lines.extend(iter_lines(extra))
    mentioned = detect_mentioned_persons(lines, participants, dictionary, keep_initial)

    warnings = duplicate_name_warnings(participants + mentioned)
    return DetectionResult(
        participants=participants,
        turns=turns,
        system_messages=sum(system_counts.values()),
        order=order,
        warnings=warnings,
        mentioned=mentioned,
    )


# ---------------------------------------------------------------------------
# Inne osoby wymienione w treści (spoza listy mówców)
# ---------------------------------------------------------------------------

# zwrot grzecznościowy -> (płeć, przypadek nazwiska)
HONORIFICS = {
    "pan": ("m", "nom"), "pana": ("m", "gen"), "panu": ("m", "dat"), "panem": ("m", "ins"),
    "panie": ("m", "loc"), "pani": ("f", None), "panią": ("f", "ins"),
    "mr": ("m", None), "mrs": ("f", None), "ms": ("f", None), "dr": (None, None),
    "doktor": ("m", "nom"), "doktora": ("m", "gen"), "doktorem": ("m", "ins"),
    "prezes": (None, None), "prezesa": ("m", "gen"), "prezesem": ("m", "ins"),
    "dyrektor": (None, None), "dyrektora": ("m", "gen"), "dyrektorem": ("m", "ins"),
    "kierownik": (None, None), "kierownika": ("m", "gen"), "minister": (None, None),
}
_WORD_RE = re.compile(r"[^\W\d_]+(?:-[^\W\d_]+)*")
_GAP_RE = re.compile(r"^[ \u00A0]+$")
_GAP_AFTER_TITLE_RE = re.compile(r"^\.?[ \u00A0]+$")
# Wyraźna forma nazwiska przymiotnikowego (-ski/-cki/-dzki we wszystkich przypadkach)
_ADJ_SURNAME_RE = re.compile(r"(?:sk|ck|dzk)(?:i|a|iego|iemu|im|ą|iej)$")
_FEMININE_ADJ_RE = re.compile(r"(?:sk|ck|dzk)(?:a|ą|iej)$")


def _capitalized(word: str) -> bool:
    return word[:1].isupper() and len(word) > 1 and not word.isupper()


@dataclass
class _Mention:
    first: tuple
    surname: str
    gender: str | None
    count: int = 0
    honorific: bool = False
    common_word: bool = False
    forms: dict = field(default_factory=dict)
    order: int = 0
    first_hint: str = ""


def detect_mentioned_persons(
    lines: list[str],
    participants: list[Participant],
    dictionary: NameDictionary,
    keep_initial: bool = True,
) -> list[Participant]:
    """Wyszukuje w treści osoby spoza listy mówców.

    Rozpoznawane wzorce:
    * ``Imię Nazwisko`` (także odmienione: „z Janem Zielińskim”),
    * zwrot grzecznościowy + nazwisko („pani Brzozowska”, „pana Kowalskiego”).
    """
    from name_forms import first_name_all_forms, surname_forms  # lokalnie, by uniknąć cykli

    participant_first_forms: set[str] = set()
    participant_surname_forms: set[str] = set()
    participant_pairs: set[tuple] = set()
    for participant in participants:
        first, surnames = participant.resolved_tokens()
        for token in first:
            participant_first_forms |= first_name_all_forms(token, participant.gender)
        for token in surnames:
            participant_surname_forms |= set(surname_forms(token, participant.gender))
        participant_pairs.add((tuple(first), tuple(surnames)))

    blocked = dictionary.non_name_words | dictionary.non_surname_words | dictionary.organization_markers_lower
    mentions: "OrderedDict[tuple, _Mention]" = OrderedDict()

    def register(first: tuple, word: str, gender: str | None, case: str | None, honorific: bool,
                 first_hint: str = "") -> None:
        lemma, form_case = surname_lemma(word, gender, case)
        if first and (first, (lemma,)) in participant_pairs:
            return
        key = (first, lemma)
        mention = mentions.get(key)
        if mention is None:
            mention = _Mention(first=first, surname=lemma, gender=gender, order=len(mentions))
            mentions[key] = mention
        mention.count += 1
        mention.honorific |= honorific
        mention.common_word |= lemma.lower() in dictionary.common_words or word.lower() in dictionary.common_words
        mention.forms.setdefault(word, form_case)
        if first_hint and not mention.first_hint:
            mention.first_hint = first_hint

    def usable_surname(word: str) -> bool:
        if not _capitalized(word) or word.lower() in blocked:
            return False
        if word in participant_first_forms or dictionary.first_name_lemma(word) or dictionary.is_first_name(word):
            return False
        return True

    for line in lines:
        if match_speaker_line(line, dictionary) or match_system_message(line, dictionary):
            continue
        words = [(m.group(0), m.start(), m.end()) for m in _WORD_RE.finditer(line)]
        i = 0
        while i < len(words):
            word = words[i][0]
            lemma = dictionary.first_name_lemma(word) if _capitalized(word) else None
            if lemma:
                firsts = [lemma]
                j = i + 1
                while (j < len(words) and _GAP_RE.match(line[words[j - 1][2]:words[j][1]])
                       and _capitalized(words[j][0]) and dictionary.first_name_lemma(words[j][0])):
                    firsts.append(dictionary.first_name_lemma(words[j][0]))
                    j += 1
                if (j < len(words) and _GAP_RE.match(line[words[j - 1][2]:words[j][1]])
                        and usable_surname(words[j][0])):
                    first_names = tuple(name for name, _ in firsts)
                    gender = dictionary.gender(first_names[0])
                    own_participant = words[j][0] in participant_surname_forms and all(
                        words[k][0] in participant_first_forms for k in range(i, j))
                    if not own_participant:  # np. „Markowi Nowakowi” to uczestnik, nie inna osoba
                        register(first_names, words[j][0], gender, firsts[-1][1], False)
                    i = j + 1
                    continue
                i = j
                continue
            # Nieznane słowo z wielkiej litery + wyraźne nazwisko przymiotnikowe:
            # prawdopodobnie imię spoza słownika („Bożydara Kamińskiego”)
            if (i + 1 < len(words) and _capitalized(word) and word.isalpha() and len(word) > 2
                    and word.lower() not in blocked and word.lower() not in dictionary.common_words
                    and word.lower() not in HONORIFICS
                    and _GAP_RE.match(line[words[i][2]:words[i + 1][1]])):
                candidate = words[i + 1][0]
                if (_ADJ_SURNAME_RE.search(candidate.lower()) and usable_surname(candidate)
                        and candidate not in participant_surname_forms):
                    gender = "f" if _FEMININE_ADJ_RE.search(candidate.lower()) else "m"
                    register((), candidate, gender, None, False, first_hint=word)
                    i += 2
                    continue
            title = HONORIFICS.get(word.lower())
            if title and i + 1 < len(words) and _GAP_AFTER_TITLE_RE.match(line[words[i][2]:words[i + 1][1]]):
                candidate = words[i + 1][0]
                if usable_surname(candidate) and candidate not in participant_surname_forms:
                    gender, case = title
                    register((), candidate, gender, case, True)
                    i += 2
                    continue
            i += 1

    # Połącz „pani Zielińska” z „Anna Zielińska”, jeśli nazwisko ma tylko jedna osoba z imieniem
    for key in list(mentions):
        first, lemma = key
        if first:
            continue
        owners = [k for k in mentions if k[1] == lemma and k[0]]
        if len(owners) == 1:
            target = mentions[owners[0]]
            source = mentions.pop(key)
            target.count += source.count
            target.honorific = True
            for form, case in source.forms.items():
                target.forms.setdefault(form, case)

    persons: list[Participant] = []
    for mention in sorted(mentions.values(), key=lambda m: m.order):
        reasons: list[str] = []
        confident = looks_like_surname(mention.surname) or mention.count >= 2 or mention.honorific
        if mention.common_word:
            reasons.append(f"„{mention.surname}” może być zwykłym słowem – sprawdź, czy to nazwisko")
        elif not confident:
            reasons.append("nie ma pewności, że to nazwisko – sprawdź kontekst")
        if not mention.first and mention.first_hint:
            reasons.append(f"„{mention.first_hint}” może być imieniem spoza słownika – jeśli tak, wpisz je "
                           "w mianowniku (np. „Bożydar K.”), a zostanie zapamiętane na przyszłość")
        elif not mention.first:
            reasons.append("imię nieznane – zostanie zachowana tylko pierwsza litera nazwiska")
        first_tokens = list(mention.first)
        person = Participant(
            original=" ".join(first_tokens + [mention.surname]),
            tokens=first_tokens + [mention.surname],
            first_tokens=first_tokens,
            surname_tokens=[mention.surname],
            display="",
            count=mention.count,
            needs_review=bool(reasons),
            reasons=reasons,
            include=confident and not mention.common_word,
            gender=mention.gender,
            role=ROLE_MENTIONED,
            observed_forms=dict(mention.forms),
            first_hint=mention.first_hint,
        )
        person.display = person.display_for(keep_initial)
        persons.append(person)
    return persons


def duplicate_name_warnings(participants: list[Participant]) -> list[str]:
    """Ostrzeżenia o uczestnikach, którzy po anonimizacji mają takie samo imię."""
    groups: dict[str, list[str]] = {}
    for participant in participants:
        if not participant.include:
            continue
        key = participant.display.strip().lower()
        if key:
            groups.setdefault(key, []).append(participant.original)
    warnings = []
    for key, originals in groups.items():
        if len(originals) > 1:
            display = next(p.display for p in participants if p.display.strip().lower() == key)
            warnings.append(
                f"Kilku uczestników będzie miało to samo imię „{display}” ({len(originals)} osoby). "
                "Imiona nie zostały zmienione automatycznie – w razie potrzeby popraw je ręcznie."
            )
    return warnings
