"""Anonimizacja transkryptów Microsoft Teams zapisanych w formacie DOCX.

Logika przetwarzania jest całkowicie niezależna od interfejsu graficznego.
Przetwarzanie odbywa się wyłącznie lokalnie. Mapowanie imion i nazwisk
istnieje tylko w pamięci operacyjnej i nigdy nie jest zapisywane na dysk.

Typowy przebieg::

    engine = TranscriptAnonymizer("spotkanie.docx")
    detection = engine.detect()                     # wykrycie uczestników
    plan = engine.analyze(detection.participants, extras)   # wystąpienia niejednoznaczne
    decisions = {occ.key: occ.replacement for occ in plan.pending if ...}
    report = engine.anonymize("wynik.docx", detection.participants, extras, decisions)
"""

from __future__ import annotations

import os
import re
from collections import Counter
from dataclasses import dataclass, field
from pathlib import Path
from typing import Callable, Iterable

from docx_cleaner import (
    CleanStats,
    clean_metadata,
    clean_package_structure,
    clean_text_part,
    remove_comment_parts,
    text_parts,
)
from name_forms import (
    NameDictionary,
    first_name_all_forms,
    inflect_first_names,
    is_initial,
    load_dictionary,
    surname_forms,
    surname_initials,
)
from ooxml import W_INSTR, W_P, DocxError, DocxPackage, ParagraphText, write_bytes_atomic
from speaker_detector import (
    ROLE_MENTIONED,
    ROLE_SPEAKER,
    DetectionResult,
    Participant,
    detect_participants,
    normalize_spaces,
)
from text_export import TranscriptText, transcript_from_package

ProgressCallback = Callable[[float, str], None]

LETTER = r"[^\W\d_]"
B_START = rf"(?<!{LETTER})"
B_END = rf"(?!{LETTER})"
SEP = r"[ \u00A0_]+"

KIND_LABEL = "label"
KIND_FULL = "full"
KIND_SURNAME = "surname"
KIND_EXTRA = "extra"
KIND_OTHER = "other"

_INSTRUMENTAL_PREPOSITIONS = {"z", "ze", "przed", "nad", "pod", "za", "między", "pomiędzy", "wraz"}
_HONORIFIC_WORDS = {"pan", "pani", "panią", "panem", "doktor", "doktorem", "dyrektor", "dyrektorem", "prezesem"}

KIND_DESCRIPTIONS = {
    KIND_LABEL: "oznaczenia uczestników",
    KIND_FULL: "imię i nazwisko uczestnika w treści",
    KIND_SURNAME: "samodzielne nazwisko uczestnika",
    KIND_OTHER: "inne osoby wymienione w treści",
    KIND_EXTRA: "nazwiska dodane ręcznie",
}


@dataclass
class ExtraSurname:
    """Nazwisko dodane ręcznie przez użytkownika do usunięcia."""

    surname: str
    first_name: str = ""


@dataclass
class Candidate:
    start: int
    end: int
    matched: str
    replacement: str
    kind: str
    reason: str | None = None
    suggested: bool = False  # czy w oknie weryfikacji zaznaczyć zamianę domyślnie


@dataclass
class Occurrence:
    """Niejednoznaczne wystąpienie nazwiska przedstawiane użytkownikowi do weryfikacji."""

    key: tuple
    location: str
    context_before: str
    matched: str
    context_after: str
    replacement: str
    reason: str
    suggested: bool = False

    @property
    def context(self) -> str:
        return f"…{self.context_before}[{self.matched}]{self.context_after}…"


@dataclass
class _Rule:
    kind: str
    group: str
    display: str = ""
    keep_captured: bool = True
    first_group: str | None = None
    form_cases: dict = field(default_factory=dict)
    participants: list = field(default_factory=list)
    surname_tokens: list = field(default_factory=list)
    gender: str | None = None
    first_name_forms: set = field(default_factory=set)
    tail: str = ""  # inicjały nazwiska dopisywane po zachowanej formie imienia


def _alternation(forms: Iterable[str]) -> str:
    unique = sorted({f for f in forms if f}, key=lambda f: (-len(f), f))
    return "|".join(re.escape(f) for f in unique)


def _display_without_suffix(display: str) -> str:
    return re.sub(r"\s*\([^()]*\)\s*$", "", display).strip()


class NameReplacer:
    """Wyszukuje imiona i nazwiska uczestników (także odmienione) w tekście."""

    def __init__(
        self,
        participants: Iterable[Participant],
        extras: Iterable[ExtraSurname] = (),
        dictionary: NameDictionary | None = None,
        keep_initial: bool = True,
    ) -> None:
        self.dictionary = dictionary or load_dictionary()
        self.participants = [p for p in participants if p.include]
        self.extras = [e for e in extras if e.surname.strip()]
        self.keep_initial = keep_initial
        self._rules: dict[str, _Rule] = {}
        self._all_surname_forms: set[str] = set()
        self._display_forms: set[str] = set()
        self._other_first_forms: set[str] = set()
        alternatives: list[str] = []
        label_alts: list[str] = []
        full_alts: list[str] = []
        extra_alts: list[str] = []
        surname_alts: list[str] = []
        counter = 0

        def new_group(prefix: str = "r") -> str:
            nonlocal counter
            counter += 1
            return f"{prefix}{counter}"

        standalone: dict[tuple, dict] = {}

        for participant in self.participants:
            first, surnames = participant.resolved_tokens()
            display = participant.display.strip() or " ".join(first)
            plain_display = _display_without_suffix(display) or " ".join(first)
            display_first = [t for t in plain_display.split() if not is_initial(t)]
            tail = " ".join(t for t in plain_display.split() if is_initial(t))
            gender = (self.dictionary.gender(first[0]) or participant.gender) if first else participant.gender
            mentioned = participant.role == ROLE_MENTIONED
            for token in display_first:
                self._display_forms |= first_name_all_forms(token, gender)

            if not mentioned and normalize_spaces(participant.original) != display:
                group = new_group()
                pattern = r"[ \u00A0]+".join(re.escape(t) for t in participant.original.split())
                label_alts.append(rf"{B_START}(?P<{group}>{pattern})(?!{LETTER})")
                self._rules[group] = _Rule(KIND_LABEL, group, display=display)

            if not surnames:
                continue
            first_forms: set[str] = set()
            for token in first:
                first_forms |= first_name_all_forms(token, gender)
            form_cases: dict[str, str] = {}
            for token in surnames:
                for form, case in surname_forms(token, gender).items():
                    form_cases.setdefault(form, case)
            for form, case in participant.observed_forms.items():
                form_cases.setdefault(form, case)
            self._all_surname_forms |= set(form_cases)
            keep = display_first == list(first)
            s_alt = _alternation(form_cases)
            sseq = rf"(?:{s_alt})(?:(?:{SEP}|-)(?:{s_alt}))*"
            kind_full = KIND_OTHER if mentioned else KIND_FULL
            if first_forms:
                f_alt = _alternation(first_forms)
                fseq = rf"(?:{f_alt})(?:{SEP}(?:{f_alt}))*"
                for template in ("FS", "SF"):
                    group, fgroup = new_group(), new_group("f")
                    if template == "FS":
                        body = rf"(?P<{fgroup}>{fseq}){SEP}{sseq}"
                    else:
                        body = rf"{sseq},?{SEP}(?P<{fgroup}>{fseq})"
                    full_alts.append(rf"{B_START}(?P<{group}>{body}){B_END}")
                    self._rules[group] = _Rule(
                        kind_full, group, display=plain_display, keep_captured=keep, first_group=fgroup, tail=tail
                    )
            key = tuple(sorted(surnames))
            entry = standalone.setdefault(key, {"forms": {}, "participants": [], "first_forms": set(),
                                                "mentioned_only": True})
            entry["forms"].update(form_cases)
            entry["participants"].append((participant, plain_display, gender))
            entry["first_forms"] |= first_forms
            entry["mentioned_only"] &= mentioned

        for extra in self.extras:
            surname_tokens = extra.surname.split()
            first = extra.first_name.strip()
            gender = self.dictionary.gender(first.split()[0]) if first else None
            initials = surname_initials(surname_tokens) if keep_initial else ""
            form_cases = {}
            for token in surname_tokens:
                for form, case in surname_forms(token, gender).items():
                    form_cases.setdefault(form, case)
            self._all_surname_forms |= set(form_cases)
            s_alt = _alternation(form_cases)
            sseq = rf"(?:{s_alt})(?:(?:{SEP}|-)(?:{s_alt}))*"
            if first:
                first_forms = set()
                for token in first.split():
                    first_forms |= first_name_all_forms(token, gender)
                    self._display_forms |= first_name_all_forms(token, gender)
                f_alt = _alternation(first_forms)
                fseq = rf"(?:{f_alt})(?:{SEP}(?:{f_alt}))*"
                for template in ("FS", "SF"):
                    group, fgroup = new_group(), new_group("f")
                    body = (rf"(?P<{fgroup}>{fseq}){SEP}{sseq}" if template == "FS"
                            else rf"{sseq},?{SEP}(?P<{fgroup}>{fseq})")
                    full_alts.append(rf"{B_START}(?P<{group}>{body}){B_END}")
                    self._rules[group] = _Rule(KIND_EXTRA, group, display=first, keep_captured=True,
                                               first_group=fgroup, tail=initials)
            group = new_group()
            extra_alts.append(rf"{B_START}(?P<{group}>{sseq}){B_END}")
            self._rules[group] = _Rule(KIND_EXTRA, group, display=" ".join(p for p in (first, initials) if p),
                                       form_cases=form_cases, gender=gender, surname_tokens=surname_tokens)

        for key, entry in standalone.items():
            group = new_group()
            s_alt = _alternation(entry["forms"])
            sseq = rf"(?:{s_alt})(?:(?:{SEP}|-)(?:{s_alt}))*"
            surname_alts.append(rf"{B_START}(?P<{group}>{sseq}){B_END}")
            participant, plain_display, gender = entry["participants"][0]
            self._rules[group] = _Rule(
                KIND_OTHER if entry["mentioned_only"] else KIND_SURNAME, group, display=plain_display,
                form_cases=entry["forms"], participants=entry["participants"], surname_tokens=list(key),
                gender=gender, first_name_forms=entry["first_forms"],
            )

        for participant in self.participants:
            first, _ = participant.resolved_tokens()
            gender = self.dictionary.gender(first[0]) if first else None
            for token in first:
                self._other_first_forms |= first_name_all_forms(token, gender)

        alternatives = label_alts + full_alts + extra_alts + surname_alts
        # Wyszukiwanie bez względu na wielkość liter („nowaka”, „NOWAK”); wystąpienia w innej
        # wielkości liter niż oczekiwana nie są zamieniane automatycznie, tylko trafiają do weryfikacji.
        pattern = "|".join(alternatives)
        self._regex = re.compile(pattern, re.IGNORECASE) if alternatives else None
        self._regex_exact = re.compile(pattern) if alternatives else None
        self.validation_forms = {f for f in self._all_surname_forms if f not in self._display_forms}
        validation_pattern = rf"{B_START}(?:{_alternation(self.validation_forms)}){B_END}"
        self.surname_regex = re.compile(validation_pattern, re.IGNORECASE) if self.validation_forms else None
        self.surname_regex_exact = re.compile(validation_pattern) if self.validation_forms else None

    @property
    def has_rules(self) -> bool:
        return self._regex is not None

    def is_probable_common_word(self, word: str) -> bool:
        """Trafienie walidacji, które jest raczej zwykłym słowem niż nazwiskiem („wilk” przy nazwisku Wilk)."""
        return word not in self.validation_forms and word.lower() in self.dictionary.common_words

    def _exact_case(self, text: str, start: int, end: int) -> bool:
        match = self._regex_exact.match(text, start, end)
        return match is not None and match.end() == end

    # ------------------------------------------------------------------
    def find(self, text: str) -> list[Candidate]:
        if self._regex is None or not text:
            return []
        candidates: list[Candidate] = []
        for match in self._regex.finditer(text):
            rule = self._rules.get(match.lastgroup or "")
            if rule is None:
                continue
            start, end = match.span()
            matched = match.group(0)
            reason = None
            if rule.kind == KIND_LABEL:
                replacement = rule.display
            elif rule.first_group:
                captured = match.group(rule.first_group)
                if rule.keep_captured:
                    replacement = f"{captured} {rule.tail}" if rule.tail else captured
                else:
                    replacement = rule.display
            elif rule.kind == KIND_EXTRA:
                case = self._refine_case(self._case_of(matched, rule.form_cases), matched, text, start)
                replacement = inflect_first_names(rule.display, case, rule.gender) if rule.display else ""
            else:
                case = self._refine_case(self._case_of(matched, rule.form_cases), matched, text, start)
                replacement = inflect_first_names(rule.display, case, rule.gender)
                reason = self._assess(text, start, end, rule)
            suggested = False
            if not self._exact_case(text, start, end):
                # Np. „nowaka” albo „NOWAK”: to może być nazwisko, ale też zwykłe słowo lub skrót
                note = f"zapis w nietypowej wielkości liter („{matched}”) – może to być zwykłe słowo"
                suggested = reason is None
                if reason is None:
                    reason = note
                elif "wielkimi literami" not in reason:
                    reason = f"{reason}; {note}"
            if replacement.endswith(".") and text[end:end + 1] == ".":
                end += 1  # „…z Markiem Nowakiem.” -> „…z Markiem N.” (bez podwójnej kropki)
                matched = text[start:end]
            if replacement == "":
                if start > 0 and text[start - 1] in " \u00A0":
                    start -= 1
                elif end < len(text) and text[end] in " \u00A0":
                    end += 1
            candidates.append(Candidate(start, end, matched, replacement, rule.kind, reason, suggested))
        return candidates

    @staticmethod
    def _refine_case(case: str, matched: str, text: str, start: int) -> str:
        """Forma na „-ą” to biernik albo narzędnik – rozstrzyga poprzedzający przyimek.

        „z Kowalską” -> narzędnik (z Anną), „zapytaj Kowalską” -> biernik (zapytaj Annę).
        """
        if case != "ins" or not matched.rstrip(".").lower().endswith("ą"):
            return case
        words = re.findall(r"[^\W\d_]+", text[:start].lower())[-2:]
        if words and words[-1] in _HONORIFIC_WORDS:
            words = words[:-1]
        if words and words[-1] in _INSTRUMENTAL_PREPOSITIONS:
            return "ins"
        return "acc"

    @staticmethod
    def _case_of(matched: str, form_cases: dict) -> str:
        pieces = [p for p in re.split(r"[ \u00A0_]+", matched) if p]
        if not pieces:
            return "nom"
        last = pieces[-1]
        for candidate in (last, last.split("-")[-1]):
            if candidate in form_cases:
                return form_cases[candidate]
            if candidate.capitalize() in form_cases:
                return form_cases[candidate.capitalize()]
        return "nom"

    def _assess(self, text: str, start: int, end: int, rule: _Rule) -> str | None:
        """Ocena, czy samodzielne nazwisko można zastąpić automatycznie."""
        d = self.dictionary
        reasons: list[str] = []
        matched = text[start:end]
        if len(rule.participants) > 1:
            names = ", ".join(p[1] for p in rule.participants)
            reasons.append(f"nazwisko wspólne dla kilku uczestników ({names})")
        tokens = rule.surname_tokens
        if any(t.lower() in d.common_words or t.lower() in d.non_name_words for t in tokens):
            reasons.append("nazwisko jest też popularnym słowem lub nazwą techniczną")
        if any(d.is_first_name(t) for t in tokens):
            reasons.append("nazwisko jest też imieniem")
        if any(len(t) <= 3 for t in tokens):
            reasons.append("bardzo krótkie nazwisko")
        if matched.isupper() and len(matched) > 1:
            reasons.append("zapis wielkimi literami (możliwy skrót)")
        before = text[:start]
        after = text[end:]
        prev_match = re.search(r"(\S+)\s*$", before)
        next_match = re.match(r"\s*(\S+)", after)
        prev_word = prev_match.group(1) if prev_match else ""
        next_word = next_match.group(1) if next_match else ""
        prev_clean = prev_word.strip("„\"“”«»'()[],;:")
        next_clean = next_word.strip("„\"“”«»'()[],;:")
        if prev_clean.lower() in d.context_markers_before:
            reasons.append(f"poprzedzające słowo „{prev_clean}” sugeruje nazwę własną (firma, ulica, produkt)")
        if next_clean.lower() == "z":
            # „Nowak z działu…” to osoba; organizację sugeruje dopiero „z o.o.”
            if re.match(r"\s*z\s*o\.\s*o\.", after, re.IGNORECASE):
                reasons.append("kontekst sugeruje nazwę organizacji")
        elif next_clean in d.organization_markers or next_clean.lower() in d.organization_markers_lower:
            reasons.append("kontekst sugeruje nazwę organizacji")
        if (after[:1] == "-" and after[1:2].isalpha()) or (before[-1:] == "-" and before[-2:-1].isalpha()):
            reasons.append("część nazwy złożonej z łącznikiem")
        if before[-1:] in ("@", ".", "/", "\\", "#", ":", "_") and before[-2:-1].strip():
            reasons.append("możliwa nazwa techniczna lub adres")
        elif after[:1] in ("@", "/", "\\", "_") or (after[:1] == "." and after[1:2].isalpha()):
            reasons.append("możliwa nazwa techniczna lub adres")
        elif next_clean[:1].isdigit() and re.match(r"\s*\d+(\.\d+)+", after):
            reasons.append("możliwa nazwa produktu z numerem wersji")
        if before[-1:] in "„\"“«'" and before[-1:] and after[:1] in "\"”»'" and after[:1]:
            reasons.append("nazwa w cudzysłowie")
        if prev_clean and prev_clean[:1].isupper() and prev_clean not in rule.first_name_forms \
                and prev_clean not in self._other_first_forms and d.is_first_name(prev_clean):
            reasons.append(f"poprzedzone innym imieniem („{prev_clean}”) – może dotyczyć innej osoby")
        elif next_clean and next_clean[:1].isupper() and next_clean not in rule.first_name_forms \
                and d.is_first_name(next_clean) and next_clean not in self._other_first_forms:
            reasons.append(f"sąsiaduje z innym imieniem („{next_clean}”) – może dotyczyć innej osoby")
        return "; ".join(reasons) if reasons else None

    # ------------------------------------------------------------------
    def anonymize_plain(self, text: str, include_ambiguous: bool = False) -> str:
        """Zamienia nazwiska w zwykłym tekście (np. nazwie pliku) – tylko pewne wystąpienia."""
        result = text
        for candidate in sorted(self.find(text), key=lambda c: c.start, reverse=True):
            if candidate.reason and not include_ambiguous:
                continue
            result = result[: candidate.start] + candidate.replacement + result[candidate.end:]
        return result


# ---------------------------------------------------------------------------
# Raport z przetwarzania
# ---------------------------------------------------------------------------


@dataclass
class ProcessingReport:
    output_path: Path | None = None
    participants_detected: int = 0
    participants_anonymized: int = 0
    mentioned_detected: int = 0
    mentioned_anonymized: int = 0
    learned_names: list[str] = field(default_factory=list)
    replacements: Counter = field(default_factory=Counter)
    pending: list[Occurrence] = field(default_factory=list)
    ambiguous_kept: int = 0
    ambiguous_replaced: int = 0
    clean: CleanStats = field(default_factory=CleanStats)
    warnings: list[str] = field(default_factory=list)

    @property
    def total_replacements(self) -> int:
        return sum(self.replacements.values())


class _Resolver:
    """Rozstrzyga kandydatów na zamianę: automatycznie albo według decyzji użytkownika."""

    def __init__(self, replacer: NameReplacer, decisions: dict | None, collect: bool, report: ProcessingReport):
        self.replacer = replacer
        self.decisions = decisions or {}
        self.collect = collect
        self.report = report

    def resolve(self, text: str, key_base: tuple, location: str) -> list[tuple[int, int, str]]:
        result = []
        for candidate in self.replacer.find(text):
            replacement = candidate.replacement
            if candidate.reason:
                key = key_base + (candidate.start,)
                decided = self.decisions.get(key)
                if decided is None:
                    self.report.ambiguous_kept += 1
                    if self.collect:
                        self.report.pending.append(
                            Occurrence(
                                key=key,
                                location=location,
                                context_before=text[max(0, candidate.start - 70): candidate.start],
                                matched=candidate.matched,
                                context_after=text[candidate.end: candidate.end + 70],
                                replacement=replacement,
                                reason=candidate.reason,
                                suggested=candidate.suggested,
                            )
                        )
                    continue
                replacement = decided
                self.report.ambiguous_replaced += 1
            if replacement == candidate.matched:
                continue
            self.report.replacements[candidate.kind] += 1
            result.append((candidate.start, candidate.end, replacement))
        return result

    def plain(self, text: str, key: str, location: str) -> str:
        replacements = self.resolve(text, (key,), location)
        for start, end, new in sorted(replacements, reverse=True):
            text = text[:start] + new + text[end:]
        return text


def _location_name(part: str, main_part: str) -> str:
    name = part.rsplit("/", 1)[-1]
    if part == main_part:
        return "Treść dokumentu"
    if name.startswith("header"):
        return "Nagłówek"
    if name.startswith("footer"):
        return "Stopka"
    if name.startswith("footnotes"):
        return "Przypisy dolne"
    if name.startswith("endnotes"):
        return "Przypisy końcowe"
    return part


def same_path(a: Path, b: Path) -> bool:
    try:
        if a.exists() and b.exists():
            return os.path.samefile(a, b)
    except OSError:
        pass
    return os.path.normcase(os.path.abspath(a)) == os.path.normcase(os.path.abspath(b))


class TranscriptAnonymizer:
    """Silnik anonimizacji pojedynczego transkryptu DOCX."""

    def __init__(self, source_path: str | os.PathLike, keep_initial: bool = True) -> None:
        self.source = Path(source_path)
        if self.source.suffix.lower() != ".docx":
            raise DocxError("Obsługiwane są wyłącznie dokumenty Word w formacie .docx.")
        # Plik jest wczytywany do pamięci raz. Wykrywanie, podgląd i zapis korzystają z tej samej
        # kopii, więc zmiana pliku źródłowego po jego wczytaniu nie wpływa na wynik.
        self._package = DocxPackage.snapshot(self.source)
        self.dictionary = load_dictionary()
        self.keep_initial = keep_initial
        self._detection: DetectionResult | None = None

    # -- wykrywanie ------------------------------------------------------
    def detect(self) -> DetectionResult:
        """Wykrywa uczestników (mówców) oraz inne osoby wymienione w treści."""
        root = self._package.xml(self._package.main_part)
        extra_roots = [self._package.xml(part) for part in text_parts(self._package)
                       if part != self._package.main_part]
        self._detection = detect_participants(root, self.dictionary, self.keep_initial, extra_roots)
        return self._detection

    @property
    def detection(self) -> DetectionResult:
        if self._detection is None:
            return self.detect()
        return self._detection

    def default_output_path(
        self, participants: Iterable[Participant] | None = None, extras: Iterable[ExtraSurname] = ()
    ) -> Path:
        participants = list(participants) if participants is not None else self.detection.all_persons
        replacer = NameReplacer(participants, extras, self.dictionary, self.keep_initial)
        return self.source.with_name(anonymized_file_name(self.source.stem, replacer))

    # -- analiza i przetwarzanie -------------------------------------------
    def analyze(
        self,
        participants: list[Participant],
        extras: list[ExtraSurname] = (),
        progress: ProgressCallback | None = None,
    ) -> ProcessingReport:
        """Przebieg próbny: zwraca wystąpienia niejednoznaczne do weryfikacji (bez zapisu)."""
        _, report = self._process(participants, list(extras), {}, True, progress)
        return report

    def prepare(
        self,
        participants: list[Participant],
        extras: list[ExtraSurname] = (),
        decisions: dict | None = None,
        progress: ProgressCallback | None = None,
    ) -> "PreparedDocument":
        """Anonimizuje dokument w pamięci, bez zapisu na dysk.

        Wynik można sprawdzić (walidacja, podgląd), a następnie zapisać metodą ``save``
        dokładnie w tej postaci – bez ponownego przetwarzania.
        """
        package, report = self._process(participants, list(extras), decisions or {}, False, progress)
        if progress:
            progress(0.92, "Przygotowanie dokumentu wynikowego…")
        data = package.to_bytes()
        names = expected_turn_names(self.detection, participants)
        return PreparedDocument(data=data, report=report, expected_names=names)

    def transcript(self, prepared: "PreparedDocument") -> TranscriptText:
        """Treść przygotowanego dokumentu do podglądu i eksportu TXT/Markdown."""
        return transcript_from_package(DocxPackage(data=prepared.data), prepared.expected_names, self.dictionary)

    def preview(
        self,
        participants: list[Participant],
        extras: list[ExtraSurname] = (),
        decisions: dict | None = None,
        progress: ProgressCallback | None = None,
    ) -> TranscriptText:
        """Zanonimizowana treść dokumentu do podglądu – przetwarzana w pamięci, bez zapisu na dysk."""
        return self.transcript(self.prepare(participants, extras, decisions, progress))

    def check_output_path(self, output_path: str | os.PathLike, overwrite: bool = False) -> Path:
        output = Path(output_path)
        if output.suffix.lower() != ".docx":
            raise ValueError("Plik wynikowy musi mieć rozszerzenie .docx.")
        if same_path(output, self.source):
            raise ValueError("Plik wynikowy nie może być zapisany pod ścieżką pliku źródłowego.")
        if output.exists() and not overwrite:
            raise FileExistsError(f"Plik wynikowy już istnieje: {output}")
        return output

    def save(self, prepared: "PreparedDocument", output_path: str | os.PathLike, overwrite: bool = False) -> Path:
        """Zapisuje przygotowany dokument (atomowo, przez plik tymczasowy)."""
        output = self.check_output_path(output_path, overwrite)
        write_bytes_atomic(output, prepared.data)
        prepared.report.output_path = output
        return output

    def anonymize(
        self,
        output_path: str | os.PathLike,
        participants: list[Participant],
        extras: list[ExtraSurname] = (),
        decisions: dict | None = None,
        overwrite: bool = False,
        progress: ProgressCallback | None = None,
    ) -> ProcessingReport:
        self.check_output_path(output_path, overwrite)
        prepared = self.prepare(participants, extras, decisions, progress)
        self.save(prepared, output_path, overwrite)
        return prepared.report

    def _process(self, participants, extras, decisions, collect, progress):
        def step(fraction: float, message: str) -> None:
            if progress:
                progress(fraction, message)

        step(0.02, "Wczytywanie dokumentu…")
        package = DocxPackage(self.source, data=self._package.data)
        replacer = NameReplacer(participants, extras, self.dictionary, self.keep_initial)
        speakers = [p for p in participants if p.role == ROLE_SPEAKER]
        others = [p for p in participants if p.role == ROLE_MENTIONED]
        report = ProcessingReport(
            participants_detected=len(speakers),
            participants_anonymized=sum(1 for p in speakers if p.include),
            mentioned_detected=len(others),
            mentioned_anonymized=sum(1 for p in others if p.include),
        )
        resolver = _Resolver(replacer, decisions, collect, report)
        stats = report.clean

        remove_comment_parts(package, stats)
        parts = text_parts(package)
        for part_index, part in enumerate(parts):
            base = 0.05 + 0.75 * part_index / max(1, len(parts))
            span = 0.75 / max(1, len(parts))
            step(base, "Usuwanie obrazów i porządkowanie struktury…")
            root = package.xml(part)
            clean_text_part(root, stats)
            location = _location_name(part, package.main_part)
            paragraphs = list(root.iter(W_P))
            total = max(1, len(paragraphs))
            for index, paragraph in enumerate(paragraphs):
                if index % 500 == 0:
                    step(base + span * index / total, "Anonimizacja nazwisk…")
                if not replacer.has_rules:
                    break
                text_model = ParagraphText(paragraph)
                if not text_model.text:
                    continue
                replacements = resolver.resolve(text_model.text, (part, index), location)
                if replacements:
                    text_model.apply(replacements)
            for index, instr in enumerate(root.iter(W_INSTR)):
                if instr.text:
                    instr.text = resolver.plain(instr.text, f"{part}#instr{index}", location)
            package.mark_modified(part)

        step(0.82, "Usuwanie obrazów z archiwum i czyszczenie metadanych…")
        clean_package_structure(package, stats)
        clean_metadata(package, lambda text, key: resolver.plain(text, key, "Metadane dokumentu"), stats)

        if self._detection is not None:
            report.warnings.extend(self._detection.warnings)
        step(0.9, "Przetwarzanie zakończone.")
        return package, report


@dataclass
class PreparedDocument:
    """Zanonimizowany dokument w pamięci: to, co zostanie zapisane, sprawdzone i pokazane w podglądzie."""

    data: bytes
    report: ProcessingReport
    expected_names: list[str]


def expected_turn_names(detection: DetectionResult, participants: Iterable[Participant]) -> list[str]:
    """Nazwy mówców, jakie powinny wystąpić w dokumencie wynikowym (w kolejności wypowiedzi)."""
    mapping = {}
    for participant in participants:
        if participant.role != ROLE_SPEAKER:
            continue
        mapping[participant.original] = participant.display.strip() if participant.include else participant.original
    return [mapping.get(turn.name, turn.name) for turn in detection.turns]


def names_to_learn(participants: Iterable[Participant], edited: Iterable[str], dictionary: NameDictionary) -> list[str]:
    """Imiona wskazane ręcznie przez użytkownika, których nie ma jeszcze w słowniku.

    ``edited`` – oryginalne nazwy osób, przy których użytkownik ręcznie poprawił imię.
    Uwzględniane są tylko człony występujące w oryginalnej nazwie osoby (czyli imię
    faktycznie wskazane w dokumencie), nigdy nazwiska.
    """
    edited = set(edited)
    result: list[str] = []
    for participant in participants:
        if not participant.include or participant.original not in edited:
            continue
        for token in participant.display_first_tokens():
            if dictionary.is_first_name(token) or token in result or not token.isalpha():
                continue
            if token in participant.tokens or _matches_hint(token, participant):
                result.append(token)
    return result


def _matches_hint(token: str, participant: Participant) -> bool:
    """Czy wpisane imię odpowiada słowu stojącemu w treści przed nazwiskiem (np. Bożydar ↔ Bożydara)."""
    hint = participant.first_hint
    if not hint or participant.first_tokens:
        return False
    if hint.lower() == token.lower():
        return True
    gender = "f" if token.lower().endswith("a") else "m"
    forms = {f.lower() for f in first_name_all_forms(token, gender)}
    return hint.lower() in forms


def anonymized_file_name(stem: str, replacer: NameReplacer) -> str:
    """Domyślna nazwa pliku wynikowego: ``NAZWA_ORYGINALNA_ANON.docx`` bez nazwisk."""
    cleaned = replacer.anonymize_plain(stem)
    cleaned = re.sub(r"[ \u00A0]{2,}", " ", cleaned)
    cleaned = re.sub(r"_{2,}", "_", cleaned)
    cleaned = re.sub(r"(\s*-\s*){2,}", " - ", cleaned)
    cleaned = cleaned.strip(" _-") or "transkrypt"
    cleaned = re.sub(r'[<>:"/\\|?*]', "_", cleaned)
    return f"{cleaned}_ANON.docx"
