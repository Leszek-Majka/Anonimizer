"""Lokalny słownik imion oraz uproszczona odmiana polskich imion i nazwisk.

Odmiana jest heurystyczna – obejmuje najczęstsze wzorce (nazwiska
przymiotnikowe -ski/-cka, nazwiska zakończone spółgłoską, na -a i -o,
imiona męskie i żeńskie). Służy do wyszukiwania odmienionych form nazwisk
w treści transkryptu oraz do wstawiania imienia w odpowiednim przypadku.
"""

from __future__ import annotations

import json
import os
import re
import tempfile
from functools import lru_cache
from pathlib import Path
from typing import Iterable

from ooxml import resource_path

CASES = ("nom", "gen", "dat", "acc", "ins", "loc", "voc")
PLURAL = "pl"

PARTICLES = {
    "van", "von", "der", "den", "de", "da", "di", "del", "della", "la", "le", "du", "dos", "das",
    "ten", "ter", "bin", "ibn", "al", "el", "y", "zu", "af", "av",
}

USER_NAMES_FILE = "imiona_uzytkownika.json"
_INITIAL_RE = re.compile(r"^[^\W\d_]\.(?:-[^\W\d_]\.)*$")
_MALE_A_ENDINGS = {"kuba", "barnaba", "bonawentura", "luca", "nikita", "andrea", "kosma", "jarema"}


class NameDictionary:
    """Słownik imion: ``resources/names.json`` + imiona dodane przez użytkownika."""

    def __init__(self, data: dict, user_data: dict | None = None) -> None:
        user_data = user_data or {}
        self.user_female = {n.lower() for n in user_data.get("female", [])}
        self.user_male = {n.lower() for n in user_data.get("male", [])}
        self.female = {n.lower() for n in data.get("female", [])} | self.user_female
        self.male = {n.lower() for n in data.get("male", [])} | self.user_male
        self._display = {n.lower(): n for n in
                         list(data.get("female", [])) + list(data.get("male", []))
                         + list(user_data.get("female", [])) + list(user_data.get("male", []))}
        self.non_name_words = {n.lower() for n in data.get("non_name_words", [])}
        self.common_words = {n.lower() for n in data.get("common_words", [])}
        self.non_surname_words = {n.lower() for n in data.get("non_surname_words", [])}
        self.organization_markers = set(data.get("organization_markers", []))
        self.organization_markers_lower = {n.lower() for n in self.organization_markers}
        self.context_markers_before = {n.lower() for n in data.get("context_markers_before", [])}
        self.guest_markers = {n.lower() for n in data.get("guest_markers", [])}
        self._reverse: dict[str, tuple[str, str]] | None = None

    def first_name_lemma(self, word: str) -> tuple[str, str] | None:
        """Rozpoznaje odmienioną formę imienia: ``'Janem'`` -> ``('Jan', 'ins')``."""
        if self._reverse is None:
            reverse: dict[str, tuple[str, str]] = {}
            for lower in sorted(self.female | self.male):
                name = self._display.get(lower, lower.capitalize())
                gender = self.gender(name)
                for case, form in first_name_case_forms(name, gender).items():
                    key = form.lower()
                    if case == "nom" or key not in reverse:
                        if case == "nom" or key not in reverse or reverse[key][1] != "nom":
                            reverse[key] = (name, case)
            self._reverse = reverse
        return self._reverse.get(word.lower())

    def is_first_name(self, token: str) -> bool:
        cleaned = token.strip(".,;:")
        if not cleaned:
            return False
        parts = [p for p in cleaned.replace("’", "'").split("-") if p]
        return bool(parts) and all(p.lower() in self.female or p.lower() in self.male for p in parts)

    def gender(self, first_name: str) -> str | None:
        """Zwraca ``'f'``, ``'m'`` lub ``None`` (nieznana płeć)."""
        token = first_name.split("-")[0].strip().lower()
        in_f, in_m = token in self.female, token in self.male
        if in_f and not in_m:
            return "f"
        if in_m and not in_f:
            return "m"
        if token.endswith("a") and token not in _MALE_A_ENDINGS:
            return "f"
        if token and token[-1] not in "aeiouyąęó":
            return "m"
        return None

    def is_guest_marker(self, text: str) -> bool:
        inner = text.strip().strip("()").strip().lower()
        return inner in self.guest_markers


def user_data_dir() -> Path:
    """Folder danych użytkownika (poza folderem programu, zapisywalny także dla wersji EXE)."""
    override = os.environ.get("ANONIMIZATOR_USER_DIR")
    if override:
        return Path(override)
    base = os.environ.get("APPDATA") or str(Path.home())
    return Path(base) / "AnonimizatorTranskryptow"


def user_names_path() -> Path:
    return user_data_dir() / USER_NAMES_FILE


def _read_user_names() -> dict:
    path = user_names_path()
    try:
        with open(path, encoding="utf-8") as handle:
            data = json.load(handle)
        return data if isinstance(data, dict) else {}
    except (OSError, ValueError):
        return {}


@lru_cache(maxsize=1)
def load_dictionary() -> NameDictionary:
    path = resource_path("resources/names.json")
    with open(path, encoding="utf-8") as handle:
        return NameDictionary(json.load(handle), _read_user_names())


def learn_first_names(names: Iterable[str]) -> list[str]:
    """Dopisuje do słownika użytkownika imiona, których jeszcze nie zna.

    Zapisywane są wyłącznie same imiona – bez nazwisk i bez żadnych powiązań.
    Zwraca listę faktycznie dodanych imion.
    """
    dictionary = load_dictionary()
    data = _read_user_names()
    female = list(data.get("female", []))
    male = list(data.get("male", []))
    added: list[str] = []
    for raw in names:
        name = raw.strip().strip(".,;:")
        if len(name) < 2 or not all(part.isalpha() for part in name.split("-") if part) or is_initial(name):
            continue
        name = "-".join(part[:1].upper() + part[1:] for part in name.split("-"))
        if dictionary.is_first_name(name) or name in added:
            continue
        low = name.lower()
        (female if low.endswith("a") and low not in _MALE_A_ENDINGS else male).append(name)
        added.append(name)
    if not added:
        return []
    data["_opis"] = ("Imiona dodane ręcznie w aplikacji Anonimizator transkryptów. "
                     "Plik zawiera wyłącznie imiona – bez nazwisk i bez powiązań z osobami.")
    data["female"] = sorted(set(female), key=str.lower)
    data["male"] = sorted(set(male), key=str.lower)
    path = user_names_path()
    path.parent.mkdir(parents=True, exist_ok=True)
    handle, tmp = tempfile.mkstemp(prefix=".~imiona_", suffix=".tmp", dir=str(path.parent))
    try:
        with os.fdopen(handle, "w", encoding="utf-8") as stream:
            json.dump(data, stream, ensure_ascii=False, indent=2)
        os.replace(tmp, path)
    finally:
        if os.path.exists(tmp):
            os.unlink(tmp)
    load_dictionary.cache_clear()
    return added


def is_initial(token: str) -> bool:
    """Czy token jest inicjałem nazwiska (``N.``, ``Z.-K.``)."""
    return bool(_INITIAL_RE.match(token))


def surname_initials(surname_tokens: Iterable[str]) -> str:
    """Pierwsze litery nazwisk: ``['Nowak']`` -> ``'N.'``, ``['Zielińska-Kaczmarek']`` -> ``'Z.-K.'``."""
    result = []
    for token in surname_tokens:
        if not token or token.lower() in PARTICLES or is_initial(token):
            continue
        parts = [p for p in token.split("-") if p]
        result.append("-".join(p[0].upper() + "." for p in parts))
    return " ".join(result)


def surname_lemma(form: str, gender: str | None, case: str | None) -> tuple[str, str]:
    """Odtwarza mianownik nazwiska z formy odmienionej.

    ``case`` to przypadek wynikający z kontekstu (np. odmienionego imienia).
    Zwraca (mianownik, przypadek_formy).
    """
    if "-" in form.strip("-"):
        parts = [p for p in form.split("-") if p]
        lemmas = [surname_lemma(p, gender, case) for p in parts]
        changed = [c for (lemma, c), p in zip(lemmas, parts) if lemma != p]
        return "-".join(lemma for lemma, _ in lemmas), (changed[-1] if changed else lemmas[-1][1])
    best: tuple | None = None
    additions = ("", "a", "i", "y", "o", "ek", "ec", "eł", "el", "ka")
    for cut in range(0, min(5, len(form) - 1)):
        stem = form[: len(form) - cut] if cut else form
        for add_index, add in enumerate(additions):
            candidate = stem + add
            if len(candidate) < 2:
                continue
            forms = surname_forms(candidate, gender)
            if form not in forms:
                continue
            form_case = forms[form]
            if case and form_case == case:
                score = 3
            elif candidate != form and form_case != "nom":
                score = 2
            else:
                score = 1
            # Przy remisie: męskie nazwiska na -o są rzadkie (Nowakowi -> Nowak, nie Nowako),
            # następnie preferujemy brak dodanej końcówki
            rare_o = gender != "f" and candidate.endswith("o") and candidate != form
            key = (score, not rare_o, -add_index, -abs(len(candidate) - len(form)))
            if best is None or key > best[0]:
                best = (key, candidate, form_case)
    if best is None:
        return form, "nom"
    return best[1], best[2]


# ---------------------------------------------------------------------------
# Pomocnicze reguły fleksyjne
# ---------------------------------------------------------------------------

_SOFT = {"ń": "ni", "ś": "si", "ć": "ci", "ź": "zi"}

# Alternacje tematu w miejscowniku/celowniku (np. Piotr -> Piotrze, Anna -> Annie)
_E_ALTERNATIONS = [
    ("st", "ście"), ("zd", "ździe"), ("sł", "śle"), ("sn", "śnie"), ("ch", "sze"),
    ("k", "ce"), ("g", "dze"), ("r", "rze"), ("t", "cie"), ("d", "dzie"), ("ł", "le"),
    ("n", "nie"), ("s", "sie"), ("z", "zie"), ("w", "wie"), ("m", "mie"), ("b", "bie"),
    ("p", "pie"), ("f", "fie"),
]
_HARDENED = ("cz", "sz", "rz", "ż", "dż", "dz", "c")


def _match_case(template: str, form: str) -> str:
    if template.isupper() and len(template) > 1:
        return form.upper()
    return form


def _alternation(stem: str, default: str = "ie") -> str:
    for ending, replacement in _E_ALTERNATIONS:
        if stem.endswith(ending):
            return stem[: -len(ending)] + replacement
    return stem + default


def _soft_stem(word: str) -> str:
    if word and word[-1] in _SOFT:
        return word[:-1] + _SOFT[word[-1]]
    if word.endswith("dź"):
        return word[:-2] + "dzi"
    return word


def _consonant_forms(base: str, fleeting: bool) -> dict[str, str]:
    """Formy rzeczownika męskiego zakończonego spółgłoską (Nowak, Marek)."""
    stems = [base]
    if fleeting:
        low = base.lower()
        if len(base) > 3 and low[-2] == "e" and low[-1] in "kłlcńr":
            stems.append(base[:-2] + base[-1])
        if len(base) > 4 and low[-3:-1] == "ie" and low[-1] in "kłlc":
            stems.append(base[:-3] + base[-1])
    forms: dict[str, str] = {base: "nom"}
    for stem in stems:
        soft = _soft_stem(stem)
        low = stem.lower()
        forms.setdefault(soft + "a", "gen")
        forms.setdefault(soft + "owi", "dat")
        if low.endswith(("k", "g")):
            forms.setdefault(stem + "iem", "ins")
        forms.setdefault(soft + "em", "ins")
        if low.endswith(("k", "g", "ch", "j", "l")) or low.endswith(_HARDENED) or stem != soft:
            forms.setdefault(soft + "u", "loc")
        else:
            forms.setdefault(_alternation(stem), "loc")
            forms.setdefault(stem + "u", "loc")
        forms.setdefault(soft + "owie", PLURAL)
        forms.setdefault(soft + "ów", PLURAL)
        forms.setdefault(soft + "om", PLURAL)
        forms.setdefault(soft + "ami", PLURAL)
        forms.setdefault(soft + "ach", PLURAL)
    return forms


def _noun_a_forms(base: str, male: bool) -> dict[str, str]:
    """Formy rzeczownika zakończonego na -a (Anna, Zaręba, Kuba)."""
    stem = base[:-1]
    low = stem.lower()
    forms: dict[str, str] = {base: "nom"}
    if low.endswith(("si", "ci", "zi", "ni", "dzi")):
        gen = dat = stem
        voc = stem + "u"
    elif low.endswith("i"):
        gen = dat = stem + "i"
        voc = stem + "o"
    elif low.endswith("j"):
        gen = dat = stem[:-1] + "i"
        voc = stem + "o"
    elif low.endswith("l"):
        gen = dat = stem + "i"
        voc = stem + "u"
    elif low.endswith(_HARDENED):
        gen = dat = stem + "y"
        voc = stem + "o"
    elif low.endswith(("k", "g")):
        gen = stem + "i"
        dat = _alternation(stem)
        voc = stem + "o"
    else:
        gen = stem + "y"
        dat = _alternation(stem)
        voc = stem + "o"
    forms.setdefault(gen, "gen")
    forms.setdefault(dat, "dat")
    forms.setdefault(stem + "ę", "acc")
    forms.setdefault(stem + "ą", "ins")
    forms.setdefault(voc, "voc")
    if male:
        forms.setdefault(stem + "owie", PLURAL)
        forms.setdefault(stem + "ów", PLURAL)
    return forms


def _noun_o_forms(base: str) -> dict[str, str]:
    """Formy nazwisk męskich na -o (Matejko, Fredro)."""
    stem = base[:-1]
    low = stem.lower()
    forms: dict[str, str] = {base: "nom"}
    forms.setdefault(stem + ("i" if low.endswith(("k", "g", "l", "j")) else "y"), "gen")
    forms.setdefault(stem + "owi", "dat")
    forms.setdefault(stem + "ę", "acc")
    forms.setdefault(stem + "ą", "ins")
    forms.setdefault(_alternation(stem) if not low.endswith(("k", "g")) else _alternation(stem), "loc")
    forms.setdefault(stem + "a", "gen")
    return forms


def _adjective_male_forms(base: str) -> dict[str, str]:
    """Kowalski, Jerzy, Antoni."""
    forms: dict[str, str] = {base: "nom"}
    low = base.lower()
    if low.endswith("i"):
        forms.setdefault(base + "ego", "gen")
        forms.setdefault(base + "emu", "dat")
        forms.setdefault(base + "m", "ins")
        forms.setdefault(base + "ch", PLURAL)
        forms.setdefault(base + "mi", PLURAL)
        for suffix, plural in (("dzki", "dzcy"), ("ski", "scy"), ("cki", "ccy")):
            if low.endswith(suffix):
                forms.setdefault(base[: -len(suffix)] + plural, PLURAL)
                break
    else:  # zakończenie -y
        stem = base[:-1]
        forms.setdefault(stem + "ego", "gen")
        forms.setdefault(stem + "emu", "dat")
        forms.setdefault(stem + "ym", "ins")
        forms.setdefault(stem + "ych", PLURAL)
    return forms


def _adjective_female_forms(base: str) -> dict[str, str]:
    """Kowalska, Nowakowa."""
    stem = base[:-1]
    forms: dict[str, str] = {base: "nom"}
    # Forma -iej to dopełniacz, celownik lub miejscownik; celownik i miejscownik
    # imion żeńskich są identyczne (Annie), dlatego wybieramy celownik.
    if stem.lower().endswith(("k", "g")):
        forms.setdefault(stem + "iej", "dat")
    else:
        forms.setdefault(stem + "ej", "dat")
    forms.setdefault(stem + "ą", "ins")
    return forms


def _is_male_adjectival(low: str) -> bool:
    return low.endswith(("ski", "cki", "dzki", "ki", "gi")) or (low.endswith("y") and len(low) > 3)


def _is_female_adjectival(low: str) -> bool:
    return len(low) > 4 and low.endswith(("ska", "cka", "dzka", "owa", "ewa", "ówna"))


def _single_surname_forms(surname: str, gender: str | None) -> dict[str, str]:
    low = surname.lower()
    if len(surname) < 2 or not surname[-1].isalpha():
        return {surname: "nom"}
    if _is_female_adjectival(low):
        return _adjective_female_forms(surname)
    if low.endswith("a"):
        return _noun_a_forms(surname, male=gender != "f")
    if gender == "f":
        return {surname: "nom"}
    if _is_male_adjectival(low):
        return _adjective_male_forms(surname)
    if low.endswith("o"):
        return _noun_o_forms(surname)
    if low[-1] in "eiuóyąęé":
        return {surname: "nom"}
    return _consonant_forms(surname, fleeting=True)


def surname_forms(surname: str, gender: str | None) -> dict[str, str]:
    """Zwraca słownik ``forma -> przypadek`` dla nazwiska (także dwuczłonowego z łącznikiem)."""
    parts = surname.split("-")
    if len(parts) == 1:
        forms = _single_surname_forms(surname, gender)
    else:
        part_forms = [_single_surname_forms(p, gender) for p in parts if p]
        forms = {surname: "nom"}
        # Formy z łącznikiem odmieniają oba człony w tym samym przypadku
        for case in CASES + (PLURAL,):
            combo = []
            for pf in part_forms:
                candidates = [f for f, c in pf.items() if c == case] or [next(iter(pf))]
                combo.append(candidates[0])
            forms.setdefault("-".join(combo), case)
        # Ostatni człon odmieniony, pierwsze w mianowniku (Kowalska-Nowakowi)
        head = "-".join(parts[:-1])
        for form, case in part_forms[-1].items():
            forms.setdefault(head + "-" + form, case)
    result: dict[str, str] = {}
    for form, case in forms.items():
        result.setdefault(form, case)
        result.setdefault(_match_case("XX", form), case)
    return result


def _first_name_is_female(name: str, gender: str | None) -> bool:
    if gender == "f":
        return True
    if gender == "m":
        return False
    return name.lower().endswith("a")


@lru_cache(maxsize=4096)
def first_name_case_forms(name: str, gender: str | None = None) -> dict[str, str]:
    """Zwraca słownik ``przypadek -> forma`` dla pojedynczego imienia."""
    result = {"nom": name}
    low = name.lower()
    if len(name) < 2 or not name[-1].isalpha():
        return result
    if low.endswith("a"):
        forms = _noun_a_forms(name, male=not _first_name_is_female(name, gender))
    elif _first_name_is_female(name, gender):
        return result
    elif low.endswith(("i", "y")) and len(name) > 3:
        forms = _adjective_male_forms(name)
    elif low[-1] in "eouóąęé":
        return result
    else:
        stem = name
        if len(name) > 3 and (low.endswith("ek") or low.endswith("eł")):
            stem = name[:-2] + name[-1]
        forms = _consonant_forms(stem, fleeting=False)
        forms.pop(stem, None)
        forms[name] = "nom"
        if stem != name:
            # Marek -> Marku, Paweł -> Pawle
            pass
    for form, case in forms.items():
        if case in CASES and case not in result:
            result[case] = form
    if "acc" not in result and "gen" in result and not low.endswith("a"):
        result["acc"] = result["gen"]
    if "loc" not in result and "dat" in result:
        result["loc"] = result["dat"]
    if "voc" not in result and "loc" in result:
        result["voc"] = result["loc"]
    return result


def first_name_all_forms(name: str, gender: str | None = None) -> set[str]:
    forms = set(first_name_case_forms(name, gender).values())
    # Uwzględnij też formy z tematem bez "e ruchomego" i formy wieloczłonowe z łącznikiem
    if "-" in name:
        parts = name.split("-")
        forms.add(name)
        for case in CASES:
            forms.add("-".join(first_name_case_forms(p, gender).get(case, p) for p in parts))
    forms |= {f.upper() for f in list(forms)}
    return forms


def inflect_first_names(display: str, case: str, gender: str | None) -> str:
    """Odmienia imię (lub kilka imion) przez przypadek; dla liczby mnogiej zwraca mianownik."""
    if case not in CASES or case == "nom":
        return display
    words = display.split()
    out = []
    for word in words:
        if is_initial(word) or word.startswith("("):
            out.append(word)
        elif "-" in word:
            out.append("-".join(first_name_case_forms(p, gender).get(case, p) for p in word.split("-")))
        else:
            out.append(first_name_case_forms(word, gender).get(case, word))
    return " ".join(out)


SURNAME_SUFFIX_HINTS = (
    "ski", "ska", "cki", "cka", "dzki", "dzka", "wicz", "owicz", "ewicz", "czyk", "czak", "czuk",
    "iak", "ak", "uk", "yk", "ik", "owski", "owska", "ewski", "ewska", "ińska", "iński", "ński", "ńska",
    "enko", "ko", "ow", "ova", "ová", "son", "sen", "mann", "berg", "stein",
)


def looks_like_surname(token: str) -> bool:
    low = token.lower()
    if "-" in low:
        return True
    return any(low.endswith(s) for s in SURNAME_SUFFIX_HINTS) and len(low) > 3
