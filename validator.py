"""Walidacja zanonimizowanego dokumentu DOCX.

Sprawdza, czy:
* dokument jest poprawnym archiwum DOCX i daje się otworzyć (python-docx),
* nie zawiera osadzonych obrazów (ani w treści, ani w archiwum),
* nie zawiera rozpoznanych nazwisk uczestników – w treści, nagłówkach,
  stopkach, metadanych, nazwie pliku i wewnętrznych plikach XML,
* zachowano wszystkie znaczniki czasu oraz liczbę i kolejność wypowiedzi,
oraz wyszukuje potencjalnie nierozpoznane dane osobowe (e-mail, telefon,
PESEL, pary „Imię Nazwisko” spoza listy uczestników).
"""

from __future__ import annotations

import io
import re
import zipfile
from dataclasses import dataclass, field
from pathlib import Path

from lxml import etree

from anonymizer import NameReplacer
from docx_cleaner import IMAGE_EXTENSIONS, IMAGE_REL_TYPES, text_parts
from name_forms import load_dictionary
from ooxml import W_INSTR, W_P, DocxError, DocxPackage, ParagraphText, qn, rel_type_name
from speaker_detector import SpeakerTurn, extract_turns, normalize_spaces

EMAIL_RE = re.compile(r"[\w.+\-]+@[\w\-]+(?:\.[\w\-]+)+")
PHONE_RE = re.compile(r"(?<![\d:])(?:\+48[ \-]?)?(?:\d{3}[ \-]\d{3}[ \-]\d{3}|\d{9}|\d{2}[ \-]\d{3}[ \-]\d{2}[ \-]\d{2})(?![\d:])")
PESEL_RE = re.compile(r"(?<!\d)\d{11}(?!\d)")
NAME_PAIR_RE = re.compile(r"(?<![^\W\d_])([A-ZĄĆĘŁŃÓŚŹŻ][a-ząćęłńóśźż]+)[ \u00A0]+([A-ZĄĆĘŁŃÓŚŹŻ][a-ząćęłńóśźż]+(?:-[A-ZĄĆĘŁŃÓŚŹŻ][a-ząćęłńóśźż]+)?)(?![^\W\d_])")


@dataclass
class ValidationResult:
    opened: bool = False
    images_remaining: int = 0
    image_details: list[str] = field(default_factory=list)
    surname_hits: list[tuple[str, str]] = field(default_factory=list)
    xml_surname_hits: list[tuple[str, str]] = field(default_factory=list)
    # Słowa pisane małą literą, które brzmią jak nazwisko, ale są też zwykłymi słowami („wilk”)
    word_hits: list[tuple[str, str]] = field(default_factory=list)
    timestamps_ok: bool = True
    turns_ok: bool = True
    source_turns: int = 0
    output_turns: int = 0
    pii_suspects: list[str] = field(default_factory=list)
    errors: list[str] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)

    @property
    def passed(self) -> bool:
        return not self.errors


def _first_name_like(word: str, dictionary) -> bool:
    if dictionary.is_first_name(word):
        return True
    for cut in (1, 2, 3):
        stem = word[:-cut]
        if len(stem) >= 3 and (dictionary.is_first_name(stem) or dictionary.is_first_name(stem + "a")
                               or dictionary.is_first_name(stem[:-1] + "ek" if len(stem) > 3 else stem)):
            return True
    return False


def validate_output(
    output_path: str | Path,
    source_turns: list[SpeakerTurn],
    expected_names: list[str],
    replacer: NameReplacer,
    data: bytes | None = None,
) -> ValidationResult:
    """Pełna walidacja pliku wynikowego.

    ``data`` – dokument wynikowy w pamięci (jeszcze niezapisany); ``output_path`` służy
    wtedy tylko do sprawdzenia nazwy pliku.
    """
    result = ValidationResult(source_turns=len(source_turns))
    output = Path(output_path)
    dictionary = load_dictionary()

    # 1. Poprawność archiwum i możliwość otwarcia
    try:
        with zipfile.ZipFile(io.BytesIO(data) if data is not None else output) as archive:
            bad = archive.testzip()
            if bad:
                result.errors.append(f"Uszkodzony wpis archiwum: {bad}")
        import docx  # python-docx

        docx.Document(io.BytesIO(data) if data is not None else str(output))
        package = DocxPackage(output, data=data)
        for name in package.names():
            if package.is_xml_name(name):
                package.xml(name)
        result.opened = True
    except (zipfile.BadZipFile, DocxError, etree.XMLSyntaxError, KeyError, ValueError) as exc:
        result.errors.append(f"Dokument wynikowy nie jest poprawnym plikiem DOCX: {exc}")
        return result
    except Exception as exc:  # python-docx może zgłaszać różne wyjątki
        result.errors.append(f"Nie można otworzyć dokumentu wynikowego: {exc}")
        return result

    # 2. Obrazy
    for name in package.names():
        lower = name.lower()
        extension = lower.rsplit(".", 1)[-1] if "." in lower else ""
        if extension in IMAGE_EXTENSIONS or "/media/" in lower or lower.startswith("docprops/thumbnail"):
            result.images_remaining += 1
            result.image_details.append(f"plik w archiwum: {name}")
    for name in package.rels_names():
        for rel in package.xml(name):
            if rel_type_name(rel.get("Type", "")) in IMAGE_REL_TYPES:
                result.images_remaining += 1
                result.image_details.append(f"relacja do obrazu w {name}")
    image_tags = (qn("a:blip"), qn("v:imagedata"), qn("w:object"), qn("pic:pic"))
    for name in package.names():
        if not name.endswith(".xml"):
            continue
        root = package.xml(name)
        for element in root.iter(*image_tags):
            if element.tag == qn("a:blip") and not any(k.startswith("{" + "http://schemas.openxmlformats.org/officeDocument/2006/relationships") for k in element.attrib):
                continue
            result.images_remaining += 1
            result.image_details.append(f"element obrazu w {name}")
    if result.images_remaining:
        result.errors.append(f"Dokument nadal zawiera obrazy ({result.images_remaining}).")

    # 3. Nazwiska w treści, nagłówkach, stopkach, metadanych i nazwie pliku
    # Tekst jest sprawdzany bez względu na wielkość liter („nowaka”, „NOWAK”); surowy XML
    # (nazwy znaczników i atrybutów) – z zachowaniem wielkości liter, żeby uniknąć fałszywych trafień.
    regex = replacer.surname_regex
    exact = replacer.surname_regex_exact
    parts = text_parts(package)
    pii_texts: list[str] = []

    def check_text(location: str, text: str, describe) -> None:
        for match in regex.finditer(text):
            target = result.word_hits if replacer.is_probable_common_word(match.group(0)) else result.surname_hits
            target.append((location, describe(text, match)))

    if regex is not None:
        for part in parts:
            root = package.xml(part)
            for paragraph in root.iter(W_P):
                text = ParagraphText(paragraph).text
                if not text:
                    continue
                pii_texts.append(text)
                check_text(part, text, lambda t, m: _context(t, m.start(), m.end()))
            for instr in root.iter(W_INSTR):
                check_text(part, instr.text or "", lambda t, m: f"kod pola: {m.group(0)}")
            for element in root.iter():
                if not isinstance(element.tag, str):
                    continue
                for value in element.attrib.values():
                    for match in exact.finditer(value):
                        result.xml_surname_hits.append((part, f"atrybut: {match.group(0)}"))
        check_text("nazwa pliku", output.stem, lambda t, m: m.group(0))
        # 4. Pozostałe wewnętrzne pliki XML (metadane, ustawienia, relacje, customXml…)
        for name in package.names():
            if name in parts or not package.is_xml_name(name):
                continue
            raw = package.read_bytes(name).decode("utf-8", errors="replace")
            for match in exact.finditer(raw):
                result.xml_surname_hits.append((name, match.group(0)))
    else:
        for part in parts:
            for paragraph in package.xml(part).iter(W_P):
                text = ParagraphText(paragraph).text
                if text:
                    pii_texts.append(text)

    if result.surname_hits:
        result.errors.append(f"W dokumencie pozostały nazwiska uczestników ({len(result.surname_hits)} wystąpień).")
    if result.xml_surname_hits:
        result.errors.append(
            f"Nazwiska uczestników pozostały w wewnętrznych plikach XML ({len(result.xml_surname_hits)} wystąpień)."
        )
    if result.word_hits:
        result.warnings.append(
            f"Słowa pisane małą literą, które mogą być nazwiskami ({len(result.word_hits)}) – sprawdź, czy to "
            "zwykłe słowa: " + "; ".join(context for _, context in result.word_hits[:10])
        )

    # 5. Znaczniki czasu, liczba i kolejność wypowiedzi
    output_turns, _ = extract_turns(package.xml(package.main_part), dictionary)
    result.output_turns = len(output_turns)
    source_ts = [t.timestamp for t in source_turns]
    output_ts = [t.timestamp for t in output_turns]
    if source_ts != output_ts:
        result.timestamps_ok = False
        missing = len(set(source_ts) - set(output_ts))
        result.errors.append(
            f"Znaczniki czasu nie zgadzają się z oryginałem (oryginał: {len(source_ts)}, wynik: {len(output_ts)}"
            + (f", brakujące: {missing}" if missing else "") + ")."
        )
    output_names = [normalize_spaces(t.name) for t in output_turns]
    expected = [normalize_spaces(n) for n in expected_names]
    if len(output_turns) != len(source_turns) or output_names != expected:
        result.turns_ok = False
        result.errors.append("Liczba lub kolejność wypowiedzi różni się od oryginału.")

    # 6. Potencjalnie nierozpoznane dane osobowe
    known = set()
    for participant in replacer.participants:
        known |= set(participant.display.split())
    seen: set[str] = set()
    for text in pii_texts:
        for match in EMAIL_RE.finditer(text):
            _add_unique(result.pii_suspects, seen, f"adres e-mail: {match.group(0)}")
        for match in PESEL_RE.finditer(text):
            _add_unique(result.pii_suspects, seen, f"możliwy numer PESEL: {match.group(0)}")
        for match in PHONE_RE.finditer(text):
            _add_unique(result.pii_suspects, seen, f"możliwy numer telefonu: {match.group(0)}")
        for match in NAME_PAIR_RE.finditer(text):
            first, second = match.group(1), match.group(2)
            if second in known or first in known and second in known:
                continue
            if second.lower() in dictionary.non_name_words or dictionary.is_first_name(second):
                continue
            if _first_name_like(first, dictionary):
                _add_unique(result.pii_suspects, seen, f"możliwe imię i nazwisko: {match.group(0)}")
    if result.pii_suspects:
        result.warnings.append(
            f"Wykryto {len(result.pii_suspects)} potencjalnie nierozpoznanych danych osobowych – sprawdź je ręcznie."
        )
    return result


STATUS_SUCCESS = "success"
STATUS_WARNINGS = "warnings"
STATUS_FAILED = "failed"


def collect_warnings(report, validation: ValidationResult, participants) -> list[str]:
    """Wszystkie ostrzeżenia do raportu końcowego."""
    warnings: list[str] = list(dict.fromkeys(report.warnings))
    review = [p for p in participants if p.include and p.needs_review]
    if review:
        warnings.append(f"Osoby oznaczone do weryfikacji: {len(review)} – upewnij się, że imiona są poprawne.")
    skipped = [p for p in participants if not p.include and getattr(p, "role", "speaker") == "mentioned"]
    if skipped:
        warnings.append(
            f"Osoby wymienione w treści pozostawione bez anonimizacji (odznaczone): {len(skipped)} – "
            + ", ".join(p.original for p in skipped[:10])
        )
    if report.ambiguous_kept:
        warnings.append(
            f"Pozostawiono bez zmian {report.ambiguous_kept} niejednoznacznych wystąpień nazwisk (decyzja użytkownika)."
        )
    warnings.extend(validation.warnings)
    warnings.extend(f"   • {item}" for item in validation.pii_suspects[:30])
    if len(validation.pii_suspects) > 30:
        warnings.append(f"   • … oraz {len(validation.pii_suspects) - 30} kolejnych")
    return warnings


def overall_status(validation: ValidationResult, warnings: list[str]) -> str:
    if not validation.passed:
        return STATUS_FAILED
    if warnings:
        return STATUS_WARNINGS
    return STATUS_SUCCESS


def build_report_text(report, validation: ValidationResult, participants) -> str:
    """Raport końcowy w języku polskim (bez mapowania imion i nazwisk)."""
    from anonymizer import KIND_DESCRIPTIONS

    warnings = collect_warnings(report, validation, participants)
    stats = report.clean
    lines = [
        f"Wykryci uczestnicy: {report.participants_detected} (anonimizowani: {report.participants_anonymized})",
        f"Inne osoby wymienione w treści: {report.mentioned_detected} (anonimizowane: {report.mentioned_anonymized})",
        f"Zanonimizowane wystąpienia nazwisk: {report.total_replacements}",
    ]
    for kind, description in KIND_DESCRIPTIONS.items():
        if report.replacements.get(kind):
            lines.append(f"   – {description}: {report.replacements[kind]}")
    lines += [
        f"Usunięte obrazy: {stats.images_removed} (pliki graficzne usunięte z archiwum DOCX: {stats.media_parts_removed}"
        + (", w tym miniatura dokumentu" if stats.thumbnail_removed else "") + ")",
        f"Usunięte puste akapity/kolumny po obrazach: {stats.empty_paragraphs_removed}/{stats.empty_columns_removed}",
        f"Usunięte komentarze: {stats.comments_removed}; zaakceptowane śledzone zmiany: {stats.revisions_accepted}; "
        f"usunięte teksty alternatywne: {stats.alt_texts_removed}",
        f"Wyczyszczone pola metadanych: {len(stats.metadata_fields_cleared)}",
    ]
    if report.learned_names:
        lines.append("Imiona dopisane do Twojego słownika: " + ", ".join(report.learned_names))
    lines += [
        f"Ostrzeżenia i potencjalnie nierozpoznane dane osobowe: "
        f"{sum(1 for w in warnings if not w.startswith('   •'))} ostrzeżeń, {len(validation.pii_suspects)} podejrzanych danych",
        "",
        "Walidacja pliku wynikowego:",
    ]

    def mark(ok: bool) -> str:
        return "✔" if ok else "✖"

    lines += [
        f"  {mark(validation.opened)} Dokument DOCX jest poprawny i można go otworzyć",
        f"  {mark(validation.images_remaining == 0)} Brak osadzonych obrazów"
        + (f" (pozostało: {validation.images_remaining})" if validation.images_remaining else ""),
        f"  {mark(not validation.surname_hits)} Brak nazwisk uczestników w treści, nagłówkach, metadanych i nazwie pliku"
        + (f" (pozostało: {len(validation.surname_hits)})" if validation.surname_hits else ""),
        f"  {mark(not validation.xml_surname_hits)} Brak nazwisk w wewnętrznych plikach XML"
        + (f" (pozostało: {len(validation.xml_surname_hits)})" if validation.xml_surname_hits else ""),
        f"  {mark(validation.timestamps_ok)} Zachowane znaczniki czasu ({validation.output_turns}/{validation.source_turns})",
        f"  {mark(validation.turns_ok)} Zachowana liczba i kolejność wypowiedzi",
    ]
    if validation.errors:
        lines += ["", "Problemy wykryte podczas walidacji:"] + [f"  • {e}" for e in validation.errors]
        for location, context in (validation.surname_hits + validation.xml_surname_hits)[:20]:
            lines.append(f"     – {location}: {context}")
        for detail in validation.image_details[:10]:
            lines.append(f"     – {detail}")
    if warnings:
        lines += ["", "Ostrzeżenia:"] + [w if w.startswith("   •") else f"  • {w}" for w in warnings]
    return "\n".join(lines)


def _add_unique(target: list[str], seen: set[str], value: str) -> None:
    if value not in seen:
        seen.add(value)
        target.append(value)


def _context(text: str, start: int, end: int, width: int = 40) -> str:
    return f"…{text[max(0, start - width):start]}[{text[start:end]}]{text[end:end + width]}…"
