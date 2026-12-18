"""Eksport zanonimizowanego transkryptu do zwykłego tekstu (TXT) i Markdown.

Pliki tekstowe są przeznaczone do dalszej analizy, np. w narzędziach AI:
nie mają formatowania Worda, obrazów ani metadanych, a każda wypowiedź
zajmuje jeden blok ``[znacznik czasu] Mówca: treść``.

Tekst jest odczytywany z **zanonimizowanego** dokumentu (zapisanego pliku albo
pakietu w pamięci), więc zawiera dokładnie to, co dokument wynikowy. Eksport
obejmuje główną treść dokumentu; nagłówki, stopki i metadane są pomijane.
"""

from __future__ import annotations

import os
import re
import tempfile
from dataclasses import dataclass, field
from pathlib import Path
from typing import Iterable

from name_forms import NameDictionary
from ooxml import DocxPackage, ParagraphText, iter_paragraphs
from speaker_detector import SPEAKER_LINE_RE, match_speaker_line, match_system_message, normalize_spaces

FORMAT_TXT = "txt"
FORMAT_MD = "md"
FORMAT_LABELS = {FORMAT_TXT: "TXT", FORMAT_MD: "Markdown"}

KIND_TURN = "turn"
KIND_SYSTEM = "system"
KIND_TEXT = "text"


@dataclass
class TranscriptEntry:
    kind: str  # KIND_TURN, KIND_SYSTEM albo KIND_TEXT
    speaker: str = ""
    timestamp: str = ""
    lines: list[str] = field(default_factory=list)


@dataclass
class TranscriptText:
    """Treść transkryptu w postaci niezależnej od formatu wyjściowego."""

    header: list[str] = field(default_factory=list)  # tytuł, data, czas trwania – wiersze przed pierwszą wypowiedzią
    entries: list[TranscriptEntry] = field(default_factory=list)

    @property
    def title(self) -> str:
        return self.header[0] if self.header else ""

    @property
    def turns(self) -> list[TranscriptEntry]:
        return [entry for entry in self.entries if entry.kind == KIND_TURN]

    @property
    def speakers(self) -> list[str]:
        seen: dict[str, None] = {}
        for turn in self.turns:
            seen.setdefault(turn.speaker, None)
        return list(seen)


def _iter_lines(root) -> Iterable[str]:
    for paragraph in iter_paragraphs(root):
        text = ParagraphText(paragraph).text
        if not text:
            continue
        for line in text.split("\n"):
            line = normalize_spaces(line)
            if line:
                yield line


def _speaker_of(line: str, speaker_names: set[str] | None, dictionary: NameDictionary | None):
    """Zwraca (mówca, znacznik czasu) dla wiersza z nazwą mówcy albo ``None``.

    Gdy znane są nazwy mówców po anonimizacji, uznawane są wyłącznie one. Dzięki
    temu zdanie z treści kończące się godziną („Spotkajmy się o 10:30”) nie
    zostanie wzięte za początek nowej wypowiedzi.
    """
    if speaker_names is not None:
        match = SPEAKER_LINE_RE.match(line)
        if match and normalize_spaces(match.group("name")) in speaker_names:
            return normalize_spaces(match.group("name")), match.group("ts")
        return None
    found = match_speaker_line(line, dictionary)
    if found:
        label, timestamp = found
        return label.original, timestamp
    return None


def extract_transcript(
    root,
    speaker_names: Iterable[str] | None = None,
    dictionary: NameDictionary | None = None,
) -> TranscriptText:
    """Dzieli główną treść dokumentu na nagłówek, wypowiedzi i komunikaty systemowe."""
    names = {normalize_spaces(name) for name in speaker_names} if speaker_names is not None else None
    result = TranscriptText()
    current: TranscriptEntry | None = None
    for line in _iter_lines(root):
        speaker = _speaker_of(line, names, dictionary)
        if speaker:
            current = TranscriptEntry(KIND_TURN, speaker=speaker[0], timestamp=speaker[1])
            result.entries.append(current)
            continue
        if match_system_message(line, dictionary):
            result.entries.append(TranscriptEntry(KIND_SYSTEM, lines=[line]))
            current = None
            continue
        if current is not None:
            current.lines.append(line)
        elif not result.entries:
            result.header.append(line)
        else:
            if not result.entries[-1].kind == KIND_TEXT:
                result.entries.append(TranscriptEntry(KIND_TEXT))
            result.entries[-1].lines.append(line)
    return result


def transcript_from_package(
    package: DocxPackage, speaker_names: Iterable[str] | None = None, dictionary: NameDictionary | None = None
) -> TranscriptText:
    return extract_transcript(package.xml(package.main_part), speaker_names, dictionary)


def transcript_from_docx(
    path: str | os.PathLike, speaker_names: Iterable[str] | None = None, dictionary: NameDictionary | None = None
) -> TranscriptText:
    return transcript_from_package(DocxPackage(path), speaker_names, dictionary)


# ---------------------------------------------------------------------------
# Formatowanie
# ---------------------------------------------------------------------------


def to_txt(transcript: TranscriptText) -> str:
    """Zwykły tekst: ``[0:03] Marek N.: treść`` – jedna wypowiedź na blok."""
    blocks: list[str] = []
    if transcript.header:
        blocks.append("\n".join(transcript.header))
    for entry in transcript.entries:
        if entry.kind == KIND_TURN:
            body = "\n".join(entry.lines)
            separator = " " if body else ""
            blocks.append(f"[{entry.timestamp}] {entry.speaker}:{separator}{body}")
        elif entry.kind == KIND_SYSTEM:
            blocks.append(f"({entry.lines[0]})")
        else:
            blocks.append("\n".join(entry.lines))
    return "\n\n".join(blocks) + "\n"


_MD_INLINE_RE = re.compile(r"([\\`*_\[\]<>|])")
_MD_LINE_START_RE = re.compile(r"^(\s*)([#>+\-=]|\d+[.)])(?=\s|$)")


def _md_inline(text: str) -> str:
    return _MD_INLINE_RE.sub(r"\\\1", text)


def _md_line(text: str) -> str:
    """Treść wiersza bezpieczna dla Markdown (bez przypadkowych nagłówków, list i pogrubień)."""
    return _MD_LINE_START_RE.sub(lambda m: m.group(1) + "\\" + m.group(2), _md_inline(text))


def to_markdown(transcript: TranscriptText) -> str:
    """Markdown: tytuł jako nagłówek, każda wypowiedź jako ``**Mówca** (0:03): treść``."""
    blocks: list[str] = []
    header = list(transcript.header)
    if header:
        blocks.append("# " + _md_inline(header.pop(0)))
    if header:
        blocks.append("  \n".join(_md_line(line) for line in header))
    if transcript.entries:
        blocks.append("## Transkrypcja")
    for entry in transcript.entries:
        if entry.kind == KIND_TURN:
            lead = f"**{_md_inline(entry.speaker)}** ({entry.timestamp}):"
            body = "  \n".join(_md_line(line) for line in entry.lines)
            blocks.append(f"{lead} {body}" if body else lead)
        elif entry.kind == KIND_SYSTEM:
            blocks.append(f"*{_md_inline(entry.lines[0])}*")
        else:
            blocks.append("  \n".join(_md_line(line) for line in entry.lines))
    return "\n\n".join(blocks) + "\n"


def render(transcript: TranscriptText, fmt: str) -> str:
    if fmt == FORMAT_TXT:
        return to_txt(transcript)
    if fmt == FORMAT_MD:
        return to_markdown(transcript)
    raise ValueError(f"Nieznany format eksportu: {fmt}")


# ---------------------------------------------------------------------------
# Zapis
# ---------------------------------------------------------------------------


def export_path(docx_output: str | os.PathLike, fmt: str) -> Path:
    """``wynik_ANON.docx`` → ``wynik_ANON.txt`` / ``wynik_ANON.md`` w tym samym folderze."""
    return Path(docx_output).with_suffix("." + fmt)


def export_paths(docx_output: str | os.PathLike, formats: Iterable[str]) -> list[Path]:
    return [export_path(docx_output, fmt) for fmt in formats]


def write_text_atomic(path: str | os.PathLike, content: str) -> None:
    """Zapis przez plik tymczasowy w folderze docelowym i podmianę jednym ruchem.

    UTF-8 z BOM, żeby Notatnik i Excel w starszych Windows poprawnie pokazały
    polskie znaki; narzędzia AI i edytory Markdown ignorują BOM.
    """
    target = Path(path)
    handle, temp_name = tempfile.mkstemp(prefix="~anon_", suffix=".tmp", dir=target.parent)
    try:
        with os.fdopen(handle, "w", encoding="utf-8-sig", newline="\r\n") as stream:
            stream.write(content)
        os.replace(temp_name, target)
    finally:
        if os.path.exists(temp_name):
            os.remove(temp_name)


def export_transcript(
    transcript: TranscriptText, docx_output: str | os.PathLike, formats: Iterable[str]
) -> list[Path]:
    """Zapisuje transkrypt w wybranych formatach obok dokumentu wynikowego."""
    written = []
    for fmt in formats:
        path = export_path(docx_output, fmt)
        write_text_atomic(path, render(transcript, fmt))
        written.append(path)
    return written
