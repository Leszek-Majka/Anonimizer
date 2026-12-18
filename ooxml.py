"""Niskopoziomowa obsługa pakietu DOCX (Open XML).

Moduł zawiera:
* przestrzenie nazw i pomocnicze funkcje XML,
* klasę ``DocxPackage`` – widok archiwum DOCX, w którym części XML są
  parsowane leniwie, a części binarne kopiowane strumieniowo przy zapisie,
* klasę ``ParagraphText`` – model tekstu akapitu, który pozwala wyszukiwać
  i zastępować fragmenty tekstu rozbite na wiele elementów ``w:t``
  (różne przebiegi ``w:r``) bez utraty formatowania.

Wszystkie operacje są wykonywane lokalnie, w pamięci i na dysku użytkownika.
"""

from __future__ import annotations

import io
import os
import posixpath
import sys
import tempfile
import time
import zipfile
from dataclasses import dataclass
from pathlib import Path
from typing import Iterable, Iterator

from lxml import etree

NS = {
    "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "wp": "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "pic": "http://schemas.openxmlformats.org/drawingml/2006/picture",
    "v": "urn:schemas-microsoft-com:vml",
    "o": "urn:schemas-microsoft-com:office:office",
    "mc": "http://schemas.openxmlformats.org/markup-compatibility/2006",
    "w14": "http://schemas.microsoft.com/office/word/2010/wordml",
    "w15": "http://schemas.microsoft.com/office/word/2012/wordml",
    "pr": "http://schemas.openxmlformats.org/package/2006/relationships",
    "ct": "http://schemas.openxmlformats.org/package/2006/content-types",
    "cp": "http://schemas.openxmlformats.org/package/2006/metadata/core-properties",
    "dc": "http://purl.org/dc/elements/1.1/",
    "dcterms": "http://purl.org/dc/terms/",
    "ep": "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties",
    "cup": "http://schemas.openxmlformats.org/officeDocument/2006/custom-properties",
    "vt": "http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes",
}

XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"
R_NS = NS["r"]
REL_NS_PREFIX = "{" + R_NS + "}"


def qn(tag: str) -> str:
    """Zamienia ``'w:t'`` na ``'{namespace}t'``."""
    prefix, local = tag.split(":", 1)
    return "{%s}%s" % (NS[prefix], local)


def local_name(element) -> str:
    tag = element.tag
    if not isinstance(tag, str):
        return ""
    return tag.rsplit("}", 1)[-1]


W_P = qn("w:p")
W_R = qn("w:r")
W_T = qn("w:t")
W_TAB = qn("w:tab")
W_BR = qn("w:br")
W_CR = qn("w:cr")
W_NBH = qn("w:noBreakHyphen")
W_PPR = qn("w:pPr")
W_RPR = qn("w:rPr")
W_INSTR = qn("w:instrText")

# Elementy, których poddrzew nie analizujemy przy budowie tekstu akapitu.
_SKIP_SUBTREES = {
    W_PPR,
    W_RPR,
    qn("w:del"),
    qn("w:moveFrom"),
    qn("w:drawing"),
    qn("w:pict"),
    qn("w:object"),
    qn("mc:AlternateContent"),
    W_P,  # zagnieżdżone akapity (np. pola tekstowe) są przetwarzane osobno
}

_PARSER = etree.XMLParser(
    huge_tree=True,
    resolve_entities=False,
    no_network=True,
    remove_blank_text=False,
)


def parse_xml(data: bytes):
    return etree.fromstring(data, parser=_PARSER)


def serialize_xml(root) -> bytes:
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def resource_path(relative: str) -> Path:
    """Ścieżka do zasobu – działa także w pliku EXE zbudowanym przez PyInstaller."""
    base = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent))
    return base / relative


def remove_element(element) -> None:
    """Usuwa element, zachowując jego ``tail`` (tekst za elementem)."""
    parent = element.getparent()
    if parent is None:
        return
    tail = element.tail
    if tail:
        previous = element.getprevious()
        if previous is not None:
            previous.tail = (previous.tail or "") + tail
        else:
            parent.text = (parent.text or "") + tail
    parent.remove(element)


def unwrap_element(element) -> None:
    """Zastępuje element jego dziećmi (np. akceptacja ``w:ins``)."""
    parent = element.getparent()
    if parent is None:
        return
    index = parent.index(element)
    for child in list(element):
        parent.insert(index, child)
        index += 1
    remove_element(element)


# ---------------------------------------------------------------------------
# Model tekstu akapitu
# ---------------------------------------------------------------------------


@dataclass
class _Segment:
    start: int
    end: int
    element: object
    is_text: bool  # True dla w:t, False dla tabulatora / podziału wiersza itp.


class ParagraphText:
    """Tekst akapitu złożony z wielu elementów ``w:t``.

    Pozwala wykonywać zamiany na ciągłym tekście akapitu, a następnie
    odwzorować je z powrotem na poszczególne elementy XML. Zamieniany tekst
    trafia do pierwszego elementu objętego dopasowaniem, dzięki czemu
    zachowuje jego formatowanie (np. pogrubienie nazwy mówcy).
    """

    def __init__(self, paragraph) -> None:
        self.paragraph = paragraph
        self.segments: list[_Segment] = []
        parts: list[str] = []
        pos = 0
        for element in self._walk(paragraph):
            tag = element.tag
            if tag == W_T:
                value = element.text or ""
                is_text = True
            elif tag == W_TAB:
                value, is_text = "\t", False
            elif tag in (W_BR, W_CR):
                value, is_text = "\n", False
            elif tag == W_NBH:
                value, is_text = "-", False
            else:
                continue
            if not value:
                continue
            self.segments.append(_Segment(pos, pos + len(value), element, is_text))
            parts.append(value)
            pos += len(value)
        self.text = "".join(parts)

    @staticmethod
    def _walk(paragraph) -> Iterator:
        stack = list(reversed(list(paragraph)))
        while stack:
            element = stack.pop()
            tag = element.tag
            if not isinstance(tag, str):
                continue
            if tag in _SKIP_SUBTREES:
                continue
            if tag in (W_T, W_TAB, W_BR, W_CR, W_NBH):
                yield element
                continue
            children = list(element)
            if children:
                stack.extend(reversed(children))

    def lines(self) -> list[str]:
        return self.text.split("\n")

    def apply(self, replacements: Iterable[tuple[int, int, str]]) -> int:
        """Stosuje zamiany ``(start, koniec, nowy_tekst)`` liczone w ``self.text``.

        Zamiany nie mogą na siebie zachodzić. Zwraca liczbę zastosowanych zamian.
        """
        ordered = sorted(replacements, key=lambda item: item[0], reverse=True)
        applied = 0
        for start, end, new_text in ordered:
            if start >= end and not new_text:
                continue
            first = True
            for segment in self.segments:
                if segment.end <= start or segment.start >= end:
                    continue
                if not segment.is_text:
                    if start <= segment.start and segment.end <= end:
                        remove_element(segment.element)
                    continue
                element = segment.element
                current = element.text or ""
                local_start = max(start, segment.start) - segment.start
                local_end = min(end, segment.end) - segment.start
                if first:
                    updated = current[:local_start] + new_text + current[local_end:]
                    first = False
                else:
                    updated = current[:local_start] + current[local_end:]
                element.text = updated
                if updated != updated.strip() or "  " in updated:
                    element.set(XML_SPACE, "preserve")
            applied += 1
        return applied


def iter_paragraphs(root) -> Iterator:
    return root.iter(W_P)


def paragraph_plain_text(paragraph) -> str:
    return ParagraphText(paragraph).text


# ---------------------------------------------------------------------------
# Pakiet DOCX
# ---------------------------------------------------------------------------

REL_TYPE_OFFICE_DOCUMENT = "officeDocument"


def rels_path_for(part_name: str) -> str:
    directory, filename = posixpath.split(part_name)
    return posixpath.join(directory, "_rels", filename + ".rels")


def source_part_for_rels(rels_name: str) -> str:
    directory, filename = posixpath.split(rels_name)
    parent = posixpath.dirname(directory)
    return posixpath.join(parent, filename[: -len(".rels")]) if parent else filename[: -len(".rels")]


def resolve_target(source_part: str, target: str) -> str:
    if target.startswith("/"):
        return target.lstrip("/")
    base = posixpath.dirname(source_part)
    return posixpath.normpath(posixpath.join(base, target)).lstrip("/")


def rel_type_name(rel_type: str) -> str:
    return rel_type.rstrip("/").rsplit("/", 1)[-1]


class DocxError(Exception):
    """Błąd struktury dokumentu DOCX."""


class DocxPackage:
    """Widok archiwum DOCX z leniwym parsowaniem części XML."""

    def __init__(self, path: str | os.PathLike | None = None, *, data: bytes | None = None) -> None:
        """Otwiera pakiet z pliku albo z bajtów w pamięci (``data``).

        Pakiet z ``data`` nie zależy od pliku na dysku: późniejsza zmiana pliku
        źródłowego nie wpływa ani na odczyt, ani na zapis.
        """
        if data is None:
            if path is None:
                raise ValueError("Podaj ścieżkę albo dane dokumentu.")
            self.path = Path(path)
            if not self.path.is_file():
                raise DocxError(f"Nie znaleziono pliku: {self.path}")
        else:
            self.path = Path(path) if path is not None else Path("dokument.docx")
        self._data = data
        try:
            with self._open() as archive:
                self._infos = archive.infolist()
        except zipfile.BadZipFile as exc:
            raise DocxError("Plik nie jest prawidłowym dokumentem DOCX (to nie jest archiwum Open XML).") from exc
        self._names = [info.filename for info in self._infos]
        self._name_set = set(self._names)
        if "[Content_Types].xml" not in self._name_set:
            raise DocxError("Brak pliku [Content_Types].xml – dokument jest uszkodzony.")
        self._xml: dict[str, object] = {}
        self._bytes: dict[str, bytes] = {}
        self._removed: set[str] = set()
        self._modified: set[str] = set()
        self.main_part = self._find_main_part()
        if self.main_part not in self._name_set:
            raise DocxError("Dokument nie zawiera treści Word (brak word/document.xml).")

    @classmethod
    def snapshot(cls, path: str | os.PathLike) -> "DocxPackage":
        """Wczytuje cały plik do pamięci i otwiera go jako pakiet niezależny od dysku."""
        source = Path(path)
        if not source.is_file():
            raise DocxError(f"Nie znaleziono pliku: {source}")
        return cls(source, data=source.read_bytes())

    @property
    def data(self) -> bytes | None:
        return self._data

    def _open(self) -> zipfile.ZipFile:
        return zipfile.ZipFile(io.BytesIO(self._data) if self._data is not None else self.path)

    # -- informacje o częściach ------------------------------------------------
    def names(self) -> list[str]:
        return [n for n in self._names if n not in self._removed]

    def exists(self, name: str) -> bool:
        return name in self._name_set and name not in self._removed

    def is_xml_name(self, name: str) -> bool:
        lower = name.lower()
        return lower.endswith(".xml") or lower.endswith(".rels")

    def read_bytes(self, name: str) -> bytes:
        if name in self._bytes:
            return self._bytes[name]
        with self._open() as archive:
            data = archive.read(name)
        if self.is_xml_name(name):
            self._bytes[name] = data
        return data

    def xml(self, name: str):
        if name not in self._xml:
            try:
                self._xml[name] = parse_xml(self.read_bytes(name))
            except etree.XMLSyntaxError as exc:
                raise DocxError(f"Uszkodzona część XML {name}: {exc}") from exc
        return self._xml[name]

    def mark_modified(self, name: str) -> None:
        self._modified.add(name)

    def set_xml(self, name: str, root) -> None:
        self._xml[name] = root
        self._modified.add(name)

    def remove(self, name: str) -> None:
        if name in self._name_set:
            self._removed.add(name)
        self._xml.pop(name, None)
        self._modified.discard(name)

    @property
    def removed(self) -> set[str]:
        return set(self._removed)

    # -- relacje ---------------------------------------------------------------
    def _find_main_part(self) -> str:
        if "_rels/.rels" in self._name_set:
            root = self.xml("_rels/.rels")
            for rel in root:
                if rel_type_name(rel.get("Type", "")) == REL_TYPE_OFFICE_DOCUMENT:
                    return resolve_target("", rel.get("Target", ""))
        return "word/document.xml"

    def relationships(self, part_name: str) -> list:
        rels_name = rels_path_for(part_name)
        if not self.exists(rels_name):
            return []
        return list(self.xml(rels_name))

    def related_parts(self, part_name: str, type_names: Iterable[str]) -> list[str]:
        wanted = set(type_names)
        result = []
        for rel in self.relationships(part_name):
            if rel.get("TargetMode") == "External":
                continue
            if rel_type_name(rel.get("Type", "")) in wanted:
                target = resolve_target(part_name, rel.get("Target", ""))
                if self.exists(target):
                    result.append(target)
        return result

    def rels_names(self) -> list[str]:
        return [n for n in self.names() if n.endswith(".rels")]

    # -- zapis -----------------------------------------------------------------
    def to_bytes(self) -> bytes:
        """Pakiet wynikowy (z wprowadzonymi zmianami) jako bajty archiwum DOCX."""
        buffer = io.BytesIO()
        self._write(buffer)
        return buffer.getvalue()

    def save(self, output_path: str | os.PathLike) -> None:
        """Zapisuje pakiet do pliku tymczasowego, a następnie atomowo go podmienia."""
        write_bytes_atomic(output_path, self.to_bytes())

    def _write(self, stream) -> None:
        with self._open() as source, zipfile.ZipFile(
            stream, "w", compression=zipfile.ZIP_DEFLATED, allowZip64=True
        ) as target:
            for info in self._infos:
                name = info.filename
                if name in self._removed or name.endswith("/"):
                    continue
                new_info = zipfile.ZipInfo(name, date_time=(1980, 1, 1, 0, 0, 0))
                new_info.compress_type = zipfile.ZIP_DEFLATED
                new_info.external_attr = info.external_attr
                if name in self._modified and name in self._xml:
                    target.writestr(new_info, serialize_xml(self._xml[name]))
                    continue
                with source.open(info) as src, target.open(new_info, "w", force_zip64=True) as dst:
                    while True:
                        chunk = src.read(1024 * 1024)
                        if not chunk:
                            break
                        dst.write(chunk)


def write_bytes_atomic(output_path: str | os.PathLike, data: bytes) -> None:
    """Zapis przez plik tymczasowy w folderze docelowym i podmianę jednym ruchem."""
    output = Path(output_path)
    output.parent.mkdir(parents=True, exist_ok=True)
    handle, tmp_name = tempfile.mkstemp(prefix=".~anon_", suffix=".tmp", dir=str(output.parent))
    tmp_path = Path(tmp_name)
    try:
        with os.fdopen(handle, "wb") as stream:
            stream.write(data)
        _replace_with_retry(tmp_path, output)
    finally:
        if tmp_path.exists():
            try:
                tmp_path.unlink()
            except OSError:
                pass


def _replace_with_retry(source: Path, target: Path, attempts: int = 20, delay: float = 0.15) -> None:
    """os.replace odporny na chwilowe blokady pliku (antywirus, indeksowanie, podgląd w Eksploratorze).

    Jeżeli plik docelowy jest trwale zablokowany (np. otwarty w programie Word),
    po wyczerpaniu prób zgłaszany jest PermissionError.
    """
    for attempt in range(attempts):
        try:
            os.replace(source, target)
            return
        except PermissionError:
            if attempt == attempts - 1:
                raise
            time.sleep(delay)
