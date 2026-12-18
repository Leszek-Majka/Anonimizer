"""Generator syntetycznych transkryptów imitujących eksport z Microsoft Teams.

Wszystkie dane są fikcyjne. Dokumenty zawierają:
* zdjęcia profilowe (awatary PNG) przy każdej wypowiedzi,
* nazwy uczestników rozbite na kilka fragmentów tekstu XML (osobne przebiegi),
* znaczniki czasu w formatach M:SS, MM:SS i H:MM:SS,
* komunikaty o rozpoczęciu i zatrzymaniu transkrypcji,
* nazwiska w treści wypowiedzi, nagłówku, stopce i metadanych,
* komentarz, śledzone zmiany, tekst alternatywny obrazów i miniaturę dokumentu.

Uruchomienie ``python tests/sample_factory.py`` zapisuje przykładowe pliki
w katalogu ``samples/``.
"""

from __future__ import annotations

import io
import struct
import sys
import zipfile
import zlib
from pathlib import Path

from docx import Document
from docx.enum.text import WD_BREAK
from docx.shared import Inches, Pt
from lxml import etree

ROOT = Path(__file__).resolve().parent.parent
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

# (nazwa mówcy, znacznik czasu, treść wypowiedzi)
BASIC_ENTRIES = [
    ("Nowak Marek", "0:03", "Przejdźmy do omówienia matrycy atrybutów."),
    ("Anna Kowalska", "0:15", "Mam kilka uwag dotyczących klasyfikacji."),
    ("Nowak Marek", "0:24", "Dobrze, omówmy je po kolei."),
    ("Wiśniewski Piotr", "1:02:15", "Zgadzam się z tym rozwiązaniem."),
]

RICH_ENTRIES = [
    ("Nowak Marek", "0:03", "Przejdźmy do omówienia matrycy atrybutów."),
    ("Anna Kowalska", "0:15", "Mam kilka uwag dotyczących klasyfikacji. Pan Nowak wysłał wczoraj nową wersję."),
    ("Nowak Marek", "0:24", "Dobrze, omówmy je po kolei. Anna Kowalska przygotowała zestawienie."),
    ("Wiśniewski Piotr", "1:15", "Przekażę uwagi Markowi Nowakowi i pani Kowalskiej jeszcze dziś."),
    ("Anna Maria Zielińska-Kaczmarek", "2:40", "Rozmawiałam z Wiśniewskim, potwierdził termin."),
    ("John Smith", "10:05", "I agree. Smith will send the summary to Anna Maria Zielińska-Kaczmarek."),
    ("Kasia", "12:45", "Czy Zielińska-Kaczmarek ma dostęp do repozytorium?"),
    ("Kowalczyk-Nowicka Ewa", "25:30", "Tak, Ewa Kowalczyk-Nowicka nadała uprawnienia. Zapytajcie Kowalczyk-Nowicką o szczegóły."),
    ("Oleksandr Kovalenko", "45:12", "Kovalenko potwierdza. Wyślę opis do Smitha."),
    ("Wilk Tomasz", "59:59", "Wilk to też nazwa naszego modułu, a firma Nowak Consulting jest dostawcą."),
    ("Wiśniewski Piotr", "1:02:15", "Zgadzam się z tym rozwiązaniem. Tomasz Wilk zamknie temat."),
]


def make_png(rgb: tuple[int, int, int], size: int = 16) -> bytes:
    """Tworzy mały obraz PNG (awatar) bez zewnętrznych bibliotek."""
    raw = b"".join(b"\x00" + bytes(rgb) * size for _ in range(size))

    def chunk(tag: bytes, data: bytes) -> bytes:
        return struct.pack(">I", len(data)) + tag + data + struct.pack(">I", zlib.crc32(tag + data) & 0xFFFFFFFF)

    header = struct.pack(">IIBBBBB", size, size, 8, 2, 0, 0, 0)
    return b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", header) + chunk(b"IDAT", zlib.compress(raw)) + chunk(b"IEND", b"")


MENTION_ENTRIES = [
    ("Nowak Marek", "0:03", "Wczoraj rozmawiałem z Janem Zielińskim i z panią Brzozowską. Zieliński obiecał odpowiedź."),
    ("Anna Kowalska", "0:15", "Dzwoniła Katarzyna Lewandowska, a pan Mazurek potwierdził. Przekażę to Markowi Nowakowi."),
    ("Wiśniewski Piotr", "0:40", "Spotkanie z Ewą Dąbrowską-Kubiak. Zapytaj Lewandowską o termin."),
    ("Nowak Marek", "1:02", "Dobrze, to ja jeszcze dopytam Bożydara Kamińskiego z działu prawnego."),
]

_COLORS = [(200, 60, 60), (60, 140, 200), (60, 170, 90), (180, 120, 40), (120, 70, 160), (90, 90, 90)]


def _split_fragments(text: str) -> list[str]:
    """Dzieli tekst na kilka fragmentów, aby zasymulować rozbicie na przebiegi XML."""
    if len(text) < 6:
        return [text]
    a = max(1, len(text) // 3)
    b = max(a + 1, 2 * len(text) // 3)
    return [text[:a], text[a:b], text[b:]]


def build_transcript(
    path: str | Path,
    entries: list[tuple[str, str, str]] | None = None,
    *,
    title: str = "Spotkanie projektowe – omówienie matrycy atrybutów",
    table_layout: bool = False,
    extras: bool = True,
    starter: str = "Nowak Marek",
) -> Path:
    """Buduje syntetyczny transkrypt Teams i zapisuje go jako DOCX."""
    entries = entries if entries is not None else BASIC_ENTRIES
    path = Path(path)
    doc = Document()
    style = doc.styles["Normal"]
    style.font.name = "Segoe UI"
    style.font.size = Pt(10)

    section = doc.sections[0]
    if extras:
        section.header.paragraphs[0].text = f"Transkrypcja – organizator: {starter}"
        section.footer.paragraphs[0].text = "Przygotowała: Anna Kowalska"

    doc.add_heading(title, level=1)
    doc.add_paragraph("16 grudnia 2025, 10:00")
    doc.add_paragraph("1 godz. 2 min 15 s")
    doc.add_paragraph(f"{starter} rozpoczęto transkrypcję")

    colors: dict[str, tuple[int, int, int]] = {}
    avatars = {}
    for index, (name, timestamp, text) in enumerate(entries):
        color = colors.setdefault(name, _COLORS[len(colors) % len(_COLORS)])
        avatar = avatars.setdefault(name, make_png(color))
        if table_layout:
            table = doc.add_table(rows=1, cols=2)
            cell_avatar, cell_text = table.rows[0].cells
            cell_avatar.paragraphs[0].add_run().add_picture(io.BytesIO(avatar), width=Inches(0.3))
            label = cell_text.paragraphs[0]
            for fragment in _split_fragments(name):
                label.add_run(fragment).bold = True
            label.add_run(f"   {timestamp}")
            cell_text.add_paragraph(text)
        else:
            label = doc.add_paragraph()
            label.add_run().add_picture(io.BytesIO(avatar), width=Inches(0.3))
            label.add_run("  ")
            for fragment in _split_fragments(name):
                label.add_run(fragment).bold = True
            label.add_run(f"   {timestamp}")
            content = doc.add_paragraph(text)
            if extras and index == 1:
                doc.add_comment(content.runs, text="Sprawdzić klasyfikację – Wiśniewski Piotr", author="Piotr Wiśniewski",
                                initials="PW")
    doc.add_paragraph(f"{starter} zatrzymano transkrypcję")

    core = doc.core_properties
    core.author = "Anna Kowalska"
    core.last_modified_by = "Nowak Marek"
    core.title = f"{title} – {starter}"
    core.subject = "Transkrypcja spotkania z udziałem Piotr Wiśniewski"
    core.keywords = "Nowak, Kowalska, transkrypcja"
    core.comments = "Notatki przygotowała Anna Kowalska"
    doc.save(path)

    if extras:
        _post_process(path)
    return path


def _post_process(path: Path) -> None:
    """Dodaje elementy, których python-docx nie tworzy: śledzone zmiany, miniaturę, alt-tekst, firmę."""
    with zipfile.ZipFile(path) as archive:
        items = [(info, archive.read(info.filename)) for info in archive.infolist()]
    output = []
    for info, data in items:
        if info.filename == "word/document.xml":
            root = etree.fromstring(data)
            body = root.find(f"{{{W}}}body")
            for doc_pr in root.iter("{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}docPr"):
                doc_pr.set("descr", "Zdjęcie profilowe: Nowak Marek")
            revision = etree.fromstring(
                f'<w:p xmlns:w="{W}"><w:r><w:t xml:space="preserve">Uzupełnienie: </w:t></w:r>'
                f'<w:ins w:id="9001" w:author="Anna Kowalska" w:date="2025-12-16T10:30:00Z"><w:r>'
                f'<w:t xml:space="preserve">dodajmy to do notatki</w:t></w:r></w:ins>'
                f'<w:del w:id="9002" w:author="Nowak Marek" w:date="2025-12-16T10:31:00Z"><w:r>'
                f'<w:delText xml:space="preserve"> i usuńmy wzmiankę o Kowalskiej</w:delText></w:r></w:del></w:p>'
            )
            body.insert(len(body) - 2, revision)
            data = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
        elif info.filename == "_rels/.rels":
            root = etree.fromstring(data)
            rel = etree.SubElement(root, "{http://schemas.openxmlformats.org/package/2006/relationships}Relationship")
            rel.set("Id", "rIdThumb")
            rel.set("Type", "http://schemas.openxmlformats.org/package/2006/relationships/metadata/thumbnail")
            rel.set("Target", "docProps/thumbnail.png")
            data = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
        elif info.filename == "docProps/app.xml":
            text = data.decode("utf-8")
            if "<Company>" not in text:
                text = text.replace("</Properties>", "<Company>Kowalska i Wspólnicy</Company><Manager>Nowak Marek</Manager></Properties>")
            data = text.encode("utf-8")
        elif info.filename == "[Content_Types].xml":
            text = data.decode("utf-8")
            if 'Extension="png"' not in text:
                text = text.replace("<Default ", '<Default Extension="png" ContentType="image/png"/><Default ', 1)
            data = text.encode("utf-8")
        output.append((info.filename, data))
    output.append(("docProps/thumbnail.png", make_png((10, 10, 10), 32)))
    with zipfile.ZipFile(path, "w", compression=zipfile.ZIP_DEFLATED) as archive:
        for name, data in output:
            archive.writestr(name, data)


def build_large_transcript(path: str | Path, utterances: int = 2000) -> Path:
    """Długi transkrypt (setki stron, tysiące awatarów) do testów wydajności."""
    speakers = ["Nowak Marek", "Anna Kowalska", "Wiśniewski Piotr", "Ewa Zielińska", "Kamiński Tomasz"]
    entries = []
    for i in range(utterances):
        seconds = 3 + i * 7
        h, rem = divmod(seconds, 3600)
        m, s = divmod(rem, 60)
        timestamp = f"{h}:{m:02d}:{s:02d}" if h else f"{m}:{s:02d}"
        speaker = speakers[i % len(speakers)]
        text = (f"Wypowiedź numer {i}. Omawiamy punkt {i % 17} harmonogramu; "
                f"jak wspomniał Wiśniewski, trzeba to uzgodnić z panią Kowalską.")
        entries.append((speaker, timestamp, text))
    return build_transcript(path, entries, extras=False)


def generate_samples(directory: str | Path) -> list[Path]:
    directory = Path(directory)
    directory.mkdir(parents=True, exist_ok=True)
    return [
        build_transcript(directory / "Spotkanie projektowe - Nowak Marek - transkrypcja.docx", BASIC_ENTRIES),
        build_transcript(directory / "Warsztat klasyfikacji - transkrypcja.docx", RICH_ENTRIES),
        build_transcript(directory / "Spotkanie w układzie tabeli - transkrypcja.docx", RICH_ENTRIES[:5],
                         table_layout=True),
        build_transcript(directory / "Spotkanie z osobami spoza zespołu - transkrypcja.docx", MENTION_ENTRIES),
    ]


if __name__ == "__main__":
    for file in generate_samples(ROOT / "samples"):
        print(f"Utworzono: {file}")
