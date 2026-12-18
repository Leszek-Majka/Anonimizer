"""Czyszczenie struktury dokumentu DOCX.

* usuwanie zdjęć profilowych, awatarów i innych osadzonych obrazów
  (z widoku dokumentu oraz z wewnętrznej struktury archiwum),
* usuwanie pustych akapitów i kolumn tabel powstałych po usunięciu obrazów,
* usuwanie relacji do obrazów, miniatury dokumentu i nieużywanych zasobów,
* usuwanie tekstów alternatywnych,
* usuwanie komentarzy i akceptacja śledzonych zmian (bez danych autorów),
* czyszczenie metadanych (autor, osoba ostatnio edytująca, firma, menedżer).
"""

from __future__ import annotations

import posixpath
from dataclasses import dataclass, field
from typing import Callable

from ooxml import (
    NS,
    R_NS,
    W_P,
    W_R,
    W_T,
    W_TAB,
    W_BR,
    W_CR,
    W_PPR,
    W_RPR,
    DocxPackage,
    ParagraphText,
    local_name,
    qn,
    rel_type_name,
    rels_path_for,
    remove_element,
    resolve_target,
    source_part_for_rels,
    unwrap_element,
)

IMAGE_REL_TYPES = {"image", "hdphoto", "oleObject", "package", "video", "audio", "media", "thumbnail"}
COMMENT_REL_TYPES = {"comments", "commentsExtended", "commentsIds", "commentsExtensible", "people"}
SETTINGS_REMOVABLE_REL_TYPES = {"attachedTemplate", "mailMergeSource", "mailMergeHeaderSource", "recipientData"}
TEXT_PART_REL_TYPES = {"header", "footer", "footnotes", "endnotes"}
IMAGE_EXTENSIONS = {
    "png", "jpg", "jpeg", "gif", "bmp", "tif", "tiff", "emf", "wmf", "svg", "ico", "jfif", "webp", "wdp", "jxr",
}

_REVISION_REMOVE = {
    qn("w:rPrChange"), qn("w:pPrChange"), qn("w:sectPrChange"), qn("w:tblPrChange"), qn("w:tblPrExChange"),
    qn("w:trPrChange"), qn("w:tcPrChange"), qn("w:tblGridChange"), qn("w:numberingChange"),
    qn("w:moveFromRangeStart"), qn("w:moveFromRangeEnd"), qn("w:moveToRangeStart"), qn("w:moveToRangeEnd"),
    qn("w:customXmlInsRangeStart"), qn("w:customXmlInsRangeEnd"), qn("w:customXmlDelRangeStart"),
    qn("w:customXmlDelRangeEnd"), qn("w:customXmlMoveFromRangeStart"), qn("w:customXmlMoveFromRangeEnd"),
    qn("w:customXmlMoveToRangeStart"), qn("w:customXmlMoveToRangeEnd"), qn("w:cellIns"), qn("w:cellMerge"),
}
_INS = qn("w:ins")
_DEL = qn("w:del")
_MOVE_TO = qn("w:moveTo")
_MOVE_FROM = qn("w:moveFrom")
_DRAWING = qn("w:drawing")
_PICT = qn("w:pict")
_OBJECT = qn("w:object")
_ALT_CONTENT = qn("mc:AlternateContent")
_BLIP = qn("a:blip")
_IMAGEDATA = qn("v:imagedata")
_TC = qn("w:tc")
_TR = qn("w:tr")
_TBL = qn("w:tbl")
_SECT_PR = qn("w:sectPr")
_BOOKMARKS = {qn("w:bookmarkStart"), qn("w:bookmarkEnd")}


@dataclass
class CleanStats:
    images_removed: int = 0
    media_parts_removed: int = 0
    image_relationships_removed: int = 0
    empty_paragraphs_removed: int = 0
    empty_columns_removed: int = 0
    alt_texts_removed: int = 0
    comments_removed: int = 0
    revisions_accepted: int = 0
    thumbnail_removed: bool = False
    metadata_fields_cleared: list[str] = field(default_factory=list)
    removed_parts: list[str] = field(default_factory=list)


# ---------------------------------------------------------------------------
# Czyszczenie pojedynczej części tekstowej (document/header/footer/...)
# ---------------------------------------------------------------------------


def _contains_picture(element) -> bool:
    for node in element.iter():
        tag = node.tag
        if not isinstance(tag, str):
            continue
        if tag in (_BLIP, _IMAGEDATA) or local_name(node) == "pic":
            return True
        if tag == qn("o:OLEObject"):
            return True
    return False


def _nearest_paragraph(element):
    node = element.getparent()
    while node is not None and node.tag != W_P:
        node = node.getparent()
    return node


def _has_text_before(paragraph, target) -> bool:
    for node in paragraph.iter():
        if node is target:
            return False
        if node.tag == W_T and node.text and node.text.strip():
            return True
    return False


def accept_revisions(root, stats: CleanStats) -> None:
    """Akceptuje śledzone zmiany: wstawienia zostają, usunięcia znikają, autorzy znikają."""
    for element in list(root.iter(_DEL, _MOVE_FROM)):
        if element.getparent() is None:
            continue
        parent_tag = element.getparent().tag
        if parent_tag == W_RPR or parent_tag == qn("w:trPr"):
            if parent_tag == qn("w:trPr") and element.tag == _DEL:
                row = element.getparent().getparent()
                if row is not None and row.tag == _TR and row.getparent() is not None:
                    remove_element(row)
                    stats.revisions_accepted += 1
                    continue
            remove_element(element)
        else:
            remove_element(element)
        stats.revisions_accepted += 1
    for element in list(root.iter(_INS, _MOVE_TO)):
        if element.getparent() is None:
            continue
        parent_tag = element.getparent().tag
        if parent_tag in (W_RPR, qn("w:trPr"), qn("w:tcPr")):
            remove_element(element)
        else:
            unwrap_element(element)
        stats.revisions_accepted += 1
    for element in list(root.iter(*_REVISION_REMOVE)):
        if element.getparent() is not None:
            remove_element(element)
            stats.revisions_accepted += 1
    for element in list(root.iter(qn("w:delText"))):
        run = element.getparent()
        remove_element(element)
        if run is not None and run.tag == W_R and all(child.tag == W_RPR for child in run):
            remove_element(run)


def remove_comment_markers(root, stats: CleanStats) -> None:
    for element in list(root.iter(qn("w:commentRangeStart"), qn("w:commentRangeEnd"))):
        remove_element(element)
    for element in list(root.iter(qn("w:commentReference"))):
        run = element.getparent()
        remove_element(element)
        stats.comments_removed += 1
        if run is not None and run.tag == W_R and all(child.tag == W_RPR for child in run):
            remove_element(run)


def _strip_leading_whitespace(paragraph) -> None:
    """Usuwa tabulatory, podziały wiersza i spacje pozostałe na początku akapitu po obrazie."""
    for node in list(ParagraphText._walk(paragraph)):
        if node.tag not in (W_T, W_TAB, W_BR, W_CR):
            return
        if node.tag in (W_TAB, W_BR, W_CR):
            if node.tag == W_BR and node.get(qn("w:type")) == "page":
                return
            remove_element(node)
            continue
        text = node.text or ""
        stripped = text.lstrip(" \u00A0\t")
        if stripped:
            node.text = stripped
            return
        node.text = ""


def _paragraph_is_empty(paragraph) -> bool:
    for node in paragraph.iter():
        tag = node.tag
        if not isinstance(tag, str) or node is paragraph:
            continue
        if tag == W_T and node.text and node.text.strip():
            return False
        if tag in (_DRAWING, _PICT, _OBJECT, _ALT_CONTENT, qn("w:fldChar"), qn("w:fldSimple"), qn("w:sym")):
            return False
        if tag in (qn("w:footnoteReference"), qn("w:endnoteReference")):
            return False
        if tag in _BOOKMARKS or tag == _SECT_PR:
            return False
        if tag == W_BR and node.get(qn("w:type")) == "page":
            return False
    return True


def _remove_empty_runs(paragraph) -> None:
    for run in list(paragraph.iter(W_R)):
        if all(child.tag == W_RPR for child in run):
            remove_element(run)


def _can_remove_paragraph(paragraph) -> bool:
    parent = paragraph.getparent()
    if parent is None:
        return False
    siblings = [child for child in parent if child.tag in (W_P, _TBL)]
    if len(siblings) <= 1:
        return False  # komórka tabeli / nagłówek musi zawierać co najmniej jeden akapit
    ppr = paragraph.find(W_PPR)
    if ppr is not None and ppr.find(_SECT_PR) is not None:
        return False
    if parent.tag == qn("w:body"):
        body_paragraphs = [c for c in parent if c.tag == W_P]
        if body_paragraphs and body_paragraphs[-1] is paragraph and parent[-1].tag == _SECT_PR:
            return len(body_paragraphs) > 1
    return True


def remove_images(root, stats: CleanStats) -> set:
    """Usuwa obrazy z części XML. Zwraca zbiór akapitów, w których usunięto obraz."""
    touched: set = set()
    leading: set = set()

    def _remove(element) -> None:
        paragraph = _nearest_paragraph(element)
        if paragraph is not None:
            touched.add(paragraph)
            if not _has_text_before(paragraph, element):
                leading.add(paragraph)
        for node in element.iter():
            if isinstance(node.tag, str) and local_name(node) in ("docPr", "cNvPr") \
                    and (node.get("descr") or node.get("title")):
                stats.alt_texts_removed += 1
        remove_element(element)
        stats.images_removed += 1

    for element in list(root.iter(_ALT_CONTENT)):
        if element.getparent() is not None and _contains_picture(element):
            _remove(element)
    for element in list(root.iter(_DRAWING)):
        if element.getparent() is not None and _contains_picture(element):
            _remove(element)
    for element in list(root.iter(_PICT)):
        if element.getparent() is not None and _contains_picture(element):
            _remove(element)
    for element in list(root.iter(_OBJECT)):
        if element.getparent() is not None:
            _remove(element)
    # Obrazkowe punktory list (numbering.xml)
    for element in list(root.iter(qn("w:numPicBullet"), qn("w:lvlPicBulletId"))):
        remove_element(element)
        stats.images_removed += 1 if element.tag == qn("w:numPicBullet") else 0
    # Tło strony z obrazem
    for fill in root.iter(qn("v:fill")):
        for attr in list(fill.attrib):
            if attr.startswith("{" + R_NS + "}") or attr.startswith("{" + NS["o"] + "}"):
                del fill.attrib[attr]

    for paragraph in touched:
        if paragraph.getparent() is None:
            continue
        _remove_empty_runs(paragraph)
        if paragraph in leading:
            _strip_leading_whitespace(paragraph)
        if _paragraph_is_empty(paragraph) and _can_remove_paragraph(paragraph):
            cell = paragraph.getparent() if paragraph.getparent().tag == _TC else None
            remove_element(paragraph)
            stats.empty_paragraphs_removed += 1
            if cell is not None:
                cell.set("_anon_image_cell", "1")
        elif _paragraph_is_empty(paragraph) and paragraph.getparent().tag == _TC:
            paragraph.getparent().set("_anon_image_cell", "1")
    _remove_empty_image_columns(root, stats)
    return touched


def _cell_is_empty(cell) -> bool:
    for paragraph in cell.iter(W_P):
        if not _paragraph_is_empty(paragraph):
            return False
    return cell.find(".//" + _TBL) is None


def _remove_empty_image_columns(root, stats: CleanStats) -> None:
    """Usuwa kolumny tabel, które zawierały wyłącznie obrazy (np. awatary)."""
    for table in root.iter(_TBL):
        rows = [row for row in table if row.tag == _TR]
        if not rows:
            continue
        grid = table.find(qn("w:tblGrid"))
        cells_by_row = [[c for c in row if c.tag == _TC] for row in rows]
        if any(c.find(".//" + qn("w:gridSpan")) is not None or c.find(".//" + qn("w:vMerge")) is not None
               for cells in cells_by_row for c in cells):
            continue
        widths = {len(cells) for cells in cells_by_row}
        if len(widths) != 1:
            continue
        column_count = widths.pop()
        if column_count < 2:
            continue
        for col in reversed(range(column_count)):
            column = [cells[col] for cells in cells_by_row]
            if not any(c.get("_anon_image_cell") for c in column):
                continue
            if not all(_cell_is_empty(c) for c in column):
                continue
            for cell in column:
                remove_element(cell)
            if grid is not None:
                grid_cols = [g for g in grid if g.tag == qn("w:gridCol")]
                if col < len(grid_cols):
                    remove_element(grid_cols[col])
            stats.empty_columns_removed += 1
            cells_by_row = [[c for c in row if c.tag == _TC] for row in rows]
            column_count -= 1
            if column_count < 2:
                break
    for cell in root.iter(_TC):
        if "_anon_image_cell" in cell.attrib:
            del cell.attrib["_anon_image_cell"]


def remove_alt_texts(root, stats: CleanStats) -> None:
    for node in root.iter():
        if not isinstance(node.tag, str):
            continue
        name = local_name(node)
        if name in ("docPr", "cNvPr"):
            for attr in ("descr", "title"):
                if attr in node.attrib:
                    del node.attrib[attr]
                    stats.alt_texts_removed += 1
        elif node.tag.startswith("{" + NS["v"] + "}") and "alt" in node.attrib:
            del node.attrib["alt"]
            stats.alt_texts_removed += 1
    for node in list(root.iter(qn("w:tblCaption"), qn("w:tblDescription"))):
        remove_element(node)
        stats.alt_texts_removed += 1


def clean_text_part(root, stats: CleanStats) -> None:
    """Pełne czyszczenie części tekstowej dokumentu (bez zamiany nazwisk)."""
    accept_revisions(root, stats)
    remove_comment_markers(root, stats)
    remove_images(root, stats)
    remove_alt_texts(root, stats)


# ---------------------------------------------------------------------------
# Czyszczenie na poziomie pakietu
# ---------------------------------------------------------------------------


def text_parts(package: DocxPackage) -> list[str]:
    """Części zawierające tekst dokumentu: treść główna, nagłówki, stopki, przypisy."""
    parts = [package.main_part]
    for part in package.related_parts(package.main_part, TEXT_PART_REL_TYPES):
        if part not in parts:
            parts.append(part)
    return parts


def _references_in(root) -> set[str]:
    refs = set()
    prefix = "{" + R_NS + "}"
    for node in root.iter():
        if not isinstance(node.tag, str):
            continue
        for attr, value in node.attrib.items():
            if attr.startswith(prefix):
                refs.add(value)
    return refs


def _strip_dangling_references(root, removed_ids: set[str]) -> None:
    prefix = "{" + R_NS + "}"
    for node in list(root.iter()):
        if not isinstance(node.tag, str) or node.getparent() is None and node is not root:
            continue
        for attr, value in list(node.attrib.items()):
            if attr.startswith(prefix) and value in removed_ids:
                if node.tag in (_IMAGEDATA, qn("o:OLEObject")):
                    remove_element(node)
                    break
                del node.attrib[attr]


def clean_package_structure(package: DocxPackage, stats: CleanStats) -> None:
    """Usuwa obrazy, komentarze, miniatury i zbędne zasoby z archiwum DOCX.

    Należy wywołać po wyczyszczeniu części tekstowych (``clean_text_part``).
    """
    removed_targets: set[str] = set()

    # 1. Relacje do obrazów, komentarzy i szablonów
    for rels_name in package.rels_names():
        source = source_part_for_rels(rels_name) if rels_name != "_rels/.rels" else ""
        if source and not package.exists(source):
            continue
        rels_root = package.xml(rels_name)
        source_root = package.xml(source) if source and source.endswith(".xml") else None
        still_referenced = _references_in(source_root) if source_root is not None else set()
        removed_ids: set[str] = set()
        for rel in list(rels_root):
            type_name = rel_type_name(rel.get("Type", ""))
            rel_id = rel.get("Id", "")
            target = rel.get("Target", "")
            external = rel.get("TargetMode") == "External"
            target_part = None if external else resolve_target(source, target)
            remove = False
            if type_name in COMMENT_REL_TYPES:
                remove = True
            elif type_name in IMAGE_REL_TYPES:
                remove = True
                if type_name == "image":
                    stats.image_relationships_removed += 1
                if type_name == "thumbnail":
                    stats.thumbnail_removed = True
            elif type_name in SETTINGS_REMOVABLE_REL_TYPES:
                remove = True
            elif target_part and target_part.rsplit(".", 1)[-1].lower() in IMAGE_EXTENSIONS:
                remove = True
                stats.image_relationships_removed += 1
            if remove:
                rels_root.remove(rel)
                removed_ids.add(rel_id)
                if target_part:
                    removed_targets.add(target_part)
        if removed_ids:
            package.mark_modified(rels_name)
            if source_root is not None and removed_ids & still_referenced:
                _strip_dangling_references(source_root, removed_ids)
                package.mark_modified(source)

    # 2. Usuń części docelowe, do których nie prowadzi już żadna relacja
    remaining_targets: set[str] = set()
    for rels_name in package.rels_names():
        source = source_part_for_rels(rels_name) if rels_name != "_rels/.rels" else ""
        for rel in package.xml(rels_name):
            if rel.get("TargetMode") != "External":
                remaining_targets.add(resolve_target(source, rel.get("Target", "")))
    for name in package.names():
        lower = name.lower()
        extension = lower.rsplit(".", 1)[-1] if "." in lower else ""
        is_media = "/media/" in lower or lower.startswith("media/") or extension in IMAGE_EXTENSIONS
        is_embedding = "/embeddings/" in lower
        is_thumbnail = lower.startswith("docprops/thumbnail")
        if (name in removed_targets and name not in remaining_targets) or (
            (is_media or is_embedding or is_thumbnail) and name not in remaining_targets
        ):
            if name.endswith(".rels"):
                continue
            package.remove(name)
            stats.removed_parts.append(name)
            if is_media or is_thumbnail:
                stats.media_parts_removed += 1
            if is_thumbnail:
                stats.thumbnail_removed = True
            rels_of_removed = rels_path_for(name)
            if package.exists(rels_of_removed):
                package.remove(rels_of_removed)

    # 3. [Content_Types].xml
    _fix_content_types(package)

    # 4. settings.xml – szablon (ścieżka użytkownika), korespondencja seryjna, śledzenie zmian
    settings_parts = package.related_parts(package.main_part, {"settings"})
    for settings in settings_parts:
        root = package.xml(settings)
        changed = False
        for tag in ("w:attachedTemplate", "w:mailMerge", "w:trackRevisions", "w:removePersonalInformation"):
            for element in list(root.iter(qn(tag))):
                remove_element(element)
                changed = True
        if changed:
            package.mark_modified(settings)


def _fix_content_types(package: DocxPackage) -> None:
    name = "[Content_Types].xml"
    root = package.xml(name)
    existing = set(package.names())
    extensions = {n.rsplit(".", 1)[-1].lower() for n in existing if "." in n.rsplit("/", 1)[-1]}
    for element in list(root):
        tag = local_name(element)
        if tag == "Override":
            part = element.get("PartName", "").lstrip("/")
            if part not in existing:
                root.remove(element)
        elif tag == "Default":
            extension = element.get("Extension", "").lower()
            content_type = element.get("ContentType", "")
            if extension in ("rels", "xml"):
                continue
            if extension not in extensions and (content_type.startswith("image/") or extension in IMAGE_EXTENSIONS):
                root.remove(element)
    package.mark_modified(name)


# ---------------------------------------------------------------------------
# Metadane
# ---------------------------------------------------------------------------

_PERSONAL_PROPERTY_HINTS = (
    "author", "autor", "owner", "właściciel", "wlasciciel", "editor", "edytor", "creator", "setby",
    "manager", "menedżer", "user", "person", "osoba", "email", "e-mail", "mail", "login", "upn",
)


def clean_metadata(package: DocxPackage, anonymize_text: Callable[[str, str], str], stats: CleanStats) -> None:
    """Czyści metadane dokumentu.

    ``anonymize_text(tekst, klucz)`` zastępuje nazwiska w polach tekstowych
    (tytuł, temat, słowa kluczowe), które zachowujemy.
    """
    core = "docProps/core.xml"
    if package.exists(core):
        root = package.xml(core)
        for tag in ("dc:creator", "cp:lastModifiedBy"):
            for element in root.iter(qn(tag)):
                if element.text:
                    element.text = ""
                    stats.metadata_fields_cleared.append(tag)
        for tag in ("dc:title", "dc:subject", "dc:description", "cp:keywords", "cp:category", "cp:contentStatus",
                    "dc:identifier"):
            for element in root.iter(qn(tag)):
                if element.text:
                    element.text = anonymize_text(element.text, f"{core}#{tag}")
        package.mark_modified(core)

    app = "docProps/app.xml"
    if package.exists(app):
        root = package.xml(app)
        for tag in ("Company", "Manager", "HyperlinkBase"):
            for element in root.iter("{%s}%s" % (NS["ep"], tag)):
                if element.text:
                    element.text = ""
                    stats.metadata_fields_cleared.append(tag)
        for index, element in enumerate(root.iter("{%s}lpstr" % NS["vt"])):
            if element.text:
                element.text = anonymize_text(element.text, f"{app}#lpstr{index}")
        for element in root.iter("{%s}Template" % NS["ep"]):
            if element.text and ("\\" in element.text or "/" in element.text):
                element.text = posixpath.basename(element.text.replace("\\", "/"))
        package.mark_modified(app)

    custom = "docProps/custom.xml"
    if package.exists(custom):
        root = package.xml(custom)
        for index, prop in enumerate(list(root)):
            name = (prop.get("name") or "").lower()
            if any(hint in name for hint in _PERSONAL_PROPERTY_HINTS):
                root.remove(prop)
                stats.metadata_fields_cleared.append(f"custom:{prop.get('name')}")
                continue
            for value in prop.iter():
                if isinstance(value.tag, str) and value is not prop and value.text:
                    value.text = anonymize_text(value.text, f"{custom}#{index}")
        package.mark_modified(custom)


def remove_comment_parts(package: DocxPackage, stats: CleanStats) -> None:
    """Usuwa części komentarzy oraz listę osób (people.xml) z pakietu."""
    for part in package.related_parts(package.main_part, COMMENT_REL_TYPES):
        if local_name(package.xml(part)) == "comments":
            stats.comments_removed = max(
                stats.comments_removed, len(package.xml(part).findall(qn("w:comment")))
            )
        package.remove(part)
        stats.removed_parts.append(part)
        rels = rels_path_for(part)
        if package.exists(rels):
            package.remove(rels)
