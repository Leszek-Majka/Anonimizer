import zipfile

import pytest

from anonymizer import NameReplacer, TranscriptAnonymizer, expected_turn_names
from sample_factory import BASIC_ENTRIES, build_transcript, make_png
from validator import (
    STATUS_FAILED,
    STATUS_SUCCESS,
    build_report_text,
    collect_warnings,
    overall_status,
    validate_output,
)


@pytest.fixture
def processed(tmp_path):
    source = build_transcript(tmp_path / "zrodlo.docx", BASIC_ENTRIES)
    engine = TranscriptAnonymizer(source)
    detection = engine.detect()
    output = tmp_path / "wynik.docx"
    report = engine.anonymize(output, detection.participants, overwrite=True)
    return detection, report, output


def rewrite(path, changes, additions=()):
    with zipfile.ZipFile(path) as archive:
        items = [(n, archive.read(n)) for n in archive.namelist()]
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as archive:
        for name, data in items:
            if name in changes:
                data = changes[name](data)
            archive.writestr(name, data)
        for name, data in additions:
            archive.writestr(name, data)


def validate(detection, output):
    return validate_output(output, detection.turns, expected_turn_names(detection, detection.participants),
                           NameReplacer(detection.participants))


def test_clean_output_passes(processed):
    detection, report, output = processed
    result = validate(detection, output)
    assert result.passed
    assert result.opened
    assert result.images_remaining == 0
    text = build_report_text(report, result, detection.participants)
    assert "Wykryci uczestnicy: 3" in text
    assert "Usunięte obrazy: 4" in text
    assert overall_status(result, collect_warnings(report, result, detection.participants)) == STATUS_SUCCESS


def test_detects_leftover_surname_in_split_runs(processed):
    detection, report, output = processed
    injected = ('<w:p><w:r><w:t xml:space="preserve">Pozdrawiam, Kowal</w:t></w:r>'
                '<w:r><w:t>ska</w:t></w:r></w:p>')
    rewrite(output, {"word/document.xml": lambda d: d.replace(b"<w:sectPr", injected.encode() + b"<w:sectPr", 1)})
    result = validate(detection, output)
    assert not result.passed
    assert result.surname_hits
    assert overall_status(result, []) == STATUS_FAILED


def test_detects_surname_in_internal_xml(processed):
    detection, _, output = processed
    rewrite(output, {"docProps/core.xml": lambda d: d.replace(b"<dc:creator></dc:creator>", b"<dc:creator>Nowak</dc:creator>")
                     .replace(b"<dc:creator/>", b"<dc:creator>Nowak</dc:creator>")})
    result = validate(detection, output)
    assert result.xml_surname_hits
    assert not result.passed


def test_detects_leftover_image(processed):
    detection, _, output = processed
    rewrite(output, {}, additions=[("word/media/image1.png", make_png((1, 2, 3)))])
    result = validate(detection, output)
    assert result.images_remaining >= 1
    assert not result.passed


def test_detects_missing_timestamp(processed):
    detection, _, output = processed
    rewrite(output, {"word/document.xml": lambda d: d.replace("1:02:15".encode(), b"", 1)})
    result = validate(detection, output)
    assert not result.timestamps_ok
    assert not result.passed


def test_detects_corrupted_document(tmp_path, processed):
    detection, _, _ = processed
    broken = tmp_path / "uszkodzony.docx"
    broken.write_bytes(b"PK\x03\x04 uszkodzony")
    result = validate(detection, broken)
    assert not result.opened
    assert not result.passed


def test_pii_suspects_are_warnings(tmp_path):
    entries = [("Nowak Marek", "0:03", "Mój e-mail to jan.zielinski@example.com, tel. 600 700 800. Był też Jan Zieliński.")]
    source = build_transcript(tmp_path / "pii.docx", entries, extras=False)
    engine = TranscriptAnonymizer(source)
    detection = engine.detect()
    output = tmp_path / "wynik.docx"
    report = engine.anonymize(output, detection.participants, overwrite=True)
    result = validate(detection, output)
    assert result.passed
    joined = " ".join(result.pii_suspects)
    assert "jan.zielinski@example.com" in joined
    assert "600 700 800" in joined
    assert "Jan Zieliński" in joined
    warnings = collect_warnings(report, result, detection.participants)
    assert overall_status(result, warnings) != STATUS_SUCCESS
