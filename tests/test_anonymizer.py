import hashlib
import zipfile
from dataclasses import replace

import docx
import pytest

from anonymizer import (
    ExtraSurname,
    NameReplacer,
    TranscriptAnonymizer,
    expected_turn_names,
)
from ooxml import DocxError, DocxPackage, ParagraphText, W_P
from sample_factory import BASIC_ENTRIES, RICH_ENTRIES, build_transcript
from validator import validate_output


def lines_of(path, part=None):
    package = DocxPackage(path)
    part = part or package.main_part
    result = []
    for paragraph in package.xml(part).iter(W_P):
        text = ParagraphText(paragraph).text
        if text:
            result.append(text)
    return result


def run_pipeline(source, output, extras=(), decisions=None, edit=None, keep_initial=True):
    engine = TranscriptAnonymizer(source, keep_initial=keep_initial)
    detection = engine.detect()
    participants = detection.all_persons
    if edit:
        participants = [edit(p) for p in participants]
    report = engine.anonymize(output, participants, list(extras), decisions or {}, overwrite=True)
    validation = validate_output(
        output, detection.turns, expected_turn_names(detection, participants),
        NameReplacer(participants, extras, keep_initial=keep_initial)
    )
    return engine, detection, participants, report, validation


@pytest.fixture
def basic_doc(tmp_path):
    return build_transcript(tmp_path / "Spotkanie - Nowak Marek - transkrypcja.docx", BASIC_ENTRIES)


@pytest.fixture
def rich_doc(tmp_path):
    return build_transcript(tmp_path / "Warsztat.docx", RICH_ENTRIES)


def test_spec_example_output(basic_doc, tmp_path):
    output = tmp_path / "wynik.docx"
    _, _, _, report, validation = run_pipeline(basic_doc, output)
    lines = lines_of(output)
    expected = [
        "Marek N. rozpoczęto transkrypcję",
        "Marek N.   0:03",
        "Przejdźmy do omówienia matrycy atrybutów.",
        "Anna K.   0:15",
        "Mam kilka uwag dotyczących klasyfikacji.",
        "Marek N.   0:24",
        "Dobrze, omówmy je po kolei.",
        "Piotr W.   1:02:15",
        "Zgadzam się z tym rozwiązaniem.",
    ]
    position = lines.index(expected[0])
    assert lines[position:position + len(expected)] == expected
    assert lines[0] == "Spotkanie projektowe – omówienie matrycy atrybutów"
    assert "16 grudnia 2025, 10:00" in lines
    assert "1 godz. 2 min 15 s" in lines
    assert validation.passed, validation.errors
    assert report.clean.images_removed == 4
    assert report.clean.alt_texts_removed == 4
    assert report.total_replacements > 0


def test_images_removed_from_archive(basic_doc, tmp_path):
    output = tmp_path / "wynik.docx"
    run_pipeline(basic_doc, output)
    with zipfile.ZipFile(output) as archive:
        names = archive.namelist()
        assert not any("/media/" in n for n in names)
        assert not any(n.startswith("docProps/thumbnail") for n in names)
        for name in names:
            if name.endswith(".rels"):
                data = archive.read(name).decode("utf-8")
                assert "relationships/image" not in data
                assert "thumbnail" not in data
        document = archive.read("word/document.xml").decode("utf-8")
        assert "<w:drawing" not in document
        assert "a:blip" not in document
        assert "Zdjęcie profilowe" not in document
        content_types = archive.read("[Content_Types].xml").decode("utf-8")
        assert 'Extension="png"' not in content_types


def test_no_empty_spacing_left_after_avatar(basic_doc, tmp_path):
    output = tmp_path / "wynik.docx"
    run_pipeline(basic_doc, output)
    for line in lines_of(output):
        assert line == line.lstrip(), repr(line)


def test_metadata_header_footer_comments_and_revisions(basic_doc, tmp_path):
    output = tmp_path / "wynik.docx"
    run_pipeline(basic_doc, output)
    document = docx.Document(str(output))
    core = document.core_properties
    assert core.author == ""
    assert core.last_modified_by == ""
    assert "Nowak" not in core.title and "Marek N." in core.title
    assert "Wiśniewski" not in core.subject
    assert "Kowalska" not in core.keywords and "Nowak" not in core.keywords
    assert "Kowalska" not in (core.comments or "")
    header = document.sections[0].header.paragraphs[0].text
    footer = document.sections[0].footer.paragraphs[0].text
    assert header == "Transkrypcja – organizator: Marek N."
    assert footer == "Przygotowała: Anna K."
    with zipfile.ZipFile(output) as archive:
        names = archive.namelist()
        assert "word/comments.xml" not in names
        all_xml = "".join(archive.read(n).decode("utf-8") for n in names if n.endswith((".xml", ".rels")))
        assert "w:author" not in all_xml
        assert "commentReference" not in all_xml
        assert "<w:del " not in all_xml and "<w:ins " not in all_xml
        assert "Wiśniewski" not in all_xml and "Kowalska" not in all_xml and "Nowak" not in all_xml
        app = archive.read("docProps/app.xml").decode("utf-8")
        assert "Wspólnicy" not in app
    lines = lines_of(output)
    assert "Uzupełnienie: dodajmy to do notatki" in lines


def test_source_is_never_modified(basic_doc, tmp_path):
    before = hashlib.sha256(basic_doc.read_bytes()).hexdigest()
    run_pipeline(basic_doc, tmp_path / "wynik.docx")
    assert hashlib.sha256(basic_doc.read_bytes()).hexdigest() == before


def test_output_cannot_be_source(basic_doc):
    engine = TranscriptAnonymizer(basic_doc)
    detection = engine.detect()
    with pytest.raises(ValueError):
        engine.anonymize(basic_doc, detection.participants, overwrite=True)
    upper = basic_doc.with_name(basic_doc.name.upper())
    with pytest.raises(ValueError):
        engine.anonymize(upper, detection.participants, overwrite=True)


def test_existing_output_requires_overwrite_flag(basic_doc, tmp_path):
    output = tmp_path / "wynik.docx"
    output.write_bytes(b"stary plik")
    engine = TranscriptAnonymizer(basic_doc)
    detection = engine.detect()
    with pytest.raises(FileExistsError):
        engine.anonymize(output, detection.participants)
    assert output.read_bytes() == b"stary plik"
    engine.anonymize(output, detection.participants, overwrite=True)
    assert zipfile.is_zipfile(output)


def test_no_temporary_files_left(basic_doc, tmp_path):
    out_dir = tmp_path / "wyniki"
    out_dir.mkdir()
    run_pipeline(basic_doc, out_dir / "wynik.docx")
    assert [p.name for p in out_dir.iterdir()] == ["wynik.docx"]


def test_default_output_name_without_surnames(basic_doc):
    engine = TranscriptAnonymizer(basic_doc)
    engine.detect()
    assert engine.default_output_path().name == "Spotkanie - Marek N. - transkrypcja_ANON.docx"


def test_rich_document_surnames_in_content(rich_doc, tmp_path):
    output = tmp_path / "wynik.docx"
    engine = TranscriptAnonymizer(rich_doc)
    detection = engine.detect()
    assert detection.mentioned == []  # wszystkie osoby z treści to uczestnicy
    plan = engine.analyze(detection.participants)
    matched = sorted(o.matched for o in plan.pending)
    assert matched == ["Nowak", "Wilk"]  # „firma Nowak Consulting” oraz „Wilk to też nazwa modułu”
    report = engine.anonymize(output, detection.participants, [], {}, overwrite=True)
    text = "\n".join(lines_of(output))
    assert "Pan Marek N. wysłał" in text
    assert "Anna K. przygotowała zestawienie" in text
    assert "Przekażę uwagi Markowi N. i pani Annie K. jeszcze dziś." in text
    assert "Rozmawiałam z Piotrem W., potwierdził termin." in text
    assert "John S. will send the summary to Anna Maria Z.-K." in text
    assert "Zapytajcie Ewę K.-N. o szczegóły" in text
    assert "Wyślę opis do Johna S." in text and "S.." not in text
    assert "Tomasz W. zamknie temat" in text
    # Niejednoznaczne wystąpienia pozostają bez zmian
    assert "Wilk to też nazwa naszego modułu, a firma Nowak Consulting" in text
    assert report.ambiguous_kept == 2
    validation = validate_output(output, detection.turns,
                                 expected_turn_names(detection, detection.participants),
                                 NameReplacer(detection.participants))
    assert not validation.passed  # nazwiska pozostawione decyzją użytkownika są raportowane
    assert len(validation.surname_hits) == 2
    assert validation.timestamps_ok and validation.turns_ok


def test_user_approved_ambiguous_occurrences(rich_doc, tmp_path):
    output = tmp_path / "wynik.docx"
    engine = TranscriptAnonymizer(rich_doc)
    detection = engine.detect()
    plan = engine.analyze(detection.participants)
    decisions = {o.key: o.replacement for o in plan.pending if o.matched == "Wilk"}
    report = engine.anonymize(output, detection.participants, [], decisions, overwrite=True)
    text = "\n".join(lines_of(output))
    assert "Tomasz W. to też nazwa naszego modułu" in text
    assert "firma Nowak Consulting" in text
    assert report.ambiguous_replaced == 1
    assert report.ambiguous_kept == 1


def test_manual_first_name_correction(basic_doc, tmp_path):
    output = tmp_path / "wynik.docx"

    def edit(participant):
        if participant.original == "Anna Kowalska":
            return replace(participant, display="Ania")
        return participant

    _, _, _, _, validation = run_pipeline(basic_doc, output, edit=edit)
    lines = lines_of(output)
    assert "Ania   0:15" in lines
    assert "Przygotowała: Ania" in lines_of(output, "word/footer1.xml")
    assert validation.passed, validation.errors


def test_excluded_participant_is_left_unchanged(basic_doc, tmp_path):
    output = tmp_path / "wynik.docx"

    def edit(participant):
        if participant.original == "Wiśniewski Piotr":
            return replace(participant, include=False)
        return participant

    run_pipeline(basic_doc, output, edit=edit)
    assert "Wiśniewski Piotr   1:02:15" in lines_of(output)


def test_extra_surname_with_and_without_first_name(tmp_path):
    entries = [
        ("Nowak Marek", "0:03", "Rozmawiałem z Janem Zielonką i z panią Brzozowską."),
        ("Anna Kowalska", "0:15", "Zielonka obiecał odpowiedź, Brzozowska też."),
    ]
    source = build_transcript(tmp_path / "zrodlo.docx", entries, extras=False)
    output = tmp_path / "wynik.docx"
    extras = [ExtraSurname("Zielonka", "Jan"), ExtraSurname("Brzozowska")]

    def exclude_detected(person):  # sprawdzamy wyłącznie nazwiska dodane ręcznie
        return replace(person, include=False) if person.role == "mentioned" else person

    _, _, _, report, validation = run_pipeline(source, output, extras=extras, edit=exclude_detected)
    assert report.replacements["extra"] == 4
    text = "\n".join(lines_of(output))
    assert "Rozmawiałem z Janem Z. i z panią B." in text
    assert "Jan Z. obiecał odpowiedź, B. też." in text
    assert validation.passed, validation.errors


def test_table_layout_columns_removed(tmp_path):
    source = build_transcript(tmp_path / "tabela.docx", RICH_ENTRIES[:3], table_layout=True)
    output = tmp_path / "wynik.docx"
    _, _, _, report, validation = run_pipeline(source, output)
    assert report.clean.empty_columns_removed == 3
    document = docx.Document(str(output))
    assert all(len(table.columns) == 1 for table in document.tables)
    assert validation.passed, validation.errors


def test_invalid_file_rejected(tmp_path):
    bad = tmp_path / "zly.docx"
    bad.write_text("to nie jest docx", encoding="utf-8")
    with pytest.raises(DocxError):
        TranscriptAnonymizer(bad)
    with pytest.raises(DocxError):
        TranscriptAnonymizer(tmp_path / "plik.doc")


def test_same_first_names_are_not_changed(tmp_path):
    entries = [("Anna Kowalska", "0:01", "Dzień dobry."), ("Anna Kamińska", "0:05", "Witam.")]
    source = build_transcript(tmp_path / "dwie-anny.docx", entries, extras=False, starter="Anna Kowalska")
    engine = TranscriptAnonymizer(source)
    detection = engine.detect()
    assert [p.display for p in detection.participants] == ["Anna K.", "Anna K."]
    assert detection.warnings
    output = tmp_path / "wynik.docx"
    report = engine.anonymize(output, detection.participants, overwrite=True)
    assert "Anna K.   0:05" in lines_of(output)
    assert report.warnings


def test_without_initial_option(basic_doc, tmp_path):
    output = tmp_path / "wynik.docx"
    _, _, _, _, validation = run_pipeline(basic_doc, output, keep_initial=False)
    lines = lines_of(output)
    assert "Marek   0:03" in lines and "Anna   0:15" in lines and "Piotr   1:02:15" in lines
    assert validation.passed, validation.errors


def test_other_people_in_content_are_anonymized(tmp_path):
    entries = [
        ("Nowak Marek", "0:03", "Wczoraj rozmawiałem z Janem Zielińskim i z panią Brzozowską. Zieliński obiecał odpowiedź."),
        ("Anna Kowalska", "0:15", "Dzwoniła Katarzyna Lewandowska, a pan Mazurek potwierdził. Przekażę to Markowi Nowakowi."),
        ("Wiśniewski Piotr", "0:40", "Spotkanie z Ewą Dąbrowską-Kubiak. Zapytaj Lewandowską o termin."),
    ]
    source = build_transcript(tmp_path / "inne-osoby.docx", entries, extras=False)
    output = tmp_path / "wynik.docx"
    _, detection, _, report, validation = run_pipeline(source, output)
    assert len(detection.mentioned) == 5
    text = "\n".join(lines_of(output))
    assert "Wczoraj rozmawiałem z Janem Z. i z panią B. Jan Z. obiecał odpowiedź." in text
    assert "Dzwoniła Katarzyna L., a pan M. potwierdził. Przekażę to Markowi N." in text
    assert "Spotkanie z Ewą D.-K. Zapytaj Katarzynę L. o termin." in text
    for surname in ("Zieliński", "Brzozowsk", "Lewandowsk", "Mazurek", "Dąbrowsk"):
        assert surname not in text
    assert report.replacements["other"] >= 6
    assert validation.passed, validation.errors


def test_unchecked_other_person_stays_and_is_reported(tmp_path):
    entries = [("Nowak Marek", "0:03", "Rozmawiałem z Janem Zielińskim.")]
    source = build_transcript(tmp_path / "odznaczona.docx", entries, extras=False)
    output = tmp_path / "wynik.docx"

    def uncheck(person):
        return replace(person, include=False) if person.role == "mentioned" else person

    _, _, _, _, validation = run_pipeline(source, output, edit=uncheck)
    assert "Rozmawiałem z Janem Zielińskim." in lines_of(output)
    assert any("Janem Zielińskim" in item for item in validation.pii_suspects)
