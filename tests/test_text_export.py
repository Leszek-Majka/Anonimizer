"""Eksport zanonimizowanego transkryptu do TXT i Markdown oraz podgląd w pamięci."""

from docx import Document

from anonymizer import NameReplacer, TranscriptAnonymizer, expected_turn_names
from sample_factory import BASIC_ENTRIES, RICH_ENTRIES, build_transcript
from text_export import (
    FORMAT_MD,
    FORMAT_TXT,
    export_paths,
    export_transcript,
    to_markdown,
    to_txt,
    transcript_from_docx,
)


def _anonymize(source, output, **kwargs):
    engine = TranscriptAnonymizer(source, **kwargs)
    detection = engine.detect()
    participants = detection.all_persons
    engine.anonymize(output, participants, [], {}, overwrite=True)
    return engine, detection, participants


def test_txt_format_of_basic_transcript(tmp_path):
    source = build_transcript(tmp_path / "zrodlo.docx", BASIC_ENTRIES, extras=False)
    output = tmp_path / "wynik_ANON.docx"
    _, detection, participants = _anonymize(source, output)
    transcript = transcript_from_docx(output, expected_turn_names(detection, participants))
    assert to_txt(transcript) == (
        "Spotkanie projektowe – omówienie matrycy atrybutów\n"
        "16 grudnia 2025, 10:00\n"
        "1 godz. 2 min 15 s\n\n"
        "(Marek N. rozpoczęto transkrypcję)\n\n"
        "[0:03] Marek N.: Przejdźmy do omówienia matrycy atrybutów.\n\n"
        "[0:15] Anna K.: Mam kilka uwag dotyczących klasyfikacji.\n\n"
        "[0:24] Marek N.: Dobrze, omówmy je po kolei.\n\n"
        "[1:02:15] Piotr W.: Zgadzam się z tym rozwiązaniem.\n\n"
        "(Marek N. zatrzymano transkrypcję)\n"
    )


def test_markdown_format_of_basic_transcript(tmp_path):
    source = build_transcript(tmp_path / "zrodlo.docx", BASIC_ENTRIES, extras=False)
    output = tmp_path / "wynik_ANON.docx"
    _, detection, participants = _anonymize(source, output)
    markdown = to_markdown(transcript_from_docx(output, expected_turn_names(detection, participants)))
    assert markdown.startswith("# Spotkanie projektowe – omówienie matrycy atrybutów\n\n"
                               "16 grudnia 2025, 10:00  \n1 godz. 2 min 15 s\n\n## Transkrypcja\n\n")
    assert "*Marek N. rozpoczęto transkrypcję*" in markdown
    assert "**Marek N.** (0:03): Przejdźmy do omówienia matrycy atrybutów." in markdown
    assert "**Piotr W.** (1:02:15): Zgadzam się z tym rozwiązaniem." in markdown


def test_exported_files_have_no_surnames_and_all_turns(tmp_path):
    for table_layout in (False, True):
        source = build_transcript(tmp_path / f"zrodlo{table_layout}.docx", RICH_ENTRIES, table_layout=table_layout)
        output = tmp_path / f"wynik{table_layout}_ANON.docx"
        engine, detection, participants = _anonymize(source, output)
        transcript = transcript_from_docx(output, expected_turn_names(detection, participants))
        assert len(transcript.turns) == len(detection.turns)
        written = export_transcript(transcript, output, [FORMAT_TXT, FORMAT_MD])
        assert written == export_paths(output, [FORMAT_TXT, FORMAT_MD])
        assert [p.name for p in written] == [f"wynik{table_layout}_ANON.txt", f"wynik{table_layout}_ANON.md"]
        regex = NameReplacer(participants, keep_initial=True).surname_regex
        for path in written:
            content = path.read_text(encoding="utf-8-sig")
            assert "Kowalska" not in content and "Wiśniewski" not in content and "Kovalenko" not in content
            # Pozostać mogą wyłącznie wystąpienia niejednoznaczne, celowo niezamienione (np. „Nowak Consulting”)
            leftovers = {m.group(0) for m in regex.finditer(content)}
            assert leftovers <= {"Nowak", "Wilk"}, leftovers
            assert "Tomasz W." in content or "Wilk" in content
        assert not list(tmp_path.glob("~anon_*"))


def test_preview_matches_saved_document_and_writes_nothing(tmp_path):
    source = build_transcript(tmp_path / "zrodlo.docx", RICH_ENTRIES)
    engine = TranscriptAnonymizer(source)
    detection = engine.detect()
    participants = detection.all_persons
    before = sorted(tmp_path.iterdir())
    preview = engine.preview(participants)
    assert sorted(tmp_path.iterdir()) == before
    output = tmp_path / "wynik.docx"
    engine.anonymize(output, participants, [], {}, overwrite=True)
    saved = transcript_from_docx(output, expected_turn_names(detection, participants))
    assert to_txt(preview) == to_txt(saved)
    assert to_markdown(preview) == to_markdown(saved)


def test_preview_applies_review_decisions(tmp_path):
    source = build_transcript(tmp_path / "zrodlo.docx", RICH_ENTRIES)
    engine = TranscriptAnonymizer(source)
    participants = engine.detect().all_persons
    plan = engine.analyze(participants)
    wilk = [occ for occ in plan.pending if occ.matched == "Wilk"]
    assert wilk
    decisions = {occ.key: "XYZ" for occ in wilk}
    assert "XYZ" not in to_txt(engine.preview(participants))
    assert "XYZ" in to_txt(engine.preview(participants, [], decisions))


def test_sentence_ending_with_time_is_not_a_new_turn(tmp_path):
    entries = [("Nowak Marek", "0:03", "Zaczynamy."), ("Anna Kowalska", "0:15", "Spotkajmy się jutro o 10:30")]
    source = build_transcript(tmp_path / "zrodlo.docx", entries, extras=False)
    output = tmp_path / "wynik.docx"
    _, detection, participants = _anonymize(source, output)
    transcript = transcript_from_docx(output, expected_turn_names(detection, participants))
    assert [t.speaker for t in transcript.turns] == ["Marek N.", "Anna K."]
    assert transcript.turns[1].lines == ["Spotkajmy się jutro o 10:30"]


def test_markdown_escapes_special_characters(tmp_path):
    path = tmp_path / "zrodlo.docx"
    doc = Document()
    doc.add_paragraph("Notatki")
    doc.add_paragraph("Anna Kowalska 0:03")
    doc.add_paragraph("Uwaga *ważne* i _podkreślone_")
    doc.add_paragraph("# to nie nagłówek")
    doc.add_paragraph("- to nie lista")
    doc.save(path)
    transcript = transcript_from_docx(path, ["Anna Kowalska"])
    markdown = to_markdown(transcript)
    assert "**Anna Kowalska** (0:03): Uwaga \\*ważne\\* i \\_podkreślone\\_  \n\\# to nie nagłówek  \n\\- to nie lista" in markdown
    assert to_txt(transcript).endswith("[0:03] Anna Kowalska: Uwaga *ważne* i _podkreślone_\n# to nie nagłówek\n- to nie lista\n")


def test_without_initial_option(tmp_path):
    source = build_transcript(tmp_path / "zrodlo.docx", BASIC_ENTRIES, extras=False)
    output = tmp_path / "wynik.docx"
    _, detection, participants = _anonymize(source, output, keep_initial=False)
    text = to_txt(transcript_from_docx(output, expected_turn_names(detection, participants)))
    assert "[0:03] Marek: Przejdźmy" in text
    assert "[1:02:15] Piotr: Zgadzam" in text


def test_saved_document_is_exactly_the_previewed_one_even_if_source_changes(tmp_path):
    source = build_transcript(tmp_path / "zrodlo.docx", BASIC_ENTRIES, extras=False)
    engine = TranscriptAnonymizer(source)
    participants = engine.detect().all_persons
    prepared = engine.prepare(participants)
    previewed = to_txt(engine.transcript(prepared))
    # Plik źródłowy zmienia się po wygenerowaniu podglądu
    changed = [("Nowak Marek", "0:03", "ZUPEŁNIE INNA TREŚĆ")] + BASIC_ENTRIES[1:]
    build_transcript(source, changed, extras=False)
    output = tmp_path / "wynik.docx"
    engine.save(prepared, output)
    assert output.read_bytes() == prepared.data
    assert to_txt(transcript_from_docx(output, prepared.expected_names)) == previewed
    assert "ZUPEŁNIE INNA" not in previewed
    # Ponowne przygotowanie też korzysta z kopii wczytanej przy otwarciu dokumentu
    assert to_txt(engine.preview(participants)) == previewed


def test_lowercase_surnames_go_to_review_and_are_caught_by_validation(tmp_path):
    from validator import validate_output

    entries = BASIC_ENTRIES + [("Anna Kowalska", "1:05:00", "Wyślę to nowakowi, a wilk to zwykłe słowo.")]
    source = build_transcript(tmp_path / "zrodlo.docx", entries, extras=False)
    engine = TranscriptAnonymizer(source)
    detection = engine.detect()
    participants = detection.all_persons
    plan = engine.analyze(participants)
    lowercase = [occ for occ in plan.pending if occ.matched == "nowakowi"]
    assert len(lowercase) == 1 and lowercase[0].suggested
    assert lowercase[0].replacement == "Markowi N."
    replacer = NameReplacer(participants, keep_initial=True)

    # Bez decyzji użytkownika nazwisko zostaje – walidacja musi to wykryć
    kept = engine.prepare(participants)
    validation = validate_output(tmp_path / "wynik.docx", detection.turns, kept.expected_names, replacer,
                                 data=kept.data)
    assert not validation.passed
    assert any("nowakowi" in context for _, context in validation.surname_hits)
    assert "nowakowi" in to_txt(engine.transcript(kept))

    # Zatwierdzenie wstępnie zaznaczonych propozycji usuwa nazwisko z dokumentu i eksportu
    decisions = {occ.key: occ.replacement for occ in plan.pending if occ.suggested}
    fixed = engine.prepare(participants, [], decisions)
    validation = validate_output(tmp_path / "wynik.docx", detection.turns, fixed.expected_names, replacer,
                                 data=fixed.data)
    assert validation.passed, validation.errors
    text = to_txt(engine.transcript(fixed))
    assert "nowakowi" not in text.lower() and "Wyślę to Markowi N." in text


def test_uppercase_and_lowercase_full_names_are_detected(tmp_path):
    from validator import validate_output

    entries = BASIC_ENTRIES + [("Anna Kowalska", "1:05:00", "Pisał NOWAK oraz marek nowak.")]
    source = build_transcript(tmp_path / "zrodlo.docx", entries, extras=False)
    engine = TranscriptAnonymizer(source)
    detection = engine.detect()
    participants = detection.all_persons
    matched = {occ.matched.rstrip(".") for occ in engine.analyze(participants).pending}
    assert {"NOWAK", "marek nowak"} <= matched
    prepared = engine.prepare(participants)
    validation = validate_output(tmp_path / "w.docx", detection.turns, prepared.expected_names,
                                 NameReplacer(participants), data=prepared.data)
    hits = " ".join(context for _, context in validation.surname_hits)
    assert "[NOWAK]" in hits and "[nowak]" in hits


def test_common_word_matching_surname_is_only_a_warning(tmp_path):
    from validator import validate_output

    entries = [("Wilk Tomasz", "0:03", "Na mapie zaznaczono, gdzie wilk przechodzi przez drogę."),
               ("Anna Kowalska", "0:10", "Dziękuję.")]
    source = build_transcript(tmp_path / "zrodlo.docx", entries, extras=False)
    engine = TranscriptAnonymizer(source)
    detection = engine.detect()
    participants = detection.all_persons
    wilk = [occ for occ in engine.analyze(participants).pending if occ.matched == "wilk"]
    assert wilk and not wilk[0].suggested
    prepared = engine.prepare(participants)
    validation = validate_output(tmp_path / "w.docx", detection.turns, prepared.expected_names,
                                 NameReplacer(participants), data=prepared.data)
    assert validation.passed, validation.errors
    assert validation.word_hits and any("wilk" in w for w in validation.warnings)
