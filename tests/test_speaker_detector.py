import pytest
from lxml import etree

from speaker_detector import (
    ORDER_SURNAME_FIRST,
    detect_participants,
    duplicate_name_warnings,
    match_speaker_line,
    match_system_message,
    parse_label,
)

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"


def make_document(lines, split=False):
    """Buduje minimalny document.xml z podanymi wierszami (opcjonalnie rozbitymi na przebiegi)."""
    paragraphs = []
    for line in lines:
        if split and len(line) > 4:
            pieces = [line[:2], line[2:5], line[5:]]
        else:
            pieces = [line]
        runs = "".join(f'<w:r><w:t xml:space="preserve">{p}</w:t></w:r>' for p in pieces)
        paragraphs.append(f"<w:p>{runs}</w:p>")
    xml = f'<w:document xmlns:w="{W}"><w:body>{"".join(paragraphs)}</w:body></w:document>'
    return etree.fromstring(xml.encode("utf-8"))


SPEC_EXAMPLE = [
    "Nowak Marek rozpoczęto transkrypcję",
    "Nowak Marek 0:03",
    "Przejdźmy do omówienia matrycy atrybutów.",
    "Anna Kowalska 0:15",
    "Mam kilka uwag dotyczących klasyfikacji.",
    "Nowak Marek 0:24",
    "Dobrze, omówmy je po kolei.",
    "Wiśniewski Piotr 1:02:15",
    "Zgadzam się z tym rozwiązaniem.",
]


def by_original(result):
    return {p.original: p for p in result.participants}


def test_spec_example_detection():
    result = detect_participants(make_document(SPEC_EXAMPLE))
    people = by_original(result)
    assert list(people) == ["Nowak Marek", "Anna Kowalska", "Wiśniewski Piotr"]
    assert people["Nowak Marek"].display == "Marek N."
    assert people["Nowak Marek"].count == 2
    assert people["Nowak Marek"].system_mentions == 1
    assert people["Anna Kowalska"].display == "Anna K."
    assert people["Wiśniewski Piotr"].display == "Piotr W."
    assert people["Wiśniewski Piotr"].surname_tokens == ["Wiśniewski"]
    assert [t.timestamp for t in result.turns] == ["0:03", "0:15", "0:24", "1:02:15"]
    assert not any(p.needs_review for p in result.participants)


def test_names_split_into_multiple_xml_fragments():
    result = detect_participants(make_document(SPEC_EXAMPLE, split=True))
    assert [p.display for p in result.participants] == ["Marek N.", "Anna K.", "Piotr W."]
    assert len(result.turns) == 4


def test_without_initial_only_first_name_is_kept():
    result = detect_participants(make_document(SPEC_EXAMPLE), keep_initial=False)
    assert [p.display for p in result.participants] == ["Marek", "Anna", "Piotr"]


@pytest.mark.parametrize(
    "line,first,surnames",
    [
        ("Anna Kowalska 0:15", ["Anna"], ["Kowalska"]),
        ("Kowalska Anna 0:15", ["Anna"], ["Kowalska"]),
        ("Anna Kowalska-Nowak 12:15", ["Anna"], ["Kowalska-Nowak"]),
        ("Anna Maria Zielińska 1:00:00", ["Anna", "Maria"], ["Zielińska"]),
        ("Zielińska Anna Maria 1:00:00", ["Anna", "Maria"], ["Zielińska"]),
        ("Łukasz Żółkiewski 9:59", ["Łukasz"], ["Żółkiewski"]),
        ("John Smith 0:01", ["John"], ["Smith"]),
        ("Oleksandr Kovalenko 0:01", ["Oleksandr"], ["Kovalenko"]),
        ("Nowak, Marek 0:05", ["Marek"], ["Nowak"]),
        ("Anna Kowalska Nowak 0:05", ["Anna"], ["Kowalska", "Nowak"]),
    ],
)
def test_name_variants(line, first, surnames):
    result = detect_participants(make_document([line]), keep_initial=False)
    participant = result.participants[0]
    assert participant.first_tokens == first
    assert participant.surname_tokens == surnames
    assert participant.display == " ".join(first)


@pytest.mark.parametrize(
    "line,display",
    [
        ("Anna Kowalska 0:15", "Anna K."),
        ("Anna Kowalska-Nowak 12:15", "Anna K.-N."),
        ("Anna Maria Zielińska 1:00:00", "Anna Maria Z."),
        ("Anna Kowalska Nowak 0:05", "Anna K. N."),
        ("Łukasz Żółkiewski 9:59", "Łukasz Ż."),
        ("Kasia 0:10", "Kasia"),
    ],
)
def test_display_keeps_first_letter_of_surname(line, display):
    result = detect_participants(make_document([line]))
    assert result.participants[0].display == display


def test_already_anonymized_label_is_recognized():
    match = match_speaker_line("Marek N. 0:03")
    assert match is not None and match[0].original == "Marek N."
    assert match_speaker_line("Anna Maria Z.-K. 1:02:15") is not None


def test_first_name_only_participant():
    result = detect_participants(make_document(["Kasia 0:10", "Tekst"]))
    participant = result.participants[0]
    assert participant.display == "Kasia"
    assert participant.surname_tokens == []
    assert not participant.needs_review


def test_unknown_single_token_requires_review():
    result = detect_participants(make_document(["Brzęczyszczykiewicz 0:10", "Tekst"]))
    assert result.participants[0].needs_review


@pytest.mark.parametrize("timestamp", ["0:03", "12:45", "1:02:15", "10:00:59"])
def test_timestamp_formats(timestamp):
    match = match_speaker_line(f"Anna Kowalska {timestamp}")
    assert match is not None
    assert match[1] == timestamp


def test_timestamp_with_tabs_and_nbsp():
    assert match_speaker_line("Anna Kowalska\t0:03")[1] == "0:03"
    assert match_speaker_line("Anna Kowalska\u00a0\u00a00:03")[1] == "0:03"


@pytest.mark.parametrize(
    "line",
    [
        "Przejdźmy do punktu 10:00",
        "Spotkanie o 10:30",
        "Czas trwania 1:02:15",
        "Duration 1:02:15",
        "16 grudnia 2025, 10:00",
    ],
)
def test_non_speaker_lines_are_ignored(line):
    assert match_speaker_line(line) is None


@pytest.mark.parametrize(
    "line,name",
    [
        ("Nowak Marek rozpoczęto transkrypcję", "Nowak Marek"),
        ("Nowak Marek zatrzymano transkrypcję", "Nowak Marek"),
        ("Anna Kowalska rozpoczęła transkrypcję", "Anna Kowalska"),
        ("John Smith started transcription", "John Smith"),
        ("John Smith stopped transcription", "John Smith"),
    ],
)
def test_system_messages(line, name):
    match = match_system_message(line)
    assert match is not None
    assert match[0].original == name


def test_surname_first_convention_used_for_ambiguous_names():
    lines = ["Nowak Marek 0:01", "a", "Wiśniewski Piotr 0:02", "b", "Adam Michał 0:03", "c"]
    result = detect_participants(make_document(lines))
    assert result.order == ORDER_SURNAME_FIRST
    ambiguous = by_original(result)["Adam Michał"]
    assert ambiguous.needs_review
    assert ambiguous.display == "Michał A."


def test_guest_suffix_is_kept_and_other_suffix_flagged():
    result = detect_participants(make_document(["Anna Kowalska (Gość) 0:01", "x", "Jan Nowak (CPK) 0:02", "y"]))
    people = by_original(result)
    assert people["Anna Kowalska (Gość)"].display == "Anna K. (Gość)"
    assert people["Jan Nowak (CPK)"].display == "Jan N."
    assert people["Jan Nowak (CPK)"].needs_review


def test_duplicate_first_names_warning_without_renaming():
    lines = ["Anna Kowalska 0:01", "x", "Anna Kamińska 0:02", "y"]
    result = detect_participants(make_document(lines))
    assert [p.display for p in result.participants] == ["Anna K.", "Anna K."]
    assert result.warnings and "Anna K." in result.warnings[0]
    assert duplicate_name_warnings(result.participants)
    # Różne inicjały rozróżniają osoby o tym samym imieniu
    other = detect_participants(make_document(["Anna Kowalska 0:01", "x", "Anna Nowak 0:02", "y"]))
    assert not other.warnings


def test_parse_label_rejects_sentences():
    assert parse_label("Dobrze, omówmy je") is None
    assert parse_label("to jest zdanie") is None
    assert parse_label("Anna Kowalska") is not None


def mentioned(lines):
    return {p.original: p for p in detect_participants(make_document(lines)).mentioned}


def test_other_people_mentioned_in_content_are_detected():
    people = mentioned([
        "Nowak Marek 0:03",
        "Wczoraj rozmawiałem z Janem Zielińskim i z panią Brzozowską.",
        "Anna Kowalska 0:15",
        "Dzwoniła Katarzyna Lewandowska, a pan Mazurek potwierdził. Przekażę to Markowi Nowakowi.",
    ])
    assert set(people) == {"Jan Zieliński", "Brzozowska", "Katarzyna Lewandowska", "Mazurek"}
    assert people["Jan Zieliński"].display == "Jan Z."
    assert people["Jan Zieliński"].include
    assert people["Brzozowska"].display == "B."
    assert people["Katarzyna Lewandowska"].display == "Katarzyna L."


def test_participants_are_not_reported_as_other_people():
    people = mentioned(["Nowak Marek 0:03", "Przekażę to Markowi Nowakowi oraz Marek Nowak to potwierdzi."])
    assert people == {}


def test_honorific_merged_with_full_name():
    people = mentioned(["Nowak Marek 0:03", "Jan Zieliński przyszedł. Potem pan Zieliński wyszedł."])
    assert list(people) == ["Jan Zieliński"]
    assert people["Jan Zieliński"].count == 2


def test_common_word_surname_requires_review():
    people = mentioned(["Nowak Marek 0:03", "Tomasz Kot też był na spotkaniu."])
    assert not people["Tomasz Kot"].include
    assert people["Tomasz Kot"].needs_review


@pytest.mark.parametrize(
    "line",
    [
        "Spotkanie w Warszawie, Anna Teraz to omówi.",
        "Marek Excel jest gotowy.",
        "Anna Maria przygotuje notatkę.",
        "Dziękuję Ewo, Ok.",
    ],
)
def test_no_false_people_for_common_capitalized_words(line):
    assert mentioned(["Nowak Marek 0:03", line]) == {}
