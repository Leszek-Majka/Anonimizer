import pytest

from name_forms import first_name_case_forms, inflect_first_names, load_dictionary, surname_forms


def test_dictionary_loaded():
    d = load_dictionary()
    assert d.is_first_name("Marek")
    assert d.is_first_name("anna")
    assert d.is_first_name("Anna-Maria")
    assert not d.is_first_name("Kowalska")
    assert d.gender("Anna") == "f"
    assert d.gender("Marek") == "m"
    assert d.gender("Kuba") == "m"


@pytest.mark.parametrize(
    "surname,gender,expected",
    [
        ("Kowalski", "m", ["Kowalskiego", "Kowalskiemu", "Kowalskim", "Kowalscy"]),
        ("Kowalska", "f", ["Kowalskiej", "Kowalską"]),
        ("Nowak", "m", ["Nowaka", "Nowakowi", "Nowakiem", "Nowaku", "Nowakowie"]),
        ("Wróbel", "m", ["Wróbla", "Wróblowi"]),
        ("Mazur", "m", ["Mazura", "Mazurze"]),
        ("Zaręba", "m", ["Zaręby", "Zarębie", "Zarębę", "Zarębą"]),
        ("Kostka", "f", ["Kostki", "Kostce", "Kostkę"]),
        ("Matejko", "m", ["Matejki", "Matejkowi", "Matejką"]),
        ("Zielińska-Kaczmarek", "f", ["Zielińskiej-Kaczmarek"]),
        ("Kowalczyk-Nowicka", "f", ["Kowalczyk-Nowicką"]),
        ("Smith", "m", ["Smitha", "Smithowi"]),
    ],
)
def test_surname_forms(surname, gender, expected):
    forms = surname_forms(surname, gender)
    for form in expected:
        assert form in forms, form
    assert surname.upper() in forms


def test_female_consonant_surname_is_indeclinable():
    forms = surname_forms("Nowak", "f")
    assert "Nowaka" not in forms
    assert "Nowak" in forms


@pytest.mark.parametrize(
    "name,case,expected",
    [
        ("Marek", "gen", "Marka"),
        ("Marek", "dat", "Markowi"),
        ("Marek", "ins", "Markiem"),
        ("Marek", "loc", "Marku"),
        ("Paweł", "loc", "Pawle"),
        ("Piotr", "loc", "Piotrze"),
        ("Jan", "ins", "Janem"),
        ("Anna", "gen", "Anny"),
        ("Anna", "dat", "Annie"),
        ("Anna", "acc", "Annę"),
        ("Anna", "ins", "Anną"),
        ("Agnieszka", "dat", "Agnieszce"),
        ("Maria", "gen", "Marii"),
        ("Kasia", "gen", "Kasi"),
        ("Antoni", "gen", "Antoniego"),
        ("Jerzy", "dat", "Jerzemu"),
    ],
)
def test_first_name_inflection(name, case, expected):
    assert first_name_case_forms(name, None)[case] == expected


def test_inflect_multiple_first_names():
    assert inflect_first_names("Anna Maria", "gen", "f") == "Anny Marii"
    assert inflect_first_names("Marek", "nom", "m") == "Marek"
    assert inflect_first_names("Marek", "pl", "m") == "Marek"


@pytest.mark.parametrize("tokens, expected", [
    (["Nowak"], "N."),
    (["Zielińska-Kowalczyk"], "Z.-K."),
    (["Kowalski", "Nowak"], "K. N."),
    (["van", "Dijk"], "D."),
    (["Łukasiewicz"], "Ł."),
])
def test_surname_initials(tokens, expected):
    from name_forms import surname_initials
    assert surname_initials(tokens) == expected


@pytest.mark.parametrize("token, expected", [("N.", True), ("Z.-K.", True), ("Nowak", False), ("N", False)])
def test_is_initial(token, expected):
    from name_forms import is_initial
    assert is_initial(token) is expected


@pytest.mark.parametrize("word, expected", [("Janem", ("Jan", "ins")), ("Annie", ("Anna", "dat")), ("Markowi", ("Marek", "dat"))])
def test_first_name_lemma(word, expected):
    from name_forms import load_dictionary
    assert load_dictionary().first_name_lemma(word) == expected


@pytest.mark.parametrize("form, gender, case, expected", [
    ("Nowakowi", "m", "dat", "Nowak"),
    ("Kowalskiego", "m", "gen", "Kowalski"),
    ("Kowalską", "f", "acc", "Kowalska"),
    ("Dąbrowską-Kubiak", "f", "acc", "Dąbrowska-Kubiak"),
])
def test_surname_lemma(form, gender, case, expected):
    from name_forms import surname_lemma
    assert surname_lemma(form, gender, case)[0] == expected
