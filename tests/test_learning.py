"""Rozbudowujący się słownik imion: imiona wskazane ręcznie są zapamiętywane."""

import json
from dataclasses import replace

from anonymizer import TranscriptAnonymizer, names_to_learn
from name_forms import learn_first_names, load_dictionary, user_names_path
from sample_factory import build_transcript


def make_source(tmp_path):
    entries = [("Bożydar Kowalski", "0:01", "Dzień dobry."), ("Anna Nowak", "0:05", "Witam.")]
    return build_transcript(tmp_path / "nowe-imie.docx", entries, extras=False, starter="Anna Nowak")


def test_unknown_name_is_learned_after_manual_correction(tmp_path):
    source = make_source(tmp_path)
    detection = TranscriptAnonymizer(source).detect()
    person = detection.participant_by_original()["Bożydar Kowalski"]
    assert person.needs_review  # imienia nie ma w słowniku
    assert person.display == "Bożydar K."

    # Użytkownik ręcznie wskazuje imię (edycja pola „Imię po anonimizacji”)
    edited = [replace(p, display="Bożydar K.") if p.original == "Bożydar Kowalski" else p
              for p in detection.participants]
    to_learn = names_to_learn(edited, ["Bożydar Kowalski"], load_dictionary())
    assert to_learn == ["Bożydar"]
    assert learn_first_names(to_learn) == ["Bożydar"]

    # Plik zawiera wyłącznie imię – bez nazwiska
    stored = json.loads(user_names_path().read_text(encoding="utf-8"))
    assert stored["male"] == ["Bożydar"]
    assert "Kowalski" not in user_names_path().read_text(encoding="utf-8")

    # Przy kolejnym uruchomieniu imię jest już rozpoznawane
    again = TranscriptAnonymizer(source).detect().participant_by_original()["Bożydar Kowalski"]
    assert not again.needs_review
    assert load_dictionary().is_first_name("Bożydar")


def test_surname_first_order_corrected_by_user(tmp_path):
    entries = [("Kowalski Bożydar", "0:01", "Dzień dobry."), ("Nowak Marek", "0:05", "Witam.")]
    source = build_transcript(tmp_path / "odwrotnie.docx", entries, extras=False, starter="Nowak Marek")
    detection = TranscriptAnonymizer(source).detect()
    edited = [replace(p, display="Bożydar K.") if p.original == "Kowalski Bożydar" else p
              for p in detection.participants]
    assert learn_first_names(names_to_learn(edited, ["Kowalski Bożydar"], load_dictionary())) == ["Bożydar"]
    first, surnames = edited[0].resolved_tokens()
    assert first == ["Bożydar"] and surnames == ["Kowalski"]


def test_not_learned_without_manual_edit_or_for_custom_text(tmp_path):
    source = make_source(tmp_path)
    detection = TranscriptAnonymizer(source).detect()
    assert names_to_learn(detection.participants, [], load_dictionary()) == []
    custom = [replace(p, display="Osoba X") for p in detection.participants]
    assert names_to_learn(custom, [p.original for p in custom], load_dictionary()) == []


def test_known_names_and_initials_are_not_duplicated():
    assert learn_first_names(["Anna", "N.", "Marek", "123"]) == []
    assert not user_names_path().exists()
    assert learn_first_names(["Wiesława", "wiesława"]) == []  # już w słowniku
    assert learn_first_names(["Radomiła", "radomiła"]) == ["Radomiła"]
    stored = json.loads(user_names_path().read_text(encoding="utf-8"))
    assert stored["female"] == ["Radomiła"]
    assert load_dictionary().gender("Radomiła") == "f"


def test_unknown_first_name_of_person_mentioned_in_content(tmp_path):
    from anonymizer import NameReplacer

    entries = [("Nowak Marek", "0:03", "Dopytam Bożydara Kamińskiego z działu prawnego. Kamiński wie więcej.")]
    source = build_transcript(tmp_path / "wzmianka.docx", entries, extras=False)
    detection = TranscriptAnonymizer(source).detect()
    [person] = detection.mentioned
    assert person.original == "Kamiński" and person.first_hint == "Bożydara"
    assert person.include and person.needs_review
    line = "Dopytam Bożydara Kamińskiego z działu prawnego. Kamiński wie więcej."

    # Bez poprawki: znika samo nazwisko, słowo przed nim zostaje
    assert NameReplacer(detection.all_persons).anonymize_plain(line) == \
        "Dopytam Bożydara K. z działu prawnego. K. wie więcej."

    # Użytkownik wpisuje imię w mianowniku – jest odmieniane i trafia do słownika
    edited = [replace(p, display="Bożydar K.") if p is person else p for p in detection.all_persons]
    assert NameReplacer(edited).anonymize_plain(line) == \
        "Dopytam Bożydara K. z działu prawnego. Bożydar K. wie więcej."
    assert learn_first_names(names_to_learn(edited, ["Kamiński"], load_dictionary())) == ["Bożydar"]

    again = TranscriptAnonymizer(source).detect().mentioned
    assert [(p.original, p.display, p.needs_review) for p in again] == [("Bożydar Kamiński", "Bożydar K.", False)]


def test_hint_does_not_learn_unrelated_text(tmp_path):
    entries = [("Nowak Marek", "0:03", "Dopytam Bożydara Kamińskiego.")]
    source = build_transcript(tmp_path / "wzmianka2.docx", entries, extras=False)
    detection = TranscriptAnonymizer(source).detect()
    edited = [replace(p, display="Ktoś") if p.role == "mentioned" else p for p in detection.all_persons]
    assert names_to_learn(edited, ["Kamiński"], load_dictionary()) == []
