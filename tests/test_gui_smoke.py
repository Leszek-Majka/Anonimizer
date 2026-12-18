"""Test dymny interfejsu: tworzy okno, wczytuje transkrypt i wypełnia tabelę uczestników."""

import time

import pytest

from sample_factory import BASIC_ENTRIES, build_transcript


@pytest.fixture(scope="module")
def app():
    # Jedna instancja Tk na moduł – ponowne tworzenie Tk w tym samym procesie bywa zawodne.
    tkinter = pytest.importorskip("tkinter")
    try:
        from gui import App

        application = App()
    except tkinter.TclError as exc:  # brak środowiska graficznego
        pytest.skip(f"Brak środowiska graficznego: {exc}")
    application.withdraw()
    yield application
    application.destroy()


def pump(app, condition, timeout=20.0):
    deadline = time.time() + timeout
    while time.time() < deadline:
        app.update()
        if condition():
            return True
        time.sleep(0.02)
    return False


def test_gui_loads_transcript_and_lists_participants(app, tmp_path):
    source = build_transcript(tmp_path / "Spotkanie - Nowak Marek.docx", BASIC_ENTRIES)
    app.load_source(str(source))
    assert pump(app, lambda: not app.busy and app.rows)
    assert [row.participant.original for row in app.rows] == ["Nowak Marek", "Anna Kowalska", "Wiśniewski Piotr"]
    assert [row.name_var.get() for row in app.rows] == ["Marek N.", "Anna K.", "Piotr W."]
    assert app.output_var.get().endswith("Spotkanie - Marek N._ANON.docx")
    assert str(app.run_button.cget("state")) == "normal"
    # Pusta lista nazwisk ręcznych nie może zabierać miejsca tabeli uczestników
    app.update_idletasks()
    assert app.extras_frame.winfo_reqheight() < 60


def test_gui_full_run_without_ambiguities(app, tmp_path):
    source = build_transcript(tmp_path / "zrodlo.docx", BASIC_ENTRIES)
    app.load_source(str(source))
    assert pump(app, lambda: not app.busy and app.rows)
    app.rows[1].name_var.set("Ania")
    output = tmp_path / "wynik.docx"
    app._set_output(output, auto=False)
    app.start_anonymization()
    assert pump(app, lambda: not app.busy and app.result_path is not None, timeout=60)
    assert output.exists()
    report = app.report_box.get("1.0", "end")
    assert "Usunięte obrazy: 4" in report
    assert "pomyślnie" in app.result_label.cget("text")
    assert str(app.open_doc_button.cget("state")) == "normal"
