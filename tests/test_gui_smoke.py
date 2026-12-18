"""Test dymny interfejsu: tworzy okno, wczytuje transkrypt i wypełnia tabelę uczestników."""

import time

import pytest

from sample_factory import BASIC_ENTRIES, RICH_ENTRIES, build_transcript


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
    app.preview_var.set(False)
    output = tmp_path / "wynik.docx"
    app._set_output(output, auto=False)
    app.start_anonymization()
    assert pump(app, lambda: not app.busy and app.result_path is not None, timeout=60)
    assert output.exists()
    report = app.report_box.get("1.0", "end")
    assert "Usunięte obrazy: 4" in report
    assert "pomyślnie" in app.result_label.cget("text")
    assert str(app.open_doc_button.cget("state")) == "normal"


def test_gui_preview_then_save_with_text_exports(app, tmp_path):
    source = build_transcript(tmp_path / "zrodlo.docx", BASIC_ENTRIES)
    app.load_source(str(source))
    assert pump(app, lambda: not app.busy and app.rows)
    output = tmp_path / "wynik.docx"
    app._set_output(output, auto=False)
    app.export_txt_var.set(True)
    app.export_md_var.set(True)
    app.preview_var.set(True)
    seen = {}

    def accept_preview():
        dialog = app.preview_dialog
        if dialog is None:
            app.after(50, accept_preview)
            return
        seen["tabs"] = list(dialog.tab_formats)
        seen["txt"] = dialog.texts["txt"]
        assert not output.exists()  # podgląd niczego nie zapisuje
        dialog._accept()

    app.after(50, accept_preview)
    app.start_anonymization()
    assert pump(app, lambda: not app.busy and app.result_path is not None, timeout=60)
    assert seen["tabs"] == ["TXT (.txt)", "Markdown (.md)"]
    assert "[0:03] Marek N.: Przejdźmy" in seen["txt"]
    assert output.exists()
    txt, md = tmp_path / "wynik.txt", tmp_path / "wynik.md"
    assert txt.read_text(encoding="utf-8-sig").replace("\r\n", "\n") == seen["txt"]
    assert "**Marek N.** (0:03)" in md.read_text(encoding="utf-8-sig")
    assert "Pliki tekstowe:" in app.report_box.get("1.0", "end")
    app.export_txt_var.set(False)
    app.export_md_var.set(False)


def test_gui_preview_cancel_writes_nothing(app, tmp_path):
    source = build_transcript(tmp_path / "zrodlo.docx", BASIC_ENTRIES)
    app.load_source(str(source))
    assert pump(app, lambda: not app.busy and app.rows)
    output = tmp_path / "wynik.docx"
    app._set_output(output, auto=False)
    app.export_txt_var.set(True)
    app.preview_var.set(True)

    def cancel_preview():
        if app.preview_dialog is None:
            app.after(50, cancel_preview)
            return
        app.preview_dialog.destroy()

    app.after(50, cancel_preview)
    app.start_anonymization()
    assert pump(app, lambda: not app.busy and "anulowany" in app.progress_label.cget("text"), timeout=60)
    assert not output.exists() and not (tmp_path / "wynik.txt").exists()
    app.export_txt_var.set(False)


def _accept_review_dialogs(app, until):
    """Zatwierdza okno weryfikacji z domyślnymi wyborami (wywoływane wewnątrz pętli zdarzeń)."""
    def check():
        for widget in app.winfo_children():
            if widget.__class__.__name__ == "ReviewDialog" and hasattr(widget, "rows"):
                widget.after(300, widget._accept)  # po zakończeniu budowy okna
                return
        if not until():
            app.after(50, check)
    app.after(50, check)


def test_gui_skips_text_export_when_validation_fails(app, tmp_path):
    # „firma Nowak Consulting” i „Wilk” zostają celowo bez zmian, więc walidacja zgłasza pozostałe nazwiska
    source = build_transcript(tmp_path / "zrodlo.docx", RICH_ENTRIES)
    app.load_source(str(source))
    assert pump(app, lambda: not app.busy and app.rows)
    output = tmp_path / "wynik.docx"
    app._set_output(output, auto=False)
    app.export_txt_var.set(True)
    app.preview_var.set(False)
    _accept_review_dialogs(app, lambda: app.result_path is not None)
    app.start_anonymization()
    assert pump(app, lambda: not app.busy and app.result_path is not None, timeout=60)
    assert output.exists()
    assert not (tmp_path / "wynik.txt").exists()
    assert app.exports_skipped
    assert "NIE zostały zapisane" in app.report_box.get("1.0", "end")
    app.export_txt_var.set(False)


def test_gui_preview_blocks_copy_until_leftovers_are_confirmed(app, tmp_path):
    source = build_transcript(tmp_path / "zrodlo.docx", RICH_ENTRIES)
    app.load_source(str(source))
    assert pump(app, lambda: not app.busy and app.rows)
    output = tmp_path / "wynik.docx"
    app._set_output(output, auto=False)
    app.export_txt_var.set(True)
    app.preview_var.set(True)
    seen = {}

    def confirm_preview():
        dialog = app.preview_dialog
        if dialog is None:
            app.after(50, confirm_preview)
            return
        seen["blocked"] = dialog.blocked
        seen["copy_state"] = str(dialog.copy_button.cget("state"))
        seen["leftovers"] = list(dialog.leftovers["txt"])
        dialog.override_var.set(True)
        dialog._update_state()
        seen["copy_state_after"] = str(dialog.copy_button.cget("state"))
        dialog._accept()

    _accept_review_dialogs(app, lambda: app.preview_dialog is not None or app.result_path is not None)
    app.after(50, confirm_preview)
    app.start_anonymization()
    assert pump(app, lambda: not app.busy and app.result_path is not None, timeout=60)
    assert seen["blocked"] and seen["copy_state"] == "disabled" and seen["copy_state_after"] == "normal"
    assert "Nowak" in seen["leftovers"]
    assert (tmp_path / "wynik.txt").exists()
    assert "mimo problemów walidacji" in app.report_box.get("1.0", "end")
    app.export_txt_var.set(False)
