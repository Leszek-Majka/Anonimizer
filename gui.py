"""Interfejs graficzny aplikacji „Anonimizator transkryptów” (CustomTkinter).

Interfejs jedynie zbiera decyzje użytkownika i wyświetla wyniki; całe
przetwarzanie dokumentów realizują moduły ``anonymizer``, ``docx_cleaner``
i ``validator``. Ciężkie operacje są wykonywane w wątku roboczym, aby okno
nie przestawało odpowiadać przy wielogodzinnych transkryptach.

Aplikacja nie zapisuje ustawień, logów ani mapowania imion i nazwisk. Jedyny
zapisywany plik to lista samych imion wskazanych ręcznie przez użytkownika
(``%APPDATA%\\AnonimizatorTranskryptow\\imiona_uzytkownika.json``), bez nazwisk.
"""

from __future__ import annotations

import os
import queue
import re
import subprocess
import threading
from dataclasses import replace
from pathlib import Path
from tkinter import filedialog, messagebox

import customtkinter as ctk

from anonymizer import (
    ExtraSurname,
    NameReplacer,
    TranscriptAnonymizer,
    anonymized_file_name,
    names_to_learn,
    same_path,
)
from name_forms import learn_first_names, load_dictionary, user_names_path
from ooxml import DocxError
from speaker_detector import Participant, duplicate_name_warnings
from text_export import (
    FORMAT_LABELS,
    FORMAT_MD,
    FORMAT_TXT,
    export_paths,
    export_transcript,
    render,
)
from validator import (
    STATUS_FAILED,
    STATUS_SUCCESS,
    build_report_text,
    collect_warnings,
    overall_status,
    validate_output,
)

APP_TITLE = "Anonimizator transkryptów"
COLOR_OK = "#2e7d32"
COLOR_WARN = "#c77700"
COLOR_ERROR = "#c62828"
MAX_REVIEW_ROWS = 400


class ParticipantRow:
    """Wiersz tabeli osób z polem edycji imienia."""

    def __init__(self, app: "App", parent, row: int, participant: Participant) -> None:
        self.participant = participant
        self.default_display = participant.display
        self.edited = False  # czy użytkownik ręcznie poprawiał imię
        self._programmatic = False
        self.include_var = ctk.BooleanVar(value=participant.include)
        self.name_var = ctk.StringVar(value=participant.display)
        self.checkbox = ctk.CTkCheckBox(parent, text="", variable=self.include_var, width=24,
                                        command=app.on_participants_changed)
        self.checkbox.grid(row=row, column=0, padx=(8, 4), pady=3)
        prefix = "⚠ " if participant.needs_review else ""
        self.label = ctk.CTkLabel(parent, text=prefix + participant.original, anchor="w")
        self.label.grid(row=row, column=1, sticky="w", padx=6, pady=3)
        self.entry = ctk.CTkEntry(parent, textvariable=self.name_var, width=200)
        self.entry.grid(row=row, column=2, sticky="w", padx=6, pady=3)
        self.count = ctk.CTkLabel(parent, text=str(participant.count), anchor="e", width=60)
        self.count.grid(row=row, column=3, sticky="e", padx=6, pady=3)
        notes = "Do weryfikacji: " + "; ".join(participant.reasons) if participant.reasons else "OK"
        self.notes = ctk.CTkLabel(parent, text=notes, anchor="w", justify="left", wraplength=360,
                                  text_color=COLOR_WARN if participant.reasons else COLOR_OK)
        self.notes.grid(row=row, column=4, sticky="w", padx=6, pady=3)
        self.name_var.trace_add("write", lambda *_: self._on_write(app))

    def _on_write(self, app: "App") -> None:
        if not self._programmatic:
            self.edited = True
        app.on_participants_changed()

    def apply_default(self, display: str) -> None:
        """Ustawia nową domyślną nazwę (np. po przełączeniu inicjału), jeśli nie była edytowana."""
        self.default_display = display
        if not self.edited:
            self._programmatic = True
            self.name_var.set(display)
            self._programmatic = False

    def current(self) -> Participant:
        display = self.name_var.get().strip() or self.default_display
        return replace(self.participant, display=display, include=bool(self.include_var.get()))


class ExtraSurnameDialog(ctk.CTkToplevel):
    """Okno dodawania nazwiska do usunięcia."""

    def __init__(self, master) -> None:
        super().__init__(master)
        self.title("Dodaj nazwisko do usunięcia")
        self.resizable(False, False)
        self.result: ExtraSurname | None = None
        ctk.CTkLabel(self, text="Nazwisko do usunięcia:").grid(row=0, column=0, sticky="w", padx=14, pady=(14, 4))
        self.surname = ctk.CTkEntry(self, width=280)
        self.surname.grid(row=0, column=1, padx=14, pady=(14, 4))
        ctk.CTkLabel(self, text="Imię do wstawienia (opcjonalnie):").grid(row=1, column=0, sticky="w", padx=14, pady=4)
        self.first = ctk.CTkEntry(self, width=280)
        self.first.grid(row=1, column=1, padx=14, pady=4)
        ctk.CTkLabel(
            self,
            text="Jeżeli podasz imię, „Jan Zieliński” → „Jan Z.”, a samo „Zieliński” → „Jan Z.” (w odpowiedniej\n"
                 "formie). Bez imienia zostanie tylko pierwsza litera nazwiska („Z.”).",
            justify="left", text_color="gray",
        ).grid(row=2, column=0, columnspan=2, sticky="w", padx=14, pady=4)
        buttons = ctk.CTkFrame(self, fg_color="transparent")
        buttons.grid(row=3, column=0, columnspan=2, sticky="e", padx=14, pady=(8, 14))
        ctk.CTkButton(buttons, text="Anuluj", width=100, fg_color="gray", command=self.destroy).pack(side="right", padx=4)
        ctk.CTkButton(buttons, text="Dodaj", width=100, command=self._accept).pack(side="right", padx=4)
        self.bind("<Return>", lambda _: self._accept())
        self.bind("<Escape>", lambda _: self.destroy())
        self.transient(master)
        self.after(50, self._focus)

    def _focus(self) -> None:
        try:
            self.grab_set()
        except Exception:
            pass
        self.surname.focus_set()

    def _accept(self) -> None:
        surname = " ".join(self.surname.get().split())
        first = " ".join(self.first.get().split())
        if not surname or not any(ch.isalpha() for ch in surname):
            messagebox.showwarning(APP_TITLE, "Podaj nazwisko do usunięcia.", parent=self)
            return
        self.result = ExtraSurname(surname=surname, first_name=first)
        self.destroy()


class ReviewDialog(ctk.CTkToplevel):
    """Weryfikacja niejednoznacznych wystąpień nazwisk."""

    def __init__(self, master, occurrences) -> None:
        super().__init__(master)
        self.title("Weryfikacja niejednoznacznych wystąpień")
        self.geometry("1000x620")
        self.minsize(760, 420)
        self.decisions: dict | None = None
        self.rows = []
        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(1, weight=1)
        intro = (
            f"Znaleziono {len(occurrences)} wystąpień, których nie można jednoznacznie powiązać z uczestnikiem "
            "(np. nazwa firmy, popularne słowo, kilku uczestników o tym samym nazwisku).\n"
            "Zaznacz wystąpienia, które mają zostać zastąpione. Niezaznaczone pozostaną bez zmian "
            "i zostaną wykazane w raporcie walidacji. Nazwiska zapisane małymi lub wielkimi literami "
            "(np. „nowaka”) są zaznaczone wstępnie – odznacz je, jeśli to zwykłe słowa."
        )
        ctk.CTkLabel(self, text=intro, justify="left", wraplength=940, anchor="w").grid(
            row=0, column=0, sticky="ew", padx=14, pady=(12, 6))
        frame = ctk.CTkScrollableFrame(self)
        frame.grid(row=1, column=0, sticky="nsew", padx=14, pady=6)
        frame.grid_columnconfigure(1, weight=1)
        for header, column in (("Zastąp", 0), ("Kontekst i powód", 1), ("Zastąp tekstem", 2)):
            ctk.CTkLabel(frame, text=header, font=ctk.CTkFont(weight="bold")).grid(
                row=0, column=column, sticky="w", padx=6, pady=(0, 4))
        for index, occurrence in enumerate(occurrences[:MAX_REVIEW_ROWS], start=1):
            var = ctk.BooleanVar(value=occurrence.suggested)
            replacement = ctk.StringVar(value=occurrence.replacement)
            ctk.CTkCheckBox(frame, text="", variable=var, width=24).grid(row=index, column=0, padx=6, pady=4, sticky="n")
            text = f"{occurrence.location}: {occurrence.context}\nPowód: {occurrence.reason}"
            ctk.CTkLabel(frame, text=text, justify="left", anchor="w", wraplength=640).grid(
                row=index, column=1, sticky="w", padx=6, pady=4)
            ctk.CTkEntry(frame, textvariable=replacement, width=160).grid(row=index, column=2, padx=6, pady=4, sticky="n")
            self.rows.append((occurrence, var, replacement))
        if len(occurrences) > MAX_REVIEW_ROWS:
            ctk.CTkLabel(
                frame, text=f"Wyświetlono pierwsze {MAX_REVIEW_ROWS} wystąpień; pozostałe zostaną pozostawione bez zmian.",
                text_color=COLOR_WARN,
            ).grid(row=MAX_REVIEW_ROWS + 1, column=0, columnspan=3, sticky="w", padx=6, pady=6)
        buttons = ctk.CTkFrame(self, fg_color="transparent")
        buttons.grid(row=2, column=0, sticky="ew", padx=14, pady=(6, 12))
        ctk.CTkButton(buttons, text="Zaznacz wszystkie", width=140, command=lambda: self._set_all(True)).pack(side="left", padx=4)
        ctk.CTkButton(buttons, text="Odznacz wszystkie", width=140, command=lambda: self._set_all(False)).pack(side="left", padx=4)
        ctk.CTkButton(buttons, text="Anuluj", width=110, fg_color="gray", command=self.destroy).pack(side="right", padx=4)
        ctk.CTkButton(buttons, text="Kontynuuj anonimizację", width=190, command=self._accept).pack(side="right", padx=4)
        self.transient(master)
        self.after(50, self._grab)

    def _grab(self) -> None:
        try:
            self.grab_set()
        except Exception:
            pass

    def _set_all(self, value: bool) -> None:
        for _, var, _ in self.rows:
            var.set(value)

    def _accept(self) -> None:
        self.decisions = {occ.key: rep.get() for occ, var, rep in self.rows if var.get()}
        self.destroy()


_SPEAKER_LEAD_RE = {
    FORMAT_TXT: re.compile(r"^\[[\d:]+\] [^\n]*?:", re.MULTILINE),
    FORMAT_MD: re.compile(r"^\*\*.+?\*\* \([\d:]+\):", re.MULTILINE),
}
# „Markowi N.”, „Anna Maria Z.-K.” – miejsca, w których nazwisko zastąpiono inicjałem
_INITIAL_RE = re.compile(r"[^\W\d_]+ [A-ZĄĆĘŁŃÓŚŹŻ]\.(?:-[A-ZĄĆĘŁŃÓŚŹŻ]\.)*")


class PreviewDialog(ctk.CTkToplevel):
    """Podgląd zwalidowanej, zanonimizowanej treści przed zapisem plików.

    Treść pochodzi z dokumentu przygotowanego w pamięci – po zatwierdzeniu zapisywane
    są dokładnie te same dane. Jeżeli walidacja wykryła problemy, pozostałe nazwiska są
    wyróżnione na czerwono, a kopiowanie i zapis TXT/Markdown wymagają świadomego potwierdzenia.
    """

    def __init__(self, master, transcript, formats: list[str], files: list[Path], validation, replacer) -> None:
        super().__init__(master)
        self.title("Podgląd przed zapisem")
        self.geometry("1000x720")
        self.minsize(760, 500)
        self.accepted = False
        self.validation_passed = validation.passed
        self.texts: dict[str, str] = {}
        self.leftovers: dict[str, list[str]] = {}
        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(2, weight=1)

        speakers = ", ".join(transcript.speakers) or "brak"
        intro = (
            f"Tak będzie wyglądać treść po anonimizacji: {len(transcript.turns)} wypowiedzi. Mówcy: {speakers}.\n"
            "Kolorem wyróżniono mówców i miejsca, w których nazwisko zastąpiono inicjałem; na czerwono – "
            "nazwiska, które pozostały w tekście, na pomarańczowo – słowa, które mogą być nazwiskami.\n"
            "Zostaną zapisane: " + ", ".join(path.name for path in files)
        )
        ctk.CTkLabel(self, text=intro, justify="left", wraplength=950, anchor="w").grid(
            row=0, column=0, sticky="ew", padx=14, pady=(12, 4))

        if validation.passed:
            status, color = "Walidacja: nie wykryto nazwisk uczestników ani obrazów.", COLOR_OK
        else:
            status = "Walidacja wykryła problemy:\n" + "\n".join(f"• {error}" for error in validation.errors)
            for location, context in (validation.surname_hits + validation.xml_surname_hits)[:5]:
                status += f"\n   – {location}: {context}"
            color = COLOR_ERROR
        if validation.word_hits:
            status += f"\nDo sprawdzenia: {len(validation.word_hits)} słów pisanych małą literą, które mogą być nazwiskami."
        ctk.CTkLabel(self, text=status, justify="left", wraplength=950, anchor="w", text_color=color).grid(
            row=1, column=0, sticky="ew", padx=14, pady=(0, 4))

        self.tabs = ctk.CTkTabview(self)
        self.tabs.grid(row=2, column=0, sticky="nsew", padx=14, pady=4)
        self.tab_formats: dict[str, str] = {}
        regex = replacer.surname_regex
        for fmt in formats or [FORMAT_TXT]:
            name = f"{FORMAT_LABELS[fmt]} (.{fmt})" if formats else "Treść dokumentu"
            self.tab_formats[name] = fmt
            tab = self.tabs.add(name)
            tab.grid_columnconfigure(0, weight=1)
            tab.grid_rowconfigure(0, weight=1)
            text = render(transcript, fmt)
            self.texts[fmt] = text
            box = ctk.CTkTextbox(tab, wrap="word", font=ctk.CTkFont(family="Consolas", size=13))
            box.grid(row=0, column=0, sticky="nsew")
            box.insert("1.0", text)
            box.tag_config("speaker", foreground="#1565c0")
            box.tag_config("anon", foreground=COLOR_OK)
            box.tag_config("leftover", foreground="white", background=COLOR_ERROR)
            box.tag_config("word", foreground="black", background="#ffcc80")
            for tag, pattern in (("speaker", _SPEAKER_LEAD_RE[fmt]), ("anon", _INITIAL_RE)):
                for match in pattern.finditer(text):
                    box.tag_add(tag, f"1.0+{match.start()}c", f"1.0+{match.end()}c")
            self.leftovers[fmt] = []
            for match in regex.finditer(text) if regex is not None else ():
                word = replacer.is_probable_common_word(match.group(0))
                if not word:
                    self.leftovers[fmt].append(match.group(0))
                box.tag_add("word" if word else "leftover", f"1.0+{match.start()}c", f"1.0+{match.end()}c")
            box.configure(state="disabled")

        self.override_var = ctk.BooleanVar(value=False)
        self.blocked = not validation.passed or any(self.leftovers.values())
        if self.blocked:
            what = "zapis plików TXT/Markdown i kopiowanie" if formats else "kopiowanie"
            ctk.CTkCheckBox(
                self, variable=self.override_var, command=self._update_state,
                text=f"Sprawdziłem: pozostawione nazwiska są zamierzone (np. nazwa firmy) – pozwól na {what}",
                text_color=COLOR_ERROR,
            ).grid(row=3, column=0, sticky="w", padx=14, pady=(4, 0))

        buttons = ctk.CTkFrame(self, fg_color="transparent")
        buttons.grid(row=4, column=0, sticky="ew", padx=14, pady=(6, 12))
        self.copy_button = ctk.CTkButton(buttons, text="Kopiuj do schowka", width=160, command=self._copy)
        self.copy_button.pack(side="left", padx=4)
        self.copy_label = ctk.CTkLabel(buttons, text="", text_color="gray")
        self.copy_label.pack(side="left", padx=8)
        ctk.CTkButton(buttons, text="Anuluj", width=110, fg_color="gray", command=self.destroy).pack(side="right", padx=4)
        ctk.CTkButton(buttons, text="Zapisz", width=150, command=self._accept).pack(side="right", padx=4)
        self._update_state()
        self.bind("<Escape>", lambda _: self.destroy())
        self.transient(master)
        self.after(50, self._grab)

    @property
    def allow_export(self) -> bool:
        """Czy wolno kopiować treść i zapisać pliki TXT/Markdown."""
        return not self.blocked or bool(self.override_var.get())

    def _update_state(self) -> None:
        self.copy_button.configure(state="normal" if self.allow_export else "disabled")
        if not self.allow_export:
            self.copy_label.configure(text="Kopiowanie zablokowane – w tekście zostały nazwiska.")
        elif self.copy_label.cget("text").startswith("Kopiowanie zablokowane"):
            self.copy_label.configure(text="")

    def _grab(self) -> None:
        try:
            self.grab_set()
        except Exception:
            pass

    def current_format(self) -> str:
        return self.tab_formats.get(self.tabs.get(), FORMAT_TXT)

    def _copy(self) -> None:
        if not self.allow_export:
            return
        self.clipboard_clear()
        self.clipboard_append(self.texts[self.current_format()])
        self.copy_label.configure(text="Skopiowano.")

    def _accept(self) -> None:
        self.accepted = True
        self.destroy()


class App(ctk.CTk):
    """Główne okno aplikacji."""

    def __init__(self) -> None:
        super().__init__()
        ctk.set_appearance_mode("system")
        ctk.set_default_color_theme("blue")
        self.title(APP_TITLE)
        self.geometry("1180x860")
        self.minsize(980, 700)

        self.engine: TranscriptAnonymizer | None = None
        self.detection = None
        self.rows: list[ParticipantRow] = []
        self.mention_rows: list[ParticipantRow] = []
        self.extras: list[ExtraSurname] = []
        self.keep_initial_var = ctk.BooleanVar(value=True)
        self.export_txt_var = ctk.BooleanVar(value=False)
        self.export_md_var = ctk.BooleanVar(value=False)
        self.preview_var = ctk.BooleanVar(value=True)
        self.preview_dialog: PreviewDialog | None = None
        self.export_files: list[Path] = []
        self.exports_skipped = False
        self._edited_originals: list[str] = []
        self.output_is_auto = True
        self.result_path: Path | None = None
        self.busy = False
        self.events: queue.Queue = queue.Queue()
        self._setting_output = False

        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(2, weight=1)
        self._build_header()
        self._build_files()
        self._build_participants()
        self._build_actions()
        self._build_results()
        self.after(100, self._poll_events)

    # ------------------------------------------------------------------ UI
    def _build_header(self) -> None:
        frame = ctk.CTkFrame(self, fg_color="transparent")
        frame.grid(row=0, column=0, sticky="ew", padx=18, pady=(14, 4))
        ctk.CTkLabel(frame, text=APP_TITLE, font=ctk.CTkFont(size=22, weight="bold")).pack(anchor="w")
        ctk.CTkLabel(
            frame,
            text="Usuwa nazwiska uczestników i zdjęcia profilowe z transkryptów Microsoft Teams (.docx). "
                 "Przetwarzanie odbywa się wyłącznie lokalnie na tym komputerze.",
            text_color="gray",
        ).pack(anchor="w")

    def _build_files(self) -> None:
        frame = ctk.CTkFrame(self)
        frame.grid(row=1, column=0, sticky="ew", padx=18, pady=6)
        frame.grid_columnconfigure(1, weight=1)
        self.source_button = ctk.CTkButton(frame, text="Wybierz transkrypt", width=200, command=self.choose_source)
        self.source_button.grid(row=0, column=0, padx=10, pady=(10, 5))
        self.source_var = ctk.StringVar()
        self.source_entry = ctk.CTkEntry(frame, textvariable=self.source_var,
                                         placeholder_text="Ścieżka do pliku źródłowego (.docx)")
        self.source_entry.grid(row=0, column=1, sticky="ew", padx=10, pady=(10, 5))
        self.source_entry.bind("<Return>", lambda _: self.load_source(self.source_var.get().strip().strip('"')))

        self.output_button = ctk.CTkButton(frame, text="Wybierz miejsce zapisu", width=200, command=self.choose_output)
        self.output_button.grid(row=1, column=0, padx=10, pady=(5, 10))
        self.output_var = ctk.StringVar()
        self.output_entry = ctk.CTkEntry(frame, textvariable=self.output_var,
                                         placeholder_text="Ścieżka do pliku wynikowego (.docx)")
        self.output_entry.grid(row=1, column=1, sticky="ew", padx=10, pady=(5, 10))
        self.output_var.trace_add("write", self._on_output_edited)

        options = ctk.CTkFrame(frame, fg_color="transparent")
        options.grid(row=2, column=0, columnspan=2, sticky="ew", padx=10, pady=(0, 10))
        ctk.CTkLabel(options, text="Zapisz też jako:").pack(side="left", padx=(0, 8))
        self.export_txt_checkbox = ctk.CTkCheckBox(options, text="TXT", variable=self.export_txt_var)
        self.export_txt_checkbox.pack(side="left", padx=4)
        self.export_md_checkbox = ctk.CTkCheckBox(options, text="Markdown (.md)", variable=self.export_md_var)
        self.export_md_checkbox.pack(side="left", padx=4)
        ctk.CTkLabel(options, text="czysty tekst wypowiedzi do dalszej analizy, np. w narzędziach AI",
                     text_color="gray").pack(side="left", padx=8)
        self.preview_checkbox = ctk.CTkCheckBox(options, text="Pokaż podgląd przed zapisem", variable=self.preview_var)
        self.preview_checkbox.pack(side="right")

    def _build_participants(self) -> None:
        frame = ctk.CTkFrame(self)
        frame.grid(row=2, column=0, sticky="nsew", padx=18, pady=6)
        frame.grid_columnconfigure(0, weight=1)
        frame.grid_rowconfigure(1, weight=1)
        top = ctk.CTkFrame(frame, fg_color="transparent")
        top.grid(row=0, column=0, sticky="ew", padx=10, pady=(8, 2))
        ctk.CTkLabel(top, text="Wykryte osoby", font=ctk.CTkFont(size=16, weight="bold")).pack(side="left")
        self.summary_label = ctk.CTkLabel(top, text="Wybierz transkrypt, aby wykryć uczestników.", text_color="gray")
        self.summary_label.pack(side="left", padx=12)
        self.initial_checkbox = ctk.CTkCheckBox(top, text="Zostaw pierwszą literę nazwiska (np. „Marek N.”)",
                                                variable=self.keep_initial_var, command=self.on_initial_toggled)
        self.initial_checkbox.pack(side="right")

        self.tabs = ctk.CTkTabview(frame, height=220)
        self.tabs.grid(row=1, column=0, sticky="nsew", padx=10, pady=(0, 4))
        self.tab_speakers = self.tabs.add("Uczestnicy spotkania")
        self.tab_mentioned = self.tabs.add("Inne osoby wymienione w treści")
        for tab in (self.tab_speakers, self.tab_mentioned):
            tab.grid_columnconfigure(0, weight=1)
            tab.grid_rowconfigure(0, weight=1)
        self.table = ctk.CTkScrollableFrame(self.tab_speakers)
        self.table.grid(row=0, column=0, sticky="nsew")
        self.table.grid_columnconfigure(4, weight=1)
        self.mention_table = ctk.CTkScrollableFrame(self.tab_mentioned)
        self.mention_table.grid(row=0, column=0, sticky="nsew")
        self.mention_table.grid_columnconfigure(4, weight=1)
        self._table_headers()

        self.duplicate_label = ctk.CTkLabel(frame, text="", text_color=COLOR_WARN, justify="left", anchor="w",
                                            height=20)
        self.duplicate_label.grid(row=2, column=0, sticky="ew", padx=12)

        extras = ctk.CTkFrame(frame, fg_color="transparent", height=36)
        extras.grid(row=3, column=0, sticky="ew", padx=10, pady=(4, 10))
        self.extra_button = ctk.CTkButton(extras, text="Dodaj nazwisko do usunięcia", width=220,
                                          command=self.add_extra_surname)
        self.extra_button.pack(side="left")
        # Uwaga: pusta ramka CTkFrame domyślnie rezerwuje 200 px wysokości.
        self.extras_frame = ctk.CTkFrame(extras, fg_color="transparent", height=28)
        self.extras_frame.pack(side="left", fill="x", expand=True, padx=10)

    def _table_headers(self) -> None:
        bold = ctk.CTkFont(weight="bold")
        tables = (
            (self.table, ["Anonimizuj", "Oryginalna nazwa uczestnika", "Imię po anonimizacji",
                          "Liczba wypowiedzi", "Uwagi"]),
            (self.mention_table, ["Anonimizuj", "Osoba wymieniona w treści", "Imię po anonimizacji",
                                  "Liczba wystąpień", "Uwagi"]),
        )
        for table, headers in tables:
            for column, header in enumerate(headers):
                ctk.CTkLabel(table, text=header, font=bold, anchor="w").grid(
                    row=0, column=column, sticky="w", padx=6, pady=(2, 6))

    def _build_actions(self) -> None:
        frame = ctk.CTkFrame(self)
        frame.grid(row=3, column=0, sticky="ew", padx=18, pady=6)
        frame.grid_columnconfigure(1, weight=1)
        self.run_button = ctk.CTkButton(frame, text="Anonimizuj", width=200, height=40,
                                        font=ctk.CTkFont(size=15, weight="bold"), command=self.start_anonymization,
                                        state="disabled")
        self.run_button.grid(row=0, column=0, rowspan=2, padx=10, pady=10)
        self.progress = ctk.CTkProgressBar(frame)
        self.progress.grid(row=0, column=1, sticky="ew", padx=10, pady=(14, 2))
        self.progress.set(0)
        self.progress_label = ctk.CTkLabel(frame, text="", text_color="gray", anchor="w")
        self.progress_label.grid(row=1, column=1, sticky="ew", padx=10, pady=(0, 8))

    def _build_results(self) -> None:
        frame = ctk.CTkFrame(self)
        frame.grid(row=4, column=0, sticky="ew", padx=18, pady=(6, 14))
        frame.grid_columnconfigure(0, weight=1)
        self.result_label = ctk.CTkLabel(frame, text="", font=ctk.CTkFont(size=15, weight="bold"), anchor="w")
        self.result_label.grid(row=0, column=0, sticky="ew", padx=12, pady=(8, 2))
        self.report_box = ctk.CTkTextbox(frame, height=140, wrap="word")
        self.report_box.grid(row=1, column=0, sticky="ew", padx=10, pady=4)
        self.report_box.configure(state="disabled")
        buttons = ctk.CTkFrame(frame, fg_color="transparent")
        buttons.grid(row=2, column=0, sticky="ew", padx=10, pady=(4, 10))
        self.open_doc_button = ctk.CTkButton(buttons, text="Otwórz dokument wynikowy", width=220,
                                             command=self.open_result, state="disabled")
        self.open_doc_button.pack(side="left", padx=(0, 8))
        self.open_dir_button = ctk.CTkButton(buttons, text="Otwórz folder wynikowy", width=220,
                                             command=self.open_result_folder, state="disabled")
        self.open_dir_button.pack(side="left")

    # ------------------------------------------------------------- pliki
    def choose_source(self) -> None:
        if self.busy:
            return
        path = filedialog.askopenfilename(
            parent=self, title="Wybierz transkrypt Microsoft Teams",
            filetypes=[("Dokument Word", "*.docx"), ("Wszystkie pliki", "*.*")],
        )
        if path:
            self.load_source(path)

    def choose_output(self) -> None:
        if self.busy:
            return
        current = Path(self.output_var.get()) if self.output_var.get() else None
        path = filedialog.asksaveasfilename(
            parent=self, title="Wybierz miejsce zapisu dokumentu wynikowego",
            defaultextension=".docx", filetypes=[("Dokument Word", "*.docx")],
            initialdir=str(current.parent) if current else None,
            initialfile=current.name if current else None,
            confirmoverwrite=False,
        )
        if path:
            self._set_output(path, auto=False)

    def _set_output(self, path: str | Path, auto: bool) -> None:
        self._setting_output = True
        self.output_var.set(str(path))
        self._setting_output = False
        self.output_is_auto = auto

    def _on_output_edited(self, *_):
        if not self._setting_output:
            self.output_is_auto = False

    def load_source(self, path: str) -> None:
        if not path or self.busy:
            return
        self.source_var.set(path)
        self._clear_table()
        self._reset_result()
        self.summary_label.configure(text="Analiza dokumentu…", text_color="gray")
        self._set_busy(True, "Wczytywanie i wykrywanie uczestników…")
        keep_initial = bool(self.keep_initial_var.get())  # zmienne Tk odczytujemy tylko w wątku głównym
        threading.Thread(target=self._load_worker, args=(path, keep_initial), daemon=True).start()

    def _load_worker(self, path: str, keep_initial: bool) -> None:
        try:
            engine = TranscriptAnonymizer(path, keep_initial=keep_initial)
            detection = engine.detect()
            self.events.put(("loaded", engine, detection))
        except (DocxError, OSError, ValueError) as exc:
            self.events.put(("error", f"Nie można wczytać dokumentu:\n{exc}"))
        except Exception as exc:  # nieoczekiwany błąd – bez zapisu do logów
            self.events.put(("error", f"Nieoczekiwany błąd podczas wczytywania dokumentu:\n{exc}"))

    # ---------------------------------------------------------- tabela
    def _clear_table(self) -> None:
        for table in (self.table, self.mention_table):
            for child in table.winfo_children():
                child.destroy()
        self.rows = []
        self.mention_rows = []
        self._table_headers()
        self.duplicate_label.configure(text="")

    def _populate(self, detection) -> None:
        self._clear_table()
        for index, participant in enumerate(detection.participants, start=1):
            self.rows.append(ParticipantRow(self, self.table, index, participant))
        for index, person in enumerate(detection.mentioned, start=1):
            self.mention_rows.append(ParticipantRow(self, self.mention_table, index, person))
        if not detection.mentioned:
            ctk.CTkLabel(self.mention_table, text="Nie wykryto innych osób wymienionych z imienia i nazwiska.",
                         text_color="gray").grid(row=1, column=0, columnspan=5, sticky="w", padx=6, pady=6)
        persons = detection.participants + detection.mentioned
        review = sum(1 for p in persons if p.needs_review)
        text = (f"{len(detection.participants)} uczestników, {len(detection.turns)} wypowiedzi, "
                f"{len(detection.mentioned)} innych osób w treści")
        if review:
            text += f" – {review} do weryfikacji (⚠)"
        self.summary_label.configure(text=text, text_color=COLOR_WARN if review else "gray")
        if not detection.participants:
            self.summary_label.configure(
                text="Nie wykryto uczestników – dokument może nie być transkryptem Teams. "
                     "Możesz dodać nazwiska ręcznie.", text_color=COLOR_WARN)
        self.on_participants_changed()

    def current_participants(self) -> list[Participant]:
        """Uczestnicy spotkania oraz inne osoby wymienione w treści – z poprawkami użytkownika."""
        return [row.current() for row in self.rows + self.mention_rows]

    def on_initial_toggled(self) -> None:
        keep = bool(self.keep_initial_var.get())
        if self.engine is not None:
            self.engine.keep_initial = keep
        for row in self.rows + self.mention_rows:
            row.apply_default(row.participant.display_for(keep))
        self.on_participants_changed()

    def on_participants_changed(self) -> None:
        participants = self.current_participants()
        warnings = duplicate_name_warnings(participants)
        self.duplicate_label.configure(text="\n".join("⚠ " + w for w in warnings))
        if self.engine is not None and self.output_is_auto:
            replacer = NameReplacer(participants, self.extras, keep_initial=bool(self.keep_initial_var.get()))
            name = anonymized_file_name(self.engine.source.stem, replacer)
            self._set_output(self.engine.source.with_name(name), auto=True)

    # ---------------------------------------------------- nazwiska ręczne
    def add_extra_surname(self) -> None:
        if self.busy:
            return
        dialog = ExtraSurnameDialog(self)
        self.wait_window(dialog)
        if dialog.result:
            self.extras.append(dialog.result)
            self._refresh_extras()
            self.on_participants_changed()

    def _refresh_extras(self) -> None:
        for child in self.extras_frame.winfo_children():
            child.destroy()
        for index, extra in enumerate(self.extras):
            label = extra.surname + (f" → {extra.first_name}" if extra.first_name else " → (inicjał)")
            chip = ctk.CTkFrame(self.extras_frame, corner_radius=12)
            chip.pack(side="left", padx=3)
            ctk.CTkLabel(chip, text=label).pack(side="left", padx=(8, 2))
            ctk.CTkButton(chip, text="✕", width=24, height=22, fg_color="transparent", text_color=("black", "white"),
                          hover_color=("gray80", "gray30"),
                          command=lambda i=index: self._remove_extra(i)).pack(side="left", padx=(0, 4))

    def _remove_extra(self, index: int) -> None:
        if 0 <= index < len(self.extras):
            del self.extras[index]
            self._refresh_extras()
            self.on_participants_changed()

    # ------------------------------------------------------ anonimizacja
    def start_anonymization(self) -> None:
        if self.busy or self.engine is None:
            return
        output_text = self.output_var.get().strip().strip('"')
        if not output_text:
            messagebox.showwarning(APP_TITLE, "Wybierz miejsce zapisu dokumentu wynikowego.", parent=self)
            return
        output = Path(output_text)
        if output.suffix.lower() != ".docx":
            output = output.with_suffix(".docx")
            self._set_output(output, auto=self.output_is_auto)
        if same_path(output, self.engine.source):
            messagebox.showerror(APP_TITLE, "Plik wynikowy nie może nadpisać pliku źródłowego. Wybierz inną nazwę.",
                                 parent=self)
            return
        if not output.parent.exists():
            messagebox.showerror(APP_TITLE, f"Folder docelowy nie istnieje:\n{output.parent}", parent=self)
            return
        formats = self.selected_formats()
        existing = [path for path in [output, *export_paths(output, formats)] if path.exists()]
        overwrite = False
        if existing:
            listing = "\n".join(str(path) for path in existing)
            noun = "Plik wynikowy już istnieje" if len(existing) == 1 else "Pliki wynikowe już istnieją"
            if not messagebox.askyesno(APP_TITLE, f"{noun}:\n{listing}\n\nCzy chcesz nadpisać?",
                                       parent=self, icon="warning"):
                return
            overwrite = True
        participants = self.current_participants()
        self._edited_originals = [row.participant.original for row in self.rows + self.mention_rows if row.edited]
        self.engine.keep_initial = bool(self.keep_initial_var.get())
        extras = list(self.extras)
        if not any(p.include for p in participants) and not extras:
            if not messagebox.askyesno(
                APP_TITLE, "Żaden uczestnik nie jest zaznaczony do anonimizacji. Czy usunąć tylko obrazy i metadane?",
                parent=self,
            ):
                return
        self._reset_result()
        self._set_busy(True, "Analiza wystąpień nazwisk…")
        job = {"output": output, "overwrite": overwrite, "participants": participants, "extras": extras,
               "formats": formats, "decisions": {}, "preview": bool(self.preview_var.get())}
        threading.Thread(target=self._analyze_worker, args=(job,), daemon=True).start()

    def selected_formats(self) -> list[str]:
        formats = []
        if self.export_txt_var.get():
            formats.append(FORMAT_TXT)
        if self.export_md_var.get():
            formats.append(FORMAT_MD)
        return formats

    def _progress(self, fraction: float, message: str) -> None:
        self.events.put(("progress", fraction, message))

    def _analyze_worker(self, job: dict) -> None:
        try:
            plan = self.engine.analyze(job["participants"], job["extras"],
                                       progress=lambda f, m: self._progress(f * 0.45, m))
            self.events.put(("analyzed", job, plan))
        except Exception as exc:
            self.events.put(("error", f"Błąd podczas analizy dokumentu:\n{exc}"))

    def _prepare_worker(self, job: dict) -> None:
        """Anonimizacja w pamięci i walidacja wyniku – przed podglądem i przed zapisem czegokolwiek."""
        participants, extras = job["participants"], job["extras"]
        try:
            prepared = self.engine.prepare(participants, extras, job["decisions"],
                                           progress=lambda f, m: self._progress(0.45 + f * 0.4, m))
            self._progress(0.88, "Walidacja dokumentu wynikowego…")
            replacer = NameReplacer(participants, extras, keep_initial=self.engine.keep_initial)
            validation = validate_output(job["output"], self.detection.turns, prepared.expected_names, replacer,
                                         data=prepared.data)
            transcript = self.engine.transcript(prepared)
            if len(transcript.turns) != len(self.detection.turns):
                validation.warnings.append(
                    f"Treść tekstowa zawiera {len(transcript.turns)} wypowiedzi, a dokument źródłowy "
                    f"{len(self.detection.turns)}. Sprawdź ją przed dalszym użyciem.")
            self.events.put(("prepared", job, prepared, validation, transcript, replacer))
        except Exception as exc:
            self.events.put(("error", f"Błąd podczas anonimizacji:\n{exc}"))

    def _save_worker(self, job: dict, prepared, validation, transcript, allow_export: bool) -> None:
        """Zapisuje dokładnie ten dokument, który został zwalidowany (i pokazany w podglądzie)."""
        output, participants, formats = job["output"], job["participants"], job["formats"]
        try:
            self._progress(0.92, "Zapisywanie dokumentu wynikowego…")
            self.engine.save(prepared, output, overwrite=job["overwrite"])
            exports: list[Path] = []
            skipped = bool(formats) and not allow_export
            if formats and allow_export:
                self._progress(0.96, "Zapisywanie plików tekstowych…")
                try:
                    exports = export_transcript(transcript, output, formats)
                except OSError as exc:
                    validation.errors.append(
                        f"Dokument Word zapisano, ale nie udało się zapisać plików tekstowych "
                        f"(może są otwarte w innym programie): {exc}")
            # Imiona wskazane ręcznie, których nie było w słowniku, trafiają do słownika użytkownika
            try:
                learned = learn_first_names(names_to_learn(participants, self._edited_originals, load_dictionary()))
            except OSError:
                learned = []
            prepared.report.learned_names = learned
            self.events.put(("done", prepared.report, validation, participants, exports, skipped))
        except FileExistsError as exc:
            self.events.put(("error", str(exc)))
        except PermissionError:
            self.events.put(("error", "Brak dostępu do pliku wynikowego. Zamknij go w programie Word i spróbuj ponownie."))
        except Exception as exc:
            self.events.put(("error", f"Błąd podczas zapisu:\n{exc}"))

    # ---------------------------------------------------------- zdarzenia
    def _poll_events(self) -> None:
        try:
            while True:
                event = self.events.get_nowait()
                self._handle_event(event)
        except queue.Empty:
            pass
        self.after(100, self._poll_events)

    def _handle_event(self, event) -> None:
        kind = event[0]
        if kind == "progress":
            _, fraction, message = event
            self.progress.set(max(0.0, min(1.0, fraction)))
            self.progress_label.configure(text=message)
        elif kind == "loaded":
            _, engine, detection = event
            self.engine, self.detection = engine, detection
            self.output_is_auto = True
            self._populate(detection)
            self._set_busy(False, "Dokument wczytany. Sprawdź imiona uczestników i kliknij „Anonimizuj”.")
            self.progress.set(0)
        elif kind == "analyzed":
            _, job, plan = event
            if plan.pending:
                self.progress_label.configure(text="Oczekiwanie na weryfikację niejednoznacznych wystąpień…")
                dialog = ReviewDialog(self, plan.pending)
                self.wait_window(dialog)
                if dialog.decisions is None:
                    self._set_busy(False, "Anonimizacja anulowana.")
                    self.progress.set(0)
                    return
                job["decisions"] = dialog.decisions
            self.progress_label.configure(text="Anonimizacja…")
            threading.Thread(target=self._prepare_worker, args=(job,), daemon=True).start()
        elif kind == "prepared":
            _, job, prepared, validation, transcript, replacer = event
            allow_export = validation.passed
            if job["preview"]:
                self.progress_label.configure(text="Oczekiwanie na zatwierdzenie podglądu…")
                files = [job["output"], *export_paths(job["output"], job["formats"])]
                self.preview_dialog = PreviewDialog(self, transcript, job["formats"], files, validation, replacer)
                self.wait_window(self.preview_dialog)
                accepted, allow_export = self.preview_dialog.accepted, self.preview_dialog.allow_export
                self.preview_dialog = None
                if not accepted:
                    self._set_busy(False, "Zapis anulowany po podglądzie. Możesz poprawić imiona i spróbować ponownie.")
                    self.progress.set(0)
                    return
            threading.Thread(target=self._save_worker, args=(job, prepared, validation, transcript, allow_export),
                             daemon=True).start()
        elif kind == "done":
            _, report, validation, participants, exports, skipped = event
            self.export_files = exports
            self.exports_skipped = skipped
            self._show_result(report, validation, participants)
            self._set_busy(False, "Zakończono.")
            self.progress.set(1)
        elif kind == "error":
            self._set_busy(False, "")
            self.progress.set(0)
            self.result_label.configure(text="Operacja nie powiodła się.", text_color=COLOR_ERROR)
            messagebox.showerror(APP_TITLE, event[1], parent=self)

    def _show_result(self, report, validation, participants) -> None:
        warnings = collect_warnings(report, validation, participants)
        status = overall_status(validation, warnings)
        if status == STATUS_SUCCESS:
            text, color = "Anonimizacja zakończona pomyślnie. Walidacja nie wykryła problemów.", COLOR_OK
        elif status == STATUS_FAILED:
            text, color = ("Dokument zapisano, ale walidacja wykryła problemy (pozostałe nazwiska, obrazy lub "
                           "niezgodność wypowiedzi). Sprawdź raport."), COLOR_ERROR
        else:
            text, color = "Anonimizacja zakończona z ostrzeżeniami – sprawdź raport poniżej.", COLOR_WARN
        self.result_label.configure(text=text, text_color=color)
        self.report_box.configure(state="normal")
        self.report_box.delete("1.0", "end")
        learned = ""
        if report.learned_names:
            learned = (f"Nowe imiona dopisane do słownika: {', '.join(report.learned_names)} "
                       f"(plik: {user_names_path()})\n\n")
        files = f"Plik wynikowy: {report.output_path}\n"
        if self.export_files:
            files += "Pliki tekstowe: " + ", ".join(str(path) for path in self.export_files) + "\n"
            if status == STATUS_FAILED:
                files += "⚠ Pliki tekstowe zapisano mimo problemów walidacji (zatwierdzone w podglądzie).\n"
        if self.exports_skipped:
            files += ("⚠ Pliki TXT/Markdown NIE zostały zapisane, bo walidacja wykryła problemy. Popraw anonimizację "
                      "(np. dodaj nazwisko do usunięcia) albo włącz podgląd i świadomie zatwierdź pozostawione "
                      "nazwiska.\n")
        self.report_box.insert("1.0", files + "\n" + learned + build_report_text(report, validation, participants))
        self.report_box.configure(state="disabled")
        self.result_path = report.output_path
        state = "normal" if self.result_path and Path(self.result_path).exists() else "disabled"
        self.open_doc_button.configure(state=state)
        self.open_dir_button.configure(state=state)

    def _reset_result(self) -> None:
        self.result_label.configure(text="")
        self.report_box.configure(state="normal")
        self.report_box.delete("1.0", "end")
        self.report_box.configure(state="disabled")
        self.result_path = None
        self.export_files = []
        self.exports_skipped = False
        self.open_doc_button.configure(state="disabled")
        self.open_dir_button.configure(state="disabled")
        self.progress.set(0)

    def _set_busy(self, busy: bool, message: str) -> None:
        self.busy = busy
        state = "disabled" if busy else "normal"
        for widget in (self.source_button, self.output_button, self.extra_button, self.export_txt_checkbox,
                       self.export_md_checkbox, self.preview_checkbox):
            widget.configure(state=state)
        self.run_button.configure(state="disabled" if busy or self.engine is None else "normal")
        self.progress_label.configure(text=message)
        if busy:
            self.progress.set(0.02)

    # --------------------------------------------------------- wyniki
    def open_result(self) -> None:
        if self.result_path and Path(self.result_path).exists():
            try:
                os.startfile(str(self.result_path))  # type: ignore[attr-defined]
            except OSError as exc:
                messagebox.showerror(APP_TITLE, f"Nie można otworzyć dokumentu:\n{exc}", parent=self)

    def open_result_folder(self) -> None:
        if self.result_path and Path(self.result_path).exists():
            subprocess.Popen(["explorer", "/select,", str(Path(self.result_path))])


def run() -> None:
    app = App()
    app.mainloop()
