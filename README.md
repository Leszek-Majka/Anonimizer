# Anonimizator transkryptów

Aplikacja desktopowa dla systemu Windows, która anonimizuje transkrypty spotkań eksportowane z Microsoft Teams do plików Word (.docx).

Dokument jest przetwarzany **w całości lokalnie**. Aplikacja nie korzysta z internetu, API, chmury ani modeli językowych. Microsoft Word nie jest potrzebny.

## Co robi aplikacja

| Operacja | Szczegóły |
|---|---|
| Usuwa zdjęcia profilowe i inne obrazy | z treści, nagłówków i stopek oraz z archiwum DOCX (`word/media`, relacje, `[Content_Types].xml`), razem z miniaturą dokumentu, tekstami alternatywnymi i osadzonymi obiektami |
| Usuwa nazwiska uczestników, zostawia imię i pierwszą literę nazwiska | `Nowak Marek 0:03` → `Marek N. 0:03`, `Anna Kowalska` → `Anna K.`, `Ewa Zielińska-Kowalczyk` → `Ewa Z.-K.`. Inicjał można wyłączyć polem wyboru; wtedy zostaje samo imię |
| Szuka nazwisk uczestników także poza oznaczeniami mówców | w treści wypowiedzi (z polską odmianą: *Markowi Nowakowi* → *Markowi N.*, *z Wiśniewskim* → *z Piotrem W.*), w tytule, nagłówkach i stopkach, komunikatach systemowych Teams, metadanych i nazwie pliku wynikowego |
| Wykrywa i anonimizuje inne osoby wymienione w treści | osoby, które nie mówiły na spotkaniu: *z Janem Zielińskim* → *z Janem Z.*, *pani Brzozowska* → *pani B.*, *Bożydara Kamińskiego* → *Bożydara K.* |
| Zachowuje strukturę | znaczniki czasu, kolejność i pełną treść wypowiedzi, tytuł, datę i czas trwania spotkania, style, akapity i pogrubienia |
| Porządkuje odstępy | usuwa puste akapity, tabulatory i puste kolumny tabel, które zostały po awatarach |
| Czyści dane ukryte | autora i osobę ostatnio edytującą, firmę i menedżera, komentarze, listę osób komentujących, śledzone zmiany (aktualna treść zostaje), ścieżkę szablonu |
| Opcjonalnie zapisuje tekst do analizy AI | obok dokumentu Word pliki `NAZWA_ANON.txt` i/lub `NAZWA_ANON.md` z samą treścią: tytuł, data, a dalej wypowiedzi w postaci `[0:03] Marek N.: …` (TXT) albo `**Marek N.** (0:03): …` (Markdown), bez obrazów, formatowania i metadanych |
| Pokazuje podgląd przed zapisem | zanonimizowana i już zwalidowana treść w zakładkach TXT i Markdown. Mówcy i inicjały są wyróżnione kolorem, nazwiska, które zostały w tekście, na czerwono. Po kliknięciu **Zapisz** trafia na dysk dokładnie ta treść, którą widać w podglądzie |
| Sprawdza wynik | czy plik się otwiera, czy nie ma w nim obrazów ani nazwisk (także w wewnętrznych plikach XML), czy zgadzają się znaczniki czasu oraz liczba i kolejność wypowiedzi |

Uczestnicy nie są zastępowani oznaczeniami typu „Osoba 1”. Treść wypowiedzi nie jest streszczana ani poprawiana.

## Wymagania

* Windows 10 lub 11
* Python 3.10 lub nowszy z [python.org](https://www.python.org/downloads/), z zaznaczoną opcją *Add python.exe to PATH*. Potrzebny tylko do uruchamiania ze źródeł i budowania EXE; gotowy plik EXE go nie wymaga.

## Instalacja i uruchomienie

Najprościej: kliknij dwukrotnie **`Anonimizator.exe`** w głównym folderze. Plik nie wymaga Pythona ani instalacji.

Uruchamianie ze źródeł: kliknij dwukrotnie **`run.bat`**.

Przy pierwszym uruchomieniu skrypt:

1. tworzy środowisko wirtualne Pythona w `%LOCALAPPDATA%\AnonimizatorTranskryptow\venv`,
2. instaluje biblioteki z `requirements.txt` (potrzebny jednorazowy dostęp do internetu),
3. uruchamia aplikację.

Kolejne uruchomienia otwierają aplikację od razu.

> Środowisko jest tworzone poza folderem projektu celowo. Folder projektu może być synchronizowany z OneDrive lub SharePoint, a środowisko Pythona zawiera tysiące plików.

### Ręczna instalacja (alternatywa)

```bat
python -m venv "%LOCALAPPDATA%\AnonimizatorTranskryptow\venv"
"%LOCALAPPDATA%\AnonimizatorTranskryptow\venv\Scripts\python.exe" -m pip install -r requirements.txt
"%LOCALAPPDATA%\AnonimizatorTranskryptow\venv\Scripts\python.exe" main.py
```

## Jak używać

1. Kliknij **Wybierz transkrypt** i wskaż plik `.docx` wyeksportowany z Teams. Aplikacja wykryje uczestników, liczbę ich wypowiedzi oraz inne osoby wymienione w treści.
2. Pole **Zostaw pierwszą literę nazwiska** (domyślnie włączone) decyduje, czy wynik ma postać „Marek N.”, czy samo „Marek”.
3. Sprawdź tabele w sekcji **Wykryte osoby**:
   * zakładka **Uczestnicy spotkania** – osoby, które mówiły,
   * zakładka **Inne osoby wymienione w treści** – osoby spoza spotkania znalezione w wypowiedziach (np. „Jan Zieliński”, „pani Brzozowska”),
   * kolumna **Imię po anonimizacji** jest edytowalna, więc możesz poprawić imię,
   * ⚠ oznacza osobę do sprawdzenia (np. imienia nie ma w słowniku, nie wiadomo, który człon jest nazwiskiem, albo nazwisko może być zwykłym słowem),
   * odznaczenie **Anonimizuj** zostawia daną osobę bez zmian. Osoby, co do których program ma wątpliwości (np. „Tomasz Kot”), są domyślnie odznaczone; zaznacz je, jeśli to rzeczywiście osoby,
   * jeśli kilka osób będzie miało to samo imię, pojawi się ostrzeżenie. Imiona nie są wtedy zmieniane automatycznie.
4. Opcjonalnie kliknij **Dodaj nazwisko do usunięcia**, aby dodać nazwisko, którego program nie wykrył. Domyślnie zostaje z niego pierwsza litera; możesz też podać imię, które ma je poprzedzać.
5. Sprawdź **miejsce zapisu**. Domyślnie jest to `NAZWA_ORYGINALNA_ANON.docx` w folderze źródłowym, z nazwiskami usuniętymi także z nazwy pliku.
6. Opcjonalnie zaznacz **Zapisz też jako: TXT** i/lub **Markdown (.md)**. Pliki trafią obok dokumentu Word, pod tą samą nazwą (`NAZWA_ANON.txt`, `NAZWA_ANON.md`). Przydają się do dalszej analizy, np. do wklejenia lub wgrania do narzędzia AI.
7. Kliknij **Anonimizuj**. Jeżeli znajdą się wystąpienia niejednoznaczne (np. „firma Nowak Consulting”, nazwisko „Wilk” użyte jako zwykłe słowo, dwie osoby o tym samym nazwisku), otworzy się okno weryfikacji. Zaznacz te, które mają zostać zastąpione.
8. Gdy pole **Pokaż podgląd przed zapisem** jest zaznaczone (domyślnie tak), otworzy się okno podglądu z zanonimizowaną treścią i wynikiem walidacji. Przejrzyj ją i kliknij **Zapisz** albo **Anuluj**, żeby wrócić i poprawić imiona. Przycisk **Kopiuj do schowka** kopiuje tekst z bieżącej zakładki.
   * Jeśli walidacja wykryła nazwiska (np. świadomie pozostawioną nazwę „Nowak Consulting”), kopiowanie i zapis plików TXT/Markdown są zablokowane. Można je odblokować polem *Sprawdziłem: pozostawione nazwiska są zamierzone*. Dokument Word zapisuje się w obu przypadkach, a raport opisuje problemy.
   * Bez podglądu pliki TXT/Markdown są zapisywane tylko wtedy, gdy walidacja nie wykryła problemów.
9. Przeczytaj raport końcowy. Przyciski **Otwórz dokument wynikowy** i **Otwórz folder wynikowy** otwierają wynik.

### Rozbudowujący się słownik imion

Jeśli imienia osoby nie ma w słowniku, jest ona oznaczona ⚠. Gdy poprawisz jej imię ręcznie w kolumnie **Imię po anonimizacji** (np. wpiszesz „Bożydar K.”), to po udanej anonimizacji imię zostanie dopisane do Twojego słownika i następnym razem będzie rozpoznawane automatycznie. W raporcie pojawi się wtedy wiersz „Imiona dopisane do Twojego słownika”.

* Słownik użytkownika to plik `%APPDATA%\AnonimizatorTranskryptow\imiona_uzytkownika.json`. Zawiera **wyłącznie imiona**, bez nazwisk i bez żadnych powiązań z osobami lub dokumentami.
* Dopisywane jest tylko imię, które faktycznie występuje w dokumencie (w nazwie uczestnika albo, w odmienionej formie, przed nazwiskiem w treści). Dowolny inny tekst wpisany w kolumnie nie trafia do słownika.
* Plik można edytować w Notatniku albo usunąć, żeby wrócić do słownika podstawowego.

Komunikat o pełnym powodzeniu pojawia się tylko wtedy, gdy walidacja nie znalazła nazwisk ani obrazów. Nazwiska zostawione świadomie w oknie weryfikacji są wykazywane w raporcie jako pozostałe.

## Bezpieczeństwo i prywatność

* Oryginalny dokument jest tylko odczytywany i nigdy nie jest zmieniany.
* Pliku wynikowego nie można zapisać pod ścieżką pliku źródłowego.
* Przed nadpisaniem istniejącego pliku wynikowego aplikacja prosi o potwierdzenie.
* Wynik jest najpierw zapisywany do pliku tymczasowego w folderze docelowym, a potem podmieniany jednym ruchem. Plik tymczasowy jest zawsze usuwany, także po błędzie.
* Dokument źródłowy jest wczytywany do pamięci raz, przy otwarciu. Anonimizacja odbywa się w pamięci, wynik jest walidowany, pokazywany w podglądzie i dopiero potem zapisywany, bez ponownego przetwarzania. Zmiana pliku źródłowego po jego wczytaniu nie wpływa na wynik.
* Pliki TXT i Markdown powstają z tego samego, zwalidowanego dokumentu. Obejmują główną treść, bez nagłówków, stopek i metadanych. Nie są zapisywane, jeśli walidacja wykryła problemy, chyba że świadomie zatwierdzisz je w podglądzie.
* Aplikacja nie zapisuje ustawień, logów ani mapowania imion i nazwisk. Dane istnieją tylko w pamięci podczas pracy programu. Jedynym zapisywanym plikiem jest słownik użytkownika z samymi imionami (patrz wyżej).
* Brak komunikacji sieciowej.

## Budowanie samodzielnego pliku EXE

Kliknij dwukrotnie **`build.bat`**. Skrypt:

1. instaluje biblioteki (w tym PyInstaller),
2. uruchamia testy. Jeśli któryś nie przejdzie, EXE nie zostanie zbudowany,
3. buduje plik **`Anonimizator.exe`** w głównym folderze aplikacji (jeden plik, bez okna konsoli, ze słownikiem imion w środku).

Pliki pośrednie kompilacji trafiają do `%LOCALAPPDATA%\AnonimizatorTranskryptow\build` i są usuwane po zakończeniu. Plik `Anonimizator.exe` można skopiować na inny komputer z Windows bez Pythona.

Polecenie PyInstaller wykonywane przez skrypt:

```bat
python -m PyInstaller --noconfirm --clean --onefile --windowed --name Anonimizator ^
  --add-data "resources;resources" --collect-data customtkinter --collect-data docx ^
  --exclude-module pytest main.py
```

## Testy

```bat
test.bat
```

albo ręcznie:

```bat
"%LOCALAPPDATA%\AnonimizatorTranskryptow\venv\Scripts\python.exe" -m pytest
```

Testy obejmują:

* wykrywanie uczestników: Imię Nazwisko, Nazwisko Imię, nazwiska dwuczłonowe, dwa imiona, polskie znaki, imiona zagraniczne, sam imię, zapis z przecinkiem, dopisek „(Gość)”, znaczniki M:SS, MM:SS i H:MM:SS, komunikaty o rozpoczęciu i zatrzymaniu transkrypcji, nazwy rozbite na kilka fragmentów XML,
* odmianę imion i nazwisk oraz inicjały nazwisk,
* wykrywanie innych osób wymienionych w treści i brak fałszywych trafień dla zwykłych słów,
* rozbudowujący się słownik imion,
* pełny przebieg na syntetycznych transkryptach: obrazy, metadane, komentarze, śledzone zmiany, nagłówki i stopki, układ tabelaryczny, nazwiska dodane ręcznie, decyzje w oknie weryfikacji,
* eksport do TXT i Markdown: format, brak nazwisk, zgodność liczby wypowiedzi, zgodność podglądu z zapisanym plikiem (także po zmianie pliku źródłowego), zdania kończące się godziną, znaki specjalne Markdown,
* nazwiska zapisane małymi i wielkimi literami: weryfikacja, wykrywanie przez walidator, popularne słowa jako ostrzeżenie,
* walidator, który musi wykryć celowo pozostawione nazwiska, obrazy, brakujące znaczniki czasu i uszkodzony plik,
* wydajność: 2000 wypowiedzi z 2000 awatarami,
* testy dymne interfejsu graficznego: podgląd z zapisem i anulowaniem, blokada kopiowania i eksportu po nieudanej walidacji.

## Przykładowe dokumenty

Folder `samples/` zawiera syntetyczne transkrypty z fikcyjnymi danymi, zdjęciami, nazwiskami i znacznikami czasu. Aby utworzyć je ponownie:

```bat
"%LOCALAPPDATA%\AnonimizatorTranskryptow\venv\Scripts\python.exe" tests\sample_factory.py
```

## Struktura projektu

```text
Anonimizator/
├── Anonimizator.exe     – gotowa aplikacja (zbudowana przez build.bat)
├── main.py              – punkt wejścia aplikacji
├── gui.py               – interfejs graficzny (CustomTkinter)
├── anonymizer.py        – silnik zamiany nazwisk i przebieg anonimizacji
├── speaker_detector.py  – wykrywanie uczestników i wypowiedzi
├── docx_cleaner.py      – usuwanie obrazów, komentarzy, zmian, metadanych
├── validator.py         – walidacja pliku wynikowego i raport końcowy
├── text_export.py       – eksport treści do TXT i Markdown (także do podglądu)
├── name_forms.py        – słownik imion i odmiana imion i nazwisk
├── ooxml.py             – obsługa pakietu DOCX i tekstu rozbitego na fragmenty XML
├── resources/
│   └── names.json       – lokalny słownik imion i słów pomocniczych
├── pytest.ini           – konfiguracja testów
├── tests/               – testy pytest i generator dokumentów testowych
├── samples/             – przykładowe syntetyczne transkrypty
├── requirements.txt
├── README.md
├── run.bat              – instalacja i uruchomienie
├── build.bat            – budowanie pliku EXE
└── test.bat             – uruchomienie testów
```

## Jak to działa

1. **Wykrywanie uczestników.** Każdy akapit jest składany z wszystkich fragmentów `w:t`, a Word potrafi rozbić jedną nazwę na kilka przebiegów. Wiersze w formacie `Nazwa 0:03`, `Nazwa 12:45` i `Nazwa 1:02:15` oraz komunikaty `Nazwa rozpoczęto/zatrzymano transkrypcję` są rozpoznawane wyrażeniami regularnymi. Imię jest wybierane na podstawie słownika `resources/names.json`. Jeżeli nie da się tego rozstrzygnąć, używana jest konwencja dominująca w dokumencie (Imię Nazwisko albo Nazwisko Imię), a uczestnik jest oznaczany do weryfikacji.
2. **Zamiana.** Dla każdego uczestnika budowane są formy odmienione imienia i nazwiska. Zamiany są wykonywane na ciągłym tekście akapitu i odwzorowywane z powrotem na elementy XML. Nowy tekst trafia do pierwszego fragmentu, więc zachowuje jego formatowanie, np. pogrubienie.
3. **Inne osoby w treści.** W wypowiedziach wyszukiwane są pary „Imię Nazwisko” (z odmianą: „z Janem Zielińskim”), zwroty „pan/pani/dr/prezes… + nazwisko” oraz wyraźne nazwiska przymiotnikowe (-ski, -cki, -dzki) poprzedzone nieznanym słowem z wielkiej litery, które może być imieniem spoza słownika.
4. **Samodzielne nazwiska.** Nazwisko jest zastępowane imieniem i inicjałem w odpowiednim przypadku, jeśli powiązanie jest jednoznaczne. Do weryfikacji trafia, gdy:
   * nazwisko jest popularnym słowem,
   * poprzedza je słowo takie jak „firma” albo „ulica”,
   * stoi obok nazwy organizacji („S.A.”, „Consulting”),
   * jest częścią adresu e-mail lub URL,
   * występuje obok innego imienia,
   * nosi je kilku uczestników.
5. **Czyszczenie archiwum i walidacja.** Patrz tabela na początku.

## Ograniczenia

* Nazwiska zapisane w nietypowej wielkości liter (np. „nowaka”, „NOWAK”) są wyszukiwane, ale nie są zamieniane automatycznie, bo mogą być zwykłymi słowami. Trafiają do okna weryfikacji, w którym są wstępnie zaznaczone, chyba że nazwisko jest też popularnym słowem (np. „wilk”). Walidator wykrywa takie nazwiska bez względu na wielkość liter. Popularne słowa pisane małą literą zgłasza jako ostrzeżenie, a nie błąd.
* Odmiana nazwisk jest heurystyczna i obejmuje najczęstsze polskie wzorce. Rzadkie formy mogą nie zostać rozpoznane. Walidator wykrywa wtedy pozostałe nazwisko i nie zgłasza pełnego powodzenia.
* Gdy forma przypadka jest niejednoznaczna (np. *Kowalskim* to narzędnik albo miejscownik), wstawiana jest najczęstsza forma imienia.
* Obsługiwany jest format `.docx`. Starsze pliki `.doc` trzeba najpierw zapisać jako `.docx`.
* Wykrywanie innych osób w treści jest heurystyczne. Nazwisko wymienione samodzielnie, bez imienia i bez zwrotu „pan/pani”, które nie wygląda jak nazwisko (np. „Kot”, „Wilk”), może zostać pominięte. Raport wskazuje potencjalne dane osobowe, takie jak adresy e-mail, numery telefonów, PESEL i pary „Imię Nazwisko”. Takie nazwiska można dodać przyciskiem **Dodaj nazwisko do usunięcia**.
