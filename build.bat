@echo off
rem Buduje samodzielny plik Anonimizator.exe w glownym folderze aplikacji
rem (PyInstaller, tryb --onefile).
rem Pliki posrednie kompilacji trafiaja do %LOCALAPPDATA%\AnonimizatorTranskryptow\build
rem i sa usuwane po zakonczeniu.
setlocal
chcp 65001 >nul
set "APPDIR=%~dp0"
set "VENV=%LOCALAPPDATA%\AnonimizatorTranskryptow\venv"
set "PY=%VENV%\Scripts\python.exe"
set "WORK=%LOCALAPPDATA%\AnonimizatorTranskryptow\build"
set "PYTHONDONTWRITEBYTECODE=1"

if exist "%PY%" goto :deps
echo Tworzenie srodowiska Python: %VENV%
where py >nul 2>nul
if errorlevel 1 goto :use_python
py -3 -m venv "%VENV%"
if errorlevel 1 goto :use_python
goto :deps

:use_python
python -m venv "%VENV%"
if errorlevel 1 goto :error

:deps
echo [1/3] Instalacja bibliotek...
"%PY%" -m pip install --disable-pip-version-check -q -r "%APPDIR%requirements.txt"
if errorlevel 1 goto :error

echo [2/3] Testy jednostkowe...
if not exist "%WORK%" mkdir "%WORK%"
pushd "%APPDIR%"
"%PY%" -m pytest -q --basetemp="%WORK%\pytest"
set "TEST_RESULT=%ERRORLEVEL%"
popd
if not "%TEST_RESULT%"=="0" goto :tests_failed

echo [3/3] Budowanie pliku EXE...
"%PY%" -m PyInstaller --noconfirm --clean --onefile --windowed ^
  --name Anonimizator ^
  --add-data "%APPDIR%resources;resources" ^
  --collect-data customtkinter ^
  --collect-data docx ^
  --exclude-module pytest ^
  --workpath "%WORK%\work" ^
  --specpath "%WORK%" ^
  --distpath "%APPDIR%." ^
  "%APPDIR%main.py"
if errorlevel 1 goto :error

rmdir /s /q "%WORK%" >nul 2>nul
echo.
echo Gotowe: %APPDIR%Anonimizator.exe
pause
exit /b 0

:tests_failed
echo.
echo Testy nie przeszly - plik EXE nie zostal zbudowany.
pause
exit /b 1

:error
echo.
echo Budowanie nie powiodlo sie.
pause
exit /b 1
