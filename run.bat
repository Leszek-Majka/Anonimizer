@echo off
rem Uruchamia aplikacje "Anonimizator transkryptow".
rem Przy pierwszym uruchomieniu tworzy srodowisko Python poza folderem projektu
rem (%LOCALAPPDATA%\AnonimizatorTranskryptow\venv) i instaluje biblioteki.
setlocal
chcp 65001 >nul
set "APPDIR=%~dp0"
set "VENV=%LOCALAPPDATA%\AnonimizatorTranskryptow\venv"
set "PY=%VENV%\Scripts\python.exe"
set "PYTHONDONTWRITEBYTECODE=1"

if exist "%PY%" goto :check_libs
echo Tworzenie srodowiska Python: %VENV%
where py >nul 2>nul
if errorlevel 1 goto :use_python
py -3 -m venv "%VENV%"
if errorlevel 1 goto :use_python
goto :check_libs

:use_python
python -m venv "%VENV%"
if errorlevel 1 goto :no_python

:check_libs
"%PY%" -c "import customtkinter, docx, lxml" >nul 2>nul
if not errorlevel 1 goto :run
echo Instalacja wymaganych bibliotek (jednorazowo)...
"%PY%" -m pip install --disable-pip-version-check -q --upgrade pip
"%PY%" -m pip install --disable-pip-version-check -r "%APPDIR%requirements.txt"
if errorlevel 1 goto :pip_error

:run
start "" "%VENV%\Scripts\pythonw.exe" "%APPDIR%main.py"
exit /b 0

:no_python
echo.
echo Nie znaleziono interpretera Python 3.10+.
echo Zainstaluj Python ze strony python.org (z opcja "Add python.exe to PATH") i uruchom ponownie.
pause
exit /b 1

:pip_error
echo.
echo Instalacja bibliotek nie powiodla sie. Sprawdz polaczenie z internetem lub ustawienia proxy.
pause
exit /b 1
