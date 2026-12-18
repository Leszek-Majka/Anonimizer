@echo off
rem Uruchamia testy jednostkowe (pytest). Wymaga wczesniejszego uruchomienia run.bat lub build.bat.
setlocal
chcp 65001 >nul
set "APPDIR=%~dp0"
set "PY=%LOCALAPPDATA%\AnonimizatorTranskryptow\venv\Scripts\python.exe"
set "PYTHONDONTWRITEBYTECODE=1"
if not exist "%PY%" goto :no_env
pushd "%APPDIR%"
"%PY%" -m pytest -v --basetemp="%LOCALAPPDATA%\AnonimizatorTranskryptow\pytest" %*
set "RESULT=%ERRORLEVEL%"
popd
rmdir /s /q "%LOCALAPPDATA%\AnonimizatorTranskryptow\pytest" >nul 2>nul
pause
exit /b %RESULT%

:no_env
echo Brak srodowiska Python. Uruchom najpierw run.bat.
pause
exit /b 1
