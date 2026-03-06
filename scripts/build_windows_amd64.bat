@echo off
REM ─────────────────────────────────────────────────────────────────────
REM build_windows_amd64.bat – Erzeugt ein standalone-Binary für Windows x64
REM ─────────────────────────────────────────────────────────────────────
setlocal enabledelayedexpansion

cd /d "%~dp0\.."

set APP_NAME=excelraumbuch
set ENTRY=src\excelraumbuch\cli.py

echo === Build fuer Windows x64 ===

REM ── Abhaengigkeiten mit uv installieren ──────────────────────────────
echo Installiere Abhaengigkeiten mit uv ...
uv sync --all-extras

REM ── PyInstaller ausfuehren ───────────────────────────────────────────
echo Starte PyInstaller ...
uv run pyinstaller ^
    --onefile ^
    --console ^
    --name %APP_NAME% ^
    --hidden-import=reportlab ^
    --hidden-import=openpyxl ^
    --hidden-import=lxml ^
    --hidden-import=requests ^
    --hidden-import=bs4 ^
    --add-data "src\excelraumbuch\data;excelraumbuch\data" ^
    %ENTRY%

echo.
echo === Build erfolgreich! ===
echo    Binary: dist\%APP_NAME%.exe
echo.
echo Verwendung:
echo    dist\%APP_NAME%.exe ^<Excel-Datei.xlsx^>
echo    dist\%APP_NAME%.exe ^<Excel-Datei.xlsx^> --no-web

endlocal
