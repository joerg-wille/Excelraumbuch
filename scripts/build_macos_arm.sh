#!/usr/bin/env bash
# ─────────────────────────────────────────────────────────────────────
# build_macos_arm.sh – Erzeugt ein standalone-Binary für macOS ARM (Apple Silicon)
# ─────────────────────────────────────────────────────────────────────
set -euo pipefail

SCRIPT_DIR="$(cd "$(dirname "$0")" && pwd)"
cd "$SCRIPT_DIR/.."

APP_NAME="excelraumbuch"
ENTRY="src/excelraumbuch/cli.py"

echo "🔧 Build für macOS ARM (Apple Silicon) ..."

# ── Abhängigkeiten mit uv installieren ──────────────────────────────
echo "📦 Installiere Abhängigkeiten mit uv ..."
uv sync --all-extras

# ── PyInstaller ausführen ───────────────────────────────────────────
echo "🏗️  Starte PyInstaller ..."
uv run pyinstaller \
    --onefile \
    --console \
    --name "$APP_NAME" \
    --hidden-import=reportlab \
    --hidden-import=openpyxl \
    --hidden-import=lxml \
    --hidden-import=requests \
    --hidden-import=bs4 \
    --add-data "src/excelraumbuch/data:excelraumbuch/data" \
    "$ENTRY"

echo ""
echo "✅ Build erfolgreich!"
echo "   Binary: dist/$APP_NAME"
echo "   Größe:  $(du -h "dist/$APP_NAME" | cut -f1)"
echo ""
echo "Verwendung:"
echo "   ./dist/$APP_NAME <Excel-Datei.xlsx>"
echo "   ./dist/$APP_NAME <Excel-Datei.xlsx> --no-web"
