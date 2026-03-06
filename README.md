# Excelraumbuch

Extrahiert Raumbuch-Daten aus einer Excel-Datei zur elektrischen Raumplanung und erzeugt daraus:

- **Textdateien** (TXT) – pro Raum und als Gesamtraumbuch
- **PDF-Dokumente** – pro Etage und als Gesamt-PDF
- **Produktliste** (CSV) – mit automatischer Webpreisrecherche über mehrere Online-Shops

## Features

- Erkennung elektrischer Komponenten (Jung, MDT, Gira, ABB, Busch-Jaeger u. a.) mit Multiplikator-Notation (`2x Jung LS1520WW`)
- Lookup-Tabelle für einheitliche Produktbezeichnungen
- Automatische Preisrecherche bei: voltus.de, voltking.de, herry-24.de, elektro-wandelt.de, elektroshopwagner.de, amazon.de, idealo.de
- CSV-Ausgabe mit Artikelnummer, Einzelpreis, Gesamtpreis, Shop-URL und Positionsangaben
- Standalone-Binary ohne Python-Installation nutzbar (via PyInstaller)

## Voraussetzungen

### Zum Ausführen (als Python-Projekt)

- **Python** ≥ 3.11
- **[uv](https://docs.astral.sh/uv/)** – schneller Python Package- und Projektmanager

Installation von uv:

```bash
# macOS / Linux
curl -LsSf https://astral.sh/uv/install.sh | sh

# Windows (PowerShell)
powershell -ExecutionPolicy ByPass -c "irm https://astral.sh/uv/install.ps1 | iex"
```

### Zum Bauen (Standalone-Binary)

- Alle oben genannten Voraussetzungen
- PyInstaller wird automatisch als Dev-Dependency installiert

## Installation

```bash
git clone https://github.com/<user>/excelraumbuch.git
cd excelraumbuch

# Abhängigkeiten installieren
uv sync
```

## Verwendung

### Als Python-Projekt

```bash
# Excel-Datei als Argument übergeben
uv run excelraumbuch <Raumplanung.xlsx>

# Ohne Webrecherche (nur Produktliste ohne Preise)
uv run excelraumbuch <Raumplanung.xlsx> --no-web

# Interaktiv (Datei wird abgefragt)
uv run excelraumbuch
```

### Als Standalone-Binary

```bash
./dist/excelraumbuch <Raumplanung.xlsx>
./dist/excelraumbuch <Raumplanung.xlsx> --no-web
```

### Ausgabe

Das Tool erzeugt einen Ordner `Raumbuch_<Dateiname>/` neben der Excel-Datei:

```
Raumbuch_<Dateiname>/
├── txt/
│   ├── <Datum>_Raumbuch_Gesamt.txt
│   ├── Raumbuch EG/
│   │   ├── <Datum>_Raumbuch EG_EG1-Diele.txt
│   │   └── ...
│   └── Raumbuch OG/
│       └── ...
├── pdf/
│   ├── <Datum>_Raumbuch_Gesamt.pdf
│   ├── <Datum>_Raumbuch EG.pdf
│   └── ...
└── <Datum>_Produktliste.csv
```

Die **Produktliste.csv** enthält folgende Spalten:

| Spalte | Beschreibung |
|---|---|
| Produktbezeichnung | Anzeigename des Produkts |
| Artikelnummer | Hersteller-Artikelnummer |
| Anzahl | Gesamtanzahl über alle Räume |
| Einzelpreis | Günstigster gefundener Preis (€) |
| Gesamtpreis | Einzelpreis × Anzahl |
| URL | Link zum günstigsten Angebot |
| Positionen | Raum-Positionen (z. B. EG1-1, OG3-2) |

## Bauen (Standalone-Binary)

Die Build-Skripte befinden sich im Ordner `scripts/`. Sie müssen jeweils auf der Zielplattform ausgeführt werden.

### macOS (Apple Silicon / ARM)

```bash
./scripts/build_macos_arm.sh
```

### macOS (Intel / x86_64)

```bash
./scripts/build_macos_amd64.sh
```

### Windows (x64)

```cmd
scripts\build_windows_amd64.bat
```

Das erzeugte Binary liegt anschließend unter `dist/excelraumbuch` (macOS/Linux) bzw. `dist\excelraumbuch.exe` (Windows).

## Projektstruktur

```
Excelraumbuch/
├── pyproject.toml                   # Projektdefinition (uv/hatch)
├── README.md
├── .gitignore
├── scripts/
│   ├── build_macos_arm.sh           # Build-Skript macOS ARM
│   ├── build_macos_amd64.sh         # Build-Skript macOS Intel
│   └── build_windows_amd64.bat      # Build-Skript Windows x64
└── src/
    └── excelraumbuch/
        ├── __init__.py
        ├── cli.py                   # CLI-Einstiegspunkt
        ├── raumbuch.py              # Hauptlogik (Excel → TXT/PDF/CSV)
        ├── web_price_search.py      # Webrecherche-Modul (Shop-Scraper)
        └── data/
            └── Produktbezeichnungen-zu-Anzeigename.csv
```

## Lizenz

MIT
