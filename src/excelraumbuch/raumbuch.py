#!/usr/bin/env python3
"""
excel-raumbuch.py

Kombiniert die Funktionalität von raumbuch_extraktor.py und extract_products.py:
- Extrahiert Raumbuch-Daten aus einer Excel-Datei → TXT + PDF
- Zählt elektrische Komponenten direkt aus der Excel-Datei (nicht aus PDFs)
- Unterstützt Multiplikator-Notation (z.B. "2x Jung LS1520WW",
  "2x Jung LSZ981BFWW + 2x Jung PA981G125-0")
- Verwendet Lookup-Tabelle (Produktbezeichnungen-zu-Anzeigename.csv)
  für verständliche, einheitliche Produktnamen
- Gibt Produktliste als CSV parallel zu den Ordnern pdf/ und txt/ aus
"""

from pathlib import Path
from collections import Counter
from datetime import date as _date
import pandas as pd
import re
import sys
import os
import csv

from excelraumbuch.web_price_search import search_all_products

# reportlab für PDF
try:
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
    from reportlab.lib.enums import TA_CENTER, TA_LEFT
    from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, PageBreak
    from reportlab.lib.units import mm
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont
except Exception as e:
    raise RuntimeError(
        "reportlab wird benötigt. Installiere mit: pip install reportlab"
    ) from e


# ═══════════════════════════════════════════════════════════════════════════════
# Lookup-Tabelle für Produktnamen
# ═══════════════════════════════════════════════════════════════════════════════
LOOKUP_CSV_NAME = "Produktbezeichnungen-zu-Anzeigename.csv"

# Pfad zur mitgelieferten CSV im Package
# PyInstaller entpackt --add-data in sys._MEIPASS
if getattr(sys, "frozen", False) and hasattr(sys, "_MEIPASS"):
    _PACKAGE_DATA_DIR = Path(sys._MEIPASS) / "excelraumbuch" / "data"
else:
    _PACKAGE_DATA_DIR = Path(__file__).resolve().parent / "data"


def load_product_lookup(script_dir: Path) -> dict[str, str]:
    """
    Liest Produktbezeichnungen-zu-Anzeigename.csv und baut ein
    reverse-dictionary auf:  Variante → Anzeigename.

    Die CSV hat das Format (Semikolon-getrennt):
        Anzeigename ; Produktbezeichnung ; Alternative Produktbezeichnung
    Sowohl Produktbezeichnung als auch Alternative (falls vorhanden) werden
    als Schlüssel zum Anzeigenamen gemappt.
    """
    lookup: dict[str, str] = {}

    csv_path = None
    for candidate in [
        script_dir / LOOKUP_CSV_NAME,
        _PACKAGE_DATA_DIR / LOOKUP_CSV_NAME,
        Path(LOOKUP_CSV_NAME),
    ]:
        if candidate.exists():
            csv_path = candidate
            break

    if csv_path is None:
        print(
            f"⚠️  Lookup-Datei '{LOOKUP_CSV_NAME}' nicht gefunden "
            "– Produktnamen werden nicht aufgelöst."
        )
        return lookup

    with open(csv_path, encoding="utf-8") as f:
        reader = csv.reader(f, delimiter=";")
        next(reader, None)  # Header überspringen
        for row in reader:
            if len(row) < 2 or not row[0].strip():
                continue
            anzeigename = row[0].strip()
            produktbezeichnung = row[1].strip() if len(row) > 1 else ""
            alternative = row[2].strip() if len(row) > 2 else ""

            if produktbezeichnung:
                lookup[produktbezeichnung] = anzeigename
            if alternative:
                lookup[alternative] = anzeigename

    print(
        f"📋 Lookup-Tabelle geladen: {len(lookup)} Zuordnungen "
        f"aus {csv_path.name}"
    )
    return lookup


def resolve_friendly_name(raw_name: str, lookup: dict[str, str]) -> str:
    """
    Sucht den Anzeigenamen für ein Produkt.
    1. Exakter Match in der Lookup-Tabelle
    2. Falls kein Match → Originalname zurückgeben
    """
    if raw_name in lookup:
        return lookup[raw_name]
    return raw_name


# ═══════════════════════════════════════════════════════════════════════════════
# Produkt-Erkennung (Regex-Patterns, erweitert gegenüber extract_products.py)
# ═══════════════════════════════════════════════════════════════════════════════
PRODUCT_PATTERNS = [
    # Jung – Multi-Switch (z.B. "Jung Multi-Switch 532-4U")
    r'Jung\s+Multi-Switch\s+[\w\-]+',
    # Jung – alle anderen Modelle (z.B. "Jung LS1520WW", "Jung AL2404TSAD")
    r'Jung\s+[A-Za-z0-9][\w\-\.]+',
    # JUNG – Grossschreibung (z.B. "JUNG 2224WH")
    r'JUNG\s+[A-Za-z0-9][\w\-\.]+',
    # MDT (z.B. "MDT BE-02001.02")
    r'MDT\s+[A-Za-z0-9][\w\-\.]+',
    # Gira (z.B. "Gira Dual Q")
    r'Gira\s+\w[\w\s\-\.]*?(?=\s*[,(\+\]\n]|\s*$|\Z)',
    # Seawin (z.B. "Seawin sea-SNR0304")
    r'Seawin\s+[\w\-\.]+',
    # Esylux (z.B. "Esylux PD-C 360i/8")
    r'Esylux\s+[\w\s\-\./]+?(?=\s*[,(\+\]\n]|\s*$|\Z)',
    # Abalon
    r'Abalon(?:\s+[\w\s\-\.]+?)?(?=\s*[,(\+\]\n]|\s*$|\Z)',
    # ABB (z.B. "ABB 2TMA310010W0001")
    r'ABB\s+[\w\-\.]+',
    # Busch-Jaeger
    r'Busch-Jaeger\s+[\w\-\.]+(?:\s+[\w\s\-\.]+?)?(?=\s*[,(\+\]\n]|\s*$|\Z)',
    # Standalone 2TMA Produktcodes
    r'\b2TMA[\w]+\b',
    # KNX Modul
    r'KNX\s+Modul\s+[\w\s]+?(?=\s*[,(\+\]\n]|\s*$|\Z)',
]

_combined_product_re = re.compile(
    '|'.join(f'(?:{p})' for p in PRODUCT_PATTERNS)
)

_MIN_PRODUCT_LEN = 8  # z.B. "Jung LS9" = 8 Zeichen


def normalize_product(raw: str) -> str:
    """Bereinigt einen Produktnamen (Klammern werden nicht extrahiert)."""
    s = raw.strip().rstrip(",").rstrip("+").strip()
    s = re.sub(r'\s+', ' ', s)
    s = s.strip()
    # Case-Normalisierung: "Jung Al..." → "Jung AL..."
    s = re.sub(
        r'^(Jung\s+)([A-Za-z]{2,})(\d)',
        lambda m: m.group(1) + m.group(2).upper() + m.group(3),
        s,
    )
    return s


def extract_products_from_text(text: str) -> list[tuple[str, int]]:
    """
    Extrahiert Produktnamen und deren Multiplikatoren aus einem Zelltext.
    Der Text wird zunächst an Zeilenumbrüchen aufgeteilt, sodass
    mehrere Produkte in einer Zelle separat erkannt werden.

    Beispiele:
      "Jung LS1520WW"
          → [("Jung LS1520WW", 1)]
      "2x Jung LS1520WW"
          → [("Jung LS1520WW", 2)]
      "2x Jung LSZ981BFWW + 2x Jung PA981G125-0"
          → [("Jung LSZ981BFWW", 2), ("Jung PA981G125-0", 2)]
      "Jung LS42941ST (F40 Universal)\nJung 4094TSEM (F40 Erweiterung)\n2x Jung AL2404TSAD (4-fach Tastensatz)"
          → [("Jung LS42941ST", 1), ("Jung 4094TSEM", 1), ("Jung AL2404TSAD", 2)]
    """
    if not text:
        return []
    results = []
    # Zelltext an Zeilenumbrüchen aufteilen
    lines = re.split(r'[\r\n\u2028\u2029]+', str(text))
    for line in lines:
        line = line.strip()
        if not line:
            continue
        for m in _combined_product_re.finditer(line):
            product_name = normalize_product(m.group(0))
            if len(product_name) < _MIN_PRODUCT_LEN:
                continue
            # Multiplikator-Prefix suchen (z.B. "2x ", "3x ")
            prefix = line[: m.start()]
            mult_match = re.search(r'(\d+)\s*[xX]\s*$', prefix)
            count = int(mult_match.group(1)) if mult_match else 1
            results.append((product_name, count))
    return results


# ═══════════════════════════════════════════════════════════════════════════════
# Sortierreihenfolge für Produkte (CSV-Ausgabe)
# ═══════════════════════════════════════════════════════════════════════════════
def product_sort_key(name: str):
    """Sortiert Produkte nach Hersteller / Serie."""
    n = name.lower()
    if re.match(r'jung lsz', n):       return (2, name)
    if re.match(r'jung ls', n):        return (1, name)
    if re.match(r'jung al', n):        return (3, name)
    if re.match(r'jung multi', n):     return (4, name)
    if re.match(r'jung \d.*multi', n): return (4, name)
    if re.match(r'jung uae', n):       return (5, name)
    if re.match(r'jung [45]\d', n):    return (6, name)
    if re.match(r'jung pa', n):        return (7, name)
    if re.match(r'jung', n):           return (8, name)
    if re.match(r'mdt', n):            return (9, name)
    if re.match(r'gira', n):           return (10, name)
    if re.match(r'knx', n):            return (11, name)
    if re.match(r'seawin', n):         return (12, name)
    if re.match(r'esylux', n):         return (13, name)
    if re.match(r'abalon', n):         return (14, name)
    if re.match(r'abb', n):            return (15, name)
    if re.match(r'busch-jaeger', n):   return (16, name)
    return (99, name)


# ═══════════════════════════════════════════════════════════════════════════════
# Hilfsfunktionen (Raumbuch-Extraktion)
# ═══════════════════════════════════════════════════════════════════════════════
_newline_re = re.compile(r"[\r\n\u2028\u2029]+")
comma_split_re = re.compile(r"\s*,\s*")


def ask_for_path():
    while True:
        p = (
            input(
                "Bitte die Raumplanung Excel-Datei hierher ziehen "
                "und dann Enter drücken: "
            )
            .strip()
            .replace('"', '')
        )
        if os.path.exists(p):
            return p
        print(f"Datei '{p}' nicht gefunden. Bitte erneut versuchen.")


def first_existing_excel_arg():
    """Nimmt das erste CLI-Argument, das wie eine Excel-Datei existiert."""
    for a in sys.argv[1:]:
        if a.startswith("-"):
            continue
        a2 = a.strip().replace('"', '')
        if os.path.exists(a2) and a2.lower().endswith((".xlsx", ".xls")):
            return a2
    return None


def clean_text(x):
    if pd.isna(x):
        return None
    s = str(x).strip()
    return None if s.lower() in ("nan", "none", "") else s


def normalize_room(cell):
    if not cell:
        return None
    s = str(cell).strip()
    m = re.search(r"(.+?)\s*\(.*?Raum\s*Nr\.?:\s*([^\)]+)\)", s)
    if m:
        name, nr = m.group(1).strip(), m.group(2).strip()
        return f"{nr}-{name}"
    return s.replace("\n", " ").strip()


def extract_room_nr(cell):
    """Extrahiert nur die Raum-Nummer (z.B. 'ELW1') aus einer Raumzelle."""
    if not cell:
        return ""
    s = str(cell).strip()
    m = re.search(r"\(.*?Raum\s*Nr\.?:\s*([^\)]+)\)", s)
    if m:
        return m.group(1).strip()
    return ""


def normalize_desc(txt):
    """Konvertiert beliebige Zeilenumbrüche zu Kommas und trimmt."""
    if not txt:
        return None
    parts = [p.strip() for p in _newline_re.split(str(txt)) if p.strip()]
    return ", ".join(parts) if parts else None


# ═══════════════════════════════════════════════════════════════════════════════
# PDF – Zeilenumbruch / Einrückungs-Logik
# ═══════════════════════════════════════════════════════════════════════════════
def wrap_bracket_description_for_pdf(prefix_text, bracket_text, max_chars=100):
    """
    prefix_text: alles bis einschließlich ': '
    bracket_text: Inhalt innerhalb der eckigen Klammern (ohne '[' / ']')
    Ergebnis: String mit evtl. <br/>-Tags und Einrückung (HTML für reportlab)
    """
    if not bracket_text:
        return prefix_text
    tokens = [t.strip() for t in comma_split_re.split(bracket_text) if t.strip()]
    lines = []
    current = ""
    for tok in tokens:
        if current == "":
            current = tok
        else:
            candidate = current + ", " + tok
            if len(prefix_text) + len(candidate) <= max_chars:
                current = candidate
            else:
                lines.append(current)
                current = tok
    if current:
        lines.append(current)
    if len(lines) == 1:
        return f"{prefix_text}[{lines[0]}]"
    indent_chars = len(prefix_text)
    indent = "&nbsp;" * indent_chars
    out = f"{prefix_text}[{lines[0]},<br/>"
    for i, ln in enumerate(lines[1:]):
        comma = "," if i < len(lines) - 2 else ""
        out += f"{indent}{ln}{comma}"
        if i < len(lines) - 2:
            out += "<br/>"
    out += "]"
    return out


# ═══════════════════════════════════════════════════════════════════════════════
# Datum-Prefix & Namens-Hilfsfunktionen
# ═══════════════════════════════════════════════════════════════════════════════
def extract_date_prefix(excel_path: Path) -> str:
    """Datum-Prefix aus dem Dateinamen (JJJJMMDD_) oder aktuelles Datum."""
    m = re.match(r'^(\d{8})_', excel_path.name)
    if m:
        return m.group(1) + "_"
    return _date.today().strftime("%Y%m%d") + "_"


def raumbuch_name(name: str) -> str:
    """'Raumbuch X' ohne Doppelung des Wortes 'Raumbuch'."""
    if name.lower().startswith("raumbuch "):
        return name
    return f"Raumbuch {name}"


def floor_name_from_sheet(sheet: str) -> str:
    """Etagen-/Wohneinheit-Kurzname ohne 'Raumbuch '-Prefix."""
    if sheet.lower().startswith("raumbuch "):
        return sheet[len("raumbuch "):]
    return sheet


def extract_room_name_only(cell) -> str:
    """Extrahiert nur den Raumnamen (z.B. 'Diele') aus einer Raumzelle."""
    if not cell:
        return ""
    s = str(cell).strip()
    m = re.search(r"(.+?)\s*\(.*?Raum\s*Nr\.?:\s*[^\)]+\)", s)
    if m:
        return m.group(1).strip()
    return s.replace("\n", " ").strip()


def _add_page_number(canvas, doc):
    """Zeichnet eine zentrierte Seitennummer am unteren Rand jeder PDF-Seite."""
    page_num = canvas.getPageNumber()
    text = f"- {page_num} -"
    canvas.saveState()
    canvas.setFont("Helvetica", 9)
    canvas.drawCentredString(doc.pagesize[0] / 2, 12 * mm, text)
    canvas.restoreState()


def write_combined_raumbuch(all_rooms_data, output_path, page_width=80,
                            lines_per_page=56):
    """
    Schreibt ein Gesamt-Raumbuch als paginierte Textdatei.

    all_rooms_data: Liste von Dicts mit Schlüsseln:
      - 'floor': Etage/Wohneinheit (z.B. "ELW")
      - 'room_name': Raumname (z.B. "Diele")
      - 'room_nr': Raumnummer (z.B. "ELW1")
      - 'content_lines': Liste von Textzeilen für diesen Raum
      - 'is_summen': Bool
    """
    def center_text(text):
        return text.center(page_width)

    def underline_centered(text, char='-'):
        stripped = text.strip()
        line = char * len(stripped)
        return line.center(page_width)

    # --- Inhalt aufbauen ---
    all_lines = []
    current_floor = None

    for room in all_rooms_data:
        if room['is_summen']:
            continue

        # Etagen-/Wohneinheit-Überschrift beim Wechsel
        if room['floor'] != current_floor:
            current_floor = room['floor']
            if all_lines:
                all_lines.append('')
            all_lines.append(underline_centered(current_floor, '='))
            all_lines.append(center_text(current_floor))
            all_lines.append(underline_centered(current_floor, '='))
            all_lines.append('')

        # Raum-Überschrift
        if room['room_nr']:
            heading = (f"{current_floor} {room['room_name']} "
                       f"(Raum Nr.: {room['room_nr']})")
        else:
            heading = f"{current_floor} {room['room_name']}"
        all_lines.append('')
        all_lines.append(center_text(heading))
        all_lines.append(underline_centered(heading))
        all_lines.append('')

        # Rauminhalt
        all_lines.extend(room['content_lines'])

    # --- Paginierung ---
    pages = []
    current_page = []
    for line in all_lines:
        current_page.append(line)
        if len(current_page) >= lines_per_page:
            pages.append(current_page)
            current_page = []
    if current_page:
        pages.append(current_page)

    # --- Datei schreiben ---
    with open(output_path, 'w', encoding='utf-8') as f:
        for page_num, page in enumerate(pages, 1):
            for line in page:
                f.write(line + '\n')
            # Seite auffüllen
            remaining = lines_per_page - len(page)
            for _ in range(remaining):
                f.write('\n')
            # Seitennummer unten mittig
            f.write('\n')
            f.write(center_text(f'- {page_num} -') + '\n')
            # Seitenumbruch (außer nach letzter Seite)
            if page_num < len(pages):
                f.write('\f')

    print(f"✅ Gesamtraumbuch erstellt: {output_path} "
          f"({len(pages)} Seiten, "
          f"{sum(1 for r in all_rooms_data if not r['is_summen'])} Räume)")


# ═══════════════════════════════════════════════════════════════════════════════
# Hauptfunktion
# ═══════════════════════════════════════════════════════════════════════════════
def extract_raumbuch(excel_path):
    # ------------------------------------------------------------------
    # Basis-Ordner-Struktur dynamisch aufbauen
    # ------------------------------------------------------------------
    excel_path = Path(excel_path).resolve()
    script_dir = Path(__file__).resolve().parent
    base_name = excel_path.stem
    base_dir = excel_path.parent / f"Raumbuch_{base_name}"

    txt_root = base_dir / "txt"
    pdf_out = base_dir / "pdf"
    txt_root.mkdir(parents=True, exist_ok=True)
    pdf_out.mkdir(parents=True, exist_ok=True)

    print(f"📁 Basis-Ordner: {base_dir}")
    print(f"   📄 TXT-Dateien (pro Blatt): {txt_root}")
    print(f"   📘 PDF-Dateien: {pdf_out}\n")

    # ------------------------------------------------------------------
    # Lookup-Tabelle laden
    # ------------------------------------------------------------------
    lookup = load_product_lookup(script_dir)

    # Globaler Produktzähler mit Positionserfassung (über alle Blätter hinweg)
    # {product_name: {"count": int, "positions": [str]}}
    product_data: dict[str, dict] = {}

    # Datum-Prefix für alle erzeugten Dateien
    date_prefix = extract_date_prefix(excel_path)

    # Daten für das Gesamtraumbuch (alle Räume aller Blätter)
    all_rooms_data = []

    # Gesammelter PDF-Inhalt für Gesamt-PDF (alle Blätter außer dem ersten)
    gesamt_pdf_data = []  # list of (sheet, sheet_title, room_texts)

    # ------------------------------------------------------------------
    # Excel-Datei öffnen und Blätter durchlaufen
    # ------------------------------------------------------------------
    xls = pd.ExcelFile(excel_path)
    for sheet in xls.sheet_names:
        df = pd.read_excel(excel_path, sheet_name=sheet, header=None)
        nrows, ncols = df.shape

        ROOM_ROW = 1
        POS_ROW = 2
        BEZ_ROW = 3
        VERTEILER_ROW = 4
        WAND_ROW = 5
        DATA_START = 6
        START_COL = 2  # Spalte C (Summen-Spalte)

        # TXT-Unterordner für dieses Blatt
        sheet_txt_dir = txt_root / raumbuch_name(sheet)
        sheet_txt_dir.mkdir(parents=True, exist_ok=True)

        # Räume erkennen
        rooms = []
        current = None
        for col in range(START_COL, ncols):
            cell = clean_text(df.iloc[ROOM_ROW, col])
            if cell:
                if current:
                    current["end"] = col - 1
                    rooms.append(current)
                current = {"start": col, "end": col, "room_cell": cell}
            else:
                if current:
                    current["end"] = col
        if current:
            rooms.append(current)

        room_texts = []

        # --------------------------------------------------------------
        # Räume extrahieren (Summen-Spalte & normale Räume)
        # --------------------------------------------------------------
        for room in rooms:
            col_start = room["start"]
            col_end = room["end"]
            room_cell = room["room_cell"]
            room_id = (
                normalize_room(room_cell)
                or room_cell.replace("\n", " ").strip()
            )

            txt_path = sheet_txt_dir / f"{date_prefix}{raumbuch_name(sheet)}_{room_id}.txt"
            lines = []

            # ── Summen-Spalte ──────────────────────────────────────────
            if col_start == START_COL:
                lines.append("Summen")
                item_nr = 1
                last_type_A = None
                for r in range(DATA_START, nrows):
                    type_A = clean_text(df.iloc[r, 0])
                    sub_B = clean_text(df.iloc[r, 1])
                    if type_A:
                        last_type_A = type_A
                    if not last_type_A and not sub_B:
                        continue
                    val = df.iloc[r, col_start]
                    if pd.isna(val):
                        continue
                    if isinstance(val, (int, float)) and not pd.isna(val):
                        if float(val) == 0:
                            continue
                        val_str = (
                            str(int(val))
                            if float(val).is_integer()
                            else str(val)
                        )
                    else:
                        val_str = str(val).strip()
                        if val_str in ("", "nan"):
                            continue

                    desc_raw = (
                        clean_text(df.iloc[r + 1, col_start])
                        if (r + 1) < nrows
                        else None
                    )
                    if desc_raw:
                        try:
                            float(desc_raw.replace(",", "."))
                            desc_raw = None
                        except Exception:
                            pass
                    desc = normalize_desc(desc_raw) if desc_raw else None
                    label_main = last_type_A or "Unbekannt"
                    label = (
                        f"{label_main} ({sub_B})" if sub_B else label_main
                    )

                    lines.append(
                        f"    {item_nr}.)  {label}: {val_str}"
                        + (f" [{desc}]" if desc else "")
                    )
                    item_nr += 1

                with open(txt_path, "w", encoding="utf-8") as fh:
                    fh.write("\n".join(lines))
                room_texts.append((room_id, "\n".join(lines)))
                all_rooms_data.append({
                    'floor': floor_name_from_sheet(sheet),
                    'room_name': room_id,
                    'room_nr': '',
                    'content_lines': lines[:],
                    'is_summen': True,
                })
                # Summen-Spalte NICHT für Produktzählung verwenden
                # (Doppelzählung vermeiden – Einzelräume genügen)
                continue

            # ── Normale Räume (ab Spalte D) ────────────────────────────
            room_nr = extract_room_nr(room_cell)
            for col in range(col_start, col_end + 1):
                pos = clean_text(df.iloc[POS_ROW, col]) or ""
                bez = clean_text(df.iloc[BEZ_ROW, col]) or ""
                vert = clean_text(df.iloc[VERTEILER_ROW, col]) or ""
                wand = clean_text(df.iloc[WAND_ROW, col]) or ""

                lines.append(f'{pos}.) {room_id} "{bez}"')
                if vert:
                    lines.append(f"    Verteiler: {vert}")
                if wand:
                    lines.append(f"    Wandmaterial: {wand}")

                current_type = None
                item_nr = 1
                for r in range(DATA_START, nrows):
                    tcell = clean_text(df.iloc[r, 0])
                    stcell = clean_text(df.iloc[r, 1])
                    if not tcell and not stcell:
                        continue
                    if tcell:
                        current_type = tcell
                    etype = tcell if tcell else current_type
                    esub = stcell if stcell else None
                    if not etype:
                        continue
                    # Beschreibungszeile (Zeile unter dem Wert/Mengenangabe)
                    desc_raw = (
                        clean_text(df.iloc[r + 1, col])
                        if (r + 1) < nrows
                        else None
                    )
                    if desc_raw:
                        try:
                            float(desc_raw.replace(",", "."))
                            desc_raw = None
                        except Exception:
                            pass

                    # ── Produkte aus der Beschreibung extrahieren ──────
                    # Immer in Beschreibungen suchen, auch wenn Menge leer
                    if desc_raw:
                        position_id = f"{room_nr}{pos}"
                        products = extract_products_from_text(desc_raw)
                        for product_name, count in products:
                            if product_name not in product_data:
                                product_data[product_name] = {
                                    "count": 0,
                                    "positions": [],
                                }
                            product_data[product_name]["count"] += count
                            product_data[product_name]["positions"].append(
                                position_id
                            )

                    val = df.iloc[r, col]
                    val_is_empty = pd.isna(val)
                    if not val_is_empty:
                        if isinstance(val, (int, float)):
                            val_str = (
                                str(int(val))
                                if float(val).is_integer()
                                else str(val)
                            )
                        else:
                            val_str = str(val).strip()
                            if val_str.lower() in ("", "nan"):
                                val_is_empty = True

                    # Debug: Produkt gefunden aber Mengenangabe fehlt
                    if desc_raw and val_is_empty:
                        products_check = extract_products_from_text(desc_raw)
                        if products_check:
                            position_id = f"{room_nr}{pos}"
                            print(
                                f"⚠️  Position {position_id}, Zeile {r}: "
                                f"Produkt(e) gefunden aber Menge leer: "
                                f"{products_check}"
                            )

                    if val_is_empty:
                        continue

                    desc = normalize_desc(desc_raw) if desc_raw else None
                    label = f"{etype} ({esub})" if esub else etype
                    if desc:
                        lines.append(
                            f"    {item_nr}.) {label}: {val_str} [{desc}]"
                        )
                    else:
                        lines.append(
                            f"    {item_nr}.) {label}: {val_str}"
                        )
                    item_nr += 1

                lines.append("")

            with open(txt_path, "w", encoding="utf-8") as fh:
                fh.write("\n".join(lines))
            room_texts.append((room_id, "\n".join(lines)))
            all_rooms_data.append({
                'floor': floor_name_from_sheet(sheet),
                'room_name': extract_room_name_only(room_cell),
                'room_nr': extract_room_nr(room_cell),
                'content_lines': lines[:],
                'is_summen': False,
            })

        # --------------------------------------------------------------
        # PDF-Erstellung (eine Datei pro Excel-Blatt)
        # --------------------------------------------------------------
        sheet_title = clean_text(df.iloc[0, 0]) or sheet
        pdf_name = f"{date_prefix}{raumbuch_name(sheet_title)}.pdf"
        pdf_path = pdf_out / pdf_name

        try:
            pdfmetrics.registerFont(
                TTFont(
                    "DejaVuSans",
                    "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
                )
            )
            base_font = "DejaVuSans"
        except Exception:
            base_font = "Helvetica"

        styles = getSampleStyleSheet()
        styles.add(
            ParagraphStyle(
                name="RoomHeader",
                fontName=base_font,
                fontSize=16,
                leading=20,
                alignment=TA_CENTER,
                spaceAfter=12,
            )
        )
        styles.add(
            ParagraphStyle(
                name="NormalText",
                fontName=base_font,
                fontSize=10,
                leading=14,
                alignment=TA_LEFT,
            )
        )

        doc = SimpleDocTemplate(
            str(pdf_path),
            pagesize=A4,
            rightMargin=20 * mm,
            leftMargin=20 * mm,
            topMargin=20 * mm,
            bottomMargin=20 * mm,
        )
        story = []

        for idx, (room_id, text) in enumerate(room_texts):
            story.append(Paragraph(room_id, styles["RoomHeader"]))
            for line in text.split("\n"):
                if not line.strip():
                    story.append(Spacer(1, 4))
                    continue
                m = re.match(
                    r"(\s*)(\d+\.\)\s*)(.+?:\s*)(\d+)\s*(?:\[(.*)\])?", line
                )
                if m:
                    leading_spaces = m.group(1)
                    numpart = m.group(2)
                    labelpart = m.group(3)
                    valpart = m.group(4)
                    bracket_content = m.group(5)
                    prefix = (
                        leading_spaces + numpart + labelpart + valpart + " "
                    )
                    if bracket_content:
                        bracket_content_norm = normalize_desc(bracket_content)
                        wrapped = wrap_bracket_description_for_pdf(
                            prefix, bracket_content_norm, max_chars=100
                        )
                        story.append(
                            Paragraph(
                                wrapped.replace("  ", "&nbsp;&nbsp;"),
                                styles["NormalText"],
                            )
                        )
                    else:
                        story.append(
                            Paragraph(
                                (
                                    leading_spaces
                                    + numpart
                                    + labelpart
                                    + valpart
                                ).replace("  ", "&nbsp;&nbsp;"),
                                styles["NormalText"],
                            )
                        )
                else:
                    story.append(
                        Paragraph(
                            line.replace("  ", "&nbsp;&nbsp;"),
                            styles["NormalText"],
                        )
                    )

            if idx < len(room_texts) - 1:
                story.append(PageBreak())

        doc.build(story, onFirstPage=_add_page_number,
                  onLaterPages=_add_page_number)
        print(f"✅ Blatt '{sheet}' → PDF erstellt: {pdf_path}")

        # Daten für Gesamt-PDF sammeln (erstes Blatt = Zusammenfassung überspringen)
        if sheet != xls.sheet_names[0]:
            gesamt_pdf_data.append((sheet, sheet_title, room_texts))

    # ==================================================================
    # Produktliste.csv schreiben (mit Webrecherche)
    # ==================================================================
    # Produktnamen über Lookup-Tabelle auflösen, Positionen zusammenführen
    resolved_data: dict[str, dict] = {}
    for raw_name, data in product_data.items():
        friendly = resolve_friendly_name(raw_name, lookup)
        if friendly not in resolved_data:
            resolved_data[friendly] = {"count": 0, "positions": []}
        resolved_data[friendly]["count"] += data["count"]
        resolved_data[friendly]["positions"].extend(data["positions"])

    sorted_products = sorted(
        resolved_data.items(), key=lambda x: product_sort_key(x[0])
    )

    # ------------------------------------------------------------------
    # Webrecherche: Preise und Artikelnummern ermitteln
    # ------------------------------------------------------------------
    skip_web = "--no-web" in sys.argv
    price_map: dict[str, dict] = {}  # name → {article, price, url}

    if not skip_web:
        product_list = [(name, data["count"]) for name, data in sorted_products]
        search_results = search_all_products(product_list, verbose=True)

        for sr in search_results:
            price_map[sr.product_name] = {
                "article": sr.article_number,
                "price": sr.best_price,
                "url": sr.best_url,
            }
    else:
        print("⏭️  Webrecherche übersprungen (--no-web)")

    # ------------------------------------------------------------------
    # CSV schreiben
    # ------------------------------------------------------------------
    csv_path = base_dir / f"{date_prefix}Produktliste.csv"
    gesamtsumme = 0.0

    with open(csv_path, "w", encoding="utf-8") as f:
        f.write("Produktbezeichnung;Artikelnummer;Anzahl;"
                "Einzelpreis;Gesamtpreis;URL;Positionen\n")
        for name, data in sorted_products:
            positions_str = ", ".join(data["positions"])
            count = data["count"]
            info = price_map.get(name, {})
            article = info.get("article", "")
            price = info.get("price")
            url = info.get("url", "")

            if price is not None:
                einzelpreis_str = f"{price:.2f} €".replace(".", ",")
                gesamt = price * count
                gesamtpreis_str = f"{gesamt:.2f} €".replace(".", ",")
                gesamtsumme += gesamt
            else:
                einzelpreis_str = ""
                gesamtpreis_str = ""

            f.write(f"{name};{article};{count};"
                    f"{einzelpreis_str};{gesamtpreis_str};"
                    f"{url};{positions_str}\n")

        # Gesamtsumme als letzte Zeile
        f.write(f"Gesamtsumme;;;;"
                f"{gesamtsumme:.2f} €;;\n".replace(".", ","))

    print(f"✅ Produktliste erstellt: {csv_path} "
          f"({len(sorted_products)} Produkte)")
    if gesamtsumme > 0:
        print(f"💰 Gesamtsumme: {gesamtsumme:.2f} €")

    # ==================================================================
    # Gesamtraumbuch (alle Räume in einer Textdatei)
    # ==================================================================
    combined_path = txt_root / f"{date_prefix}Raumbuch_Gesamt.txt"
    write_combined_raumbuch(all_rooms_data, combined_path)

    # ==================================================================
    # Gesamt-PDF (alle Räume aller Blätter, ohne Zusammenfassung)
    # ==================================================================
    if gesamt_pdf_data:
        gesamt_pdf_path = pdf_out / f"{date_prefix}Raumbuch_Gesamt.pdf"
        try:
            pdfmetrics.registerFont(
                TTFont(
                    "DejaVuSans",
                    "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
                )
            )
            base_font = "DejaVuSans"
        except Exception:
            base_font = "Helvetica"
        bold_font = base_font + "-Bold" if base_font == "Helvetica" else base_font

        g_styles = getSampleStyleSheet()
        g_styles.add(
            ParagraphStyle(
                name="FloorHeader",
                fontName=bold_font,
                fontSize=18,
                leading=24,
                alignment=TA_CENTER,
                spaceAfter=6,
                underline=True,
            )
        )
        g_styles.add(
            ParagraphStyle(
                name="GRoomHeader",
                fontName=base_font,
                fontSize=14,
                leading=18,
                alignment=TA_CENTER,
                spaceAfter=10,
            )
        )
        g_styles.add(
            ParagraphStyle(
                name="GNormalText",
                fontName=base_font,
                fontSize=10,
                leading=14,
                alignment=TA_LEFT,
            )
        )

        g_doc = SimpleDocTemplate(
            str(gesamt_pdf_path),
            pagesize=A4,
            rightMargin=20 * mm,
            leftMargin=20 * mm,
            topMargin=20 * mm,
            bottomMargin=20 * mm,
        )
        g_story = []
        first_room_overall = True

        for sheet_name, sheet_title, room_texts_list in gesamt_pdf_data:
            # Etagen-/Wohneinheit-Überschrift (fett, zentriert, unterstrichen)
            if not first_room_overall:
                g_story.append(PageBreak())
            floor_label = floor_name_from_sheet(sheet_name)
            g_story.append(
                Paragraph(
                    f"<b><u>{floor_label}</u></b>",
                    g_styles["FloorHeader"],
                )
            )
            g_story.append(Spacer(1, 8))

            for idx, (room_id, text) in enumerate(room_texts_list):
                if idx > 0:
                    g_story.append(PageBreak())
                # Raum-Überschrift (zentriert, unterstrichen)
                g_story.append(
                    Paragraph(
                        f"<u>{room_id}</u>",
                        g_styles["GRoomHeader"],
                    )
                )
                g_story.append(Spacer(1, 6))
                for line in text.split("\n"):
                    if not line.strip():
                        g_story.append(Spacer(1, 4))
                        continue
                    m_line = re.match(
                        r"(\s*)(\d+\.\)\s*)(.+?:\s*)(\d+)\s*(?:\[(.*)\])?",
                        line,
                    )
                    if m_line:
                        leading_spaces = m_line.group(1)
                        numpart = m_line.group(2)
                        labelpart = m_line.group(3)
                        valpart = m_line.group(4)
                        bracket_content = m_line.group(5)
                        prefix = (
                            leading_spaces + numpart + labelpart + valpart
                            + " "
                        )
                        if bracket_content:
                            bracket_content_norm = normalize_desc(
                                bracket_content
                            )
                            wrapped = wrap_bracket_description_for_pdf(
                                prefix, bracket_content_norm, max_chars=100
                            )
                            g_story.append(
                                Paragraph(
                                    wrapped.replace("  ", "&nbsp;&nbsp;"),
                                    g_styles["GNormalText"],
                                )
                            )
                        else:
                            g_story.append(
                                Paragraph(
                                    (
                                        leading_spaces
                                        + numpart
                                        + labelpart
                                        + valpart
                                    ).replace("  ", "&nbsp;&nbsp;"),
                                    g_styles["GNormalText"],
                                )
                            )
                    else:
                        g_story.append(
                            Paragraph(
                                line.replace("  ", "&nbsp;&nbsp;"),
                                g_styles["GNormalText"],
                            )
                        )
                first_room_overall = False

        g_doc.build(g_story, onFirstPage=_add_page_number,
                    onLaterPages=_add_page_number)
        print(f"✅ Gesamt-PDF erstellt: {gesamt_pdf_path}")


# ═══════════════════════════════════════════════════════════════════════════════
# Entrypoint
# ═══════════════════════════════════════════════════════════════════════════════
if __name__ == "__main__":
    from excelraumbuch.cli import main
    main()
