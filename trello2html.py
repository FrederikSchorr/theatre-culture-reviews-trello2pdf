"""Theater & Kultur Reviews aus Trello als HTML und PDF exportieren.

Aufruf:  python trello2html.py          (Vorjahr + Gesamtübersicht über alle Jahre)
         python trello2html.py 2026     (bestimmtes Jahr + Gesamtübersicht)
"""

import argparse
import base64
import functools
import html
import io
import os
import shutil
import subprocess
import sys
import tempfile
from datetime import date, datetime
from pathlib import Path
from urllib.parse import urlparse

import requests
from openpyxl import Workbook
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.styles import Alignment
from openpyxl.worksheet.table import Table, TableStyleInfo
from PIL import Image

PROJECT_DIR = Path(__file__).resolve().parent

# Custom-Field-IDs und Dropdown-Werte des Trello-Boards
DATE_FIELD_ID = "650eab393bb23cef7cc22a01"
STARS_FIELD_ID = "650dd59d5973d39ae593be5b"
STARS = {
    "650e74f3185e03e3bdc91ad4": "🕳️",
    "650dd79347a7686c998bb170": "⭐",
    "650dd797372df4875df6ef91": "⭐⭐",
    "650dd79d3ab52f64293fb9fb": "⭐⭐⭐",
    "650dd7a1b752d20d0e181561": "⭐⭐⭐⭐",
    "650dd59d5973d39ae593be5c": "⭐⭐⭐⭐⭐",
}

# Reihenfolge der Abschnitte; Karten aus anderen Listen werden nicht exportiert
LIST_ORDER = ["Theater", "Tanz, Musical, Konzert", "Kabarett", "Ausstellung"]

CSS = """
@import url('https://fonts.googleapis.com/css2?family=EB+Garamond:wght@400;700&display=swap');
@page { size: A4; margin: 1cm; }
body { font-family: 'EB Garamond', serif; }
h3 { font-size: 1.8em; break-after: avoid; }
h4 { font-size: 1.4em; margin-top: 15px; break-after: avoid; }
table { border-collapse: collapse; width: 100%; margin-bottom: 20px; }
td { vertical-align: top; padding: 8px; }
td.info { width: 20%; }
td.cover { width: 20%; text-align: center; }
td.cover img { width: 150px; height: auto; }
td.text { width: 60%; }
"""


def load_env(path):
    """Liest KEY=VALUE-Zeilen; bereits gesetzte Umgebungsvariablen haben Vorrang."""
    if not path.exists():
        return
    for line in path.read_text(encoding="utf-8-sig").splitlines():
        line = line.strip()
        if line and not line.startswith("#") and "=" in line:
            key, value = line.split("=", 1)
            value = value.strip().strip("\"'")
            if value:
                os.environ.setdefault(key.strip(), value)


def find_onedrive_env(max_depth=3):
    """Sucht trello2html/.env auf OneDrive, höchstens max_depth Ordner tief."""
    root = os.environ.get("OneDrive")
    if not root:
        return None
    for depth in range(max_depth + 1):
        found = sorted(Path(root).glob("*/" * depth + "trello2html/.env"))
        if found:
            return found[0]
    return None


def trello_session():
    # Zugangsdaten im Header statt in der URL, damit sie in keiner Fehlermeldung landen
    session = requests.Session()
    session.headers["Authorization"] = (
        f'OAuth oauth_consumer_key="{os.environ["API_KEY"]}", '
        f'oauth_token="{os.environ["TOKEN"]}"'
    )
    return session


def cover_url(card):
    attachments = card.get("attachments", [])
    # zuerst das in Trello gewählte Titelbild, sonst der erste Anhang mit Vorschau
    for attachment in attachments:
        if attachment["id"] == card.get("idAttachmentCover"):
            return attachment["url"]
    for attachment in attachments:
        if attachment.get("previews"):
            return attachment["previews"][-1]["url"]
    return None


def fetch_cards(session, board_id):
    def get(resource, **params):
        url = f"https://api.trello.com/1/boards/{board_id}/{resource}"
        response = session.get(url, params=params, timeout=30)
        response.raise_for_status()
        return response.json()

    list_names = {item["id"]: item["name"] for item in get("lists")}
    cards = []
    for card in get(
        "cards",
        attachments="true",
        customFieldItems="true",
        fields="name,desc,idList,idAttachmentCover",
    ):
        day = stars = None
        for field in card.get("customFieldItems", []):
            if field["idCustomField"] == DATE_FIELD_ID and field.get("value"):
                day = field["value"].get("text")
            elif field["idCustomField"] == STARS_FIELD_ID and field.get("idValue"):
                stars = STARS.get(field["idValue"])

        card_year = day[:4] if day and len(day) >= 4 else None
        if not (day or stars):
            continue

        cards.append(
            {
                "List": list_names.get(card["idList"], "Unknown List"),
                "Title": card["name"],
                "Date": day or "",
                "Stars": stars or "",
                "Description": card["desc"] or "-",
                "Image": cover_url(card) or "",
                "Year": card_year or "",
            }
        )
    return sorted(cards, key=lambda c: c["Date"], reverse=True)


@functools.cache
def embedded_image(session, url, max_width=450, quality=80):
    """Lädt ein Bild, verkleinert es und gibt es als JPEG-Data-URI zurück (oder None)."""
    if not url:
        return None
    host = urlparse(url).hostname or ""
    # den Trello-Token nur an Trello schicken, nicht an fremde Bild-Server
    is_trello = host == "trello.com" or host.endswith(".trello.com")
    try:
        response = (session if is_trello else requests).get(url, timeout=30)
        response.raise_for_status()
        image = Image.open(io.BytesIO(response.content)).convert("RGBA")
        if image.width > max_width:
            height = int(max_width * image.height / image.width)
            image = image.resize((max_width, height), Image.Resampling.LANCZOS)
        # immer als JPEG speichern, PNG und WEBP würden das PDF stark aufblähen;
        # transparente Stellen werden weiß
        flat = Image.new("RGB", image.size, "white")
        flat.paste(image, mask=image.getchannel("A"))
        buffer = io.BytesIO()
        flat.save(buffer, format="JPEG", quality=quality, optimize=True)
    except (requests.RequestException, OSError) as error:
        print(f"Bild konnte nicht geladen werden: {url}\n  {error}")
        return None
    encoded = base64.b64encode(buffer.getvalue()).decode("ascii")
    return f"data:image/jpeg;base64,{encoded}"


def render_table(session, cards):
    rows = []
    for card in cards:
        source = embedded_image(session, card["Image"])
        image = f'<img src="{source}" alt="">' if source else ""
        rows.append(
            f'<tr><td class="info"><strong>{html.escape(card["Title"])}</strong><br>'
            f'{html.escape(card["Date"])}<br>{card["Stars"]}</td>'
            f'<td class="cover">{image}</td>'
            f'<td class="text">{html.escape(card["Description"])}</td></tr>'
        )
    return "<table><tbody>\n" + "\n".join(rows) + "\n</tbody></table>\n"


def render_html(session, cards, year):
    parts = [
        '<!DOCTYPE html>\n<html lang="de"><head><meta charset="utf-8">'
        f"<title>Theater &amp; Kultur {year}</title><style>{CSS}</style></head><body>\n"
    ]
    for list_name in LIST_ORDER:
        section = [c for c in cards if c["List"] == list_name]
        if not section:
            continue
        print(f"  {list_name}: {len(section)}")
        parts.append(f"<h3>{html.escape(list_name)} ({len(section)})</h3>\n")
        if year:
            parts.append(render_table(session, section))
            continue
        for y in sorted({c["Year"] for c in section if c["Year"]}, reverse=True):
            of_year = [c for c in section if c["Year"] == y]
            parts.append(f"<h4>{y} ({len(of_year)})</h4>\n")
            parts.append(render_table(session, of_year))
    parts.append("</body></html>\n")
    return "".join(parts)


def find_browser():
    candidates = [os.environ.get("BROWSER_PATH")]
    for base in ("PROGRAMFILES(X86)", "PROGRAMFILES"):
        if os.environ.get(base):
            candidates.append(os.path.join(os.environ[base], "Microsoft/Edge/Application/msedge.exe"))
            candidates.append(os.path.join(os.environ[base], "Google/Chrome/Application/chrome.exe"))
    candidates += [shutil.which(n) for n in ("msedge", "google-chrome", "chromium")]
    return next((c for c in candidates if c and Path(c).is_file()), None)


def write_pdf(html_path, pdf_path):
    browser = find_browser()
    if not browser:
        sys.exit("Weder Edge noch Chrome gefunden. Pfad in BROWSER_PATH angeben.")
    # erst in ein temporäres Verzeichnis drucken: so ist ein Fehlschlag erkennbar,
    # auch wenn schon ein älteres PDF am Ziel liegt
    with tempfile.TemporaryDirectory(ignore_cleanup_errors=True) as tmp:
        printed = Path(tmp) / "out.pdf"
        subprocess.run(
            [
                browser,
                "--headless",
                "--disable-gpu",
                f"--user-data-dir={Path(tmp) / 'profile'}",
                "--no-pdf-header-footer",
                f"--print-to-pdf={printed}",
                html_path.resolve().as_uri(),
            ],
            check=True,
            capture_output=True,
            timeout=300,
        )
        if not printed.is_file():
            sys.exit("Der Browser hat kein PDF erzeugt.")
        shutil.move(printed, pdf_path)


def export(session, cards, year, name, pdf_dir):
    """Schreibt HTML und PDF; year="" steht für alle Jahre, gruppiert nach Jahr."""
    print(name)
    work_dir = PROJECT_DIR / "output"
    work_dir.mkdir(exist_ok=True)
    pdf_dir.mkdir(parents=True, exist_ok=True)
    html_path = work_dir / f"{name}.html"
    html_path.write_text(render_html(session, cards, year), encoding="utf-8")
    pdf_path = pdf_dir / f"{name}.pdf"
    write_pdf(html_path, pdf_path)
    print(f"PDF:  {pdf_path}")


def excel_date(text):
    """Macht aus 2025-10-03 oder 2025-10 ein echtes Datum samt passendem Anzeigeformat."""
    for pattern, number_format in (("%Y-%m-%d", "yyyy-mm-dd"), ("%Y-%m", "yyyy-mm")):
        try:
            return datetime.strptime(text, pattern).date(), number_format
        except ValueError:
            pass
    return text, "General"


def write_excel(cards, path):
    widths = {"List": 19, "Title": 29, "Date": 11, "Stars": 15, "Description": 110, "Image": 27}
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Theater & Kultur Reviews"
    sheet.append(list(widths))
    for card in cards:
        sheet.append([ILLEGAL_CHARACTERS_RE.sub("", card[key]) for key in widths])
        row = sheet[sheet.max_row]
        for cell in row:
            cell.alignment = Alignment(vertical="top", wrap_text=cell.column_letter in "BE")
            if cell.data_type == "f":  # Text, der mit "=" beginnt, ist keine Formel
                cell.data_type = "s"
        row[2].value, row[2].number_format = excel_date(card["Date"])
    for column, width in zip("ABCDEF", widths.values()):
        sheet.column_dimensions[column].width = width
    sheet.freeze_panes = "C2"
    table = Table(displayName="Reviews", ref=sheet.dimensions)
    table.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
    sheet.add_table(table)
    try:
        workbook.save(path)
    except PermissionError:
        sys.exit(f"{path} lässt sich nicht schreiben. Ist die Datei noch in Excel geöffnet?")


def main():
    for stream in (sys.stdout, sys.stderr):
        stream.reconfigure(encoding="utf-8")
    parser = argparse.ArgumentParser(
        description="Trello-Reviews als PDF exportieren: ein Jahr und alle Jahre."
    )
    parser.add_argument(
        "year", nargs="?", type=int, default=date.today().year - 1, help="Standard: das Vorjahr"
    )
    parser.add_argument("--force", action="store_true", help="vorhandenes Jahres-PDF überschreiben")
    args = parser.parse_args()
    year = str(args.year)

    # eine .env im Projekt geht vor, sonst gilt die auf OneDrive (übersteht einen Rechnerwechsel)
    load_env(PROJECT_DIR / ".env")
    onedrive_env = find_onedrive_env()
    if onedrive_env:
        load_env(onedrive_env)
    missing = [k for k in ("API_KEY", "TOKEN", "BOARD_ID") if not os.environ.get(k)]
    if missing:
        sys.exit(f"Bitte in .env eintragen: {', '.join(missing)}")

    fallback = str(PROJECT_DIR / "output")
    year_dir = Path(os.path.expandvars(os.environ.get("YEAR_DIR", fallback)).replace("{year}", year))
    all_dir = Path(os.path.expandvars(os.environ.get("ALL_DIR", fallback)))
    year_name = f"{year} Theater & Kultur"
    all_name = "Theater & Kultur Reviews"
    # das Gesamt-PDF wird jedes Mal neu geschrieben, ein Jahres-PDF nur mit --force
    if (year_dir / f"{year_name}.pdf").exists() and not args.force:
        sys.exit(f"{year_dir / year_name}.pdf existiert schon. Mit --force überschreiben.")

    session = trello_session()
    cards = fetch_cards(session, os.environ["BOARD_ID"])
    skipped = sorted({c["List"] for c in cards} - set(LIST_ORDER))
    cards = [c for c in cards if c["List"] in LIST_ORDER]
    if skipped:
        print(f"Nicht exportierte Listen: {'; '.join(skipped)}")
    of_year = [c for c in cards if c["Year"] == year]
    if not of_year:
        sys.exit(f"Keine Karten für {year} gefunden.")

    export(session, of_year, year, year_name, year_dir)
    export(session, cards, "", all_name, all_dir)

    excel_path = all_dir / f"{all_name}.xlsx"
    write_excel(cards, excel_path)
    print(f"XLSX: {excel_path}")


if __name__ == "__main__":
    main()
