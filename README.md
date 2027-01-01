# theatre-culture-reviews-trello2html

Meine Theater & Kultur Reviews aus Trello als PDF und Excel exportieren.

[`trello2html.py`](trello2html.py) liest die Karten eines Trello-Boards (inkl. Titelbild und den
Custom Fields "Datum" und "Sterne") und erzeugt daraus eine Übersicht mit eingebetteten Bildern,
gruppiert nach Liste (bei allen Jahren zusätzlich nach Jahr).

## Einrichtung

Benötigt Python 3 sowie Edge oder Chrome (für das PDF).

```bash
pip install -r requirements.txt
```

`.env.example` als `.env` kopieren und ausfüllen, entweder in den Projektordner oder auf OneDrive in
einen Ordner namens `trello2html` (bis zu drei Ebenen tief, bleibt bei einem Rechnerwechsel erhalten).
In den Pfaden kann `%OneDrive%` verwendet werden.

- `API_KEY`, `TOKEN`: unter https://trello.com/power-ups/admin erstellen
- `BOARD_ID`: ID oder Kurzlink des Boards (der Teil nach `/b/` in der Board-URL)
- `YEAR_DIR` (optional): Zielordner für das Jahres-PDF, `{year}` wird durch das Jahr ersetzt
- `ALL_DIR` (optional): Zielordner für die Gesamtübersicht (PDF und Excel)

## Verwendung

```bash
python trello2html.py               # Vorjahr + Gesamtübersicht über alle Jahre
python trello2html.py 2026          # bestimmtes Jahr + Gesamtübersicht
python trello2html.py 2026 --force  # vorhandenes Jahres-PDF überschreiben
```

Die Gesamtübersicht (PDF und Excel) wird bei jedem Lauf neu aus Trello erzeugt; Änderungen direkt in der
Excel-Datei gehen dabei verloren. Das HTML landet in `output/`, ebenso die
PDFs, wenn keine Zielordner angegeben sind.

Die Custom-Field-IDs, die Sterne-Zuordnung und die Reihenfolge der Listen stehen oben im Skript und
müssen zum eigenen Board passen.
