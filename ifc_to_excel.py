"""IFC (Design Transfer View) -> neue Excel-Datei, als Datengrundlage für eine Ökobilanz.

Das Skript liest die IFC-Datei mit ifc_lesen.py und schreibt jede Tabelle auf ein eigenes
Blatt einer neuen Excel-Datei, als Excel-Tabelle "T_<Blatt>" mit Filter und fixierter
Kopfzeile. Welche Tabellen es gibt und wie sie verknüpft sind: siehe ifc_lesen.py.

Aufruf
  python ifc_to_excel.py                      -> Dateiauswahl-Dialog
  python ifc_to_excel.py modell.ifc           -> Ausgabe: modell_export.xlsx neben der IFC-Datei
  python ifc_to_excel.py modell.ifc out.xlsx  -> eigener Ausgabepfad
  Drag-and-drop einer IFC-Datei auf das Skript funktioniert ebenfalls.

Voraussetzung: pip install ifcopenshell pandas openpyxl
"""
import sys
from pathlib import Path

import pandas as pd
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo

from ifc_lesen import pick_file, read_ifc

# Ausgaben mit Sonderzeichen sollen das Skript nie abbrechen
sys.stdout.reconfigure(errors="replace")


def main():
    # 1. IFC-Datei bestimmen: Aufruf-Argument oder Dialog
    args = sys.argv[1:]
    ifc_path = args[0] if args else pick_file("IFC-Datei wählen", ("IFC-Dateien", "*.ifc"))
    if not ifc_path:
        print("Abgebrochen: keine IFC-Datei gewählt.")
        return 1
    ifc_path = Path(ifc_path)
    if len(args) > 1:
        out_path = Path(args[1])
    else:  # neben der IFC-Datei: modell.ifc -> modell_export.xlsx
        out_path = ifc_path.with_name(ifc_path.stem + "_export.xlsx")

    # 2. IFC lesen (nur Design Transfer View)
    try:
        sheets = read_ifc(ifc_path)
    except ValueError as exc:
        print(f"Abgebrochen: {exc}")
        return 1

    # 3. Excel schreiben
    try:
        write_excel(sheets, out_path)
    except PermissionError:
        print(f"Kann {out_path.name} nicht schreiben. Ist die Datei in Excel geöffnet?")
        return 1

    for sheet_name, rows in sheets.items():
        print(f"  {sheet_name:<22}{len(rows):>6} Zeilen")
    print(f"Datei: {out_path}")
    return 0


def write_excel(sheets, out_path):
    """Jede Tabelle auf ein eigenes Blatt der Excel-Datei schreiben."""
    with pd.ExcelWriter(out_path, engine="openpyxl") as writer:
        for sheet_name, rows in sheets.items():
            if rows:
                table = pd.DataFrame(rows)
            else:
                table = pd.DataFrame({"Hinweis": ["Keine Einträge in dieser IFC-Datei"]})
            table.to_excel(writer, sheet_name=sheet_name, index=False)
            format_sheet(writer.sheets[sheet_name])


def format_sheet(sheet):
    """Excel-Tabelle mit Filter, fixierter Kopfzeile und passenden Spaltenbreiten."""
    if sheet.max_row < 2:
        return
    last_cell = f"{get_column_letter(sheet.max_column)}{sheet.max_row}"
    table = Table(displayName="T_" + sheet.title, ref=f"A1:{last_cell}")
    table.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
    sheet.add_table(table)
    sheet.freeze_panes = "A2"
    for column in sheet.iter_cols(max_row=min(sheet.max_row, 200)):  # Breite: erste 200 Zeilen
        width = max(len(str(cell.value)) if cell.value is not None else 0 for cell in column)
        letter = get_column_letter(column[0].column)
        sheet.column_dimensions[letter].width = min(max(width + 2, 8), 50)  # 8 bis 50 Zeichen


if __name__ == "__main__":
    code = 1
    try:
        code = main()
    except Exception as exc:  # verständliche Meldung statt sofort schliessendem Fenster
        import traceback

        traceback.print_exc()
        print(f"\nFehler: {exc}")
    # Bei Doppelklick/Drag-and-drop (ohne Ausgabepfad) Fenster offen lassen
    if len(sys.argv) < 3:
        try:
            input("\nEnter zum Schliessen ...")
        except EOFError:
            pass
    sys.exit(code)
