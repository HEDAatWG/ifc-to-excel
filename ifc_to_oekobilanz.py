"""IFC (Design Transfer View) -> bestehende Excel-Mappe, z.B. die Ökobilanz.

Das Skript liest die IFC-Datei mit ifc_to_excel.py (gleiche Blätter, gleiche Regeln) und
schreibt die Blätter direkt in eine bestehende Mappe. Das Schreiben übernimmt Excel selbst
(über pywin32). So bleiben Formeln, Dropdowns und Formate der Mappe unverändert.

Was pro Blatt passiert (Blatt "Elemente" gehört zur Tabelle "T_Elemente")
  - Die Tabelle gibt es schon: ihre Daten werden ersetzt. Name und Lage der Tabelle bleiben,
    damit die Formeln der Mappe weiter auf sie zeigen. Die Spalten werden über ihren Namen
    zugeordnet; bestehende Spalten behalten ihre Position:
      Spalte in Mappe und IFC   -> neue Werte
      Spalte nur im IFC         -> wird hinten an die Tabelle angefügt
      Spalte nur in der Mappe   -> bleibt stehen, aber leer (Formeln darauf bleiben gültig)
  - Die Tabelle fehlt: das Blatt wird am Ende der Mappe angefügt.

Sicherheitsprüfung
  Stehen in der Mappe Formeln mit #REF!, bricht das Skript ab, ohne etwas zu ändern. Solche
  Bezüge sind verloren (z.B. weil Rohblätter gelöscht wurden); ein Import repariert sie nicht.

Vorlage
  Steht im Dateinamen der Mappe "Vorlage" oder "template", wird sie nie selbst gefüllt: das
  Skript legt zuerst eine Kopie neben der IFC-Datei an (modell.ifc -> modell_Oekobilanz.xlsx)
  und füllt diese. Eine Vorlage enthält die Rohtabellen leer, damit ihre Formeln gültig sind.

Danach ist die Mappe in Excel offen und noch nicht gespeichert: prüfen, dann selbst speichern.

Aufruf
  python ifc_to_oekobilanz.py                    -> IFC-Datei wählen, Vorlage automatisch
  python ifc_to_oekobilanz.py modell.ifc         -> Vorlage automatisch
  python ifc_to_oekobilanz.py modell.ifc mappe.xlsx -> andere Vorlage oder bestehende Mappe
  Die Vorlage Oekobilanz_template.xlsx wird im Ordner des Skripts gesucht, sonst im Ordner
  darüber (z.B. Skript im Unterordner Scripts, Vorlage im Ordner darüber).
  Fehlt sie, erscheint ein Dialog.
  Während das Skript läuft, Excel nicht bedienen.

Voraussetzung: Excel für Windows; pip install pywin32 (dazu die Pakete von ifc_to_excel.py)
"""
import shutil
import sys
from pathlib import Path

import pythoncom
import pywintypes
import win32com.client

from ifc_to_excel import pick_file, read_ifc, unique_columns

# Ausgaben mit Sonderzeichen sollen das Skript nie abbrechen
sys.stdout.reconfigure(errors="replace")

# Argumente an Excel gehen nach ihrer Reihenfolge (Namen wie After=... kommen nicht an).
# Ein ausgelassenes Argument wird mit SKIP markiert (getestet: None und Missing gehen nicht).
SKIP = pythoncom.Empty

# Excel-Konstanten (Zahlenwerte aus der Excel-Dokumentation)
XL_CALCULATION_MANUAL = -4135  # Excel rechnet erst auf Befehl
XL_FORMULAS = -4123            # beim Suchen den Formeltext durchsuchen
XL_PART = 2                    # Suchtext darf ein Teil des Zellinhalts sein
XL_SRC_RANGE = 1               # Tabelle aus einem Zellbereich erstellen
XL_YES = 1                     # erste Zeile ist die Kopfzeile

ROWS_PER_WRITE = 500           # so viele Zeilen auf einmal an Excel schicken
TEMPLATE_NAME = "Oekobilanz_template.xlsx"  # Standardvorlage


def find_template():
    """Standardvorlage im Ordner des Skripts oder im Ordner darüber; None, wenn nicht gefunden."""
    folder = Path(__file__).resolve().parent
    for candidate in (folder / TEMPLATE_NAME, folder.parent / TEMPLATE_NAME):
        if candidate.exists():
            return candidate
    return None


# =============================================================================
# Excel-Mappe
# =============================================================================

def open_workbook(path):
    """Mappe in Excel holen: ist sie schon offen, diese nehmen, sonst öffnen."""
    try:
        excel = win32com.client.GetActiveObject("Excel.Application")  # laufendes Excel
    except pywintypes.com_error:
        excel = win32com.client.Dispatch("Excel.Application")         # Excel starten
    excel.Visible = True
    for book in excel.Workbooks:
        if book.Name.lower() == path.name.lower():
            return excel, book
    return excel, excel.Workbooks.Open(str(path))


def sheets_with_ref_errors(book):
    """Namen der Blätter, in denen eine Formel #REF! enthält (= ein verlorener Bezug)."""
    # Find(Suchtext, Startzelle, Suchen in, Vergleich)
    return [
        sheet.Name for sheet in book.Worksheets
        if sheet.UsedRange.Find("#REF!", SKIP, XL_FORMULAS, XL_PART) is not None
    ]


def find_table(book, table_name):
    """Excel-Tabelle mit diesem Namen suchen, egal auf welchem Blatt. None, wenn es sie nicht gibt."""
    for sheet in book.Worksheets:
        for table in sheet.ListObjects:
            if table.Name.lower() == table_name.lower():
                return table
    return None


def add_table(book, sheet_name, table_name):
    """Neues Blatt am Ende der Mappe mit einer leeren Tabelle (Kopfzeile 'Datei' + eine Zeile)."""
    # Worksheets.Add(vor Blatt, nach Blatt)
    sheet = book.Worksheets.Add(SKIP, book.Worksheets(book.Worksheets.Count))
    sheet.Name = sheet_name
    sheet.Cells(1, 1).Value = "Datei"
    # ListObjects.Add(Quelltyp, Bereich, Verknüpfung, hat Kopfzeile)
    table = sheet.ListObjects.Add(XL_SRC_RANGE, sheet.Range("A1:A2"), SKIP, XL_YES)
    table.Name = table_name
    return table


def cell_value(value):
    """Wert für eine Excel-Zelle. Text bekommt ein Apostroph vorne, damit Excel ihn als Text
    speichert und nicht umdeutet (sonst wird z.B. aus "001" die Zahl 1, aus "1/2" ein Datum).
    Das Apostroph ist nur in der Bearbeitungszeile sichtbar, nicht Teil des Werts."""
    if isinstance(value, str):
        return "'" + value
    return value


# =============================================================================
# Daten in eine Tabelle schreiben
# =============================================================================

def replace_data(table, rows):
    """Daten der Excel-Tabelle durch die Zeilen aus dem IFC ersetzen; Spalten über den Namen.
    Gibt zurück: (neu angefügte Spalten, Spalten ohne Werte im IFC)."""
    sheet = table.Range.Worksheet

    # 1. Spalten festlegen: bestehende bleiben, wo sie sind, neue kommen hinten dazu
    keys = list(dict.fromkeys(key for row in rows for key in row))  # Reihenfolge wie im Export
    names = unique_columns(keys)
    old_columns = [column.Name for column in table.ListColumns]
    old_lower = {name.lower() for name in old_columns}
    new_columns = [name for name in names if name.lower() not in old_lower]
    columns = old_columns + new_columns
    position = {name.lower(): i for i, name in enumerate(columns)}
    column_of_key = {key: position[name.lower()] for key, name in zip(keys, names)}
    names_lower = {name.lower() for name in names}
    emptied = [name for name in old_columns if name.lower() not in names_lower]

    # 2. Werte Zeile für Zeile in diese Spaltenreihenfolge bringen
    values = []
    for row in rows:
        line = [None] * len(columns)
        for key, value in row.items():
            line[column_of_key[key]] = cell_value(value)
        values.append(line)

    # 3. Alte Werte löschen, neue Spaltennamen rechts neben die Kopfzeile schreiben
    first_row, first_col = table.Range.Row, table.Range.Column
    last_row = first_row + max(len(values), 1)  # eine Tabelle hat mindestens eine Datenzeile
    last_col = first_col + len(columns) - 1
    if table.DataBodyRange is not None:
        table.DataBodyRange.ClearContents()
    if new_columns:
        header = sheet.Range(sheet.Cells(first_row, first_col + len(old_columns)),
                             sheet.Cells(first_row, last_col))
        header.Value = [[cell_value(name) for name in new_columns]]

    # 4. Tabelle auf die neue Grösse bringen; die Kopfzellen werden zu Spaltennamen
    table.Resize(sheet.Range(sheet.Cells(first_row, first_col), sheet.Cells(last_row, last_col)))

    # 5. Werte schreiben, in Blöcken von ROWS_PER_WRITE Zeilen
    for start in range(0, len(values), ROWS_PER_WRITE):
        block = values[start:start + ROWS_PER_WRITE]
        top = first_row + 1 + start
        sheet.Range(sheet.Cells(top, first_col),
                    sheet.Cells(top + len(block) - 1, last_col)).Value = block
    return new_columns, emptied


def fill_workbook(excel, book, sheets):
    """Alle Blätter in die Mappe schreiben. Excel rechnet erst am Schluss neu, das spart Zeit."""
    calculation = excel.Calculation
    excel.ScreenUpdating = False
    excel.Calculation = XL_CALCULATION_MANUAL
    try:
        for sheet_name, rows in sheets.items():
            table = find_table(book, "T_" + sheet_name)
            action = "ersetzt"
            if table is None:
                table = add_table(book, sheet_name, "T_" + sheet_name)
                action = "angefügt"
            new_columns, emptied = replace_data(table, rows)
            print(f"  {sheet_name:<22}{len(rows):>6} Zeilen  {action}", end="")
            if new_columns and action == "ersetzt":
                print(f", {len(new_columns)} neue Spalten", end="")
            print()
            if rows:  # bei einer leeren Tabelle wären es alle Spalten
                for name in emptied:
                    print(f"      leer, nicht im IFC: {name}")
    finally:
        excel.ScreenUpdating = True
        print("Excel rechnet die Mappe neu ...")
        excel.Calculation = calculation


# =============================================================================
# Ablauf
# =============================================================================

def main():
    # 1. Dateien bestimmen: Aufruf-Argumente oder Dialoge
    args = sys.argv[1:]
    ifc_path = args[0] if args else pick_file("IFC-Datei wählen", ("IFC-Dateien", "*.ifc"))
    if not ifc_path:
        print("Abgebrochen: keine IFC-Datei gewählt.")
        return 1
    if len(args) > 1:
        book_path = args[1]
    else:  # Standardvorlage, sonst Dialog
        book_path = find_template() or pick_file(
            "Vorlage oder Excel-Mappe wählen (z.B. Ökobilanz)", ("Excel-Mappen", "*.xlsx *.xlsm"))
    if not book_path:
        print("Abgebrochen: keine Excel-Mappe gewählt.")
        return 1
    ifc_path, book_path = Path(ifc_path), Path(book_path)

    # 2. IFC lesen (nur Design Transfer View), wie in ifc_to_excel.py
    try:
        sheets = read_ifc(ifc_path)
    except ValueError as exc:
        print(f"Abgebrochen: {exc}")
        return 1

    # 3. Eine Vorlage wird nie selbst gefüllt, sondern zuerst neben die IFC-Datei kopiert
    if "vorlage" in book_path.stem.lower() or "template" in book_path.stem.lower():
        new_path = ifc_path.with_name(ifc_path.stem + "_Oekobilanz" + book_path.suffix)
        if new_path.exists():
            print(f"Abgebrochen: {new_path.name} gibt es schon. Diese Mappe wählen, um sie")
            print("zu aktualisieren, oder sie umbenennen, um neu aus der Vorlage zu beginnen.")
            return 1
        shutil.copy(book_path, new_path)
        print(f"Neue Mappe aus der Vorlage: {new_path}")
        book_path = new_path

    # 4. Mappe in Excel öffnen und auf verlorene Bezüge prüfen
    print(f"Öffne {book_path.name} in Excel ...")
    excel, book = open_workbook(book_path)
    broken = sheets_with_ref_errors(book)
    if broken:
        print("Abgebrochen, nichts geändert: In der Mappe stehen Formeln mit #REF! auf den Blättern")
        print("  " + ", ".join(broken))
        print("Diese Bezüge sind verloren und werden durch den Import nicht repariert.")
        print("Eine Version der Mappe mit intakten Formeln verwenden.")
        return 1

    # 5. Blätter schreiben
    fill_workbook(excel, book, sheets)
    print(f"Fertig: {book.Name} ist in Excel offen und noch nicht gespeichert.")
    print("Bitte prüfen (z.B. QS_Prüfungen) und dann speichern.")
    return 0


if __name__ == "__main__":
    code = 1
    try:
        code = main()
    except Exception as exc:  # verständliche Meldung statt sofort schliessendem Fenster
        import traceback

        traceback.print_exc()
        print(f"\nFehler: {exc}")
    # Bei Doppelklick (ohne Argumente) Fenster offen lassen
    if len(sys.argv) < 3:
        try:
            input("\nEnter zum Schliessen ...")
        except EOFError:
            pass
    sys.exit(code)
