/**
 * Ökobilanz aktualisieren – Office Script der Ökobilanz-Mappe
 *
 * Ablauf (Funktion main, gleich unten)
 *   1. Lesen      Rohdaten des IFC-Imports (Elemente, Bauteil_Material, Materialien, Profiles),
 *                 Annahmen, Spaltenzuordnung, KBOB-Liste, SIA 2032 Anhang C und die Eingaben in
 *                 Materialliste und Bauteilkatalog
 *   2. Rechnen    nur mit diesen Daten, ohne Excel (Funktion compute)
 *   3. Schreiben  vier Tabellen mit Werten (keine Formeln) und die Dropdowns der Eingabespalten
 *
 * Die vier Tabellen
 *   Materialliste   ein Material pro Zeile: Kennwerte (Dichte, THG, PEnr, UBP ...) und ihre Quelle
 *   Bauteilkatalog  ein Bauteiltyp × Schicht bzw. Profil pro Zeile: Material, Dicke, Lebensdauer
 *   Bauteile        ein Bauteil pro Zeile: Volumen, Fläche, Prüfhinweise, Summen
 *   Masterliste     ein Bauteil × Schicht bzw. Profil pro Zeile, dazu Bewehrung und Holzständer
 *                   als eigene Zeilen: Menge, Kennwerte, Wirkung, Lebensdauer
 *
 * Grundsätze
 *   - Wo das Modell einen Wert hat, gilt er. Eine Eingabe (gelbe Spalte) übersteuert ihn; fehlt er,
 *     wird er wo möglich aus der KBOB-Liste ergänzt. Eine Spalte nennt jeweils die Quelle.
 *   - Eingaben bleiben beim Aktualisieren erhalten. Was es im Modell nicht mehr gibt, wird mit
 *     "Im Modell = Nein" markiert, nicht gelöscht.
 *   - Die Tabellen bleiben bestehen, nur die Zahl ihrer Zeilen ändert sich. So zeigen die Formeln
 *     der Mappe (QS_Prüfungen, Annahmenliste ...) weiter auf sie.
 *
 * Geschwindigkeit: Jede Abfrage an Excel (z.B. getValues) ist ein Rundgang zwischen Script und
 * Mappe und kostet Zeit. Das Script liest deshalb jede Tabelle mit wenigen Abfragen, rechnet ohne
 * Excel und schreibt in grossen Blöcken. Keine Abfrage steht in einer Schleife über Zeilen.
 *
 * Rechenregeln im Detail: docs/Rechenregeln.md
 */

// =============================================================================
// 1 Ablauf
// =============================================================================

function main(workbook: ExcelScript.Workbook) {
  // 1. Lesen: alle Daten aus der Mappe holen
  const input = readInput(workbook);

  // 2. Rechnen: ohne Zugriff auf Excel
  const out = compute(input);

  // 3. Schreiben: die vier Tabellen, dann die Dropdowns der Eingabespalten
  const materialliste = writeTable(workbook, "T_Materialliste", out.materialliste);
  const katalog = writeTable(workbook, "T_Bauteilkatalog", out.katalog);
  writeTable(workbook, "T_Bauteile", out.bauteile);
  writeTable(workbook, "T_Masterliste", out.masterliste);
  writeDropdowns(workbook, materialliste, katalog, out);

  // Kurzfassung im Ausgabefenster des Scripts
  for (const line of out.summary) console.log(line);
}

// =============================================================================
// 2 Einstellungen im Script
// =============================================================================

// Fehlt ein Modellwert (Dichte, THG, PEnr, UBP), wird er über die KBOB-ID des Modells aus der
// KBOB-Liste ergänzt. false = fehlende Werte bleiben leer (wie die frühere Mappe).
const MODELLWERTE_AUS_KBOB_ERGAENZEN = true;

// Materialklassen, die als Beton gelten (Revit schreibt die Klasse in der Sprache des Programms)
const BETON_KLASSEN = ["Concrete", "Beton"];

// So viele Zeilen schickt das Script auf einmal an Excel
const ZEILEN_JE_BLOCK = 1000;

// =============================================================================
// 3 Spalten der vier Tabellen
// =============================================================================
// Reihenfolge wie in Excel; die Tabellen der Vorlage haben genau diese Spalten. Eine Eingabe steht
// direkt hinter dem Wert, den sie übersteuert; dahinter folgt der verwendete Wert.
// Eingabespalten erkennt das Script am Namen: "(Wahl)" am Ende oder "Eingabe" im Namen.

const ML_COLS = [  // Materialliste
  "Material-Nr", "Material", "Herkunft", "Im Modell", "Materialklasse", "Anzahl Bauteile",
  "KBOB-ID Modell", "KBOB-Bezeichnung Modell", "KBOB-Kategorie (Wahl)", "KBOB-Material (Wahl)",
  "KBOB-ID", "KBOB-Bezeichnung",
  "Mengenbezug Modell", "Mengenbezug (Wahl)", "Mengenbezug", "Faktoren je",
  "Dichte Modell (kg/m3)", "Dichte Eingabe (kg/m3)", "Dichte (kg/m3)",
  "Flächengewicht Eingabe (kg/m2)", "Flächengewicht (kg/m2)",
  "THG Modell (kg CO2e/kg)", "THG Eingabe (kg CO2e/kg)", "THG (kg CO2e/kg)",
  "PEnr Modell (kWh/kg)", "PEnr Eingabe (kWh/kg)", "PEnr (kWh/kg)",
  "UBP Modell (UBP/kg)", "UBP Eingabe (UBP/kg)", "UBP (UBP/kg)",
  "C biogen Eingabe (kg C/kg)", "C biogen (kg C/kg)",
  "Quelle Kennwerte", "Bilanzrelevant", "Bewehrbar", "Holzständer", "Status",
  "Zeilen in Masterliste", "Volumen in Masterliste (m3)",
];
const KB_COLS = [  // Bauteilkatalog
  "Schlüssel", "eBKP-H Nr", "eBKP-H Bezeichnung", "Bauteiltyp", "Nr", "Komponente",
  "Anzahl Bauteile", "Im Modell",
  "Material Modell", "Material (Wahl)", "Material",
  "Schichtdicke Modell (m)", "Schichtdicke Eingabe (m)", "Schichtdicke (m)",
  "Lebensdauer Modell (a)", "Lebensdauer Anhang C (a)", "Lebensdauer Eingabe (a)",
  "Lebensdauer (a)", "Volumen Material (m3)",
];
const BA_COLS = [  // Bauteile
  "Element-ID", "Klasse", "Name", "Geschoss", "Haus", "eBKP-H Nr", "eBKP-H Bezeichnung",
  "Prüfhinweis", "Bauteil-Nr", "Bauteiltyp", "Volumen Revit (m3)", "Volumen Qto (m3)",
  "Volumen Qto brutto (m3)", "Volumen verwendet (m3)", "Quelle Volumen", "Ersatzquelle verwendet",
  "Abweichung Revit zu Qto", "Fläche (m2)", "Fläche Qto (m2)", "Fläche Volumen/Dicke (m2)",
  "Abweichung Fläche", "Bauteildicke Modell (m)", "Summe Schichtdicke (m)", "Abweichung Dicke (m)",
  "Bewehrungsgehalt (kg/m3)", "Lebensdauer Modell (a)", "Lebensdauer Anhang C (a)",
  "Anzahl Materialzeilen", "Summe Volumenanteile", "Bewehrbare Zeilen", "Masse (kg)",
  "THG (kg CO2e)", "UBP", "PEnr (kWh)", "C biogen (kg C)", "THG pro Jahr (kg CO2e/a)",
];
const MA_COLS = [  // Masterliste
  "Zeile", "Element-ID", "Bauteil-Nr", "Klasse", "Name", "Geschoss", "Haus", "eBKP-H Nr",
  "eBKP-H Bezeichnung", "Bauteiltyp", "Katalog-Schlüssel", "Nr", "Komponente", "Material Modell",
  "Material", "Material-Nr", "Quelle Material", "Bewehrbar", "Materialdefinition",
  "Schichtdicke Modell (m)", "Schichtdicke (m)", "Anteilsmethode", "Volumenanteil",
  "Volumen Bauteil (m3)", "Quelle Volumen", "Fläche Bauteil (m2)", "Schichtfläche (m2)",
  "Volumen Material (m3)", "Mengenbezug", "Dichte (kg/m3)", "Flächengewicht (kg/m2)", "Masse (kg)",
  "Faktoren je", "THG-Faktor (kg CO2e/kg)", "UBP-Faktor (UBP/kg)", "PEnr-Faktor (kWh/kg)",
  "C biogen-Faktor (kg C/kg)", "THG (kg CO2e)", "UBP", "PEnr (kWh)", "C biogen (kg C)",
  "Lebensdauer (a)", "Quelle Lebensdauer", "THG pro Jahr (kg CO2e/a)", "Prüfhinweis",
];

// Farben (Vorgabe): Eingaben gelb, Zwischenergebnisse grau, Ergebnisse grün, Modellwerte ohne
const FARBE_EINGABE = "#FFFFCC";
const FARBE_ZWISCHEN = "#F2F2F2";
const FARBE_ERGEBNIS = "#CCFFCC";
const RESULT_COLS = [
  "Masse (kg)", "THG (kg CO2e)", "UBP", "PEnr (kWh)", "C biogen (kg C)", "THG pro Jahr (kg CO2e/a)",
];
const MODEL_COLS = [  // Werte direkt aus dem Modell
  "Material-Nr", "Material", "Herkunft", "Im Modell", "Materialklasse", "Anzahl Bauteile",
  "KBOB-ID Modell", "KBOB-Bezeichnung Modell", "Dichte Modell (kg/m3)", "THG Modell (kg CO2e/kg)",
  "PEnr Modell (kWh/kg)", "UBP Modell (UBP/kg)", "Schlüssel", "eBKP-H Nr", "eBKP-H Bezeichnung",
  "Bauteiltyp", "Nr", "Komponente", "Material Modell", "Schichtdicke Modell (m)",
  "Lebensdauer Modell (a)", "Element-ID", "Klasse", "Name", "Geschoss", "Haus", "Bauteil-Nr",
  "Volumen Revit (m3)", "Volumen Qto (m3)", "Volumen Qto brutto (m3)", "Bauteildicke Modell (m)",
  "Bewehrungsgehalt (kg/m3)", "Zeile", "Katalog-Schlüssel", "Materialdefinition",
  "Mengenbezug Modell", "Summe Schichtdicke (m)",
];

/** Eingabespalte? Ihr Inhalt bleibt beim Aktualisieren erhalten. */
function isInput(col: string): boolean {
  return col.endsWith("(Wahl)") || col.indexOf("Eingabe") >= 0;
}

/** Farbe einer Spalte; "" = keine Farbe. */
function columnColor(col: string): string {
  if (isInput(col)) return FARBE_EINGABE;
  if (RESULT_COLS.indexOf(col) >= 0) return FARBE_ERGEBNIS;
  if (MODEL_COLS.indexOf(col) >= 0) return "";
  return FARBE_ZWISCHEN;
}

// =============================================================================
// 4 Lesen
// =============================================================================

type Cell = string | number | boolean;   // Wert einer Excel-Zelle
type Row = { [col: string]: Cell };      // Zeile als Spaltenname -> Wert

/** Eine Tabelle: Spaltennamen und Zeilen (Werte in der Reihenfolge der Spalten). */
interface Table {
  headers: string[];
  rows: Cell[][];
}

/** Annahmen (benannte Zellen LCA_... auf dem Blatt Annahmen). */
interface Settings {
  mengenquelle: string;       // "Revit" oder "Qto"
  volBasis: string;           // "netto" oder "brutto"
  ohneWirkung: string;        // Material ohne Wirkung, z.B. "Air"
  kbobVersion: string;        // "Modell" oder z.B. "V9.0"
  lebensdauerQuelle: string;  // "Anhang C (eBKP-H)" oder anderes = keine Ergänzung
  amortVariante: string;      // mehrere Gruppen in Anhang C: "kürzeste", "längste" oder Mittelwert
  bewAktiv: string;           // Bewehrung berücksichtigen: "Ja" / "Nein"
  bewStahl: string;           // KBOB-Bezeichnung des Armierungsstahls
  kennungMager: string;       // Text in der KBOB-Bezeichnung von unbewehrtem Beton
  holzAnteil: number;         // Volumenanteil der Holzständer (0..1)
  holzKennung: string;        // Text im Material der Schichten mit Holzständern
  holzBauteil: string;        // Text im Typnamen der Bauteile mit Holzständern ("" = alle)
  holzMaterial: string;       // KBOB-Bezeichnung des Holzes der Ständer
  tolVol: number;             // Toleranz Volumen Revit zu Qto (Anteil, z.B. 0.05)
  tolDicke: number;           // Toleranz Summe Schichtdicken zu Bauteildicke (m)
  tolFlaeche: number;         // Toleranz Fläche Qto zu Volumen/Dicke (Anteil)
}

/** Alles, was die Rechnung braucht. */
interface Input {
  settings: Settings;
  elemente: { [sp: string]: Cell[] };     // Spalten der Elemente, nach Sp_-Namen
  elementCount: number;
  materialien: { [sp: string]: Cell[] };  // Spalten der Materialien, nach Sp_M_-Namen
  materialCount: number;
  bauteilMaterial: Table;  // Spalten von BM_COLS (unten)
  profiles: Table;         // Profile-ID, ProfileDef.XDim [m], ProfileDef.YDim [m]
  kbob: Table;             // KBOB-Liste, alle Versionen
  amortisation: Table;     // SIA 2032 Anhang C: eBKP-H Gruppe, Amortisationszeit (a)
  materialliste: Table | null;  // bisherige Materialliste (für die Eingaben)
  katalog: Table | null;        // bisheriger Bauteilkatalog (für die Eingaben)
}

// Gelesene Spalten der Rohtabellen Elemente und Materialien, mit ihrem technischen Namen.
// Welche Export-Spalte dazugehört, steht auf dem Blatt Spaltenzuordnung (Tabelle T_Spalten).
const SP_ELEMENTE = [
  "Sp_ID", "Sp_Klasse", "Sp_Name", "Sp_Geschoss", "Sp_TypName", "Sp_Haus", "Sp_VolRevit",
  "Sp_QNetBeam", "Sp_QNetColumn", "Sp_QNetFooting", "Sp_QNetMember", "Sp_QNetSlab", "Sp_QNetWall",
  "Sp_QGrossBeam", "Sp_QGrossColumn", "Sp_QGrossFooting", "Sp_QGrossMember", "Sp_QGrossSlab",
  "Sp_QGrossWall", "Sp_WandBreite", "Sp_DickeDefault", "Sp_Dicke", "Sp_Bewehrung",
  "Sp_Lebensdauer", "Sp_eBKP_Nr", "Sp_eBKP_Bez", "Sp_FlRevit", "Sp_FlNetSlab", "Sp_FlNetWall",
  "Sp_FlNetCov", "Sp_FlGrossSlab", "Sp_FlGrossWall", "Sp_FlGrossCov",
];
const SP_MATERIALIEN = [
  "Sp_M_ID", "Sp_M_Name", "Sp_M_Klasse", "Sp_M_Anzahl", "Sp_M_Dichte", "Sp_M_Bez",
  "Sp_M_KBOBID", "Sp_M_THG", "Sp_M_PE", "Sp_M_UBP",
];
// Gelesene Spalten der Rohtabelle Bauteil_Material (Namen wie im IFC-Export)
const BM_COLS = [
  "Element-ID", "Nr", "Materialdefinition-Klasse", "Profile-ID", "Material-ID",
  "LayerThickness [m]",
];

function readInput(workbook: ExcelScript.Workbook): Input {
  // 1. Annahmen
  const text = (name: string) => str(readNamed(workbook, name)).trim();
  const zahl = (name: string) => num(readNamed(workbook, name)) || 0;
  const settings: Settings = {
    mengenquelle: text("LCA_Mengenquelle"), volBasis: text("LCA_Vol_Basis"),
    ohneWirkung: text("LCA_Mat_OhneWirkung"), kbobVersion: text("LCA_KBOB_Version"),
    lebensdauerQuelle: text("LCA_Lebensdauer_Quelle"), amortVariante: text("LCA_Amort_Variante"),
    bewAktiv: text("LCA_Bew_Aktiv"), bewStahl: text("LCA_Bew_Stahl"),
    kennungMager: text("LCA_Kennung_Mager"), holzAnteil: zahl("LCA_Holz_Anteil"),
    holzKennung: text("LCA_Holz_Kennung"), holzBauteil: text("LCA_Holz_Bauteil"),
    holzMaterial: text("LCA_Holz_Material"), tolVol: zahl("LCA_Tol_Vol"),
    tolDicke: zahl("LCA_Tol_Dicke"), tolFlaeche: zahl("LCA_Tol_Flaeche"),
  };

  // 2. Spaltenzuordnung: technischer Name (Sp_...) -> Spaltenname im IFC-Export
  const zuordnung = readTable(workbook, "T_Spalten");
  const exportName: { [sp: string]: string } = {};
  for (const r of zuordnung.rows) {
    exportName[str(val(zuordnung, r, "Name (technisch)"))] =
      str(val(zuordnung, r, "Spaltenname im Export"));
  }

  // 3. Rohtabellen Elemente und Materialien: nur die zugeordneten Spalten, nach Sp_-Namen.
  //    Eine Spalte, die im Export fehlt, fehlt auch hier (die Rechnung gilt sie als leer).
  const bySp = (tableName: string, sps: string[]) => {
    const t = readTable(workbook, tableName, sps.map((sp) => exportName[sp] || ""));
    const cols: { [sp: string]: Cell[] } = {};
    for (const sp of sps) {
      const i = exportName[sp] ? colIndex(t.headers, exportName[sp]) : -1;
      if (i >= 0) cols[sp] = t.rows.map((r) => r[i]);
    }
    return { cols, n: t.rows.length };
  };
  const elemente = bySp("T_Elemente", SP_ELEMENTE);
  const materialien = bySp("T_Materialien", SP_MATERIALIEN);

  // 4. Übrige Tabellen
  return {
    settings,
    elemente: elemente.cols, elementCount: elemente.n,
    materialien: materialien.cols, materialCount: materialien.n,
    bauteilMaterial: readTable(workbook, "T_Bauteil_Material", BM_COLS),
    profiles: readTable(workbook, "T_Profiles",
      ["Profile-ID", "ProfileDef.XDim [m]", "ProfileDef.YDim [m]"]),
    kbob: readTable(workbook, "T_KBOB_Material"),
    amortisation: readTable(workbook, "T_Amortisation"),
    materialliste: readTable(workbook, "T_Materialliste"),
    katalog: readTable(workbook, "T_Bauteilkatalog"),
  };
}

/**
 * Tabelle lesen; leere Zeilen entfallen. Ohne `columns` die ganze Tabelle, sonst nur diese
 * Spalten (bei den grossen Rohtabellen viel weniger Daten). Spalten, die es nicht gibt, fehlen
 * im Ergebnis. Abfragen an Excel: Tabelle, Kopfzeile, Zeilenzahl und eine für alle Werte bzw.
 * eine je Spalte.
 */
function readTable(workbook: ExcelScript.Workbook, name: string, columns?: string[]): Table {
  const table = workbook.getTable(name);
  if (!table) throw new Error(`Tabelle ${name} fehlt in der Mappe.`);
  const all = table.getHeaderRowRange().getValues()[0].map((v) => str(v));
  const headers = !columns ? all
    : columns.filter((c, i) => colIndex(all, c) >= 0 && columns.indexOf(c) === i);
  if (table.getRowCount() === 0) return { headers, rows: [] };

  const body = table.getRangeBetweenHeaderAndTotal();
  let rows: Cell[][];
  if (!columns) {
    rows = body.getValues();
  } else {
    // je Spalte eine Abfrage, dann zu Zeilen zusammensetzen
    const values = headers.map((h) => body.getColumn(colIndex(all, h)).getValues());
    rows = values.length === 0 ? [] : values[0].map((_, r) => values.map((col) => col[r][0]));
  }
  return { headers, rows: rows.filter((r) => r.some((c) => str(c) !== "")) };
}

/** Wert einer benannten Zelle, z.B. LCA_Mengenquelle ("" wenn es den Namen nicht gibt). */
function readNamed(workbook: ExcelScript.Workbook, name: string): Cell {
  const item = workbook.getNamedItem(name);
  const range = item ? item.getRange() : undefined;
  return range ? range.getValue() : "";
}

// =============================================================================
// 5 Rechnen (ohne Excel)
// =============================================================================

/** Ergebnis der Rechnung. */
interface Output {
  materialliste: Table;
  katalog: Table;
  bauteile: Table;
  masterliste: Table;
  kbobKategorien: string[];  // Dropdown "KBOB-Kategorie (Wahl)"
  kbobListe: Cell[][];       // [Kategorie, Material] nach Kategorie sortiert, für "KBOB-Material"
  summary: string[];         // Kurzfassung für das Ausgabefenster
}

function compute(inp: Input): Output {
  const s = inp.settings;

  // 1. Grundlagen: KBOB-Liste, Materialien, Bauteile, deren Schichten und Profile
  const kbob = readKbob(inp.kbob, kbobVersion(s));
  const materials = buildMaterials(inp, kbob);
  const elements = buildElements(inp);
  const elById: { [id: string]: Bauteil } = {};  // Bauteil je Element-ID
  const elNr: { [id: string]: number } = {};      // Bauteil-Nr je Element-ID
  elements.forEach((el, i) => {
    if (!(el.id in elById)) {
      elById[el.id] = el;
      elNr[el.id] = i + 1;
    }
  });
  const parts = buildParts(inp, elById);
  const aufbau = buildAufbau(parts);

  // 2. Bauteilkatalog: Modellwerte und bisherige Eingaben je Bauteiltyp × Schicht
  const alterKatalog = readOldKatalog(inp.katalog);
  const katalog = buildKatalog(parts, alterKatalog);

  // 3. Masterliste: Menge, Kennwerte und Wirkung je Schicht bzw. Profil
  const master = buildMasterliste(s, parts, aufbau, materials, elNr, katalog);

  // 4. Summen aus der Masterliste für Katalog, Bauteile und Materialliste
  const katRows = katalogRows(katalog, alterKatalog, master, elById, s);
  const baRows = bauteileRows(elements, elNr, aufbau, master, s);
  const mlRows = materiallisteRows(materials, master);

  // 5. Listen für die KBOB-Dropdowns, nach Kategorie und Bezeichnung sortiert
  const sortiert = kbob.slice().sort((a, b) =>
    a.category.localeCompare(b.category) || a.name.localeCompare(b.name));
  const kategorien = unique(sortiert.map((e) => e.category)).filter((c) => c !== "");

  const total = (col: string) => master.reduce((sum, r) => sum + (num(r[col]) || 0), 0);
  return {
    materialliste: { headers: ML_COLS, rows: mlRows.map((r) => toRow(ML_COLS, r)) },
    katalog: { headers: KB_COLS, rows: katRows.map((r) => toRow(KB_COLS, r)) },
    bauteile: { headers: BA_COLS, rows: baRows.map((r) => toRow(BA_COLS, r)) },
    masterliste: { headers: MA_COLS, rows: master.map((r) => toRow(MA_COLS, r)) },
    kbobKategorien: kategorien,
    kbobListe: sortiert.map((e) => [e.category, e.name]),
    summary: [
      `Masterliste: ${master.length} Zeilen, Bauteile: ${baRows.length}, ` +
        `Katalog: ${katRows.length}, Materialliste: ${mlRows.length}`,
      `THG ${(total("THG (kg CO2e)") / 1000).toFixed(3)} t CO2e, ` +
        `Masse ${(total("Masse (kg)") / 1000).toFixed(3)} t, ` +
        `UBP ${(total("UBP") / 1e6).toFixed(3)} Mio., ` +
        `PEnr ${(total("PEnr (kWh)") / 1000).toFixed(3)} MWh, ` +
        `C biogen ${(total("C biogen (kg C)") / 1000).toFixed(3)} t`,
    ],
  };
}

// -----------------------------------------------------------------------------
// 5.1 KBOB-Liste
// -----------------------------------------------------------------------------

/** Ein Eintrag der KBOB-Liste. */
interface KbobEntry {
  id: string; name: string; category: string;
  dichte: number | null;  // Rohdichte (kg/m3) oder Flächenmasse (kg/m2), siehe einheit
  einheit: string;        // "kg/m3" oder "kg/m2"
  bezug: string;          // Bezug der Faktoren: "kg" oder "m2"
  thg: number | null; pe: number | null; ubp: number | null; c: number | null;
}

/** Version der KBOB-Liste für Auswahl und Ergänzung ("Modell" -> V9.0). */
function kbobVersion(s: Settings): string {
  return same(s.kbobVersion, "Modell") || s.kbobVersion === "" ? "V9.0" : s.kbobVersion;
}

/** Einträge einer Version der KBOB-Liste. */
function readKbob(t: Table, version: string): KbobEntry[] {
  const rows = t.rows.filter((r) => str(val(t, r, "Version")) === version);
  return rows.map((r) => ({
    id: str(val(t, r, "ID-Nr")), name: str(val(t, r, "Bezeichnung")),
    category: str(val(t, r, "Materialkategorie")),
    dichte: numText(val(t, r, "Rohdichte (kg/m3)")),
    einheit: str(val(t, r, "Einheit Rohdichte")) || "kg/m3",
    bezug: str(val(t, r, "Bezug")) || "kg",
    thg: numText(val(t, r, "THG (kg CO2e/kg)")), pe: numText(val(t, r, "PEnr (kWh/kg)")),
    ubp: numText(val(t, r, "UBP (UBP/kg)")),
    c: numText(val(t, r, "Biogener Kohlenstoff (kg C/kg)")),
  }));
}

// -----------------------------------------------------------------------------
// 5.2 Materialliste
// -----------------------------------------------------------------------------

/** Ein Material der Materialliste. */
interface Material {
  nr: number;                 // Material-Nr = Position in der Liste
  name: string;
  herkunft: string;           // "Modell", "Benutzer", "Annahmen (Bewehrung)" ...
  imModell: boolean;
  klasse: string;             // Materialklasse, z.B. "Concrete"
  anzahl: Cell;               // Anzahl Bauteile laut Modell
  kbobIdModell: string; kbobNameModell: string;
  modell: { dichte: number | null; thg: number | null; pe: number | null; ubp: number | null };
  inputs: Row;                // Eingabespalten der bisherigen Materialliste
  defaultKbob: string;        // KBOB-Bezeichnung aus den Annahmen (Armierungsstahl, Holz)
  // verwendete Werte (setKennwerte):
  kbobId: string; kbobName: string;
  mengenbezugModell: string;  // "Volumen", wenn das Modell eine Rohdichte hat
  mengenbezug: string;        // "Volumen" (Masse über Rohdichte) oder "Fläche" (Flächengewicht)
  faktorJe: string;           // Faktoren je "kg" oder je "m2"
  dichte: number | null; flaechengewicht: number | null;
  thg: number | null; pe: number | null; ubp: number | null; c: number;
  quelle: string;             // Quellen der Kennwerte, z.B. "Modell; KBOB V9.0 (Modell-ID)"
  bilanzrelevant: boolean; bewehrbar: boolean; holzstaender: boolean;
  status: string;             // "OK", "Kennwerte fehlen", "Dichte fehlt" ...
}

function buildMaterials(inp: Input, kbob: KbobEntry[]): Material[] {
  const s = inp.settings;
  const list: Material[] = [];
  const byName: { [nameLower: string]: Material } = {};
  const add = (name: string, herkunft: string): Material => {
    const mat: Material = {
      nr: 0, name, herkunft, imModell: false, klasse: "", anzahl: "",
      kbobIdModell: "", kbobNameModell: "",
      modell: { dichte: null, thg: null, pe: null, ubp: null }, inputs: {}, defaultKbob: "",
      kbobId: "", kbobName: "", mengenbezugModell: "", mengenbezug: "Volumen", faktorJe: "kg",
      dichte: null, flaechengewicht: null, thg: null, pe: null, ubp: null, c: 0, quelle: "",
      bilanzrelevant: true, bewehrbar: false, holzstaender: false, status: "",
    };
    list.push(mat);
    byName[name.toLowerCase()] = mat;
    return mat;
  };

  // 1. Bisherige Liste: Reihenfolge und Eingaben bleiben (auch selbst ergänzte Materialien)
  const old = inp.materialliste;
  if (old) {
    for (const r of old.rows) {
      const name = str(val(old, r, "Material")).trim();
      if (name === "" || byName[name.toLowerCase()]) continue;
      const mat = add(name, str(val(old, r, "Herkunft")) || "Benutzer");
      if (mat.herkunft === "Benutzer") mat.klasse = str(val(old, r, "Materialklasse"));
      for (const c of ML_COLS) {
        if (isInput(c)) mat.inputs[c] = val(old, r, c);
      }
    }
  }

  // 2. Materialien des Modells (neu oder aktualisiert)
  const m = (sp: string, i: number) => spValue(inp.materialien, sp, i);
  for (let i = 0; i < inp.materialCount; i++) {
    const name = str(m("Sp_M_Name", i)).trim() || str(m("Sp_M_ID", i));
    const mat = byName[name.toLowerCase()] || add(name, "Modell");
    if (mat.imModell) continue;  // gleicher Name zweimal im Modell: der erste gilt
    mat.herkunft = "Modell";
    mat.imModell = true;
    mat.klasse = str(m("Sp_M_Klasse", i));
    mat.anzahl = m("Sp_M_Anzahl", i);
    mat.kbobIdModell = str(m("Sp_M_KBOBID", i));
    mat.kbobNameModell = str(m("Sp_M_Bez", i));
    mat.modell = {
      dichte: num(m("Sp_M_Dichte", i)), thg: num(m("Sp_M_THG", i)),
      pe: num(m("Sp_M_PE", i)), ubp: num(m("Sp_M_UBP", i)),
    };
  }

  // 3. Armierungsstahl und Holz der Holzständer aus den Annahmen, falls nicht im Modell
  const ensure = (kbobName: string, herkunft: string) => {
    if (kbobName === "") return;
    if (list.some((x) => x.imModell && same(x.kbobNameModell, kbobName))) return;
    const mat = byName[kbobName.toLowerCase()] || add(kbobName, herkunft);
    if (!mat.imModell) {
      mat.herkunft = herkunft;
      mat.defaultKbob = kbobName;
      mat.imModell = true;
    }
  };
  ensure(s.bewStahl, "Annahmen (Bewehrung)");
  ensure(s.holzMaterial, "Annahmen (Holzständer)");

  // 4. Nummern und verwendete Kennwerte
  list.forEach((mat, i) => {
    mat.nr = i + 1;
    setKennwerte(mat, kbob, s);
  });
  return list;
}

/**
 * Verwendete Kennwerte eines Materials. Reihenfolge: Eingabe > KBOB-Auswahl (Dropdown) >
 * Modell > KBOB über die KBOB-ID des Modells > KBOB über die Bezeichnung aus den Annahmen.
 */
function setKennwerte(mat: Material, kbob: KbobEntry[], s: Settings) {
  const byName = (name: string) => (name === "" ? undefined
    : kbob.find((e) => same(e.name, name)));
  const wahl = byName(str(mat.inputs["KBOB-Material (Wahl)"]));
  const byIdRaw = mat.kbobIdModell === "" ? undefined
    : kbob.find((e) => idKey(e.id) === idKey(mat.kbobIdModell));
  const byId = MODELLWERTE_AUS_KBOB_ERGAENZEN ? byIdRaw : undefined;
  const byDefault = byName(mat.defaultKbob);
  const quellen: string[] = [];
  const label = (e: KbobEntry) => "KBOB " + kbobVersion(s)
    + (e === wahl ? " (Wahl)" : e === byId ? " (Modell-ID)" : " (Annahmen)");

  // Mengenbezug: Eingabe > KBOB-Auswahl > Modell (hat es eine Rohdichte: Volumen) > KBOB über
  // Modell-ID bzw. Annahmen. Ein KBOB-Eintrag mit Flächenmasse (kg/m2) ergibt "Fläche".
  const modellDichte = mat.modell.dichte !== null && mat.modell.dichte > 0;
  mat.mengenbezugModell = modellDichte ? "Volumen" : "";
  const kbobMenge = wahl || (modellDichte ? undefined : byId || byDefault);
  const bezugWahl = str(mat.inputs["Mengenbezug (Wahl)"]);
  mat.mengenbezug = bezugWahl === "Volumen" || bezugWahl === "Fläche" ? bezugWahl
    : kbobMenge && kbobMenge.einheit === "kg/m2" ? "Fläche" : "Volumen";

  // Rohdichte (bei Mengenbezug Volumen) bzw. Flächengewicht (bei Fläche)
  const dichteEingabe = num(mat.inputs["Dichte Eingabe (kg/m3)"]);
  const fgEingabe = num(mat.inputs["Flächengewicht Eingabe (kg/m2)"]);
  const hat = (e: KbobEntry | undefined, einheit: string) =>
    !!e && e.einheit === einheit && e.dichte !== null && e.dichte > 0;
  mat.dichte = null;
  mat.flaechengewicht = null;
  if (mat.mengenbezug === "Volumen") {
    if (dichteEingabe !== null) { mat.dichte = dichteEingabe; quellen.push("Eingabe"); }
    else if (wahl && hat(wahl, "kg/m3")) { mat.dichte = wahl.dichte; quellen.push(label(wahl)); }
    else if (modellDichte) { mat.dichte = mat.modell.dichte; quellen.push("Modell"); }
    else if (byId && hat(byId, "kg/m3")) { mat.dichte = byId.dichte; quellen.push(label(byId)); }
    else if (byDefault && hat(byDefault, "kg/m3")) {
      mat.dichte = byDefault.dichte;
      quellen.push(label(byDefault));
    }
  } else {
    const e = [wahl, byId, byDefault].find((x) => hat(x, "kg/m2"));
    if (fgEingabe !== null) { mat.flaechengewicht = fgEingabe; quellen.push("Eingabe"); }
    else if (e) { mat.flaechengewicht = e.dichte; quellen.push(label(e)); }
  }

  // Faktoren THG, PEnr, UBP; der KBOB-Eintrag, aus dem sie stammen, bestimmt "je kg" oder "je m2"
  let faktorQuelle: KbobEntry | undefined;
  const pick = (field: "thg" | "pe" | "ubp", inputCol: string): number | null => {
    const eingabe = num(mat.inputs[inputCol]);
    const kbobWert = (e: KbobEntry | undefined) => !!e && e[field] !== null;
    // Wert aus einem KBOB-Eintrag übernehmen und den Eintrag als Quelle merken
    const ausKbob = (e: KbobEntry): number | null => {
      quellen.push(label(e));
      faktorQuelle = e;
      return e[field];
    };
    if (eingabe !== null) { quellen.push("Eingabe"); return eingabe; }
    if (wahl && kbobWert(wahl)) return ausKbob(wahl);
    if (mat.modell[field] !== null) { quellen.push("Modell"); return mat.modell[field]; }
    if (byId && kbobWert(byId)) return ausKbob(byId);
    if (byDefault && kbobWert(byDefault)) return ausKbob(byDefault);
    return null;
  };
  mat.thg = pick("thg", "THG Eingabe (kg CO2e/kg)");
  mat.pe = pick("pe", "PEnr Eingabe (kWh/kg)");
  mat.ubp = pick("ubp", "UBP Eingabe (UBP/kg)");
  mat.faktorJe = faktorQuelle && faktorQuelle.bezug === "m2" ? "m2" : "kg";

  // C biogen: kein Modellwert; Eingabe, sonst KBOB (auch ohne die Ergänzung oben), sonst 0
  const cEingabe = num(mat.inputs["C biogen Eingabe (kg C/kg)"]);
  const cKbob = wahl || byIdRaw || byDefault;
  mat.c = cEingabe !== null ? cEingabe : cKbob && cKbob.c !== null ? cKbob.c : 0;

  // KBOB-Eintrag, Quelle und Eigenschaften
  const used = wahl || (mat.kbobIdModell !== "" ? undefined : byDefault);
  mat.kbobId = used ? used.id : mat.kbobIdModell;
  mat.kbobName = used ? used.name : mat.kbobNameModell;
  mat.quelle = unique(quellen).join("; ") || "–";
  mat.bilanzrelevant = !same(mat.name, s.ohneWirkung);
  mat.bewehrbar = BETON_KLASSEN.some((k) => same(mat.klasse, k))
    && (s.kennungMager === "" || !contains(mat.kbobName, s.kennungMager));
  mat.holzstaender = s.holzAnteil > 0 && s.holzKennung !== "" && mat.bilanzrelevant
    && (contains(mat.name, s.holzKennung) || contains(mat.kbobName, s.holzKennung));

  // Status: was fehlt oder auffällt. "Faktor prüfen" ist eine Plausibilitätsprüfung: UBP = 0
  // oder UBP/THG ausserhalb 100 bis 10'000 deutet auf einen falschen Kennwert hin.
  const ratio = mat.thg !== null && mat.thg > 0 && mat.ubp !== null ? mat.ubp / mat.thg : null;
  const flaecheOhneGewicht = mat.mengenbezug === "Fläche" && mat.faktorJe === "kg"
    && mat.flaechengewicht === null;
  mat.status = !mat.bilanzrelevant ? "Nicht bilanzrelevant"
    : mat.thg === null ? "Kennwerte fehlen"
    : mat.mengenbezug === "Volumen" && (mat.dichte === null || mat.dichte <= 0) ? "Dichte fehlt"
    : flaecheOhneGewicht ? "Flächengewicht fehlt"
    : mat.thg > 0 && (mat.ubp === 0 || (ratio !== null && (ratio < 100 || ratio > 10000)))
      ? "Faktor prüfen"
    : "OK";
}

// -----------------------------------------------------------------------------
// 5.3 Bauteile
// -----------------------------------------------------------------------------

/** Ein Bauteil (Zeile der Rohtabelle Elemente) mit den Grössen für die Bilanz. */
interface Bauteil {
  id: string; klasse: string; name: string; geschoss: string;
  haus: string; ebkpNr: string; ebkpBez: string;  // leer: "nicht zugeordnet"
  typ: string;                 // Typname laut Modell
  katalogTyp: string;          // Typ für den Katalog; ohne Typname "ohne Typ: <Klasse>"
  volumen: number | null;      // verwendetes Volumen
  quelleVolumen: string;       // "Revit", "Qto netto", "Qto brutto" oder "fehlt"
  ersatz: boolean;             // nicht die gewählte Mengenquelle verwendet
  volRevit: number | null; qNet: number | null; qGross: number | null;
  abwRevitQto: number | null;  // Volumen Revit / Qto netto - 1
  flaeche: number | null;      // verwendete Fläche
  flaecheQto: number | null;   // Qto-Fläche nach Klasse (Slab, Wall, Covering)
  dicke: number | null;        // Bauteildicke laut Modell
  bewehrung: number | null;    // Bewehrungsgehalt (kg/m3)
  lebensdauerModell: Cell;
  lebensdauerC: number | null; // Lebensdauer nach SIA 2032 Anhang C
}

function buildElements(inp: Input): Bauteil[] {
  const s = inp.settings;
  const e = inp.elemente;
  const qto = same(s.mengenquelle, "Qto");    // Mengenquelle laut Annahmen: Qto statt Revit
  const brutto = same(s.volBasis, "brutto");  // Volumenbasis laut Annahmen
  const gruppen = readAnhangC(inp.amortisation);
  const list: Bauteil[] = [];
  for (let i = 0; i < inp.elementCount; i++) {
    const col = (sp: string) => spValue(e, sp, i);
    // grösster Wert mehrerer Spalten (Qto steht je nach Klasse in einer anderen); 0 -> null
    const maxNum = (sps: string[]): number | null => {
      const m = Math.max(0, ...sps.map((sp) => num(col(sp)) || 0));
      return m === 0 ? null : m;
    };
    const klasse = str(col("Sp_Klasse"));

    // Volumen: die gewählte Quelle (Revit oder Qto), sonst die andere als Ersatz
    const r = num(col("Sp_VolRevit"));
    const qNet = maxNum(["Sp_QNetBeam", "Sp_QNetColumn", "Sp_QNetFooting", "Sp_QNetMember",
      "Sp_QNetSlab", "Sp_QNetWall"]);
    const qGross = maxNum(["Sp_QGrossBeam", "Sp_QGrossColumn", "Sp_QGrossFooting",
      "Sp_QGrossMember", "Sp_QGrossSlab", "Sp_QGrossWall"]);
    const useGross = brutto && qGross !== null;
    const q = useGross ? qGross : qNet;
    const qLabel = useGross ? "Qto brutto" : "Qto netto";
    let volumen: number | null;
    let quelle: string;
    if (qto) {
      volumen = q !== null ? q : r;
      quelle = qNet !== null ? qLabel : r !== null ? "Revit" : "fehlt";
    } else {
      volumen = r !== null ? r : q;
      quelle = r !== null ? "Revit" : qNet !== null ? qLabel : "fehlt";
    }
    const ersatz = quelle !== "fehlt"
      && (qto ? quelle === "Revit" || (brutto && quelle === "Qto netto") : quelle !== "Revit");

    // Fläche: Qto-Fläche nach Klasse (bei Volumenbasis brutto die Bruttofläche) oder Revit
    const art = same(klasse, "IfcSlab") ? "Slab" : same(klasse, "IfcWall") ? "Wall"
      : same(klasse, "IfcCovering") ? "Cov" : "";
    const flaecheAus = (sp: string) => (art !== "" && e[sp] ? num(col(sp)) || 0 : 0);
    const nRev = num(col("Sp_FlRevit")) || 0;
    const nQto = brutto && art !== "" && e["Sp_FlGross" + art]
      ? flaecheAus("Sp_FlGross" + art) : flaecheAus("Sp_FlNet" + art);
    const flaeche = qto && nQto > 0 ? nQto : nRev > 0 ? nRev : nQto > 0 ? nQto : null;

    const haus = str(col("Sp_Haus"));
    const ebkpNr = str(col("Sp_eBKP_Nr"));
    const typ = str(col("Sp_TypName"));
    list.push({
      id: str(col("Sp_ID")), klasse, name: str(col("Sp_Name")), geschoss: str(col("Sp_Geschoss")),
      haus: haus === "" ? "nicht zugeordnet" : haus,
      ebkpNr: ebkpNr === "" ? "nicht zugeordnet" : ebkpNr,
      ebkpBez: ebkpNr === "" ? "nicht zugeordnet" : str(col("Sp_eBKP_Bez")),
      typ, katalogTyp: typ !== "" ? typ : "ohne Typ: " + klasse,
      volumen, quelleVolumen: quelle, ersatz, volRevit: r, qNet, qGross,
      abwRevitQto: r !== null && qNet !== null ? r / qNet - 1 : null,
      flaeche, flaecheQto: nQto > 0 ? nQto : null,
      dicke: maxNum(["Sp_WandBreite", "Sp_DickeDefault", "Sp_Dicke"]),
      bewehrung: num(col("Sp_Bewehrung")),
      lebensdauerModell: col("Sp_Lebensdauer"),
      lebensdauerC: anhangC(ebkpNr === "" ? "nicht zugeordnet" : ebkpNr, gruppen, s.amortVariante),
    });
  }
  return list;
}

/** Eine Gruppe aus SIA 2032 Anhang C. */
interface AnhangC {
  gruppe: string;        // eBKP-H-Gruppe, z.B. "C02.01"
  jahre: number | null;  // Amortisationszeit
}

function readAnhangC(t: Table): AnhangC[] {
  return t.rows.map((r) => ({
    gruppe: str(val(t, r, "eBKP-H Gruppe")), jahre: num(val(t, r, "Amortisationszeit (a)")),
  }));
}

/**
 * Lebensdauer nach SIA 2032 Anhang C für eine eBKP-H-Nummer, z.B. "C02.01.01".
 * Es gelten die Gruppen, die die Nummer genau treffen oder einschliessen ("C02" schliesst
 * "C02.01.01" ein), davon die längsten (genauesten). Trifft keine, gelten die Gruppen unter der
 * Nummer (Nummer "C02" -> Gruppen "C02.01", "C02.02" ...). Bei mehreren Gruppen entscheidet die
 * Annahme: kürzeste, längste oder Mittelwert.
 */
function anhangC(code: string, gruppen: AnhangC[], variante: string): number | null {
  const c = code.toLowerCase();
  const treffer = gruppen.filter((x) => x.gruppe !== ""
    && (c === x.gruppe.toLowerCase() || c.startsWith(x.gruppe.toLowerCase() + ".")));
  let sel: AnhangC[];
  if (treffer.length > 0) {
    const laengste = Math.max(...treffer.map((x) => x.gruppe.length));
    sel = treffer.filter((x) => x.gruppe.length === laengste);
  } else {
    sel = gruppen.filter((x) => x.gruppe.toLowerCase().startsWith(c)
      && code.length >= 3 && c !== "nicht zugeordnet");
  }
  const jahre = sel.map((x) => x.jahre).filter((y): y is number => y !== null);
  if (jahre.length === 0) return null;
  if (same(variante, "kürzeste")) return Math.min(...jahre);
  if (same(variante, "längste")) return Math.max(...jahre);
  return jahre.reduce((a, b) => a + b, 0) / jahre.length;
}

// -----------------------------------------------------------------------------
// 5.4 Schichten und Profile (Rohtabelle Bauteil_Material)
// -----------------------------------------------------------------------------

/** Eine Schicht, ein Profil oder das Material eines Bauteils. */
interface Part {
  elementId: string;
  el: Bauteil | undefined;  // das Bauteil (fehlt, wenn die Element-ID nicht in Elemente steht)
  nr: Cell;                 // Position im Schichtaufbau bzw. Profilset
  def: string;              // Materialdefinition-Klasse, z.B. IfcMaterialLayerSet
  komponente: string;       // "Schicht", "Profil" oder "Material"
  key: string;              // Katalog-Schlüssel "Bauteiltyp | Nr"
  dicke: number | null;     // Schichtdicke laut Modell (nur Schichten)
  profil: number | null;    // Profilfläche XDim × YDim (nur Profile)
  matName: string;          // Material laut Modell
}

/** Summen über alle Teile eines Bauteils (für die Anteile am Bauteilvolumen). */
interface Aufbau {
  teile: number;        // Zahl der Teile
  summeDicke: number;   // Summe der Schichtdicken
  summeProfil: number;  // Summe der Profilflächen
  mitProfil: number;    // Teile mit Profilfläche
}

function buildParts(inp: Input, elById: { [id: string]: Bauteil }): Part[] {
  // Materialname je Material-ID des Modells
  const matName: { [id: string]: string } = {};
  for (let i = 0; i < inp.materialCount; i++) {
    const id = str(spValue(inp.materialien, "Sp_M_ID", i));
    matName[id] = str(spValue(inp.materialien, "Sp_M_Name", i)).trim() || id;
  }
  // Profilfläche XDim × YDim je Profile-ID
  const pt = inp.profiles;
  const profilFlaeche: { [id: string]: number | null } = {};
  for (const r of pt.rows) {
    const x = num(val(pt, r, "ProfileDef.XDim [m]"));
    const y = num(val(pt, r, "ProfileDef.YDim [m]"));
    profilFlaeche[str(val(pt, r, "Profile-ID"))] = x !== null && y !== null ? x * y : null;
  }

  const bm = inp.bauteilMaterial;
  return bm.rows.map((r) => {
    const elementId = str(val(bm, r, "Element-ID"));
    const el = elById[elementId];
    const def = str(val(bm, r, "Materialdefinition-Klasse"));
    const schicht = same(def, "IfcMaterialLayerSet");
    const profil = same(def, "IfcMaterialProfileSet");
    const nr = val(bm, r, "Nr");
    return {
      elementId, el, nr, def,
      komponente: schicht ? "Schicht" : profil ? "Profil" : "Material",
      key: (el ? el.katalogTyp : "") + " | " + str(nr),
      dicke: schicht ? num(val(bm, r, "LayerThickness [m]")) || 0 : null,
      profil: profil ? profilFlaeche[str(val(bm, r, "Profile-ID"))] || null : null,
      matName: matName[str(val(bm, r, "Material-ID"))] || "",
    };
  });
}

function buildAufbau(parts: Part[]): { [elementId: string]: Aufbau } {
  const aufbau: { [elementId: string]: Aufbau } = {};
  for (const p of parts) {
    if (!aufbau[p.elementId]) {
      aufbau[p.elementId] = { teile: 0, summeDicke: 0, summeProfil: 0, mitProfil: 0 };
    }
    const a = aufbau[p.elementId];
    a.teile++;
    a.summeDicke += p.dicke || 0;
    if (p.profil !== null && p.profil > 0) {
      a.summeProfil += p.profil;
      a.mitProfil++;
    }
  }
  return aufbau;
}

// -----------------------------------------------------------------------------
// 5.5 Bauteilkatalog
// -----------------------------------------------------------------------------

// Spalten einer bisherigen Katalogzeile, die erhalten bleiben: Beschreibung und Eingaben
const KATALOG_BEHALTEN = [
  "eBKP-H Nr", "eBKP-H Bezeichnung", "Bauteiltyp", "Nr", "Komponente", "Material Modell",
  "Material (Wahl)", "Schichtdicke Eingabe (m)", "Lebensdauer Eingabe (a)",
];

/** Bisheriger Bauteilkatalog: je Schlüssel die Spalten KATALOG_BEHALTEN. */
function readOldKatalog(t: Table | null): { [key: string]: Row } {
  const old: { [key: string]: Row } = {};
  if (!t) return old;
  for (const r of t.rows) {
    const key = str(val(t, r, "Schlüssel"));
    if (key === "") continue;
    const row: Row = {};
    for (const c of KATALOG_BEHALTEN) row[c] = val(t, r, c);
    old[key] = row;
  }
  return old;
}

/**
 * Bauteilkatalog: eine Zeile je Bauteiltyp × Position im Aufbau (Schlüssel "Typ | Nr"), mit den
 * Modellwerten des ersten Bauteils dieses Typs und den bisherigen Eingaben.
 */
function buildKatalog(parts: Part[], old: { [key: string]: Row }): { [key: string]: Row } {
  const katalog: { [key: string]: Row } = {};
  for (const p of parts) {
    if (katalog[p.key]) continue;
    const el = p.el;
    const eingabe = (col: string): Cell => (old[p.key] ? old[p.key][col] : "");
    katalog[p.key] = {
      "Schlüssel": p.key, "eBKP-H Nr": el ? el.ebkpNr : "",
      "eBKP-H Bezeichnung": el ? el.ebkpBez : "", "Bauteiltyp": el ? el.katalogTyp : "",
      "Nr": p.nr, "Komponente": p.komponente, "Im Modell": "Ja",
      "Material Modell": p.matName, "Material (Wahl)": eingabe("Material (Wahl)"),
      "Schichtdicke Modell (m)": p.dicke === null ? "" : p.dicke,
      "Schichtdicke Eingabe (m)": eingabe("Schichtdicke Eingabe (m)"),
      "Lebensdauer Anhang C (a)": el && el.lebensdauerC !== null ? el.lebensdauerC : "",
      "Lebensdauer Eingabe (a)": eingabe("Lebensdauer Eingabe (a)"),
    };
  }
  return katalog;
}

// -----------------------------------------------------------------------------
// 5.6 Masterliste
// -----------------------------------------------------------------------------

/** Menge eines Teils. */
interface Menge {
  dicke: number | null;    // verwendete Schichtdicke (Eingabe im Katalog oder Modell)
  flaeche: number | null;  // Schichtfläche
  methode: string;         // wie der Anteil am Bauteilvolumen bestimmt wurde
  anteil: number;          // Anteil am Bauteilvolumen
  volumen: number | null;  // Volumen des Materials
}

/**
 * Masterliste: je Teil (Schicht, Profil, Material) eine Hauptzeile, dazu bei bewehrbaren
 * Schichten eine Zeile Bewehrung und bei Schichten mit Holzständern eine Zeile Holzständer.
 * Wirkung = Masse × Faktor (bei Faktoren je m2: Schichtfläche × Faktor).
 */
function buildMasterliste(
  s: Settings, parts: Part[], aufbau: { [elementId: string]: Aufbau }, materials: Material[],
  elNr: { [id: string]: number }, katalog: { [key: string]: Row },
): Row[] {
  const byName: { [nameLower: string]: Material } = {};
  for (const m of materials) byName[m.name.toLowerCase()] = m;
  // Armierungsstahl und Holz der Holzständer laut Annahmen: das Material des Modells mit dieser
  // KBOB-Bezeichnung, sonst das Material mit diesem Namen (von buildMaterials ergänzt)
  const ausAnnahmen = (kbobName: string) => (kbobName === "" ? undefined
    : materials.find((m) => m.imModell && same(m.kbobNameModell, kbobName))
      || byName[kbobName.toLowerCase()]);
  const rebar = ausAnnahmen(s.bewStahl);
  const holz = ausAnnahmen(s.holzMaterial);
  const bewehrungAktiv = same(s.bewAktiv, "Ja");

  const rows: Row[] = [];
  for (const p of parts) {
    const el = p.el;
    const k = katalog[p.key];
    const hints: string[] = [];

    // a) Material: eine Wahl im Bauteilkatalog ersetzt das Material des Modells
    let mat: Material | undefined = byName[p.matName.toLowerCase()];
    let quelleMat = "Modell";
    const wahl = str(k["Material (Wahl)"]);
    if (wahl !== "") {
      if (byName[wahl.toLowerCase()]) {
        mat = byName[wahl.toLowerCase()];
        quelleMat = "Katalog";
      } else hints.push("Katalog-Material nicht in Materialliste");
    }

    // b) Menge: Schichtfläche, Dicke, Anteil am Bauteilvolumen, Volumen
    const m = mengeDesTeils(p, aufbau[p.elementId], num(k["Schichtdicke Eingabe (m)"]));

    // c) Lebensdauer: Eingabe im Katalog > Modell > Anhang C (wenn in den Annahmen gewählt)
    const ld = lebensdauer(num(k["Lebensdauer Eingabe (a)"]), el, s);
    const ldJahre = num(ld.wert);

    // d) Anteil der Holzständer an dieser Schicht (Annahmen)
    const mitHolz = !!mat && mat.holzstaender && !!el
      && (s.holzBauteil === "" || contains(el.typ, s.holzBauteil));
    const h = mitHolz ? s.holzAnteil : 0;

    // Eine Zeile der Masterliste. Hauptzeile: Komponente des Teils (Schicht, Profil, Material).
    const zeile = (komponente: string, material: Material | undefined, volumen: number | null,
      masse: number | null, dichte: Cell, flaeche: number | null, hinweis: string): Row => {
      const haupt = komponente === p.komponente;
      // Wirkung = Basis × Faktor; Basis = Masse, bei Faktoren je m2 die Schichtfläche
      const basis = material && material.faktorJe === "m2" ? flaeche : masse;
      const wirkung = (faktor: number | null): Cell => (basis === null || !material ? ""
        : basis * (faktor === null ? 0 : faktor));
      const thg = wirkung(material ? material.thg : null);
      return {
        "Element-ID": p.elementId, "Bauteil-Nr": elNr[p.elementId] || "",
        "Klasse": el ? el.klasse : "", "Name": el ? el.name : "", "Geschoss": el ? el.geschoss : "",
        "Haus": el ? el.haus : "", "eBKP-H Nr": el ? el.ebkpNr : "",
        "eBKP-H Bezeichnung": el ? el.ebkpBez : "", "Bauteiltyp": el ? el.katalogTyp : "",
        "Katalog-Schlüssel": p.key, "Nr": p.nr, "Komponente": komponente,
        "Material Modell": haupt ? p.matName : "",
        "Material": material ? material.name : p.matName,
        "Material-Nr": material ? material.nr : "",
        "Quelle Material": haupt ? quelleMat : "Annahmen",
        "Bewehrbar": haupt && material && material.bewehrbar ? "Ja" : "Nein",
        "Materialdefinition": p.def,
        "Schichtdicke Modell (m)": haupt && p.dicke !== null ? p.dicke : "",
        "Schichtdicke (m)": haupt && m.dicke !== null ? m.dicke : "",
        "Anteilsmethode": haupt ? m.methode : "", "Volumenanteil": haupt ? m.anteil : "",
        "Volumen Bauteil (m3)": el && el.volumen !== null ? el.volumen : "",
        "Quelle Volumen": el ? el.quelleVolumen : "fehlt",
        "Fläche Bauteil (m2)": el && el.flaeche !== null ? el.flaeche : "",
        "Schichtfläche (m2)": haupt && m.flaeche !== null ? m.flaeche : "",
        "Volumen Material (m3)": volumen === null ? "" : volumen,
        "Mengenbezug": material ? material.mengenbezug : "",
        "Dichte (kg/m3)": dichte,
        "Flächengewicht (kg/m2)": material && material.mengenbezug === "Fläche"
          && material.flaechengewicht !== null ? material.flaechengewicht : "",
        "Masse (kg)": masse === null ? "" : masse,
        "Faktoren je": material ? material.faktorJe : "",
        "THG-Faktor (kg CO2e/kg)": material && material.thg !== null ? material.thg : "",
        "UBP-Faktor (UBP/kg)": material && material.ubp !== null ? material.ubp : "",
        "PEnr-Faktor (kWh/kg)": material && material.pe !== null ? material.pe : "",
        "C biogen-Faktor (kg C/kg)": material ? material.c : "",
        "THG (kg CO2e)": thg,
        "UBP": wirkung(material ? material.ubp : null),
        "PEnr (kWh)": wirkung(material ? material.pe : null),
        "C biogen (kg C)": wirkung(material ? material.c : null),
        "Lebensdauer (a)": ld.wert, "Quelle Lebensdauer": ld.quelle,
        "THG pro Jahr (kg CO2e/a)": ldJahre !== null && ldJahre > 0 && typeof thg === "number"
          ? thg / ldJahre : "",
        "Prüfhinweis": hinweis,
      };
    };

    // e) Hauptzeile. Masse = Volumen × Rohdichte; bei Flächenmaterial (z.B. Abdichtungsbahn)
    //    Schichtfläche × Flächengewicht, die Dicke spielt dann keine Rolle.
    const flaechenMaterial = !!mat && mat.mengenbezug === "Fläche";
    const dichte = mat && mat.bilanzrelevant && !flaechenMaterial && mat.dichte !== null
      && mat.dichte > 0 ? mat.dichte : null;
    const fg = mat && mat.bilanzrelevant && flaechenMaterial && mat.flaechengewicht !== null
      ? mat.flaechengewicht : null;
    const volHaupt = m.volumen === null ? null : m.volumen * (1 - h);  // ohne Holzständer
    const masse = flaechenMaterial
      ? (m.flaeche === null || fg === null ? null : m.flaeche * fg)
      : (volHaupt === null || dichte === null ? null : volHaupt * dichte);
    if (!mat) hints.push("Material nicht in Materialliste");
    else if (["OK", "Nicht bilanzrelevant", "Faktor prüfen"].indexOf(mat.status) >= 0) {
      if (flaechenMaterial && m.flaeche === null) hints.push("Keine Fläche");
      else if (!flaechenMaterial && m.volumen === null) hints.push("Kein Volumen");
      else if (!flaechenMaterial && m.dicke === 0 && mat.status !== "Nicht bilanzrelevant") {
        hints.push("Schichtdicke 0");
      } else if (m.methode === "gleichmässig") hints.push("Anteil geschätzt (gleichmässig)");
    } else hints.push(mat.status);
    if (m.methode === "100 %" && aufbau[p.elementId].teile > 1) {
      hints.push("Mehrere Materialien zu je 100 %");
    }
    if (!el) hints.push("Bauteil nicht in Elemente");
    const bewehrbar = !!mat && mat.bewehrbar && bewehrungAktiv;
    if (bewehrbar && el && el.bewehrung === null) hints.push("Bewehrungsgehalt fehlt");
    rows.push(zeile(p.komponente, mat, volHaupt, masse, dichte === null ? "" : dichte, m.flaeche,
      hints.length ? hints.join("; ") : "OK"));

    // f) Bewehrung: Bewehrungsgehalt (kg/m3) × Volumen der Schicht, mit dem Armierungsstahl
    if (bewehrbar && m.volumen !== null && el && el.bewehrung !== null && el.bewehrung > 0) {
      rows.push(zeile("Bewehrung", rebar, null, el.bewehrung * m.volumen, "", null,
        rebar && rebar.thg !== null ? "OK" : "Armierungsstahl ohne Kennwerte"));
    }

    // g) Holzständer: der Anteil h der Schicht als Holz
    if (h > 0 && m.volumen !== null) {
      const volHolz = m.volumen * h;
      const dHolz = holz && holz.dichte !== null ? holz.dichte : null;
      rows.push(zeile("Holzständer", holz, volHolz, dHolz === null ? null : volHolz * dHolz,
        dHolz === null ? "" : dHolz, null, dHolz === null ? "Holz ohne Dichte" : "OK"));
    }
  }
  rows.forEach((r, i) => {
    r["Zeile"] = i + 1;
  });
  return rows;
}

/**
 * Menge eines Teils.
 * Schicht: Schichtfläche = Bauteilvolumen ÷ Summe der Schichtdicken (Öffnungen sind im Volumen
 * abgezogen), ohne Volumen die Bauteilfläche. Volumen = Schichtfläche × Dicke; Dicke = Eingabe im
 * Katalog, sonst Modell. Ohne Eingabe ist das Bauteilvolumen × Dicke ÷ Summe der Dicken.
 * Profil: Anteil nach Profilfläche, ohne Profilflächen gleichmässig. Sonst 100 %.
 */
function mengeDesTeils(p: Part, a: Aufbau, dickeEingabe: number | null): Menge {
  const el = p.el;
  const volBauteil = el ? el.volumen : null;
  if (p.dicke !== null) {
    const dicke = dickeEingabe !== null ? dickeEingabe : p.dicke;
    const flaeche = volBauteil !== null && a.summeDicke > 0 ? volBauteil / a.summeDicke
      : el && el.flaeche !== null ? el.flaeche : null;
    return {
      dicke, flaeche,
      methode: (dickeEingabe !== null ? "Schichtdicke (Katalog)" : "Schichtdicke")
        + (volBauteil === null && flaeche !== null ? ", Bauteilfläche" : ""),
      anteil: volBauteil !== null && volBauteil > 0 && flaeche !== null
        ? flaeche * dicke / volBauteil : a.summeDicke > 0 ? dicke / a.summeDicke : 0,
      volumen: flaeche === null ? null : flaeche * dicke,
    };
  }
  let methode = "100 %";
  let anteil = 1;
  if (same(p.def, "IfcMaterialProfileSet") && a.teile > 1) {
    if (a.mitProfil === a.teile && a.summeProfil > 0) {
      methode = "Profilfläche";
      anteil = (p.profil || 0) / a.summeProfil;
    } else {
      methode = "gleichmässig";
      anteil = 1 / a.teile;
    }
  }
  return {
    dicke: null,
    flaeche: el && el.flaeche !== null && a.teile === 1 ? el.flaeche : null,  // nur ein Material
    methode, anteil,
    volumen: volBauteil === null ? null : volBauteil * anteil,
  };
}

/** Lebensdauer eines Teils: Eingabe im Katalog > Modell > Anhang C (wenn gewählt). */
function lebensdauer(eingabe: number | null, el: Bauteil | undefined, s: Settings) {
  if (eingabe !== null) return { wert: eingabe as Cell, quelle: "Katalog" };
  if (el && str(el.lebensdauerModell) !== "") {
    return { wert: el.lebensdauerModell, quelle: "Modell" };
  }
  if (el && anhangCGewaehlt(s) && el.lebensdauerC !== null) {
    return { wert: el.lebensdauerC as Cell, quelle: "Anhang C" };
  }
  return { wert: "" as Cell, quelle: "fehlt" };
}

/** Sollen fehlende Lebensdauern aus SIA 2032 Anhang C ergänzt werden? (Annahmen) */
function anhangCGewaehlt(s: Settings): boolean {
  return same(s.lebensdauerQuelle, "Anhang C (eBKP-H)");
}

/** Hauptzeile eines Teils? (nicht Bewehrung oder Holzständer) */
function isHauptzeile(r: Row): boolean {
  return r["Komponente"] !== "Bewehrung" && r["Komponente"] !== "Holzständer";
}

// -----------------------------------------------------------------------------
// 5.7 Summen aus der Masterliste
// -----------------------------------------------------------------------------

/**
 * Bauteilkatalog mit den Summen seiner Teile aus der Masterliste, sortiert nach eBKP-H, Typ und
 * Nr. Dazu bisherige Zeilen mit Eingaben, die es im Modell nicht mehr gibt ("Im Modell = Nein").
 */
function katalogRows(
  katalog: { [key: string]: Row }, old: { [key: string]: Row }, master: Row[],
  elById: { [id: string]: Bauteil }, s: Settings,
): Row[] {
  // Summen je Schlüssel über die Hauptzeilen
  interface Summe {
    bauteile: { [id: string]: boolean };
    volumen: number;
    lebensdauer: Cell[];  // Lebensdauer laut Modell der Bauteile
    material: Cell;       // verwendetes Material (der letzten Zeile)
    dicke: Cell;          // verwendete Schichtdicke (der letzten Zeile)
  }
  const sum: { [key: string]: Summe } = {};
  for (const r of master) {
    if (!isHauptzeile(r)) continue;
    const key = str(r["Katalog-Schlüssel"]);
    if (!sum[key]) {
      sum[key] = { bauteile: {}, volumen: 0, lebensdauer: [], material: "", dicke: "" };
    }
    const x = sum[key];
    const id = str(r["Element-ID"]);
    x.bauteile[id] = true;
    x.volumen += num(r["Volumen Material (m3)"]) || 0;
    if (elById[id]) x.lebensdauer.push(elById[id].lebensdauerModell);
    x.material = r["Material"];
    x.dicke = r["Schichtdicke (m)"];
  }

  const keys = Object.keys(katalog).sort((a, b) => {
    const ka = katalog[a], kb = katalog[b];
    return str(ka["eBKP-H Nr"]).localeCompare(str(kb["eBKP-H Nr"]))
      || str(ka["Bauteiltyp"]).localeCompare(str(kb["Bauteiltyp"]))
      || (num(ka["Nr"]) || 0) - (num(kb["Nr"]) || 0);
  });
  const rows = keys.map((key) => {
    const k = katalog[key];
    const x = sum[key];
    // Lebensdauer laut Modell: eine für alle Bauteile oder "uneinheitlich"
    const verschieden = unique(x.lebensdauer.map((v) => str(v))).length;
    const ldModell: Cell = verschieden === 1 ? x.lebensdauer[0]
      : verschieden > 1 ? "uneinheitlich" : "";
    // verwendete Lebensdauer wie in der Masterliste: Eingabe > Modell > Anhang C
    const ldEingabe = num(k["Lebensdauer Eingabe (a)"]);
    const ld: Cell = ldEingabe !== null ? ldEingabe
      : ldModell === "uneinheitlich" ? "je Bauteil"
      : str(ldModell) !== "" ? ldModell
      : anhangCGewaehlt(s) ? k["Lebensdauer Anhang C (a)"] : "";
    return merge(k, {
      "Anzahl Bauteile": Object.keys(x.bauteile).length, "Material": x.material,
      "Schichtdicke (m)": x.dicke, "Lebensdauer Modell (a)": ldModell, "Lebensdauer (a)": ld,
      "Volumen Material (m3)": x.volumen,
    });
  });

  // Bisherige Zeilen mit Eingaben, deren Bauteiltyp × Nr es im Modell nicht mehr gibt
  for (const key of Object.keys(old)) {
    const o = old[key];
    const hatEingabe = ["Material (Wahl)", "Schichtdicke Eingabe (m)", "Lebensdauer Eingabe (a)"]
      .some((c) => str(o[c]) !== "");
    if (!katalog[key] && hatEingabe) rows.push(merge(o, { "Schlüssel": key, "Im Modell": "Nein" }));
  }
  return rows;
}

/** Bauteile: Grössen, Prüfhinweise und Summen der Masterliste je Bauteil. */
function bauteileRows(
  elements: Bauteil[], elNr: { [id: string]: number }, aufbau: { [elementId: string]: Aufbau },
  master: Row[], s: Settings,
): Row[] {
  // Summen je Bauteil
  interface Summe {
    anteil: number; bewehrbar: number; hinweise: number;  // über die Hauptzeilen
    masse: number; thg: number; ubp: number; pe: number; c: number; thgJahr: number;
  }
  const leer = (): Summe => ({
    anteil: 0, bewehrbar: 0, hinweise: 0, masse: 0, thg: 0, ubp: 0, pe: 0, c: 0, thgJahr: 0,
  });
  const sum: { [id: string]: Summe } = {};
  for (const r of master) {
    const id = str(r["Element-ID"]);
    if (!sum[id]) sum[id] = leer();
    const x = sum[id];
    if (isHauptzeile(r)) {
      x.anteil += num(r["Volumenanteil"]) || 0;
      if (r["Bewehrbar"] === "Ja") x.bewehrbar++;
      if (r["Prüfhinweis"] !== "OK") x.hinweise++;
    }
    x.masse += num(r["Masse (kg)"]) || 0;
    x.thg += num(r["THG (kg CO2e)"]) || 0;
    x.ubp += num(r["UBP"]) || 0;
    x.pe += num(r["PEnr (kWh)"]) || 0;
    x.c += num(r["C biogen (kg C)"]) || 0;
    x.thgJahr += num(r["THG pro Jahr (kg CO2e/a)"]) || 0;
  }

  const pct = (x: number) => (x * 100).toFixed(1) + "%";
  const o = (x: number | null): Cell => (x === null ? "" : x);
  return elements.map((el) => {
    const a = aufbau[el.id] || { teile: 0, summeDicke: 0, summeProfil: 0, mitProfil: 0 };
    const x = sum[el.id] || leer();
    // Vergleiche: Summe der Schichtdicken mit der Bauteildicke, Volumen ÷ Dicke mit der Qto-Fläche
    const summeDicke = a.summeDicke > 0 ? a.summeDicke : null;
    const abwDicke = el.dicke !== null && summeDicke !== null ? summeDicke - el.dicke : null;
    const dk = el.dicke !== null ? el.dicke : summeDicke !== null ? summeDicke : 0;
    const flVD = el.flaecheQto !== null && dk > 0 && el.volumen !== null && el.volumen > 0
      ? el.volumen / dk : null;
    const abwFl = el.flaecheQto !== null && flVD !== null ? flVD / el.flaecheQto - 1 : null;
    // Prüfhinweise
    const h: string[] = [];
    if (el.quelleVolumen === "fehlt") h.push("Kein Volumen");
    if (el.ersatz) h.push("Ersatzquelle Volumen: " + el.quelleVolumen);
    if (el.abwRevitQto !== null && Math.abs(el.abwRevitQto) > s.tolVol) {
      h.push("Volumenabweichung Revit/Qto " + pct(el.abwRevitQto));
    }
    if (abwDicke !== null && Math.abs(abwDicke) > s.tolDicke) {
      h.push("Schichtdicken weichen ab (" + (abwDicke * 1000).toFixed(0) + " mm)");
    }
    if (abwFl !== null && Math.abs(abwFl) > s.tolFlaeche) {
      h.push("Fläche Qto weicht von Volumen/Dicke ab " + pct(abwFl));
    }
    if (a.teile === 0) h.push("Keine Materialzuordnung");
    else if (Math.abs(x.anteil - 1) > 0.001) h.push("Volumenanteile ungleich 100%");
    if (el.haus === "nicht zugeordnet") h.push("Haus nicht zugeordnet");
    if (el.ebkpNr === "nicht zugeordnet") h.push("eBKP-H nicht zugeordnet");
    if (x.bewehrbar > 0 && el.bewehrung === null && same(s.bewAktiv, "Ja")) {
      h.push("Bewehrungsgehalt fehlt");
    }
    if (x.hinweise > 0) h.push("Material: siehe Masterliste");
    return {
      "Element-ID": el.id, "Klasse": el.klasse, "Name": el.name, "Geschoss": el.geschoss,
      "Haus": el.haus, "eBKP-H Nr": el.ebkpNr, "eBKP-H Bezeichnung": el.ebkpBez,
      "Prüfhinweis": h.length ? h.join("; ") : "OK", "Bauteil-Nr": elNr[el.id] || "",
      "Bauteiltyp": el.typ, "Volumen Revit (m3)": o(el.volRevit), "Volumen Qto (m3)": o(el.qNet),
      "Volumen Qto brutto (m3)": o(el.qGross), "Volumen verwendet (m3)": o(el.volumen),
      "Quelle Volumen": el.quelleVolumen, "Ersatzquelle verwendet": el.ersatz ? "Ja" : "Nein",
      "Abweichung Revit zu Qto": o(el.abwRevitQto), "Fläche (m2)": o(el.flaeche),
      "Fläche Qto (m2)": o(el.flaecheQto), "Fläche Volumen/Dicke (m2)": o(flVD),
      "Abweichung Fläche": o(abwFl), "Bauteildicke Modell (m)": o(el.dicke),
      "Summe Schichtdicke (m)": o(summeDicke), "Abweichung Dicke (m)": o(abwDicke),
      "Bewehrungsgehalt (kg/m3)": o(el.bewehrung), "Lebensdauer Modell (a)": el.lebensdauerModell,
      "Lebensdauer Anhang C (a)": o(el.lebensdauerC), "Anzahl Materialzeilen": a.teile,
      "Summe Volumenanteile": x.anteil, "Bewehrbare Zeilen": x.bewehrbar, "Masse (kg)": x.masse,
      "THG (kg CO2e)": x.thg, "UBP": x.ubp, "PEnr (kWh)": x.pe, "C biogen (kg C)": x.c,
      "THG pro Jahr (kg CO2e/a)": x.thgJahr,
    };
  });
}

/** Materialliste mit der Zahl der Zeilen und dem Volumen je Material in der Masterliste. */
function materiallisteRows(materials: Material[], master: Row[]): Row[] {
  const zeilen: { [nr: string]: number } = {};
  const volumen: { [nr: string]: number } = {};
  for (const r of master) {
    const nr = str(r["Material-Nr"]);
    if (nr === "") continue;
    zeilen[nr] = (zeilen[nr] || 0) + 1;
    volumen[nr] = (volumen[nr] || 0) + (num(r["Volumen Material (m3)"]) || 0);
  }
  const o = (x: number | null): Cell => (x === null ? "" : x);
  return materials.map((mat) => merge(mat.inputs, {
    "Material-Nr": mat.nr, "Material": mat.name, "Herkunft": mat.herkunft,
    "Im Modell": mat.imModell ? "Ja" : "Nein", "Materialklasse": mat.klasse,
    "Anzahl Bauteile": mat.anzahl, "KBOB-ID Modell": mat.kbobIdModell,
    "KBOB-Bezeichnung Modell": mat.kbobNameModell, "KBOB-ID": mat.kbobId,
    "KBOB-Bezeichnung": mat.kbobName, "Mengenbezug Modell": mat.mengenbezugModell,
    "Mengenbezug": mat.mengenbezug, "Faktoren je": mat.faktorJe,
    "Dichte Modell (kg/m3)": o(mat.modell.dichte), "Dichte (kg/m3)": o(mat.dichte),
    "Flächengewicht (kg/m2)": o(mat.flaechengewicht),
    "THG Modell (kg CO2e/kg)": o(mat.modell.thg), "THG (kg CO2e/kg)": o(mat.thg),
    "PEnr Modell (kWh/kg)": o(mat.modell.pe), "PEnr (kWh/kg)": o(mat.pe),
    "UBP Modell (UBP/kg)": o(mat.modell.ubp), "UBP (UBP/kg)": o(mat.ubp),
    "C biogen (kg C/kg)": mat.c, "Quelle Kennwerte": mat.quelle,
    "Bilanzrelevant": mat.bilanzrelevant ? "Ja" : "Nein",
    "Bewehrbar": mat.bewehrbar ? "Ja" : "Nein", "Holzständer": mat.holzstaender ? "Ja" : "Nein",
    "Status": mat.status, "Zeilen in Masterliste": zeilen[mat.nr] || 0,
    "Volumen in Masterliste (m3)": volumen[mat.nr] || 0,
  }));
}

// =============================================================================
// 6 Schreiben
// =============================================================================

/**
 * Ergebnis in eine Tabelle der Mappe schreiben. Die Tabelle bleibt bestehen (Formeln zeigen auf
 * sie), nur die Zahl ihrer Zeilen wird angepasst. Ihre Spalten müssen genau denen des Scripts
 * entsprechen. Gibt den Datenbereich der Tabelle zurück (für die Dropdowns).
 */
function writeTable(workbook: ExcelScript.Workbook, name: string, data: Table): ExcelScript.Range {
  const neu = "Bitte die Mappe neu aus der aktuellen Vorlage anlegen.";
  const table = workbook.getTable(name);
  if (!table) throw new Error(`Tabelle ${name} fehlt. ${neu}`);
  const headers = table.getHeaderRowRange().getValues()[0].map((v) => str(v));
  if (headers.join("|") !== data.headers.join("|")) {
    throw new Error(`Tabelle ${name}: Die Spalten weichen vom Script ab. ${neu}`);
  }
  const nCols = data.headers.length;

  // 1. Zahl der Zeilen anpassen (eine Tabelle hat mindestens eine Zeile)
  const nRows = Math.max(1, data.rows.length);
  const have = table.getRowCount();
  if (have > nRows) table.deleteRowsAt(nRows, have - nRows);
  const leereZeile: Cell[] = data.headers.map(() => "");
  for (let n = have; n < nRows; n += ZEILEN_JE_BLOCK) {
    const leer: Cell[][] = [];
    for (let i = 0; i < Math.min(ZEILEN_JE_BLOCK, nRows - n); i++) leer.push(leereZeile);
    table.addRows(-1, leer);
  }

  // 2. Spalten formatieren. Spalten nur mit Text als Text, sonst macht Excel z.B. aus "06.012"
  //    die Zahl 6.012 (Eingabespalten nicht, dort darf man Zahlen eintragen). Farbe nach Art.
  const body = table.getRangeBetweenHeaderAndTotal();
  data.headers.forEach((h, i) => {
    const column = body.getColumn(i);
    const textOnly = !isInput(h) && data.rows.every((r) => typeof r[i] !== "number");
    column.setNumberFormat(textOnly ? "@" : "General");
    const color = columnColor(h);
    if (color === "") column.getFormat().getFill().clear();
    else column.getFormat().getFill().setColor(color);
  });

  // 3. Werte schreiben, in Blöcken von ZEILEN_JE_BLOCK Zeilen
  if (data.rows.length === 0) body.clear(ExcelScript.ClearApplyTo.contents);
  const sheet = table.getWorksheet();
  const r0 = body.getRowIndex();
  const c0 = body.getColumnIndex();
  for (let i = 0; i < data.rows.length; i += ZEILEN_JE_BLOCK) {
    const block = data.rows.slice(i, i + ZEILEN_JE_BLOCK);
    sheet.getRangeByIndexes(r0 + i, c0, block.length, nCols).setValues(block);
  }
  return body;
}

/**
 * Dropdowns der Eingabespalten: KBOB-Kategorie und -Material in der Materialliste (Listen auf
 * dem Blatt "Listen"), Mengenbezug, und im Bauteilkatalog die Materialien der Materialliste.
 */
function writeDropdowns(workbook: ExcelScript.Workbook, materialliste: ExcelScript.Range,
  katalog: ExcelScript.Range, out: Output) {
  // 1. Hilfslisten: Spalte A die Kategorien, Spalten C:D Kategorie und Material
  const sheet = workbook.getWorksheet("Listen") || workbook.addWorksheet("Listen");
  sheet.getRange("A:D").clear(ExcelScript.ClearApplyTo.contents);
  sheet.getRange("A1:D1").setValues([["KBOB-Kategorie", "", "Kategorie", "KBOB-Material"]]);
  const nk = Math.max(1, out.kbobKategorien.length);
  const nl = Math.max(1, out.kbobListe.length);
  if (out.kbobKategorien.length) {
    sheet.getRangeByIndexes(1, 0, nk, 1).setValues(out.kbobKategorien.map((k) => [k]));
  }
  if (out.kbobListe.length) sheet.getRangeByIndexes(1, 2, nl, 2).setValues(out.kbobListe);

  // 2. Namen der Listen (neu angelegt, da sich ihre Länge ändern kann)
  const setName = (name: string, formula: string) => {
    const item = workbook.getNamedItem(name);
    if (item) item.delete();
    workbook.addNamedItem(name, formula);
  };
  setName("LCA_Liste_Kategorien", `=Listen!$A$2:$A$${nk + 1}`);
  setName("LCA_Liste_KatSpalte", `=Listen!$C$2:$C$${nl + 1}`);
  setName("LCA_Liste_Material", `=Listen!$D$2:$D$${nl + 1}`);
  setName("LCA_Materialnamen", "=T_Materialliste[Material]");

  // 3. Dropdowns (Gültigkeitsprüfung mit Liste)
  const dropdown = (range: ExcelScript.Range, source: string) => {
    const dv = range.getDataValidation();
    dv.clear();
    dv.setRule({ list: { inCellDropDown: true, source } });
    dv.setErrorAlert({
      showAlert: true, style: ExcelScript.DataValidationAlertStyle.stop, title: "Auswahl",
      message: "Bitte einen Wert aus der Liste wählen.",
    });
  };
  const ml = (col: string) => materialliste.getColumn(ML_COLS.indexOf(col));
  const kategorie = ml("KBOB-Kategorie (Wahl)");
  dropdown(kategorie, "=LCA_Liste_Kategorien");
  // KBOB-Material: nur die Materialien der Kategorie in derselben Zeile. Die Formel (OFFSET =
  // BEREICH.VERSCHIEBEN) zeigt auf den Ausschnitt der Liste in Listen!D mit dieser Kategorie.
  const zelle = kategorie.getCell(0, 0).getAddress().split("!")[1].replace(/\$/g, "");
  dropdown(ml("KBOB-Material (Wahl)"), `=OFFSET(Listen!$D$1,MATCH(${zelle},LCA_Liste_KatSpalte,0),`
    + `0,MAX(1,COUNTIF(LCA_Liste_KatSpalte,${zelle})),1)`);
  dropdown(ml("Mengenbezug (Wahl)"), "Volumen,Fläche");
  dropdown(katalog.getColumn(KB_COLS.indexOf("Material (Wahl)")), "=LCA_Materialnamen");
}

// =============================================================================
// 7 Hilfsfunktionen
// =============================================================================

/** Zahl oder null. Text gilt nicht als Zahl (wie N() in Excel). */
function num(v: Cell | undefined): number | null {
  return typeof v === "number" && isFinite(v) ? v : null;
}

/** Zahl auch aus Text ("2250.3"); für die KBOB-Liste, deren Werte teils als Text vorliegen. */
function numText(v: Cell | undefined): number | null {
  if (typeof v === "string" && v.trim() !== "") {
    const n = Number(v.trim());
    return isFinite(n) ? n : null;
  }
  return num(v);
}

/** Text ("" für keinen Wert). */
function str(v: Cell | undefined): string {
  return v === undefined || v === null ? "" : String(v);
}

/** Gleich, ohne Gross-/Kleinschreibung (wie "=" in Excel). */
function same(a: Cell | undefined, b: Cell | undefined): boolean {
  return str(a).toLowerCase() === str(b).toLowerCase();
}

/** b ist in a enthalten, ohne Gross-/Kleinschreibung (wie SUCHEN in Excel). */
function contains(a: Cell | undefined, b: string): boolean {
  return str(a).toLowerCase().indexOf(b.toLowerCase()) >= 0;
}

/** Liste ohne Wiederholungen (erstes Vorkommen bleibt). */
function unique(values: string[]): string[] {
  return values.filter((v, i) => values.indexOf(v) === i);
}

/** KBOB-ID vergleichbar machen: "1.002" und "01.002" sind gleich. */
function idKey(id: Cell | undefined): string {
  return str(id).trim().split(".")
    .map((p) => (/^\d+$/.test(p) ? String(Number(p)) : p.toLowerCase())).join(".");
}

/** Position einer Spalte (ohne Gross-/Kleinschreibung); -1, wenn sie fehlt. */
function colIndex(headers: string[], name: string): number {
  for (let i = 0; i < headers.length; i++) {
    if (same(headers[i], name)) return i;
  }
  return -1;
}

/** Wert einer Tabellenzeile in einer benannten Spalte ("" wenn die Spalte fehlt). */
function val(t: Table, row: Cell[], name: string): Cell {
  const i = colIndex(t.headers, name);
  return i < 0 ? "" : row[i];
}

/** Wert der Zeile i einer Rohtabellen-Spalte nach Sp_-Namen ("" wenn die Spalte fehlt). */
function spValue(cols: { [sp: string]: Cell[] }, sp: string, i: number): Cell {
  return cols[sp] ? cols[sp][i] : "";
}

/** Zeile als Werte in der Reihenfolge cols; fehlende Werte leer. */
function toRow(cols: string[], values: Row): Cell[] {
  return cols.map((c) => (values[c] === undefined ? "" : values[c]));
}

/** Zwei Zeilen zusammenführen; Werte aus b gehen vor. */
function merge(a: Row, b: Row): Row {
  const out: Row = {};
  for (const k of Object.keys(a)) out[k] = a[k];
  for (const k of Object.keys(b)) out[k] = b[k];
  return out;
}
