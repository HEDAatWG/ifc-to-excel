/**
 * Ökobilanz aktualisieren (Office Script für die Ökobilanz-Mappe)
 *
 * Liest die Rohdaten aus dem IFC-Import (Elemente, Bauteil_Material, Materialien, Profiles),
 * die Annahmen, die Spaltenzuordnung, die KBOB-Liste und die Eingaben in Materialliste und
 * Bauteilkatalog. Daraus entstehen vier Tabellen (Werte, keine Formeln):
 *   Materialliste    ein Material pro Zeile; gelbe Spalten = Eingaben
 *   Bauteilkatalog   ein Bauteiltyp x Schicht bzw. Profil pro Zeile; gelbe Spalten = Eingaben
 *   Bauteile         ein Bauteil pro Zeile: Volumen, Fläche, Quellen, Abweichungen, Summen
 *   Masterliste      ein Bauteil x Schicht bzw. Profil pro Zeile (dazu Bewehrung und
 *                    Holzständer als eigene Zeilen) mit Menge, Kennwerten und Wirkung
 * Die Tabellen bleiben bestehen (nur Zeilen werden angepasst), damit Formeln der Mappe
 * (QS_Prüfungen, Annahmenliste, Anleitung ...) auf sie zeigen können.
 * Eingaben bleiben beim Aktualisieren erhalten. Zeilen, die es im Modell nicht mehr gibt,
 * werden mit "Im Modell = Nein" markiert, nicht gelöscht.
 *
 * Grundsatz: Wo das Modell einen Wert hat, gilt er. Eingaben übersteuern ihn; fehlt er,
 * wird er (wo möglich) aus der KBOB-Liste ergänzt. Die Quelle steht jeweils in einer Spalte.
 * Rechenregeln: docs/Rechenregeln.md
 */

// Fehlt ein Modellwert (Dichte, THG, PEnr, UBP), wird er über die KBOB-ID des Modells aus der
// KBOB-Liste ergänzt. false = fehlende Werte bleiben leer (wie die frühere Mappe).
const MODELLWERTE_AUS_KBOB_ERGAENZEN = true;

// Materialklassen, die als Beton gelten (Revit schreibt sie in der Sprache des Programms)
const BETON_KLASSEN = ["Concrete", "Beton"];

// =============================================================================
// Datentypen
// =============================================================================

type Cell = string | number | boolean;

/** Eine Tabelle als Spaltennamen + Zeilen. */
interface Table {
  headers: string[];
  rows: Cell[][];
}

/** Einstellungen vom Blatt Annahmen (benannte Zellen LCA_...). */
interface Settings {
  mengenquelle: string;       // "Revit" oder "Qto"
  volBasis: string;           // "netto" oder "brutto"
  ohneWirkung: string;        // Materialname ohne Wirkung, z.B. "Air"
  kbobVersion: string;        // "Modell" oder z.B. "V9.0"
  lebensdauerQuelle: string;  // "Anhang C (eBKP-H)" oder anderes = keine Ergänzung
  amortVariante: string;      // "kürzeste", "längste" oder Mittelwert
  bewAktiv: string;           // "Ja" / "Nein"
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
  elemente: { [spName: string]: Cell[] };   // Spalten der Elemente nach Sp_-Namen
  elementCount: number;
  materialien: { [spName: string]: Cell[] }; // Spalten der Materialien nach Sp_M_-Namen
  materialCount: number;
  bauteilMaterial: Table;  // Element-ID, Nr, Materialdefinition-Klasse, Profile-ID, Material-ID, LayerThickness [m]
  profiles: Table;         // Profile-ID, ProfileDef.XDim [m], ProfileDef.YDim [m]
  kbob: Table;             // KBOB-Liste
  amortisation: Table;     // eBKP-H Gruppe, Amortisationszeit (a)
  materialliste: Table | null;  // bisherige Materialliste (Eingaben)
  katalog: Table | null;        // bisheriger Bauteilkatalog (Eingaben)
}

interface Output {
  materialliste: Table;
  katalog: Table;
  bauteile: Table;
  masterliste: Table;
  kbobKategorien: string[];         // für das Dropdown "KBOB-Kategorie"
  kbobListe: Cell[][];              // [Kategorie, Bezeichnung] sortiert, für das 2. Dropdown
  summary: string[];
}

// Spalten der Ausgabetabellen. Eingabespalten (gelb, FARBE_EINGABE) enden auf "(Wahl)" oder "Eingabe".
const ML_COLS = [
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
const KB_COLS = [
  "Schlüssel", "eBKP-H Nr", "eBKP-H Bezeichnung", "Bauteiltyp", "Nr", "Komponente",
  "Anzahl Bauteile", "Im Modell",
  "Material Modell", "Material (Wahl)", "Material",
  "Schichtdicke Modell (m)", "Schichtdicke Eingabe (m)", "Schichtdicke (m)",
  "Lebensdauer Modell (a)", "Lebensdauer Anhang C (a)", "Lebensdauer Eingabe (a)", "Lebensdauer (a)",
  "Volumen Material (m3)",
];
const BA_COLS = [
  "Element-ID", "Klasse", "Name", "Geschoss", "Haus", "eBKP-H Nr", "eBKP-H Bezeichnung",
  "Prüfhinweis", "Bauteil-Nr", "Bauteiltyp", "Volumen Revit (m3)", "Volumen Qto (m3)",
  "Volumen Qto brutto (m3)", "Volumen verwendet (m3)", "Quelle Volumen", "Ersatzquelle verwendet",
  "Abweichung Revit zu Qto", "Fläche (m2)", "Fläche Qto (m2)", "Fläche Volumen/Dicke (m2)",
  "Abweichung Fläche", "Bauteildicke Modell (m)", "Summe Schichtdicke (m)", "Abweichung Dicke (m)",
  "Bewehrungsgehalt (kg/m3)", "Lebensdauer Modell (a)", "Lebensdauer Anhang C (a)",
  "Anzahl Materialzeilen", "Summe Volumenanteile", "Bewehrbare Zeilen", "Masse (kg)",
  "THG (kg CO2e)", "UBP", "PEnr (kWh)", "C biogen (kg C)", "THG pro Jahr (kg CO2e/a)",
];
const MA_COLS = [
  "Zeile", "Element-ID", "Bauteil-Nr", "Klasse", "Name", "Geschoss", "Haus", "eBKP-H Nr",
  "eBKP-H Bezeichnung", "Bauteiltyp", "Katalog-Schlüssel", "Nr", "Komponente",
  "Material Modell", "Material", "Material-Nr", "Quelle Material", "Bewehrbar", "Materialdefinition",
  "Schichtdicke Modell (m)", "Schichtdicke (m)", "Anteilsmethode", "Volumenanteil",
  "Volumen Bauteil (m3)", "Quelle Volumen", "Fläche Bauteil (m2)", "Schichtfläche (m2)",
  "Volumen Material (m3)", "Mengenbezug", "Dichte (kg/m3)", "Flächengewicht (kg/m2)", "Masse (kg)",
  "Faktoren je", "THG-Faktor (kg CO2e/kg)", "UBP-Faktor (UBP/kg)", "PEnr-Faktor (kWh/kg)",
  "C biogen-Faktor (kg C/kg)", "THG (kg CO2e)", "UBP", "PEnr (kWh)", "C biogen (kg C)",
  "Lebensdauer (a)", "Quelle Lebensdauer", "THG pro Jahr (kg CO2e/a)", "Prüfhinweis",
];
const INPUT_COLS = [
  "KBOB-Kategorie (Wahl)", "KBOB-Material (Wahl)", "Mengenbezug (Wahl)", "Dichte Eingabe (kg/m3)",
  "Flächengewicht Eingabe (kg/m2)", "THG Eingabe (kg CO2e/kg)", "PEnr Eingabe (kWh/kg)",
  "UBP Eingabe (UBP/kg)", "C biogen Eingabe (kg C/kg)", "Material (Wahl)", "Schichtdicke Eingabe (m)",
  "Lebensdauer Eingabe (a)",
];

// Farben (Vorgabe): Eingaben, Zwischenergebnisse, Ergebnisse. Spalten direkt aus dem Modell: ohne Farbe.
const FARBE_EINGABE = "#FFFFCC";
const FARBE_ZWISCHEN = "#F2F2F2";
const FARBE_ERGEBNIS = "#CCFFCC";
const RESULT_COLS = [
  "Masse (kg)", "THG (kg CO2e)", "UBP", "PEnr (kWh)", "C biogen (kg C)", "THG pro Jahr (kg CO2e/a)",
];
const MODEL_COLS = [
  "Material-Nr", "Material", "Herkunft", "Im Modell", "Materialklasse", "Anzahl Bauteile", "KBOB-ID Modell",
  "KBOB-Bezeichnung Modell", "Dichte Modell (kg/m3)", "THG Modell (kg CO2e/kg)", "PEnr Modell (kWh/kg)",
  "UBP Modell (UBP/kg)", "Schlüssel", "eBKP-H Nr", "eBKP-H Bezeichnung", "Bauteiltyp", "Nr", "Komponente",
  "Material Modell", "Schichtdicke Modell (m)", "Lebensdauer Modell (a)", "Element-ID", "Klasse", "Name",
  "Geschoss", "Haus", "Bauteil-Nr", "Volumen Revit (m3)", "Volumen Qto (m3)", "Volumen Qto brutto (m3)",
  "Bauteildicke Modell (m)", "Bewehrungsgehalt (kg/m3)", "Zeile", "Katalog-Schlüssel", "Materialdefinition",
  "Mengenbezug Modell", "Summe Schichtdicke (m)",
];

// Sp_-Namen der Spaltenzuordnung, die gelesen werden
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

// =============================================================================
// Hilfsfunktionen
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

/** KBOB-ID vergleichbar machen: "1.002" und "01.002" sind gleich. */
function idKey(id: Cell | undefined): string {
  return str(id).trim().split(".").map((p) => (/^\d+$/.test(p) ? String(Number(p)) : p.toLowerCase())).join(".");
}

/** Text (leer, wenn kein Wert). */
function str(v: Cell | undefined): string {
  return v === undefined || v === null ? "" : String(v);
}

/** Gleich, ohne Gross-/Kleinschreibung (wie "=" in Excel). */
function same(a: Cell | undefined, b: Cell | undefined): boolean {
  return str(a).toLowerCase() === str(b).toLowerCase();
}

/** b ist in a enthalten, ohne Gross-/Kleinschreibung (wie SEARCH in Excel). */
function contains(a: Cell | undefined, b: string): boolean {
  return str(a).toLowerCase().indexOf(b.toLowerCase()) >= 0;
}

/** Spaltennummer in einer Tabelle (ohne Gross-/Kleinschreibung); -1, wenn sie fehlt. */
function colIndex(t: Table, name: string): number {
  for (let i = 0; i < t.headers.length; i++) {
    if (same(t.headers[i], name)) return i;
  }
  return -1;
}

/** Wert einer Zeile in einer benannten Spalte ("" wenn die Spalte fehlt). */
function val(t: Table, row: Cell[], name: string): Cell {
  const i = colIndex(t, name);
  return i < 0 ? "" : row[i];
}

/** Zeile als Array in der Reihenfolge der Spalten cols. */
function toRow(cols: string[], values: { [col: string]: Cell }): Cell[] {
  return cols.map((c) => (values[c] === undefined ? "" : values[c]));
}

/** Zwei Wertesammlungen zusammenführen; b überschreibt a. */
function merge(a: { [col: string]: Cell }, b: { [col: string]: Cell }): { [col: string]: Cell } {
  const out: { [col: string]: Cell } = {};
  for (const k of Object.keys(a)) out[k] = a[k];
  for (const k of Object.keys(b)) out[k] = b[k];
  return out;
}

// =============================================================================
// KBOB-Liste
// =============================================================================

interface KbobEntry {
  version: string; id: string; name: string; category: string;
  dichte: number | null;  // Rohdichte (kg/m3) oder Flächenmasse (kg/m2), siehe einheit
  einheit: string;        // "kg/m3" oder "kg/m2"
  bezug: string;          // Bezug der Faktoren: "kg" oder "m2"
  thg: number | null; pe: number | null; ubp: number | null; c: number | null;
}

function readKbob(t: Table): KbobEntry[] {
  return t.rows.map((r) => ({
    version: str(val(t, r, "Version")), id: str(val(t, r, "ID-Nr")),
    name: str(val(t, r, "Bezeichnung")), category: str(val(t, r, "Materialkategorie")),
    dichte: numText(val(t, r, "Rohdichte (kg/m3)")), thg: numText(val(t, r, "THG (kg CO2e/kg)")),
    pe: numText(val(t, r, "PEnr (kWh/kg)")), ubp: numText(val(t, r, "UBP (UBP/kg)")),
    c: numText(val(t, r, "Biogener Kohlenstoff (kg C/kg)")),
    einheit: str(val(t, r, "Einheit Rohdichte")) || "kg/m3",
    bezug: str(val(t, r, "Bezug")) || "kg",
  })).filter((e) => e.version !== "");
}

/** Version der KBOB-Liste für Ergänzungen und Auswahl ("Modell" -> V9.0). */
function listVersion(s: Settings): string {
  return same(s.kbobVersion, "Modell") || s.kbobVersion === "" ? "V9.0" : s.kbobVersion;
}

// =============================================================================
// Materialliste
// =============================================================================

interface Material {
  name: string; herkunft: string; imModell: boolean; klasse: string; anzahl: Cell;
  kbobIdModell: string; kbobNameModell: string;
  modell: { dichte: number | null; thg: number | null; pe: number | null; ubp: number | null };
  inputs: { [col: string]: Cell };   // Eingabespalten
  defaultKbob: string;               // KBOB-Bezeichnung aus den Annahmen (Bewehrung, Holz)
  // berechnet:
  kbobId: string; kbobName: string;
  mengenbezugModell: string;   // "Volumen", wenn das Modell eine Rohdichte hat
  mengenbezug: string;         // "Volumen" (Masse über Rohdichte) oder "Fläche" (über Flächengewicht)
  faktorJe: string;            // Faktoren je "kg" oder je "m2"
  flaechengewicht: number | null;
  dichte: number | null; thg: number | null; pe: number | null; ubp: number | null; c: number;
  quelle: string; bilanzrelevant: boolean; bewehrbar: boolean; holzstaender: boolean;
  status: string; zeilen: number; volumen: number;
}

function buildMaterials(inp: Input, kbob: KbobEntry[]): Material[] {
  const s = inp.settings;
  const m = (sp: string, i: number): Cell => (inp.materialien[sp] ? inp.materialien[sp][i] : "");
  const version = listVersion(s);
  const list: Material[] = [];
  const byName: { [key: string]: Material } = {};

  const newMaterial = (name: string, herkunft: string): Material => ({
    name, herkunft, imModell: false, klasse: "", anzahl: "", kbobIdModell: "", kbobNameModell: "",
    modell: { dichte: null, thg: null, pe: null, ubp: null }, inputs: {}, defaultKbob: "",
    kbobId: "", kbobName: "", mengenbezugModell: "", mengenbezug: "Volumen", faktorJe: "kg", flaechengewicht: null,
    dichte: null, thg: null, pe: null, ubp: null, c: 0, quelle: "",
    bilanzrelevant: true, bewehrbar: false, holzstaender: false, status: "", zeilen: 0, volumen: 0,
  });
  const add = (mat: Material) => { list.push(mat); byName[mat.name.toLowerCase()] = mat; };

  // 1. Bisherige Liste: Reihenfolge und Eingaben übernehmen
  const old = inp.materialliste;
  if (old) {
    for (const r of old.rows) {
      const name = str(val(old, r, "Material")).trim();
      if (name === "" || byName[name.toLowerCase()]) continue;
      const herkunft = str(val(old, r, "Herkunft")) || "Benutzer";
      const mat = newMaterial(name, herkunft);
      if (herkunft === "Benutzer") mat.klasse = str(val(old, r, "Materialklasse"));
      for (const c of INPUT_COLS) {
        if (colIndex(old, c) >= 0) mat.inputs[c] = val(old, r, c);
      }
      add(mat);
    }
  }

  // 2. Materialien des Modells (neu oder aktualisiert)
  for (let i = 0; i < inp.materialCount; i++) {
    const name = str(m("Sp_M_Name", i)).trim() || str(m("Sp_M_ID", i));
    let mat = byName[name.toLowerCase()];
    if (!mat) { mat = newMaterial(name, "Modell"); add(mat); }
    if (mat.imModell) continue;  // gleicher Name zweimal im Modell: erstes gilt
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

  // 3. Armierungsstahl und Holz der Holzständer aus den Annahmen (falls nicht im Modell)
  const ensure = (kbobName: string, herkunft: string) => {
    if (kbobName === "") return;
    for (const mat of list) {
      if (mat.imModell && same(mat.kbobNameModell, kbobName)) return;  // gibt es schon im Modell
    }
    let mat = byName[kbobName.toLowerCase()];
    if (!mat) { mat = newMaterial(kbobName, herkunft); add(mat); }
    if (!mat.imModell) { mat.herkunft = herkunft; mat.defaultKbob = kbobName; mat.imModell = true; }
  };
  ensure(s.bewStahl, "Annahmen (Bewehrung)");
  ensure(s.holzMaterial, "Annahmen (Holzständer)");

  // 4. Verwendete Kennwerte: Eingabe > KBOB-Auswahl > Modell > KBOB über die Modell-ID
  for (const mat of list) {
    const wahlName = str(mat.inputs["KBOB-Material (Wahl)"]);
    const wahl = wahlName === "" ? undefined
      : kbob.find((e) => e.version === version && same(e.name, wahlName));
    const byIdRaw = mat.kbobIdModell === "" ? undefined
      : kbob.find((e) => e.version === version && idKey(e.id) === idKey(mat.kbobIdModell));
    const byId = MODELLWERTE_AUS_KBOB_ERGAENZEN ? byIdRaw : undefined;
    const byDefault = mat.defaultKbob === "" ? undefined
      : kbob.find((e) => e.version === version && same(e.name, mat.defaultKbob));
    const quellen: string[] = [];
    const label = (e: KbobEntry) => "KBOB " + version + (e === wahl ? " (Wahl)" : e === byId ? " (Modell-ID)" : " (Annahmen)");

    // Mengenbezug: Eingabe > KBOB-Auswahl > Modell (Rohdichte) > KBOB über Modell-ID/Annahmen
    const modellDichte = mat.modell.dichte !== null && mat.modell.dichte > 0;
    mat.mengenbezugModell = modellDichte ? "Volumen" : "";
    const kbobMenge = wahl || (modellDichte ? undefined : byId || byDefault);
    const bezugWahl = str(mat.inputs["Mengenbezug (Wahl)"]);
    mat.mengenbezug = bezugWahl === "Volumen" || bezugWahl === "Fläche" ? bezugWahl
      : kbobMenge && kbobMenge.einheit === "kg/m2" ? "Fläche" : "Volumen";

    // Rohdichte (nur bei Mengenbezug Volumen) bzw. Flächengewicht (bei Fläche)
    const dichteEingabe = num(mat.inputs["Dichte Eingabe (kg/m3)"]);
    const fgEingabe = num(mat.inputs["Flächengewicht Eingabe (kg/m2)"]);
    const dichteAus = (e: KbobEntry | undefined) => e && e.einheit === "kg/m3" && e.dichte !== null && e.dichte > 0;
    const fgAus = (e: KbobEntry | undefined) => e && e.einheit === "kg/m2" && e.dichte !== null && e.dichte > 0;
    mat.dichte = null;
    mat.flaechengewicht = null;
    if (mat.mengenbezug === "Volumen") {
      if (dichteEingabe !== null) { mat.dichte = dichteEingabe; quellen.push("Eingabe"); }
      else if (wahl && dichteAus(wahl)) { mat.dichte = wahl.dichte; quellen.push(label(wahl)); }
      else if (modellDichte) { mat.dichte = mat.modell.dichte; quellen.push("Modell"); }
      else if (byId && dichteAus(byId)) { mat.dichte = byId.dichte; quellen.push(label(byId)); }
      else if (byDefault && dichteAus(byDefault)) { mat.dichte = byDefault.dichte; quellen.push(label(byDefault)); }
    } else {
      const e = [wahl, byId, byDefault].find((x) => fgAus(x));
      if (fgEingabe !== null) { mat.flaechengewicht = fgEingabe; quellen.push("Eingabe"); }
      else if (e) { mat.flaechengewicht = e.dichte; quellen.push(label(e)); }
    }

    // Faktoren: Eingabe > KBOB-Auswahl > Modell > KBOB über Modell-ID > Annahmen
    let faktorQuelle: KbobEntry | undefined;
    const pick = (field: "thg" | "pe" | "ubp", inputCol: string): number | null => {
      const eingabe = num(mat.inputs[inputCol]);
      if (eingabe !== null) { quellen.push("Eingabe"); return eingabe; }
      if (wahl && wahl[field] !== null) { quellen.push(label(wahl)); faktorQuelle = wahl; return wahl[field]; }
      if (mat.modell[field] !== null) { quellen.push("Modell"); return mat.modell[field]; }
      if (byId && byId[field] !== null) { quellen.push(label(byId)); faktorQuelle = byId; return byId[field]; }
      if (byDefault && byDefault[field] !== null) { quellen.push(label(byDefault)); faktorQuelle = byDefault; return byDefault[field]; }
      return null;
    };
    mat.thg = pick("thg", "THG Eingabe (kg CO2e/kg)");
    mat.pe = pick("pe", "PEnr Eingabe (kWh/kg)");
    mat.ubp = pick("ubp", "UBP Eingabe (UBP/kg)");
    mat.faktorJe = faktorQuelle && faktorQuelle.bezug === "m2" ? "m2" : "kg";
    // C biogen: das Modell hat keinen Wert, daher aus der KBOB-Liste (immer über die Modell-ID möglich)
    const cEingabe = num(mat.inputs["C biogen Eingabe (kg C/kg)"]);
    const cKbob = wahl || byIdRaw || byDefault;
    mat.c = cEingabe !== null ? cEingabe : (cKbob && cKbob.c !== null ? cKbob.c : 0);

    const used = wahl || (mat.kbobIdModell !== "" ? null : byDefault);
    mat.kbobId = used ? used.id : mat.kbobIdModell;
    mat.kbobName = used ? used.name : mat.kbobNameModell;
    mat.quelle = quellen.filter((q, i) => quellen.indexOf(q) === i).join("; ") || "–";
    mat.bilanzrelevant = !same(mat.name, s.ohneWirkung);
    mat.bewehrbar = BETON_KLASSEN.some((k) => same(mat.klasse, k))
      && (s.kennungMager === "" || !contains(mat.kbobName, s.kennungMager));
    mat.holzstaender = s.holzAnteil > 0 && s.holzKennung !== "" && mat.bilanzrelevant
      && (contains(mat.name, s.holzKennung) || contains(mat.kbobName, s.holzKennung));
    const ratio = mat.thg !== null && mat.thg > 0 && mat.ubp !== null ? mat.ubp / mat.thg : null;
    mat.status = !mat.bilanzrelevant ? "Nicht bilanzrelevant"
      : mat.thg === null ? "Kennwerte fehlen"
      : mat.mengenbezug === "Volumen" && (mat.dichte === null || mat.dichte <= 0) ? "Dichte fehlt"
      : mat.mengenbezug === "Fläche" && mat.faktorJe === "kg" && mat.flaechengewicht === null ? "Flächengewicht fehlt"
      : mat.thg > 0 && (mat.ubp === 0 || (ratio !== null && (ratio < 100 || ratio > 10000))) ? "Faktor prüfen"
      : "OK";
  }
  return list;
}

// =============================================================================
// Bauteil-Grössen (je Element)
// =============================================================================

interface Element {
  id: string; klasse: string; name: string; geschoss: string; haus: string;
  ebkpNr: string; ebkpBez: string; typ: string; katalogTyp: string;
  volumen: number | null; quelleVolumen: string; flaeche: number | null;
  bewehrung: number | null; lebensdauerModell: Cell; lebensdauerC: number | null;
  volRevit: number | null; qNet: number | null; qGross: number | null; ersatz: boolean;
  abwRevitQto: number | null; flaecheQto: number | null; dicke: number | null;
}

function anhangC(code: string, amort: Table, variante: string): number | null {
  const groups = amort.rows.map((r) => ({ g: str(val(amort, r, "eBKP-H Gruppe")), y: num(val(amort, r, "Amortisationszeit (a)")) }));
  const cc = code.toLowerCase();
  const hit = groups.filter((x) => x.g !== "" && (cc === x.g.toLowerCase() || cc.startsWith(x.g.toLowerCase() + ".")));
  let sel: typeof groups;
  if (hit.length > 0) {
    const lm = Math.max(...hit.map((x) => x.g.length));
    sel = hit.filter((x) => x.g.length === lm);
  } else {
    sel = groups.filter((x) => x.g.toLowerCase().startsWith(cc) && code.length >= 3 && cc !== "nicht zugeordnet");
  }
  const years = sel.map((x) => x.y).filter((y): y is number => y !== null);
  if (sel.length === 0 || years.length === 0) return null;
  if (same(variante, "kürzeste")) return Math.min(...years);
  if (same(variante, "längste")) return Math.max(...years);
  return years.reduce((a, b) => a + b, 0) / years.length;
}

function buildElements(inp: Input): Element[] {
  const s = inp.settings;
  const e = inp.elemente;
  const col = (sp: string, i: number): Cell => (e[sp] ? e[sp][i] : "");
  const maxNum = (sps: string[], i: number): number | null => {
    const m = Math.max(0, ...sps.map((sp) => num(col(sp, i)) || 0));
    return m === 0 ? null : m;
  };
  const list: Element[] = [];
  for (let i = 0; i < inp.elementCount; i++) {
    const klasse = str(col("Sp_Klasse", i));
    // Volumen: Revit oder Qto nach Annahme, die andere Quelle als Ersatz
    const r = num(col("Sp_VolRevit", i));
    const qNet = maxNum(["Sp_QNetBeam", "Sp_QNetColumn", "Sp_QNetFooting", "Sp_QNetMember", "Sp_QNetSlab", "Sp_QNetWall"], i);
    const qGross = maxNum(["Sp_QGrossBeam", "Sp_QGrossColumn", "Sp_QGrossFooting", "Sp_QGrossMember", "Sp_QGrossSlab", "Sp_QGrossWall"], i);
    const brutto = same(s.volBasis, "brutto") && qGross !== null;
    const q = brutto ? qGross : qNet;
    const qLabel = brutto ? "Qto brutto" : "Qto netto";
    let volumen: number | null;
    let quelle: string;
    if (same(s.mengenquelle, "Qto")) {
      volumen = q !== null ? q : r;
      quelle = qNet !== null ? qLabel : r !== null ? "Revit" : "fehlt";
    } else {
      volumen = r !== null ? r : q;
      quelle = r !== null ? "Revit" : qNet !== null ? qLabel : "fehlt";
    }
    // Fläche: Qto nach Klasse bzw. Revit
    const spNet = same(klasse, "IfcSlab") ? "Sp_FlNetSlab" : same(klasse, "IfcWall") ? "Sp_FlNetWall" : same(klasse, "IfcCovering") ? "Sp_FlNetCov" : "";
    const spGross = same(klasse, "IfcSlab") ? "Sp_FlGrossSlab" : same(klasse, "IfcWall") ? "Sp_FlGrossWall" : same(klasse, "IfcCovering") ? "Sp_FlGrossCov" : "";
    const nRev = num(col("Sp_FlRevit", i)) || 0;
    const netVal = spNet && e[spNet] ? num(col(spNet, i)) || 0 : 0;
    const grossVal = spGross && e[spGross] ? num(col(spGross, i)) || 0 : 0;
    const hasGrossCol = spGross !== "" && e[spGross] !== undefined;
    const nQto = same(s.volBasis, "brutto") && hasGrossCol ? grossVal : netVal;
    const flaeche = same(s.mengenquelle, "Qto") && nQto > 0 ? nQto : nRev > 0 ? nRev : nQto > 0 ? nQto : null;
    // Ersatzquelle: nicht die gewählte Volumenquelle verwendet
    const ersatz = quelle !== "fehlt" && ((!same(s.mengenquelle, "Qto") && quelle !== "Revit")
      || (same(s.mengenquelle, "Qto") && quelle === "Revit")
      || (same(s.mengenquelle, "Qto") && same(s.volBasis, "brutto") && quelle === "Qto netto"));

    const haus = str(col("Sp_Haus", i));
    const ebkpNr = str(col("Sp_eBKP_Nr", i));
    const typ = str(col("Sp_TypName", i));
    list.push({
      id: str(col("Sp_ID", i)), klasse, name: str(col("Sp_Name", i)),
      geschoss: str(col("Sp_Geschoss", i)), haus: haus === "" ? "nicht zugeordnet" : haus,
      ebkpNr: ebkpNr === "" ? "nicht zugeordnet" : ebkpNr,
      ebkpBez: ebkpNr === "" ? "nicht zugeordnet" : str(col("Sp_eBKP_Bez", i)),
      typ, katalogTyp: typ !== "" ? typ : "ohne Typ: " + klasse,
      volumen, quelleVolumen: quelle, flaeche,
      bewehrung: num(col("Sp_Bewehrung", i)),
      lebensdauerModell: col("Sp_Lebensdauer", i),
      lebensdauerC: anhangC(ebkpNr === "" ? "nicht zugeordnet" : ebkpNr, inp.amortisation, s.amortVariante),
      volRevit: r, qNet, qGross, ersatz,
      abwRevitQto: r !== null && qNet !== null ? r / qNet - 1 : null,
      flaecheQto: nQto > 0 ? nQto : null,
      dicke: maxNum(["Sp_WandBreite", "Sp_DickeDefault", "Sp_Dicke"], i),
    });
  }
  return list;
}

// =============================================================================
// Hauptrechnung
// =============================================================================

function compute(inp: Input): Output {
  const s = inp.settings;
  const kbob = readKbob(inp.kbob);
  const materials = buildMaterials(inp, kbob);
  const matByName: { [key: string]: Material } = {};
  for (const mat of materials) matByName[mat.name.toLowerCase()] = mat;
  const matNr: { [key: string]: number } = {};
  materials.forEach((mat, i) => { matNr[mat.name.toLowerCase()] = i + 1; });
  const elements = buildElements(inp);
  const elById: { [id: string]: Element } = {};
  const elNr: { [id: string]: number } = {};
  elements.forEach((el, i) => { if (!(el.id in elById)) { elById[el.id] = el; elNr[el.id] = i + 1; } });
  // Summen je Bauteil (für die Tabelle Bauteile)
  interface ElSum { anteil: number; bewehrbar: number; hinweise: number; masse: number; thg: number; ubp: number; pe: number; c: number; thgJahr: number; }
  const elSum: { [id: string]: ElSum } = {};
  const sumOf = (id: string): ElSum => elSum[id] || (elSum[id] = { anteil: 0, bewehrbar: 0, hinweise: 0, masse: 0, thg: 0, ubp: 0, pe: 0, c: 0, thgJahr: 0 });

  // Material-ID des Modells -> Materialname
  const matNameById: { [id: string]: string } = {};
  for (let i = 0; i < inp.materialCount; i++) {
    const mc = (sp: string): Cell => (inp.materialien[sp] ? inp.materialien[sp][i] : "");
    const id = str(mc("Sp_M_ID"));
    matNameById[id] = str(mc("Sp_M_Name")).trim() || id;
  }
  // Profilfläche je Profile-ID
  const pt = inp.profiles;
  const profilFlaeche: { [id: string]: number | null } = {};
  for (const r of pt.rows) {
    const x = num(val(pt, r, "ProfileDef.XDim [m]"));
    const y = num(val(pt, r, "ProfileDef.YDim [m]"));
    profilFlaeche[str(val(pt, r, "Profile-ID"))] = x !== null && y !== null ? x * y : null;
  }

  // Zeilen aus Bauteil_Material, je Element gruppiert
  const bm = inp.bauteilMaterial;
  interface Part { elementId: string; nr: Cell; def: string; dicke: number | null; profil: number | null; matName: string; }
  const parts: Part[] = bm.rows.map((r) => {
    const def = str(val(bm, r, "Materialdefinition-Klasse"));
    return {
      elementId: str(val(bm, r, "Element-ID")), nr: val(bm, r, "Nr"), def,
      dicke: same(def, "IfcMaterialLayerSet") ? (num(val(bm, r, "LayerThickness [m]")) || 0) : null,
      profil: same(def, "IfcMaterialProfileSet") ? (profilFlaeche[str(val(bm, r, "Profile-ID"))] || null) : null,
      matName: matNameById[str(val(bm, r, "Material-ID"))] || "",
    };
  });
  const perElement: { [id: string]: { count: number; dicke: number; profil: number; mitProfil: number } } = {};
  for (const p of parts) {
    const g = perElement[p.elementId] || (perElement[p.elementId] = { count: 0, dicke: 0, profil: 0, mitProfil: 0 });
    g.count++;
    g.dicke += p.dicke || 0;
    if (p.profil !== null && p.profil > 0) { g.profil += p.profil; g.mitProfil++; }
  }

  // Bisheriger Katalog: Eingaben je Schlüssel
  const oldKat: { [key: string]: { [col: string]: Cell } } = {};
  if (inp.katalog) {
    const t = inp.katalog;
    for (const r of t.rows) {
      const key = str(val(t, r, "Schlüssel"));
      if (key === "") continue;
      oldKat[key] = {
        "Material (Wahl)": val(t, r, "Material (Wahl)"),
        "Lebensdauer Eingabe (a)": val(t, r, "Lebensdauer Eingabe (a)"),
        "Schichtdicke Eingabe (m)": val(t, r, "Schichtdicke Eingabe (m)"),
        "eBKP-H Nr": val(t, r, "eBKP-H Nr"), "eBKP-H Bezeichnung": val(t, r, "eBKP-H Bezeichnung"),
        "Bauteiltyp": val(t, r, "Bauteiltyp"), "Nr": val(t, r, "Nr"),
        "Komponente": val(t, r, "Komponente"), "Material Modell": val(t, r, "Material Modell"),
      };
    }
  }
  interface KatRow { values: { [col: string]: Cell }; elemente: { [id: string]: boolean }; volumen: number; lebensdauer: Cell[]; }
  const kat: { [key: string]: KatRow } = {};

  const rebar = s.bewStahl !== "" ? (materials.find((m) => m.imModell && same(m.kbobNameModell, s.bewStahl)) || matByName[s.bewStahl.toLowerCase()]) : undefined;
  const holz = s.holzMaterial !== "" ? (materials.find((m) => m.imModell && same(m.kbobNameModell, s.holzMaterial)) || matByName[s.holzMaterial.toLowerCase()]) : undefined;

  const master: Cell[][] = [];
  let thgSum = 0, masseSum = 0, ubpSum = 0, peSum = 0, cSum = 0;

  parts.forEach((p) => {
    const el = elById[p.elementId];
    const g = perElement[p.elementId];
    const komponente = same(p.def, "IfcMaterialLayerSet") ? "Schicht" : same(p.def, "IfcMaterialProfileSet") ? "Profil" : "Material";
    const typ = el ? el.katalogTyp : "";
    const key = typ + " | " + str(p.nr);

    // Katalogzeile anlegen bzw. ergänzen
    let k = kat[key];
    if (!k) {
      const inputs = oldKat[key] || {};
      k = kat[key] = {
        values: {
          "Schlüssel": key, "eBKP-H Nr": el ? el.ebkpNr : "", "eBKP-H Bezeichnung": el ? el.ebkpBez : "",
          "Bauteiltyp": typ, "Nr": p.nr, "Komponente": komponente, "Material Modell": p.matName,
          "Schichtdicke Modell (m)": p.dicke === null ? "" : p.dicke, "Im Modell": "Ja",
          "Material (Wahl)": inputs["Material (Wahl)"] === undefined ? "" : inputs["Material (Wahl)"],
          "Schichtdicke Eingabe (m)": inputs["Schichtdicke Eingabe (m)"] === undefined ? "" : inputs["Schichtdicke Eingabe (m)"],
          "Lebensdauer Eingabe (a)": inputs["Lebensdauer Eingabe (a)"] === undefined ? "" : inputs["Lebensdauer Eingabe (a)"],
          "Lebensdauer Anhang C (a)": el && el.lebensdauerC !== null ? el.lebensdauerC : "",
        },
        elemente: {}, volumen: 0, lebensdauer: [],
      };
    }
    k.elemente[p.elementId] = true;
    if (el) k.lebensdauer.push(el.lebensdauerModell);

    // Material: Katalog-Wahl ersetzt das Modellmaterial
    const wahl = str(k.values["Material (Wahl)"]);
    let mat = matByName[p.matName.toLowerCase()];
    let quelleMat = "Modell";
    const hints: string[] = [];
    if (wahl !== "") {
      if (matByName[wahl.toLowerCase()]) { mat = matByName[wahl.toLowerCase()]; quelleMat = "Katalog"; }
      else hints.push("Katalog-Material nicht in Materialliste");
    }
    k.values["Material"] = mat ? mat.name : p.matName;

    // Schichten: Schichtfläche = Bauteilvolumen / Summe der Schichtdicken laut Modell (Öffnungen
    // sind im Volumen schon abgezogen); Volumen = Schichtfläche x Dicke (Katalog-Eingabe oder Modell).
    // Ohne Eingabe ist das genau Bauteilvolumen x Dicke / Summe der Dicken.
    const volBauteil = el ? el.volumen : null;
    const dickeEingabe = num(k.values["Schichtdicke Eingabe (m)"]);
    const dicke = p.dicke === null ? null : dickeEingabe !== null ? dickeEingabe : p.dicke;
    k.values["Schichtdicke (m)"] = dicke === null ? "" : dicke;
    let schichtFlaeche: number | null = null;
    if (p.dicke !== null) {
      schichtFlaeche = volBauteil !== null && g.dicke > 0 ? volBauteil / g.dicke : el && el.flaeche !== null ? el.flaeche : null;
    } else if (el && el.flaeche !== null && g.count === 1) {
      schichtFlaeche = el.flaeche;  // Bauteil mit einem Material: Bauteilfläche
    }
    // Anteil am Bauteilvolumen
    let methode: string;
    let anteil: number;
    if (p.dicke !== null) {
      methode = (dickeEingabe !== null ? "Schichtdicke (Katalog)" : "Schichtdicke")
        + (volBauteil === null && schichtFlaeche !== null ? ", Bauteilfläche" : "");
      anteil = volBauteil !== null && volBauteil > 0 && schichtFlaeche !== null && dicke !== null ? schichtFlaeche * dicke / volBauteil
        : g.dicke > 0 && dicke !== null ? dicke / g.dicke : 0;
    } else if (same(p.def, "IfcMaterialProfileSet") && g.count > 1) {
      if (g.mitProfil === g.count && g.profil > 0) { methode = "Profilfläche"; anteil = (p.profil || 0) / g.profil; }
      else { methode = "gleichmässig"; anteil = 1 / g.count; }
    } else {
      methode = "100 %";
      anteil = 1;
    }
    const volMat = p.dicke !== null
      ? (schichtFlaeche !== null && dicke !== null ? schichtFlaeche * dicke : null)
      : (volBauteil === null ? null : volBauteil * anteil);

    // Lebensdauer: Katalog-Eingabe > Modell > Anhang C
    const ldEingabe = num(k.values["Lebensdauer Eingabe (a)"]);
    let ld: Cell = "";
    let ldQuelle = "fehlt";
    if (ldEingabe !== null) { ld = ldEingabe; ldQuelle = "Katalog"; }
    else if (el && str(el.lebensdauerModell) !== "") { ld = el.lebensdauerModell; ldQuelle = "Modell"; }
    else if (el && same(s.lebensdauerQuelle, "Anhang C (eBKP-H)") && el.lebensdauerC !== null) { ld = el.lebensdauerC; ldQuelle = "Anhang C"; }
    const ldNum = num(ld);

    // Holzständer-Anteil dieser Schicht
    const h = mat && mat.holzstaender && el && (s.holzBauteil === "" || contains(el.typ, s.holzBauteil)) ? s.holzAnteil : 0;

    // Zeile schreiben
    const base = (komponente2: string, material: Material | undefined, vol: number | null, masse: number | null, dichte: Cell, hinweis: string, flaeche: number | null = null): void => {
      const haupt = komponente2 === komponente;  // Hauptzeile (Schicht, Profil, Material)
      const f = (x: number | null | undefined): number => (x === null || x === undefined ? 0 : x);
      // Faktoren je kg: x Masse; Faktoren je m2 (KBOB-Bezug m2): x Schichtfläche
      const menge = material && material.faktorJe === "m2" ? flaeche : masse;
      const thg = menge === null || !material ? "" : menge * f(material.thg);
      const ubp = menge === null || !material ? "" : menge * f(material.ubp);
      const pe = menge === null || !material ? "" : menge * f(material.pe);
      const c = menge === null || !material ? "" : menge * material.c;
      if (typeof thg === "number") thgSum += thg;
      if (typeof ubp === "number") ubpSum += ubp;
      if (typeof pe === "number") peSum += pe;
      if (typeof c === "number") cSum += c;
      if (masse !== null) masseSum += masse;
      const thgJahr = ldNum !== null && ldNum > 0 && typeof thg === "number" ? thg / ldNum : "";
      const es = sumOf(p.elementId);
      es.masse += masse || 0; es.thg += num(thg) || 0; es.ubp += num(ubp) || 0; es.pe += num(pe) || 0;
      es.c += num(c) || 0; es.thgJahr += num(thgJahr) || 0;
      if (material && vol !== null) material.volumen += vol;
      master.push(toRow(MA_COLS, {
        "Zeile": master.length + 1, "Element-ID": p.elementId, "Bauteil-Nr": elNr[p.elementId] || "",
        "Klasse": el ? el.klasse : "", "Name": el ? el.name : "", "Geschoss": el ? el.geschoss : "",
        "Haus": el ? el.haus : "", "eBKP-H Nr": el ? el.ebkpNr : "", "eBKP-H Bezeichnung": el ? el.ebkpBez : "",
        "Bauteiltyp": typ, "Katalog-Schlüssel": key, "Nr": p.nr, "Komponente": komponente2,
        "Material Modell": haupt ? p.matName : "",
        "Material": material ? material.name : p.matName,
        "Material-Nr": material ? matNr[material.name.toLowerCase()] : "",
        "Quelle Material": haupt ? quelleMat : "Annahmen",
        "Bewehrbar": haupt && material && material.bewehrbar ? "Ja" : "Nein",
        "Materialdefinition": p.def, "Schichtdicke Modell (m)": haupt && p.dicke !== null ? p.dicke : "",
        "Schichtdicke (m)": haupt && dicke !== null ? dicke : "",
        "Schichtfläche (m2)": haupt && schichtFlaeche !== null ? schichtFlaeche : "",
        "Mengenbezug": material ? material.mengenbezug : "",
        "Flächengewicht (kg/m2)": material && material.mengenbezug === "Fläche" && material.flaechengewicht !== null ? material.flaechengewicht : "",
        "Faktoren je": material ? material.faktorJe : "",
        "Anteilsmethode": haupt ? methode : "", "Volumenanteil": haupt ? anteil : "",
        "Volumen Bauteil (m3)": volBauteil === null ? "" : volBauteil,
        "Quelle Volumen": el ? el.quelleVolumen : "fehlt",
        "Fläche Bauteil (m2)": el && el.flaeche !== null ? el.flaeche : "",
        "Volumen Material (m3)": vol === null ? "" : vol, "Dichte (kg/m3)": dichte,
        "Masse (kg)": masse === null ? "" : masse,
        "THG-Faktor (kg CO2e/kg)": material && material.thg !== null ? material.thg : "",
        "UBP-Faktor (UBP/kg)": material && material.ubp !== null ? material.ubp : "",
        "PEnr-Faktor (kWh/kg)": material && material.pe !== null ? material.pe : "",
        "C biogen-Faktor (kg C/kg)": material ? material.c : "",
        "THG (kg CO2e)": thg, "UBP": ubp, "PEnr (kWh)": pe, "C biogen (kg C)": c,
        "Lebensdauer (a)": ld, "Quelle Lebensdauer": ldQuelle,
        "THG pro Jahr (kg CO2e/a)": thgJahr,
        "Prüfhinweis": hinweis,
      }));
    };

    // Hauptzeile: Material der Schicht bzw. des Profils
    const flaechenMaterial = !!mat && mat.mengenbezug === "Fläche";
    const dichte = mat && mat.bilanzrelevant && !flaechenMaterial && mat.dichte !== null && mat.dichte > 0 ? mat.dichte : null;
    const fg = mat && mat.bilanzrelevant && flaechenMaterial && mat.flaechengewicht !== null ? mat.flaechengewicht : null;
    const volHaupt = volMat === null ? null : volMat * (1 - h);
    // Masse: Volumen x Rohdichte, bei Flächenmaterial Schichtfläche x Flächengewicht (Dicke ohne Belang)
    const masse = flaechenMaterial
      ? (schichtFlaeche === null || fg === null ? null : schichtFlaeche * fg)
      : (volHaupt === null || dichte === null ? null : volHaupt * dichte);
    if (!mat) hints.push("Material nicht in Materialliste");
    else if (mat.status === "OK" || mat.status === "Nicht bilanzrelevant" || mat.status === "Faktor prüfen") {
      if (flaechenMaterial && schichtFlaeche === null) hints.push("Keine Fläche");
      else if (!flaechenMaterial && volMat === null) hints.push("Kein Volumen");
      else if (!flaechenMaterial && dicke === 0 && mat.status !== "Nicht bilanzrelevant") hints.push("Schichtdicke 0");
      else if (methode === "gleichmässig") hints.push("Anteil geschätzt (gleichmässig)");
    } else hints.push(mat.status);
    if (methode === "100 %" && g.count > 1) hints.push("Mehrere Materialien zu je 100 %");
    if (!el) hints.push("Bauteil nicht in Elemente");
    if (mat && mat.bewehrbar && same(s.bewAktiv, "Ja") && el && el.bewehrung === null) hints.push("Bewehrungsgehalt fehlt");
    k.volumen += volHaupt || 0;
    const es = sumOf(p.elementId);
    es.anteil += anteil;
    if (mat && mat.bewehrbar) es.bewehrbar++;
    if (hints.length) es.hinweise++;
    base(komponente, mat, volHaupt, masse, dichte === null ? "" : dichte, hints.length ? hints.join("; ") : "OK", schichtFlaeche);
    if (mat) mat.zeilen++;

    // Bewehrung: Bewehrungsgehalt x Volumen der bewehrbaren Schicht
    if (mat && mat.bewehrbar && same(s.bewAktiv, "Ja") && volMat !== null && el && el.bewehrung !== null && el.bewehrung > 0) {
      const mBew = el.bewehrung * volMat;
      base("Bewehrung", rebar, null, mBew, "", rebar && rebar.thg !== null ? "OK" : "Armierungsstahl ohne Kennwerte");
      if (rebar) rebar.zeilen++;
    }
    // Holzständer: Anteil der Schicht als Holz
    if (h > 0 && volMat !== null) {
      const volHolz = volMat * h;
      const dHolz = holz && holz.dichte !== null ? holz.dichte : null;
      base("Holzständer", holz, volHolz, dHolz === null ? null : volHolz * dHolz, dHolz === null ? "" : dHolz, dHolz === null ? "Holz ohne Dichte" : "OK");
      if (holz) holz.zeilen++;
    }
  });

  // Katalog: Zeilen aus dem Modell + alte Zeilen mit Eingaben, die nicht mehr vorkommen
  const katRows: Cell[][] = [];
  const keys = Object.keys(kat).sort((a, b) => {
    const ka = kat[a].values, kb = kat[b].values;
    const c1 = str(ka["eBKP-H Nr"]).localeCompare(str(kb["eBKP-H Nr"]));
    if (c1 !== 0) return c1;
    const c2 = str(ka["Bauteiltyp"]).localeCompare(str(kb["Bauteiltyp"]));
    return c2 !== 0 ? c2 : (num(ka["Nr"]) || 0) - (num(kb["Nr"]) || 0);
  });
  for (const key of keys) {
    const k = kat[key];
    const lds = k.lebensdauer.map((v) => str(v)).filter((x, i, a) => a.indexOf(x) === i);
    k.values["Anzahl Bauteile"] = Object.keys(k.elemente).length;
    k.values["Volumen Material (m3)"] = k.volumen;
    k.values["Lebensdauer Modell (a)"] = lds.length === 1 ? k.lebensdauer[0] : lds.length > 1 ? "uneinheitlich" : "";
    // verwendete Lebensdauer (wie in der Masterliste): Eingabe > Modell > Anhang C
    const ldE = num(k.values["Lebensdauer Eingabe (a)"]);
    const ldM = k.values["Lebensdauer Modell (a)"];
    k.values["Lebensdauer (a)"] = ldE !== null ? ldE : ldM === "uneinheitlich" ? "je Bauteil" : str(ldM) !== "" ? ldM
      : same(s.lebensdauerQuelle, "Anhang C (eBKP-H)") ? k.values["Lebensdauer Anhang C (a)"] : "";
    katRows.push(toRow(KB_COLS, k.values));
  }
  for (const key of Object.keys(oldKat)) {
    if (kat[key]) continue;
    const o = oldKat[key];
    if (str(o["Material (Wahl)"]) === "" && str(o["Lebensdauer Eingabe (a)"]) === "" && str(o["Schichtdicke Eingabe (m)"]) === "") continue;
    katRows.push(toRow(KB_COLS, merge(o, { "Schlüssel": key, "Im Modell": "Nein" })));
  }

  // Bauteile: eine Zeile je Element
  const pct = (x: number) => (x * 100).toFixed(1) + "%";
  const baRows = elements.map((el) => {
    const g = perElement[el.id] || { count: 0, dicke: 0, profil: 0, mitProfil: 0 };
    const es = sumOf(el.id);
    const summeDicke = g.dicke > 0 ? g.dicke : null;
    const abwDicke = el.dicke !== null && summeDicke !== null ? summeDicke - el.dicke : null;
    const dk = el.dicke !== null ? el.dicke : summeDicke !== null ? summeDicke : 0;
    const flVD = el.flaecheQto !== null && dk > 0 && el.volumen !== null && el.volumen > 0 ? el.volumen / dk : null;
    const abwFl = el.flaecheQto !== null && flVD !== null ? flVD / el.flaecheQto - 1 : null;
    const h: string[] = [];
    if (el.quelleVolumen === "fehlt") h.push("Kein Volumen");
    if (el.ersatz) h.push("Ersatzquelle Volumen: " + el.quelleVolumen);
    if (el.abwRevitQto !== null && Math.abs(el.abwRevitQto) > s.tolVol) h.push("Volumenabweichung Revit/Qto " + pct(el.abwRevitQto));
    if (abwDicke !== null && Math.abs(abwDicke) > s.tolDicke) h.push("Schichtdicken weichen ab (" + (abwDicke * 1000).toFixed(0) + " mm)");
    if (abwFl !== null && Math.abs(abwFl) > s.tolFlaeche) h.push("Fläche Qto weicht von Volumen/Dicke ab " + pct(abwFl));
    if (g.count === 0) h.push("Keine Materialzuordnung");
    else if (Math.abs(es.anteil - 1) > 0.001) h.push("Volumenanteile ungleich 100%");
    if (el.haus === "nicht zugeordnet") h.push("Haus nicht zugeordnet");
    if (el.ebkpNr === "nicht zugeordnet") h.push("eBKP-H nicht zugeordnet");
    if (es.bewehrbar > 0 && el.bewehrung === null && same(s.bewAktiv, "Ja")) h.push("Bewehrungsgehalt fehlt");
    if (es.hinweise > 0) h.push("Material: siehe Masterliste");
    const o = (x: number | null): Cell => (x === null ? "" : x);
    return toRow(BA_COLS, {
      "Element-ID": el.id, "Klasse": el.klasse, "Name": el.name, "Geschoss": el.geschoss, "Haus": el.haus,
      "eBKP-H Nr": el.ebkpNr, "eBKP-H Bezeichnung": el.ebkpBez, "Prüfhinweis": h.length ? h.join("; ") : "OK",
      "Bauteil-Nr": elNr[el.id] || "", "Bauteiltyp": el.typ,
      "Volumen Revit (m3)": o(el.volRevit), "Volumen Qto (m3)": o(el.qNet), "Volumen Qto brutto (m3)": o(el.qGross),
      "Volumen verwendet (m3)": o(el.volumen), "Quelle Volumen": el.quelleVolumen,
      "Ersatzquelle verwendet": el.ersatz ? "Ja" : "Nein", "Abweichung Revit zu Qto": o(el.abwRevitQto),
      "Fläche (m2)": o(el.flaeche), "Fläche Qto (m2)": o(el.flaecheQto), "Fläche Volumen/Dicke (m2)": o(flVD),
      "Abweichung Fläche": o(abwFl), "Bauteildicke Modell (m)": o(el.dicke), "Summe Schichtdicke (m)": o(summeDicke),
      "Abweichung Dicke (m)": o(abwDicke), "Bewehrungsgehalt (kg/m3)": o(el.bewehrung),
      "Lebensdauer Modell (a)": el.lebensdauerModell, "Lebensdauer Anhang C (a)": o(el.lebensdauerC),
      "Anzahl Materialzeilen": g.count, "Summe Volumenanteile": es.anteil, "Bewehrbare Zeilen": es.bewehrbar,
      "Masse (kg)": es.masse, "THG (kg CO2e)": es.thg, "UBP": es.ubp, "PEnr (kWh)": es.pe,
      "C biogen (kg C)": es.c, "THG pro Jahr (kg CO2e/a)": es.thgJahr,
    });
  });

  // Materialliste ausgeben
  const mlRows = materials.map((mat, i) => toRow(ML_COLS, merge(mat.inputs, {
    "Material-Nr": i + 1, "Material": mat.name, "Herkunft": mat.herkunft, "Im Modell": mat.imModell ? "Ja" : "Nein",
    "Materialklasse": mat.klasse, "Anzahl Bauteile": mat.anzahl,
    "KBOB-ID Modell": mat.kbobIdModell, "KBOB-Bezeichnung Modell": mat.kbobNameModell,
    "Dichte Modell (kg/m3)": mat.modell.dichte === null ? "" : mat.modell.dichte,
    "THG Modell (kg CO2e/kg)": mat.modell.thg === null ? "" : mat.modell.thg,
    "PEnr Modell (kWh/kg)": mat.modell.pe === null ? "" : mat.modell.pe,
    "UBP Modell (UBP/kg)": mat.modell.ubp === null ? "" : mat.modell.ubp,
    "KBOB-ID": mat.kbobId, "KBOB-Bezeichnung": mat.kbobName,
    "Mengenbezug Modell": mat.mengenbezugModell, "Mengenbezug": mat.mengenbezug, "Faktoren je": mat.faktorJe,
    "Flächengewicht (kg/m2)": mat.flaechengewicht === null ? "" : mat.flaechengewicht,
    "Dichte (kg/m3)": mat.dichte === null ? "" : mat.dichte,
    "THG (kg CO2e/kg)": mat.thg === null ? "" : mat.thg,
    "PEnr (kWh/kg)": mat.pe === null ? "" : mat.pe,
    "UBP (UBP/kg)": mat.ubp === null ? "" : mat.ubp,
    "C biogen (kg C/kg)": mat.c, "Quelle Kennwerte": mat.quelle,
    "Bilanzrelevant": mat.bilanzrelevant ? "Ja" : "Nein", "Bewehrbar": mat.bewehrbar ? "Ja" : "Nein",
    "Holzständer": mat.holzstaender ? "Ja" : "Nein", "Status": mat.status,
    "Zeilen in Masterliste": mat.zeilen, "Volumen in Masterliste (m3)": mat.volumen,
  })));

  // Listen für die KBOB-Dropdowns (gewählte Version, nach Kategorie sortiert)
  const version = listVersion(s);
  const entries = kbob.filter((e) => e.version === version)
    .sort((a, b) => a.category.localeCompare(b.category) || a.name.localeCompare(b.name));
  const kategorien = entries.map((e) => e.category).filter((c, i, a) => c !== "" && a.indexOf(c) === i);

  return {
    materialliste: { headers: ML_COLS, rows: mlRows },
    katalog: { headers: KB_COLS, rows: katRows },
    bauteile: { headers: BA_COLS, rows: baRows },
    masterliste: { headers: MA_COLS, rows: master },
    kbobKategorien: kategorien,
    kbobListe: entries.map((e) => [e.category, e.name]),
    summary: [
      `Masterliste: ${master.length} Zeilen, Bauteile: ${baRows.length}, Katalog: ${katRows.length}, Materialliste: ${mlRows.length}`,
      `THG ${(thgSum / 1000).toFixed(3)} t CO2e, Masse ${(masseSum / 1000).toFixed(3)} t, ` +
        `UBP ${(ubpSum / 1e6).toFixed(3)} Mio., PEnr ${(peSum / 1000).toFixed(3)} MWh, C biogen ${(cSum / 1000).toFixed(3)} t`,
    ],
  };
}

// =============================================================================
// Excel lesen und schreiben (Office Script)
// =============================================================================

function main(workbook: ExcelScript.Workbook) {
  const inp = readInput(workbook);
  const out = compute(inp);
  writeTable(workbook, "Materialliste", "T_Materialliste", out.materialliste);
  writeTable(workbook, "Bauteilkatalog", "T_Bauteilkatalog", out.katalog);
  writeTable(workbook, "Bauteile", "T_Bauteile", out.bauteile);
  writeTable(workbook, "Masterliste", "T_Masterliste", out.masterliste);
  writeDropdowns(workbook, out);
  for (const line of out.summary) console.log(line);
}

/** Einen benannten Wert lesen ("" wenn es den Namen nicht gibt). */
function namedValue(workbook: ExcelScript.Workbook, name: string): Cell {
  const item = workbook.getNamedItem(name);
  if (!item) return "";
  const range = item.getRange();
  return range ? range.getValue() as Cell : "";
}

/** Ganze Tabelle lesen; null, wenn es sie nicht gibt. */
function readTable(workbook: ExcelScript.Workbook, name: string): Table | null {
  const t = workbook.getTable(name);
  if (!t) return null;
  const headers = (t.getHeaderRowRange().getValues()[0] as Cell[]).map((v) => str(v));
  const rows = t.getRowCount() === 0 ? [] : t.getRangeBetweenHeaderAndTotal().getValues() as Cell[][];
  return { headers, rows: rows.filter((r) => r.some((c) => str(c) !== "")) };
}

/** Nur die genannten Spalten einer grossen Tabelle lesen (spart Zeit und Speicher).
 *  Spalten, die es nicht gibt, fehlen im Ergebnis (headers enthält nur gefundene). */
function readColumns(workbook: ExcelScript.Workbook, name: string, columns: string[]): Table {
  const t = workbook.getTable(name);
  const all = { headers: (t.getHeaderRowRange().getValues()[0] as Cell[]).map((v) => str(v)), rows: [] as Cell[][] };
  const body = t.getRangeBetweenHeaderAndTotal();
  const found = columns.filter((c) => colIndex(all, c) >= 0);
  const cols = found.map((c) => (body.getColumn(colIndex(all, c)).getValues() as Cell[][]).map((r) => r[0]));
  const rows: Cell[][] = [];
  for (let r = 0; r < t.getRowCount(); r++) rows.push(cols.map((c) => c[r]));
  return { headers: found, rows };
}

function readInput(workbook: ExcelScript.Workbook): Input {
  const text = (name: string) => str(namedValue(workbook, name)).trim();
  const settings: Settings = {
    mengenquelle: text("LCA_Mengenquelle"), volBasis: text("LCA_Vol_Basis"),
    ohneWirkung: text("LCA_Mat_OhneWirkung"), kbobVersion: text("LCA_KBOB_Version"),
    lebensdauerQuelle: text("LCA_Lebensdauer_Quelle"), amortVariante: text("LCA_Amort_Variante"),
    bewAktiv: text("LCA_Bew_Aktiv"), bewStahl: text("LCA_Bew_Stahl"), kennungMager: text("LCA_Kennung_Mager"),
    holzAnteil: num(namedValue(workbook, "LCA_Holz_Anteil")) || 0, holzKennung: text("LCA_Holz_Kennung"),
    holzBauteil: text("LCA_Holz_Bauteil"), holzMaterial: text("LCA_Holz_Material"),
    tolVol: num(namedValue(workbook, "LCA_Tol_Vol")) || 0,
    tolDicke: num(namedValue(workbook, "LCA_Tol_Dicke")) || 0,
    tolFlaeche: num(namedValue(workbook, "LCA_Tol_Flaeche")) || 0,
  };
  // Spaltenzuordnung: Sp_-Name -> Spaltenname im Export
  const spalten = readTable(workbook, "T_Spalten") as Table;
  const spName: { [sp: string]: string } = {};
  for (const r of spalten.rows) spName[str(val(spalten, r, "Name (technisch)"))] = str(val(spalten, r, "Spaltenname im Export"));
  // Spalten nach Sp_-Namen; fehlende Spalten fehlen auch im Ergebnis
  const bySp = (table: string, sps: string[]) => {
    const t = readColumns(workbook, table, sps.map((sp) => spName[sp] || ""));
    const cols: { [sp: string]: Cell[] } = {};
    for (const sp of sps) {
      const i = spName[sp] ? colIndex(t, spName[sp]) : -1;
      if (i >= 0) cols[sp] = t.rows.map((r) => r[i]);
    }
    return { cols, n: t.rows.length };
  };
  const el = bySp("T_Elemente", SP_ELEMENTE);
  const ma = bySp("T_Materialien", SP_MATERIALIEN);
  return {
    settings, elemente: el.cols, elementCount: el.n, materialien: ma.cols, materialCount: ma.n,
    bauteilMaterial: readColumns(workbook, "T_Bauteil_Material",
      ["Element-ID", "Nr", "Materialdefinition-Klasse", "Profile-ID", "Material-ID", "LayerThickness [m]"]),
    profiles: readColumns(workbook, "T_Profiles", ["Profile-ID", "ProfileDef.XDim [m]", "ProfileDef.YDim [m]"]),
    kbob: readTable(workbook, "T_KBOB_Material") as Table,
    amortisation: readTable(workbook, "T_Amortisation") as Table,
    materialliste: readTable(workbook, "T_Materialliste"),
    katalog: readTable(workbook, "T_Bauteilkatalog"),
  };
}

/** Tabelle schreiben. Eine vorhandene Tabelle bleibt bestehen (Formeln der Mappe zeigen auf
 *  sie); nur die Zahl ihrer Zeilen wird angepasst. Fehlt sie, entsteht sie auf einem neuen
 *  Blatt am Ende. Die Spalten müssen denen des Scripts entsprechen. */
function writeTable(workbook: ExcelScript.Workbook, sheetName: string, tableName: string, data: Table) {
  const nRows = Math.max(1, data.rows.length);
  const nCols = data.headers.length;
  let table = workbook.getTable(tableName);
  if (!table) {
    const sheet = workbook.getWorksheet(sheetName) || workbook.addWorksheet(sheetName);
    sheet.getRangeByIndexes(0, 0, 1, nCols).setValues([data.headers]);
    table = sheet.addTable(sheet.getRangeByIndexes(0, 0, 2, nCols), true);
    table.setName(tableName);
  }
  const headers = (table.getHeaderRowRange().getValues()[0] as Cell[]).map((v) => str(v));
  if (headers.join("|") !== data.headers.join("|")) {
    throw new Error(`Tabelle ${tableName}: Spalten weichen vom Script ab. Erwartet: ${data.headers.join(", ")}`);
  }
  // Zeilenzahl anpassen
  const have = table.getRowCount();
  if (have > nRows) table.deleteRowsAt(nRows, have - nRows);
  const blank: Cell[] = data.headers.map(() => "");
  for (let n = table.getRowCount(); n < nRows; n += 1000) {
    const count = Math.min(1000, nRows - n);
    const rows: Cell[][] = [];
    for (let i = 0; i < count; i++) rows.push(blank);
    table.addRows(-1, rows);
  }
  // Werte schreiben (in Blöcken)
  const body = table.getRangeBetweenHeaderAndTotal();
  body.clear(ExcelScript.ClearApplyTo.contents);
  const sheet = table.getWorksheet();
  const r0 = body.getRowIndex(), c0 = body.getColumnIndex();
  // Spalten nur mit Text als Text formatieren, sonst macht Excel z.B. aus "06.012" die Zahl 6.012
  data.headers.forEach((h, i) => {
    const textOnly = INPUT_COLS.indexOf(h) < 0 && data.rows.every((r) => typeof r[i] !== "number");
    sheet.getRangeByIndexes(r0, c0 + i, nRows, 1).setNumberFormat(textOnly ? "@" : "General");
  });
  for (let i = 0; i < data.rows.length; i += 1000) {
    const part = data.rows.slice(i, i + 1000);
    sheet.getRangeByIndexes(r0 + i, c0, part.length, nCols).setValues(part);
  }
  // Farben: Eingaben, Ergebnisse, Zwischenergebnisse; Modellspalten ohne Farbe
  data.headers.forEach((h, i) => {
    const fill = sheet.getRangeByIndexes(r0, c0 + i, nRows, 1).getFormat().getFill();
    if (INPUT_COLS.indexOf(h) >= 0) fill.setColor(FARBE_EINGABE);
    else if (RESULT_COLS.indexOf(h) >= 0) fill.setColor(FARBE_ERGEBNIS);
    else if (MODEL_COLS.indexOf(h) >= 0) fill.clear();
    else fill.setColor(FARBE_ZWISCHEN);
  });
}

/** Dropdowns: Material im Katalog (aus der Materialliste), KBOB-Kategorie und -Material. */
function writeDropdowns(workbook: ExcelScript.Workbook, out: Output) {
  // Hilfslisten auf einem eigenen Blatt
  const sheet = workbook.getWorksheet("Listen") || workbook.addWorksheet("Listen");
  sheet.getRange("A:D").clear(ExcelScript.ClearApplyTo.contents);
  sheet.getRange("A1:D1").setValues([["KBOB-Kategorie", "", "Kategorie", "KBOB-Material"]]);
  const nk = Math.max(1, out.kbobKategorien.length);
  const nl = Math.max(1, out.kbobListe.length);
  if (out.kbobKategorien.length) sheet.getRangeByIndexes(1, 0, nk, 1).setValues(out.kbobKategorien.map((k) => [k]));
  if (out.kbobListe.length) sheet.getRangeByIndexes(1, 2, nl, 2).setValues(out.kbobListe);
  const setName = (name: string, formula: string) => {
    const item = workbook.getNamedItem(name);
    if (item) item.delete();
    workbook.addNamedItem(name, formula);
  };
  setName("LCA_Liste_Kategorien", `=Listen!$A$2:$A$${nk + 1}`);
  setName("LCA_Liste_KatSpalte", `=Listen!$C$2:$C$${nl + 1}`);
  setName("LCA_Liste_Material", `=Listen!$D$2:$D$${nl + 1}`);
  setName("LCA_Materialnamen", "=T_Materialliste[Material]");

  const list = (range: ExcelScript.Range, source: string) => {
    const dv = range.getDataValidation();
    dv.clear();
    dv.setRule({ list: { inCellDropDown: true, source } });
    dv.setErrorAlert({ showAlert: true, style: ExcelScript.DataValidationAlertStyle.stop, title: "Auswahl", message: "Bitte einen Wert aus der Liste wählen." });
  };
  const ml = workbook.getTable("T_Materialliste");
  const kat = ml.getColumnByName("KBOB-Kategorie (Wahl)").getRangeBetweenHeaderAndTotal();
  list(kat, "=LCA_Liste_Kategorien");
  const first = kat.getCell(0, 0).getAddress().split("!")[1].replace(/\$/g, "");
  list(ml.getColumnByName("KBOB-Material (Wahl)").getRangeBetweenHeaderAndTotal(),
    `=OFFSET(Listen!$D$1,MATCH(${first},LCA_Liste_KatSpalte,0),0,MAX(1,COUNTIF(LCA_Liste_KatSpalte,${first})),1)`);
  list(ml.getColumnByName("Mengenbezug (Wahl)").getRangeBetweenHeaderAndTotal(), "Volumen,Fläche");
  list(workbook.getTable("T_Bauteilkatalog").getColumnByName("Material (Wahl)").getRangeBetweenHeaderAndTotal(),
    "=LCA_Materialnamen");
}
