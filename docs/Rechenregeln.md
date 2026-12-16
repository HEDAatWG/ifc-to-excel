# Rechenregeln der Ökobilanz-Mappe

Stand: Formeln der Vorlage `Oekobilanz_template.xlsx` (Blätter Materialkennwerte, Bauteilbilanz,
Materialbilanz), ausgelesen am 16.12.2026. Diese Regeln werden ins Office Script „Aktualisieren“
übernommen und dort gegen die heutigen Ergebnisse geprüft (Hybrid-Modell: THG 2183.097 t).

Schreibweise: `Annahme: …` = Eingabe auf dem Blatt Annahmen, `Spalte: …` = Modellspalte laut
Spaltenzuordnung.

## 1 Materialkennwerte (je Material des Modells)

| Grösse | Regel |
|---|---|
| Material-ID, Name, Klasse, KBOB-Bezeichnung, KBOB-ID | aus `Materialien` (Spaltenzuordnung) |
| Kennwerte Modell | Dichte, THG, PEnr, UBP aus den Material-Psets (wg_KBOB_Oeko_…) |
| KBOB-Listenversion | `Annahme: KBOB-Version`; „Modell“ = Modellwerte, für Listenwerte gilt dann V9.0 |
| Dichte verwendet | Übersteuerung; sonst Rohdichte aus der KBOB-Liste (Version + KBOB-ID), wenn > 0; sonst Modellwert |
| THG, PEnr, UBP verwendet | Übersteuerung; sonst KBOB-Liste (Version + KBOB-ID); sonst Modellwert |
| C biogen verwendet | Übersteuerung; sonst immer aus der KBOB-Liste (bei „Modell“: V9.0); sonst 0 |
| Quelle | „Modell“, „KBOB Vx“ oder „Modell (nicht in Vx)“; „–“ ohne KBOB-ID |
| Bilanzrelevant | Nein, wenn der Name genau `Annahme: Material ohne Wirkung` ist (z. B. „Air“) |
| Bewehrbar | Klasse = „Concrete“ und KBOB-Bezeichnung enthält nicht `Annahme: Kennung unbewehrter Beton` („Mager“) |
| Holzständer | Ja, wenn Anteil > 0 und Name oder KBOB-Bezeichnung `Annahme: Kennung Schichten mit Holzständern` enthält („Steinwolle“) |
| Status | Nicht bilanzrelevant / Kennwerte fehlen (keine KBOB-ID) / Dichte fehlt / Faktor prüfen (UBP = 0 oder UBP/THG ausserhalb 100–10'000) / OK |

## 2 Bauteil (je Element)

| Grösse | Regel |
|---|---|
| Geschoss, Typ, eBKP-H Nr/Bezeichnung, Haus | aus `Elemente`; leer → „nicht zugeordnet“ |
| Volumen Revit | `Spalte: Dimensions.Volume` |
| Volumen Qto netto / brutto | grösster Wert der Qto-Spalten (Beam, Column, Footing, Member, Slab, Wall) |
| Volumen verwendet | `Annahme: Mengenquelle` Revit: Revit, sonst Qto. Qto: Qto (netto oder bei `Volumenbasis` brutto, wenn vorhanden), sonst Revit |
| Quelle Volumen | Revit / Qto netto / Qto brutto / fehlt; „Ersatzquelle“, wenn nicht die gewählte Quelle |
| Fläche | Qto-Fläche nach Klasse (Slab, Wall, Covering; netto/brutto) bei Mengenquelle Qto; sonst Revit-Fläche; sonst Qto |
| Bauteildicke Modell | grösster Wert aus Wand-Breite (Qto), Default Thickness, Thickness |
| Lebensdauer | Modellwert (`wg_Lebensdauer`); sonst SIA 2032 Anhang C über die eBKP-H-Nummer (längste passende Gruppe; bei mehreren Ausführungen `Annahme: kürzeste/längste/Mittel`); sonst leer |
| Bewehrungsgehalt | `Spalte: wg_Bewehrungsgehalt` (kg/m³) |

## 3 Materialzeile (je Element × Schicht bzw. Profil aus `Bauteil_Material`)

| Grösse | Regel |
|---|---|
| Anteilsmethode | Schicht mit Dicke → „Schichtdicke“; mehrteiliges Profilset → „Profilfläche“, wenn alle Profile XDim·YDim haben, sonst „gleichmässig“; sonst „100 %“ |
| Volumenanteil | Schichtdicke / Summe Schichtdicken (0, wenn Summe 0) · Profilfläche / Summe · 1/Anzahl · 1 |
| Volumen Material | Volumen Bauteil × Volumenanteil |
| Dichte | verwendete Dichte, wenn Material bilanzrelevant und > 0; sonst leer |
| Holzständer-Anteil | `Annahme: Holzständeranteil`, wenn Material „Holzständer = Ja“ und Typname `Annahme: Kennung Bauteile mit Holzständern` enthält (leer = alle); sonst 0 |
| Masse | Volumen Material × (1 − Holzständer-Anteil) × Dichte; leer ohne Volumen oder Dichte |
| THG, UBP, PEnr Material | Masse × verwendeter Faktor |
| C biogen | Masse × C biogen verwendet + C biogen Holz |
| Bewehrung (kg) | wenn `Annahme: Bewehrung berücksichtigen` = Ja und Material bewehrbar: Bewehrungsgehalt × Volumen Material; sonst 0 |
| Wirkung Bewehrung | Bewehrung × Faktoren des `Annahme: Armierungsstahl` (KBOB-Liste, Suche über die Bezeichnung) |
| Masse Holz | Volumen Material × Holzständer-Anteil × Dichte des `Annahme: Holzständer (Material)` (KBOB-Liste über die Bezeichnung) |
| Wirkung Holz | Masse Holz × Faktoren dieses Holzes; C biogen ebenso |
| Summen je Zeile | Masse/THG/UBP/PEnr gesamt = Material + Bewehrung + Holz |
| Lebensdauer | die des Bauteils |
| THG pro Jahr | THG gesamt / Lebensdauer (leer ohne Lebensdauer) |
| Prüfhinweis | Material nicht in Faktorentabelle / Status des Materials / Kein Volumen / Schichtdicke 0 / Anteil geschätzt (gleichmässig) / OK |

## 4 Kennzahlen

| Grösse | Regel |
|---|---|
| THG, UBP, PEnr, Masse, C biogen gesamt | Summen der Materialzeilen |
| EBF Modell | Summe der Flächen aller Bauteile, deren Typname `Annahme: Kennung Bodenaufbau` enthält (Belagsfläche netto/brutto oder Volumen/Dicke); übersteuerbar |

## 5 Änderungen im neuen Aufbau (umgesetzt im Office Script)

Kennwerte eines Materials (Dichte, THG, PEnr, UBP), in dieser Reihenfolge:

1. Eingabe in der Materialliste
2. KBOB-Auswahl per Dropdown (Kategorie und Material, Version laut Annahmen)
3. **Modellwert** (Standard, wo vorhanden; Dichte nur, wenn > 0)
4. KBOB-Liste über die KBOB-ID des Modells, wenn der Modellwert fehlt
   (abschaltbar: `MODELLWERTE_AUS_KBOB_ERGAENZEN`)

C biogen hat keinen Modellwert: Eingabe, sonst KBOB (Auswahl bzw. Modell-ID), sonst 0.
Die Annahme „KBOB-Version“ ersetzt damit keine Modellwerte mehr; sie bestimmt nur die Version
für Auswahl und Ergänzung („Modell“ = V9.0).

Weitere Änderungen gegenüber den Formeln:

- KBOB-IDs werden nach ihren Zahlen verglichen („1.002“ = „01.002“).
- Werte der KBOB-Liste, die als Text gespeichert sind (z. B. Rohdichte „2250.3“), gelten als Zahl.
  Die Formeln lasen sie als 0.
- Beton (für die Bewehrung) sind die Materialklassen „Concrete“ und „Beton“, da Revit die Klasse
  in der Programmsprache schreibt. Die Formeln kannten nur „Concrete“.
- Status „Kennwerte fehlen“, wenn kein THG-Wert vorliegt (statt: keine KBOB-ID).

Geprüft: Mit abgeschalteter Ergänzung liefert das Script für das Hybrid-Modell bei allen
2428 Positionen dieselben Werte wie die Formeln (THG 2183.097 t). Mit Ergänzung: 2187.021 t
(Backstein erhält die Rohdichte aus der KBOB-Liste).

Tabelle `T_Bauteile` (je Bauteil) übernimmt die Grössen der früheren Bauteilbilanz (Volumen,
Quellen, Abweichungen, Flächen, Summen, Prüfhinweis); geprüft: dieselben Werte bei allen 1154
Bauteilen. Die QS-Prüfungen, die Annahmenliste und die Schlüsselzahlen sind Formeln auf
`T_Masterliste`, `T_Bauteile` und `T_Materialliste`. Schlüssel für Power BI sind die Nummern
`Bauteil-Nr` und `Material-Nr` (Power BI unterscheidet keine Gross-/Kleinschreibung,
IFC-GlobalIds schon).

Beschlossener Aufbau:

- Bewehrung und Holzständer werden in der Masterliste eigene Zeilen mit eigenem Material
  (Armierungsstahl bzw. Holz aus der Materialliste) statt Zusatzspalten.
- Lebensdauer gilt je Schicht: Modell → Anhang C → Übersteuerung im Bauteilkatalog.
- Das Material einer Schicht kann im Bauteilkatalog je Typ und Schicht ersetzt werden
  (nur Materialien aus der Materialliste).
- Kennwerte eines Materials können in der Materialliste über KBOB-Kategorie und KBOB-Material
  (zwei Dropdowns) übersteuert werden.

## 6 Folien, Flächenmaterialien und Schichtdicke

**KBOB „Rohdichte/Flächenmasse“.** Die KBOB-Liste führt in einer Spalte die Rohdichte (kg/m³)
oder die Flächenmasse (kg/m²); die Spalte „Bezug“ nennt die Einheit der Faktoren (kg, m², m, m³).
Die Mappe übernimmt beides in `T_KBOB_Material` (Spalten „Einheit Rohdichte“, „Bezug“; Quelle:
Original-Listen v5.0–V9.0, für V4.0 die Angaben aus v5.0). Bei Bezug „kg“ ist die Flächenmasse nicht
gekennzeichnet; als kg/m² markiert sind deshalb von Hand: Elastomerbitumen-Dichtungsbahnen
09.003.12–.19 (4.0–5.76) und Holzwolle-Vliese 09.010.01/.02 (0.28/0.54). Die Mappe enthält nur
Einträge mit Bezug „kg“; Einträge mit Bezug m² (Beläge, Beschichtungen) rechnet das Script mit
Faktoren je m², falls sie ergänzt werden.

**Mengenbezug eines Materials** (Materialliste): Eingabe „Mengenbezug (Wahl)“ > Einheit des gewählten
KBOB-Eintrags > „Volumen“, wenn das Modell eine Rohdichte hat > Einheit des KBOB-Eintrags über die
Modell-ID bzw. die Annahmen > „Volumen“.

**Schichtfläche** = Bauteilvolumen ÷ Summe der Schichtdicken laut Modell. Öffnungen sind im Volumen
abgezogen (geprüft: Wände mit Öffnungen −0.5 % zur Qto-Nettofläche, −26 % zur Bruttofläche). Fehlt das
Volumen, gilt die Bauteilfläche. Bauteile mit nur einem Material: Bauteilfläche.

**Schicht** (Volumen-Material): Volumen = Schichtfläche × Dicke; Dicke = Eingabe im Bauteilkatalog,
sonst Modell. Ohne Eingabe ist das genau Bauteilvolumen × Dicke ÷ Summe der Dicken. Eine Eingabe
ändert nur das Volumen dieser Schicht (QS 15 zeigt die Differenz zum Bauteilvolumen).

**Flächen-Material**: Masse = Schichtfläche × Flächengewicht; die Dicke hat keinen Einfluss.
Faktoren je m²: Wirkung = Schichtfläche × Faktor.

## 7 Summen aus der Masterliste

Die Masterliste ist die Grundlage aller Ergebnisse. Die anderen Tabellen summieren ihre Zeilen
(Hauptzeilen = Schicht, Profil oder Material, also ohne die Zeilen Bewehrung und Holzständer):

| Tabelle | Spalten | Summe über |
|---|---|---|
| Bauteile | Masse, THG, UBP, PEnr, C biogen, THG pro Jahr | alle Zeilen des Bauteils |
| Bauteile | Summe Volumenanteile, Bewehrbare Zeilen | Hauptzeilen des Bauteils |
| Bauteilkatalog | Anzahl Bauteile, Volumen Material | Hauptzeilen mit diesem Katalog-Schlüssel |
| Materialliste | Zeilen in Masterliste, Volumen in Masterliste | alle Zeilen mit diesem Material |

Jede dieser Summen lässt sich in Excel mit SUMMEWENNS über die Masterliste nachprüfen.
