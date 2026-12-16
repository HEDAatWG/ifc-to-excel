# ifc-to-excel

Skripte, die eine IFC4-Datei im Format **Design Transfer View (DTV)** in Excel-Tabellen mit
verknüpfbaren Schlüsseln umwandeln und daraus in einer Excel-Mappe eine Ökobilanz rechnen. Die
Tabellen dienen auch als Datengrundlage für Power BI.

## Aufbau

| Datei | Aufgabe |
|---|---|
| `ifc_lesen.py` | liest die IFC-Datei und gibt ihren Inhalt als Tabellen zurück (von beiden Startskripten genutzt) |
| `ifc_to_excel.py` | Startskript: Tabellen in eine neue Excel-Datei |
| `ifc_to_oekobilanz.py` | Startskript: Tabellen in die Ökobilanz-Mappe, geschrieben von Excel selbst |
| `ifc_to_oekobilanz.ps1` | startet `ifc_to_oekobilanz.py` per Rechtsklick und prüft vorher Python und Pakete |
| `office_scripts/Aktualisieren.ts` | Office Script in der Ökobilanz-Mappe: rechnet Materialliste, Bauteilkatalog, Bauteile und Masterliste |
| `docs/Rechenregeln.md` | Rechenregeln der Ökobilanz-Mappe |

Ablauf für ein Projekt bzw. einen neuen Modellstand:

1. `ifc_to_oekobilanz.ps1` ausführen und die IFC-Datei wählen. Aus der Vorlage entsteht neben der
   IFC-Datei die Mappe `modell_Oekobilanz.xlsx` mit den Rohdaten des Modells.
2. In Excel „Automatisieren › Aktualisieren“ ausführen. Das Office Script rechnet die vier Tabellen.
3. Eingaben machen (gelbe Spalten), erneut „Aktualisieren“, Ergebnisse prüfen, speichern.

## Grundsatz beim Lesen des IFC

`ifc_lesen.py` übernimmt nur Werte, die im IFC stehen. Nichts wird berechnet, umgerechnet, gerundet
oder ergänzt. Angewendet werden nur Regeln des IFC-Standards:

- Ein Bauteil erbt Psets, Material und Klassifikation seines Typs. Hat das Bauteil selbst einen
  Wert bzw. eine Materialzuordnung, gilt diese.
- Ein Teilbauteil ohne eigenen Container liegt im Container seines übergeordneten Bauteils.
- Ein Wert ohne eigene Einheit hat die Projekteinheit seines Datentyps.

## Voraussetzungen

```
pip install ifcopenshell        # IFC lesen (ifc_lesen.py)
pip install pandas openpyxl     # zusätzlich für ifc_to_excel.py
pip install pywin32             # zusätzlich für ifc_to_oekobilanz.py
```

Getestet mit Python 3.14, IfcOpenShell 0.8.5 und Excel für Microsoft 365 (Windows).

## Neue Excel-Datei: `ifc_to_excel.py`

```
python ifc_to_excel.py                      # Dateiauswahl-Dialog
python ifc_to_excel.py modell.ifc           # Ausgabe: modell_export.xlsx neben der IFC-Datei
python ifc_to_excel.py modell.ifc out.xlsx  # eigener Ausgabepfad
```

Eine IFC-Datei kann auch per Drag-and-drop auf das Skript gezogen werden.
Dateien, die nicht als Design Transfer View exportiert wurden (z. B. Reference View), werden mit
einer Meldung abgelehnt.

## Direkt in eine bestehende Mappe (z. B. Ökobilanz)

`ifc_to_oekobilanz.py` liest die IFC-Datei genauso (mit `ifc_lesen.py`) und schreibt die
Tabellen direkt in eine bestehende Excel-Mappe. Das Schreiben übernimmt Excel selbst (über
`pywin32`), deshalb bleiben Formeln, Dropdowns und Formate der Mappe erhalten. Nötig ist Excel für
Windows.

```
python ifc_to_oekobilanz.py                       # IFC wählen, Vorlage automatisch
python ifc_to_oekobilanz.py modell.ifc            # Vorlage automatisch
python ifc_to_oekobilanz.py modell.ifc mappe.xlsx # andere Vorlage oder bestehende Mappe
```

Die Standardvorlage `Oekobilanz_template.xlsx` sucht das Skript in seinem eigenen Ordner, sonst im
Ordner darüber (Skripte z. B. im Unterordner `Scripts`, Vorlage daneben). Das Startskript
`ifc_to_oekobilanz.ps1` findet die Python-Skripte ebenso im eigenen Ordner oder in `Scripts`.

Steht im Dateinamen der Mappe „Vorlage“ oder „template“, wird sie nie selbst gefüllt. Das Skript legt zuerst
eine Kopie neben der IFC-Datei an (`modell.ifc` → `modell_Oekobilanz.xlsx`) und füllt diese.
Eine Vorlage enthält die 14 Rohtabellen ohne Daten, nur mit den Grundspalten (Schlüssel und
IFC-Attribute) und den Spalten, die ihre Formeln namentlich verwenden. Werden die Rohblätter
dagegen gelöscht, verlieren die Formeln ihre Bezüge (`#REF!`).

### Office Script „Aktualisieren“

[`office_scripts/Aktualisieren.ts`](office_scripts/Aktualisieren.ts) rechnet in der Ökobilanz-Mappe
aus Rohdaten, Annahmen und Eingaben vier Tabellen (Werte, keine Formeln):

| Tabelle | Inhalt |
|---|---|
| `T_Materialliste` | ein Material pro Zeile: Modellwerte, KBOB-Ergänzung, Eingaben (KBOB-Kategorie/-Material per Dropdown oder Werte), verwendete Kennwerte mit Quelle |
| `T_Bauteilkatalog` | ein Bauteiltyp × Schicht bzw. Profil pro Zeile; Material (aus der Materialliste) und Lebensdauer übersteuerbar |
| `T_Bauteile` | ein Bauteil pro Zeile: Volumen, Fläche, Quellen, Abweichungen, Summen, Prüfhinweis |
| `T_Masterliste` | ein Bauteil × Schicht bzw. Profil pro Zeile, dazu Bewehrung und Holzständer: Menge, Kennwerte, Wirkung, Lebensdauer |

Modellwerte gelten, wo vorhanden; Eingaben übersteuern sie, fehlende werden aus der KBOB-Liste
ergänzt. Regeln: [docs/Rechenregeln.md](docs/Rechenregeln.md). Einrichten: in Excel
„Automatisieren › Neues Skript“, Inhalt der Datei einfügen, speichern; danach nach jeder Änderung
ausführen. Farben: Eingaben `#FFFFCC`, Zwischenergebnisse `#F2F2F2`, Ergebnisse `#CCFFCC`.

Das Script arbeitet in drei Schritten: Lesen, Rechnen (ohne Excel), Schreiben. Grundlage ist die
Masterliste; die Summen in `T_Bauteile`, `T_Bauteilkatalog` und `T_Materialliste` werden aus ihr
gebildet. Jede Abfrage an Excel (z. B. `getValues`) ist ein Rundgang zwischen Script und Mappe.
Das Script braucht deshalb nur rund 140 Abfragen, unabhängig von der Grösse des Modells. Eine
frühere Fassung fragte beim Lesen die Zeilenzahl für jede Zeile neu ab: beim Hybrid-Modell
3'792 Abfragen statt 144. Die Rechnung selbst dauert unter 0.2 Sekunden.

Die Vorlage ist bewusst eine normale `.xlsx`: Eine Excel-Vorlage (`.xltx`) dieser Grösse
rechnet Excel beim Laden komplett neu (gemessen: 5 bis 9 Minuten statt 10 Sekunden).

Pro Blatt gilt (Blatt `Elemente` gehört zur Tabelle `T_Elemente`):

- **Die Tabelle gibt es schon:** Ihre Daten werden ersetzt. Name und Lage der Tabelle bleiben,
  damit die Formeln der Mappe weiter auf sie zeigen. Die Spalten werden über ihren Namen
  zugeordnet. Neue Spalten kommen hinten dazu. Spalten, die im IFC fehlen, bleiben leer stehen,
  damit Formeln darauf gültig bleiben. Das Skript listet sie auf.
- **Die Tabelle fehlt:** Das Blatt wird am Ende der Mappe angefügt.

Enthält die Mappe schon Formeln mit `#REF!`, bricht das Skript ab, ohne etwas zu ändern. Solche
Bezüge gehen verloren, wenn z. B. die Rohblätter gelöscht werden, und ein erneuter Import stellt
sie nicht wieder her. Nach dem Lauf ist die Mappe in Excel offen und noch nicht gespeichert:
prüfen, dann speichern. Excel während des Laufs nicht bedienen.

## Blätter der Excel-Datei

| Blatt | Inhalt |
|---|---|
| Dateikopf | alle Felder aus dem HEADER der IFC-Datei (MVD, Programm, Datum, Autor ...) |
| Projektinformationen | Projekt, Grundstück und Gebäude: Attribute, Adresse, Psets (eine Angabe pro Zeile) |
| Geschosse | ein Geschoss pro Zeile mit Höhe und Psets |
| Elemente | ein Bauteil pro Zeile: Attribute, Typ, Container, Klassifikation, Material, Mengen (Qto), Psets |
| Typen | ein Bauteiltyp pro Zeile (z. B. Revit-Familientyp), nur mit den Werten am Typ |
| Gruppen | eine Gruppe pro Zeile (z. B. Revit-Modellgruppe) |
| Gruppe_Element | welches Bauteil in welcher Gruppe ist |
| Bauteil_Material | ein Bauteil × Schicht bzw. Profil pro Zeile |
| Materialien | ein Material pro Zeile mit allen Materialeigenschaften (z. B. KBOB-Werte) |
| LayerSets, Layers | Schichtaufbauten und ihre Schichten mit Dicke |
| ProfileSets, Profiles | Profilsets und ihre Profile mit Querschnittsmassen |
| Einheiten | Einheiten des Projekts |

Einheiten stehen in eckigen Klammern im Spaltennamen, z. B. `LayerThickness [m]` oder
`Qto_WallBaseQuantities.NetVolume [m3]`.

## Verknüpfung der Tabellen

Jedes Blatt hat vorne die Spalte `Datei` (Name der IFC-Datei). Schlüssel sind die Spalten, die
auf `-ID` enden. Sie haben die Form `Dateiname#GlobalId` bzw. `Dateiname#Nummer` (Nummer = `#123`
in der IFC-Datei) und bleiben so auch eindeutig, wenn mehrere Exporte zusammengeführt werden,
z. B. um Varianten zu vergleichen.

```
Geschosse <-Geschoss-ID-+
                        +- Elemente <-Element-ID- Gruppe_Element -Gruppe-ID-> Gruppen
Typen <-----Typ-ID------+     ^
                              | Element-ID
                      Bauteil_Material -Layer-ID---> Layers   -LayerSet-ID---> LayerSets
                              +---------Profile-ID-> Profiles -ProfileSet-ID-> ProfileSets
                              +--------Material-ID-> Materialien
```

Ein Pfeil zeigt von der Tabelle, die den Schlüssel als Verweis enthält (viele Zeilen), zur
Tabelle, in der er eindeutig ist (eine Zeile):

| Von (viele) | Nach (eins) | Schlüssel |
|---|---|---|
| Bauteil_Material | Elemente | `Element-ID` |
| Bauteil_Material | Materialien | `Material-ID` |
| Bauteil_Material | Layers | `Layer-ID` |
| Bauteil_Material | Profiles | `Profile-ID` |
| Layers | LayerSets | `LayerSet-ID` |
| Profiles | ProfileSets | `ProfileSet-ID` |
| Elemente | Geschosse | `Geschoss-ID` |
| Elemente | Typen | `Typ-ID` |
| Gruppe_Element | Elemente | `Element-ID` |
| Gruppe_Element | Gruppen | `Gruppe-ID` |

`Bauteil_Material` ist die zentrale Tabelle: Über sie sind Bauteile mit Schichten, Profilen und
Materialien verbunden.

### Hinweise für Power BI

- Beziehungen nach der Tabelle oben anlegen (viele → eins, einfache Filterrichtung).
- `Layers.Material-ID` und `Profiles.Material-ID` **nicht** mit `Materialien` verknüpfen bzw. die
  Beziehung inaktiv lassen. Sonst gibt es zwei Wege von `Bauteil_Material` zu den Materialien.
- Bei `Gruppe_Element → Elemente` die Kreuzfilterrichtung auf **Beide** stellen, damit ein Filter
  auf eine Gruppe bis zu den Bauteilen wirkt.
- Beim Zusammenführen mehrerer Exporte über „Daten abrufen → Ordner“ übernimmt Power BI die
  Spalten der ersten Datei als Vorlage. Prüfen, ob Pset-Spalten fehlen, die nur in anderen
  Dateien vorkommen.
- `Dateikopf`, `Projektinformationen` und `Einheiten` sind Listen mit einer Angabe pro Zeile und
  werden nur über die Spalte `Datei` gefiltert.

## Nicht exportiert

- Öffnungen und Aussparungen (`IfcFeatureElementSubtraction`), da sie kein Material haben
- Geometrie, Lage, Darstellung (Farben, Layer) und Wandanschlüsse
- Attribute und Eigenschaften ohne Wert

## Besonderheiten von Revit-Exporten

Beobachtet in den Testdateien:

- KBOB-Werte wie `wg_KBOB_Oeko_THGE (kg CO2-eq / kg Baustoff)` sind im IFC als Masse
  (`IfcMassMeasure`) typisiert und erhalten deshalb die Einheit `[kg]`. Die eigentliche Einheit
  steht nur im Namen der Eigenschaft.
- Revit exportiert alle Ebenen als Geschoss, auch Hilfsebenen (z. B. „Grundwasserspiegel“).
- Stützen erhalten oft je einen eigenen Typ, sodass die Typen dort nichts zusammenfassen.
- Bauteile können aus Teilbauteilen bestehen (z. B. Trägersysteme). Die Spalten
  `Teil von Element-ID` und `Anzahl Teile` zeigen das, damit nichts doppelt gezählt wird.

## Datenschutz

IFC- und Excel-Dateien sind per `.gitignore` vom Repository ausgeschlossen, da sie Projektdaten
sowie Namen und E-Mail-Adressen von Autoren enthalten können.
