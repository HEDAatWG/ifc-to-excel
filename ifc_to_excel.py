"""IFC (Design Transfer View) -> Excel, als Datengrundlage für eine Ökobilanz.

Das Skript liest eine IFC4-Datei, die mit der MVD "Design Transfer View" (DTV) exportiert
wurde, und schreibt ihren Inhalt in Excel-Blätter. Es übernimmt nur Werte, die im IFC stehen:
nichts wird berechnet, umgerechnet, gerundet oder ergänzt.

Blätter
  Dateikopf              alle Felder aus dem HEADER der IFC-Datei (MVD, Programm, Autor ...)
  Projektinformationen   Projekt, Grundstück und Gebäude: Attribute, Adresse, Psets
  Geschosse              ein Geschoss pro Zeile
  Elemente               ein Bauteil pro Zeile: Attribute, Typ, Geschoss, Material, Mengen, Psets
  Typen                  ein Bauteiltyp pro Zeile (z.B. Revit-Familientyp), nur Werte am Typ
  Gruppen                eine Gruppe pro Zeile (z.B. Revit-Modellgruppe)
  Gruppe_Element         welches Bauteil in welcher Gruppe ist
  Bauteil_Material       ein Bauteil x Schicht bzw. Profil pro Zeile
  Materialien            ein Material pro Zeile mit allen Materialeigenschaften (z.B. KBOB)
  LayerSets, Layers      Schichtaufbauten und ihre Schichten
  ProfileSets, Profiles  Profilsets und ihre Profile mit Querschnittsmassen
  Einheiten              Einheiten des Projekts
Einheiten stehen in eckigen Klammern im Spaltennamen, z.B. "LayerThickness [m]".
Spaltennamen, die sich nur in Gross-/Kleinschreibung unterscheiden (z.B. "Is External" und
"IS External"), bekommen den Zusatz " (2)", da Excel und Power BI sie sonst nicht trennen.

Nicht exportiert werden
  - Öffnungen und Aussparungen (IfcFeatureElementSubtraction), da sie kein Material haben
  - Geometrie, Lage, Darstellung (Farben, Layer) und Wandanschlüsse
  - Attribute und Eigenschaften ohne Wert

IFC-Regeln, die das Skript anwendet (Festlegungen des IFC-Standards, keine Annahmen)
  - Ein Bauteil erbt Psets, Material und Klassifikation seines Typs. Hat das Bauteil selbst
    einen Wert bzw. eine Materialzuordnung, gilt diese.
  - Ein Teilbauteil ohne eigenen Container liegt im Container seines übergeordneten Bauteils.
  - Ein Wert ohne eigene Einheit hat die Projekteinheit seines Datentyps.

Verknüpfung der Blätter (wie Tabellen einer Datenbank, z.B. für Power BI)
  Jedes Blatt hat vorne die Spalte "Datei" (Name der IFC-Datei). Schlüssel sind die Spalten,
  die auf "-ID" enden. Sie haben die Form "Dateiname#GlobalId" bzw. "Dateiname#Nummer"
  (Nummer = #123 in der IFC-Datei) und sind so auch über mehrere Dateien eindeutig.

  Bauteil_Material.Element-ID   -> Elemente.Element-ID
  Bauteil_Material.Material-ID  -> Materialien.Material-ID
  Bauteil_Material.Layer-ID     -> Layers.Layer-ID
  Bauteil_Material.Profile-ID   -> Profiles.Profile-ID
  Layers.LayerSet-ID            -> LayerSets.LayerSet-ID
  Profiles.ProfileSet-ID        -> ProfileSets.ProfileSet-ID
  Elemente.Geschoss-ID          -> Geschosse.Geschoss-ID
  Elemente.Typ-ID               -> Typen.Typ-ID
  Gruppe_Element.Element-ID     -> Elemente.Element-ID
  Gruppe_Element.Gruppe-ID      -> Gruppen.Gruppe-ID

Aufruf
  python ifc_to_excel.py                      -> Dateiauswahl-Dialog
  python ifc_to_excel.py modell.ifc           -> Ausgabe: modell_export.xlsx neben der IFC-Datei
  python ifc_to_excel.py modell.ifc out.xlsx  -> eigener Ausgabepfad
  Drag-and-drop einer IFC-Datei auf das Skript funktioniert ebenfalls.

Voraussetzung: pip install ifcopenshell pandas openpyxl
"""
import sys
from collections import defaultdict
from pathlib import Path

import ifcopenshell
import ifcopenshell.util.classification as classification_util
import ifcopenshell.util.element as element_util
import ifcopenshell.util.unit as unit_util
import pandas as pd
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo

# Ausgaben mit Sonderzeichen sollen das Skript nie abbrechen
sys.stdout.reconfigure(errors="replace")


# =============================================================================
# Hilfsfunktionen
# =============================================================================

def clean(value):
    """Wert so umwandeln, dass Excel ihn speichern kann (Listen als Text, ohne Steuerzeichen)."""
    if value is None or isinstance(value, (bool, int, float)):
        return value
    if isinstance(value, (list, tuple)):
        value = "; ".join(str(v) for v in value)
    return ILLEGAL_CHARACTERS_RE.sub("", str(value))


def unit_text(unit):
    """Einheit als kurzer Text, z.B. 'm', 'm3' oder 'kg·m^-3'."""
    if unit is None:
        return None
    if unit.is_a("IfcSIUnit"):
        symbol = unit_util.get_unit_symbol(unit)  # '?', wenn kein Kurzzeichen bekannt ist
        return symbol if "?" not in symbol else (unit.Prefix or "") + unit.Name
    if unit.is_a("IfcDerivedUnit"):  # zusammengesetzt, z.B. kg/m3 = kg^1 · m^-3
        parts = []
        for element in unit.Elements:
            text = unit_text(element.Unit)
            if element.Exponent != 1:
                text += f"^{element.Exponent}"
            parts.append(text)
        return "·".join(parts)
    if unit.is_a("IfcMonetaryUnit"):
        return unit.Currency  # z.B. 'CHF'
    return unit.Name  # umgerechnete oder freie Einheit, z.B. 'DEGREE'


def with_unit(column, unit):
    """Spaltenname mit Einheit in eckigen Klammern, z.B. 'NetVolume [m3]'."""
    text = unit_text(unit)
    return f"{column} [{text}]" if text else column


def attribute_unit(entity, attribute, model):
    """Projekteinheit eines Attributs laut IFC-Schema (None, wenn sein Datentyp keine hat).
    Beispiel: XDim ist ein IfcPositiveLengthMeasure -> Längeneinheit des Projekts."""
    declaration = entity.wrapped_data.declaration().as_entity()
    index = declaration.attribute_index(attribute)
    data_type = declaration.attribute_by_index(index).type_of_attribute()
    if hasattr(data_type, "type_of_element"):  # Liste von Werten, z.B. Adresszeilen
        data_type = data_type.type_of_element()
    unit_type = unit_util.get_measure_unit_type(data_type.declared_type().name())
    return unit_util.get_project_unit(model, unit_type, use_cache=True)


def attribute_values(entity, model):
    """Attribute eines IFC-Objekts als Liste von (Attribut, Wert, Einheit).
    Ohne Attribute ohne Wert und ohne Verweise auf andere Objekte (z.B. Geometrie, Adresse)."""
    values = []
    for attribute, value in entity.get_info(recursive=False).items():
        if attribute in ("id", "type") or value is None:
            continue
        if isinstance(value, ifcopenshell.entity_instance):  # Verweis auf ein Objekt
            continue
        if isinstance(value, tuple) and any(isinstance(v, ifcopenshell.entity_instance)
                                            for v in value):  # Liste von Verweisen
            continue
        values.append((attribute, value, attribute_unit(entity, attribute, model)))
    return values


def add_attributes(row, entity, model, prefix=""):
    """Attribute von entity als Spalten 'Attribut [Einheit]' an row anhängen."""
    for attribute, value, unit in attribute_values(entity, model):
        row[with_unit(prefix + attribute, unit)] = clean(value)


def pset_values(obj, model):
    """Psets und Mengen (Qto) von obj als Liste von (Pset, Eigenschaft, Wert, Einheit).
    Bei Bauteilen inkl. der Psets des Typs. Eigenschaften ohne Wert fehlen."""
    values = []
    for pset_name, properties in element_util.get_psets(obj, verbose=True).items():
        for name, info in properties.items():
            if name == "id" or info["value"] is None:  # 'id' ist die Nummer des Psets selbst
                continue
            prop = model.by_id(info["id"])
            unit = unit_util.get_property_unit(prop, model, use_cache=True)  # am Wert oder Projekt
            values.append((pset_name, name, info["value"], unit))
    return values


def add_psets(row, obj, model, prefix=""):
    """Psets und Mengen von obj als Spalten 'Pset.Eigenschaft [Einheit]' an row anhängen."""
    for pset_name, name, value, unit in pset_values(obj, model):
        row[clean(with_unit(f"{prefix}{pset_name}.{name}", unit))] = clean(value)


def material_definitions(obj):
    """Materialzuordnungen (IfcRelAssociatesMaterial) eines Bauteils oder Typs.
    Bei einer LayerSetUsage/ProfileSetUsage wird das zugehörige Set geliefert.
    Zeigen mehrere Zuordnungen auf dasselbe Set, erscheint es nur einmal."""
    result = []
    for rel in obj.HasAssociations:
        if not rel.is_a("IfcRelAssociatesMaterial"):
            continue
        material = rel.RelatingMaterial
        if material.is_a("IfcMaterialLayerSetUsage"):
            material = material.ForLayerSet
        elif material.is_a("IfcMaterialProfileSetUsage"):
            material = material.ForProfileSet
        if material not in result:
            result.append(material)
    return result


def material_parts(material):
    """Teile einer Materialdefinition als Liste von (Teil, Material):
    Einzelmaterial -> [(None, Material)], LayerSet -> [(Layer 1, Material), ...],
    ProfileSet -> [(Profile 1, Material), ...]."""
    if material.is_a("IfcMaterialLayerSet"):
        return [(layer, layer.Material) for layer in material.MaterialLayers]
    if material.is_a("IfcMaterialProfileSet"):
        return [(profile, profile.Material) for profile in material.MaterialProfiles]
    if material.is_a("IfcMaterialConstituentSet"):  # in DTV selten
        return [(part, part.Material) for part in material.MaterialConstituents]
    if material.is_a("IfcMaterialList"):  # veraltet
        return [(None, m) for m in material.Materials]
    return [(None, material)]


def material_name(material):
    """Name eines Materials oder Sets (beim LayerSet heisst das Attribut LayerSetName)."""
    return getattr(material, "Name", None) or getattr(material, "LayerSetName", None)


def classification_text(element):
    """Klassifikationen des Bauteils und seines Typs, z.B. 'Uniformat: C02.01.000 Aussenwand'."""
    texts = []
    for ref in classification_util.get_references(element):
        system = classification_util.get_classification(ref)  # z.B. 'Uniformat'
        system_name = system.Name if system else ""
        texts.append(f"{system_name}: {ref.Identification or ''} {ref.Name or ''}")
    return clean(sorted(texts)) or None


def view_definition(model):
    """MVD aus dem Dateikopf, z.B. 'ViewDefinition [DesignTransferView_V1.0]'."""
    return " ".join(model.header.file_description.description)


# =============================================================================
# Blätter lesen (Reihenfolge wie in der Excel-Datei)
# =============================================================================

def read_header(model):
    """Blatt 'Dateikopf': alle Felder des HEADER-Abschnitts, eine Zeile pro Eintrag."""
    description = model.header.file_description
    file_name = model.header.file_name
    fields = [
        ("FILE_DESCRIPTION", "description", description.description),  # u.a. die MVD
        ("FILE_DESCRIPTION", "implementation_level", description.implementation_level),
        ("FILE_NAME", "name", file_name.name),
        ("FILE_NAME", "time_stamp", file_name.time_stamp),
        ("FILE_NAME", "author", file_name.author),
        ("FILE_NAME", "organization", file_name.organization),
        ("FILE_NAME", "preprocessor_version", file_name.preprocessor_version),
        ("FILE_NAME", "originating_system", file_name.originating_system),
        ("FILE_NAME", "authorization", file_name.authorization),
        ("FILE_SCHEMA", "schema_identifiers", model.header.file_schema.schema_identifiers),
    ]
    rows = []
    for section, field, value in fields:
        entries = list(value) if isinstance(value, (list, tuple)) else [value]
        for entry in entries or [None]:  # leere Liste: Feld trotzdem aufführen
            rows.append({"Abschnitt": section, "Feld": field, "Wert": clean(entry)})
    return rows


def read_project_info(model):
    """Blatt 'Projektinformationen': Projekt, Grundstück und Gebäude, eine Angabe pro Zeile."""
    rows = []
    objects = model.by_type("IfcProject") + model.by_type("IfcSite") + model.by_type("IfcBuilding")
    for obj in objects:
        # alle Angaben als (Quelle, Eigenschaft, Wert, Einheit)
        entries = [("Attribut", a, v, u) for a, v, u in attribute_values(obj, model)]
        address = getattr(obj, "SiteAddress", None) or getattr(obj, "BuildingAddress", None)
        if address:
            entries += [("Adresse", a, v, u) for a, v, u in attribute_values(address, model)]
        entries += pset_values(obj, model)  # Quelle = Name des Psets
        for source, name, value, unit in entries:
            rows.append({
                "Objekt-ID": obj.GlobalId,
                "Objekt": obj.is_a(),
                "Objekt-Name": clean(obj.Name),
                "Quelle": source,
                "Eigenschaft": name,
                "Wert": clean(value),
                "Einheit": unit_text(unit),
            })
    return rows


def read_storeys(model, used_by):
    """Blatt 'Geschosse': jedes IfcBuildingStorey mit Attributen (z.B. Elevation) und Psets."""
    rows = []
    for storey in model.by_type("IfcBuildingStorey"):
        parent = element_util.get_aggregate(storey)  # übergeordnetes Objekt, meist das Gebäude
        row = {
            "Geschoss-ID": storey.GlobalId,
            "Gebäude-ID": parent.GlobalId if parent and parent.is_a("IfcBuilding") else None,
            "Anzahl Bauteile": len(used_by[storey.id()]),
        }
        add_attributes(row, storey, model)
        add_psets(row, storey, model)
        rows.append(row)
    return rows


def read_elements(model, used_by):
    """Blätter 'Elemente' und 'Bauteil_Material'.
    used_by merkt sich, welche Bauteile ein Objekt verwenden (für 'Anzahl Bauteile')."""
    element_rows = []
    material_rows = []
    length_unit = unit_util.get_project_unit(model, "LENGTHUNIT")  # LayerThickness ist eine Länge

    elements = model.by_type("IfcElement")
    for n, element in enumerate(elements, start=1):
        if n % 2000 == 0 or n == len(elements):
            print(f"  {n}/{len(elements)} Elemente gelesen ...")
        if element.is_a("IfcFeatureElementSubtraction"):  # Öffnung/Aussparung: kein Material
            continue

        element_type = element_util.get_type(element)
        parent = element_util.get_aggregate(element)  # übergeordnetes Objekt (bei Teilbauteilen)
        if parent and not parent.is_a("IfcElement"):
            parent = None
        container = element_util.get_container(element)  # räumlicher Container, meist das Geschoss
        storey = container if container and container.is_a("IfcBuildingStorey") else None

        # Material: die Zuordnungen am Bauteil; nur wenn es keine hat, die des Typs
        materials = material_definitions(element)
        source = "Bauteil" if materials else None
        if not materials and element_type:
            materials = material_definitions(element_type)
            source = "Typ" if materials else None
        own_count = len([r for r in element.HasAssociations if r.is_a("IfcRelAssociatesMaterial")])

        # für die Spalten 'Anzahl Bauteile' in den Blättern Typen und Geschosse
        if element_type:
            used_by[element_type.id()].add(element.id())
        if storey:
            used_by[storey.id()].add(element.id())

        row = {"Element-ID": element.GlobalId, "Klasse": element.is_a()}
        add_attributes(row, element, model)  # GlobalId, Name, ObjectType, Tag, PredefinedType ...
        row.update({
            "Typ-ID": element_type.GlobalId if element_type else None,
            "Typ-Name": clean(element_type.Name) if element_type else None,
            "Geschoss-ID": storey.GlobalId if storey else None,
            "Container": clean(container.Name) if container else None,
            "Container-Klasse": container.is_a() if container else None,
            # Achtung Doppelzählung: Bauteil kann aus Teilbauteilen bestehen (z.B. Trägersystem)
            "Teil von Element-ID": parent.GlobalId if parent else None,
            "Anzahl Teile": len(element_util.get_parts(element)),
            "Klassifikation": classification_text(element),
            "Material über": source,  # 'Bauteil' oder 'Typ'
            "Anzahl Materialzuordnungen": own_count,
            "Materialdefinition-Klasse": clean([m.is_a() for m in materials]) or None,
            "Materialdefinition-Name": clean([material_name(m) or "" for m in materials]) or None,
        })
        add_psets(row, element, model)  # inkl. Mengen (Qto) und Psets des Typs
        element_rows.append(row)

        # Bauteil_Material: eine Zeile pro Schicht bzw. Profil (Name und Material nur zum Lesen)
        for material in materials:
            used_by[material.id()].add(element.id())
            for nr, (part, part_material) in enumerate(material_parts(material), start=1):
                if part_material:
                    used_by[part_material.id()].add(element.id())
                material_rows.append({
                    "Element-ID": element.GlobalId,
                    "Name": clean(element.Name),
                    "Nr": nr,  # Position im Set
                    "Materialdefinition-Klasse": material.is_a(),
                    "Layer-ID": part.id() if part and part.is_a("IfcMaterialLayer") else None,
                    "Profile-ID": part.id() if part and part.is_a("IfcMaterialProfile") else None,
                    "Material-ID": part_material.id() if part_material else None,
                    "Material": clean(part_material.Name) if part_material else None,
                    with_unit("LayerThickness", length_unit): getattr(part, "LayerThickness", None),
                    "Fraction": getattr(part, "Fraction", None),
                })
    return element_rows, material_rows


def read_types(model, used_by):
    """Blatt 'Typen': jeder Bauteiltyp mit den Attributen und Psets am Typ selbst.
    Im Blatt 'Elemente' stehen diese Werte zusätzlich bei jedem Bauteil des Typs."""
    rows = []
    for element_type in model.by_type("IfcTypeObject"):
        materials = material_definitions(element_type)
        row = {
            "Typ-ID": element_type.GlobalId,
            "Klasse": element_type.is_a(),  # z.B. IfcWallType
            "Anzahl Bauteile": len(used_by[element_type.id()]),
            "Materialdefinition-Klasse": clean([m.is_a() for m in materials]) or None,
            "Materialdefinition-Name": clean([material_name(m) or "" for m in materials]) or None,
        }
        add_attributes(row, element_type, model)
        add_psets(row, element_type, model)
        rows.append(row)
    return rows


def read_groups(model):
    """Blätter 'Gruppen' und 'Gruppe_Element'. Eine Gruppe (IfcGroup) ist eine frei wählbare
    Sammlung von Objekten; ein Bauteil kann in mehreren Gruppen sein."""
    group_rows = []
    member_rows = []
    for group in model.by_type("IfcGroup"):
        members = []
        for rel in group.IsGroupedBy:  # IfcRelAssignsToGroup
            members.extend(rel.RelatedObjects)
        row = {
            "Gruppe-ID": group.GlobalId,
            "Klasse": group.is_a(),  # IfcGroup oder Unterklasse wie IfcSystem, IfcZone
            "Anzahl Mitglieder": len(members),
        }
        add_attributes(row, group, model)
        add_psets(row, group, model)
        group_rows.append(row)

        for member in members:
            # Element-ID nur für exportierte Bauteile; andere Mitglieder (z.B. Räume) mit GlobalId
            is_element = (member.is_a("IfcElement")
                          and not member.is_a("IfcFeatureElementSubtraction"))
            member_rows.append({
                "Gruppe-ID": group.GlobalId,
                "Element-ID": member.GlobalId if is_element else None,
                "Gruppe": clean(group.Name),
                "Mitglied-Klasse": member.is_a(),
                "Mitglied-GlobalId": member.GlobalId,
                "Mitglied-Name": clean(member.Name),
            })
    return group_rows, member_rows


def read_materials(model, used_by):
    """Blatt 'Materialien': jedes IfcMaterial mit allen Materialeigenschaften."""
    rows = []
    for material in model.by_type("IfcMaterial"):
        row = {"Material-ID": material.id()}
        add_attributes(row, material, model)  # Name, Description, Category
        row["Anzahl Bauteile"] = len(used_by[material.id()])
        add_psets(row, material, model)
        rows.append(row)
    return rows


def read_layers(model, used_by):
    """Blätter 'LayerSets' und 'Layers'."""
    set_rows = []
    layer_rows = []
    for layer_set in model.by_type("IfcMaterialLayerSet"):
        row = {"LayerSet-ID": layer_set.id()}
        add_attributes(row, layer_set, model)  # LayerSetName, Description
        row["Anzahl Layers"] = len(layer_set.MaterialLayers)
        row["Anzahl Bauteile"] = len(used_by[layer_set.id()])
        add_psets(row, layer_set, model)
        set_rows.append(row)

        for nr, layer in enumerate(layer_set.MaterialLayers, start=1):
            material = layer.Material  # kann fehlen, z.B. bei einer Luftschicht
            row = {
                "Layer-ID": layer.id(),
                "LayerSet-ID": layer_set.id(),
                "LayerSetName": clean(layer_set.LayerSetName),  # nur zum Lesen
                "Nr": nr,  # Reihenfolge der Schichten laut IFC
                "Material-ID": material.id() if material else None,
                "Material": clean(material.Name) if material else None,  # nur zum Lesen
            }
            add_attributes(row, layer, model)  # Name, LayerThickness, IsVentilated ...
            add_psets(row, layer, model)
            layer_rows.append(row)
    return set_rows, layer_rows


def read_profiles(model, used_by):
    """Blätter 'ProfileSets' und 'Profiles'."""
    set_rows = []
    profile_rows = []
    for profile_set in model.by_type("IfcMaterialProfileSet"):
        row = {"ProfileSet-ID": profile_set.id()}
        add_attributes(row, profile_set, model)  # Name, Description
        row["Anzahl Profiles"] = len(profile_set.MaterialProfiles)
        row["Anzahl Bauteile"] = len(used_by[profile_set.id()])
        add_psets(row, profile_set, model)
        set_rows.append(row)

        for nr, material_profile in enumerate(profile_set.MaterialProfiles, start=1):
            material = material_profile.Material
            profile = material_profile.Profile  # der Querschnitt (IfcProfileDef)
            row = {
                "Profile-ID": material_profile.id(),
                "ProfileSet-ID": profile_set.id(),
                "ProfileSet-Name": clean(profile_set.Name),  # nur zum Lesen
                "Nr": nr,
                "Material-ID": material.id() if material else None,
                "Material": clean(material.Name) if material else None,  # nur zum Lesen
                "ProfileDef-ID": profile.id(),
                "ProfileDef-Klasse": profile.is_a(),  # z.B. IfcRectangleProfileDef
            }
            add_attributes(row, material_profile, model)  # Name, Category, Priority ...
            add_attributes(row, profile, model, prefix="ProfileDef.")  # z.B. XDim, YDim
            add_psets(row, material_profile, model)
            add_psets(row, profile, model, prefix="ProfileDef.")
            profile_rows.append(row)
    return set_rows, profile_rows


def read_units(model):
    """Blatt 'Einheiten': die Einheiten des Projekts (IfcUnitAssignment)."""
    rows = []
    for unit in model.by_type("IfcProject")[0].UnitsInContext.Units:
        factor = getattr(unit, "ConversionFactor", None)  # nur bei umgerechneten Einheiten
        rows.append({
            "UnitType": getattr(unit, "UnitType", None),  # Geldeinheiten haben keinen UnitType
            "Einheit": unit_text(unit),
            "IFC-Klasse": unit.is_a(),
            "UserDefinedType": getattr(unit, "UserDefinedType", None),
            "ConversionFactor": (f"{factor.ValueComponent.wrappedValue} "
                                 f"{unit_text(factor.UnitComponent)}") if factor else None,
        })
    return rows


# =============================================================================
# Schlüssel für die Verknüpfung (Power BI)
# =============================================================================

# Spalten, die einen Schlüssel enthalten (siehe Übersicht oben)
KEY_COLUMNS = {
    "Element-ID", "Teil von Element-ID", "Geschoss-ID", "Gebäude-ID", "Objekt-ID", "Typ-ID",
    "Gruppe-ID", "Material-ID", "LayerSet-ID", "Layer-ID", "ProfileSet-ID", "Profile-ID",
    "ProfileDef-ID",
}


def add_file_keys(sheets, file_name):
    """Macht die Schlüssel über mehrere IFC-Dateien eindeutig: jede Zeile bekommt vorne die
    Spalte 'Datei', und vor jeden Schlüssel kommt der Dateiname (163 -> 'Modell_A#163')."""
    for rows in sheets.values():
        for i, row in enumerate(rows):
            new_row = {"Datei": file_name}
            for column, value in row.items():
                if column in KEY_COLUMNS and value is not None:
                    value = f"{file_name}#{value}"
                new_row[column] = value
            rows[i] = new_row


# =============================================================================
# Excel schreiben
# =============================================================================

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


def unique_columns(columns):
    """Spaltennamen eindeutig machen, ohne Gross-/Kleinschreibung zu unterscheiden.
    Excel-Tabellen und Power BI halten z.B. 'Is External' und 'IS External' für gleich;
    der zweite Name bekommt deshalb den Zusatz ' (2)'."""
    seen = {}
    result = []
    for column in columns:
        count = seen.get(column.lower(), 0) + 1
        seen[column.lower()] = count
        result.append(column if count == 1 else f"{column} ({count})")
    return result


def write_excel(sheets, out_path):
    """Jedes Blatt als Tabelle in die Excel-Datei schreiben."""
    with pd.ExcelWriter(out_path, engine="openpyxl") as writer:
        for sheet_name, rows in sheets.items():
            if rows:
                table = pd.DataFrame(rows)
            else:
                table = pd.DataFrame({"Hinweis": ["Keine Einträge in dieser IFC-Datei"]})
            table.columns = unique_columns(table.columns)
            table.to_excel(writer, sheet_name=sheet_name, index=False)
            format_sheet(writer.sheets[sheet_name])


# =============================================================================
# Ablauf
# =============================================================================

def pick_file(title, file_type):
    """Datei per Dialog wählen, z.B. file_type=("IFC-Dateien", "*.ifc").
    Gibt "" zurück, wenn der Dialog abgebrochen wird."""
    import tkinter as tk
    from tkinter import filedialog

    root = tk.Tk()
    root.withdraw()
    root.attributes("-topmost", True)
    path = filedialog.askopenfilename(title=title, filetypes=[file_type, ("Alle Dateien", "*.*")])
    root.destroy()
    return path


def read_ifc(ifc_path):
    """IFC-Datei lesen und alle Blätter zurückgeben: {Blattname: Liste von Zeilen}.
    Bricht mit ValueError ab, wenn die Datei kein Design-Transfer-View-Export ist."""
    print(f"Lese {ifc_path.name} ...")
    model = ifcopenshell.open(str(ifc_path))

    # Nur Design-Transfer-View-Exporte verarbeiten
    view = view_definition(model)
    if "DesignTransferView" not in view:
        raise ValueError("Die Datei ist kein Design-Transfer-View-Export (DTV).\n"
                         f"Im Dateikopf steht: {view}")

    # Zuerst die Bauteile lesen, damit used_by für 'Anzahl Bauteile' gefüllt ist
    used_by = defaultdict(set)
    elements, element_materials = read_elements(model, used_by)
    layer_sets, layers = read_layers(model, used_by)
    profile_sets, profiles = read_profiles(model, used_by)
    groups, group_members = read_groups(model)
    sheets = {
        "Dateikopf": read_header(model),
        "Projektinformationen": read_project_info(model),
        "Geschosse": read_storeys(model, used_by),
        "Elemente": elements,
        "Typen": read_types(model, used_by),
        "Gruppen": groups,
        "Gruppe_Element": group_members,
        "Bauteil_Material": element_materials,
        "Materialien": read_materials(model, used_by),
        "LayerSets": layer_sets,
        "Layers": layers,
        "ProfileSets": profile_sets,
        "Profiles": profiles,
        "Einheiten": read_units(model),
    }
    add_file_keys(sheets, ifc_path.stem)
    return sheets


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

    # 2. Daten lesen (nur Design Transfer View)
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
