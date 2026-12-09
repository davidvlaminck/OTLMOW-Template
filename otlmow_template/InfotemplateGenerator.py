from __future__ import annotations

import asyncio
import logging
from pathlib import Path
from typing import ClassVar
from urllib.parse import urlparse

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.worksheet import Worksheet
from otlmow_modelbuilder.SQLDataClasses.OSLOClass import OSLOClass

from otlmow_template.TemplateGeneratorBase import TemplateGeneratorBase


class InfotemplateGenerator(TemplateGeneratorBase):
    """Generates an info template from a subset database.
    
    The info template provides a structural overview of the data model including
    classes, their attributes, and relations. It is intended for documentation
    and information purposes, not for data delivery.
    """
    
    # Feature 3: Generic attribute URIs that get light green background
    GENERIC_ATTRIBUTE_URIS: ClassVar[set[str]] = {
        'https://wegenenverkeer.data.vlaanderen.be/ns/implementatieelement#AIMObject.assetId',
        'https://wegenenverkeer.data.vlaanderen.be/ns/implementatieelement#AIMObject.datumOprichtingObject',
        'https://wegenenverkeer.data.vlaanderen.be/ns/implementatieelement#AIMObject.bestekPostNummer',
        'https://wegenenverkeer.data.vlaanderen.be/ns/implementatieelement#AIMNaamObject.naam',
        'https://wegenenverkeer.data.vlaanderen.be/ns/implementatieelement#AIMDBStatus.isActief',
        'https://wegenenverkeer.data.vlaanderen.be/ns/implementatieelement#AIMToestand.toestand',
        'https://wegenenverkeer.data.vlaanderen.be/ns/implementatieelement#AIMVersie.assetVersie',
        'https://wegenenverkeer.data.vlaanderen.be/ns/implementatieelement#AIMObject.typeURI',
        'https://wegenenverkeer.data.vlaanderen.be/ns/implementatieelement#AIMObject.theoretischeLevensduur',
        'https://wegenenverkeer.data.vlaanderen.be/ns/implementatieelement#AIMObject.standaardBestekPostNummer',
        'https://wegenenverkeer.data.vlaanderen.be/ns/implementatieelement#AIMObject.notitie',
    }
    
    # Lighter green color for generic attributes
    LIGHT_GREEN_COLOR = "C8F7C8"

    # Light blue color for Dtc/Dtu subattribute rows
    LIGHT_BLUE_COLOR = "CFE2F3"

    # TypeLinkTabel item_tabel values that identify a complex (Dtc) or union (Dtu) type.
    # These mirror how the modelbuilder detects Dtc/Dtu via the type links
    # (see DatatypeBuilderFunctions.get_type_link_from_type_uri / get_non_single_field_from_type_uri).
    COMPLEX_TYPE_TABLE = "OSLODatatypeComplex"
    UNION_TYPE_TABLE = "OSLODatatypeUnion"
    
    @staticmethod
    def _is_trusted_codelist_uri(uri: str) -> bool:
        try:
            parsed = urlparse(uri)
            if parsed.scheme != 'https':
                return False
            host = (parsed.hostname or '').lower()
            return host.endswith('wegenenverkeer.be') or host.endswith('vlaanderen.be') or host == 'data.vlaanderen.be'
        except Exception:
            return False

    @staticmethod
    def _escape_formula(value):
        if isinstance(value, str) and value and value[0] in ('=', '+', '-', '@'):
            return "'" + value
        return value
    
    def __init__(self):
        super().__init__()
        # Caches populated while generating a single template. Keyed by type URI.
        self._type_link_cache: dict[str, str | None] = {}
        self._subattribute_cache: dict[str, list[tuple]] = {}

    @staticmethod
    def _reverse_direction(richting: str) -> str:
        """Reverse the direction when viewing a relation from the doel side.
        
        A directed relation (Source -> Destination) becomes Destination -> Source
        when looked at from the doel. Undirected relations stay unchanged.
        """
        if richting == 'Source -> Destination':
            return 'Destination -> Source'
        return richting

    def _filter_concrete_classes_from(self, classes):
        concrete_classes = []
        for cls in classes:
            if getattr(cls, 'abstract', 1) == 0:
                if self._is_relation_class(cls.objectUri):
                    continue
                concrete_classes.append(cls)
        return concrete_classes

    def _build_relation_dict(self, collector=None):
        """Build relation dictionary from OSLORelaties using OSLOCollector.
        
        Only includes relations where both bron and doel are concrete (non-abstract) classes.
        For 'heeftBetrokkene' relations, creates two entries (Feature 2).
        Uses lists to preserve duplicates for heeftBetrokkene.
        Stores direction from database: Unspecified=<===>, Source -> Destination===>.
        Direction is reversed when storing from the doel perspective.
        
        A relation is shown as bidirectional (Unspecified / double arrow) when the same
        relation type exists in both directions between the same two classes, i.e. there
        is both an A -> B and a B -> A record of that type.
        """
        collector = collector if collector is not None else getattr(self, 'collector', None)
        relation_dict = {}
        
        # Build a set of concrete class names for quick lookup
        concrete_class_names = {cls.name for cls in self._filter_concrete_classes_from(collector.classes)}
        
        # Collect unique source relation records (deduped by bron/doel/relatie/richting)
        seen_source_relations = set()
        unique_relations = []
        for relation in collector.relations:
            bron = relation.bron_uri.split("#")[-1].split("/")[-1]
            doel = relation.doel_uri.split("#")[-1].split("/")[-1]
            relatie = relation.objectUri.split("#")[-1]
            richting = relation.richting  # Get direction from database
            
            # Deduplicate identical source relation records
            source_key = (bron, doel, relatie, richting)
            if source_key in seen_source_relations:
                continue
            seen_source_relations.add(source_key)
            unique_relations.append((bron, doel, relatie, richting))
        
        # Build a set of directed relation keys (bron, doel, relatie) for concrete classes,
        # used to detect bidirectional relations (same type both ways).
        directed_keys = set()
        for bron, doel, relatie, _ in unique_relations:
            if bron in concrete_class_names and doel in concrete_class_names:
                directed_keys.add((bron, doel, relatie))
        
        # Use a set to track unique relations for deduplication (except heeftBetrokkene)
        seen_relations = set()
        
        for bron, doel, relatie, richting in unique_relations:
            # Only include relations where both bron and doel are concrete classes
            if not (bron in concrete_class_names and doel in concrete_class_names):
                continue
            
            # A relation is bidirectional when the same type also exists in the
            # opposite direction between the same two classes.
            is_bidirectional = (doel, bron, relatie) in directed_keys
            effective_richting = 'Unspecified' if is_bidirectional else richting
            
            # Add relation from bron perspective (original direction)
            if relatie.lower() == 'heeftbetrokkene':
                # For heeftBetrokkene, allow duplicates
                relation_dict.setdefault(bron, []).append((relatie, doel, effective_richting))
            else:
                rel_key = (bron, relatie, doel)
                if rel_key not in seen_relations:
                    seen_relations.add(rel_key)
                    relation_dict.setdefault(bron, []).append((relatie, doel, effective_richting))
            
            # Also add from doel perspective (direction reversed if directed)
            doel_richting = self._reverse_direction(effective_richting)
            if relatie.lower() == 'heeftbetrokkene':
                relation_dict.setdefault(doel, []).append((relatie, bron, doel_richting))
            else:
                rel_key = (doel, relatie, bron)
                if rel_key not in seen_relations:
                    seen_relations.add(rel_key)
                    relation_dict.setdefault(doel, []).append((relatie, bron, doel_richting))
        
        # Feature 2: Double the 'heeftBetrokkene' relations with specific role types
        for bron, relations in relation_dict.items():
            new_relations = []
            for relatie, doel, richting in relations:
                if relatie.lower() == 'heeftbetrokkene':
                    # First record: HeeftBetrokkene - rol: toezichter
                    new_relations.append(("HeeftBetrokkene - rol: toezichter", doel, richting))
                    # Second record: HeeftBetrokkene - rol: installatieverantwoordelijke
                    new_relations.append(("HeeftBetrokkene - rol: installatieverantwoordelijke", doel, richting))
                else:
                    new_relations.append((relatie, doel, richting))
            relation_dict[bron] = new_relations
        return relation_dict
    
    def _get_attributes_for_class(self, class_uri: str, collector=None) -> list[tuple]:
        """Get attributes for a class from the database (including inherited).

        Returns list of tuples: (label_nl, kardinaliteit_min, kardinaliteit_max, type, attribute_uri, definitie)
        """
        collector = collector if collector is not None else getattr(self, 'collector', None)
        import sqlite3
        conn = sqlite3.connect(collector.path)
        cursor = conn.cursor()

        # Collect class URIs in inheritance chain (current first, then ancestors)
        class_uris = []
        visited = set()
        def add_ancestors(uri):
            if uri in visited:
                return
            visited.add(uri)
            class_uris.append(uri)
            try:
                cursor.execute("SELECT bron_uri FROM OSLOGeneralisaties WHERE doel_uri = ?", (uri,))
                parents = cursor.fetchall()
                for (parent_uri,) in parents:
                    if parent_uri and parent_uri not in visited:
                        add_ancestors(parent_uri)
            except Exception:
                pass
            try:
                cursor.execute("SELECT parent_uri FROM OSLOGeneralisaties WHERE child_uri = ?", (uri,))
                parents = cursor.fetchall()
                for (parent_uri,) in parents:
                    if parent_uri and parent_uri not in visited:
                        add_ancestors(parent_uri)
            except Exception:
                pass

        add_ancestors(class_uri)

        try:
            placeholders = ','.join('?' for _ in class_uris)
            cursor.execute(f"""
                SELECT label_nl, kardinaliteit_min, kardinaliteit_max, type, uri, definition_nl
                FROM OSLOAttributen
                WHERE class_uri IN ({placeholders})
            """, class_uris)
            rows = cursor.fetchall()
            seen_attrs = {}
            for row in rows:
                attr_uri = row[4]
                if attr_uri not in seen_attrs:
                    seen_attrs[attr_uri] = row
            result = [(r[0], r[1], r[2], r[3], r[4], r[5]) for r in seen_attrs.values()]
            conn.close()
            return result
        except sqlite3.OperationalError:
            try:
                placeholders = ','.join('?' for _ in class_uris)
                cursor.execute(f"""
                    SELECT label_nl, kardinaliteit_min, kardinaliteit_max, type, uri, definitie
                    FROM OSLOAttributen
                    WHERE class_uri IN ({placeholders})
                """, class_uris)
                rows = cursor.fetchall()
                seen_attrs = {}
                for row in rows:
                    attr_uri = row[4]
                    if attr_uri not in seen_attrs:
                        seen_attrs[attr_uri] = row
                result = [(r[0], r[1], r[2], r[3], r[4], r[5]) for r in seen_attrs.values()]
                conn.close()
                return result
            except sqlite3.OperationalError:
                placeholders = ','.join('?' for _ in class_uris)
                cursor.execute(f"""
                    SELECT label_nl, kardinaliteit_min, kardinaliteit_max, type, uri
                    FROM OSLOAttributen
                    WHERE class_uri IN ({placeholders})
                """, class_uris)
                rows = cursor.fetchall()
                seen_attrs = {}
                for row in rows:
                    attr_uri = row[4]
                    if attr_uri not in seen_attrs:
                        seen_attrs[attr_uri] = row + (None,)
                result = list(seen_attrs.values())
                conn.close()
                return result

    def _get_codelist_uri_for_type(self, type_uri: str, collector=None) -> str | None:
        """Get the codelist URI for a given enumeration type from OSLOEnumeration table.

        :param type_uri: The type URI (e.g. 'https://...#KlAIMToestand')
        :return: The codelist URI if found, None otherwise
        """
        collector = collector if collector is not None else getattr(self, 'collector', None)
        if not type_uri:
            return None

        import sqlite3
        conn = sqlite3.connect(collector.path)
        cursor = conn.cursor()

        # Extract the type name from URI (e.g. 'KlAIMToestand' from '...#KlAIMToestand')
        type_name = type_uri.split('#')[-1] if '#' in type_uri else type_uri

        # Check if OSLOEnumeration table exists
        cursor.execute("SELECT name FROM sqlite_master WHERE type='table' AND name='OSLOEnumeration'")
        if not cursor.fetchone():
            conn.close()
            return None

        # Query the codelist for this enumeration
        cursor.execute("""
            SELECT codelist
            FROM OSLOEnumeration
            WHERE name = ?
        """, (type_name,))

        row = cursor.fetchone()
        conn.close()

        if row and row[0]:
            return row[0]
        return None

    def _get_type_link_table(self, type_uri: str, collector=None) -> str | None:
        """Return the TypeLinkTabel.item_tabel for a type URI (e.g. OSLODatatypeComplex).

        This is the SQLite equivalent of the modelbuilder type detection: the
        TypeLinkTabel tells us whether a type is a complex (Dtc), union (Dtu),
        enumeration (Kl) or primitive datatype. Returns None when the type is
        unknown or the table is unavailable.
        """
        collector = collector if collector is not None else getattr(self, 'collector', None)
        if not type_uri:
            return None
        if type_uri in self._type_link_cache:
            return self._type_link_cache[type_uri]

        result: str | None = None
        import sqlite3
        try:
            conn = sqlite3.connect(collector.path)
            cursor = conn.cursor()
            cursor.execute("SELECT name FROM sqlite_master WHERE type='table' AND name='TypeLinkTabel'")
            if cursor.fetchone():
                cursor.execute("SELECT item_tabel FROM TypeLinkTabel WHERE item_uri = ?", (type_uri,))
                row = cursor.fetchone()
                if row:
                    result = row[0]
            conn.close()
        except Exception:
            result = None

        self._type_link_cache[type_uri] = result
        return result

    def _is_complex_or_union_type(self, type_uri: str, collector=None) -> bool:
        """Safely detect whether a type URI is a complex (Dtc) or union (Dtu) type.

        Uses the TypeLinkTabel when available and falls back to the '#Dtc'/'#Dtu'
        naming convention (as the modelbuilder does) when no type link exists.
        """
        if not type_uri:
            return False
        table = self._get_type_link_table(type_uri, collector=collector)
        if table is not None:
            return table in (self.COMPLEX_TYPE_TABLE, self.UNION_TYPE_TABLE)
        return '#Dtc' in type_uri or '#Dtu' in type_uri

    def _get_subattributes_for_type(self, type_uri: str, collector=None) -> list[tuple]:
        """Get the subattributes of a complex (Dtc) or union (Dtu) type.

        Returns a list of tuples: (name, kardinaliteit_min, kardinaliteit_max, type, uri, definitie)
        sourced from OSLODatatypeComplexAttributen or OSLODatatypeUnionAttributen.
        Returns an empty list for non-complex/union or unknown types.
        """
        collector = collector if collector is not None else getattr(self, 'collector', None)
        if not type_uri:
            return []
        if type_uri in self._subattribute_cache:
            return self._subattribute_cache[type_uri]

        table = self._get_type_link_table(type_uri, collector=collector)
        if table == self.COMPLEX_TYPE_TABLE:
            attr_table = 'OSLODatatypeComplexAttributen'
        elif table == self.UNION_TYPE_TABLE:
            attr_table = 'OSLODatatypeUnionAttributen'
        elif table is None and '#Dtc' in type_uri:
            attr_table = 'OSLODatatypeComplexAttributen'
        elif table is None and '#Dtu' in type_uri:
            attr_table = 'OSLODatatypeUnionAttributen'
        else:
            self._subattribute_cache[type_uri] = []
            return []

        result: list[tuple] = []
        import sqlite3
        try:
            conn = sqlite3.connect(collector.path)
            cursor = conn.cursor()
            try:
                cursor.execute(
                    f"SELECT name, kardinaliteit_min, kardinaliteit_max, type, uri, definition_nl "
                    f"FROM {attr_table} WHERE class_uri = ?", (type_uri,))
                result = [(r[0], r[1], r[2], r[3], r[4], r[5]) for r in cursor.fetchall()]
            except sqlite3.OperationalError:
                cursor.execute(
                    f"SELECT name, kardinaliteit_min, kardinaliteit_max, type, uri "
                    f"FROM {attr_table} WHERE class_uri = ?", (type_uri,))
                result = [(r[0], r[1], r[2], r[3], r[4], None) for r in cursor.fetchall()]
            conn.close()
        except Exception:
            result = []

        self._subattribute_cache[type_uri] = result
        return result
    
    def _apply_template_layout(self, ws: Worksheet, attribute_count: int, attr_header_row: int, rel_start_row: int, rel_end_row: int, eigenschappen_row: int):
        """Apply standard layout formatting to worksheet."""
        ws.column_dimensions["A"].width = 40
        ws.column_dimensions["B"].width = 12
        ws.column_dimensions["C"].width = 17
        ws.column_dimensions["D"].width = 90
        ws.column_dimensions["E"].width = 35
        ws.column_dimensions["F"].width = 47
        ws.row_dimensions[2].height = 50
        
        bold = Font(bold=True)
        medium_border = Border(
            left=Side(style="medium"),
            right=Side(style="medium"),
            top=Side(style="medium"),
            bottom=Side(style="medium")
        )
        dotted_border = Border(
            left=Side(style="dotted"),
            right=Side(style="dotted"),
            top=Side(style="dotted"),
            bottom=Side(style="dotted")
        )
        yellow_fill = PatternFill(
            fill_type="solid",
            start_color="F4F1DE",
            end_color="F4F1DE"
        )
        
        for cell in ["A1", "A4"]:
            ws[cell].font = bold
            ws[cell].border = medium_border

        # Set the "EIGENSCHAPPEN" header (column A of eigenschappen_row) to bold and medium border
        ws.cell(row=eigenschappen_row, column=1).font = bold
        ws.cell(row=eigenschappen_row, column=1).border = medium_border
        
        # Feature 6: Bold relation headers (row 5)
        for cell in ["A5", "B5", "C5", "D5", "E5", "F5"]:
            ws[cell].font = bold
        
        # Feature 6: Bold attribute headers
        for col in range(1, 7):
            cell = ws.cell(row=attr_header_row, column=col)
            cell.font = bold
        
        last_row = attr_header_row + attribute_count
        for row in range(attr_header_row + 1, last_row + 1):
            for col in range(1, 7):
                cell = ws.cell(row=row, column=col)
                cell.border = dotted_border
                # Only apply yellow fill if not already set (generic attributes get light green)
                if cell.fill.start_color.rgb == '00000000':
                    cell.fill = yellow_fill
                cell.alignment = Alignment(wrapText=True, vertical="top")
        
        # Apply dotted border to relation rows too
        for row in range(rel_start_row, rel_end_row + 1):
            for col in range(1, 7):
                cell = ws.cell(row=row, column=col)
                cell.border = dotted_border
                if cell.fill.start_color.rgb == '00000000':
                    cell.fill = yellow_fill
                cell.alignment = Alignment(wrapText=True, vertical="top")
        
        # Feature 10: Auto-filter on attribute header row
        ws.auto_filter.ref = f"A{attr_header_row}:F{last_row}"
        
        # Data validation for "Wie levert aan?" column (C) - both relations and attributes
        dv = DataValidation(type="list", formula1='"AWV,aannemer"', allow_blank=True)
        dv.error = "Selecteer AWV of aannemer"
        dv.errorTitle = "Ongeldige invoer"
        ws.add_data_validation(dv)
        
        # Apply to relation rows (column C)
        for row in range(rel_start_row, rel_end_row + 1):
            dv.add(ws.cell(row=row, column=3))
        
        # Apply to attribute rows (column C)
        for row in range(attr_header_row + 1, last_row + 1):
            dv.add(ws.cell(row=row, column=3))
        
        # Data validation for "Verplicht ja/nee" column (B) - attribute rows only
        dv_verplicht = DataValidation(type="list", formula1='"ja,nee"', allow_blank=True)
        dv_verplicht.error = "Selecteer ja of nee"
        dv_verplicht.errorTitle = "Ongeldige invoer"
        ws.add_data_validation(dv_verplicht)
        
        # Apply to attribute rows (column B)
        for row in range(attr_header_row + 1, last_row + 1):
            dv_verplicht.add(ws.cell(row=row, column=2))

        # Apply to relation rows (column B) - "Verplicht ja/nee"
        for row in range(rel_start_row, rel_end_row + 1):
            dv_verplicht.add(ws.cell(row=row, column=2))

        # Data validation for "Richting" column (E) - relation rows only
        # Offer the 3 possible direction arrows as a choice list
        dv_richting = DataValidation(
            type="list", formula1='"⇒,⇐,⇔"', allow_blank=True)
        dv_richting.error = "Selecteer een richting: ⇒, ⇐ of ⇔"
        dv_richting.errorTitle = "Ongeldige richting"
        ws.add_data_validation(dv_richting)
        for row in range(rel_start_row, rel_end_row + 1):
            dv_richting.add(ws.cell(row=row, column=5))
    
    def _write_subattribute_rows(self, ws: Worksheet, row: int, type_uri: str, parent_display: str,
                                 collector, light_green_fill, cls, visited: set[str], level: int = 1) -> int:
        """Write one extra line per subattribute of a complex (Dtc) or union (Dtu) type.

        This is additive to the existing attribute loop: the Dtc/Dtu attribute keeps
        its own line and each of its subattributes gets an additional line below it,
        using a dotted display name (e.g. ``asset-id.identificator``). Nested
        Dtc/Dtu subattributes are expanded recursively; ``visited`` guards against
        cyclic type references.

        Each subattribute row is added to an Excel outline group (``outlineLevel``)
        so the parent attribute row shows a collapse/expand control. ``level``
        increases with nesting depth so nested groups nest correctly.
        """
        if type_uri in visited:
            return row
        visited = visited | {type_uri}

        # Collapse this group by default: the parent (summary) row sits just above
        # the first subattribute row. Works for nested groups too.
        ws.row_dimensions[row - 1].collapsed = True

        light_blue_fill = PatternFill(
            fill_type="solid",
            start_color=self.LIGHT_BLUE_COLOR,
            end_color=self.LIGHT_BLUE_COLOR
        )

        for sub in self._get_subattributes_for_type(type_uri, collector=collector):
            sub_name, sub_kard_min, sub_kard_max, sub_type, sub_uri, sub_def = sub
            display_name = f"{parent_display}.{sub_name}"

            ws.cell(row, 1, display_name)

            if sub_uri == 'https://wegenenverkeer.data.vlaanderen.be/ns/implementatieelement#AIMObject.notitie':
                ws.cell(row, 2, "nee")
            elif sub_kard_min == "1":
                ws.cell(row, 2, "ja")
            else:
                ws.cell(row, 2, "nee")

            # Write definition to "Wat?" column (D)
            ws.cell(row, 4, self._escape_formula(sub_def) if sub_def is not None else "")

            # Default 'aannemer' in "Wie levert aan?" column (C)
            ws.cell(row, 3, 'aannemer')

            # Handle datatype in Formaat/Opmaak/naamconventie (col E)
            sub_datatype_clean = ''
            cell_e = None
            if sub_type:
                sub_datatype_clean = sub_type.split("#")[-1]
                cell_e = ws.cell(row, 5, sub_datatype_clean)

            # Keuzelijst/codelist: add clickable hyperlink
            if sub_datatype_clean.startswith('Kl'):
                codelist_uri = self._get_codelist_uri_for_type(sub_type, collector=collector)
                if codelist_uri and self._is_trusted_codelist_uri(codelist_uri):
                    cell_e.value = sub_datatype_clean
                    cell_e.hyperlink = codelist_uri

            # Subattributes get a light blue background
            for col in range(1, 7):
                ws.cell(row, col).fill = light_blue_fill

            # Group this subattribute under its parent attribute (Excel outline)
            # and hide it by default so the group starts collapsed.
            ws.row_dimensions[row].outlineLevel = level
            ws.row_dimensions[row].hidden = True

            row += 1

            if self._is_complex_or_union_type(sub_type, collector=collector):
                row = self._write_subattribute_rows(
                    ws, row, sub_type, display_name, collector, light_green_fill, cls, visited, level + 1)

        return row

    def _create_worksheet_for_class(self, wb: Workbook, cls: OSLOClass, relation_dict, collector) -> Worksheet:
        """Create a worksheet for a single class."""
        object_name = cls.name
        description = cls.definition
        
        ws = wb.create_sheet(title=object_name[:31])

        # Place the outline summary (collapse control) above the detail rows so the
        # parent attribute row is the toggle for its grouped subattributes.
        ws.sheet_properties.outlinePr.summaryBelow = False
        
        # Fixed structure
        ws["A1"] = "BESCHRIJVING"
        if description:
            ws.merge_cells("A2:F2")
            ws["A2"] = self._escape_formula(description)
            ws["A2"].alignment = Alignment(wrap_text=True, vertical="top")
        
        ws["A4"] = "RELATIES"
        
        # Relations headers: A=Relatie Met, B=Verplicht y/n, C=Wie levert aan?, D=Type Relatie, E=Richting, F=Opmerkingen
        ws["A5"] = "Relatie Met"
        ws["B5"] = "Verplicht ja/nee"
        ws["C5"] = "Wie levert aan?"
        ws["D5"] = "Type Relatie"
        ws["E5"] = "Richting"
        ws["F5"] = "Opmerkingen"
        

        
        # Relations
        relaties = sorted(relation_dict.get(object_name, []),
                         key=lambda x: (x[1].lower(), x[0].lower(), x[2]))
        rel_start_row = 6
        rel_end_row = rel_start_row + len(relaties) - 1  # if len(relaties)==0, then rel_end_row=5

        # Write relations: A=Relatie Met, D=Type Relatie, E=Richting
        relation_row = rel_start_row
        for relatie_type, relatie_met, richting in relaties:
            ws.cell(relation_row, 1, relatie_met)      # A = Relatie Met
            ws.cell(relation_row, 4, relatie_type)      # D = Type Relatie
            # Feature 11: Column E is now "Richting" with direction indicators from database
            # Unspecified = ⇔ (undirected), Source -> Destination = ⇒ (directed from bron to doel),
            # Destination -> Source = ⇐ (directed from doel to bron, shown on doel side)
            # Using Unicode arrows to avoid Excel/LibreOffice formula interpretation issues
            if richting == 'Source -> Destination':
                richting_symbol = "⇒"
            elif richting == 'Destination -> Source':
                richting_symbol = "⇐"
            else:
                richting_symbol = "⇔"
            ws.cell(relation_row, 5, richting_symbol)   # E = Richting
            # Feature 4: Default 'aannemer' in "Wie levert aan?" column (C)
            ws.cell(relation_row, 3, 'aannemer')
            # B = Verplicht ja/nee (leave empty for relations)
            relation_row += 1

        # Reserve minimum space for relation table (like original code with max_rel_rows=7)
        # This ensures attributes don't start too early when there are few relations
        min_rel_end_row = 12  # rows 6-12 reserved for relation data (7 rows)
        relation_table_last_row = max(rel_end_row, min_rel_end_row)  # header is at row 5, data rows from 6 to relation_table_last_row
        # Two empty rows after the relation table
        eigenschappen_row = relation_table_last_row + 3
        attr_header_row = eigenschappen_row + 1
        attribuut_start = eigenschappen_row + 2

        # Set the "EIGENSCHAPPEN" header
        ws.cell(row=eigenschappen_row, column=1, value="EIGENSCHAPPEN")
        # Set attribute headers
        ws.cell(row=attr_header_row, column=1, value="Attribuutnaam")
        ws.cell(row=attr_header_row, column=2, value="Verplicht ja/nee")
        ws.cell(row=attr_header_row, column=3, value="Wie levert aan?")
        ws.cell(row=attr_header_row, column=4, value="Wat?")
        ws.cell(row=attr_header_row, column=5, value="Formaat/Opmaak/naamconventie")
        ws.cell(row=attr_header_row, column=6, value="Opmerkingen")
        
        # Feature 3: Light green fill for generic attributes
        light_green_fill = PatternFill(
            fill_type="solid",
            start_color=self.LIGHT_GREEN_COLOR,
            end_color=self.LIGHT_GREEN_COLOR
        )
        
        # Attributes - get all attributes first, then sort: generic first (alphabetically), then non-generic (alphabetically)
        attributes = self._get_attributes_for_class(cls.objectUri, collector=collector)
        
        # Sort: generic attributes first (by name), then non-generic (by name)
        generic_attrs = []
        non_generic_attrs = []
        for attr in attributes:
            attribuut, kard_min, kard_max, datatype, attr_uri, definitie = attr
            if attr_uri in self.GENERIC_ATTRIBUTE_URIS:
                generic_attrs.append(attr)
            else:
                non_generic_attrs.append(attr)
        
        generic_attrs.sort(key=lambda x: x[0].lower())  # Sort by attribute name
        non_generic_attrs.sort(key=lambda x: x[0].lower())
        
        sorted_attributes = generic_attrs + non_generic_attrs

        attribuut_start = eigenschappen_row + 2
        current_row = attribuut_start

        for attribuut, kard_min, kard_max, datatype, attr_uri, definitie in sorted_attributes:
            ws.cell(current_row, 1, attribuut)

            if attr_uri == 'https://wegenenverkeer.data.vlaanderen.be/ns/implementatieelement#AIMObject.notitie':
                ws.cell(current_row, 2, "nee")
            elif kard_min == "1":
                ws.cell(current_row, 2, "ja")
            else:
                ws.cell(current_row, 2, "nee")

            # Write definition to "Wat?" column (D)
            ws.cell(current_row, 4, self._escape_formula(definitie) if definitie is not None else "")

            # Feature 4: Default 'aannemer' in "Wie levert aan?" column (C)
            ws.cell(current_row, 3, 'aannemer')

            # Special opmerkingen for certain attributes
            attr_lower = attribuut.lower()
            if attr_lower == 'is actief':
                ws.cell(current_row, 6, "Moet TRUE zijn, behalve wanneer het asset uit de databank verwijderd moet worden")
            elif attr_lower == 'toestand' or attr_lower == 'aim-toestand':
                ws.cell(current_row, 6, "Is bijna altijd 'in-gebruik'")

            # Handle datatype in Formaat/Opmaak/naamconventie (col E)
            if datatype:
                datatype_clean = datatype.split("#")[-1]
                cell_e = ws.cell(current_row, 5, datatype_clean)

            # Feature 8: If type starts with 'Kl' (keuzelijst/codelist), add clickable hyperlink
            if datatype_clean.startswith('Kl'):
                codelist_uri = self._get_codelist_uri_for_type(datatype, collector=collector)
                if codelist_uri and self._is_trusted_codelist_uri(codelist_uri):
                    # Create a clickable hyperlink with display text = datatype name
                    cell_e.value = datatype_clean
                    cell_e.hyperlink = codelist_uri

            # Feature 5: TypeURI in opmerkingen for typeURI attribute only
            if attribuut.lower() == 'type uri':
                # Get the class typeURI
                class_typeuri = cls.objectUri
                ws.cell(current_row, 6, f"typeURI: {class_typeuri}")

            # Feature 3: Apply light green fill for generic attributes
            if attr_uri in self.GENERIC_ATTRIBUTE_URIS:
                for col in range(1, 7):
                    cell = ws.cell(current_row, col)
                    cell.fill = light_green_fill
                    cell.border = Border(
                        left=Side(style="dotted"),
                        right=Side(style="dotted"),
                        top=Side(style="dotted"),
                        bottom=Side(style="dotted")
                    )

            current_row += 1

            # Dtc/Dtu attributes keep their own line and get one extra line per subattribute.
            if self._is_complex_or_union_type(datatype, collector=collector):
                current_row = self._write_subattribute_rows(
                    ws, current_row, datatype, attribuut, collector, light_green_fill, cls, visited=set())

        attribute_count = current_row - attribuut_start
        
        self._apply_template_layout(ws, attribute_count, attr_header_row, rel_start_row, rel_end_row, eigenschappen_row)
        
        return ws
    
    def generate_infotemplate_from_subset(
            self,
            subset_path: Path,
            template_file_path: Path,
            model_directory: Path | None = None):
        """Generate an info template from a subset file.
        
        :param subset_path: Path to the subset file
        :param template_file_path: Path to where the template file should be created
        :param model_directory: Path to the model directory (optional)
        """
        collector = self._load_collector_from_subset_path(subset_path)
        self.collector = collector
        self._type_link_cache.clear()
        self._subattribute_cache.clear()
        relation_dict = self._build_relation_dict(collector)
        
        concrete_classes = self._filter_concrete_classes_from(collector.classes)
        # Feature 12: Sort sheets alphabetically by class name
        concrete_classes.sort(key=lambda cls: cls.name)

        if not concrete_classes:
            logging.info("Geen concrete klassen gevonden in deze subset")
            return
        
        wb = Workbook()
        wb.remove(wb.active)
        
        for cls in concrete_classes:
            logging.info(f"Verwerken: {cls.name}")
            self._create_worksheet_for_class(wb, cls, relation_dict, collector)
        
        tmp_path = template_file_path.with_name(template_file_path.stem + ".tmp" + template_file_path.suffix)
        wb.save(tmp_path)
        import os
        os.replace(tmp_path, template_file_path)
        logging.info("")
        logging.info("=" * 40)
        logging.info("KLAAR")
        logging.info(template_file_path)
        logging.info("=" * 40)
    
    async def generate_infotemplate_from_subset_async(
            self,
            subset_path: Path,
            template_file_path: Path,
            model_directory: Path | None = None):
        """Async version of generate_infotemplate_from_subset."""
        collector = await self._load_collector_async(subset_path)
        self.collector = collector
        self._type_link_cache.clear()
        self._subattribute_cache.clear()
        await asyncio.sleep(0)
        relation_dict = self._build_relation_dict(collector)
        await asyncio.sleep(0)
        
        concrete_classes = self._filter_concrete_classes_from(collector.classes)
        # Feature 12: Sort sheets alphabetically by class name
        concrete_classes.sort(key=lambda cls: cls.name)

        if not concrete_classes:
            logging.info("Geen concrete klassen gevonden in deze subset")
            return
        
        wb = Workbook()
        wb.remove(wb.active)
        
        for cls in concrete_classes:
            logging.info(f"Verwerken: {cls.name}")
            self._create_worksheet_for_class(wb, cls, relation_dict, collector)
            await asyncio.sleep(0)
        
        await asyncio.sleep(0)
        tmp_path = template_file_path.with_name(template_file_path.stem + ".tmp" + template_file_path.suffix)
        wb.save(tmp_path)
        import os
        os.replace(tmp_path, template_file_path)
        await asyncio.sleep(0)
        logging.info("")
        logging.info("=" * 40)
        logging.info("KLAAR")
        logging.info(template_file_path)
        logging.info("=" * 40)