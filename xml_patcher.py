"""
Parcheador Quirúrgico OpenXML (zipfile + lxml) para Excel (.xlsx / .xlsm).

Garantías técnicas:
  1. Preserva BYTE POR BYTE: xl/connections.xml, xl/queryTables/*, customXml/* (Power Query),
     xl/vbaProject.bin (macros), xl/metadata.xml (matrices dinámicas FILTER/UNIQUE),
     xl/media/* (logos), xl/drawings/*, xl/slicers/*, xl/pivotTables/*, xl/charts/*,
     xl/printerSettings/* y todos los nodos <extLst> (x14:dataValidations).
  2. Parchea únicamente las celdas de fórmulas explícitamente autorizadas por el usuario.
  3. Aplica la paleta corporativa EXCLUSIVAMENTE en hojas de datos (BD, BD_REPORTE,
     BD_FILTRADA, FILTROS), respetando 100% el diseño original de FORMATO y preservando
     los formatos numéricos (fechas, horas, porcentajes) de cada celda.
  4. Fuerza recálculo limpio al abrir en Excel (fullCalcOnLoad="1") eliminando calcChain obsoleto.
"""

from __future__ import annotations

import io
import re
import zipfile
from typing import Any, Dict, List, Optional, Set, Tuple
from lxml import etree

from palette import CORPORATE_PALETTE
from auditor import AuditReport, Finding

NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS_CT = "http://schemas.openxmlformats.org/package/2006/content-types"
NS_PKG_REL = "http://schemas.openxmlformats.org/package/2006/relationships"


def _col_to_num(col_str: str) -> int:
    n = 0
    for ch in col_str.upper():
        n = n * 26 + (ord(ch) - ord("A") + 1)
    return n


def _split_coord(coord: str) -> Tuple[str, int, int]:
    m = re.match(r"^([A-Za-z]+)(\d+)$", coord.strip())
    if not m:
        raise ValueError(f"Coordenada inválida: {coord}")
    col_str = m.group(1).upper()
    row_num = int(m.group(2))
    return col_str, _col_to_num(col_str), row_num


def _get_sheet_xml_map(z: zipfile.ZipFile) -> Dict[str, str]:
    """Mapea nombre_de_hoja -> ruta dentro del ZIP (ej. 'xl/worksheets/sheet4.xml')."""
    wb_root = etree.fromstring(z.read("xl/workbook.xml"))
    rels_root = etree.fromstring(z.read("xl/_rels/workbook.xml.rels"))

    rid_to_target: Dict[str, str] = {}
    for rel in rels_root:
        rid = rel.attrib.get("Id")
        tgt = rel.attrib.get("Target", "")
        if rid:
            tgt_clean = tgt.lstrip("/")
            if not tgt_clean.startswith("xl/"):
                tgt_clean = "xl/" + tgt_clean
            rid_to_target[rid] = tgt_clean

    sheet_map: Dict[str, str] = {}
    for sh in wb_root.findall(f".//{{{NS_MAIN}}}sheet"):
        name = sh.attrib.get("name")
        rid = sh.attrib.get(f"{{{NS_REL}}}id")
        if name and rid in rid_to_target:
            sheet_map[name] = rid_to_target[rid]

    return sheet_map


def _find_or_create_cell(sheet_data: etree._Element, coord: str) -> etree._Element:
    """Encuentra el elemento <c r='coord'> o lo crea en posición ordenada de fila y columna."""
    _, col_idx, row_num = _split_coord(coord)
    row_tag = f"{{{NS_MAIN}}}row"
    c_tag = f"{{{NS_MAIN}}}c"

    target_row = None
    insert_row_pos = None
    rows = sheet_data.findall(row_tag)
    for i, r_el in enumerate(rows):
        rn = int(r_el.attrib.get("r", "0"))
        if rn == row_num:
            target_row = r_el
            break
        elif rn > row_num:
            insert_row_pos = i
            break

    if target_row is None:
        target_row = etree.Element(row_tag, r=str(row_num))
        if insert_row_pos is not None:
            sheet_data.insert(insert_row_pos, target_row)
        else:
            sheet_data.append(target_row)

    cells = target_row.findall(c_tag)
    insert_c_pos = None
    for i, c_el in enumerate(cells):
        c_ref = c_el.attrib.get("r", "")
        if c_ref.upper() == coord.upper():
            return c_el
        _, c_idx, _ = _split_coord(c_ref)
        if c_idx > col_idx:
            insert_c_pos = i
            break

    new_c = etree.Element(c_tag, r=coord.upper())
    if insert_c_pos is not None:
        target_row.insert(insert_c_pos, new_c)
    else:
        target_row.append(new_c)
    return new_c


def _patch_cell_formula(sheet_root: etree._Element, coord: str, new_formula: str, is_dynamic_array: bool = False) -> None:
    """
    Reemplaza o inserta la fórmula en <c r='coord'> de forma segura OpenXML.
    Preserva atributos de estilo (s) y metadatos de matriz dinámica (cm) si existían.
    """
    sheet_data = sheet_root.find(f"{{{NS_MAIN}}}sheetData")
    if sheet_data is None:
        return

    c_el = _find_or_create_cell(sheet_data, coord)
    f_tag = f"{{{NS_MAIN}}}f"
    v_tag = f"{{{NS_MAIN}}}v"
    is_tag = f"{{{NS_MAIN}}}is"

    clean_formula = new_formula.strip()
    if clean_formula.startswith("="):
        clean_formula = clean_formula[1:]

    old_f = c_el.find(f_tag)
    old_f_attrib = dict(old_f.attrib) if old_f is not None else {}

    # Limpiar hijos <f>, <v>, <is> obsoletos
    for child_tag in (f_tag, v_tag, is_tag):
        el = c_el.find(child_tag)
        if el is not None:
            c_el.remove(el)

    # Limpiar tipo de dato cacheado (t="str", t="e", t="s", t="inlineStr") para que Excel recalcule limpio
    if "t" in c_el.attrib:
        del c_el.attrib["t"]

    new_f_el = etree.Element(f_tag)

    # Si era fórmula de matriz dinámica (FILTER/UNIQUE), conservar t="array" y ref original
    if is_dynamic_array or old_f_attrib.get("t") == "array":
        new_f_el.attrib["t"] = "array"
        if "ref" in old_f_attrib:
            new_f_el.attrib["ref"] = old_f_attrib["ref"]
        else:
            new_f_el.attrib["ref"] = coord.upper()
        for k in ("aca", "ca"):
            if k in old_f_attrib:
                new_f_el.attrib[k] = old_f_attrib[k]
    # Nunca dejar un atributo t="shared" huérfano al sobrescribir una celda individual
    new_f_el.text = clean_formula
    c_el.insert(0, new_f_el)


class StyleRegistry:
    """
    Anexa estilos corporativos a xl/styles.xml SIN alterar ningún índice existente
    (así FORMATO y todas las hojas existentes conservan su apariencia exacta).
    """

    def __init__(self, styles_xml_bytes: bytes):
        self.root = etree.fromstring(styles_xml_bytes)
        self.fonts = self._ensure_container("fonts")
        self.fills = self._ensure_container("fills")
        self.borders = self._ensure_container("borders")
        self.cellXfs = self._ensure_container("cellXfs")

        # Mapa de numFmtId original de cada xf existente
        self.orig_numfmt: Dict[int, str] = {}
        self.orig_align: Dict[int, Optional[etree._Element]] = {}
        for idx, xf in enumerate(self.cellXfs.findall(f"{{{NS_MAIN}}}xf")):
            self.orig_numfmt[idx] = xf.attrib.get("numFmtId", "0")
            al = xf.find(f"{{{NS_MAIN}}}alignment")
            self.orig_align[idx] = al

        # Registrar paleta corporativa
        self.font_header_white = self._add_font(bold=True, color_rgb=CORPORATE_PALETTE["header_odbc_fg"], size="10")
        self.font_key_dark = self._add_font(bold=True, color_rgb=CORPORATE_PALETTE["filter_key_fg"], size="10")
        self.font_body_dark = self._add_font(bold=False, color_rgb=CORPORATE_PALETTE["text_dark"], size="10")

        self.fill_odbc = self._add_solid_fill(CORPORATE_PALETTE["header_odbc_bg"])
        self.fill_calc = self._add_solid_fill(CORPORATE_PALETTE["header_calc_bg"])
        self.fill_aux = self._add_solid_fill(CORPORATE_PALETTE["header_aux_bg"])
        self.fill_key = self._add_solid_fill(CORPORATE_PALETTE["filter_key_bg"])
        self.fill_zebra = self._add_solid_fill(CORPORATE_PALETTE["zebra_even_bg"])
        self.fill_white = self._add_solid_fill(CORPORATE_PALETTE["zebra_odd_bg"])

        self.border_soft = self._add_thin_border(CORPORATE_PALETTE["border_soft"])

        # Cache de cellXfs creados: (role_name, numFmtId) -> xf_index
        self._xf_cache: Dict[Tuple[str, str], int] = {}

    def _ensure_container(self, tag: str) -> etree._Element:
        el = self.root.find(f"{{{NS_MAIN}}}{tag}")
        if el is None:
            el = etree.SubElement(self.root, f"{{{NS_MAIN}}}{tag}", count="0")
        return el

    def _add_font(self, bold: bool, color_rgb: str, size: str = "10", name: str = "Calibri") -> int:
        f_el = etree.SubElement(self.fonts, f"{{{NS_MAIN}}}font")
        if bold:
            etree.SubElement(f_el, f"{{{NS_MAIN}}}b")
        etree.SubElement(f_el, f"{{{NS_MAIN}}}sz", val=size)
        etree.SubElement(f_el, f"{{{NS_MAIN}}}color", rgb="FF" + color_rgb.upper())
        etree.SubElement(f_el, f"{{{NS_MAIN}}}name", val=name)
        idx = len(self.fonts) - 1
        self.fonts.attrib["count"] = str(len(self.fonts))
        return idx

    def _add_solid_fill(self, bg_rgb: str) -> int:
        fill_el = etree.SubElement(self.fills, f"{{{NS_MAIN}}}fill")
        pf = etree.SubElement(fill_el, f"{{{NS_MAIN}}}patternFill", patternType="solid")
        etree.SubElement(pf, f"{{{NS_MAIN}}}fgColor", rgb="FF" + bg_rgb.upper())
        etree.SubElement(pf, f"{{{NS_MAIN}}}bgColor", indexed="64")
        idx = len(self.fills) - 1
        self.fills.attrib["count"] = str(len(self.fills))
        return idx

    def _add_thin_border(self, color_rgb: str) -> int:
        b_el = etree.SubElement(self.borders, f"{{{NS_MAIN}}}border")
        for side in ("left", "right", "top", "bottom"):
            s_el = etree.SubElement(b_el, f"{{{NS_MAIN}}}{side}", style="thin")
            etree.SubElement(s_el, f"{{{NS_MAIN}}}color", rgb="FF" + color_rgb.upper())
        etree.SubElement(b_el, f"{{{NS_MAIN}}}diagonal")
        idx = len(self.borders) - 1
        self.borders.attrib["count"] = str(len(self.borders))
        return idx

    def get_xf(self, role: str, orig_style_idx: Optional[int] = None) -> int:
        num_fmt = self.orig_numfmt.get(orig_style_idx, "0") if orig_style_idx is not None else "0"
        cache_key = (role, num_fmt)
        if cache_key in self._xf_cache:
            return self._xf_cache[cache_key]

        if role == "header_odbc":
            font_id, fill_id, align_h, wrap = self.font_header_white, self.fill_odbc, "center", "1"
        elif role == "header_calc":
            font_id, fill_id, align_h, wrap = self.font_header_white, self.fill_calc, "center", "1"
        elif role == "header_aux":
            font_id, fill_id, align_h, wrap = self.font_header_white, self.fill_aux, "center", "1"
        elif role == "filter_key":
            font_id, fill_id, align_h, wrap = self.font_key_dark, self.fill_key, "left", "0"
        elif role == "zebra_even":
            font_id, fill_id, align_h, wrap = self.font_body_dark, self.fill_zebra, None, "0"
        else:  # zebra_odd
            font_id, fill_id, align_h, wrap = self.font_body_dark, self.fill_white, None, "0"

        xf = etree.SubElement(
            self.cellXfs,
            f"{{{NS_MAIN}}}xf",
            numFmtId=str(num_fmt),
            fontId=str(font_id),
            fillId=str(fill_id),
            borderId=str(self.border_soft),
            xfId="0",
            applyFont="1",
            applyFill="1",
            applyBorder="1",
        )
        if num_fmt != "0":
            xf.attrib["applyNumberFormat"] = "1"
        if align_h is not None:
            xf.attrib["applyAlignment"] = "1"
            al_attrib = {"horizontal": align_h, "vertical": "center"}
            if wrap == "1":
                al_attrib["wrapText"] = "1"
            etree.SubElement(xf, f"{{{NS_MAIN}}}alignment", **al_attrib)

        idx = len(self.cellXfs) - 1
        self.cellXfs.attrib["count"] = str(len(self.cellXfs))
        self._xf_cache[cache_key] = idx
        return idx

    def to_bytes(self) -> bytes:
        return etree.tostring(self.root, xml_declaration=True, encoding="UTF-8", standalone=True)


def _apply_corporate_style_to_data_sheet(
    sheet_root: etree._Element,
    style_reg: StyleRegistry,
    role_type: str,
    calc_cols: Optional[Set[int]] = None,
) -> int:
    """
    Aplica la paleta corporativa a hojas de datos:
      - 'bd_raw' / 'bd_reporte': Fila 1 encabezados (Verde Agro ODBC / Azul Pizarra calculadas),
        Filas 2..N cebra conservando numFmtId.
      - 'bd_filtrada': Fila 1 celda clave (Verde Menta), Fila 3 encabezados (Verde Salvia),
        Filas 4..N cebra conservando numFmtId.
      - 'filtros': Encabezados en Verde Salvia y celdas de selección/clave en Verde Menta.
    Retorna la cantidad de celdas estilizadas.
    """
    sheet_data = sheet_root.find(f"{{{NS_MAIN}}}sheetData")
    if sheet_data is None:
        return 0

    calc_cols = calc_cols or set()
    styled = 0
    row_tag = f"{{{NS_MAIN}}}row"
    c_tag = f"{{{NS_MAIN}}}c"

    for r_el in sheet_data.findall(row_tag):
        rn = int(r_el.attrib.get("r", "0"))
        for c_el in r_el.findall(c_tag):
            coord = c_el.attrib.get("r", "")
            if not coord:
                continue
            _, col_idx, _ = _split_coord(coord)
            orig_s = int(c_el.attrib["s"]) if "s" in c_el.attrib and c_el.attrib["s"].isdigit() else None

            if role_type in ("bd_raw", "bd_reporte"):
                if rn == 1:
                    role = "header_calc" if col_idx in calc_cols else "header_odbc"
                    c_el.attrib["s"] = str(style_reg.get_xf(role, orig_s))
                    styled += 1
                elif rn >= 2:
                    role = "zebra_even" if (rn % 2 == 0) else "zebra_odd"
                    c_el.attrib["s"] = str(style_reg.get_xf(role, orig_s))
                    styled += 1

            elif role_type == "bd_filtrada":
                if rn == 1 and (c_el.find(f"{{{NS_MAIN}}}f") is not None or c_el.find(f"{{{NS_MAIN}}}v") is not None):
                    c_el.attrib["s"] = str(style_reg.get_xf("filter_key", orig_s))
                    styled += 1
                elif rn == 3:
                    c_el.attrib["s"] = str(style_reg.get_xf("header_aux", orig_s))
                    styled += 1
                elif rn >= 4:
                    role = "zebra_even" if (rn % 2 == 0) else "zebra_odd"
                    c_el.attrib["s"] = str(style_reg.get_xf(role, orig_s))
                    styled += 1

            elif role_type == "filtros":
                has_formula = c_el.find(f"{{{NS_MAIN}}}f") is not None
                has_val = c_el.find(f"{{{NS_MAIN}}}v") is not None
                if not has_formula and not has_val:
                    continue
                if rn in (1, 2, 3, 6) and not has_formula:
                    c_el.attrib["s"] = str(style_reg.get_xf("header_aux", orig_s))
                    styled += 1
                elif rn in (2, 4) and not has_formula:
                    c_el.attrib["s"] = str(style_reg.get_xf("filter_key", orig_s))
                    styled += 1
                else:
                    role = "zebra_even" if (rn % 2 == 0) else "zebra_odd"
                    c_el.attrib["s"] = str(style_reg.get_xf(role, orig_s))
                    styled += 1

    return styled


def patch_workbook_surgically(
    original_bytes: bytes,
    report: AuditReport,
    authorized_findings: List[Finding],
    apply_corporate_style: bool = True,
) -> Tuple[bytes, Dict[str, Any]]:
    """
    Aplica las correcciones autorizadas y el formato corporativo (solo en hojas de datos)
    manteniendo intactas todas las conexiones ODBC, Power Query, macros VBA, metadatos
    de matrices dinámicas, logos y validaciones x14.
    """
    in_buf = io.BytesIO(original_bytes)
    out_buf = io.BytesIO()

    summary: Dict[str, Any] = {
        "formulas_parcheadas": 0,
        "celdas_estilizadas": 0,
        "hojas_estilizadas": [],
        "formato_intacto": True,
        "errores_parcheo": [],
    }

    with zipfile.ZipFile(in_buf, "r") as zin:
        sheet_map = _get_sheet_xml_map(zin)

        # Agrupar parches por hoja
        patches_by_sheet: Dict[str, List[Finding]] = {}
        for f in authorized_findings:
            if f.auto_reparable and f.formula_propuesta and f.hoja in sheet_map:
                patches_by_sheet.setdefault(f.hoja, []).append(f)

        # Determinar hojas a estilizar (NUNCA FORMATO ni auxiliares con tablas dinámicas)
        style_targets: Dict[str, str] = {}
        if apply_corporate_style:
            if report.roles.bd_raw and report.roles.bd_raw in sheet_map:
                style_targets[report.roles.bd_raw] = "bd_raw"
            if report.roles.bd_reporte and report.roles.bd_reporte in sheet_map:
                style_targets[report.roles.bd_reporte] = "bd_reporte"
            if report.roles.bd_filtrada and report.roles.bd_filtrada in sheet_map:
                style_targets[report.roles.bd_filtrada] = "bd_filtrada"
            if report.roles.filtros and report.roles.filtros in sheet_map:
                style_targets[report.roles.filtros] = "filtros"

        modified_files: Dict[str, bytes] = {}
        style_reg: Optional[StyleRegistry] = None
        if style_targets and "xl/styles.xml" in zin.namelist():
            style_reg = StyleRegistry(zin.read("xl/styles.xml"))

        # Procesar hojas modificadas (fórmulas y/o estilo corporativo)
        all_touched_sheets = set(patches_by_sheet.keys()) | set(style_targets.keys())
        for sname in all_touched_sheets:
            xml_path = sheet_map[sname]
            sheet_root = etree.fromstring(zin.read(xml_path))

            # 1. Parchear fórmulas autorizadas
            for f in patches_by_sheet.get(sname, []):
                try:
                    _patch_cell_formula(sheet_root, f.celda, f.formula_propuesta, is_dynamic_array=f.es_array_dinamico)
                    summary["formulas_parcheadas"] += 1
                except Exception as exc:
                    summary["errores_parcheo"].append(f"{sname}!{f.celda}: {exc}")

            # 2. Aplicar paleta corporativa SOLO a hojas de datos (NUNCA a FORMATO)
            if sname in style_targets and style_reg is not None:
                calc_cols = set(report.calc_columns_by_sheet.get(sname, []))
                cnt = _apply_corporate_style_to_data_sheet(sheet_root, style_reg, style_targets[sname], calc_cols)
                summary["celdas_estilizadas"] += cnt
                summary["hojas_estilizadas"].append(sname)

            modified_files[xml_path] = etree.tostring(
                sheet_root, xml_declaration=True, encoding="UTF-8", standalone=True
            )

        if style_reg is not None and summary["celdas_estilizadas"] > 0:
            modified_files["xl/styles.xml"] = style_reg.to_bytes()

        # Activar fullCalcOnLoad="1" en xl/workbook.xml para que Excel recalcule limpio al abrir
        if summary["formulas_parcheadas"] > 0 and "xl/workbook.xml" in zin.namelist():
            wb_root = etree.fromstring(zin.read("xl/workbook.xml"))
            calc_pr = wb_root.find(f"{{{NS_MAIN}}}calcPr")
            if calc_pr is None:
                calc_pr = etree.SubElement(wb_root, f"{{{NS_MAIN}}}calcPr")
            calc_pr.attrib["fullCalcOnLoad"] = "1"
            modified_files["xl/workbook.xml"] = etree.tostring(
                wb_root, xml_declaration=True, encoding="UTF-8", standalone=True
            )

        # Eliminar calcChain.xml obsoleto si hubo parches de fórmulas (y limpiar sus referencias)
        drop_calc_chain = summary["formulas_parcheadas"] > 0 and "xl/calcChain.xml" in zin.namelist()
        if drop_calc_chain:
            if "[Content_Types].xml" in zin.namelist():
                ct_root = etree.fromstring(zin.read("[Content_Types].xml"))
                for ov in list(ct_root.findall(f"{{{NS_CT}}}Override")):
                    if ov.attrib.get("PartName", "").lower() == "/xl/calcchain.xml":
                        ct_root.remove(ov)
                modified_files["[Content_Types].xml"] = etree.tostring(
                    ct_root, xml_declaration=True, encoding="UTF-8", standalone=True
                )
            if "xl/_rels/workbook.xml.rels" in zin.namelist():
                rels_root = etree.fromstring(zin.read("xl/_rels/workbook.xml.rels"))
                for rel in list(rels_root.findall(f"{{{NS_PKG_REL}}}Relationship")):
                    if "calcchain.xml" in rel.attrib.get("Target", "").lower():
                        rels_root.remove(rel)
                modified_files["xl/_rels/workbook.xml.rels"] = etree.tostring(
                    rels_root, xml_declaration=True, encoding="UTF-8", standalone=True
                )

        # Reconstruir ZIP copiando byte a byte todo lo no modificado
        with zipfile.ZipFile(out_buf, "w", compression=zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                if drop_calc_chain and item.filename == "xl/calcChain.xml":
                    continue
                if item.filename in modified_files:
                    zout.writestr(item, modified_files[item.filename])
                else:
                    zout.writestr(item, zin.read(item.filename))

    return out_buf.getvalue(), summary


def verify_xml_integrity(original_bytes: bytes, patched_bytes: bytes) -> Dict[str, Any]:
    """
    Compuerta de seguridad post-parcheo: verifica byte por byte que los artefactos críticos
    (ODBC, Power Query, VBA, matrices dinámicas, logos, slicers, tablas dinámicas, x14 DVs)
    permanecen 100% idénticos al archivo original.
    """
    critical_prefixes = (
        "xl/connections.xml",
        "xl/queryTables/",
        "customXml/",
        "xl/vbaProject.bin",
        "xl/metadata.xml",
        "xl/media/",
        "xl/drawings/",
        "xl/slicers/",
        "xl/pivotTables/",
        "xl/pivotCache/",
        "xl/charts/",
        "xl/printerSettings/",
    )

    checks: List[Dict[str, Any]] = []
    all_ok = True

    with zipfile.ZipFile(io.BytesIO(original_bytes), "r") as z_orig, zipfile.ZipFile(io.BytesIO(patched_bytes), "r") as z_new:
        orig_names = set(z_orig.namelist())
        new_names = set(z_new.namelist())

        for name in sorted(orig_names):
            if any(name == p or name.startswith(p) for p in critical_prefixes):
                exists_new = name in new_names
                exact_match = exists_new and (z_orig.read(name) == z_new.read(name))
                if not exact_match:
                    all_ok = False
                checks.append({
                    "Artefacto XML": name,
                    "Presente": exists_new,
                    "Idéntico Byte-a-Byte": exact_match,
                })

        # Verificar que todos los x14:dataValidations siguen existiendo en las hojas
        x14_orig = sum(
            1 for n in orig_names
            if n.startswith("xl/worksheets/sheet") and n.endswith(".xml")
            and b"x14:dataValidations" in z_orig.read(n)
        )
        x14_new = sum(
            1 for n in new_names
            if n.startswith("xl/worksheets/sheet") and n.endswith(".xml")
            and b"x14:dataValidations" in z_new.read(n)
        )
        if x14_orig != x14_new:
            all_ok = False

    return {
        "integridad_100_pct": all_ok,
        "artefactos_verificados": len(checks),
        "x14_validaciones_orig": x14_orig,
        "x14_validaciones_nuevo": x14_new,
        "detalle": checks,
    }
