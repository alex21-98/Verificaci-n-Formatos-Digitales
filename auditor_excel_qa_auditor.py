"""
Motor de Auditoría Forense para Plantillas Excel de Calidad (QA) con ODBC / Power Query.
Soporta diagnóstico completo en .xlsx, .xlsm (y diagnóstico de lectura en .xlsb si pyxlsb está disponible).

Módulos de auditoría:
  M0: Inventario estructural, roles de hojas y protección XML/ODBC/PowerQuery/VBA
  M1: Errores de fórmula visibles y ocultos (incluyendo #REF!/#NAME? escondidos en IFERROR)
  M2: Integridad de tablas BD / BD_REPORTE (fórmulas truncadas, literales sobrescritos, espacios en CONCATENADO)
  M3: Validación referencial FILTROS <-> BD_FILTRADA <-> BD_REPORTE (simulación en vivo de FILTER)
  M4: Auditoría de mapeo BD_FILTRADA -> FORMATO (desfases de fila, saltos de secuencia, bloques transpuestos)
  M5: Auditoría matemática de defectos, porcentajes, denominadores y rangos SUM/AVERAGE
  M6: Detección de referencias circulares (grafo DFS) y cuellos de botella de rendimiento
  M7: Recomendaciones no destructivas de legibilidad e impresión en FORMATO
"""

from __future__ import annotations

import io
import re
import warnings
import zipfile
from collections import Counter, defaultdict
from dataclasses import dataclass, field, asdict
from typing import Any, Dict, List, Optional, Set, Tuple
import xml.etree.ElementTree as ET

import openpyxl
from openpyxl.utils import column_index_from_string, get_column_letter

warnings.filterwarnings("ignore")

EXCEL_ERRORS = ("#REF!", "#NAME?", "#N/A", "#VALUE!", "#DIV/0!", "#NUM!", "#NULL!", "#SPILL!", "#CALC!")
VOLATILE_FUNCS = ("INDIRECT(", "OFFSET(", "NOW(", "TODAY(", "RAND(", "RANDBETWEEN(", "INDIRECTO(", "DESREF(", "AHORA(", "HOY(")


@dataclass
class Finding:
    id: str
    modulo: str
    severidad: str          # "ALTA" | "MEDIA" | "BAJA" | "INFO"
    hoja: str
    celda: str
    categoria: str
    descripcion: str
    formula_actual: str = ""
    valor_actual: str = ""
    formula_propuesta: str = ""
    auto_reparable: bool = False
    es_array_dinamico: bool = False
    detalle_tecnico: str = ""

    def to_dict(self) -> Dict[str, Any]:
        return asdict(self)


@dataclass
class SheetRoles:
    bd_raw: Optional[str] = None
    bd_reporte: Optional[str] = None
    bd_filtrada: Optional[str] = None
    filtros: Optional[str] = None
    formato: Optional[str] = None
    otras: List[str] = field(default_factory=list)


@dataclass
class AuditReport:
    filename: str
    extension: str
    can_patch: bool
    roles: SheetRoles
    xml_inventory: Dict[str, Any]
    connections: List[Dict[str, str]]
    formato_orientation: str
    filter_simulation: Dict[str, Any]
    findings: List[Finding]
    sheet_stats: List[Dict[str, Any]]
    calc_columns_by_sheet: Dict[str, List[int]] = field(default_factory=dict)


def _norm(text: Any) -> str:
    if text is None:
        return ""
    s = str(text).strip().upper()
    for a, b in (("Á", "A"), ("É", "E"), ("Í", "I"), ("Ó", "O"), ("Ú", "U"), ("Ñ", "N")):
        s = s.replace(a, b)
    return s


def _get_formula_str(val: Any) -> Tuple[Optional[str], bool]:
    """Devuelve (formula_str_con_igual, es_array_formula)."""
    if isinstance(val, str) and val.startswith("="):
        return val, False
    if hasattr(val, "text") and isinstance(val.text, str):
        txt = val.text if val.text.startswith("=") else "=" + val.text
        return txt, True
    return None, False


def detect_sheet_roles(sheetnames: List[str]) -> SheetRoles:
    roles = SheetRoles()
    used: Set[str] = set()

    for s in sheetnames:
        u = _norm(s).replace("-", "_").replace(" ", "_").strip(".")
        if u in ("BD_FILTRADA", "BD_FILTRADO") or "FILTRADA" in u:
            if not roles.bd_filtrada:
                roles.bd_filtrada = s
                used.add(s)
        elif u in ("FILTROS", "BD_FILTROS", "FILTRO"):
            if not roles.filtros:
                roles.filtros = s
                used.add(s)
        elif u == "FORMATO" or (u.startswith("FORMATO") and "BD" not in u):
            if not roles.formato:
                roles.formato = s
                used.add(s)
        elif u in ("BD_REPORTE", "BD_FORMATO", "BD_DATOS") or ("BD" in u and ("REPORTE" in u or "FORMATO" in u)):
            if not roles.bd_reporte:
                roles.bd_reporte = s
                used.add(s)
        elif u == "BD":
            if not roles.bd_raw:
                roles.bd_raw = s
                used.add(s)

    # Si no existe BD_REPORTE pero sí BD, promover BD a bd_reporte para validación
    if not roles.bd_reporte and roles.bd_raw:
        roles.bd_reporte = roles.bd_raw

    for s in sheetnames:
        if s not in used:
            roles.otras.append(s)

    return roles


def inspect_zip_inventory(file_bytes: bytes) -> Tuple[Dict[str, Any], List[Dict[str, str]]]:
    inv = {
        "connections_xml": False,
        "query_tables": 0,
        "tables": 0,
        "custom_xml_pq": 0,
        "vba_macros": False,
        "metadata_dynamic_arrays": False,
        "pivots": 0,
        "charts": 0,
        "slicers": 0,
        "media_logos": 0,
        "x14_data_validations": 0,
        "printer_settings": 0,
    }
    connections: List[Dict[str, str]] = []

    try:
        with zipfile.ZipFile(io.BytesIO(file_bytes), "r") as z:
            names = z.namelist()
            inv["connections_xml"] = "xl/connections.xml" in names
            inv["query_tables"] = sum(1 for n in names if n.startswith("xl/queryTables/queryTable") and n.endswith(".xml"))
            inv["tables"] = sum(1 for n in names if n.startswith("xl/tables/table") and n.endswith(".xml"))
            inv["custom_xml_pq"] = sum(
                1 for n in names if n.startswith("customXml/item") and n.endswith(".xml") and "Props" not in n
            )
            inv["vba_macros"] = "xl/vbaProject.bin" in names
            inv["metadata_dynamic_arrays"] = "xl/metadata.xml" in names
            inv["pivots"] = sum(1 for n in names if n.startswith("xl/pivotTables/pivotTable") and n.endswith(".xml"))
            inv["charts"] = sum(1 for n in names if n.startswith("xl/charts/chart") and n.endswith(".xml"))
            inv["slicers"] = sum(1 for n in names if n.startswith("xl/slicers/slicer") and n.endswith(".xml"))
            inv["media_logos"] = sum(1 for n in names if n.startswith("xl/media/"))
            inv["printer_settings"] = sum(1 for n in names if n.startswith("xl/printerSettings/"))

            for n in names:
                if n.startswith("xl/worksheets/sheet") and n.endswith(".xml"):
                    raw = z.read(n).decode("utf-8", errors="ignore")
                    if "x14:dataValidations" in raw:
                        inv["x14_data_validations"] += 1

            if inv["connections_xml"]:
                conn_root = ET.fromstring(z.read("xl/connections.xml"))
                ns = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
                for c in conn_root.findall("m:connection", ns):
                    ctype = c.attrib.get("type", "")
                    ctype_label = {
                        "1": "ODBC",
                        "5": "OLEDB / Power Query (Mashup)",
                        "4": "Web",
                        "6": "Texto",
                    }.get(ctype, f"Tipo {ctype}")
                    connections.append({
                        "id": c.attrib.get("id", ""),
                        "nombre": c.attrib.get("name", ""),
                        "tipo": ctype_label,
                        "descripcion": c.attrib.get("description", ""),
                    })
    except zipfile.BadZipFile:
        pass

    return inv, connections


def _excel_serial_or_str(val: Any) -> str:
    """Convierte valores cacheados de Excel a cadena comparable con CONCATENATE."""
    if val is None:
        return ""
    if hasattr(val, "year") and hasattr(val, "month") and hasattr(val, "day"):
        # Excel serial date (1899-12-30 epoch)
        import datetime
        if isinstance(val, datetime.datetime):
            d = val.date()
        elif isinstance(val, datetime.date):
            d = val
        else:
            return str(val)
        delta = (d - datetime.date(1899, 12, 30)).days
        return str(delta)
    if isinstance(val, float) and val.is_integer():
        return str(int(val))
    return str(val)


def _replace_bd_filtrada_row(formula: str, old_row: int, new_row: int) -> str:
    """Reemplaza el número de fila referenciado en BD_FILTRADA dentro de una fórmula."""
    pattern = re.compile(
        r"((?:'?BD[_ ]FILTRADA'?!)\$?[A-Z]+\$?)(" + str(old_row) + r")(?=\b|[^0-9])",
        re.IGNORECASE,
    )
    return pattern.sub(lambda m: f"{m.group(1)}{new_row}", formula)


def _find_bd_ref_in_formula(formula: str) -> List[Tuple[str, int]]:
    """Devuelve lista de (COL, ROW) referenciadas en BD_FILTRADA (excluyendo rangos con ':')."""
    if ":" in formula:
        return []
    return [
        (m[0].upper(), int(m[1]))
        for m in re.findall(r"(?:'?BD[_ ]FILTRADA'?!)\$?([A-Z]+)\$?(\d+)", formula, re.IGNORECASE)
    ]


def _detect_circular_references(wb_f: openpyxl.Workbook) -> List[Tuple[str, str]]:
    """Construye grafo de dependencias celda->celda y detecta ciclos (referencias circulares)."""
    graph: Dict[str, Set[str]] = defaultdict(set)
    sheet_set = set(wb_f.sheetnames)
    ref_re = re.compile(r"(?:(?:'([^']+)'|([A-Za-z0-9_.\-]+))!)?\$?([A-Z]{1,3})\$?(\d+)")

    for sname in wb_f.sheetnames:
        ws = wb_f[sname]
        # Limitar a hojas razonables o primeras 200 filas en BDs grandes para evitar ciclos en tablas de 10k filas
        max_r = ws.max_row if sname.upper() in ("FORMATO", "FILTROS", "BD_FILTRADA", "BD FILTRADA") else min(ws.max_row, 50)
        for r in range(1, max_r + 1):
            for c in range(1, ws.max_column + 1):
                fs, _ = _get_formula_str(ws.cell(r, c).value)
                if not fs:
                    continue
                src = f"{sname}!{get_column_letter(c)}{r}"
                # Quitar cadenas entre comillas para no capturar texto
                clean_fs = re.sub(r'"[^"]*"', "", fs)
                for m in ref_re.finditer(clean_fs):
                    sh = m.group(1) or m.group(2) or sname
                    if sh not in sheet_set:
                        continue
                    col_l = m.group(3).upper()
                    row_n = int(m.group(4))
                    if row_n == 0 or row_n > 1048576:
                        continue
                    dst = f"{sh}!{col_l}{row_n}"
                    graph[src].add(dst)

    visited: Set[str] = set()
    in_stack: Set[str] = set()
    cycles: List[Tuple[str, str]] = []
    seen_cycles: Set[str] = set()

    def dfs(node: str, path: List[str]):
        visited.add(node)
        in_stack.add(node)
        for nxt in graph.get(node, ()):
            if nxt in in_stack:
                idx = path.index(nxt)
                cycle_str = " -> ".join(path[idx:] + [nxt])
                key = "|".join(sorted(path[idx:]))
                if key not in seen_cycles:
                    seen_cycles.add(key)
                    cycles.append((nxt, cycle_str))
            elif nxt not in visited and nxt in graph:
                dfs(nxt, path + [nxt])
        in_stack.remove(node)

    for node in list(graph.keys()):
        if node not in visited:
            dfs(node, [node])

    return cycles


def _audit_transposed_formato(
    ws_f,
    ws_v,
    ws_bf_v,
    findings: List[Finding],
    fid_counter: List[int],
) -> bool:
    """
    Detecta y audita formatos transpuestos por bloques de muestras horizontales
    (ej. CONTROL DE PRODUCTO SEMIELABORADO: Muestra 1 en C/F -> BD_FILTRADA fila 4,
    Muestra 2 en I/L -> fila 5, Muestra 3 en O/R -> fila 6, etc.).
    Retorna True si el formato es transpuesto.
    """
    # 1. Buscar una fila "guía" con >= 4 celdas en la misma fila que apunten a la MISMA columna de BD_FILTRADA
    #    pero a filas consecutivas (4, 5, 6, 7...)
    sample_blocks: List[Dict[str, Any]] = []
    anchor_row = None

    for r in range(1, min(ws_f.max_row + 1, 25)):
        refs_by_bdcol: Dict[str, List[Tuple[int, int]]] = defaultdict(list)
        for c in range(1, ws_f.max_column + 1):
            fs, _ = _get_formula_str(ws_f.cell(r, c).value)
            if not fs:
                continue
            refs = _find_bd_ref_in_formula(fs)
            if len(refs) == 1:
                bd_col, bd_row = refs[0]
                refs_by_bdcol[bd_col].append((c, bd_row))
        for bd_col, pairs in refs_by_bdcol.items():
            if len(pairs) >= 4:
                pairs.sort(key=lambda x: x[0])
                bd_rows = [p[1] for p in pairs]
                # Verificar secuencia creciente (ej. 4,5,6,7...)
                if bd_rows == list(range(bd_rows[0], bd_rows[0] + len(bd_rows))):
                    anchor_row = r
                    # Calcular paso entre columnas de muestra
                    steps = [pairs[i + 1][0] - pairs[i][0] for i in range(len(pairs) - 1)]
                    step = Counter(steps).most_common(1)[0][0]
                    for col_idx, bd_row in pairs:
                        sample_blocks.append({
                            "count_col": col_idx,
                            "pct_col": col_idx + (step // 2) if step >= 2 else None,
                            "bd_row": bd_row,
                            "step": step,
                        })
                    break
        if sample_blocks:
            break

    if not sample_blocks:
        return False

    # 2. Detectar fila de tamaño de muestra (denominador de %): buscar la fila que aparece como denominador $C$17, $I$17...
    denom_row_votes = Counter()
    denom_re = re.compile(r"/\s*\$?([A-Z]{1,3})\$?(\d+)")
    for r in range(1, ws_f.max_row + 1):
        for c in range(1, ws_f.max_column + 1):
            fs, _ = _get_formula_str(ws_f.cell(r, c).value)
            if fs:
                for m in denom_re.finditer(fs):
                    denom_row_votes[int(m.group(2))] += 1
    denom_row = denom_row_votes.most_common(1)[0][0] if denom_row_votes else None

    # Verificar si las columnas pct_col realmente contienen encabezado "%"
    pct_header_row = None
    if denom_row:
        for hr in range(max(1, denom_row - 3), denom_row + 1):
            for blk in sample_blocks[:3]:
                pc = blk["pct_col"]
                if pc and "%" in str(ws_v.cell(hr, pc).value or ""):
                    pct_header_row = hr
                    break
            if pct_header_row:
                break

    # 3. Mapear cada fila de características/defectos a su columna canónica en BD_FILTRADA
    #    usando los bloques sanos de esa fila (voto mayoritario de columna BD_FILTRADA)
    bd_headers = {}
    if ws_bf_v is not None:
        for c in range(1, ws_bf_v.max_column + 1):
            bd_headers[get_column_letter(c)] = str(ws_bf_v.cell(3, c).value or "")

    start_scan = (denom_row + 1) if denom_row else (anchor_row + 1)
    for r in range(start_scan, ws_f.max_row + 1):
        row_label = str(ws_v.cell(r, 1).value or "").strip()
        col_votes = Counter()
        has_any_pct = False
        has_any_bd_ref = False

        for blk in sample_blocks:
            cc = blk["count_col"]
            pc = blk["pct_col"]
            fs_c, _ = _get_formula_str(ws_f.cell(r, cc).value)
            if fs_c:
                refs = _find_bd_ref_in_formula(fs_c)
                if len(refs) == 1:
                    col_votes[refs[0][0]] += 1
                    has_any_bd_ref = True
            if pc:
                fs_p, _ = _get_formula_str(ws_f.cell(r, pc).value)
                if fs_p and "/" in fs_p:
                    has_any_pct = True

        if not has_any_bd_ref:
            continue

        canonical_bd_col = col_votes.most_common(1)[0][0]
        is_defect_pct_row = has_any_pct or (
            denom_row is not None
            and ws_v.cell(r, 2).value is not None
            and isinstance(ws_v.cell(r, 2).value, (int, float))
        )

        # Auditar cada bloque de muestra en esta fila
        for idx_blk, blk in enumerate(sample_blocks, 1):
            cc = blk["count_col"]
            pc = blk["pct_col"]
            bd_row = blk["bd_row"]
            cc_let = get_column_letter(cc)
            coord_c = f"{cc_let}{r}"
            expected_count_formula = f"=BD_FILTRADA!${canonical_bd_col}${bd_row}"

            val_c_raw = ws_f.cell(r, cc).value
            fs_c, _ = _get_formula_str(val_c_raw)
            val_c_cached = ws_v.cell(r, cc).value

            # Caso A: Celda de conteo con #REF!, fórmula incorrecta (ej. división en vez de jalar BD_FILTRADA) o vacía
            if fs_c is None:
                fid_counter[0] += 1
                findings.append(Finding(
                    id=f"F-{fid_counter[0]:03d}",
                    modulo="M4 - Mapeo FORMATO",
                    severidad="ALTA",
                    hoja=ws_f.title,
                    celda=coord_c,
                    categoria="Vínculo faltante en bloque de muestra",
                    descripcion=(
                        f"Fila '{row_label or r}' (Muestra {idx_blk}): la celda de conteo {coord_c} está vacía o con valor fijo "
                        f"en lugar de traer BD_FILTRADA!${canonical_bd_col}${bd_row} ({bd_headers.get(canonical_bd_col, canonical_bd_col)})."
                    ),
                    formula_actual=str(val_c_raw or "(vacía)"),
                    valor_actual=str(val_c_cached or ""),
                    formula_propuesta=expected_count_formula,
                    auto_reparable=True,
                ))
            elif "#REF!" in fs_c or "/" in fs_c:
                fid_counter[0] += 1
                motivo = (
                    "contiene error #REF! oculto dentro de IFERROR"
                    if "#REF!" in fs_c
                    else "tiene una división de porcentaje en la columna de N° unidades en lugar de jalar BD_FILTRADA"
                )
                findings.append(Finding(
                    id=f"F-{fid_counter[0]:03d}",
                    modulo="M1/M4 - Error Crítico en FORMATO",
                    severidad="ALTA",
                    hoja=ws_f.title,
                    celda=coord_c,
                    categoria="Fórmula corrupta en conteo de defecto",
                    descripcion=f"Fila '{row_label or r}' (Muestra {idx_blk}): {coord_c} {motivo}.",
                    formula_actual=fs_c,
                    valor_actual=str(val_c_cached or ""),
                    formula_propuesta=expected_count_formula,
                    auto_reparable=True,
                ))
            else:
                refs = _find_bd_ref_in_formula(fs_c)
                if len(refs) == 1 and (refs[0][0] != canonical_bd_col or refs[0][1] != bd_row):
                    fid_counter[0] += 1
                    findings.append(Finding(
                        id=f"F-{fid_counter[0]:03d}",
                        modulo="M4 - Mapeo FORMATO",
                        severidad="ALTA",
                        hoja=ws_f.title,
                        celda=coord_c,
                        categoria="Referencia cruzada de columna/fila",
                        descripcion=(
                            f"Fila '{row_label or r}' (Muestra {idx_blk}): apunta a BD_FILTRADA!{refs[0][0]}{refs[0][1]}, "
                            f"pero debería apuntar a ${canonical_bd_col}${bd_row}."
                        ),
                        formula_actual=fs_c,
                        valor_actual=str(val_c_cached or ""),
                        formula_propuesta=expected_count_formula,
                        auto_reparable=True,
                    ))

            # Caso B: Celda de porcentaje (%) correspondiente a esta muestra
            if is_defect_pct_row and pc and denom_row:
                pc_let = get_column_letter(pc)
                coord_p = f"{pc_let}{r}"
                expected_pct_formula = f'=IFERROR({cc_let}{r}/${cc_let}${denom_row},"--")'
                val_p_raw = ws_f.cell(r, pc).value
                fs_p, _ = _get_formula_str(val_p_raw)
                val_p_cached = ws_v.cell(r, pc).value

                if fs_p is None:
                    fid_counter[0] += 1
                    findings.append(Finding(
                        id=f"F-{fid_counter[0]:03d}",
                        modulo="M5 - Auditoría de Porcentajes",
                        severidad="ALTA",
                        hoja=ws_f.title,
                        celda=coord_p,
                        categoria="Fórmula de % faltante",
                        descripcion=(
                            f"Fila '{row_label or r}' (Muestra {idx_blk}): falta calcular el porcentaje en {coord_p} "
                            f"({cc_let}{r} / ${cc_let}${denom_row})."
                        ),
                        formula_actual=str(val_p_raw or "(vacía)"),
                        valor_actual=str(val_p_cached or ""),
                        formula_propuesta=expected_pct_formula,
                        auto_reparable=True,
                    ))
                else:
                    # Verificar que numerador sea cc_let+r y denominador sea cc_let+denom_row
                    m_div = re.search(r"\$?([A-Z]{1,3})\$?(\d+)\s*/\s*\$?([A-Z]{1,3})\$?(\d+)", fs_p)
                    if not m_div or (
                        m_div.group(1).upper() != cc_let
                        or int(m_div.group(2)) != r
                        or m_div.group(3).upper() != cc_let
                        or int(m_div.group(4)) != denom_row
                    ):
                        fid_counter[0] += 1
                        findings.append(Finding(
                            id=f"F-{fid_counter[0]:03d}",
                            modulo="M5 - Auditoría de Porcentajes",
                            severidad="ALTA",
                            hoja=ws_f.title,
                            celda=coord_p,
                            categoria="División con numerador o denominador incorrecto",
                            descripcion=(
                                f"Fila '{row_label or r}' (Muestra {idx_blk}): la fórmula de % en {coord_p} "
                                f"no divide {cc_let}{r} entre el tamaño de muestra ${cc_let}${denom_row}."
                            ),
                            formula_actual=fs_p,
                            valor_actual=str(val_p_cached or ""),
                            formula_propuesta=expected_pct_formula,
                            auto_reparable=True,
                        ))

    return True


def audit_workbook(file_bytes: bytes, filename: str) -> AuditReport:
    ext = "." + filename.lower().split(".")[-1] if "." in filename else ""
    can_patch = ext in (".xlsx", ".xlsm")

    if ext == ".xlsb":
        # Diagnóstico de solo lectura si pyxlsb está disponible
        findings: List[Finding] = [
            Finding(
                id="F-001",
                modulo="M0 - Compatibilidad Binaria",
                severidad="MEDIA",
                hoja="Libro completo",
                celda="N/A",
                categoria="Formato binario .xlsb detectado",
                descripcion=(
                    "El archivo está en formato binario (.xlsb). La aplicación web puede auditarlo en modo lectura, "
                    "pero para reparar fórmulas conservando ODBC/Power Query/VBA sin corromper el binario, "
                    "guarda el archivo desde Excel como .xlsm (si usa macros) o .xlsx y vuelve a subirlo."
                ),
                auto_reparable=False,
            )
        ]
        try:
            from pyxlsb import open_workbook as open_xlsb
            with open_xlsb(io.BytesIO(file_bytes)) as wb_b:
                snames = wb_b.sheets
                roles = detect_sheet_roles(snames)
                stats = []
                for sn in snames:
                    rows = 0
                    errs = 0
                    with wb_b.get_sheet(sn) as sh:
                        for row in sh.rows():
                            rows += 1
                            for item in row:
                                if isinstance(item.v, str) and any(e in item.v for e in EXCEL_ERRORS):
                                    errs += 1
                    stats.append({"Hoja": sn, "Estado": "visible", "Filas": rows, "Columnas": "-", "Fórmulas": "(binario)", "Errores caché": errs})
        except Exception as exc:
            roles = SheetRoles()
            stats = []
            findings.append(Finding(
                id="F-002",
                modulo="M0 - Compatibilidad Binaria",
                severidad="INFO",
                hoja="Libro completo",
                celda="N/A",
                categoria="Lectura .xlsb",
                descripcion=f"No se pudo inspeccionar el contenido interno binario ({exc}). Convierte a .xlsm/.xlsx para auditoría completa.",
                auto_reparable=False,
            ))
        return AuditReport(
            filename=filename,
            extension=ext,
            can_patch=False,
            roles=roles,
            xml_inventory={"formato_binario_xlsb": True},
            connections=[],
            formato_orientation="N/A (.xlsb)",
            filter_simulation={},
            findings=findings,
            sheet_stats=stats,
        )

    xml_inv, connections = inspect_zip_inventory(file_bytes)
    wb_f = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=False)
    wb_v = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=True)

    roles = detect_sheet_roles(wb_f.sheetnames)
    findings: List[Finding] = []
    fid_counter = [0]
    sheet_stats: List[Dict[str, Any]] = []
    calc_columns_by_sheet: Dict[str, List[int]] = {}

    # ── M0: Alerta si perdió conexiones cuando tiene customXml de Power Query ──
    if xml_inv["custom_xml_pq"] > 0 and not xml_inv["connections_xml"]:
        fid_counter[0] += 1
        findings.append(Finding(
            id=f"F-{fid_counter[0]:03d}",
            modulo="M0 - Conexiones ODBC / PQ",
            severidad="MEDIA",
            hoja="Libro completo",
            celda="xl/connections.xml",
            categoria="Conexión ODBC/Power Query desconectada",
            descripcion=(
                "El archivo contiene metadatos residuales de Power Query (customXml), pero no tiene "
                "xl/connections.xml ni queryTables activas. Es probable que un guardado previo con otra herramienta "
                "haya eliminado la conexión ODBC."
            ),
            auto_reparable=False,
        ))

    # ── M1 & Estadísticas por hoja: Errores cacheados + errores ocultos en fórmulas ──
    transposed_already_flagged: Set[Tuple[str, str]] = set()

    for sname in wb_f.sheetnames:
        ws_f = wb_f[sname]
        ws_v = wb_v[sname]
        f_count = 0
        cached_err_count = 0
        volatile_count = 0

        for r in range(1, ws_f.max_row + 1):
            for c in range(1, ws_f.max_column + 1):
                fs, is_arr = _get_formula_str(ws_f.cell(r, c).value)
                vv = ws_v.cell(r, c).value
                coord = f"{get_column_letter(c)}{r}"

                if fs:
                    f_count += 1
                    f_up = fs.upper()
                    if any(vf in f_up for vf in VOLATILE_FUNCS):
                        volatile_count += 1

                is_cached_err = isinstance(vv, str) and any(e in vv for e in EXCEL_ERRORS)
                if is_cached_err:
                    cached_err_count += 1
                    fid_counter[0] += 1
                    findings.append(Finding(
                        id=f"F-{fid_counter[0]:03d}",
                        modulo="M1 - Errores de Fórmula",
                        severidad="ALTA",
                        hoja=sname,
                        celda=coord,
                        categoria=f"Error visible en celda ({vv})",
                        descripcion=f"La celda {sname}!{coord} muestra el error '{vv}' en el resultado calculado.",
                        formula_actual=fs or str(ws_f.cell(r, c).value or ""),
                        valor_actual=str(vv),
                        auto_reparable=False,
                    ))

        if volatile_count >= 5:
            fid_counter[0] += 1
            findings.append(Finding(
                id=f"F-{fid_counter[0]:03d}",
                modulo="M6 - Rendimiento",
                severidad="BAJA",
                hoja=sname,
                celda=f"({volatile_count} celdas)",
                categoria="Uso frecuente de funciones volátiles",
                descripcion=(
                    f"La hoja '{sname}' contiene {volatile_count} celdas con funciones volátiles (INDIRECTO/DESREF/HOY/AHORA), "
                    "que obligan a recalcular todo el libro en cada cambio."
                ),
                auto_reparable=False,
            ))

        sheet_stats.append({
            "Hoja": sname,
            "Rol Detectado": (
                "BD (Cruda)" if sname == roles.bd_raw and sname != roles.bd_reporte else
                "BD_REPORTE" if sname == roles.bd_reporte else
                "BD_FILTRADA" if sname == roles.bd_filtrada else
                "FILTROS" if sname == roles.filtros else
                "FORMATO" if sname == roles.formato else "Auxiliar"
            ),
            "Estado": ws_f.sheet_state,
            "Filas": ws_f.max_row,
            "Columnas": ws_f.max_column,
            "Fórmulas": f_count,
            "Errores caché": cached_err_count,
        })

    # ── M2: Integridad de BD y BD_REPORTE ──
    if roles.bd_raw and roles.bd_reporte and roles.bd_raw != roles.bd_reporte:
        r_raw = wb_v[roles.bd_raw].max_row
        r_rep = wb_v[roles.bd_reporte].max_row
        if r_raw != r_rep:
            fid_counter[0] += 1
            findings.append(Finding(
                id=f"F-{fid_counter[0]:03d}",
                modulo="M2 - Integridad BD",
                severidad="ALTA",
                hoja=roles.bd_reporte,
                celda=f"Filas: {r_rep}",
                categoria="Desfase de filas entre BD y BD_REPORTE",
                descripcion=(
                    f"'{roles.bd_raw}' tiene {r_raw} filas pero '{roles.bd_reporte}' tiene {r_rep} filas. "
                    "Verifica que la consulta Power Query / tabla calculada esté sincronizada."
                ),
                auto_reparable=False,
            ))

    bd_rep_concat_col: Optional[int] = None
    bd_rep_headers: Dict[int, str] = {}
    if roles.bd_reporte:
        ws_rep_f = wb_f[roles.bd_reporte]
        ws_rep_v = wb_v[roles.bd_reporte]
        calc_cols: List[int] = []

        for c in range(1, ws_rep_f.max_column + 1):
            hdr = str(ws_rep_v.cell(1, c).value or "").strip()
            bd_rep_headers[c] = hdr
            if "CONCATENADO" in _norm(hdr):
                bd_rep_concat_col = c

            # Revisar consistencia de fórmulas en columnas calculadas
            pat_counts: Counter = Counter()
            sample_by_pat: Dict[str, Tuple[int, str]] = {}
            literal_rows: List[int] = []
            empty_rows: List[int] = []

            for r in range(2, ws_rep_f.max_row + 1):
                fs, _ = _get_formula_str(ws_rep_f.cell(r, c).value)
                if fs:
                    # Normalizar referencias de fila actual solo fuera de corchetes de tabla [FECHA2]
                    pat = re.sub(r"(?<![A-Za-z0-9_\[])(\$?[A-Z]{1,3}\$?)" + str(r) + r"\b", r"\1{R}", fs)
                    pat_counts[pat] += 1
                    if pat not in sample_by_pat:
                        sample_by_pat[pat] = (r, fs)
                elif ws_rep_f.cell(r, c).value is not None:
                    literal_rows.append(r)
                else:
                    empty_rows.append(r)

            if pat_counts:
                calc_cols.append(c)
                dom_pat, dom_n = pat_counts.most_common(1)[0]
                col_let = get_column_letter(c)

                if len(pat_counts) > 1:
                    minor_pats = [(p, n) for p, n in pat_counts.items() if p != dom_pat]
                    fid_counter[0] += 1
                    findings.append(Finding(
                        id=f"F-{fid_counter[0]:03d}",
                        modulo="M2 - Integridad BD",
                        severidad="MEDIA",
                        hoja=roles.bd_reporte,
                        celda=f"Col {col_let} ({hdr})",
                        categoria="Fórmula inconsistente en columna calculada",
                        descripcion=(
                            f"La columna calculada '{hdr}' ({col_let}) tiene {len(pat_counts)} patrones distintos de fórmula "
                            f"(dominante en {dom_n} filas; variante minoritaria en {sum(x[1] for x in minor_pats)} filas)."
                        ),
                        formula_actual=sample_by_pat[minor_pats[0][0]][1],
                        formula_propuesta=sample_by_pat[dom_pat][1],
                        auto_reparable=False,
                    ))

                if literal_rows and dom_n >= 3:
                    fid_counter[0] += 1
                    sample_r = literal_rows[0]
                    findings.append(Finding(
                        id=f"F-{fid_counter[0]:03d}",
                        modulo="M2 - Integridad BD",
                        severidad="ALTA",
                        hoja=roles.bd_reporte,
                        celda=f"{col_let}{sample_r}",
                        categoria="Fórmula sobrescrita con valor fijo en BD_REPORTE",
                        descripcion=(
                            f"En la columna calculada '{hdr}' ({col_let}), {len(literal_rows)} fila(s) "
                            f"(ej. fila {sample_r}) tienen un valor fijo en vez de la fórmula de la tabla."
                        ),
                        formula_actual=str(ws_rep_f.cell(sample_r, c).value),
                        formula_propuesta=dom_pat.replace("{R}", str(sample_r)),
                        auto_reparable=len(literal_rows) == 1,
                    ))

        calc_columns_by_sheet[roles.bd_reporte] = calc_cols

        # Verificar espacios sobrantes en CONCATENADO
        if bd_rep_concat_col:
            dirty_spaces = 0
            for r in range(2, ws_rep_v.max_row + 1):
                val = ws_rep_v.cell(r, bd_rep_concat_col).value
                if isinstance(val, str) and (val != val.strip() or "  " in val):
                    dirty_spaces += 1
            if dirty_spaces > 0:
                col_let = get_column_letter(bd_rep_concat_col)
                fid_counter[0] += 1
                findings.append(Finding(
                    id=f"F-{fid_counter[0]:03d}",
                    modulo="M2 - Integridad BD",
                    severidad="MEDIA",
                    hoja=roles.bd_reporte,
                    celda=f"Col {col_let} (CONCATENADO)",
                    categoria="Espacios sobrantes en clave CONCATENADO",
                    descripcion=(
                        f"{dirty_spaces} de {ws_rep_v.max_row - 1} registros en '{roles.bd_reporte}!{col_let}' "
                        "tienen espacios al final o dobles espacios (ej. nombres de inspectores con espacio final). "
                        "Si el desplegable o el filtro no coincide exactamente con esos espacios, FILTER devolverá vacío."
                    ),
                    auto_reparable=False,
                    detalle_tecnico="Recomendación: aplicar Text.Trim en Power Query sobre las columnas clave.",
                ))

    # ── M3: Validación Referencial FILTROS <-> BD_FILTRADA <-> BD_REPORTE ──
    filter_sim: Dict[str, Any] = {}
    if roles.bd_filtrada:
        ws_bf_f = wb_f[roles.bd_filtrada]
        ws_bf_v = wb_v[roles.bd_filtrada]

        # Localizar clave (fila 1, col B o C) y FILTER (fila 4, col A)
        key_coord, key_formula, key_val = None, None, None
        for col_try in (2, 3, 1, 4):
            fs, _ = _get_formula_str(ws_bf_f.cell(1, col_try).value)
            if fs:
                key_coord = f"{get_column_letter(col_try)}1"
                key_formula = fs
                key_val = ws_bf_v.cell(1, col_try).value
                break

        filt_coord, filt_formula, filt_is_arr, filt_val = "A4", None, False, None
        fs_a4, is_arr_a4 = _get_formula_str(ws_bf_f["A4"].value)
        if fs_a4:
            filt_formula = fs_a4
            filt_is_arr = is_arr_a4
            filt_val = ws_bf_v["A4"].value

        # Detectar [#All] en FILTER
        if filt_formula and "[#All]" in filt_formula:
            proposed_filt = re.sub(r"\[#All\]", "", filt_formula)
            proposed_filt = re.sub(r"\[\[,\s*", "[", proposed_filt)
            # Patrón exacto: BD_REPORTE[#All] -> BD_REPORTE  y BD_REPORTE[[#All],[CONCATENADO]] -> BD_REPORTE[CONCATENADO]
            proposed_filt = filt_formula.replace("[[#All],[", "[").replace("]]", "]").replace("[#All]", "")
            fid_counter[0] += 1
            findings.append(Finding(
                id=f"F-{fid_counter[0]:03d}",
                modulo="M3 - Cruce BD_FILTRADA",
                severidad="BAJA",
                hoja=roles.bd_filtrada,
                celda=filt_coord,
                categoria="Uso de [#All] en función FILTER",
                descripcion=(
                    f"{roles.bd_filtrada}!A4 usa [#All] dentro de FILTER, obligando a evaluar la fila de encabezados "
                    "junto con los datos. Cambiarlo al cuerpo de la tabla mejora la limpieza y velocidad de recálculo."
                ),
                formula_actual=filt_formula,
                valor_actual=str(filt_val or ""),
                formula_propuesta=proposed_filt,
                auto_reparable=True,
                es_array_dinamico=filt_is_arr,
            ))

        # Simular coincidencia en vivo contra BD_REPORTE[CONCATENADO]
        if roles.bd_reporte and bd_rep_concat_col and key_val is not None:
            ws_rep_v = wb_v[roles.bd_reporte]
            key_str = str(key_val)
            key_norm = key_str.strip().lower()

            exact_matches = 0
            trimmed_matches = 0
            for r in range(2, ws_rep_v.max_row + 1):
                cv = ws_rep_v.cell(r, bd_rep_concat_col).value
                if cv is None:
                    continue
                cs = str(cv)
                if cs.lower() == key_str.lower():
                    exact_matches += 1
                if cs.strip().lower() == key_norm:
                    trimmed_matches += 1

            # Contar filas realmente devueltas en caché en BD_FILTRADA (desde fila 4)
            cached_rows = 0
            no_data_flag = isinstance(filt_val, str) and "nohaydatos" in filt_val.lower().replace(" ", "")
            if not no_data_flag:
                for r in range(4, ws_bf_v.max_row + 1):
                    if ws_bf_v.cell(r, 1).value is not None:
                        cached_rows += 1

            filter_sim = {
                "celda_clave": key_coord,
                "clave_actual": key_str,
                "coincidencias_exactas_bd": exact_matches,
                "coincidencias_sin_espacios_bd": trimmed_matches,
                "filas_en_bd_filtrada": cached_rows,
                "estado_cache": "Sin datos (NohayDatos)" if no_data_flag else f"{cached_rows} fila(s)",
            }

            if no_data_flag or (exact_matches == 0 and cached_rows == 0):
                sev = "ALTA" if trimmed_matches > 0 else "MEDIA"
                if trimmed_matches > 0 and exact_matches == 0:
                    desc = (
                        f"La clave activa '{key_str}' no coincide exactamente por espacios sobrantes, "
                        f"pero SÍ existen {trimmed_matches} registro(s) en '{roles.bd_reporte}' al ignorar espacios."
                    )
                else:
                    desc = (
                        f"La clave activa en {roles.bd_filtrada}!{key_coord} ('{key_str}') devuelve 0 registros "
                        f"en '{roles.bd_reporte}'. Revisa que la fecha seleccionada en FORMATO corresponda al Mes/Año activo en FILTROS."
                    )
                fid_counter[0] += 1
                findings.append(Finding(
                    id=f"F-{fid_counter[0]:03d}",
                    modulo="M3 - Cruce BD_FILTRADA",
                    severidad=sev,
                    hoja=roles.bd_filtrada,
                    celda=f"{key_coord} -> A4",
                    categoria="Filtro activo sin coincidencias (NohayDatos)",
                    descripcion=desc,
                    formula_actual=key_formula or "",
                    valor_actual=key_str,
                    auto_reparable=False,
                ))
            elif filt_val is not None and exact_matches != cached_rows:
                fid_counter[0] += 1
                findings.append(Finding(
                    id=f"F-{fid_counter[0]:03d}",
                    modulo="M3 - Cruce BD_FILTRADA",
                    severidad="ALTA",
                    hoja=roles.bd_filtrada,
                    celda="A4",
                    categoria="Desfase entre BD_REPORTE y BD_FILTRADA en caché",
                    descripcion=(
                        f"Para la clave '{key_str}', '{roles.bd_reporte}' tiene {exact_matches} registro(s) coincidentes, "
                        f"pero '{roles.bd_filtrada}' solo muestra {cached_rows} fila(s) en caché. El libro requiere recálculo."
                    ),
                    formula_actual=filt_formula or "",
                    valor_actual=f"{cached_rows} filas vs {exact_matches} esperadas",
                    auto_reparable=False,
                ))

    # ── M4 & M5: Auditoría profunda de FORMATO ──
    formato_orientation = "No detectado"
    if roles.formato:
        ws_fmt_f = wb_f[roles.formato]
        ws_fmt_v = wb_v[roles.formato]
        ws_bf_v = wb_v[roles.bd_filtrada] if roles.bd_filtrada else None

        # Detectar si es transpuesto por muestras horizontales (Semielaborado)
        is_transposed = _audit_transposed_formato(ws_fmt_f, ws_fmt_v, ws_bf_v, findings, fid_counter)
        if is_transposed:
            formato_orientation = "Transpuesto Horizontal (Bloques de Muestras por Columna)"
            for f in findings:
                if f.hoja == roles.formato:
                    transposed_already_flagged.add((f.hoja, f.celda))
        else:
            # Verificar si usa FILTER interno por días de semana (Matricial) o Tabular Vertical
            filter_in_fmt = 0
            for r in range(1, ws_fmt_f.max_row + 1):
                for c in range(1, ws_fmt_f.max_column + 1):
                    fs, _ = _get_formula_str(ws_fmt_f.cell(r, c).value)
                    if fs and "FILTER(" in fs.upper():
                        filter_in_fmt += 1
            formato_orientation = (
                "Matricial con FILTER interno (p. ej. Lunes-Domingo)"
                if filter_in_fmt >= 5
                else "Tabular Vertical (Fila a Fila vs BD_FILTRADA)"
            )

            # 4A. Detectar desfases de fila dentro de la misma fila de FORMATO y saltos verticales por columna
            col_seq: Dict[str, List[Tuple[int, int, str, str]]] = defaultdict(list)

            for r in range(1, ws_fmt_f.max_row + 1):
                row_bd_refs: List[Tuple[str, int, str, str]] = []
                for c in range(1, ws_fmt_f.max_column + 1):
                    fs, is_arr = _get_formula_str(ws_fmt_f.cell(r, c).value)
                    if not fs:
                        continue
                    refs = _find_bd_ref_in_formula(fs)
                    if refs:
                        unique_rows = sorted(set(x[1] for x in refs))
                        if len(unique_rows) == 1:
                            bd_r = unique_rows[0]
                            bd_cols = ",".join(sorted(set(x[0] for x in refs)))
                            col_let = get_column_letter(c)
                            coord = f"{col_let}{r}"
                            row_bd_refs.append((coord, bd_r, fs, bd_cols))
                            col_seq[col_let].append((r, bd_r, fs, bd_cols))

                # Desfase horizontal en la misma fila (ej. Cuchillos F4/G4 -> fila 5; Recepción P6 -> fila 5)
                if len(row_bd_refs) >= 3:
                    rcounts = Counter(x[1] for x in row_bd_refs)
                    if len(rcounts) > 1:
                        mode_r, mode_n = rcounts.most_common(1)[0]
                        if mode_n >= 2:
                            for coord, bd_r, fs, _ in row_bd_refs:
                                if bd_r != mode_r:
                                    prop = _replace_bd_filtrada_row(fs, bd_r, mode_r)
                                    fid_counter[0] += 1
                                    findings.append(Finding(
                                        id=f"F-{fid_counter[0]:03d}",
                                        modulo="M4 - Mapeo FORMATO",
                                        severidad="ALTA",
                                        hoja=roles.formato,
                                        celda=coord,
                                        categoria="Desfase de fila respecto a BD_FILTRADA",
                                        descripcion=(
                                            f"En la fila {r} de '{roles.formato}', {mode_n} columnas apuntan a la fila {mode_r} de "
                                            f"'{roles.bd_filtrada}', pero {coord} apunta a la fila {bd_r} (cruza datos de otro registro)."
                                        ),
                                        formula_actual=fs,
                                        valor_actual=str(ws_fmt_v[coord].value or ""),
                                        formula_propuesta=prop,
                                        auto_reparable=True,
                                    ))

            # 4B. Saltos de secuencia vertical en la misma columna de FORMATO (ej. Insumos Químicos fila 14->10, fila 15->12)
            #     Solo comparar celdas consecutivas que referencian la MISMA columna de BD_FILTRADA (para ignorar encabezados como H7=S4 vs H8=T4)
            already_row_shifted = {f.celda for f in findings if f.hoja == roles.formato and f.categoria == "Desfase de fila respecto a BD_FILTRADA"}
            for col_let, seq in col_seq.items():
                if len(seq) < 3:
                    continue
                # Agrupar por misma columna destino en BD_FILTRADA
                by_bdcol: Dict[str, List[Tuple[int, int, str]]] = defaultdict(list)
                for r_fmt, bd_r, fs, bd_cols in seq:
                    by_bdcol[bd_cols].append((r_fmt, bd_r, fs))

                for bd_cols, sub in by_bdcol.items():
                    if len(sub) < 3:
                        continue
                    sub.sort(key=lambda x: x[0])
                    # Base esperada multi-página: cada fila de datos (índice idx) debe incrementar +1 en BD_FILTRADA,
                    # tolerando saltos de filas físicas en FORMATO cuando hay encabezados repetidos de Página 2, 3...
                    base_r_fmt, base_bd_r, _ = sub[0]
                    if len(sub) >= 2 and (sub[1][0] - sub[0][0]) == 1 and (sub[1][1] - sub[0][1]) == 1:
                        for idx_pos, (r_fmt, bd_r, fs) in enumerate(sub):
                            coord = f"{col_let}{r_fmt}"
                            if coord in already_row_shifted:
                                continue
                            expected_bd_r = base_bd_r + idx_pos
                            if bd_r != expected_bd_r:
                                prop = _replace_bd_filtrada_row(fs, bd_r, expected_bd_r)
                                fid_counter[0] += 1
                                findings.append(Finding(
                                    id=f"F-{fid_counter[0]:03d}",
                                    modulo="M4 - Mapeo FORMATO",
                                    severidad="ALTA",
                                    hoja=roles.formato,
                                    celda=coord,
                                    categoria="Salto de secuencia vertical vs BD_FILTRADA",
                                    descripcion=(
                                        f"Salto de fila detectado en {coord}: referencia BD_FILTRADA fila {bd_r}, "
                                        f"pero en la secuencia lógica desde {col_let}{base_r_fmt}->fila {base_bd_r} "
                                        f"corresponde a la fila {expected_bd_r} (omite o duplica registros)."
                                    ),
                                    formula_actual=fs,
                                    valor_actual=str(ws_fmt_v[coord].value or ""),
                                    formula_propuesta=prop,
                                    auto_reparable=True,
                                ))

        # 4C. Detectar errores literales (#REF!, #NAME?, etc.) ocultos dentro de fórmulas en TODAS las hojas
        #     (ej. IFERROR(#REF!...) en Contrastación de Termómetros C21:I22 o cualquier otra hoja)
        bf_headers_map = {}
        day_col_ref = None
        if roles.bd_filtrada:
            ws_bf_v2 = wb_v[roles.bd_filtrada]
            for c in range(1, ws_bf_v2.max_column + 1):
                h = _norm(ws_bf_v2.cell(3, c).value)
                bf_headers_map[h] = get_column_letter(c)
                if "DIA" in h and "SEMANA" in h:
                    day_col_ref = get_column_letter(c)

        for sname in wb_f.sheetnames:
            ws_s = wb_f[sname]
            ws_sv = wb_v[sname]
            for r in range(1, ws_s.max_row + 1):
                for c in range(1, ws_s.max_column + 1):
                    coord = f"{get_column_letter(c)}{r}"
                    if (sname, coord) in transposed_already_flagged:
                        continue
                    fs, is_arr = _get_formula_str(ws_s.cell(r, c).value)
                    if not fs:
                        continue
                    found_errs = [e for e in EXCEL_ERRORS if e in fs]
                    if found_errs:
                        # Intentar proponer reparación inteligente para FILTER(...#REF!...) por día de semana
                        prop_f = ""
                        can_fix = False
                        if (
                            "FILTER(" in fs.upper()
                            and "#REF!" in fs
                            and roles.bd_filtrada
                            and day_col_ref
                        ):
                            row_lbl = _norm(ws_sv.cell(r, 1).value or ws_sv.cell(r, 2).value)
                            target_col = None
                            for h_key, col_l in bf_headers_map.items():
                                if ("OBSERV" in row_lbl and "OBSERV" in h_key) or (
                                    "INSPECTOR" in row_lbl and ("INSPECTOR" in h_key or "RESPONSABLE" in h_key or "EVALUADOR" in h_key)
                                ):
                                    target_col = col_l
                                    break
                            if target_col:
                                # Buscar rango de filas usado en otros FILTER de la misma hoja (ej. $4:$10)
                                rng_m = re.search(r"\$(\d+):\$[A-Z]+\$(\d+)", str(ws_s.cell(4, c).value.text if hasattr(ws_s.cell(4, c).value, "text") else ws_s.cell(4, c).value or ""))
                                r1, r2 = (rng_m.group(1), rng_m.group(2)) if rng_m else ("4", "10")
                                # Reemplazar primer #REF! por target_col y segundo #REF! por day_col_ref
                                parts = fs.split("#REF!")
                                if len(parts) == 3:
                                    prop_f = (
                                        f"{parts[0]}${target_col}${r1}:${target_col}${r2}"
                                        f"{parts[1]}${day_col_ref}${r1}:${day_col_ref}${r2}"
                                        f"{parts[2]}"
                                    )
                                    can_fix = True

                        fid_counter[0] += 1
                        findings.append(Finding(
                            id=f"F-{fid_counter[0]:03d}",
                            modulo="M1 - Errores Ocultos",
                            severidad="ALTA",
                            hoja=sname,
                            celda=coord,
                            categoria=f"Error {', '.join(found_errs)} oculto dentro de fórmula",
                            descripcion=(
                                f"La fórmula en {sname}!{coord} contiene {', '.join(found_errs)} "
                                "(posiblemente ocultado a la vista por IFERROR/SI.ERROR)."
                            ),
                            formula_actual=fs,
                            valor_actual=str(ws_sv[coord].value or ""),
                            formula_propuesta=prop_f,
                            auto_reparable=can_fix,
                            es_array_dinamico=is_arr,
                        ))

        # 5B. Auditoría de rangos SUM / AVERAGE incompletos en FORMATO (si aplica)
        sum_re = re.compile(r"(SUM|AVERAGE)\(\s*([A-Z]{1,3})(\d+):([A-Z]{1,3})(\d+)\s*\)", re.IGNORECASE)
        for r in range(1, ws_fmt_f.max_row + 1):
            for c in range(1, ws_fmt_f.max_column + 1):
                fs, _ = _get_formula_str(ws_fmt_f.cell(r, c).value)
                if not fs:
                    continue
                for m in sum_re.finditer(fs):
                    func, c1, r1, c2, r2 = m.group(1).upper(), m.group(2), int(m.group(3)), m.group(4), int(m.group(5))
                    # Si suma horizontalmente en la misma fila, revisar si inmediatamente después hay columnas numéricas omitidas
                    if r1 == r2 and c1 != c2:
                        idx2 = column_index_from_string(c2)
                        next_col = idx2 + 1
                        if next_col < c:
                            nxt_val = ws_fmt_v.cell(r1, next_col).value
                            if isinstance(nxt_val, (int, float)):
                                fid_counter[0] += 1
                                findings.append(Finding(
                                    id=f"F-{fid_counter[0]:03d}",
                                    modulo="M5 - Auditoría de Porcentajes/Totales",
                                    severidad="MEDIA",
                                    hoja=roles.formato,
                                    celda=f"{get_column_letter(c)}{r}",
                                    categoria=f"Posible rango incompleto en {func}",
                                    descripcion=(
                                        f"La fórmula {func}({c1}{r1}:{c2}{r2}) deja fuera la celda adyacente "
                                        f"{get_column_letter(next_col)}{r1} que contiene un valor numérico ({nxt_val})."
                                    ),
                                    formula_actual=fs,
                                    auto_reparable=False,
                                ))

        # 4D. Verificar encabezados repetidos de Página 2+ (ej. "Fecha:" con fecha fija sin vincular a Página 1)
        fecha_cells: List[Tuple[int, int, str, Any, Optional[str]]] = []
        for r in range(1, ws_fmt_f.max_row + 1):
            for c in range(1, min(ws_fmt_f.max_column, 12)):
                lbl = _norm(ws_fmt_v.cell(r, c).value).rstrip(":")
                if lbl == "FECHA":
                    val_next_f = ws_fmt_f.cell(r, c + 1).value
                    val_next_v = ws_fmt_v.cell(r, c + 1).value
                    fs_next, _ = _get_formula_str(val_next_f)
                    if val_next_f is not None:
                        fecha_cells.append((r, c + 1, f"{get_column_letter(c + 1)}{r}", val_next_v, fs_next))
        if len(fecha_cells) >= 2:
            p1_r, p1_c, p1_coord, p1_val, _ = fecha_cells[0]
            date_str_re = re.compile(r"^\d{1,4}[/-]\d{1,2}[/-]\d{1,4}")
            for pr, pc, pcoord, pval, pfs in fecha_cells[1:]:
                is_date_val = hasattr(pval, "year") or bool(date_str_re.match(str(pval).strip()))
                if pr >= p1_r + 5 and is_date_val and pfs is None and str(pval).strip() != str(p1_val).strip():
                    fid_counter[0] += 1
                    findings.append(Finding(
                        id=f"F-{fid_counter[0]:03d}",
                        modulo="M4 - Encabezado Multipágina",
                        severidad="ALTA",
                        hoja=roles.formato,
                        celda=pcoord,
                        categoria="Fecha fija desactualizada en Página 2+",
                        descripcion=(
                            f"El encabezado de Página 2 en {roles.formato}!{pcoord} tiene una fecha fija ('{pval}') "
                            f"distinta a la fecha principal de Página 1 en {p1_coord} ('{p1_val}'). "
                            f"Debe vincularse con fórmula (={p1_coord}) para evitar inconsistencias en auditoría."
                        ),
                        formula_actual=str(pval),
                        valor_actual=str(pval),
                        formula_propuesta=f"={p1_coord}",
                        auto_reparable=True,
                    ))

        # ── M7: Recomendaciones no destructivas de impresión / legibilidad en FORMATO ──
        tiny_fonts = 0
        for r in range(1, ws_fmt_f.max_row + 1):
            for c in range(1, ws_fmt_f.max_column + 1):
                cell = ws_fmt_f.cell(r, c)
                if cell.value is not None and cell.font and cell.font.size and cell.font.size < 7:
                    tiny_fonts += 1
        if tiny_fonts > 0:
            fid_counter[0] += 1
            findings.append(Finding(
                id=f"F-{fid_counter[0]:03d}",
                modulo="M7 - Legibilidad e Impresión",
                severidad="INFO",
                hoja=roles.formato,
                celda=f"({tiny_fonts} celdas)",
                categoria="Texto muy pequeño para impresión (< 7 pt)",
                descripcion=(
                    f"Se detectaron {tiny_fonts} celda(s) en '{roles.formato}' con tamaño de fuente menor a 7 pt. "
                    "Por seguridad de auditoría, el formato original no se modifica automáticamente; se sugiere revisar antes de imprimir."
                ),
                auto_reparable=False,
            ))

    # ── M6: Detección de referencias circulares ──
    cycles = _detect_circular_references(wb_f)
    for start_cell, cycle_path in cycles:
        sh, coord = start_cell.split("!", 1)
        fid_counter[0] += 1
        findings.append(Finding(
            id=f"F-{fid_counter[0]:03d}",
            modulo="M6 - Referencias Circulares",
            severidad="ALTA",
            hoja=sh,
            celda=coord,
            categoria="Referencia circular detectada",
            descripcion=f"Se detectó un ciclo de cálculo que ralentiza o invalida el libro: {cycle_path}",
            auto_reparable=False,
        ))

    wb_f.close()
    wb_v.close()

    return AuditReport(
        filename=filename,
        extension=ext,
        can_patch=can_patch,
        roles=roles,
        xml_inventory=xml_inv,
        connections=connections,
        formato_orientation=formato_orientation,
        filter_simulation=filter_sim,
        findings=findings,
        sheet_stats=sheet_stats,
        calc_columns_by_sheet=calc_columns_by_sheet,
    )
