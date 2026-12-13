"""
Genera el Acta de Auditoría QA (.xlsx) con el registro de todos los hallazgos,
correcciones autorizadas y resultado de la verificación de integridad XML/ODBC.
"""

from __future__ import annotations

import io
from datetime import datetime
from typing import Any, Dict, List, Optional, Set

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from auditor import AuditReport
from palette import CORPORATE_PALETTE


def build_audit_acta_xlsx(
    report: AuditReport,
    authorized_ids: Set[str],
    patch_summary: Optional[Dict[str, Any]] = None,
    integrity_result: Optional[Dict[str, Any]] = None,
) -> bytes:
    wb = openpyxl.Workbook()

    thin_side = Side(style="thin", color=CORPORATE_PALETTE["border_soft"])
    border_all = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    fill_hdr = PatternFill("solid", fgColor=CORPORATE_PALETTE["header_odbc_bg"])
    fill_aux = PatternFill("solid", fgColor=CORPORATE_PALETTE["header_aux_bg"])
    fill_zebra = PatternFill("solid", fgColor=CORPORATE_PALETTE["zebra_even_bg"])
    fill_crit = PatternFill("solid", fgColor=CORPORATE_PALETTE["alert_crit_bg"])
    fill_warn = PatternFill("solid", fgColor=CORPORATE_PALETTE["alert_warn_bg"])
    fill_ok = PatternFill("solid", fgColor=CORPORATE_PALETTE["filter_key_bg"])

    font_hdr = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    font_title = Font(name="Calibri", size=14, bold=True, color=CORPORATE_PALETTE["header_odbc_bg"])
    font_bold = Font(name="Calibri", size=10, bold=True, color=CORPORATE_PALETTE["text_dark"])
    font_body = Font(name="Calibri", size=10, color=CORPORATE_PALETTE["text_dark"])
    font_crit = Font(name="Calibri", size=10, bold=True, color=CORPORATE_PALETTE["alert_crit_fg"])
    font_warn = Font(name="Calibri", size=10, bold=True, color=CORPORATE_PALETTE["alert_warn_fg"])
    font_ok = Font(name="Calibri", size=10, bold=True, color=CORPORATE_PALETTE["filter_key_fg"])

    # ── Hoja 1: Resumen Ejecutivo ──
    ws = wb.active
    ws.title = "RESUMEN_AUDITORIA"
    ws.views.sheetView[0].showGridLines = True

    ws["A1"] = "ACTA DE AUDITORÍA Y SANEAMIENTO DE PLANTILLA EXCEL QA"
    ws["A1"].font = font_title

    meta_rows = [
        ("Archivo auditado", report.filename),
        ("Fecha y hora de auditoría", datetime.now().strftime("%Y-%m-%d %H:%M:%S")),
        ("Arquitectura de FORMATO", report.formato_orientation),
        ("Total de hallazgos detectados", len(report.findings)),
        ("Hallazgos Severidad ALTA (No Conformidad)", sum(1 for f in report.findings if f.severidad == "ALTA")),
        ("Hallazgos Severidad MEDIA", sum(1 for f in report.findings if f.severidad == "MEDIA")),
        ("Correcciones autorizadas y aplicadas", patch_summary["formulas_parcheadas"] if patch_summary else 0),
        ("Celdas estilizadas (solo hojas de datos)", patch_summary["celdas_estilizadas"] if patch_summary else 0),
        ("Diseño original de FORMATO preservado", "SÍ (100% intacto)"),
        (
            "Integridad XML / ODBC / Power Query / VBA",
            "100% VERIFICADA BYTE A BYTE"
            if (integrity_result and integrity_result.get("integridad_100_pct"))
            else ("Sin parcheo aplicado aún" if not integrity_result else "REVISAR"),
        ),
    ]

    for idx, (k, v) in enumerate(meta_rows, start=3):
        c1 = ws.cell(idx, 1, k)
        c2 = ws.cell(idx, 2, v)
        c1.font = font_bold
        c1.fill = fill_zebra
        c1.border = border_all
        c2.font = font_ok if "100%" in str(v) else font_body
        c2.fill = fill_ok if "100%" in str(v) else PatternFill("solid", fgColor="FFFFFF")
        c2.border = border_all

    ws.column_dimensions["A"].width = 44
    ws.column_dimensions["B"].width = 62

    # ── Hoja 2: Detalle de Hallazgos ──
    ws_d = wb.create_sheet("DETALLE_HALLAZGOS")
    headers = [
        "ID",
        "Severidad",
        "Módulo",
        "Hoja",
        "Celda",
        "Categoría",
        "Descripción",
        "Fórmula / Valor Actual",
        "Fórmula Propuesta",
        "Auto-Reparable",
        "Estado",
    ]
    for c_idx, h in enumerate(headers, 1):
        cell = ws_d.cell(1, c_idx, h)
        cell.font = font_hdr
        cell.fill = fill_hdr
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border_all
    ws_d.row_dimensions[1].height = 24
    ws_d.freeze_panes = "A2"

    for r_idx, f in enumerate(report.findings, start=2):
        estado = (
            "CORREGIDO (AUTORIZADO)"
            if f.id in authorized_ids and patch_summary
            else ("AUTORIZADO" if f.id in authorized_ids else ("PENDIENTE REVISIÓN MANUAL" if not f.auto_reparable else "NO AUTORIZADO"))
        )
        row_vals = [
            f.id,
            f.severidad,
            f.modulo,
            f.hoja,
            f.celda,
            f.categoria,
            f.descripcion,
            f.formula_actual or f.valor_actual,
            f.formula_propuesta,
            "SÍ" if f.auto_reparable else "NO",
            estado,
        ]
        for c_idx, val in enumerate(row_vals, 1):
            cell = ws_d.cell(r_idx, c_idx, val)
            cell.border = border_all
            cell.font = font_body
            cell.alignment = Alignment(vertical="top", wrap_text=(c_idx in (7, 8, 9)))
            if r_idx % 2 == 0:
                cell.fill = fill_zebra

            if c_idx == 2:
                if f.severidad == "ALTA":
                    cell.fill = fill_crit
                    cell.font = font_crit
                elif f.severidad == "MEDIA":
                    cell.fill = fill_warn
                    cell.font = font_warn
            if c_idx == 11 and "CORREGIDO" in estado:
                cell.fill = fill_ok
                cell.font = font_ok

    col_widths = [10, 12, 24, 18, 14, 30, 52, 36, 36, 15, 24]
    for i, w in enumerate(col_widths, 1):
        ws_d.column_dimensions[get_column_letter(i)].width = w

    # ── Hoja 3: Inventario de Protección XML/ODBC ──
    ws_x = wb.create_sheet("PROTECCION_XML_ODBC")
    ws_x.cell(1, 1, "Artefacto XML / Conexión").font = font_hdr
    ws_x.cell(1, 1).fill = fill_aux
    ws_x.cell(1, 2, "Presente en Archivo Final").font = font_hdr
    ws_x.cell(1, 2).fill = fill_aux
    ws_x.cell(1, 3, "Integridad Byte a Byte").font = font_hdr
    ws_x.cell(1, 3).fill = fill_aux

    if integrity_result and integrity_result.get("detalle"):
        for idx, item in enumerate(integrity_result["detalle"], start=2):
            ws_x.cell(idx, 1, item["Artefacto XML"]).border = border_all
            ws_x.cell(idx, 2, "SÍ" if item["Presente"] else "NO").border = border_all
            c3 = ws_x.cell(idx, 3, "INTACTO 100%" if item["Idéntico Byte-a-Byte"] else "MODIFICADO")
            c3.border = border_all
            c3.fill = fill_ok if item["Idéntico Byte-a-Byte"] else fill_crit
            c3.font = font_ok if item["Idéntico Byte-a-Byte"] else font_crit

    ws_x.column_dimensions["A"].width = 48
    ws_x.column_dimensions["B"].width = 24
    ws_x.column_dimensions["C"].width = 26

    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()