"""
Auditor y Saneador Quirúrgico de Plantillas Excel QA (ODBC / Power Query / VBA).
Aplicación Web Streamlit — 100% ejecutable desde navegador sin instalar software en PC corporativa.
"""

from __future__ import annotations

import os
import pandas as pd
import streamlit as st

from auditor import AuditReport, audit_workbook
from palette import CORPORATE_PALETTE, PALETTE_TABLE
from report_exporter import build_audit_acta_xlsx
from xml_patcher import patch_workbook_surgically, verify_xml_integrity

st.set_page_config(
    page_title="Auditor QA Excel | ODBC & Integridad",
    page_icon="🛡️",
    layout="wide",
    initial_sidebar_state="expanded",
)

# ── Estilos corporativos UI ──
st.markdown(
    f"""
    <style>
        .main-banner {{
            background: linear-gradient(90deg, #{CORPORATE_PALETTE['header_odbc_bg']} 0%, #{CORPORATE_PALETTE['header_calc_bg']} 100%);
            color: white;
            padding: 1.15rem 1.5rem;
            border-radius: 10px;
            margin-bottom: 1rem;
        }}
        .main-banner h2 {{ margin: 0; font-size: 1.45rem; color: white; }}
        .main-banner p {{ margin: 0.3rem 0 0 0; font-size: 0.92rem; opacity: 0.92; }}
        .badge-ok {{
            background-color: #{CORPORATE_PALETTE['filter_key_bg']};
            color: #{CORPORATE_PALETTE['filter_key_fg']};
            padding: 4px 10px; border-radius: 6px; font-weight: 600; font-size: 0.85rem;
        }}
        .badge-crit {{
            background-color: #{CORPORATE_PALETTE['alert_crit_bg']};
            color: #{CORPORATE_PALETTE['alert_crit_fg']};
            padding: 4px 10px; border-radius: 6px; font-weight: 600; font-size: 0.85rem;
        }}
    </style>
    """,
    unsafe_allow_html=True,
)

st.markdown(
    """
    <div class="main-banner">
        <h2>🛡️ Auditor y Saneador Quirúrgico de Plantillas Excel QA</h2>
        <p>Audita fórmulas, cruces BD_REPORTE ↔ BD_FILTRADA ↔ FORMATO, aplica paleta corporativa solo en hojas de datos y conserva intactas las conexiones ODBC / Power Query / VBA.</p>
    </div>
    """,
    unsafe_allow_html=True,
)


def _reset_session():
    for key in (
        "raw_bytes",
        "filename",
        "report",
        "patched_bytes",
        "patch_summary",
        "integrity_result",
        "authorized_ids",
        "uploader_key",
    ):
        if key == "uploader_key":
            st.session_state["uploader_key"] = st.session_state.get("uploader_key", 0) + 1
        elif key in st.session_state:
            del st.session_state[key]


if "uploader_key" not in st.session_state:
    st.session_state["uploader_key"] = 0

# ── Sidebar: Paleta corporativa y control de sesión ──
with st.sidebar:
    st.subheader("🎨 Paleta Corporativa Activa")
    st.caption("Se aplica únicamente en `BD`, `BD_REPORTE`, `FILTROS` y `BD_FILTRADA`. La hoja `FORMATO` mantiene su diseño oficial intacto.")
    for rol, nombre, hex_bg, hex_fg in PALETTE_TABLE[:6]:
        st.markdown(
            f"<div style='display:flex;align-items:center;margin-bottom:6px;'>"
            f"<span style='display:inline-block;width:18px;height:18px;border-radius:4px;background:{hex_bg};border:1px solid #94A3B8;margin-right:8px;'></span>"
            f"<span style='font-size:0.82rem;'><b>{rol}</b> ({hex_bg})</span></div>",
            unsafe_allow_html=True,
        )

    st.divider()
    st.subheader("🔒 Reglas de Seguridad")
    st.markdown(
        "- **ODBC / Power Query:** Intacto byte a byte\n"
        "- **Macros VBA (`.xlsm`):** Intactas\n"
        "- **Matrices dinámicas (`FILTER`):** `metadata.xml` protegido\n"
        "- **Desplegables (`x14`):** Protegidos\n"
        "- **Hoja `FORMATO`:** Diseño e impresión originales intactos"
    )

# ── Gestión de sesión: preguntar si continuar con archivo actual o iniciar desde cero ──
if "report" in st.session_state and st.session_state["report"] is not None:
    st.info(
        f"📂 Archivo cargado actualmente en sesión: **{st.session_state['filename']}**. "
        "¿Deseas continuar trabajando con estos datos o empezar desde cero para subir un nuevo archivo?"
    )
    col_cont, col_reset, _ = st.columns([1.4, 1.8, 3])
    with col_reset:
        if st.button("🔄 Iniciar desde cero (Subir nuevo Excel)", type="secondary", use_container_width=True):
            _reset_session()
            st.rerun()

# ── Paso 1: Carga de archivo ──
if "report" not in st.session_state:
    uploaded = st.file_uploader(
        "Sube tu plantilla Excel para auditar (.xlsx, .xlsm o .xlsb solo diagnóstico)",
        type=["xlsx", "xlsm", "xlsb"],
        key=f"excel_uploader_{st.session_state['uploader_key']}",
    )
    if uploaded is not None:
        raw_bytes = uploaded.read()
        with st.spinner("Ejecutando auditoría forense de 8 módulos sobre el libro Excel..."):
            report = audit_workbook(raw_bytes, uploaded.name)
        st.session_state["raw_bytes"] = raw_bytes
        st.session_state["filename"] = uploaded.name
        st.session_state["report"] = report
        st.session_state["patched_bytes"] = None
        st.session_state["patch_summary"] = None
        st.session_state["integrity_result"] = None
        st.session_state["authorized_ids"] = set()
        st.rerun()
    else:
        st.stop()

report: AuditReport = st.session_state["report"]

# ── KPIs principales ──
alta_n = sum(1 for f in report.findings if f.severidad == "ALTA")
media_n = sum(1 for f in report.findings if f.severidad == "MEDIA")
baja_n = sum(1 for f in report.findings if f.severidad in ("BAJA", "INFO"))
autofix_n = sum(1 for f in report.findings if f.auto_reparable)

k1, k2, k3, k4, k5 = st.columns(5)
k1.metric("🚨 Críticos (NC Alta)", alta_n)
k2.metric("⚠️ Advertencias (Media)", media_n)
k3.metric("ℹ️ Optimización / Info", baja_n)
k4.metric("🛠️ Auto-Reparables", autofix_n)
k5.metric("🔌 Conexiones ODBC/PQ", len(report.connections))

# ── Pestañas del diagnóstico ──
tab_diag, tab_autorizar, tab_estructura, tab_descarga = st.tabs(
    [
        "1️⃣ Diagnóstico y Cruce BD_FILTRADA",
        "2️⃣ Autorizar Correcciones y Estilo",
        "3️⃣ Estructura y Protección XML/ODBC",
        "4️⃣ Descarga y Acta de Auditoría",
    ]
)

with tab_diag:
    st.subheader("Simulación en vivo: FILTROS ↔ BD_FILTRADA ↔ BD_REPORTE")
    if report.filter_simulation:
        sim = report.filter_simulation
        s1, s2, s3, s4 = st.columns(4)
        s1.metric("Celda Clave", sim.get("celda_clave", "-"))
        s2.metric("Coincidencias Exactas BD", sim.get("coincidencias_exactas_bd", 0))
        s3.metric("Coincidencias sin Espacios", sim.get("coincidencias_sin_espacios_bd", 0))
        s4.metric("Filas en BD_FILTRADA", sim.get("estado_cache", "-"))
        st.caption(f"Clave concatenada activa: `{sim.get('clave_actual', '')}` | Orientación `FORMATO`: **{report.formato_orientation}**")
    else:
        st.caption(f"Orientación detectada en `FORMATO`: **{report.formato_orientation}**")

    st.subheader("Detalle Completo de Hallazgos")
    if not report.findings:
        st.success("✅ No se detectaron errores ni anomalías en este libro Excel.")
    else:
        df_all = pd.DataFrame([f.to_dict() for f in report.findings])
        sev_filter = st.multiselect(
            "Filtrar por severidad",
            options=["ALTA", "MEDIA", "BAJA", "INFO"],
            default=["ALTA", "MEDIA", "BAJA", "INFO"],
        )
        df_view = df_all[df_all["severidad"].isin(sev_filter)][
            ["id", "severidad", "modulo", "hoja", "celda", "categoria", "descripcion", "formula_actual", "formula_propuesta", "auto_reparable"]
        ]
        st.dataframe(df_view, use_container_width=True, hide_index=True)

with tab_autorizar:
    st.subheader("Control Humano: Autorización Explícita de Cambios")
    if not report.can_patch:
        st.warning(
            "Este archivo es binario (`.xlsb`). Guárdalo desde Excel como `.xlsm` (si usa macros) o `.xlsx` "
            "y súbelo nuevamente para habilitar la reparación quirúrgica conservando conexiones ODBC."
        )
    else:
        st.write(
            "Ningún cambio se aplica sin tu autorización. Marca las correcciones de fórmulas que deseas ejecutar "
            "y define si deseas aplicar la paleta corporativa en las hojas de datos (`BD`, `BD_REPORTE`, `FILTROS`, `BD_FILTRADA`)."
        )

        apply_style = st.checkbox(
            "🎨 Aplicar paleta corporativa estandarizada SOLO en hojas de datos (mantiene FORMATO 100% original)",
            value=True,
        )

        repairable = [f for f in report.findings if f.auto_reparable]
        selected_ids = set()

        if repairable:
            c_btn1, c_btn2, _ = st.columns([1.3, 1.5, 3])
            default_mode = st.radio(
                "Preselección rápida:",
                ["Solo Críticos (ALTA)", "Todos los auto-reparables", "Ninguno (selección manual)"],
                horizontal=True,
            )

            df_rep = pd.DataFrame(
                [
                    {
                        "Autorizar": (
                            True
                            if (default_mode == "Todos los auto-reparables")
                            or (default_mode == "Solo Críticos (ALTA)" and f.severidad == "ALTA")
                            else False
                        ),
                        "ID": f.id,
                        "Severidad": f.severidad,
                        "Hoja": f.hoja,
                        "Celda": f.celda,
                        "Problema": f.categoria,
                        "Fórmula Actual": f.formula_actual,
                        "Fórmula Propuesta": f.formula_propuesta,
                    }
                    for f in repairable
                ]
            )

            edited_df = st.data_editor(
                df_rep,
                use_container_width=True,
                hide_index=True,
                disabled=["ID", "Severidad", "Hoja", "Celda", "Problema", "Fórmula Actual", "Fórmula Propuesta"],
            )
            selected_ids = set(edited_df[edited_df["Autorizar"] == True]["ID"].tolist())
            st.caption(f"Correcciones marcadas para aplicar: **{len(selected_ids)}** de {len(repairable)} auto-reparables.")
        else:
            st.info("No hay fórmulas pendientes de auto-reparación. Puedes aplicar igualmente la paleta corporativa en hojas de datos.")

        if st.button("✅ Autorizar y Generar Excel Reparado (XML/ODBC Intacto)", type="primary"):
            authorized_findings = [f for f in repairable if f.id in selected_ids]
            with st.spinner("Ejecutando parcheo quirúrgico OpenXML y verificando integridad byte a byte..."):
                patched_bytes, patch_sum = patch_workbook_surgically(
                    st.session_state["raw_bytes"],
                    report,
                    authorized_findings,
                    apply_corporate_style=apply_style,
                )
                integ = verify_xml_integrity(st.session_state["raw_bytes"], patched_bytes)

            st.session_state["patched_bytes"] = patched_bytes
            st.session_state["patch_summary"] = patch_sum
            st.session_state["integrity_result"] = integ
            st.session_state["authorized_ids"] = selected_ids

            if integ["integridad_100_pct"] and not patch_sum["errores_parcheo"]:
                st.success(
                    f"✅ Proceso completado: {patch_sum['formulas_parcheadas']} fórmula(s) corregidas, "
                    f"{patch_sum['celdas_estilizadas']} celdas estilizadas en {patch_sum['hojas_estilizadas']}. "
                    f"Integridad XML/ODBC/VBA verificada al 100% ({integ['artefactos_verificados']} artefactos intactos). "
                    "Ve a la pestaña **4️⃣ Descarga y Acta de Auditoría**."
                )
            else:
                st.error(f"⚠️ Se detectaron alertas en la verificación: {patch_sum['errores_parcheo']}")

with tab_estructura:
    st.subheader("Mapa de Hojas Detectadas")
    st.dataframe(pd.DataFrame(report.sheet_stats), use_container_width=True, hide_index=True)

    st.subheader("Conexiones ODBC / Power Query Protegidas")
    if report.connections:
        st.dataframe(pd.DataFrame(report.connections), use_container_width=True, hide_index=True)
    else:
        st.info("No se encontraron conexiones activas en `xl/connections.xml`.")

    st.subheader("Inventario de Artefactos OpenXML Protegidos")
    st.json(report.xml_inventory)

with tab_descarga:
    st.subheader("Descarga de Entregables")
    base_name, ext = os.path.splitext(report.filename)

    if st.session_state.get("patched_bytes"):
        integ = st.session_state["integrity_result"]
        psum = st.session_state["patch_summary"]

        if integ["integridad_100_pct"]:
            st.markdown(
                f"<span class='badge-ok'>🔒 VERIFICADO 100% INTACTO: {integ['artefactos_verificados']} artefactos XML/ODBC/PQ/VBA "
                f"| Validaciones x14: {integ['x14_validaciones_orig']} → {integ['x14_validaciones_nuevo']}</span>",
                unsafe_allow_html=True,
            )
        st.write("")

        col_d1, col_d2 = st.columns(2)
        with col_d1:
            st.download_button(
                label=f"⬇️ Descargar Excel Reparado ({base_name}_CORREGIDO{ext})",
                data=st.session_state["patched_bytes"],
                file_name=f"{base_name}_CORREGIDO{ext}",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
                use_container_width=True,
            )
            st.caption("Al abrirlo en Excel, `fullCalcOnLoad=1` recalculará automáticamente todas las fórmulas reparadas.")

        with col_d2:
            acta_bytes = build_audit_acta_xlsx(
                report,
                st.session_state.get("authorized_ids", set()),
                psum,
                integ,
            )
            st.download_button(
                label="📋 Descargar Acta de Auditoría QA (.xlsx)",
                data=acta_bytes,
                file_name=f"ACTA_AUDITORIA_{base_name}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
            )

        with st.expander("🔍 Ver tabla de verificación byte a byte de artefactos XML/ODBC"):
            st.dataframe(pd.DataFrame(integ["detalle"]), use_container_width=True, hide_index=True)
    else:
        st.info("Aún no has autorizado la generación del archivo reparado. Puedes descargar igualmente el Acta de Diagnóstico inicial:")
        acta_diag = build_audit_acta_xlsx(report, set(), None, None)
        st.download_button(
            label="📋 Descargar Acta de Diagnóstico Inicial (.xlsx)",
            data=acta_diag,
            file_name=f"ACTA_DIAGNOSTICO_{base_name}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )