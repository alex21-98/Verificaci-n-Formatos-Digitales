"""
Paleta de colores corporativa estandarizada para plantillas Excel de Calidad (QA).
Diseñada con alto contraste (WCAG AA/AAA) para lectura en pantalla e impresión.
"""

CORPORATE_PALETTE = {
    "header_odbc_bg": "1B4332",        # Verde Agro Profundo (columnas crudas ODBC)
    "header_odbc_fg": "FFFFFF",        # Blanco negrita
    "header_calc_bg": "1E3A5F",        # Azul Pizarra Corporativo (columnas calculadas)
    "header_calc_fg": "FFFFFF",        # Blanco negrita
    "header_aux_bg": "2D6A4F",         # Verde Salvia Oscuro (BD_FILTRADA / FILTROS)
    "header_aux_fg": "FFFFFF",         # Blanco negrita
    "filter_key_bg": "D8F3DC",         # Verde Menta Suave (claves y filtros activos)
    "filter_key_fg": "081C15",         # Verde Bosque Oscuro negrita
    "zebra_even_bg": "F4F6F8",         # Gris Hielo Neutro (filas alternas)
    "zebra_odd_bg": "FFFFFF",          # Blanco puro
    "text_dark": "1F2937",             # Gris Carbón
    "border_soft": "CBD5E1",           # Gris Acero Suave
    "subtotal_bg": "E2E8F0",           # Azul Niebla
    "subtotal_fg": "0F172A",           # Azul Noche negrita
    "alert_crit_bg": "FEE2E2",         # Rojo Coral Suave
    "alert_crit_fg": "991B1B",         # Rojo Carmesí Oscuro
    "alert_warn_bg": "FEF3C7",         # Ámbar Suave
    "alert_warn_fg": "92400E",         # Ámbar Oscuro
}

PALETTE_TABLE = [
    ("Encabezado ODBC (BD / BD_REPORTE)", "Verde Agro Profundo", "#1B4332", "#FFFFFF"),
    ("Columnas Calculadas (SEMANA, CONCATENADO...)", "Azul Pizarra Corporativo", "#1E3A5F", "#FFFFFF"),
    ("Encabezado Auxiliar (BD_FILTRADA / FILTROS)", "Verde Salvia Oscuro", "#2D6A4F", "#FFFFFF"),
    ("Clave / Celda de Filtro Activo (B1/C1)", "Verde Menta Suave", "#D8F3DC", "#081C15"),
    ("Filas Alternas (Zebra)", "Gris Hielo Neutro", "#F4F6F8", "#1F2937"),
    ("Bordes de Tabla", "Gris Acero Suave", "#CBD5E1", "—"),
    ("Subtotales / Totales", "Azul Niebla", "#E2E8F0", "#0F172A"),
    ("Alerta Crítica / Error", "Rojo Coral Suave", "#FEE2E2", "#991B1B"),
    ("Alerta Preventiva / Advertencia", "Ámbar Suave", "#FEF3C7", "#92400E"),
]
