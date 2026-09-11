import os

# ── Datos institucionales ──────────────────────────────────────────────────
INSTITUTION       = "EDENORTE"
PROJECT_NAME      = "Diagnóstico Social y Comercial"
SUBPROJECT        = "COTU-103"
LOT               = "Lote 5"
REPORT_DATE       = "Septiembre 2026"
CITY              = "Villa La Mata"
COUNTRY           = "República Dominicana"
HEADER_TITLE      = "EDENORTE – Diagnóstico Social y Comercial"

# ── Rutas ──────────────────────────────────────────────────────────────────
BASE_DIR    = os.path.dirname(os.path.abspath(__file__))
DATA_DIR    = os.path.join(BASE_DIR, "data")
OUTPUT_DIR  = os.path.join(BASE_DIR, "output")
CHARTS_DIR  = os.path.join(OUTPUT_DIR, "charts")
WORD_DIR    = os.path.join(OUTPUT_DIR, "word")
PDF_DIR     = os.path.join(OUTPUT_DIR, "pdf")
VAL_DIR     = os.path.join(BASE_DIR, "validation")

EXCEL_FILE  = os.path.join(DATA_DIR, "encuestas_hogares_lote5.xlsx")

OUTPUT_DOCX = os.path.join(WORD_DIR, "informe_diagnostico_social_comercial.docx")
OUTPUT_PDF  = os.path.join(PDF_DIR,  "informe_diagnostico_social_comercial.pdf")
OUTPUT_STATS= os.path.join(OUTPUT_DIR, "resultados_estadisticos.xlsx")
OUTPUT_VAL  = os.path.join(VAL_DIR,  "validacion_resultados.txt")

# ── Hojas ──────────────────────────────────────────────────────────────────
HOUSEHOLDS_SHEET  = "Encuesta de Hogares"
BUSINESSES_SHEET  = "Encuesta de Comercios"

# ── Diseño ─────────────────────────────────────────────────────────────────
PAGE_SIZE  = "letter"   # letter or A4
MARGINS_CM = 2.5        # cm
FONT_NAME  = "Calibri"
FONT_SIZE_BODY  = 11
FONT_SIZE_TITLE = 14

# Paleta de colores institucional (azul oscuro + celeste + grises)
COLOR_PRIMARY   = "#1F4E79"   # azul oscuro
COLOR_SECONDARY = "#2E86C1"   # azul medio
COLOR_ACCENT    = "#AED6F1"   # celeste claro
COLOR_TEXT      = "#212121"
COLOR_GRID      = "#E0E0E0"
COLOR_TABLE_HDR = "#1F4E79"
COLOR_TABLE_ALT = "#EBF5FB"

# Colores para barras de gráficos (lista)
BAR_COLORS = [
    "#2E86C1", "#1F4E79", "#5DADE2", "#85C1E9",
    "#AED6F1", "#154360", "#1A5276", "#21618C"
]
