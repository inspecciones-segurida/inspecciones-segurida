"""
Configuración del generador de informes de diagnóstico social y comercial.

Para reutilizar el sistema con otro levantamiento, normalmente basta con cambiar:
  1. HOUSEHOLDS_FILE / BUSINESSES_FILE (y, si se conocen, las hojas);
  2. los datos institucionales de la portada;
  3. CONDITIONAL_QUESTIONS si el cuestionario cambia.

Todo valor dejado vacío ("") se detecta desde el Excel cuando es posible (p. ej. LOT)
o se muestra como marcador visible "[COMPLETAR: ...]" en el informe. El sistema
NUNCA inventa datos institucionales.
"""
import os

# ═════════════════════════════════════════════════════════════════════════════
# 1. DATOS INSTITUCIONALES (portada, encabezado)
# ═════════════════════════════════════════════════════════════════════════════
INSTITUTION        = "EDENORTE"
INSTITUTION_FULL   = "EMPRESA DISTRIBUIDORA DE ELECTRICIDAD DEL NORTE (EDENORTE)"
INSTITUTION_UNITS  = ["UNIDAD EJECUTORA DE PROYECTOS (UEP)",
                      "DIRECCIÓN DE PROYECTOS FINANCIADOS"]
PROJECT_NAME       = ("PROGRAMA DE MEJORAMIENTO DE REDES MEDIA Y BAJA TENSIÓN Y "
                      "NORMALIZACIÓN DE CLIENTES DE LAS EMPRESAS DISTRIBUIDORAS DE "
                      "ELECTRICIDAD A NIVEL NACIONAL")
LOAN               = "Préstamo BIRF 9624-DO"
REPORT_STAGE       = "Informe Etapa 3 Estrategia de Gestión Social"
REPORT_SUBTITLE    = ["Diagnóstico de las características socioeconómicas de las comunidades.",
                      "Diagnóstico del estado actual de la prestación del servicio de energía."]
SUBPROJECT         = ""          # p. ej. "SALC-101"  (no se deduce: el Excel tiene variantes de escritura)
LOT                = ""          # vacío → se toma de la columna "Lote" del Excel (si es única)
SUBPROJECT_CODE    = ""          # código interno opcional
REPORT_DATE        = ""          # vacío → mes y año de generación
CITY               = ""          # ciudad de emisión del informe
COUNTRY            = "República Dominicana"
HEADER_TITLE       = "EDENORTE – Diagnóstico social y comercial"

# Sección IV (presentación a partes interesadas). Información que NO está en las
# encuestas: completar con los registros de la actividad. Lista de dicts:
# {"zona": "...", "fecha": "...", "participantes": "...", "partes": "..."}
STAKEHOLDER_PRESENTATIONS = []

# ═════════════════════════════════════════════════════════════════════════════
# 2. FUENTES DE DATOS
# ═════════════════════════════════════════════════════════════════════════════
BASE_DIR   = os.path.dirname(os.path.abspath(__file__))
DATA_DIR   = os.path.join(BASE_DIR, "data")
RAW_DIR    = os.path.join(DATA_DIR, "raw")       # copias intactas (solo lectura)

# Pueden ser el mismo archivo (dos hojas) o dos archivos distintos.
HOUSEHOLDS_FILE  = os.path.join(RAW_DIR, "encuestas_hogares_lote6.xlsx")
BUSINESSES_FILE  = os.path.join(RAW_DIR, "encuestas_comercios_lote6.xlsx")
HOUSEHOLDS_SHEET = ""   # vacío → detección automática (nombre con "hogar")
BUSINESSES_SHEET = ""   # vacío → detección automática (nombre con "comerc")

# PDF modelo (opcional). Si existe, se usa para la comparación visual (paso 17).
MODEL_PDF = os.path.join(DATA_DIR, "modelo", "modelo_informe.pdf")

# ═════════════════════════════════════════════════════════════════════════════
# 3. SALIDAS
# ═════════════════════════════════════════════════════════════════════════════
OUTPUT_DIR   = os.path.join(BASE_DIR, "output")
CHARTS_DIR   = os.path.join(OUTPUT_DIR, "charts")
VAL_DIR      = os.path.join(BASE_DIR, "validation")
PREVIEW_DIR  = os.path.join(VAL_DIR, "preview")
OUTPUT_DOCX  = os.path.join(OUTPUT_DIR, "informe_diagnostico_social_comercial.docx")
OUTPUT_PDF   = os.path.join(OUTPUT_DIR, "informe_diagnostico_social_comercial.pdf")
OUTPUT_STATS = os.path.join(OUTPUT_DIR, "resultados_estadisticos.xlsx")
OUTPUT_VAL   = os.path.join(VAL_DIR, "validacion_resultados.txt")
OUTPUT_DIAG  = os.path.join(VAL_DIR, "diagnostico_tecnico.md")

# ═════════════════════════════════════════════════════════════════════════════
# 4. REGLAS DE ANÁLISIS
# ═════════════════════════════════════════════════════════════════════════════
# Columnas de identificación / control (no son preguntas). Además, cualquier
# columna cuyo encabezado no empiece por un número de pregunta ("12.", "12a.")
# se trata como metadato.
META_COLUMNS = ["No.", "Fecha", "Lote", "Entrevistador", "Supervisor", "Distrito municipal",
                "Municipio", "Provincia", "Región", "Sector", "Subsector", "Subproyecto",
                "Zona", "Archivo de origen", "Registrado el"]

# Separador de subcolumnas de una misma pregunta (p. ej. "7. Gastos ... · Educación")
GROUP_SEPARATOR = " · "
# Grupos cuyos valores son conteos de personas (se reporta "al menos una" y total).
COUNT_GROUPS = ["5. Cantidad de personas por discapacidad"]

# Respuestas combinadas (p. ej. "2,3. 2,3"): si representan al menos este
# porcentaje de las respuestas válidas, la pregunta se analiza como de respuesta
# múltiple. Por debajo, la combinación se conserva como categoría propia y se
# reporta como inconsistencia (no se reasigna).
MULTI_RESPONSE_THRESHOLD = 0.05
MULTI_RESPONSE_FORCE = []   # columnas a forzar como respuesta múltiple

# Códigos/etiquetas que significan "No sabe / No responde". Se conservan como
# respuesta válida (categoría visible en tablas) y se contabilizan aparte.
NSNR_CODES = ["99"]
NSNR_PATTERNS = [r"no\s*sabe", r"no\s*responde"]
NA_PATTERNS = [r"^n/?a$", r"no\s*aplica"]

# Rangos lógicos para variables numéricas (patrón regex sobre el encabezado).
# Valores fuera de rango se EXCLUYEN del cálculo y se documentan.
VALID_RANGES = {
    r"[Hh]oras": (0, 24),
    r"personas viven": (1, 50),
}

# Preguntas condicionadas: columna → (columna filtro, códigos que habilitan, descripción).
# Si la columna filtro no tiene códigos (p. ej. "cualquier respuesta"), usar None.
CONDITIONAL_QUESTIONS = {
    "hogares": {
        "5. Cantidad de personas por discapacidad": ("4. ¿Residen personas con discapacidad?", ["1"], "los hogares que declararon residir personas con discapacidad"),
        "11. Razones que le han impedido contratarse": ("10. Condición del servicio eléctrico", ["1", "4"], "los hogares sin contrato (conexión sin contrato o sin servicio eléctrico)"),
        "12a. Consumo mensual (KWH)": ("10. Condición del servicio eléctrico", ["2"], "los hogares con contrato con medidor"),
        "12b. ¿Qué tiempo tiene con el medidor?": ("10. Condición del servicio eléctrico", ["2"], "los hogares con contrato con medidor"),
        "13. ¿Qué tiempo tiene contratado?": ("10. Condición del servicio eléctrico", ["2", "3"], "los hogares con contrato (con medidor o consumo estimado)"),
        "15. ¿Cuánto paga al mes por electricidad?": ("10. Condición del servicio eléctrico", ["2", "3"], "los hogares con contrato (con medidor o consumo estimado)"),
        "16. ¿Sabe leer el medidor correctamente?": ("10. Condición del servicio eléctrico", ["2"], "los hogares con contrato con medidor"),
        "17. Satisfacción con la medición del consumo": ("10. Condición del servicio eléctrico", ["2", "3"], "los hogares con contrato (con medidor o consumo estimado)"),
        "19. ¿Recibe la factura todos los meses a tiempo?": ("10. Condición del servicio eléctrico", ["2", "3"], "los hogares con contrato (con medidor o consumo estimado)"),
        "20. ¿La factura es fácil de comprender?": ("10. Condición del servicio eléctrico", ["2", "3"], "los hogares con contrato (con medidor o consumo estimado)"),
        "22. ¿Paga sin retraso la factura?": ("10. Condición del servicio eléctrico", ["2", "3"], "los hogares con contrato (con medidor o consumo estimado)"),
        "33. ¿Cuántas baterías tiene su inversor?": ("32. ¿Tiene usted inversor?", ["1"], "los hogares que confirmaron poseer inversor"),
        "35. ¿De cuántos kilos es su planta?": ("34. ¿Tiene planta eléctrica?", ["1"], "los hogares que confirmaron poseer planta eléctrica"),
        "38. Costo promedio mensual de esa fuente (RD$)": ("37. Fuente principal cuando no hay suministro", None, "los hogares que indicaron una fuente alternativa"),
        "40. Modalidad de los estudios": ("39. ¿Personas del hogar realizando estudios?", ["1"], "los hogares con personas realizando estudios"),
        "41. ¿Las horas de servicio permiten hacer tareas?": ("39. ¿Personas del hogar realizando estudios?", ["1"], "los hogares con personas realizando estudios"),
        "42. En clases virtuales, lo más frecuente es": ("40. Modalidad de los estudios", ["2", "3"], "los hogares cuyos estudiantes reciben clases virtuales o mixtas"),
    },
    "comercios": {
        "11. Razones por las que no tiene contrato": ("10. Condición del servicio eléctrico", ["3"], "los comercios con conexión sin contrato"),
        "12. ¿Qué tiempo tiene con el medidor?": ("10. Condición del servicio eléctrico", ["1"], "los comercios con contrato con medidor"),
        "13. ¿Sabe leer el medidor?": ("10. Condición del servicio eléctrico", ["1"], "los comercios con contrato con medidor"),
        "14. ¿Conforme con la medición de su consumo?": ("10. Condición del servicio eléctrico", ["1", "2"], "los comercios con contrato"),
        "15. ¿Por qué no está satisfecho con la medición?": ("14. ¿Conforme con la medición de su consumo?", ["2"], "los comercios no conformes con la medición de su consumo"),
        "16. Consumo mensual (KWH)": ("10. Condición del servicio eléctrico", ["1", "2"], "los comercios con contrato"),
        "17. ¿Cuánto paga al mes por electricidad?": ("10. Condición del servicio eléctrico", ["1", "2"], "los comercios con contrato"),
        "18. ¿Su consumo se mantiene sin variaciones?": ("10. Condición del servicio eléctrico", ["1", "2"], "los comercios con contrato"),
        "19. ¿Recibe su factura a tiempo mensualmente?": ("10. Condición del servicio eléctrico", ["1", "2"], "los comercios con contrato"),
        "20. ¿Por cuál vía la recibe?": ("10. Condición del servicio eléctrico", ["1", "2"], "los comercios con contrato"),
        "20b. Otra vía (especifique)": ("20. ¿Por cuál vía la recibe?", ["4"], "los comercios que reciben la factura por otra vía"),
        "21. ¿La factura es fácil de comprender?": ("10. Condición del servicio eléctrico", ["1", "2"], "los comercios con contrato"),
        "22. ¿Paga regularmente el servicio eléctrico?": ("10. Condición del servicio eléctrico", ["1", "2"], "los comercios con contrato"),
        "23. ¿Dónde paga frecuentemente su factura?": ("10. Condición del servicio eléctrico", ["1", "2"], "los comercios con contrato"),
        "32. Aparatos de control de voltaje que dispone": ("31. ¿Debe usar reductores o elevadores de voltaje?", ["1"], "los comercios que deben usar reductores o elevadores de voltaje"),
        "35. Costo promedio mensual de esa fuente (RD$)": ("34. Fuente principal cuando no hay suministro", None, "los comercios que indicaron una fuente alternativa"),
    },
}

# Recodificaciones documentadas de texto libre (columna → {valor original: valor final}).
# Solo para variantes que inequívocamente representan la misma categoría.
# Todas se registran en el log de transformaciones.
RECODES = {
    "comercios": {
        "4. Tipo de establecimiento": {
            "Colm. Mi Esperanza": "Colmado", "Colm. Tejada": "Colmado",
            "Colm. San Rafael": "Colmado", "Colm. Pocho": "Colmado",
            "Colmado GYH": "Colmado", "Colm. Villar": "Colmado",
            "Salon": "Salón", "Salón Nany": "Salón",
            "Taller de Mec.": "Taller",
            "Peluqueria": "Peluquería", "Ferreteria": "Ferretería",
        },
    },
}

# Palabras que indican escala ordinal: esas preguntas se ordenan por código
# (no por frecuencia) en tablas y gráficos.
ORDINAL_HINTS = [r"RD\$", r"[Kk]wh", r"horas", r"años?\b", r"satisf", r"\bbuen[ao]\b", r"\bmal[ao]\b",
                 r"regular", r"siempre", r"nunca", r"kilos?", r"baterías", r"neutral"]

# Escalas de valoración para conclusiones: códigos positivos / negativos.
RATING_SCALES = {
    "calidad":      {"pattern": r"Calidad del servicio", "pos": ["1", "2"], "neg": ["4", "5"],
                     "pos_label": "muy buena o buena", "neg_label": "mala o muy mala"},
    "satisfaccion": {"pattern": r"Satisfacción|Atención", "pos": ["1", "2"], "neg": ["4", "5"],
                     "pos_label": "muy satisfechos o satisfechos", "neg_label": "insatisfechos o muy insatisfechos"},
}

# Variables clave para las conclusiones (por prefijo de número de pregunta).
CONCLUSION_KEYS = {
    "hogares": ["2", "8", "9", "10", "14", "15", "17", "18", "19", "22", "24", "27", "28",
                "31", "32", "37", "38", "43", "44"],
    "comercios": ["4", "9", "10", "17", "19", "22", "24", "26", "27", "28", "29", "30", "31",
                  "33", "34", "35"],
}

# ═════════════════════════════════════════════════════════════════════════════
# 5. DISEÑO
# ═════════════════════════════════════════════════════════════════════════════
PAGE_SIZE   = "letter"            # "letter" o "A4"
MARGINS_CM  = {"top": 2.5, "bottom": 2.2, "left": 2.5, "right": 2.5}
FONT_NAME   = "Calibri"           # en Linux/LibreOffice se usa Carlito (métricamente idéntica)
CHART_FONT  = "Carlito"           # fuente para gráficos (fallback: DejaVu Sans)
FONT_SIZE_BODY  = 11
FONT_SIZE_TABLE = 9.5
CHART_DPI   = 200

COLORS = {
    "primary":   "#1F4E79",   # azul institucional
    "secondary": "#2E75B6",
    "accent":    "#9DC3E6",
    "light":     "#DEEAF6",
    "text":      "#262626",
    "muted":     "#6B6B6B",
    "grid":      "#D9D9D9",
    "nsnr":      "#A6A6A6",   # barras "No sabe / No responde"
    "placeholder": "#C00000",
}
