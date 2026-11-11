"""Diagnóstico técnico previo (Markdown): estructura del Excel, tipos de variables,
faltantes, preguntas múltiples/condicionadas, inconsistencias y mapeo al informe."""
import collections

import config
from src.utils import Log

KIND_ES = {"categorical": "Categórica", "multiple": "Respuesta múltiple", "numeric": "Numérica",
           "numeric_group": "Grupo numérico (montos por rubro)", "count_group": "Grupo de conteos (resp. múltiple)",
           "empty": "Sin respuestas"}

PDF_STRUCTURE = [
    "Portada institucional (institución, programa, préstamo, etapa, subproyecto, lote, fecha, ciudad)",
    "Índice (generado automáticamente con números de página)",
    "I. Introducción (indicador de resultado + tabla de actividades 3.1–3.3)",
    "II. Levantamiento de la línea de base (muestra, cobertura y tabla de indicadores)",
    "III. Evaluación Participativa del estado de la infraestructura",
    "IV. Presentación de los Resultados del Diagnóstico a las Partes Interesadas",
    "Anexo 1. Resultados de las encuestas de hogares (pregunta → gráfico H-n → interpretación → tabla)",
    "VI. Resultados de las encuestas de comercios (pregunta → gráfico C-n → interpretación → tabla)",
    "VII. Conclusiones generales (Hogares / Comercios, por variable clave)",
    "Anexo II. Nota metodológica y control de calidad",
]


def write(populations, path):
    L = ["# Diagnóstico técnico de las fuentes de datos", ""]
    L.append("## 1. Estructura del documento modelo (aplicada al informe)")
    L += [f"{i}. {s}" for i, s in enumerate(PDF_STRUCTURE, 1)]
    L += ["", "## 2. Estructura de los Excel", ""]
    L.append("| Población | Archivo | Hojas del libro | Hoja usada | Registros | Columnas | Variables analizadas |")
    L.append("|---|---|---|---|---|---|---|")
    for pop, (vars_, info) in populations.items():
        L.append(f"| {pop} | {info['file']} | {', '.join(info['all_sheets'])} | {info['sheet']} | "
                 f"{info['n_rows']} | {info['n_cols']} | {len(vars_)} |")
    for pop, (vars_, info) in populations.items():
        kinds = collections.Counter(v["kind"] for v in vars_)
        L += ["", f"## 3. Variables – {pop}", "",
              "Tipos: " + ", ".join(f"{KIND_ES[k]}: {n}" for k, n in kinds.items()), "",
              "| # | Col. | Pregunta | Tipo | Universo | Válidas | Vacías | NS/NR | Cat. | Filtro | Fuera de salto |",
              "|---|---|---|---|---|---|---|---|---|---|---|"]
        for v in vars_:
            L.append(f"| {v['number']} | {'–'.join([v['letters'][0], v['letters'][-1]]) if len(v['letters']) > 1 else v['letters'][0]} "
                     f"| {v['title']} | {KIND_ES[v['kind']]} | {v['universe_n']} | {v.get('n_valid', 0)} "
                     f"| {v['n_missing']} | {v.get('nsnr_n', 0)} | {v.get('n_categories', '')} "
                     f"| {v['filter']['parent'][:30] + ' ∈ ' + str(v['filter']['codes']) if v.get('filter') else ''} "
                     f"| {v.get('n_out_filter', 0) or ''} |")
        meta = [c for c in info["columns"] if c in config.META_COLUMNS]
        L += ["", f"Columnas de identificación (no analizadas como preguntas): {', '.join(meta)}"]
    L += ["", "## 4. Inconsistencias detectadas", "",
          "| Población | Columna | Tipo | Severidad | Casos | Detalle |", "|---|---|---|---|---|---|"]
    for i in Log.issues:
        L.append(f"| {i['Población']} | {i['Columna']} | {i['Tipo']} | {i['Severidad']} | {i['Casos'] or ''} "
                 f"| {str(i['Detalle']).replace('|', '/')} |")
    L += ["", "## 5. Mapeo Excel → informe", "",
          "- Hoja de hogares → **Anexo 1** (gráficos H-1…H-n), en el orden de las columnas del Excel.",
          "- Hoja de comercios → **VI** (gráficos C-1…C-n), en el orden de las columnas del Excel.",
          "- Subcolumnas «Pregunta · Opción» → una sola pregunta (grupo).",
          "- Columnas de identificación (Zona, Fecha) → cobertura del levantamiento en la sección II.",
          "- P10, P29 y P38 (hogares) / P35 (comercios) → valores de referencia de la tabla de indicadores (II).",
          "- P43–P44 (hogares) → referencia de percepción del alumbrado en la sección III.",
          "- Variables de `config.CONCLUSION_KEYS` → VII. Conclusiones generales.",
          "- Información no contenida en el Excel (subproyecto, ciudad, presentaciones, ficha de infraestructura) "
          "→ variables de `config.py`; si están vacías se muestran como [COMPLETAR] en rojo."]
    with open(path, "w", encoding="utf-8") as f:
        f.write("\n".join(L) + "\n")
