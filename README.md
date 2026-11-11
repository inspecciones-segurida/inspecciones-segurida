# Generador automático del informe «Diagnóstico social y comercial»

Genera, a partir de los Excel de encuestas de **hogares** y **comercios**, un informe institucional
(Word editable + PDF) con la estructura del documento modelo EDENORTE: portada, índice, secciones I–IV,
Anexo 1 (hogares), VI (comercios), VII (conclusiones) y Anexo II (metodología y control de calidad).
**Todos los valores se calculan desde el Excel**; ningún número se escribe a mano.

## Uso

```bash
pip install -r requirements.txt
python generate_report.py            # flujo completo
python generate_report.py --no-pdf   # solo Word, Excel y validación
```

Para otro levantamiento: copie los Excel a `data/raw/`, ajuste en `config.py` `HOUSEHOLDS_FILE`,
`BUSINESSES_FILE` y los datos institucionales (`SUBPROJECT`, `CITY`, `REPORT_DATE`,
`STAKEHOLDER_PRESENTATIONS`), y vuelva a ejecutar. Las hojas se detectan automáticamente
(nombre con «hogar» / «comerc»); también funciona con un solo libro de dos hojas.
Los campos institucionales vacíos aparecen en rojo como `[COMPLETAR: …]`: el sistema no los inventa.

## Salidas

| Archivo | Contenido |
|---|---|
| `output/informe_diagnostico_social_comercial.docx` | Informe Word editable (índice ya actualizado) |
| `output/informe_diagnostico_social_comercial.pdf` | Informe PDF (mismo documento, exportado con LibreOffice) |
| `output/charts/` | Gráficos H-n (hogares) y C-n (comercios) en PNG |
| `output/resultados_estadisticos.xlsx` | Resumen, frecuencias y numéricas por población, validaciones, inconsistencias, transformaciones, hallazgos (con hoja y columna Excel de origen) |
| `validation/validacion_resultados.txt` | Controles matemáticos, inconsistencias, transformaciones y paginación |
| `validation/diagnostico_tecnico.md` | Diagnóstico de las fuentes: variables, tipos, faltantes, filtros, mapeo al informe |
| `validation/preview/` | Hojas de contacto del PDF para la revisión visual |

## Flujo (pasos del encargo)

1–2 estructura del modelo (codificada en `src/docx_builder.py`; si se coloca el PDF modelo en
`data/modelo/modelo_informe.pdf` también se renderiza para comparar) · 3–4 lectura y detección de hojas
(`src/loader.py`) · 5–9 clasificación, limpieza no destructiva, estadísticas y filtros (`src/analyzer.py`) ·
10–11 tablas y gráficos (`src/charts.py`) · 12 interpretaciones (`src/interpreter.py`) · 13 conclusiones
(`src/conclusions.py`) · 14 Word · 15 índice + PDF (`src/pdf_export.py`) · 16 validaciones
(`src/validator.py`; si hay un error matemático el informe **no** se genera) · 17–18 revisión visual y
controles de paginación (`src/visual_check.py`).

## Reglas de cálculo

- **Porcentaje válido** = frecuencia ÷ respuestas válidas × 100 (vacíos fuera del denominador).
- **No sabe / No responde** se conserva como respuesta (gris en gráficos) y se cuenta aparte.
- **Preguntas condicionadas** (`config.CONDITIONAL_QUESTIONS`): universo = subgrupo que cumple el salto.
  Las respuestas de casos fuera del subgrupo no se borran; se excluyen y se reportan.
- **Respuestas combinadas** (`2,3. 2,3`): ≥ 5 % de las respuestas → pregunta de respuesta múltiple
  (porcentajes sobre respondientes, no suman 100 %); si no, categoría propia «Combinación: …» + aviso.
- **Numéricas**: válidos, promedio, mediana, mínimo, máximo; valores fuera de rango lógico
  (`config.VALID_RANGES`, p. ej. > 24 horas/día) se excluyen y documentan; atípicos plausibles se conservan.
- **Subcolumnas «Pregunta · Opción»** se agrupan (gastos por rubro, discapacidad por tipo).
- **Recodificaciones** de texto libre solo vía `config.RECODES`, todas registradas.
- Los Excel en `data/raw/` son de solo lectura; toda limpieza ocurre en memoria.
