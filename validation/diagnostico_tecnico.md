# Diagnóstico técnico de las fuentes de datos

## 1. Estructura del documento modelo (aplicada al informe)
1. Portada institucional (institución, programa, préstamo, etapa, subproyecto, lote, fecha, ciudad)
2. Índice (generado automáticamente con números de página)
3. I. Introducción (indicador de resultado + tabla de actividades 3.1–3.3)
4. II. Levantamiento de la línea de base (muestra, cobertura y tabla de indicadores)
5. III. Evaluación Participativa del estado de la infraestructura
6. IV. Presentación de los Resultados del Diagnóstico a las Partes Interesadas
7. Anexo 1. Resultados de las encuestas de hogares (pregunta → gráfico H-n → interpretación → tabla)
8. VI. Resultados de las encuestas de comercios (pregunta → gráfico C-n → interpretación → tabla)
9. VII. Conclusiones generales (Hogares / Comercios, por variable clave)
10. Anexo II. Nota metodológica y control de calidad

## 2. Estructura de los Excel

| Población | Archivo | Hojas del libro | Hoja usada | Registros | Columnas | Variables analizadas |
|---|---|---|---|---|---|---|
| hogares | encuestas_hogares_lote6.xlsx | Encuesta de Hogares | Encuesta de Hogares | 360 | 78 | 45 |
| comercios | encuestas_comercios_lote6.xlsx | Encuesta de Comercios | Encuesta de Comercios | 57 | 51 | 36 |

## 3. Variables – hogares

Tipos: Categórica: 38, Numérica: 3, Grupo de conteos (resp. múltiple): 1, Grupo numérico (montos por rubro): 1, Respuesta múltiple: 2

| # | Col. | Pregunta | Tipo | Universo | Válidas | Vacías | NS/NR | Cat. | Filtro | Fuera de salto |
|---|---|---|---|---|---|---|---|---|---|---|
| 1 | N | ¿Quién es el jefe del hogar? | Categórica | 360 | 360 | 0 | 0 | 6 |  |  |
| 2 | O | Género del jefe de hogar | Categórica | 360 | 358 | 2 | 0 | 2 |  |  |
| 3 | P | ¿Cuántas personas viven en el hogar? | Numérica | 360 | 360 | 0 | 0 |  |  |  |
| 4 | Q | ¿Residen personas con discapacidad? | Categórica | 360 | 354 | 6 | 0 | 2 |  |  |
| 5 | R–V | Cantidad de personas por discapacidad | Grupo de conteos (resp. múltiple) | 47 | 44 | 3 | 0 |  | 4. ¿Residen personas con disca ∈ ['1'] |  |
| 6 | W | Tipo de vivienda | Categórica | 360 | 355 | 5 | 0 | 4 |  |  |
| 7 | X–AL | Gastos aproximados por rubro (RD$) | Grupo numérico (montos por rubro) | 360 | 358 | 2 | 0 |  |  |  |
| 8 | AM | Principal fuente de ingreso | Respuesta múltiple | 360 | 356 | 4 | 0 | 7 |  |  |
| 9 | AN | ¿Dispone de algún subsidio del Estado? | Categórica | 360 | 353 | 7 | 0 | 2 |  |  |
| 10 | AO | Condición del servicio eléctrico | Categórica | 360 | 360 | 0 | 0 | 5 |  |  |
| 11 | AP | Razones que le han impedido contratarse | Categórica | 83 | 73 | 10 | 13 | 8 | 10. Condición del servicio elé ∈ ['1', '4'] | 20 |
| 12a | AQ | Consumo mensual (KWH) | Categórica | 193 | 189 | 4 | 72 | 5 | 10. Condición del servicio elé ∈ ['2'] | 48 |
| 12b | AR | ¿Qué tiempo tiene con el medidor? | Categórica | 193 | 191 | 2 | 3 | 5 | 10. Condición del servicio elé ∈ ['2'] | 33 |
| 13 | AS | ¿Qué tiempo tiene contratado? | Categórica | 277 | 231 | 46 | 8 | 5 | 10. Condición del servicio elé ∈ ['2', '3'] | 12 |
| 14 | AT | ¿Consumo subsidiado por Bono Luz? | Categórica | 360 | 287 | 73 | 0 | 2 |  |  |
| 15 | AU | ¿Cuánto paga al mes por electricidad? | Categórica | 277 | 273 | 4 | 0 | 5 | 10. Condición del servicio elé ∈ ['2', '3'] | 2 |
| 16 | AV | ¿Sabe leer el medidor correctamente? | Categórica | 193 | 190 | 3 | 0 | 2 | 10. Condición del servicio elé ∈ ['2'] | 63 |
| 17 | AW | Satisfacción con la medición del consumo | Categórica | 277 | 251 | 26 | 0 | 5 | 10. Condición del servicio elé ∈ ['2', '3'] | 5 |
| 18 | AX | Calidad del servicio eléctrico | Categórica | 360 | 346 | 14 | 0 | 5 |  |  |
| 19 | AY | ¿Recibe la factura todos los meses a tiempo? | Categórica | 277 | 274 | 3 | 0 | 2 | 10. Condición del servicio elé ∈ ['2', '3'] | 14 |
| 20 | AZ | ¿La factura es fácil de comprender? | Categórica | 277 | 265 | 12 | 0 | 2 | 10. Condición del servicio elé ∈ ['2', '3'] | 10 |
| 21 | BA | ¿Cómo prefiere recibir su factura? | Categórica | 360 | 300 | 60 | 0 | 2 |  |  |
| 22 | BB | ¿Paga sin retraso la factura? | Categórica | 277 | 274 | 3 | 0 | 4 | 10. Condición del servicio elé ∈ ['2', '3'] | 7 |
| 23 | BC | ¿Hay oficinas o estafetas de pago en la localidad? | Categórica | 360 | 335 | 25 | 0 | 2 |  |  |
| 24 | BD | ¿Gestión Social ha impartido charlas de uso racional? | Categórica | 360 | 345 | 15 | 0 | 2 |  |  |
| 25 | BE | ¿Las reclamaciones han tenido respuesta adecuada? | Categórica | 360 | 265 | 95 | 0 | 2 |  |  |
| 26 | BF | Servicio más prioritario para pagar | Respuesta múltiple | 360 | 346 | 14 | 0 | 7 |  |  |
| 27 | BG | Atención recibida en oficinas comerciales | Categórica | 360 | 308 | 52 | 0 | 5 |  |  |
| 28 | BH | Atención y trato de las brigadas técnicas | Categórica | 360 | 319 | 41 | 0 | 5 |  |  |
| 29 | BI | Horas de recreación diarias por la energía recibida | Numérica | 360 | 323 | 35 | 0 |  |  |  |
| 30 | BJ | ¿Las horas de energía le permiten dormir bien? | Categórica | 360 | 346 | 14 | 0 | 2 |  |  |
| 31 | BK | ¿Cuántas horas de energía recibe diariamente? | Categórica | 360 | 346 | 14 | 0 | 5 |  |  |
| 32 | BL | ¿Tiene usted inversor? | Categórica | 360 | 350 | 10 | 0 | 2 |  |  |
| 33 | BM | ¿Cuántas baterías tiene su inversor? | Categórica | 30 | 29 | 1 | 0 | 2 | 32. ¿Tiene usted inversor? ∈ ['1'] | 1 |
| 34 | BN | ¿Tiene planta eléctrica? | Categórica | 360 | 348 | 12 | 0 | 2 |  |  |
| 35 | BO | ¿De cuántos kilos es su planta? | Categórica | 4 | 2 | 2 | 0 | 2 | 34. ¿Tiene planta eléctrica? ∈ ['1'] | 2 |
| 36 | BP | Aparatos de control de voltaje | Categórica | 360 | 347 | 13 | 0 | 4 |  |  |
| 37 | BQ | Fuente principal cuando no hay suministro | Categórica | 360 | 349 | 11 | 0 | 9 |  |  |
| 38 | BR | Costo promedio mensual de esa fuente (RD$) | Numérica | 349 | 306 | 43 | 0 |  | 37. Fuente principal cuando no ∈ None |  |
| 39 | BS | ¿Personas del hogar realizando estudios? | Categórica | 360 | 348 | 12 | 0 | 2 |  |  |
| 40 | BT | Modalidad de los estudios | Categórica | 150 | 150 | 0 | 0 | 4 | 39. ¿Personas del hogar realiz ∈ ['1'] | 1 |
| 41 | BU | ¿Las horas de servicio permiten hacer tareas? | Categórica | 150 | 145 | 5 | 0 | 3 | 39. ¿Personas del hogar realiz ∈ ['1'] | 1 |
| 42 | BV | En clases virtuales, lo más frecuente es | Categórica | 28 | 27 | 1 | 0 | 3 | 40. Modalidad de los estudios ∈ ['2', '3'] | 57 |
| 43 | BW | ¿El alumbrado público es suficiente y adecuado? | Categórica | 360 | 351 | 9 | 0 | 2 |  |  |
| 44 | BX | Condiciones del alumbrado público | Categórica | 360 | 352 | 8 | 0 | 4 |  |  |

Columnas de identificación (no analizadas como preguntas): No., Fecha, Lote, Entrevistador, Supervisor, Distrito municipal, Municipio, Provincia, Región, Sector, Subsector, Subproyecto, Zona, Archivo de origen, Registrado el

## 3. Variables – comercios

Tipos: Categórica: 31, Numérica: 3, Sin respuestas: 1, Respuesta múltiple: 1

| # | Col. | Pregunta | Tipo | Universo | Válidas | Vacías | NS/NR | Cat. | Filtro | Fuera de salto |
|---|---|---|---|---|---|---|---|---|---|---|
| 1 | N | Género del dueño del negocio | Categórica | 57 | 56 | 1 | 0 | 2 |  |  |
| 2 | O | Nacionalidad del dueño | Categórica | 57 | 56 | 1 | 0 | 1 |  |  |
| 3 | P | Responsable o encargado del negocio | Categórica | 57 | 56 | 1 | 0 | 2 |  |  |
| 4 | Q | Tipo de establecimiento | Categórica | 57 | 55 | 2 | 0 | 13 |  |  |
| 5 | R | Cantidad de empleados | Numérica | 57 | 56 | 1 | 0 |  |  |  |
| 6 | S | El local comercial es | Categórica | 57 | 55 | 2 | 0 | 2 |  |  |
| 7 | T | ¿El local está compartido con vivienda? | Categórica | 57 | 56 | 1 | 0 | 2 |  |  |
| 8 | U | Ubicación del negocio | Categórica | 57 | 56 | 1 | 0 | 3 |  |  |
| 9 | V | Costo mensual de operación | Categórica | 57 | 57 | 0 | 22 | 8 |  |  |
| 10 | W | Condición del servicio eléctrico | Categórica | 57 | 57 | 0 | 0 | 3 |  |  |
| 11 | X | Razones por las que no tiene contrato | Categórica | 3 | 3 | 0 | 0 | 2 | 10. Condición del servicio elé ∈ ['3'] | 10 |
| 12 | Y | ¿Qué tiempo tiene con el medidor? | Categórica | 45 | 45 | 0 | 15 | 7 | 10. Condición del servicio elé ∈ ['1'] | 3 |
| 13 | Z | ¿Sabe leer el medidor? | Categórica | 45 | 45 | 0 | 0 | 2 | 10. Condición del servicio elé ∈ ['1'] | 3 |
| 14 | AA | ¿Conforme con la medición de su consumo? | Categórica | 54 | 53 | 1 | 0 | 2 | 10. Condición del servicio elé ∈ ['1', '2'] |  |
| 15 | AB | ¿Por qué no está satisfecho con la medición? | Categórica | 19 | 19 | 0 | 3 | 4 | 14. ¿Conforme con la medición  ∈ ['2'] | 3 |
| 16 | AC | Consumo mensual (KWH) | Categórica | 54 | 51 | 3 | 27 | 9 | 10. Condición del servicio elé ∈ ['1', '2'] | 1 |
| 17 | AD | ¿Cuánto paga al mes por electricidad? | Categórica | 54 | 53 | 1 | 7 | 9 | 10. Condición del servicio elé ∈ ['1', '2'] |  |
| 18 | AE | ¿Su consumo se mantiene sin variaciones? | Categórica | 54 | 54 | 0 | 8 | 3 | 10. Condición del servicio elé ∈ ['1', '2'] |  |
| 19 | AF | ¿Recibe su factura a tiempo mensualmente? | Categórica | 54 | 54 | 0 | 0 | 2 | 10. Condición del servicio elé ∈ ['1', '2'] |  |
| 20 | AG | ¿Por cuál vía la recibe? | Categórica | 54 | 54 | 0 | 0 | 4 | 10. Condición del servicio elé ∈ ['1', '2'] |  |
| 20b | AH | Otra vía (especifique) | Sin respuestas | 1 | 0 | 1 | 0 |  | 20. ¿Por cuál vía la recibe? ∈ ['4'] |  |
| 21 | AI | ¿La factura es fácil de comprender? | Categórica | 54 | 54 | 0 | 0 | 2 | 10. Condición del servicio elé ∈ ['1', '2'] |  |
| 22 | AJ | ¿Paga regularmente el servicio eléctrico? | Categórica | 54 | 54 | 0 | 0 | 1 | 10. Condición del servicio elé ∈ ['1', '2'] |  |
| 23 | AK | ¿Dónde paga frecuentemente su factura? | Categórica | 54 | 54 | 0 | 0 | 6 | 10. Condición del servicio elé ∈ ['1', '2'] |  |
| 24 | AL | ¿Gestión Social ha impartido charlas de uso racional? | Categórica | 57 | 54 | 3 | 2 | 3 |  |  |
| 25 | AM | Servicio más prioritario para pagar | Respuesta múltiple | 57 | 54 | 3 | 0 | 3 |  |  |
| 26 | AN | Calidad del servicio eléctrico | Categórica | 57 | 55 | 2 | 0 | 4 |  |  |
| 27 | AO | Atención recibida en oficinas comerciales | Categórica | 57 | 55 | 2 | 0 | 4 |  |  |
| 28 | AP | Atención y trato de las brigadas técnicas | Categórica | 57 | 55 | 2 | 0 | 4 |  |  |
| 29 | AQ | Horas de energía eléctrica que recibe diariamente | Numérica | 57 | 56 | 0 | 1 |  |  |  |
| 30 | AR | ¿Cómo afectan las horas/calidad del servicio a sus clientes? | Categórica | 57 | 57 | 0 | 0 | 3 |  |  |
| 31 | AS | ¿Debe usar reductores o elevadores de voltaje? | Categórica | 57 | 57 | 0 | 0 | 2 |  |  |
| 32 | AT | Aparatos de control de voltaje que dispone | Categórica | 8 | 8 | 0 | 0 | 3 | 31. ¿Debe usar reductores o el ∈ ['1'] | 1 |
| 33 | AU | ¿Ha perdido materia prima u oportunidad de negocio (últimos 6 meses)? | Categórica | 57 | 57 | 0 | 0 | 2 |  |  |
| 34 | AV | Fuente principal cuando no hay suministro | Categórica | 57 | 50 | 7 | 0 | 7 |  |  |
| 35 | AW | Costo promedio mensual de esa fuente (RD$) | Numérica | 50 | 26 | 24 | 0 |  | 34. Fuente principal cuando no ∈ None |  |

Columnas de identificación (no analizadas como preguntas): No., Fecha, Lote, Entrevistador, Supervisor, Distrito municipal, Municipio, Provincia, Región, Sector, Subsector, Subproyecto, Zona, Archivo de origen, Registrado el

## 4. Inconsistencias detectadas

| Población | Columna | Tipo | Severidad | Casos | Detalle |
|---|---|---|---|---|---|
| hogares | No. | Número de encuesta duplicado | Media | 7 | Números repetidos: ['50', '54', '65', '88', '161', '382', '403'] |
| hogares | No. | Número de encuesta vacío | Baja | 64 | 64 registro(s) sin número de encuesta |
| hogares | Archivo de origen | Archivo de origen repetido | Alta | 2 | Mismo formulario digitalizado en más de un registro: ['20260922113534759_0004.pdf'] (posible registro duplicado; se conservan ambos) |
| hogares | Fecha | Fecha atípica | Baja | 18 | Fechas alejadas del periodo de levantamiento: 05/11/2026, 14/04/2026, 14/09/2016, 15-09-76, 15-9-2020, 16-09-86, 16-9-2006, 16/09/2006, 16/09/2016, 16/9/76, 18/9/16, 18/9/76, 19/9/76, 21-02-2026, 21-9-2021, 21/09/06 |
| hogares | Fecha | Fecha inválida | Baja | 7 | Valores no interpretables como fecha: 14-00-26, 18-00-26, 18-00-76, 21-00-26, 31/09/2020, 31/09/2026 |
| hogares | Fecha | Formatos de fecha heterogéneos | Baja |  | 8 formatos de escritura distintos (dd-mm-aaaa, dd/mm/aa, ...) |
| hogares | Municipio | Variantes de escritura en metadatos | Baja | 44 | 44 valores distintos con variantes ortográficas/transcripción (p. ej. 'Villa Tapia', 'San Francisco', 'San Francisco de Macoris', 'San Francisco de Macorís'). No se normalizan automáticamente; no afectan a las preguntas. |
| hogares | Distrito municipal | Variantes de escritura en metadatos | Baja | 79 | 79 valores distintos con variantes ortográficas/transcripción (p. ej. 'Villa Tapia', 'Cenovi', 'Cenoví', 'Cerovi'). No se normalizan automáticamente; no afectan a las preguntas. |
| hogares | Provincia | Variantes de escritura en metadatos | Baja | 29 | 29 valores distintos con variantes ortográficas/transcripción (p. ej. 'Duarte', 'Hermanas Mirabal', 'Hermana Mirabal', 'Hermanas M.'). No se normalizan automáticamente; no afectan a las preguntas. |
| hogares | Sector | Variantes de escritura en metadatos | Baja | 147 | 147 valores distintos con variantes ortográficas/transcripción (p. ej. 'Los Limones', 'La Gina', 'El Manantial', 'El Coco Central'). No se normalizan automáticamente; no afectan a las preguntas. |
| hogares | Subproyecto | Variantes de escritura en metadatos | Baja | 146 | 146 valores distintos con variantes ortográficas/transcripción (p. ej. 'Ceno-101', 'SALC-101', 'Salc-101', 'SAIC-101'). No se normalizan automáticamente; no afectan a las preguntas. |
| hogares | Entrevistador | Variantes de escritura en metadatos | Baja | 140 | 140 valores distintos con variantes ortográficas/transcripción (p. ej. 'Denny Quezada', 'Rosanna Hidalgo', 'Jeffrey Tejada', 'Celina Felipe'). No se normalizan automáticamente; no afectan a las preguntas. |
| hogares | 1. ¿Quién es el jefe del hogar? / 2. Género del jefe de hogar | Incoherencia entre preguntas | Media | 7 | 3 registro(s) con jefe 'Padre' y género 'Femenino'; 4 con jefe 'Madre' y género 'Masculino'. Se conservan tal como fueron registrados. |
| hogares | 5. Cantidad de personas por discapacidad | Detalle faltante | Baja | 3 | 3 hogar(es) declararon personas con discapacidad sin detallar el tipo |
| comercios | No. | Número de encuesta duplicado | Media | 1 | Números repetidos: ['45'] |
| comercios | No. | Número de encuesta vacío | Baja | 11 | 11 registro(s) sin número de encuesta |
| comercios | Fecha | Fecha atípica | Baja | 4 | Fechas alejadas del periodo de levantamiento: 15-9-2021, 15/01/2026, 15/01/26, 15/6/26 |
| comercios | Fecha | Formatos de fecha heterogéneos | Baja |  | 7 formatos de escritura distintos (dd-mm-aaaa, dd/mm/aa, ...) |
| comercios | Municipio | Variantes de escritura en metadatos | Baja | 7 | 7 valores distintos con variantes ortográficas/transcripción (p. ej. 'Villa Tapia', 'Cenovi', 'Villa Tapa', 'San Francisco de M.'). No se normalizan automáticamente; no afectan a las preguntas. |
| comercios | Distrito municipal | Variantes de escritura en metadatos | Baja | 6 | 6 valores distintos con variantes ortográficas/transcripción (p. ej. 'Villa Tapia', 'Cenovi', 'Villa Tapa', 'Villo Tapia'). No se normalizan automáticamente; no afectan a las preguntas. |
| comercios | Provincia | Variantes de escritura en metadatos | Baja | 10 | 10 valores distintos con variantes ortográficas/transcripción (p. ej. 'Hermanas Mirabal', 'Hermanas M.', 'Hermanos Mirabal', 'San Francisco'). No se normalizan automáticamente; no afectan a las preguntas. |
| comercios | Sector | Variantes de escritura en metadatos | Baja | 20 | 20 valores distintos con variantes ortográficas/transcripción (p. ej. 'La Gina', 'Las Guazumas', 'Los Limones', 'Cenovi'). No se normalizan automáticamente; no afectan a las preguntas. |
| comercios | Subproyecto | Variantes de escritura en metadatos | Baja | 36 | 36 valores distintos con variantes ortográficas/transcripción (p. ej. 'SALC-107-LNE', 'SALC-101-LNE', 'CENO-101', 'Ceno-101'). No se normalizan automáticamente; no afectan a las preguntas. |
| comercios | Entrevistador | Variantes de escritura en metadatos | Baja | 29 | 29 valores distintos con variantes ortográficas/transcripción (p. ej. 'Felipe Santana', 'Alexandra Cornielle', 'Gillian Mena', 'Gillian Nena'). No se normalizan automáticamente; no afectan a las preguntas. |
| hogares | 5. Cantidad de personas por discapacidad · Otro | Valor no numérico | Baja | 1 | Texto en subcolumna numérica: ['Problema del corazón']; no entra en el cálculo |
| hogares | 7. Gastos aproximados por rubro (RD$) · Alimentación y limpieza | Valor atípico extremo (se conserva) | Media | 6 | Montos superiores a Q3+3·RIC (50,000): [70000, 70000, 70000, 72000, 85000, 85000] |
| hogares | 7. Gastos aproximados por rubro (RD$) · Salud y medicamentos | Valor atípico extremo (se conserva) | Media | 8 | Montos superiores a Q3+3·RIC (26,000): [30000, 30000, 30000, 30000, 35000, 40000, 40000, 40000] |
| hogares | 7. Gastos aproximados por rubro (RD$) · Educación | Valor atípico extremo (se conserva) | Media | 2 | Montos superiores a Q3+3·RIC (11,500): [15000, 20000] |
| hogares | 7. Gastos aproximados por rubro (RD$) · Electricidad | Valor atípico extremo (se conserva) | Media | 15 | Montos superiores a Q3+3·RIC (4,850): [4900, 5000, 5000, 5000, 5000, 5500, 6000, 6000, 6200, 7000, 7500, 8000, 8000, 11300, 85000] |
| hogares | 7. Gastos aproximados por rubro (RD$) · Teléfono residencial | Valor atípico extremo (se conserva) | Media | 1 | Montos superiores a Q3+3·RIC (2,800): [24000] |
| hogares | 7. Gastos aproximados por rubro (RD$) · Cable | Valor atípico extremo (se conserva) | Media | 1 | Montos superiores a Q3+3·RIC (4,000): [4100] |
| hogares | 7. Gastos aproximados por rubro (RD$) · Celular | Valor atípico extremo (se conserva) | Media | 7 | Montos superiores a Q3+3·RIC (2,500): [3000, 3000, 3000, 3000, 3400, 3500, 7000] |
| hogares | 7. Gastos aproximados por rubro (RD$) · Internet fijo | Valor atípico extremo (se conserva) | Media | 16 | Montos superiores a Q3+3·RIC (1,800): [1900, 1900, 2000, 2000, 2380, 2700, 2800, 3000, 4000, 4000, 6000, 7000, 7000, 7000, 7200, 41000] |
| hogares | 7. Gastos aproximados por rubro (RD$) · Transporte | Valor atípico extremo (se conserva) | Media | 4 | Montos superiores a Q3+3·RIC (12,500): [13000, 15000, 20000, 24000] |
| hogares | 7. Gastos aproximados por rubro (RD$) · Diversión y ocio | Valor atípico extremo (se conserva) | Media | 7 | Montos superiores a Q3+3·RIC (7,500): [10000, 10000, 15000, 15000, 15000, 15000, 20000] |
| hogares | 7. Gastos aproximados por rubro (RD$) · Mantenimiento de vehículo | Valor atípico extremo (se conserva) | Media | 7 | Montos superiores a Q3+3·RIC (6,500): [7000, 7000, 7000, 7600, 10000, 10000, 15000] |
| hogares | 7. Gastos aproximados por rubro (RD$) · Servicio de agua | Valor atípico extremo (se conserva) | Media | 3 | Montos superiores a Q3+3·RIC (900): [1000, 2900, 3000] |
| hogares | 7. Gastos aproximados por rubro (RD$) · Recogida de basura | Valor atípico extremo (se conserva) | Media | 3 | Montos superiores a Q3+3·RIC (430): [450, 500, 1000] |
| hogares | 10. Condición del servicio eléctrico | Respuesta combinada en pregunta de opción única | Media | 1 | '2,3. 2,3' (1 caso/s) marca varias opciones. Se conserva como categoría propia 'Combinación: Contrato con medidor + Contrato con consumo estimado' (umbral de respuesta múltiple no alcanzado). |
| hogares | 11. Razones que le han impedido contratarse | Respuesta fuera del salto (filtro) | Media | 20 | 20 registro(s) respondieron sin cumplir la condición '10. Condición del servicio eléctrico' ∈ ['1', '4']. Se excluyen del universo de esta pregunta (no se borran del Excel). |
| hogares | 11. Razones que le han impedido contratarse | Respuesta combinada en pregunta de opción única | Media | 1 | '8,99. 8,99' (1 caso/s) marca varias opciones. Se conserva como categoría propia 'Combinación: Un vecino o familiar le suministra + No responde' (umbral de respuesta múltiple no alcanzado). |
| hogares | 11. Razones que le han impedido contratarse | Respuesta combinada en pregunta de opción única | Media | 1 | '3,6. 3,6' (1 caso/s) marca varias opciones. Se conserva como categoría propia 'Combinación: Mal servicio de la distribuidora + Solicitó y no se completó el proceso' (umbral de respuesta múltiple no alcanzado). |
| hogares | 12a. Consumo mensual (KWH) | Respuesta fuera del salto (filtro) | Media | 48 | 48 registro(s) respondieron sin cumplir la condición '10. Condición del servicio eléctrico' ∈ ['2']. Se excluyen del universo de esta pregunta (no se borran del Excel). |
| hogares | 12b. ¿Qué tiempo tiene con el medidor? | Respuesta fuera del salto (filtro) | Media | 33 | 33 registro(s) respondieron sin cumplir la condición '10. Condición del servicio eléctrico' ∈ ['2']. Se excluyen del universo de esta pregunta (no se borran del Excel). |
| hogares | 13. ¿Qué tiempo tiene contratado? | Respuesta fuera del salto (filtro) | Media | 12 | 12 registro(s) respondieron sin cumplir la condición '10. Condición del servicio eléctrico' ∈ ['2', '3']. Se excluyen del universo de esta pregunta (no se borran del Excel). |
| hogares | 15. ¿Cuánto paga al mes por electricidad? | Respuesta fuera del salto (filtro) | Media | 2 | 2 registro(s) respondieron sin cumplir la condición '10. Condición del servicio eléctrico' ∈ ['2', '3']. Se excluyen del universo de esta pregunta (no se borran del Excel). |
| hogares | 16. ¿Sabe leer el medidor correctamente? | Respuesta fuera del salto (filtro) | Media | 63 | 63 registro(s) respondieron sin cumplir la condición '10. Condición del servicio eléctrico' ∈ ['2']. Se excluyen del universo de esta pregunta (no se borran del Excel). |
| hogares | 17. Satisfacción con la medición del consumo | Respuesta fuera del salto (filtro) | Media | 5 | 5 registro(s) respondieron sin cumplir la condición '10. Condición del servicio eléctrico' ∈ ['2', '3']. Se excluyen del universo de esta pregunta (no se borran del Excel). |
| hogares | 19. ¿Recibe la factura todos los meses a tiempo? | Respuesta fuera del salto (filtro) | Media | 14 | 14 registro(s) respondieron sin cumplir la condición '10. Condición del servicio eléctrico' ∈ ['2', '3']. Se excluyen del universo de esta pregunta (no se borran del Excel). |
| hogares | 20. ¿La factura es fácil de comprender? | Respuesta fuera del salto (filtro) | Media | 10 | 10 registro(s) respondieron sin cumplir la condición '10. Condición del servicio eléctrico' ∈ ['2', '3']. Se excluyen del universo de esta pregunta (no se borran del Excel). |
| hogares | 22. ¿Paga sin retraso la factura? | Respuesta fuera del salto (filtro) | Media | 7 | 7 registro(s) respondieron sin cumplir la condición '10. Condición del servicio eléctrico' ∈ ['2', '3']. Se excluyen del universo de esta pregunta (no se borran del Excel). |
| hogares | 22. ¿Paga sin retraso la factura? | Respuesta combinada en pregunta de opción única | Media | 1 | '3,5. 3,5' (1 caso/s) marca varias opciones. Se conserva como categoría propia 'Combinación: No estoy seguro/a + Siempre' (umbral de respuesta múltiple no alcanzado). |
| hogares | 29. Horas de recreación diarias por la energía recibida | Valor fuera de rango lógico | Alta | 2 | Valores [26.0, 5000.0] fuera del rango válido 0–24; se excluyen del cálculo estadístico (se conservan en el Excel). |
| hogares | 33. ¿Cuántas baterías tiene su inversor? | Respuesta fuera del salto (filtro) | Media | 1 | 1 registro(s) respondieron sin cumplir la condición '32. ¿Tiene usted inversor?' ∈ ['1']. Se excluyen del universo de esta pregunta (no se borran del Excel). |
| hogares | 35. ¿De cuántos kilos es su planta? | Respuesta fuera del salto (filtro) | Media | 2 | 2 registro(s) respondieron sin cumplir la condición '34. ¿Tiene planta eléctrica?' ∈ ['1']. Se excluyen del universo de esta pregunta (no se borran del Excel). |
| hogares | 37. Fuente principal cuando no hay suministro | Respuesta combinada en pregunta de opción única | Media | 4 | '3,7. 3,7' (4 caso/s) marca varias opciones. Se conserva como categoría propia 'Combinación: Velas/velones + Lámparas o focos recargables' (umbral de respuesta múltiple no alcanzado). |
| hogares | 37. Fuente principal cuando no hay suministro | Respuesta combinada en pregunta de opción única | Media | 1 | '2,3,7. 2,3,7' (1 caso/s) marca varias opciones. Se conserva como categoría propia 'Combinación: Planta + Velas/velones + Lámparas o focos recargables' (umbral de respuesta múltiple no alcanzado). |
| hogares | 37. Fuente principal cuando no hay suministro | Respuesta combinada en pregunta de opción única | Media | 1 | '1,3. 1,3' (1 caso/s) marca varias opciones. Se conserva como categoría propia 'Combinación: Inversor + Velas/velones' (umbral de respuesta múltiple no alcanzado). |
| hogares | 38. Costo promedio mensual de esa fuente (RD$) | Valor atípico extremo (se conserva) | Media | 26 | Valores superiores a Q3+3·RIC (1,100): [1500.0, 1500.0, 1700.0, 3000.0, 4000.0, 5000.0, 5000.0, 5000.0, 5000.0, 5000.0, 5000.0, 5100.0, 6000.0, 15000.0, 50000.0, 50000.0, 50000.0, 60000.0, 60000.0, 70000.0, 70000.0, 100000.0, 300000.0, 300000.0, 350950.0, 1000950.0]. Se incluyen en el cálculo; la mediana es más representativa que el promedio. |
| hogares | 40. Modalidad de los estudios | Respuesta fuera del salto (filtro) | Media | 1 | 1 registro(s) respondieron sin cumplir la condición '39. ¿Personas del hogar realizando estudios?' ∈ ['1']. Se excluyen del universo de esta pregunta (no se borran del Excel). |
| hogares | 40. Modalidad de los estudios | Respuesta combinada en pregunta de opción única | Media | 1 | '1,3. 1,3' (1 caso/s) marca varias opciones. Se conserva como categoría propia 'Combinación: Presencial + Ambas' (umbral de respuesta múltiple no alcanzado). |
| hogares | 41. ¿Las horas de servicio permiten hacer tareas? | Respuesta fuera del salto (filtro) | Media | 1 | 1 registro(s) respondieron sin cumplir la condición '39. ¿Personas del hogar realizando estudios?' ∈ ['1']. Se excluyen del universo de esta pregunta (no se borran del Excel). |
| hogares | 42. En clases virtuales, lo más frecuente es | Respuesta fuera del salto (filtro) | Media | 57 | 57 registro(s) respondieron sin cumplir la condición '40. Modalidad de los estudios' ∈ ['2', '3']. Se excluyen del universo de esta pregunta (no se borran del Excel). |
| hogares | 44. Condiciones del alumbrado público | Respuesta combinada en pregunta de opción única | Media | 2 | '2,3. 2,3' (2 caso/s) marca varias opciones. Se conserva como categoría propia 'Combinación: Regular + Malo' (umbral de respuesta múltiple no alcanzado). |
| comercios | 5. Cantidad de empleados | Valor atípico extremo (se conserva) | Media | 4 | Valores superiores a Q3+3·RIC (5): [6.0, 7.0, 12.0, 20.0]. Se incluyen en el cálculo; la mediana es más representativa que el promedio. |
| comercios | 11. Razones por las que no tiene contrato | Respuesta fuera del salto (filtro) | Media | 10 | 10 registro(s) respondieron sin cumplir la condición '10. Condición del servicio eléctrico' ∈ ['3']. Se excluyen del universo de esta pregunta (no se borran del Excel). |
| comercios | 12. ¿Qué tiempo tiene con el medidor? | Respuesta fuera del salto (filtro) | Media | 3 | 3 registro(s) respondieron sin cumplir la condición '10. Condición del servicio eléctrico' ∈ ['1']. Se excluyen del universo de esta pregunta (no se borran del Excel). |
| comercios | 13. ¿Sabe leer el medidor? | Respuesta fuera del salto (filtro) | Media | 3 | 3 registro(s) respondieron sin cumplir la condición '10. Condición del servicio eléctrico' ∈ ['1']. Se excluyen del universo de esta pregunta (no se borran del Excel). |
| comercios | 15. ¿Por qué no está satisfecho con la medición? | Respuesta fuera del salto (filtro) | Media | 3 | 3 registro(s) respondieron sin cumplir la condición '14. ¿Conforme con la medición de su consumo?' ∈ ['2']. Se excluyen del universo de esta pregunta (no se borran del Excel). |
| comercios | 16. Consumo mensual (KWH) | Respuesta fuera del salto (filtro) | Media | 1 | 1 registro(s) respondieron sin cumplir la condición '10. Condición del servicio eléctrico' ∈ ['1', '2']. Se excluyen del universo de esta pregunta (no se borran del Excel). |
| comercios | 20b. Otra vía (especifique) | Pregunta sin respuestas | Baja |  | La columna no contiene ninguna respuesta |
| comercios | 23. ¿Dónde paga frecuentemente su factura? | Respuesta combinada en pregunta de opción única | Media | 1 | '1,2. 1,2' (1 caso/s) marca varias opciones. Se conserva como categoría propia 'Combinación: Oficina comercial + Estafeta de pago' (umbral de respuesta múltiple no alcanzado). |
| comercios | 23. ¿Dónde paga frecuentemente su factura? | Respuesta combinada en pregunta de opción única | Media | 1 | '1,2,3. 1,2,3' (1 caso/s) marca varias opciones. Se conserva como categoría propia 'Combinación: Oficina comercial + Estafeta de pago + Unidad móvil' (umbral de respuesta múltiple no alcanzado). |
| comercios | 32. Aparatos de control de voltaje que dispone | Respuesta fuera del salto (filtro) | Media | 1 | 1 registro(s) respondieron sin cumplir la condición '31. ¿Debe usar reductores o elevadores de voltaje?' ∈ ['1']. Se excluyen del universo de esta pregunta (no se borran del Excel). |
| comercios | 34. Fuente principal cuando no hay suministro | Respuesta combinada en pregunta de opción única | Media | 2 | '1,2. 1,2' (2 caso/s) marca varias opciones. Se conserva como categoría propia 'Combinación: Inversor + Planta' (umbral de respuesta múltiple no alcanzado). |
| comercios | 35. Costo promedio mensual de esa fuente (RD$) | Valor atípico extremo (se conserva) | Media | 3 | Valores superiores a Q3+3·RIC (2,250): [4000.0, 4500.0, 4500.0]. Se incluyen en el cálculo; la mediana es más representativa que el promedio. |

## 5. Mapeo Excel → informe

- Hoja de hogares → **Anexo 1** (gráficos H-1…H-n), en el orden de las columnas del Excel.
- Hoja de comercios → **VI** (gráficos C-1…C-n), en el orden de las columnas del Excel.
- Subcolumnas «Pregunta · Opción» → una sola pregunta (grupo).
- Columnas de identificación (Zona, Fecha) → cobertura del levantamiento en la sección II.
- P10, P29 y P38 (hogares) / P35 (comercios) → valores de referencia de la tabla de indicadores (II).
- P43–P44 (hogares) → referencia de percepción del alumbrado en la sección III.
- Variables de `config.CONCLUSION_KEYS` → VII. Conclusiones generales.
- Información no contenida en el Excel (subproyecto, ciudad, presentaciones, ficha de infraestructura) → variables de `config.py`; si están vacías se muestran como [COMPLETAR] en rojo.
