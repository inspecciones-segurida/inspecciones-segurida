"""Exporta resultados estadísticos a un Excel auditable."""
import os
import pandas as pd
import sys
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
import config

def export(hog_analyses, com_analyses, transformations, issues):
    os.makedirs(config.OUTPUT_DIR, exist_ok=True)
    writer = pd.ExcelWriter(config.OUTPUT_STATS, engine='xlsxwriter')
    wb = writer.book

    # Formatos
    hdr_fmt = wb.add_format({'bold': True, 'bg_color': '#1F4E79', 'font_color': 'white',
                              'border': 1, 'align': 'center'})
    cell_fmt = wb.add_format({'border': 1, 'align': 'left'})
    num_fmt  = wb.add_format({'border': 1, 'align': 'center'})
    pct_fmt  = wb.add_format({'border': 1, 'align': 'center', 'num_format': '0.0"%"'})

    def write_analyses(analyses, pop_label):
        cat_rows, num_rows = [], []
        for a in analyses:
            col = a['col']
            n_v = a['n_valid']
            n_m = a['n_missing']
            t   = a['type']
            if t == 'categorical':
                tbl = a['table'][a['table']['Respuesta'] != 'Total']
                for _, row in tbl.iterrows():
                    cat_rows.append({
                        'Variable': col, 'Respuesta': row['Respuesta'],
                        'Frecuencia': int(row['Frecuencia']),
                        'Porcentaje válido': row['Porcentaje válido'],
                        'N válidos': n_v, 'N faltantes': n_m
                    })
            elif t == 'multiple_response':
                tbl = a['table']
                for _, row in tbl.iterrows():
                    cat_rows.append({
                        'Variable': col, 'Respuesta': row['Categoría'],
                        'Frecuencia': int(row['Frecuencia']),
                        'Porcentaje válido': row['% del total'],
                        'N válidos': n_v, 'N faltantes': n_m
                    })
            elif t == 'numeric':
                summ = a.get('summary') or {}
                num_rows.append({'Variable': col, **summ, 'N faltantes': n_m})
        return pd.DataFrame(cat_rows), pd.DataFrame(num_rows)

    hog_cat, hog_num = write_analyses(hog_analyses, 'Hogares')
    com_cat, com_num = write_analyses(com_analyses, 'Comercios')

    for df, sheet in [
        (hog_cat, 'Hogares_Frecuencias'),
        (hog_num, 'Hogares_Numericas'),
        (com_cat, 'Comercios_Frecuencias'),
        (com_num, 'Comercios_Numericas'),
    ]:
        if not df.empty:
            df.to_excel(writer, sheet_name=sheet, index=False)

    # Resumen
    resumen = pd.DataFrame([
        {'Sección': 'Hogares', 'Total registros': hog_analyses[0]['n_valid'] + hog_analyses[0]['n_missing'] if hog_analyses else 0,
         'Total variables': len(hog_analyses)},
        {'Sección': 'Comercios', 'Total registros': com_analyses[0]['n_valid'] + com_analyses[0]['n_missing'] if com_analyses else 0,
         'Total variables': len(com_analyses)},
    ])
    resumen.to_excel(writer, sheet_name='Resumen', index=False)

    # Inconsistencias
    inc_df = pd.DataFrame({'Inconsistencia': issues if issues else ['Ninguna detectada']})
    inc_df.to_excel(writer, sheet_name='Inconsistencias', index=False)

    # Transformaciones
    tr_df = pd.DataFrame({'Transformación': transformations if transformations else ['Sin transformaciones']})
    tr_df.to_excel(writer, sheet_name='Validaciones', index=False)

    writer.close()
    print(f"  ✓ Excel de estadísticas: {config.OUTPUT_STATS}")
