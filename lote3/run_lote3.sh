#!/usr/bin/env bash
# Genera el informe Lote 3 (DOCX + PDF) y el archivo de control estadístico.
# Uso: bash run_lote3.sh <Informe_Lote5.docx> <encuestas_edenorte_lote3.xlsx> <dir_salida> <dir_trabajo>
set -euo pipefail
REF_DOCX=$1; XLSX=$2; OUT=$3; WORK=$4
HERE=$(cd "$(dirname "$0")" && pwd)
SOFFICE=${SOFFICE:-soffice}
mkdir -p "$OUT" "$WORK"
rm -rf "$WORK/ref_un"
python3 -I -c "import sys,zipfile; zipfile.ZipFile(sys.argv[1]).extractall(sys.argv[2])" "$REF_DOCX" "$WORK/ref_un"
[ -n "${MERGE_RUNS:-}" ] && python3 "$MERGE_RUNS" "$WORK/ref_un/" >/dev/null

python3 "$HERE/stats_lote3.py" "$XLSX" "$WORK/stats.json"
python3 "$HERE/charts_lote3.py" "$WORK/stats.json" "$WORK/charts"

DOCX="$OUT/Informe_Diagnostico_Social_Comercial_Lote_3.docx"
PDF="$OUT/Informe_Diagnostico_Social_Comercial_Lote_3.pdf"
# Pasada 1 → PDF → páginas reales de los títulos → Pasada 2 con TOC actualizado
python3 "$HERE/build_docx_lote3.py" "$WORK/ref_un" "$WORK/stats.json" "$WORK/charts" "$DOCX"
for pass in 1 2; do
  (cd "$OUT" && $SOFFICE --headless --convert-to pdf "$(basename "$DOCX")" >/dev/null 2>&1)
  python3 - "$PDF" "$WORK/toc.json" <<'EOF'
import sys, subprocess, json, re
pdf, out = sys.argv[1:3]
n = int(re.search(r'Pages:\s+(\d+)', subprocess.run(['pdfinfo', pdf], capture_output=True, text=True).stdout).group(1))
pages = [subprocess.run(['pdftotext', '-f', str(i), '-l', str(i), '-layout', pdf, '-'], capture_output=True, text=True).stdout for i in range(1, n + 1)]
H = {'_Toc240312841': 'I. Introducción', '_Toc240312842': 'II. Levantamiento de la Línea de Base',
     '_Toc240312843': 'III. Evaluación Participativa', '_Toc240312844': 'IV. Presentación de los Resultados',
     '_Toc240312845': 'La tabla siguiente resume', '_Toc240312846': 'ANEXO 1. Resultados de las Encuestas de Hogares',
     '_Toc240312933': 'ANEXO 2. Resultados de las Encuestas de Comercios', '_Toc240313002': 'ANEXO 3. Imágenes'}
res = {}
for bm, txt in H.items():
    for i, p in enumerate(pages[2:], start=3):   # omite portada y contenido
        if txt in re.sub(r'\s+', ' ', p):
            res[bm] = i; break
json.dump(res, open(out, 'w')); print('TOC', res)
EOF
  python3 "$HERE/build_docx_lote3.py" "$WORK/ref_un" "$WORK/stats.json" "$WORK/charts" "$DOCX" "$WORK/toc.json"
done
(cd "$OUT" && $SOFFICE --headless --convert-to pdf "$(basename "$DOCX")" >/dev/null 2>&1)
python3 "$HERE/control_lote3.py" "$XLSX" "$WORK/stats_final.json" "$OUT/Control_Estadistico_Lote_3.xlsx"
echo "Listo: $OUT"
