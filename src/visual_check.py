"""Paso 17: renderiza el PDF generado (y el modelo, si existe) para revisión visual.

Genera hojas de contacto PNG en validation/preview/ y controles automáticos de
paginación: páginas con un título huérfano al final, páginas casi vacías, etc.
"""
import glob
import os
import subprocess

import config


def render(pdf, prefix, dpi=40):
    os.makedirs(config.PREVIEW_DIR, exist_ok=True)
    for f in glob.glob(os.path.join(config.PREVIEW_DIR, prefix + "-*.png")):
        os.remove(f)
    subprocess.run(["pdftoppm", "-r", str(dpi), "-png", pdf, os.path.join(config.PREVIEW_DIR, prefix)], check=True)
    return sorted(glob.glob(os.path.join(config.PREVIEW_DIR, prefix + "-*.png")))


def contact_sheets(pages, prefix, per_sheet=12, cols=6):
    from PIL import Image
    out = []
    for s in range(0, len(pages), per_sheet):
        ims = [Image.open(p) for p in pages[s:s + per_sheet]]
        w, h = ims[0].size
        rows = (len(ims) + cols - 1) // cols
        sheet = Image.new("RGB", (w * cols + 4 * (cols + 1), h * rows + 4 * (rows + 1)), "#888888")
        for k, im in enumerate(ims):
            sheet.paste(im, (4 + (k % cols) * (w + 4), 4 + (k // cols) * (h + 4)))
        path = os.path.join(config.PREVIEW_DIR, f"{prefix}_hoja_{s // per_sheet + 1:02d}.png")
        sheet.save(path)
        out.append(path)
    for p in pages:
        os.remove(p)
    return out


def layout_checks(pdf):
    """Heurísticas de paginación sobre el texto del PDF."""
    import pdfplumber
    issues = []
    with pdfplumber.open(pdf) as doc:
        n = len(doc.pages)
        for i, page in enumerate(doc.pages, 1):
            words = page.extract_words()
            body = [w for w in words if w["top"] > 90 and w["bottom"] < page.height - 60]
            if i > 2 and len(body) < 25 and i != n:
                issues.append(f"Página {i}: muy poco contenido ({len(body)} palabras)")
            if body:
                lowest = max(w["bottom"] for w in body)
                last_line = [w for w in body if abs(w["bottom"] - lowest) < 3]
                txt = " ".join(w["text"] for w in sorted(last_line, key=lambda w: w["x0"]))
                import re
                if re.match(r"^\d+[a-z]?\. ", txt) and lowest < page.height - 60 and not txt.endswith("."):
                    issues.append(f"Página {i}: posible título huérfano al final («{txt[:60]}»)")
    return n, issues


def run(pdf):
    pages = render(pdf, "informe")
    sheets = contact_sheets(pages, "informe")
    model_sheets = []
    if config.MODEL_PDF and os.path.exists(config.MODEL_PDF):
        model_sheets = contact_sheets(render(config.MODEL_PDF, "modelo"), "modelo")
    n, issues = layout_checks(pdf)
    return dict(pages=n, sheets=sheets, model_sheets=model_sheets, layout_issues=issues)
