"""Utilidades comunes: parseo de códigos, registro de transformaciones e incidencias."""
import re

import config

CODE_RE = re.compile(r"^\s*(\d+(?:\s*,\s*\d+)*)\s*\.\s*(.*?)\s*$")
QNUM_RE = re.compile(r"^\s*(\d+)([a-z]?)\s*\.\s*")


class Log:
    """Registro central de transformaciones e inconsistencias (trazabilidad)."""
    transformations = []   # dicts: poblacion, columna, accion, detalle, casos
    issues = []            # dicts: poblacion, columna, tipo, severidad, detalle, casos

    @classmethod
    def transform(cls, pop, col, action, detail, n=None):
        cls.transformations.append(dict(Población=pop, Columna=col, Acción=action,
                                        Detalle=detail, Casos=n))

    @classmethod
    def issue(cls, pop, col, kind, detail, n=None, severity="Media"):
        cls.issues.append(dict(Población=pop, Columna=col, Tipo=kind, Severidad=severity,
                               Detalle=detail, Casos=n))


def parse_code(value):
    """'2. Contrato con medidor' -> (['2'], 'Contrato con medidor').
    '2,3. 2,3' -> (['2','3'], '').  Texto sin código -> (None, texto)."""
    if not isinstance(value, str):
        return None, value
    m = CODE_RE.match(value)
    if not m:
        return None, value.strip()
    codes = [c.strip() for c in m.group(1).split(",")]
    label = m.group(2).strip()
    if len(codes) > 1 and re.fullmatch(r"[\d,\s]*", label):
        label = ""
    return codes, label


def question_number(col):
    m = QNUM_RE.match(col)
    return (m.group(1) + m.group(2)) if m else None


def strip_number(col):
    return QNUM_RE.sub("", col).strip()


def is_nsnr(code, label):
    if code and code in config.NSNR_CODES:
        return True
    lab = (label or "").lower()
    return any(re.search(p, lab) for p in config.NSNR_PATTERNS)


def is_na(label):
    lab = (label or "").strip().lower()
    return any(re.search(p, lab) for p in config.NA_PATTERNS)


def fmt_pct(v, dec=1):
    return f"{v:.{dec}f}%".replace(".", ",")


def fmt_num(v, dec=1):
    """Formato numérico en estilo dominicano/español: miles con coma, decimales con punto
    se reemplazan por formato es: 1.234,5"""
    if v is None:
        return "—"
    if float(v).is_integer():
        s = f"{int(round(v)):,}"
        return s.replace(",", ".")
    s = f"{v:,.{dec}f}"
    return s.replace(",", "§").replace(".", ",").replace("§", ".")


def col_letter(idx):
    """Índice 0-based -> letra de columna Excel."""
    s, idx = "", idx + 1
    while idx:
        idx, r = divmod(idx - 1, 26)
        s = chr(65 + r) + s
    return s
