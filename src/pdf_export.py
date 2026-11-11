"""Actualiza el índice del Word y lo convierte a PDF con LibreOffice (UNO).

Flujo: abre el .docx en LibreOffice sin interfaz → actualiza índices y campos
(números de página reales) → guarda el .docx actualizado → exporta el PDF.
Así Word y PDF provienen del mismo documento y el índice es correcto en ambos.
"""
import os
import shutil
import subprocess
import tempfile
import time


def _soffice():
    for c in ("soffice", "libreoffice"):
        p = shutil.which(c)
        if p:
            return p
    raise RuntimeError("LibreOffice (soffice) no está instalado; no se puede generar el PDF.")


def convert(docx_path, pdf_path):
    import uno
    from com.sun.star.beans import PropertyValue

    def prop(n, v):
        p = PropertyValue(); p.Name = n; p.Value = v
        return p

    port = 2002 + (os.getpid() % 1000)
    profile = tempfile.mkdtemp(prefix="lo_profile_")
    proc = subprocess.Popen([_soffice(), "--headless", "--invisible", "--nologo", "--norestore",
                             f"-env:UserInstallation=file://{profile}",
                             f"--accept=socket,host=127.0.0.1,port={port};urp;StarOffice.ComponentContext"],
                            stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    try:
        local = uno.getComponentContext()
        resolver = local.ServiceManager.createInstanceWithContext("com.sun.star.bridge.UnoUrlResolver", local)
        ctx = None
        for _ in range(60):
            try:
                ctx = resolver.resolve(f"uno:socket,host=127.0.0.1,port={port};urp;StarOffice.ComponentContext")
                break
            except Exception:
                time.sleep(0.5)
        if ctx is None:
            raise RuntimeError("No se pudo conectar con LibreOffice")
        desktop = ctx.ServiceManager.createInstanceWithContext("com.sun.star.frame.Desktop", ctx)
        url = uno.systemPathToFileUrl(os.path.abspath(docx_path))
        doc = desktop.loadComponentFromURL(url, "_blank", 0, (prop("Hidden", True),))
        # dos pasadas: la primera inserta las entradas del índice (cambia la paginación)
        for _ in range(2):
            idx = doc.getDocumentIndexes()
            for i in range(idx.getCount()):
                idx.getByIndex(i).update()
            doc.getTextFields().refresh()
            doc.refresh()
        doc.storeToURL(url, (prop("FilterName", "MS Word 2007 XML"), prop("Overwrite", True)))
        doc.storeToURL(uno.systemPathToFileUrl(os.path.abspath(pdf_path)),
                       (prop("FilterName", "writer_pdf_Export"), prop("Overwrite", True)))
        doc.close(True)
    finally:
        try:
            desktop.terminate()
        except Exception:
            pass
        time.sleep(1)
        proc.terminate()
        try:
            proc.wait(10)
        except Exception:
            proc.kill()
        shutil.rmtree(profile, ignore_errors=True)
    return pdf_path
