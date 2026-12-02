"""Borrador en Outlook (nunca lo envía): "PQR y acuerdos de pago la Empresa", igual al del 05-11-2026."""
import subprocess
import sys

ESTILO_P = 'font-family:Calibri,Arial,sans-serif;font-size:11pt;margin:0 0 10px 0;'


def _p(t):
    return f'<p style="{ESTILO_P}">{t}</p>'


def html_comercializadora():
    return _p("Buenos días.") + _p("Adjunto envío la información del asunto.") + _p("Cordialmente,")


def _outlook():
    try:
        import win32com.client  # noqa: F401
    except ImportError:
        subprocess.run([sys.executable, "-m", "pip", "install", "-q", "pywin32"], check=False)
        raise RuntimeError("se instaló el conector de Outlook: CIERRA el menú, ábrelo otra vez y repite la opción")
    import win32com.client
    return win32com.client.Dispatch("Outlook.Application")


def crear_borrador(para, cc, asunto, html, adjuntos=()):
    """Crea el correo con TU firma, adjunta los archivos y lo deja abierto en Borradores. No lo envía."""
    ol = _outlook()
    m = ol.CreateItem(0)
    m.To, m.CC, m.Subject = para, cc, asunto
    for a in adjuntos:
        m.Attachments.Add(str(a))
    m.Display(False)
    firma = m.HTMLBody or ""
    i = firma.lower().find("<body")
    if i >= 0:
        j = firma.find(">", i) + 1
        m.HTMLBody = firma[:j] + html + firma[j:]
    else:
        m.HTMLBody = html + firma
    m.Save()
    return m
