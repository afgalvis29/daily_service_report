"""
config.py — Herramienta del reporte diario de apertura / no apertura para COMERCIALIZADORA (PQR y acuerdos de pago).
Réplica del reporte enviado el 05-11-2026 ("PQR y acuerdos de pago la Empresa"). Solo cambia algo aquí si cambia
el proceso.
"""
from pathlib import Path


def _raiz_onedrive():
    for p in Path(__file__).resolve().parents:
        if p.name.lower().startswith("onedrive"):
            return p
    return Path(r"C:\Users\usuario\OneDrive - Empresa")


RAIZ = _raiz_onedrive()
CARPETA = RAIZ / "regional_a" / "reportes_comercializadora"
ENTRADA = CARPETA / "entrada"                  # aquí dejas los 2 planos del día (sueltos o en .zip)
PROCESADOS = ENTRADA / "procesados"            # la herramienta mueve aquí los planos ya usados (por fecha)
ENVIADOS = CARPETA / "enviados"                # enviados\AAAA-MM-DD\PQR la Empresa_Comercializadora.xlsx (lo enviado)
CONTROL = CARPETA / "control"                  # control_AAAA-MM-DD.xlsx (para ti, NO se envía)
CATASTRO_ACTUAL = RAIZ / "regional_a" / "datos" / "catastro" / "actual"
CATASTRO_HISTORICO = RAIZ / "regional_a" / "datos" / "catastro" / "historico"
CATASTRO_RAPIDA = RAIZ / "regional_a" / "datos" / "catastro" / "_copia_rapida" / "catastro.pkl"
LISTA_NO_APERTURA = Path(__file__).parent / "lista_no_apertura.xlsx"   # reiterativos: siempre "No Apertura"

NOMBRE_ADJUNTO = "PQR la Empresa_Comercializadora.xlsx"   # mismo nombre que recibe Comercializadora

# Prefijos de los planos que se descargan de SISCOM (FCR > Gestión de archivos > Consulta de planos), 3 meses atrás
PLANO_RADICADOS = "Planoradicadoscomercialesyoperativos"   # Plano PQR → radicados comerciales y operativos
PLANO_CONVENIOS = "PlanoConvenios"                         # Plano estructura cartera → plano convenios

# Ciclos que NO van al reporte: directas (77, 78, 50) y Comercializadora 2 (E-90). La consulta "Reporte comercializadora" también quitaba 1 y FN.
CICLOS_FUERA = {"1", "50", "77", "78", "E-90", "FN"}

APERTURA = "Apertura de factura 🧾 sin el cobro de SERVICIO"
NO_APERTURA_PQR = "No Apertura"        # así sale en la hoja de radicados
NO_APERTURA_ACUERDOS = "No apertura"   # así sale en la hoja de acuerdos (con minúscula, como el original)

# Regla de radicados (fórmula de la plantilla): ACTIVIDAD = "Seguimiento ENTE" o ESTADO = "Trámite" → Apertura,
# salvo las cuentas de la lista "No apertura". Se aplica a TODAS las filas, también a las ya enviadas otros días.
# Confirmado 100 % con los reportes de Analista anterior (18, 19 y 20-ago-2026) y el del 16-sep-2026. En oct/nov se abrieron solo
# las primeras filas de la hoja (corte manual, sin regla): eso fue un error del copiado, no una regla.
# True = (NO usar) abrir solo lo que no iba en el reporte anterior — hipótesis descartada el 06-11-2026.
SOLO_NUEVOS = False

# Regla de acuerdos (fórmula de la plantilla): días hábiles entre FECHA_FINANCIACION y hoy <= 30 → Apertura.
DIAS_ACUERDOS = 30
# La fórmula de la plantilla apuntaba a una lista de festivos VACÍA (XEB2:XEB21), así que no restaba festivos.
# Se replica igual. Poner True para que sí reste los festivos de Colombia.
ACUERDOS_CON_FESTIVOS = False

DIAS_VIGENCIA = 30   # FECHA LIMITE VIGENCIA APERTURA = WORKDAY(fecha, 30, festivos)

CORREO = {   # 05-11-2026 "PQR y acuerdos de pago la Empresa"
    "para": "contacto@externo.com",
    "cc": "jefe@empresa.com; contacto1@empresa.com; contacto@externo.com; juridica@empresa.com",
    "asunto": "PQR y acuerdos de pago la Empresa",
}
