"""Lee los dos planos de SISCOM (texto separado por |, Windows-1252): .bz2, .zip o sin comprimir."""
import bz2
import gzip
import io
import zipfile
from pathlib import Path

import pandas as pd

import config

# Columnas de la consulta "Reporte comercializadora" (Power Query) que se pasan a número / fecha / hora
ENTEROS_RAD = ["NUMERO", "CUENTA", "DOCUMENTO RECLAMANTE", "TELEFONO", "CELULAR", "DIAS RADICACION A RESOLUCION",
               "DIAS RADICACION A VISITA", "ID TERCERO"]
FECHAS_RAD = ["FECHA RADICACION", "FECHA GENERA AMPLIACION", "FECHA INICIA PROBATORIO", "FECHA FIN PROBATORIO",
              "FECHA VENCIMIENTO", "FECHA GENERACION CITACION", "FECHA GENERACION AVISO", "FECHA NOTIFICACION",
              "FECHA REAL RECEPCION", "FECHA VENCIMIENTO RECEPCION", "FECHA VISITA", "FECHA VISITA_1"]
FECHAHORA_RAD = ["FECHA CALIFICA VISITA", "FECHA CALIFICA RESOLUCION"]

ENTEROS_ACU = ["PAGARE", "CUENTA", "CLASEUSO", "ESTRATO", "VALOR_FINANCIADO", "CUOTAS_PACTADAS", "CUOTAS_PENDIENTES",
               "CEDULA", "TELEFONO_CELULAR", "TELEFONO_FIJO", "CUOTAS_COBRADAS", "CUOTAS_ATRASADAS",
               "EDAD_ULTIMA_FACTURA", "VALOR_CUOTA", "CUOTAS_PAGADAS"]
DECIMALES_ACU = ["ACPC_VALCUOTAINICIAL", "CAPITAL_FACTURADO", "CAPITAL_FACTURADO_PENDIENTE_X_PAGAR", "TASA",
                 "CAPITAL_FACTURADO_PAGADO"]
MESES_EN = {"ENE": "JAN", "ABR": "APR", "AGO": "AUG", "DIC": "DEC"}   # por si SISCOM saca el mes en español


def buscar(prefijo):
    """El plano más reciente de la carpeta entrada (suelto, o dentro de un .zip)."""
    cands = [p for p in config.ENTRADA.glob("*") if p.is_file() and p.name.lower().startswith(prefijo.lower())]
    for z in config.ENTRADA.glob("*.zip"):
        try:
            with zipfile.ZipFile(z) as zf:
                if any(Path(n).name.lower().startswith(prefijo.lower()) for n in zf.namelist()):
                    cands.append(z)
        except zipfile.BadZipFile:
            pass
    if not cands:
        return None
    return max(cands, key=lambda p: p.stat().st_mtime)


def _texto(ruta, prefijo):
    if ruta.suffix.lower() == ".zip":
        with zipfile.ZipFile(ruta) as zf:
            n = next(n for n in zf.namelist() if Path(n).name.lower().startswith(prefijo.lower()))
            datos = zf.read(n)
    else:
        datos = ruta.read_bytes()
    # SISCOM entrega los planos comprimidos en .bz2 (a veces dentro del .zip): se descomprimen aquí
    if datos[:3] == b"BZh":
        datos = bz2.decompress(datos)
    elif datos[:2] == b"\x1f\x8b":
        datos = gzip.decompress(datos)
    return datos.decode("cp1252", errors="replace")


def _tabla(texto):
    """Separa por |. Si un texto trae un salto de línea por dentro, une la fila hasta completar las columnas."""
    lineas = texto.replace("\r\n", "\n").replace("\r", "\n").split("\n")
    titulos = lineas[0].split("|")
    n, filas, buf = len(titulos), [], ""
    for ln in lineas[1:]:
        buf = ln if not buf else buf + " " + ln
        if buf.count("|") >= n - 1:
            filas.append(buf.split("|")[:n])
            buf = ""
    if buf.strip():
        filas.append((buf.split("|") + [""] * n)[:n])
    vistos = {}
    for i, t in enumerate(titulos):          # "FECHA VISITA" viene repetida → FECHA VISITA_1 (igual que Excel)
        if t in vistos:
            vistos[t] += 1
            titulos[i] = f"{t}_{vistos[t]}"
        else:
            vistos[t] = 0
    return pd.DataFrame(filas, columns=titulos)


def _entero(s):
    return pd.to_numeric(s.str.strip().replace("", None), errors="coerce").astype("Int64")


def leer_radicados(ruta):
    d = _tabla(_texto(ruta, config.PLANO_RADICADOS))
    for c in ENTEROS_RAD:
        if c in d:
            d[c] = _entero(d[c])
    for c in FECHAS_RAD:
        if c in d:
            d[c] = pd.to_datetime(d[c].str.strip(), format="%d/%m/%Y", errors="coerce")
    for c in FECHAHORA_RAD:
        if c in d:
            d[c] = pd.to_datetime(d[c].str.strip(), dayfirst=True, errors="coerce")
    if "HORA" in d:
        d["HORA"] = pd.to_datetime(d["HORA"].str.strip(), format="%H:%M:%S", errors="coerce").dt.time
    return d


def _fecha_siscom(s):
    """14-OCT-26 → fecha (lo que antes se arreglaba a mano en la columna FECHA_FINANCIACION)."""
    s = s.str.strip().str.upper()
    for es, en in MESES_EN.items():
        s = s.str.replace(f"-{es}-", f"-{en}-", regex=False)
    f = pd.to_datetime(s, format="%d-%b-%y", errors="coerce")
    falta = f.isna() & s.ne("")
    if falta.any():
        f[falta] = pd.to_datetime(s[falta], dayfirst=True, errors="coerce")
    return f


def leer_convenios(ruta):
    d = _tabla(_texto(ruta, config.PLANO_CONVENIOS))
    for c in ENTEROS_ACU:
        if c in d:
            d[c] = _entero(d[c])
    for c in DECIMALES_ACU:
        if c in d:
            d[c] = pd.to_numeric(d[c].str.strip().replace("", None), errors="coerce")
    for c in ("FECHA_FINANCIACION", "FECHA_ULTIMAFACTURA"):
        if c in d:
            d[c] = _fecha_siscom(d[c])
    return d
