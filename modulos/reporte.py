"""Arma el reporte: depura, aplica las reglas de apertura, cruza la cuenta Comercializadora y escribe los dos Excel."""
from datetime import date, datetime

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

import config
from modulos import fechas

VERDE = PatternFill("solid", fgColor="70AD47")
BLANCO = Font(bold=True, color="FFFFFF")
F_FECHA = "dd/mm/yyyy"
F_HORA = "h:mm:ss AM/PM"


# ---------------------------------------------------------------- historial (reporte anterior)
def reporte_anterior(hoy=None):
    """El último PQR enviado ANTES de hoy: enviados\\AAAA-MM-DD\\PQR la Empresa_Comercializadora.xlsx."""
    hoy = hoy or date.today()
    if not config.ENVIADOS.exists():
        return None
    previos = []
    for d in config.ENVIADOS.iterdir():
        try:
            f = datetime.strptime(d.name[:10], "%Y-%m-%d").date()
        except ValueError:
            continue
        if f < hoy and (d / config.NOMBRE_ADJUNTO).exists():
            previos.append((f, d / config.NOMBRE_ADJUNTO))
    return max(previos)[1] if previos else None


def numeros_enviados(ruta):
    if ruta is None:
        return set()
    d = pd.read_excel(ruta, sheet_name="Apertura y No apertura", usecols=["NUMERO"])
    return set(pd.to_numeric(d["NUMERO"], errors="coerce").dropna().astype(int))


def lista_no_apertura():
    if not config.LISTA_NO_APERTURA.exists():
        return set()
    d = pd.read_excel(config.LISTA_NO_APERTURA, dtype=str)
    return set(d.iloc[:, 0].dropna().str.strip().str.replace(r"\.0$", "", regex=True))


# ---------------------------------------------------------------- reglas
def depurar_radicados(d):
    """= consulta 'Reporte comercializadora': solo Comercial, sin ciclos fuera, de lo más reciente a lo más antiguo."""
    total = len(d)
    d = d[d["TIPO GENERAL"].str.strip().eq("Comercial") & ~d["CICLO"].str.strip().isin(config.CICLOS_FUERA)]
    d = d.sort_values(["FECHA RADICACION", "NUMERO"], ascending=False, kind="stable").reset_index(drop=True)
    return d, total


def apertura_radicados(d, enviados, no_apertura):
    estado = d["ESTADO"].fillna("").str.strip()
    formula = d["ACTIVIDAD"].fillna("").str.strip().eq("Seguimiento ENTE") | estado.str.match(r"^Tr.{1,3}mite$")
    ya = d["NUMERO"].isin(enviados) if config.SOLO_NUEVOS else pd.Series(False, index=d.index)
    reiterativa = d["CUENTA"].astype(str).isin(no_apertura)
    abre = formula & ~ya & ~reiterativa
    d = d.copy()
    d["Apertura"] = abre.map({True: config.APERTURA, False: config.NO_APERTURA_PQR})
    motivo = pd.Series("", index=d.index)
    motivo[formula & ya] = "Cumple la fórmula pero ya iba en el reporte anterior"
    motivo[formula & reiterativa] = "Cuenta de la lista 'No apertura' (reiterativa)"
    return d, motivo


def depurar_acuerdos(d):
    total = len(d)
    d = d[~d["CICLO"].str.strip().isin(config.CICLOS_FUERA)]
    d = d.sort_values(["FECHA_FINANCIACION", "PAGARE"], ascending=False, kind="stable").reset_index(drop=True)
    return d, total


def apertura_acuerdos(d, hoy):
    """La plantilla de acuerdos NO tiene el cruce con la lista 'No apertura': solo los días."""
    dias = fechas.networkdays(d["FECHA_FINANCIACION"], hoy, con_festivos=config.ACUERDOS_CON_FESTIVOS)
    abre = pd.Series(dias, index=d.index) <= config.DIAS_ACUERDOS
    d = d.copy()
    d["Apertura"] = abre.map({True: config.APERTURA, False: config.NO_APERTURA_ACUERDOS})
    return d, dias


# ---------------------------------------------------------------- tablas generales
def general_pqr(d, comercializadora):
    g = pd.DataFrame({
        "OPERADOR DE SERVICIO": "la Empresa",
        "NUMERO RECLAMO OPERADOR": d["NUMERO"],
        "CUENTA OPERADOR": d["CUENTA"],
        "CUENTA COMERCIALIZADORA": d["CUENTA"].astype(str).map(comercializadora),
        "FUENTE": d["FUENTE"],
        "GESTION": d["Apertura"],
        "FECHA RADICACIÓN": d["FECHA RADICACION"],
    })
    g["FECHA LIMITE VIGENCIA APERTURA"] = fechas.workday(g["FECHA RADICACIÓN"], config.DIAS_VIGENCIA)
    g["CUENTA COMERCIALIZADORA"] = pd.to_numeric(g["CUENTA COMERCIALIZADORA"], errors="coerce").astype("Int64")
    return g


def general_acuerdos(d, comercializadora):
    g = pd.DataFrame({
        "OPERADOR DE SERVICIO": "la Empresa",
        "NUMERO PARGARE OPERADOR": d["PAGARE"],      # así está escrito en el original
        "CUENTA OPERADOR": d["CUENTA"],
        "CUENTA COMERCIALIZADORA": d["CUENTA"].astype(str).map(comercializadora),
        "FUENTE": "Verbal",
        "GESTION": d["Apertura"],
        "FECHA FINANCIACION": d["FECHA_FINANCIACION"],
    })
    g["FECHA LIMITE VIGENCIA APERTURA"] = fechas.workday(g["FECHA FINANCIACION"], config.DIAS_VIGENCIA)
    g["CUENTA COMERCIALIZADORA"] = pd.to_numeric(g["CUENTA COMERCIALIZADORA"], errors="coerce").astype("Int64")
    return g


# ---------------------------------------------------------------- Excel
def _valor(v):
    if v is None or v is pd.NA or v is pd.NaT:
        return None
    if isinstance(v, float) and v != v:
        return None
    if isinstance(v, pd.Timestamp):
        return v.to_pydatetime()
    if hasattr(v, "item") and not isinstance(v, str):
        try:
            v = v.item()
        except Exception:
            pass
        if isinstance(v, int) and abs(v) > 10 ** 17:      # numpy datetime64 en nanosegundos
            return pd.Timestamp(v).to_pydatetime()
    if isinstance(v, str) and v == "":
        return None
    return v


def _hoja(wb, nombre, df, filtro_col=None, anchos=None):
    ws = wb.create_sheet(nombre)
    ws.append(list(df.columns))
    for c in ws[1]:
        c.fill, c.font = VERDE, BLANCO
        c.alignment = Alignment(vertical="center")
    for fila in df.itertuples(index=False):
        ws.append([_valor(v) for v in fila])
    for j, col in enumerate(df.columns, start=1):
        letra = get_column_letter(j)
        serie = df[col]
        if pd.api.types.is_datetime64_any_dtype(serie) or "FECHA" in str(col).upper():
            for c in ws[letra][1:]:
                c.number_format = F_FECHA
        elif col == "HORA":
            for c in ws[letra][1:]:
                c.number_format = F_HORA
        ws.column_dimensions[letra].width = (anchos or {}).get(col, min(max(len(str(col)) + 2, 12), 45))
    ws.freeze_panes = "A2"
    ultima = get_column_letter(len(df.columns))
    ws.auto_filter.ref = f"A1:{ultima}{len(df) + 1}"
    if filtro_col is not None:          # deja la tabla filtrada solo en Apertura (como se envía)
        j = list(df.columns).index(filtro_col)
        ws.auto_filter.add_filter_column(j, [config.APERTURA])
        for i, v in enumerate(df[filtro_col], start=2):
            if v != config.APERTURA:
                ws.row_dimensions[i].hidden = True
    return ws


def escribir_pqr(ruta, rad, gen, acu, gen_acu, hoy):
    wb = Workbook()
    wb.remove(wb.active)
    _hoja(wb, "Apertura y No apertura", rad)
    ws = _hoja(wb, "General PQR", gen, filtro_col="GESTION",
               anchos={"GESTION": 44, "NUMERO RECLAMO OPERADOR": 26, "FECHA LIMITE VIGENCIA APERTURA": 30})
    _hoja(wb, "Acuerdos de pago G.", acu)
    _hoja(wb, "Acuerdos de pago", gen_acu, filtro_col="GESTION",
          anchos={"GESTION": 44, "NUMERO PARGARE OPERADOR": 26, "FECHA LIMITE VIGENCIA APERTURA": 30})
    fest = [d for d in fechas.lista_festivos(hoy.year, hoy.year + 1)]
    dias = pd.DataFrame({"Fecha del dia": [hoy] + [None] * (len(fest) - 1), "FESTIVOS": fest})
    dias["Fecha del dia"] = pd.to_datetime(dias["Fecha del dia"])
    dias["FESTIVOS"] = pd.to_datetime(dias["FESTIVOS"])
    _hoja(wb, "Dias", dias)
    wb.active = wb.sheetnames.index("General PQR")
    ws.sheet_view.tabSelected = True
    wb["Apertura y No apertura"].sheet_view.tabSelected = False
    ruta.parent.mkdir(parents=True, exist_ok=True)
    wb.save(ruta)


def escribir_control(ruta, resumen, tablas):
    wb = Workbook()
    ws = wb.active
    ws.title = "Resumen"
    for k, v in resumen:
        ws.append([k, v])
    ws.column_dimensions["A"].width = 60
    ws.column_dimensions["B"].width = 60
    ws["A1"].font = Font(bold=True)
    for nombre, df in tablas:
        if df is not None and len(df):
            _hoja(wb, nombre[:31], df)
    ruta.parent.mkdir(parents=True, exist_ok=True)
    wb.save(ruta)
