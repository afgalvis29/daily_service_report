"""Festivos de Colombia (Ley Emiliani) y días hábiles iguales a NETWORKDAYS / WORKDAY de Excel."""
from datetime import date, timedelta

import numpy as np


def _pascua(a):
    a1, b, c = a % 19, a // 100, a % 100
    d, e = b // 4, b % 4
    f = (b + 8) // 25
    g = (b - f + 1) // 3
    h = (19 * a1 + b - d - g + 15) % 30
    i, k = c // 4, c % 4
    l_ = (32 + 2 * e + 2 * i - h - k) % 7
    m = (a1 + 11 * h + 22 * l_) // 451
    mes = (h + l_ - 7 * m + 114) // 31
    dia = (h + l_ - 7 * m + 114) % 31 + 1
    return date(a, mes, dia)


def _lunes(d):
    return d + timedelta(days=(7 - d.weekday()) % 7)


def festivos(anio):
    p = _pascua(anio)
    fijos = [date(anio, 1, 1), date(anio, 5, 1), date(anio, 7, 20), date(anio, 8, 7), date(anio, 12, 8),
             date(anio, 12, 25), p - timedelta(days=3), p - timedelta(days=2)]
    movibles = [date(anio, 1, 6), date(anio, 3, 19), date(anio, 6, 29), date(anio, 8, 15), date(anio, 10, 12),
                date(anio, 11, 1), date(anio, 11, 11), p + timedelta(days=39), p + timedelta(days=60),
                p + timedelta(days=68)]
    return sorted(set(fijos + [_lunes(d) for d in movibles]))


def lista_festivos(desde=2025, hasta=None):
    hasta = hasta or date.today().year + 1
    return [d for a in range(desde, hasta + 1) for d in festivos(a)]


def _np(fechas):
    return np.array(fechas, dtype="datetime64[D]")


def networkdays(inicio, fin, con_festivos=True):
    """= NETWORKDAYS(inicio, fin) de Excel (cuenta ambos extremos)."""
    hol = _np(lista_festivos()) if con_festivos else _np([])
    ini = inicio.values.astype("datetime64[D]")
    fin = np.datetime64(fin, "D")
    out = np.full(len(ini), 99999)            # sin fecha → nunca abre
    ok = ~np.isnat(ini)
    out[ok] = np.busday_count(ini[ok], fin + 1, holidays=hol)
    return out


def workday(inicio, dias):
    """= WORKDAY(inicio, dias, festivos) de Excel."""
    hol = _np(lista_festivos())
    ini = inicio.values.astype("datetime64[D]")
    out = np.full(len(ini), np.datetime64("NaT"), dtype="datetime64[D]")
    ok = ~np.isnat(ini)
    out[ok] = np.busday_offset(ini[ok], dias, roll="backward", holidays=hol)
    return out
