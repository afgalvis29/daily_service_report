"""Réplica de WORKDAY / NETWORKDAYS de Excel con festivos de Colombia (Ley Emiliani + Pascua)."""
import datetime as dt

import pandas as pd

from modulos import fechas as F


def test_festivos_2026_incluyen_los_trasladados():
    f = set(F.festivos(2026))
    assert dt.date(2026, 1, 12) in f      # Reyes, trasladado al lunes
    assert dt.date(2026, 4, 3) in f       # Viernes Santo (depende de la Pascua)
    assert dt.date(2026, 11, 16) in f     # Independencia de Cartagena, trasladado


def test_workday_salta_fin_de_semana_y_festivo():
    s = pd.Series(pd.to_datetime(["2026-11-13"]))          # viernes; el lunes 16 es festivo
    assert str(F.workday(s, 1)[0]) == "2026-11-17"


def test_networkdays_cuenta_ambos_extremos():
    s = pd.Series(pd.to_datetime(["2026-12-24"]))
    assert int(F.networkdays(s, dt.date(2026, 12, 31))[0]) == 5   # 24, 28, 29, 30 y 31 (el 25 es festivo)
