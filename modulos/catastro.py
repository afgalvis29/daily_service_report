"""Cuenta Comercializadora = CUENTA_FAC_CONJUNTA del catastro de SISCOM, buscando por CUENTA_CONTRATO (cuenta operador).
Usa el catastro más reciente que encuentre: .bz2 de 'actual', .bz2 de 'historico' o la copia rápida del buscador."""
import bz2
from datetime import datetime

import pandas as pd

import config

COLS = ["CUENTA_CONTRATO", "CUENTA_FAC_CONJUNTA"]


def _candidatos():
    c = []
    for carpeta in (config.CATASTRO_ACTUAL, config.CATASTRO_HISTORICO):
        if carpeta.exists():
            c += [p for p in carpeta.glob("Planoestructuracatastroaldia*") if p.suffix.lower() in (".bz2", "")]
    if config.CATASTRO_RAPIDA.exists():
        c.append(config.CATASTRO_RAPIDA)
    return sorted(c, key=lambda p: p.stat().st_mtime, reverse=True)


def _leer(ruta):
    if ruta.suffix.lower() == ".pkl":
        df = pd.read_pickle(ruta)
        return df[COLS].astype(str)
    abrir = bz2.open if ruta.suffix.lower() == ".bz2" else open
    with abrir(ruta, "rt", encoding="latin-1") as fh:
        return pd.read_csv(fh, sep="|", dtype=str, keep_default_na=False, usecols=COLS)


def cargar(avisar=print):
    """Devuelve (diccionario cuenta operador → cuenta Comercializadora, texto con el archivo usado)."""
    errores = []
    for ruta in _candidatos():
        try:
            avisar(f"   leyendo catastro {ruta.name} (puede tardar 1 minuto)...")
            df = _leer(ruta)
        except Exception as e:  # pickle de otra versión de pandas, archivo a medio sincronizar, etc.
            errores.append(f"{ruta.name}: {e}")
            continue
        df = df[df["CUENTA_FAC_CONJUNTA"].str.strip().ne("")]
        mapa = dict(zip(df["CUENTA_CONTRATO"].str.strip().str.lstrip("0"),
                        df["CUENTA_FAC_CONJUNTA"].str.strip().str.lstrip("0")))
        fecha = datetime.fromtimestamp(ruta.stat().st_mtime)
        return mapa, f"{ruta.name} ({fecha:%d/%m/%Y})", fecha
    raise FileNotFoundError("No pude leer ningún catastro.\n  Deja el plano de catastro de SISCOM (.bz2) en:\n  "
                            f"{config.CATASTRO_ACTUAL}\n" + "\n".join(errores))
