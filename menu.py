"""
Reporte diario COMERCIALIZADORA — apertura / no apertura (PQR y acuerdos de pago).

Antes: 2 planos → Reporte comercializadora (Power Query) → Plantilla Apertura y no Apertura → PQR la Empresa_Comercializadora → catastro →
filtro → correo. Ahora: dejas los 2 planos en reportes_comercializadora\\entrada y corres la opción 1.
"""
import os
import shutil
import sys
from datetime import date, datetime
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent))

import pandas as pd  # noqa: E402

import config  # noqa: E402
from modulos import catastro, correos, planos, reporte  # noqa: E402


def linea():
    print("-" * 78)


def preguntar(txt, defecto="s"):
    r = input(f"{txt} [{'S/n' if defecto == 's' else 's/N'}]: ").strip().lower()
    return (r or defecto).startswith("s")


def carpetas():
    for c in (config.ENTRADA, config.PROCESADOS, config.ENVIADOS, config.CONTROL):
        c.mkdir(parents=True, exist_ok=True)


def ruta_hoy(hoy):
    return config.ENVIADOS / hoy.isoformat() / config.NOMBRE_ADJUNTO


# ---------------------------------------------------------------- opción 1
def generar():
    hoy = date.today()
    carpetas()
    f_rad = planos.buscar(config.PLANO_RADICADOS)
    f_con = planos.buscar(config.PLANO_CONVENIOS)
    if not f_rad or not f_con:
        print("Faltan planos en la carpeta entrada:")
        print(f"   {config.ENTRADA}")
        print(f"   radicados comerciales y operativos: {'OK ' + f_rad.name if f_rad else 'NO ESTÁ'}")
        print(f"   convenios (acuerdos de pago):       {'OK ' + f_con.name if f_con else 'NO ESTÁ'}")
        print("Descárgalos de SISCOM (FCR > Gestión de archivos > Consulta de planos), 3 meses atrás, y déjalos ahí.")
        return None
    for f in (f_rad, f_con):
        edad = (datetime.now() - datetime.fromtimestamp(f.stat().st_mtime)).days
        if edad >= 1:
            print(f"⚠️  {f.name} tiene {edad} día(s). ¿Es el de hoy?")
            if not preguntar("¿Sigo con ese plano?", "n"):
                return None

    print(f"1/5 Leyendo planos:\n   {f_rad.name}\n   {f_con.name}")
    rad_todo = planos.leer_radicados(f_rad)
    acu_todo = planos.leer_convenios(f_con)

    anterior = reporte.reporte_anterior(hoy) if config.SOLO_NUEVOS else None
    enviados = reporte.numeros_enviados(anterior)
    no_ap = reporte.lista_no_apertura()
    print("2/5 Reglas: Trámite o Seguimiento ENTE → Apertura (todas las filas)")
    print(f"   Lista 'No apertura' (reiterativas): {len(no_ap)} cuentas")

    rad, total_rad = reporte.depurar_radicados(rad_todo)
    rad, motivo = reporte.apertura_radicados(rad, enviados, no_ap)
    acu, total_acu = reporte.depurar_acuerdos(acu_todo)
    acu, dias_acu = reporte.apertura_acuerdos(acu, hoy)

    print("3/5 Cuenta Comercializadora desde el catastro")
    comercializadora, cat_txt, cat_fecha = catastro.cargar()
    print(f"   catastro: {cat_txt} — {len(comercializadora):,} cuentas con cuenta Comercializadora")
    if (datetime.now() - cat_fecha).days > 15:
        print("⚠️  El catastro tiene más de 15 días. Si hay cuentas nuevas en el reporte, puede faltar su cuenta Comercializadora.")
    gen = reporte.general_pqr(rad, comercializadora)
    gen_acu = reporte.general_acuerdos(acu, comercializadora)

    ab_rad = gen[gen["GESTION"] == config.APERTURA]
    ab_acu = gen_acu[gen_acu["GESTION"] == config.APERTURA]
    sin_comercializadora = pd.concat([ab_rad[ab_rad["CUENTA COMERCIALIZADORA"].isna()].assign(TABLA="PQR"),
                          ab_acu[ab_acu["CUENTA COMERCIALIZADORA"].isna()].assign(TABLA="Acuerdos")])

    print("4/5 Escribiendo Excel")
    destino = ruta_hoy(hoy)
    if destino.exists() and not preguntar(f"Ya existe el reporte de hoy ({destino.parent.name}). ¿Lo reemplazo?"):
        return None
    reporte.escribir_pqr(destino, rad, gen, acu, gen_acu, hoy)

    revisar = rad.loc[motivo.ne(""), ["NUMERO", "CUENTA", "FECHA RADICACION", "ESTADO", "ACTIVIDAD", "TIPO"]].copy()
    revisar["MOTIVO NO APERTURA"] = motivo[motivo.ne("")]
    acu_ctrl = acu[["PAGARE", "CUENTA", "FECHA_FINANCIACION", "Apertura"]].copy()
    acu_ctrl["DIAS HABILES"] = dias_acu
    resumen = [
        ("Reporte COMERCIALIZADORA", hoy.strftime("%d/%m/%Y")),
        ("Plano radicados", f_rad.name),
        ("Plano convenios", f_con.name),
        ("Catastro", cat_txt),
        ("", ""),
        ("Radicados en el plano", total_rad),
        ("  quedan (Comercial, sin ciclos 1/50/77/78/E-90/FN)", len(rad)),
        ("  APERTURA", len(ab_rad)),
        ("  cumplen la fórmula pero ya se enviaron", int(motivo.str.startswith("Cumple").sum())),
        ("  cuentas de la lista 'No apertura'", int(motivo.str.startswith("Cuenta").sum())),
        ("Acuerdos de pago en el plano", total_acu),
        ("  quedan (sin ciclos fuera)", len(acu)),
        ("  APERTURA (≤ 30 días hábiles)", len(ab_acu)),
        ("", ""),
        ("Aperturas SIN cuenta Comercializadora (revisar antes de enviar)", len(sin_comercializadora)),
    ]
    ctrl = config.CONTROL / f"control_{hoy.isoformat()}.xlsx"
    reporte.escribir_control(ctrl, resumen, [("Sin cuenta Comercializadora", sin_comercializadora), ("No abiertas por regla", revisar),
                                             ("Acuerdos días", acu_ctrl)])

    # planos usados → procesados\<fecha>
    dest_pl = config.PROCESADOS / hoy.isoformat()
    dest_pl.mkdir(parents=True, exist_ok=True)
    for f in {f_rad, f_con}:
        try:
            shutil.move(str(f), str(dest_pl / f.name))
        except Exception as e:
            print(f"   (no pude mover {f.name}: {e})")

    linea()
    print(f"5/5 LISTO  →  {destino}")
    print(f"   PQR: {len(rad):,} radicados · APERTURA {len(ab_rad)}")
    print(f"   Acuerdos de pago: {len(acu)} · APERTURA {len(ab_acu)}")
    print(f"   Control (no se envía): {ctrl.name}")
    if len(sin_comercializadora):
        print(f"⚠️  {len(sin_comercializadora)} apertura(s) sin cuenta Comercializadora → mira la hoja 'Sin cuenta Comercializadora' del control.")
    linea()
    return destino


# ---------------------------------------------------------------- opción 2
def borrador(ruta=None):
    ruta = ruta or ruta_hoy(date.today())
    if not ruta.exists():
        print(f"No está el reporte de hoy: {ruta}\nCorre primero la opción 1.")
        return
    c = config.CORREO
    correos.crear_borrador(c["para"], c["cc"], c["asunto"], correos.html_comercializadora(), [ruta])
    print("Borrador creado en Outlook (con tu firma y el Excel adjunto). Revísalo y envíalo tú.")


def main():
    while True:
        linea()
        print("REPORTE DIARIO COMERCIALIZADORA — apertura / no apertura")
        print(f"Planos en: {config.ENTRADA}")
        linea()
        print("1. Generar el reporte de hoy (y dejar el borrador del correo)")
        print("2. Solo crear el borrador del correo con el reporte de hoy")
        print("3. Abrir la lista de cuentas 'No apertura' (reiterativas)")
        print("4. Abrir la carpeta del reporte")
        print("0. Salir")
        op = input("Opción: ").strip()
        try:
            if op == "1":
                r = generar()
                if r and preguntar("¿Creo el borrador del correo a Comercializadora?"):
                    borrador(r)
            elif op == "2":
                borrador()
            elif op == "3":
                os.startfile(config.LISTA_NO_APERTURA)
            elif op == "4":
                carpetas()
                os.startfile(config.CARPETA)
            elif op == "0":
                return
        except Exception as e:
            print(f"❌ Error: {e}")


if __name__ == "__main__":
    main()
