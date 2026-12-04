r"""
Verificador de mano de obra y materiales instalados - Grupo SYM

Hace todo en un solo paso:
  1. Entra a SipremSOL y descarga Mano de Obra y Consumo de Materiales
     (Hasta = hoy; Desde = último día laborado antes de hoy), descomprime el .zip
     y deja un solo Excel en cada carpeta.
  2. Verifica el cobro y guarda el resultado.
  3. Descarga el PDF del acta de cada orden que quedó en NO CUMPLE o REVISAR a la carpeta ORDENES.
  4. Entra a Centro Técnico > Ventana De Auditorias y corrige el cobro (SI/NO) de las
     manos de obra mal cobradas. Si la orden ya se fue de ventana, lo informa y no cambia.
Uso:  python siprem_mano_obra.py            (descarga + verifica + actas + corrige cobros)
      python siprem_mano_obra.py --sin-descarga   (solo verifica lo que ya hay)
      python siprem_mano_obra.py --sin-cambios    (no toca los cobros en SIPREM)
      python siprem_mano_obra.py --probar-cobros  (recorre los cambios pero cancela al final)
      python siprem_mano_obra.py --desde-resultado (solo corrige cobros con el Excel que ya está en RESULTADO)
      python siprem_mano_obra.py --sin-materiales  (corrige manos de obra pero no toca materiales)
      python siprem_mano_obra.py --sin-anomalias   (no lee las actas para ver anomalías sin costo)
      python siprem_mano_obra.py --sin-descarga --sin-actas --orden 171730966   (corrige solo esa orden)

Lee:
  - la categoría/estrato de cada orden sale del ACTA PDF (campo TIPO CLIENTE), carpeta ORDENES;
    las órdenes con inspección/revisión conforme, daño inexistente o conexión corregida no llevan acta:
    su categoría sale de CATEGORIAS.xlsx (A = NIC, B = categoría) en la carpeta de este script
  - el reporte de mano de obra más reciente de la carpeta MANO DE OBRA (xlsx, xls o csv)
  - el reporte de materiales más reciente de la carpeta MATERIALES (xlsx, xls o csv)
Genera en la carpeta RESULTADO: resultado_AAAA-MM-DD.xlsx
  (hojas: Resumen, Acciones, Mano de obra, Materiales, Criterios)
"""
import contextlib
import io
import os
import json
import shutil
import subprocess
import sys
import threading
import time

import numpy as np

# ===================== PANTALLA DE CARGA (agujero negro de letras) =====================
# Se ejecuta en un PROCESO APARTE (el mismo script con --animacion) para que no se trabe
# mientras pandas procesa los archivos. Solo usa numpy, así que arranca rápido.
_RELLENO = np.array([list(".'`,:;-~^_\"!"), list("ilI!<>+?][}{"),
                     list("tfjrxnuvczXY"), list("QO0Z8%B@$&MW")])
_ANCLAS = [(0.00, (58, 30, 16)), (0.25, (128, 68, 30)), (0.50, (192, 112, 50)),
           (0.75, (230, 172, 102)), (1.00, (247, 228, 192))]
_NCOL = 18
_FPS = 30


def habilitar_ansi():
    """Activa los códigos de color ANSI en la consola de Windows."""
    if os.name != "nt":
        return True
    try:
        import ctypes
        k = ctypes.windll.kernel32
        h = k.GetStdHandle(-11)
        modo = ctypes.c_ulong()
        if not k.GetConsoleMode(h, ctypes.byref(modo)):
            return False
        return bool(k.SetConsoleMode(h, modo.value | 0x0004))
    except Exception:
        return False


def _paleta_ansi():
    res = []
    for k in range(_NCOL):
        h = k / (_NCOL - 1)
        for (a, ca), (b, cb) in zip(_ANCLAS, _ANCLAS[1:]):
            if a <= h <= b:
                f = (h - a) / (b - a)
                r, g, bl = (int(ca[m] + (cb[m] - ca[m]) * f) for m in range(3))
                res.append(f"\x1b[38;2;{r};{g};{bl}m")
                break
    return res


def _suave(x):
    x = np.clip(x, 0.0, 1.0)
    return x * x * (3 - 2 * x)


def _geometria(cols, filas):
    """Todo lo que no cambia con el tiempo (se calcula una sola vez por tamaño de ventana)."""
    j = np.arange(cols)[None, :]
    i = np.arange(filas)[:, None]
    X = (j + 0.5 - cols * 0.5)
    Y = (i + 0.5 - filas * 0.52) * 2.0            # las celdas son ~2 veces más altas que anchas
    rs = 0.23 * filas                              # radio de la sombra
    fi = 0.20                                      # inclinación del disco
    xr = X * np.cos(fi) + Y * np.sin(fi)
    yr = -X * np.sin(fi) + Y * np.cos(fi)
    kt = 0.30
    g = {"cols": cols, "filas": filas}
    g["rh"] = np.hypot(X, Y) / rs
    g["ang_h"] = np.arctan2(Y, X)
    g["sen_h"] = yr / (np.hypot(X, Y) + 1e-6)
    g["rd"] = np.maximum(np.hypot(xr, yr / kt) / rs, 1e-3)
    g["ang_d"] = np.arctan2(yr / kt, xr)
    g["frente"] = yr > 0
    g["tang"] = np.array(list("-/|\\"))[(np.round(((g["ang_h"] + np.pi / 2) % np.pi) / (np.pi / 4)).astype(int)) % 4]
    rng = np.random.default_rng(11)
    g["hash"] = rng.integers(0, 12, (filas, cols))
    g["ruido"] = rng.random((filas, cols))
    return g


def _celdas(t, fase, g):
    """Caracteres y colores del instante t: el agujero se va formando y calentando."""
    rin, rmax = 1.16, 9.0
    e_anillo = _suave((t - 0.5) / 3.2)
    e_disco = _suave((t - 2.6) / 6.5)
    ganancia = 0.95 + 0.30 * _suave((t - 2.0) / 8.0)
    rd, ang_d, rh = g["rd"], g["ang_d"], g["rh"]
    lr = np.log(np.maximum(rd, rin) / rin)

    # disco de acreción
    radial = np.clip((rin / rd) ** 0.75 * 1.55, 0, 1.45)
    bandas = 0.5 + 0.5 * np.sin(lr * 9.5 - fase * 0.9 + 0.9 * np.sin(2 * ang_d + fase * 0.55))
    b = 0.20 + 0.80 * np.clip((bandas - 0.20) / 0.60, 0, 1)
    solido = np.clip(1.35 - lr * 0.95, 0, 1)
    textura = solido + (1 - solido) * b
    dopp = 1.0 - 0.30 * np.cos(ang_d - 0.35)         # el lado izquierdo brilla más
    extension = rin + (rmax - rin) * e_disco ** 1.05
    borde = np.clip((extension - rd) / (0.8 + 0.16 * extension), 0, 1)
    calor = radial * textura * dopp * borde * ganancia * (rd > rin) * (e_disco > 0.001)
    calor = np.where((rh >= 1.0) | g["frente"], calor, 0.0)   # la parte de atrás queda tapada por la sombra

    # luz curvada sobre la sombra (arco de arriba) y anillo interior, que se dibuja girando
    barrido = e_anillo * 2 * np.pi
    dentro = ((g["ang_h"] - (-2.6 + 0.35 * fase)) % (2 * np.pi)) < barrido
    arriba = np.clip(0.5 - 0.5 * g["sen_h"], 0, 1)
    lente = 1.5 * np.exp(-((rh - 1.36) / 0.30) ** 2) * (0.30 + 0.70 * arriba)
    lente += 1.2 * np.exp(-((rh - 1.07) / 0.08) ** 2)
    lente *= (0.82 + 0.18 * np.sin(g["ang_h"] * 6 - fase * 2.0)) * (0.55 + 0.6 * e_anillo)
    calor = np.clip(np.maximum(calor, np.where((rh >= 1.0) & dentro, lente, 0.0)), 0, 1.0)

    nivel = np.clip((calor * 3.6).astype(int), 0, 3)
    idx = (g["hash"] + (fase * 2 + lr * 6).astype(int)) % 12     # las letras fluyen con el giro
    encendido = calor > 0.07
    chars = np.where(encendido, _RELLENO[nivel, idx], " ")
    color = np.where(encendido, np.clip((calor * (_NCOL - 1)).astype(int), 0, _NCOL - 1), -1)

    # contorno fino de la sombra y estrellas
    fino = np.exp(-((rh - 1.0) / 0.035) ** 2) * 0.55 * (0.4 + 0.6 * e_anillo)
    libre = ~encendido & (fino > 0.12)
    chars = np.where(libre, g["tang"], chars)
    color = np.where(libre, 5, color)
    e = (~encendido) & ~libre & (rh > 1.05) & (g["ruido"] < 0.004) & (np.sin(1.3 * t + g["ruido"] * 9000) > -0.3)
    chars = np.where(e, np.where(g["ruido"] < 0.001, "+", "."), chars)
    color = np.where(e, 4, color)
    return np.ascontiguousarray(chars), color, int(encendido.sum())


def _componer(t, fase, g, esc, cols, lineas, fps, fin_resta):
    """Arma el texto completo de un cuadro (con colores) listo para escribir en la consola."""
    filas = g["filas"]
    chars, color, nletras = _celdas(t, fase, g)
    pos = np.where(color >= 0, np.arange(cols)[None, :], 0)
    np.maximum.accumulate(pos, axis=1, out=pos)          # los espacios heredan el color anterior
    eff = np.take_along_axis(np.where(color >= 0, color, 0), pos, axis=1)
    textos = chars.view(f"<U{cols}")[:, 0]
    out = ["\x1b[?2026h"]                                # actualización sincronizada (sin parpadeo)
    for r in range(filas):
        fila = eff[r]
        cortes = np.flatnonzero(fila[1:] != fila[:-1]) + 1
        txt = str(textos[r])
        out.append(f"\x1b[{r + 1};1H")
        a = 0
        for b in (*cortes.tolist(), cols):
            out.append(esc[fila[a]])
            out.append(txt[a:b])
            a = b

    punto = "*" if int(t * 2) % 2 == 0 else " "
    out.append(f"\x1b[2;{max(1, cols - 12)}H\x1b[38;2;232;120;140m{punto} t {t:05.2f}s")

    calor_hud = 0.6 + 2.2 * float(_suave((t - 1.0) / 9.0)) + 0.06 * np.sin(t * 1.7)
    if fin_resta is None:
        estado = "procesando archivos" + "." * (int(t * 2) % 4)
        derecha = f"running - {fps:d} fps"
    else:
        estado = f"listo - cerrando en {fin_resta}s"
        derecha = "done - closing"
    izq = "$ py siprem_mano_obra.py"
    linea4 = izq + " " * max(1, cols - len(izq) - len(derecha)) + derecha
    hud = ["Grupo SYM - 2026",
           f"giro {fase:5.2f}   calor {calor_hud:4.2f}",
           f"letras {nletras:05,}   {estado}",
           linea4,
           "-" * cols]
    for k, texto in enumerate(hud):
        out.append(f"\x1b[{filas + 1 + k};1H\x1b[38;2;105;105;105m{texto.ljust(cols)[:cols]}")
    out.append("\x1b[0m\x1b[?2026l")
    return "".join(out).encode("ascii", "replace")


def _hijo_animacion():
    """Proceso de la animación: dibuja a 30 fps hasta que el programa principal le avise."""
    if not habilitar_ansi():
        return
    fd = sys.stdout.fileno()

    def escribir(datos):
        while datos:
            datos = datos[os.write(fd, datos):]

    orden = {"fin": None, "abortar": False}

    def leer_ordenes():
        try:
            for linea in sys.stdin:
                partes = linea.strip().upper().split()
                if partes and partes[0] == "FIN":
                    extra = float(partes[1]) if len(partes) > 1 else 5.0
                    orden["fin"] = time.perf_counter() + extra
                elif partes and partes[0] == "ABORT":
                    orden["abortar"] = True
                    return
        except Exception:
            pass
        if orden["fin"] is None:           # el programa principal se cerró: salir
            orden["abortar"] = True

    threading.Thread(target=leer_ordenes, daemon=True).start()
    esc = _paleta_ansi()
    escribir(b"\x1b[?1049h\x1b[?25l\x1b[?7l\x1b[2J")       # pantalla aparte, sin cursor ni saltos de línea
    try:
        t0 = ultimo = siguiente = time.perf_counter()
        fase, fps_ema, n, g, tam = 0.0, float(_FPS), 0, None, None
        while not orden["abortar"]:
            ahora = time.perf_counter()
            if orden["fin"] is not None and ahora >= orden["fin"]:
                break
            t, dt, ultimo = ahora - t0, ahora - ultimo, ahora
            if dt > 0:
                fps_ema = 0.92 * fps_ema + 0.08 / dt
            fase += (0.05 + 0.30 * float(_suave(t / 9.0))) * dt
            if g is None or n % 15 == 0:
                ts = shutil.get_terminal_size((100, 30))
                nuevo = (max(40, ts.columns - 1), max(16, ts.lines))
                if nuevo != tam:
                    tam = nuevo
                    g = _geometria(tam[0], tam[1] - 5)
                    escribir(b"\x1b[2J")
            resta = None if orden["fin"] is None else max(0, int(orden["fin"] - ahora) + 1)
            escribir(_componer(t, fase, g, esc, tam[0], tam[1], min(_FPS, int(round(fps_ema))), resta))
            n += 1
            siguiente += 1.0 / _FPS
            espera = siguiente - time.perf_counter()
            if espera > 0:
                time.sleep(espera)
            else:
                siguiente = time.perf_counter()               # si se atrasa, no acumula retraso
    except KeyboardInterrupt:
        pass
    finally:
        try:
            escribir(b"\x1b[0m\x1b[?7h\x1b[?25h\x1b[?1049l")  # volver a la consola normal
        except Exception:
            pass


if __name__ == "__main__" and "--animacion" in sys.argv:
    _hijo_animacion()
    sys.exit(0)
# ========================================================================================

import datetime
import glob
import re
import unicodedata

import pandas as pd
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

# =========================== CONFIGURACIÓN ===========================
FILAS_A_SALTAR = 4

# Carpetas de trabajo
DIR_BASE = os.environ.get("VOF_DIR") or r"G:\Mi unidad\VOF CAMP"   # en la nube (GitHub) viene de VOF_DIR
EN_NUBE = bool(os.environ.get("CI"))        # GitHub Actions pone CI=true: navegador sin ventana
DIR_MANO_OBRA = os.path.join(DIR_BASE, "MANO DE OBRA")
DIR_MATERIALES = os.path.join(DIR_BASE, "MATERIALES")
DIR_RESULTADO = os.path.join(DIR_BASE, "RESULTADO")
DIR_CAMBIOS = os.path.join(DIR_BASE, "CAMBIOS REALIZADOS")
DIR_VIDEOS = os.path.join(DIR_BASE, "VIDEOS")         # consolidado de órdenes que llevan video (no se borra)
VIDEOS_ARCHIVO = "videos_consolidado.xlsx"
COLS_VIDEOS = ["Orden", "Fecha", "Hora", "NIC", "Técnico", "Proceso", "Tipo Orden", "IRREGULARIDAD", "TIPO DE IRRE",
               "LO SUBIÓ AL APLICATIVO", "Archivos en el panel", "Video encontrado el", "Primera vez en el resultado",
               "Última revisión", "Búsqueda"]
VIDEOS_DIAS = 5          # una orden sin video se deja de buscar cuando pasan estos días desde la visita
ARCHIVO_CAMBIOS = "cambios_realizados.xlsx"      # un solo archivo: historial de todos los cambios de cobro

# Mano de obra COBRABLE (lista editable)
COBRABLES = [
    "ADECUACION ACOMETIDA",
    "ADECUACION ACOMETIDA VARIACION VOLTAJE",
    "ADECUACION CAJA PORTAMEDIDOR",
    "ADECUACION DE CAJA Y ACOMETIDA",
    "CONEXION CORREGIDA",
    "DANO INEXISTENTE",
    "INSPECCION SERVICIO MD CONFORME",
    "INST. ACOMETIDA",
    "INST. ACOMETIDA Y ADECUACION DE CAJA PORTAMEDIDOR",
    "INST. ACTDA Y CAJA",
    "INST. ACTDA Y MEDIDOR",
    "INST. CAJA",
    "INST. CAJA Y ADECUACION DE ACOMETIDA",
    "INST. CAJA Y MEDIDOR",
    "INST. CAJA Y MEDIDOR MASIVO",
    "INST. COMPLETA SUMINISTRO MASIVO MD",
    "INST. COMPLETA SUMINISTRO MD",
    "INST. MEDIDOR",
    "INST. MEDIDOR MASIVO",
    "INST. MEDIDOR Y ADECUACION DE ACOMETIDA",
    "INST. MEDIDOR Y ADECUACION DE CAJA",
    "INST. MEDIDOR Y ADECUACION DE CAJA Y ACOMETIDA",
    "REUBICACION CAJA Y MEDIDOR",
    "REVISADO REQUIERE NORMALIZACION CON MEDIDOR",
    "REVISADO REQUIERE NORMALIZACION SIN MEDIDOR",
    "REVISION SERVICIO MD CONFORME",
    "SUMINISTRO REQUIERE NORMALIZACION CON ACCESORIOS",
    "SUMINISTRO REQUIERE NORMALIZACION CON MEDIDOR",
]
AV_IRREGULARIDAD = ["AV341", "AV342"]

# Se descarga el acta de las órdenes con estos resultados
RESULTADOS_CON_ACTA = ["NO CUMPLE", "REVISAR"]
# Órdenes con alguna de estas manos de obra NO se les descarga el acta (aunque no cumplan).
# REVISION SERVICIO MD CONFORME sí se descarga.
NO_DESCARGAR_ACTA = ["DANO INEXISTENTE", "INSPECCION SERVICIO MD CONFORME", "CONEXION CORREGIDA"]

# Estas manos de obra se cobran, pero SIPREM no deja cambiarles el cobro (no entran a Ventana
# de Auditorías): no se intentan corregir (siguen saliendo en el Excel de resultado).
# Las demás manos de obra mal cobradas de la misma orden sí se intentan.
NO_ENTRAN_VENTANA = ["INSPECCION SERVICIO MD CONFORME", "REVISION SERVICIO MD CONFORME", "DANO INEXISTENTE",
                     "CONEXION CORREGIDA"]

# Pantalla de carga en la consola (agujero negro)
ANIMACION = True          # False para desactivarla
SEGUNDOS_EXTRA = 5        # cuánto dura la animación después de terminar de procesar

# Columnas (posición 0 = A) del reporte de MANO DE OBRA
MO_ORDEN, MO_NIC, MO_PROCESO, MO_AV, MO_COBRABLE, MO_DESC, MO_OBS = 2, 3, 8, 9, 10, 11, 17
MO_NCOLS = 20
MO_NOMBRES = ["Acta", "Fecha", "Orden", "NIC", "Ciudad", "Barrio", "Dirección", "Tipo Orden",
              "Tipo Proceso", "AV", "Cobrable", "Descripción", "Valor", "Vehículo",
              "Tipo Operativa", "ID Técnico", "Técnico", "Observación", "Financiación", "Num Cuotas"]

# Columnas del reporte de MATERIALES
MA_ORDEN, MA_NIC, MA_PROCESO, MA_DESC, MA_COBRABLE = 1, 2, 4, 6, 14
MA_NCOLS = 18
MA_NOMBRES = ["Acta", "Orden", "Nic", "Fecha", "Tipo Proceso", "Código", "Descripción", "Cantidad",
              "Serie", "ID Técnico", "Técnico", "Tipo OS", "Tipo Trabajo", "Estado OSF", "Cobrable",
              "Financiacion", "Num cuotas", "Indicador Cobro"]

# Significado de cada tipo de orden
TIPO_ORDEN = {
    "TO103": "SEGUIMIENTO Y REVISION DE LA INSTALACION", "TO111": "RETIRO DE ACOMETIDA",
    "TO154": "INSPECCION NORMALIZACION", "TO155": "MODIFICACION POTENCIA",
    "TO156": "INSPECCION NORMALIZACION (Peticion/Reclamo)",
    "TO157": "MODIFICACION POTENCIA (Cambio condiciones BT)", "TO162": "VIGILANTE PCI",
    "TO250": "NORMALIZACION REVISION", "TO252": "NOMALIZACION LECTURAS",
    "TO253": "REVISION SUMINISTRO/MEDIDOR MD (CAMPAÑA)", "TO254": "ADECUACION DE ACOMETIDA",
    "TO256": "INSPECCION MD CAMPAÑA", "TO279": "REVISION CON AVM (CAMPAÑA)",
    "TO280": "INST/CAMBIO MEDIDOR MD MASIVO (CAMP)", "TO281": "INSTALACION/CAMBIO DE MEDIDOR MD",
    "TO283": "INSTALACION/CAMBIO DE MEDIDOR MD (CAMPAÑA)", "TO306": "BAJA CON CONSUMO",
    "TO309": "VERIFICACION TARIFA", "TO310": "TOMA DE RELECTURA MD (FACT)",
    "TO311": "INSPECCION MD (FACT)", "TO313": "REVISION SUMINISTRO/MEDIDOR MD (FACT)",
    "TO315": "INSPECCION SUM/MED DESVIACION DE CONSUMO (FACT)",
    "TO416": "REUBICACION DE MDDOR MD (LECT)", "TO417": "MEDIDOR DAÑADO (LEC)",
    "TO418": "ADECUACION CAJA PORTAMEDIDOR", "TO419": "MEDIDOR NO IDENTIFICADO - NO ENCONTRADO",
    "TO429": "REVISION POR POSIBLE IRREGULARIDAD", "TO500": "SUSPENSION TECNICA MANUAL",
    "TO501": "SUSPENSION DEL SERVICIO MD", "TO502": "RECONEXION SERVICIO MD",
    "TO503": "REVISION DE SUSPENSION MD", "TO504": "SUSPENSION DEL SERVICIO MI/MS",
    "TO505": "RECONEXION MI/MS", "TO506": "REVISION DE SUSPENSION MI/MS",
    "TO507": "REVERSION DE LA SUSPENSION", "TO508": "SEGUIMIENTO DE LA SUSPENSION MD",
    "TO510": "LEVANTAMIENTO DE MEDIDOR/EQUIPO DE MEDIDA", "TO511": "INSTALACION DE MEDIDOR MD",
    "TO520": "INSTALACION DE ACOMETIDA", "TO522": "CONEX. SERV. DIRECTO EN ESCRITORIO",
    "TO527": "CONEX. SUM. TEMPORAL MD SIN MEDIDOR", "TO528": "BAJA SUM. TEMPORAL MD SIN MEDIDOR",
    "TO543": "CORTE BAJA OTRAS CAUSAS", "TO549": "CAMBIO DE MEDIDOR MD",
    "TO550": "VERIFICACION FUNCIONAMIENTO DE MED", "TO581": "SUSPENSION DEL SERVICIO DIRIGIDA MD",
    "TO583": "RECONEXION DIRIGIDA MANUAL MD", "TO584": "SUSPENSION DEL SERVICIO DIRIGIDA MI/MS",
    "TO586": "RECONEXION DIRIGIDA MANUAL MI/MS", "TO590": "SUSPENSION OP COBROS",
    "TO591": "REVISION OP COBRO", "TO594": "SUSPENSION COBRO P15", "TO595": "REV. SUSP. COBRO P15",
    "TO596": "SUSPENSION COBRO PER", "TO597": "REV. SUSP. COBRO PER",
    "TO600": "REVISION DIRIGIDA DE LA SUSPENSIÓN MD", "TO801": "REVISION SUMINISTRO/MEDIDOR MD (PQR)",
    "TO802": "REV SUM C/MED POR RECLAMO MI/MS", "TO804": "INSPECCION MD (PQR)",
    "TO806": "INSTALACION DE MEDIDOR Y/O ACOMETIDA BT (Peticion)", "TO811": "DAÑO MEDIDOR Y/O ACOMETIDA",
    "TO812": "RECLAMACION DE DAÑOS POR SINIESTROS", "TO816": "CAMBIO DE MEDIDOR MD (PETICION)",
    "TO817": "TOMA DE RELECTURA MD (PQR)", "TO818": "REUBICACION DE MDDOR MD (PQR)",
    "TO821": "RECLAMACION POR TARIFA", "TO823": "FACTURACION INVERTIDA",
    "TO824": "INSTALACION DE MEDIDOR MD", "TO826": "INSTALACION DE MEDIDOR Y/O ACOMETIDA BT (Proyecto)",
    "TO827": "DIAGNOSTICO ENERGETICO", "TO833": "INSTALACION/CAMBIO DE MEDIDOR MD (PQR)",
    "TO836": "INSTALACION DE MEDIDOR Y/O ACOMETIDA BT (BMT)",
}
# =====================================================================

TXT = {
    "C01": "Cobra (SI) pero es CAMPAÑA con categoría estrato 1: nunca se cobra",
    "C02": "Cobra (SI) pero es CAMPAÑA sin irregularidad (AV341/AV342)",
    "C03": "Ninguna parte de la acción cobra (todo en NO) pero aplica cobro (CAMPAÑA, no estrato 1, con irregularidad)",
    "C04": "PQR: la mano de obra de la lista se cobra siempre y ninguna parte de la acción está en SI",
    "C05": "Mano de obra de la lista en NO aunque la orden cobra (otra parte de la acción sí está en SI): debe ir en SI",
    "R01": "Falta el material que exige la mano de obra",
    "R02": "El comentario (R) no dice que se hizo la adecuación",
    "A01": "SIN ACTA: no hay acta PDF de la orden para leer la categoría (TIPO CLIENTE); no se pudo validar el cobro",
    "A02": "No se encontró la categoría del NIC en CATEGORIAS (orden sin acta por inspección/revisión conforme, "
           "daño inexistente o conexión corregida); no se pudo validar el cobro",
    "A03": "'CON ACCESORIOS' pero no hay materiales en la orden",
    "A06": "Instalación completa sin material de acometida",
    "P01": "Pendiente por normalizar: cobra instalación de medidor sin medidor, y el comentario lo dice",
    "T01": "Material que NO se cobra está en SI (campaña: bolsa, medidor y sellos; PQR: bolsas y sellos)",
    "T02": "Material que se cobra está en NO (en PQR el medidor sí se cobra)",
    "T03": "Material cobrado en CAMPAÑA estrato 1",
    "T04": "Material cobrado en CAMPAÑA sin irregularidad (AV341/AV342)",
    "T06": "Material de una orden cuya categoría no se encontró (no se pudo validar)",
}


def norm(x):
    if x is None or (isinstance(x, float) and pd.isna(x)) or x is pd.NA:
        return ""
    s = unicodedata.normalize("NFKD", str(x))
    s = "".join(c for c in s if not unicodedata.combining(c))
    return re.sub(r"\s+", " ", s).strip().upper()


def clave(x):
    return re.sub(r"\.0+$", "", norm(x))


def es_si(v):
    return norm(v) in ("SI", "S", "1", "TRUE", "X")


def carpeta():
    return os.path.dirname(os.path.abspath(__file__))


def buscar(directorio, descripcion):
    """Devuelve el Excel/CSV más reciente de la carpeta indicada."""
    if not os.path.isdir(directorio):
        sys.exit(f"No existe la carpeta de {descripcion}: {directorio}")
    encontrados = [f for f in glob.glob(os.path.join(directorio, "*.xls*")) + glob.glob(os.path.join(directorio, "*.csv"))
                   if not os.path.basename(f).startswith("~")]
    if not encontrados:
        sys.exit(f"No hay ningún Excel o CSV de {descripcion} en: {directorio}\n"
                 f"Archivos que sí veo: {os.listdir(directorio)}")
    return max(encontrados, key=os.path.getmtime)


def leer_excel_cualquiera(ruta):
    """SIPREM a veces entrega un .xls que por dentro es una tabla HTML o texto: se mira el contenido, no el nombre."""
    with open(ruta, "rb") as f:
        ini = f.read(8)
    if ini.startswith(b"PK"):
        return pd.read_excel(ruta, header=None, skiprows=FILAS_A_SALTAR, dtype=object, engine="openpyxl")
    if ini.startswith(b"\xd0\xcf\x11\xe0"):
        return pd.read_excel(ruta, header=None, skiprows=FILAS_A_SALTAR, dtype=object, engine="xlrd")
    with open(ruta, "rb") as f:
        txt = f.read().decode("utf-8", "ignore") if True else ""
    if "<table" in txt.lower():
        from io import StringIO
        tablas = pd.read_html(StringIO(txt), header=None)
        df = max(tablas, key=len).astype(object)
        df.columns = range(df.shape[1])
        return df.iloc[FILAS_A_SALTAR:].reset_index(drop=True) if FILAS_A_SALTAR else df
    try:
        return pd.read_csv(ruta, header=None, skiprows=FILAS_A_SALTAR, dtype=object, sep=None, engine="python", encoding="latin-1")
    except Exception:
        sys.exit(f"ERROR: {os.path.basename(ruta)} no es Excel ni CSV. Empieza con: {txt[:200]!r}")


def cargar(ruta, ncols, nombres, col_orden):
    if ruta.lower().endswith(".csv"):
        df = None
        for enc in ("utf-8-sig", "latin-1"):
            try:
                df = pd.read_csv(ruta, header=None, skiprows=FILAS_A_SALTAR, dtype=object,
                                 sep=None, engine="python", encoding=enc)
                break
            except UnicodeDecodeError:
                continue
        if df is None:
            sys.exit(f"No pude leer el CSV: {os.path.basename(ruta)}")
    else:
        df = leer_excel_cualquiera(ruta)
    df = df.reindex(columns=range(ncols))
    # si la primera fila es encabezado (no tiene dígitos en la columna de orden) se descarta
    if len(df) and not re.search(r"\d", norm(df.iloc[0, col_orden])):
        df = df.iloc[1:]
    df = df.reset_index(drop=True)
    df.columns = nombres
    return df


def cargar_categorias():
    cands = []
    for d in dict.fromkeys([carpeta(), DIR_BASE]):
        cands += [f for f in glob.glob(os.path.join(d, "CATEGORIAS*.xls*")) if "~" not in os.path.basename(f)]
    if not cands:
        print(f"AVISO: no está CATEGORIAS.xlsx en {carpeta()}: las órdenes sin acta (inspección/revisión conforme, "
              "daño inexistente, conexión corregida) quedan sin categoría.")
        return {}
    hojas = pd.read_excel(cands[0], header=None, dtype=object, sheet_name=None)
    for nombre, df in hojas.items():
        df = df.dropna(how="all").dropna(axis=1, how="all")
        if df.shape[1] >= 2:
            if not re.search(r"\d", clave(df.iloc[0, 0])):
                df = df.iloc[1:]
            print(f"CATEGORIAS leído de la hoja '{nombre}' ({len(df)} filas)")
            return {clave(a): norm(b) for a, b in zip(df.iloc[:, 0], df.iloc[:, 1]) if clave(a)}
    print("AVISO: CATEGORIAS no tiene 2 columnas con datos (NIC en A, categoría en B)")
    return {}


def es_estrato1(cat):
    c = norm(cat)
    return bool(re.search(r"ESTRATO\s*1(?!\d)|\bE\.\s*1\b", c))


def agregar_liberadas(out_ac):
    """Órdenes LIBERADAS: estaban en el resultado anterior (con fecha dentro de las fechas del reporte nuevo)
    y ya no salen en el reporte nuevo de SIPREM. Se agregan al final de Acciones (fila en azul) y se borra su
    acta de ORDENES, para que cuando vuelvan a salir se baje y se valide otra vez desde cero."""
    previos = [f for f in glob.glob(os.path.join(DIR_RESULTADO, "resultado*.xlsx"))
               if not os.path.basename(f).startswith("~")]
    if not previos or "Fecha" not in out_ac.columns:
        return out_ac
    previo = max(previos, key=os.path.getmtime)
    try:
        ant = pd.read_excel(previo, sheet_name="Acciones", dtype=str).fillna("")
    except Exception:
        return out_ac
    if "Fecha" not in ant.columns or "Orden" not in ant.columns:
        return out_ac
    nuevas = set(out_ac["Orden"].astype(str))
    fechas = set(out_ac["Fecha"].astype(str))
    lib = ant[(~ant["Orden"].isin(nuevas)) & (ant["Fecha"].isin(fechas))].drop_duplicates("Orden")
    if not len(lib):
        return out_ac
    lib = lib.reindex(columns=out_ac.columns).fillna("")
    lib["Resultado"] = "LIBERADA"
    if "Estado orden" in lib.columns:
        lib["Estado orden"] = "LIBERADA (ya no sale en SIPREM)"
    if "Cobro mal" in lib.columns:
        lib["Cobro mal"] = ""
    if "Detalle" in lib.columns:
        lib["Detalle"] = "ORDEN LIBERADA: estaba en el reporte anterior y ya no sale en el reporte nuevo de SIPREM. " \
                         "Cuando vuelva a salir se baja su acta y se valida otra vez."
    for o in lib["Orden"]:
        for ruta in (os.path.join(DIR_ORDENES, f"{o}.pdf"),):
            try:
                if os.path.exists(ruta):
                    os.remove(ruta)
            except OSError:
                pass
        _ACTA_CACHE.pop(str(o), None)
    print(f"Órdenes LIBERADAS (estaban en {os.path.basename(previo)} y ya no salen): {len(lib)} — "
          + ", ".join(list(lib["Orden"])[:15]) + (" ..." if len(lib) > 15 else ""))
    return pd.concat([out_ac, lib], ignore_index=True)


_LIB_REG = {"reg": None}
LIB_COLS = ["Orden", "NIC", "Técnico", "Fecha visita", "Veces liberada", "Estado", "Liberada el", "Digitada el",
            "Digitada por (técnico)", "Fecha nueva en SIPREM"]


def _lib_leer():
    """El seguimiento de liberadas vive en la hoja "Liberadas" del acumulado (si no, en el archivo viejo aparte)."""
    for ruta, hoja in ((os.path.join(DIR_RESULTADO, "acumulado_resultados.xlsx"), "Liberadas"),
                       (os.path.join(DIR_RESULTADO, "liberadas_seguimiento.xlsx"), 0)):
        if os.path.exists(ruta):
            try:
                return pd.read_excel(ruta, sheet_name=hoja, dtype=str).fillna("").reindex(columns=LIB_COLS).fillna("")
            except Exception:
                pass
    return pd.DataFrame(columns=LIB_COLS)


def _lib_guardar(reg):
    """Guarda el seguimiento en la hoja "Liberadas" del acumulado (sin tocar la hoja Acciones)."""
    from openpyxl import load_workbook
    acu = os.path.join(DIR_RESULTADO, "acumulado_resultados.xlsx")
    try:
        if not os.path.exists(acu):
            reg.to_excel(os.path.join(DIR_RESULTADO, "liberadas_seguimiento.xlsx"), index=False)
            return
        wb = load_workbook(acu)
        if "Liberadas" in wb.sheetnames:
            del wb["Liberadas"]
        ws = wb.create_sheet("Liberadas")
        ws.append(LIB_COLS)
        for fila in reg[LIB_COLS].astype(str).values.tolist():
            ws.append(fila)
        for i, c in enumerate(LIB_COLS, start=1):
            ws.cell(row=1, column=i).font = Font(bold=True)
            ws.column_dimensions[get_column_letter(i)].width = 22
            if c == "Estado":
                for r in range(2, ws.max_row + 1):
                    v = ws.cell(row=r, column=i)
                    v.font = Font(bold=True, color="1D7A46" if v.value == "DIGITADA" else "C0392B")
            if c == "Digitada por (técnico)":            # verde = la volvió a digitar el mismo técnico; naranja = otro
                ct = LIB_COLS.index("Técnico") + 1
                for r in range(2, ws.max_row + 1):
                    v = ws.cell(row=r, column=i)
                    if v.value:
                        a_ = set(re.sub(r"[^A-Z ]", "", norm(ws.cell(row=r, column=ct).value)).split())
                        b_ = set(re.sub(r"[^A-Z ]", "", norm(v.value)).split())
                        if a_:
                            mismo = bool(b_) and len(a_ & b_) >= min(2, len(a_), len(b_))
                            v.font = Font(bold=True, color="1D7A46" if mismo else "D97706")
        tmp = acu + ".tmp.xlsx"
        wb.save(tmp)
        os.replace(tmp, acu)
        viejo = os.path.join(DIR_RESULTADO, "liberadas_seguimiento.xlsx")
        if os.path.exists(viejo):
            os.remove(viejo)
    except PermissionError:
        print("AVISO: el acumulado está abierto en Excel; el seguimiento de liberadas se guarda en la próxima corrida.")
    except Exception as e:
        print(f"AVISO: no pude guardar el seguimiento de liberadas ({str(e)[:80]}).")


def seguimiento_liberadas(out_ac):
    """Lleva RESULTADO/liberadas_seguimiento.xlsx: cada orden liberada, cuántas veces la han liberado y si ya la
    volvieron a digitar (vuelve a salir en el reporte de SIPREM). Solo se buscan las que siguen SIN digitar;
    si una ya digitada vuelve a quedar liberada, se le suma una vez más."""
    reg = _lib_leer()
    hoy = datetime.datetime.now().strftime("%d/%m/%Y %H:%M")
    res = out_ac.get("Resultado", pd.Series([""] * len(out_ac))).astype(str)
    presentes = set(out_ac.loc[res != "LIBERADA", "Orden"].astype(str))
    lib = out_ac[res == "LIBERADA"]
    # la primera vez se arranca con todas las LIBERADAS que ya están en el acumulado
    acu = os.path.join(DIR_RESULTADO, "acumulado_resultados.xlsx")
    if not len(reg) and os.path.exists(acu):
        try:
            a_ = pd.read_excel(acu, sheet_name="Acciones", dtype=str).fillna("")
            a_ = a_[a_.get("Resultado", "") == "LIBERADA"].drop_duplicates("Orden", keep="last")
            lib = pd.concat([a_.reindex(columns=lib.columns).fillna(""), lib], ignore_index=True).drop_duplicates("Orden", keep="last")
        except Exception:
            pass
    # y también las que la página marcó como liberadas (vof_pagina_datos.json de VOF CAMP)
    try:
        import json as _json
        dat = _json.load(open(os.path.join(DIR_BASE, "vof_pagina_datos.json"), encoding="utf-8"))
        ya = set(reg["Orden"].astype(str)) | set(lib["Orden"].astype(str))
        extra = []
        for k_, v_ in dat.items():
            if not k_.startswith("vchk/") or not isinstance(v_, dict):
                continue
            l_ = v_.get("lib") or (v_.get("libs") or [None])[-1]
            o_ = k_[5:]
            if l_ and o_ not in ya:
                t_ = datetime.datetime.fromtimestamp((l_.get("t") or 0) / 1000).strftime("%d/%m/%Y %H:%M") if l_.get("t") else ""
                reg.loc[len(reg)] = [o_, str(l_.get("nic", "")), "", str(l_.get("fecha", "")),
                                     str(max(1, len(v_.get("libs") or []))), "NO DIGITADA", t_, "", "", ""]
    except Exception:
        pass
    nuevos = out_ac[res != "LIBERADA"].drop_duplicates("Orden", keep="last").set_index(out_ac[res != "LIBERADA"].drop_duplicates("Orden", keep="last")["Orden"].astype(str))
    idx = {o: i for i, o in enumerate(reg["Orden"].astype(str))}
    nuevas = otra_vez = digitadas = 0
    for _, r in lib.iterrows():
        o = str(r["Orden"])
        if o in idx:
            i = idx[o]
            if reg.at[i, "Estado"] == "DIGITADA":           # ya la habían digitado y la liberaron otra vez
                reg.at[i, "Veces liberada"] = str(int(float(reg.at[i, "Veces liberada"] or 1)) + 1)
                reg.at[i, "Estado"], reg.at[i, "Liberada el"], reg.at[i, "Digitada el"] = "NO DIGITADA", hoy, ""
                reg.at[i, "Digitada por (técnico)"], reg.at[i, "Fecha nueva en SIPREM"] = "", ""
                otra_vez += 1
        else:
            reg.loc[len(reg)] = [o, str(r.get("NIC", "")), str(r.get("Técnico", "")), str(r.get("Fecha", "")),
                                 "1", "NO DIGITADA", hoy, "", "", ""]
            idx[o] = len(reg) - 1
            nuevas += 1
    for i in reg.index:                                     # solo se buscan las que no están digitadas
        if reg.at[i, "Estado"] != "DIGITADA" and str(reg.at[i, "Orden"]) in presentes:
            reg.at[i, "Estado"], reg.at[i, "Digitada el"] = "DIGITADA", hoy
            n_ = nuevos.loc[str(reg.at[i, "Orden"])]
            reg.at[i, "Digitada por (técnico)"] = str(n_.get("Técnico", ""))
            reg.at[i, "Fecha nueva en SIPREM"] = (str(n_.get("Fecha", "")) + " " + str(n_.get("Hora", ""))).strip()
            digitadas += 1
    _LIB_REG["reg"] = reg
    print(f"Seguimiento de liberadas: {len(reg)} en total, {nuevas} nuevas, {otra_vez} liberadas otra vez, "
          f"{digitadas} ya digitadas en esta corrida, {(reg['Estado'] != 'DIGITADA').sum()} sin digitar.")


def tiene_mo_cobro(descripciones):
    """True si la orden lleva alguna mano de obra de la lista de cobro (COBRABLES): solo esas llevan acta."""
    return bool({norm(d) for d in descripciones} & {norm(x) for x in COBRABLES})


def lleva_mo_sin_acta(descripciones):
    """True si la orden lleva alguna mano de obra de NO_DESCARGAR_ACTA (esas no llevan acta ni validación)."""
    return bool({norm(d) for d in descripciones} & {norm(x) for x in NO_DESCARGAR_ACTA})


def sin_cobro_por_tipo(tipo_txt, orden, cat, irreg_mo):
    """TO280 / TO826 / TO836 no se cobran... salvo estrato 4 o más (o comercial/industrial/oficial)
    con irregularidad (AV341/AV342 o irregularidad reportada en el acta): esa sí se cobra normal."""
    if not any(t in norm(tipo_txt) for t in TO_SIN_COBRO):
        return False
    c = norm(cat or "")
    m = re.search(r"ESTRATO\s*(\d)|\bE\.?\s*(\d)\b", c)
    alto = bool(re.search(r"COMERCIAL|INDUSTRIAL|OFICIAL", c)) or bool(m and int(m.group(1) or m.group(2)) >= 4)
    irreg = irreg_mo
    if not irreg:
        try:
            d = leer_acta(orden) or {}
            irreg = d.get("IRREGULARIDAD", "") not in ("", "SIN ANOMALÍA") or bool(d.get("anomalias"))
        except Exception:
            pass
    return not (alto and irreg)


def categoria_del_acta(orden):
    """Categoría/estrato de la orden según su acta (TIPO CLIENTE), o None si no hay acta."""
    d = leer_acta(orden)
    if d is None:
        return None
    return d.get("TIPO CLIENTE") or None


def tipo_material(desc):
    d = norm(desc)
    if "BOLSA" in d:
        return "bolsa"
    if "SELLO" in d:
        return "sello_transp" if "TRANSPARENTE" in d else "sello"
    if d.startswith("MEDIDOR") or "MEDIDOR" in d.split(" ")[0:1] or "INTEGRAL" in d or d.startswith("ELECTRONICO") \
            or re.search(r"\bT[1-4]\b|CICLON", d):
        return "medidor"
    if d.startswith("CAJA"):
        return "caja"
    if "ACOMETIDA" in d or "CONCENTRICO" in d or re.search(r"\bCABLE\b|ALAMBRE|\b\d\s?X\s?\d+(\s?\+\s?\d+)?\b", d):
        return "acometida"
    if re.search(r"ANCLAJE|HEBILLA|CINTA|OJO DE ALUMINIO|PERCHA|GRAPA|CONECTOR", d):
        return "accesorio_acometida"
    return "otro"


def requisitos(desc):
    """Devuelve (materiales que exige 'INST.', partes que exige 'ADECUACION')."""
    d = norm(desc)
    mats, adec = set(), set()
    # Variación de voltaje = arreglar un daño: no exige material ni comentario de adecuación
    if "VARIACION" in d and "VOLTAJE" in d:
        return mats, adec
    if "COMPLETA SUMINISTRO" in d:
        mats |= {"medidor", "caja"}
    inst, _, resto = d.partition(" Y ADECUACION")
    if d.startswith("INST."):
        if "ACOMETIDA" in inst or "ACTDA" in inst:
            mats.add("acometida")
        if "CAJA" in inst:
            mats.add("caja")
        if "MEDIDOR" in inst:
            mats.add("medidor")
        resto_adec = d[len(inst):]
    else:
        resto_adec = d if d.startswith("ADECUACION") else ""
    if resto_adec:
        if "ACOMETIDA" in resto_adec:
            adec.add("acometida")
        if "CAJA" in resto_adec:
            adec.add("caja")
    return mats, adec


def comentario_adecuo(coment, parte):
    """True si el comentario dice que se adecuó la parte (caja/acometida): la palabra aparece
    hasta 60 caracteres después de 'adecu...'. 'no se adecua' no cuenta."""
    t = norm(coment).lower()
    raiz = "caj" if parte == "caja" else "acom"
    for m in re.finditer(r"adecu", t):
        previo = t[max(0, m.start() - 12):m.start()]
        if re.search(r"\bno\s*(se\s*)?$", previo):
            continue
        if raiz in t[m.end():m.end() + 60]:
            return True
    return False


def extraer_hora(obs):
    m = re.search(r"FECHA:\s*\d{1,2}/\d{1,2}/\d{2,4}\s+(\d{1,2}:\d{2}(?::\d{2})?)", str(obs))
    return m.group(1) if m else ""


def extraer_campo(obs, campo):
    """Valor de 'CT:' o 'MT:' dentro de la observación."""
    m = re.search(r"\b" + campo + r":\s*([^\s,]*)", str(obs))
    v = m.group(1) if m else ""
    return "" if v.endswith(":") else v


def desc_tipo_orden(codigo):
    c = norm(codigo)
    if c.isdigit():
        c = "TO" + c
    return TIPO_ORDEN.get(c, "(sin descripción)")


def primero(serie):
    for v in serie:
        if isinstance(v, str) and v.strip():
            return v.strip()
    return ""


def unicos(serie):
    res = []
    for v in serie:
        if isinstance(v, str) and v.strip() and v.strip() not in res:
            res.append(v.strip())
    return ", ".join(res)


def unir(lineas):
    vistos, res = set(), []
    for c in lineas:
        if c not in vistos:
            vistos.add(c)
            res.append(c)
    return "\n".join(res)


def linea(codigo, extra=""):
    return f"{codigo} {TXT[codigo]}{extra}"


def ejecutar_con_animacion(funcion):
    """Corre 'funcion' con la animación en otro proceso; lo que imprima se muestra al final."""
    try:
        usar = ANIMACION and sys.stdout.isatty() and habilitar_ansi()
    except Exception:
        usar = False
    hijo = None
    if usar:
        try:
            flags = 0x00008000 if os.name == "nt" else 0       # prioridad un poco mayor en Windows
            hijo = subprocess.Popen([sys.executable, os.path.abspath(__file__), "--animacion"],
                                    stdin=subprocess.PIPE, creationflags=flags)
        except Exception:
            hijo = None
    if hijo is None:
        return funcion()

    def avisar(texto):
        try:
            hijo.stdin.write(texto.encode())
            hijo.stdin.flush()
        except Exception:
            pass

    def esperar(segundos):
        try:
            hijo.wait(timeout=segundos)
        except Exception:
            hijo.kill()

    salida, errores = io.StringIO(), io.StringIO()
    try:
        with contextlib.redirect_stdout(salida), contextlib.redirect_stderr(errores):
            funcion()
    except BaseException:
        avisar("ABORT\n")
        esperar(3)
        sys.stdout.write(salida.getvalue())
        sys.stderr.write(errores.getvalue())
        raise
    else:
        avisar(f"FIN {SEGUNDOS_EXTRA}\n")
        esperar(SEGUNDOS_EXTRA + 5)
        sys.stdout.write(salida.getvalue())
        sys.stderr.write(errores.getvalue())
        sys.stdout.flush()


def main():
    f_mo = buscar(DIR_MANO_OBRA, "mano de obra")
    f_ma = buscar(DIR_MATERIALES, "materiales instalados")
    print(f"Mano de obra:  {os.path.basename(f_mo)}")
    print(f"Materiales:    {os.path.basename(f_ma)}")
    mo = cargar(f_mo, MO_NCOLS, MO_NOMBRES, MO_ORDEN)
    ma = cargar(f_ma, MA_NCOLS, MA_NOMBRES, MA_ORDEN)

    cobrables = {norm(c) for c in COBRABLES}

    # ---------------- Mano de obra: claves ----------------
    mo["_orden"] = mo["Orden"].map(clave)
    mo["_nic"] = mo["NIC"].map(clave)
    mo = mo[(mo["_orden"] != "") | (mo["_nic"] != "")].reset_index(drop=True)
    mo["_g"] = mo["_orden"] + "|" + mo["_nic"]
    mo["_proc"] = mo["Tipo Proceso"].map(lambda v: "PQR" if "PQR" in norm(v) else "CAMPANA")
    mo["_desc"] = mo["Descripción"].map(norm)
    mo["_av"] = mo["AV"].map(norm)
    mo["_real"] = mo["Cobrable"].map(es_si)
    mo["_enlista"] = mo["_desc"].isin(cobrables)
    # Órdenes con inspección/revisión conforme, daño inexistente o conexión corregida: sin acta, categoría de CATEGORIAS
    excluidas = {o for o, d in mo.groupby("_orden")["_desc"] if lleva_mo_sin_acta(d)}
    # Solo las órdenes con alguna mano de obra de cobro llevan acta (las demás no se descargan)
    con_cobro = {o for o, d in mo.groupby("_orden")["_desc"] if any(x in cobrables for x in d)}
    cambiadas = ordenes_cambiadas(mo)
    revisar_actas_viejas(mo, [o for o in mo["_orden"].unique() if o and o not in excluidas and o in con_cobro])
    # El estrato SIEMPRE sale del acta en PDF (TIPO CLIENTE); ya no se usa el archivo CATEGORIAS
    cat_orden = {}
    for o in mo["_orden"].unique():
        if o:
            cat_orden[o] = categoria_del_acta(o)
    sin_acta = sum(cat_orden[o] is None for o in cat_orden if o not in excluidas and o in con_cobro)
    print(f"Categorías: {len(cat_orden) - len(excluidas) - sin_acta} del acta (TIPO CLIENTE), "
          f"{sin_acta} sin acta (quedan en REVISAR), {len(excluidas)} sin cobro que no se validan "
          f"({' / '.join(NO_DESCARGAR_ACTA)})")
    mo["_cat"] = mo["_orden"].map(cat_orden)  # None si no se encontró
    mo["_sinacta"] = mo["_orden"].map(lambda o: o not in excluidas and o in con_cobro and cat_orden.get(o) is None)
    mo["_excluida"] = mo["_orden"].isin(excluidas)
    mo["_irreg"] = mo.groupby("_g")["_av"].transform(lambda s: any(a in AV_IRREGULARIDAD for a in s))

    ma["_orden"] = ma["Orden"].map(clave)
    ma["_nic"] = ma["Nic"].map(clave)
    ma = ma[(ma["_orden"] != "") | (ma["_nic"] != "")].reset_index(drop=True)
    ma["_g"] = ma["_orden"] + "|" + ma["_nic"]
    ma["_tipo"] = ma["Descripción"].map(tipo_material)
    ma["_real"] = ma["Cobrable"].map(es_si)

    ordenes_con_material = set(ma["_orden"])
    tipos_por_orden = ma.groupby("_orden")["_tipo"].apply(set).to_dict()

    # ---------------- Información por acción (orden + NIC) ----------------
    acc = {}
    for g, sub in mo.groupby("_g", sort=False):
        proc = "PQR" if (sub["_proc"] == "PQR").any() else "CAMPANA"
        cat = sub["_cat"].dropna().iloc[0] if sub["_cat"].notna().any() else None
        irreg = bool(sub["_irreg"].iloc[0])
        if proc == "PQR":
            cobro = "SI"
        elif cat is None:
            cobro = "?"
        elif es_estrato1(cat) or not irreg:
            cobro = "NO"
        else:
            cobro = "SI"
        if sin_cobro_por_tipo(" ".join(map(str, sub.get("Tipo Orden", []))), g.split("|")[0], cat, irreg):
            cobro = "NO"                       # TO280/TO826/TO836: no se cobra (salvo estrato 4+ con irregularidad)
        elif any(t in norm(" ".join(map(str, sub.get("Tipo Orden", [])))) for t in TO_SIN_COBRO):
            cobro = "SI"                       # TO280/TO826/TO836 estrato 4+ con irregularidad: se cobra
        lista = sub[sub["_enlista"]]
        acc[g] = {"proc": proc, "cat": cat, "irreg": irreg, "cobro": cobro,
                  "alguna_si": bool(lista["_real"].any()), "n_lista": len(lista)}

    # ---------------- Mano de obra: fila por fila ----------------
    esperado, resultado, incump, alertas, mal_mo = [], [], [], [], []
    for _, r in mo.iterrows():
        a = acc[r["_g"]]
        inc, ale, mal = [], [], None
        sufijo = "" if r["_enlista"] else " (actividad fuera de la lista)"
        if r["_enlista"]:
            if a["cobro"] == "?":
                esp = "?"
                ale.append(linea("A02" if r["_excluida"] else "A01"))
            elif a["cobro"] == "NO":
                esp = "NO"
                if r["_real"]:
                    inc.append(linea("C01" if es_estrato1(a["cat"]) else "C02"))
                    mal = "cobrado y no debía"
            else:
                esp = "SI"
                if not r["_real"]:                 # la orden cobra: TODA mano de obra de la lista va en SI
                    if not a["alguna_si"]:
                        inc.append(linea("C04" if a["proc"] == "PQR" else "C03"))
                    else:
                        inc.append(linea("C05"))
                    mal = "debía cobrarse y no se cobró"
            # coherencia con materiales
            mats, adec = requisitos(r["_desc"])
            # TO154: la mano de obra de instalación se escoge porque el tipo de orden no trae otra;
            # no se exige material (pedido de Yair)
            if "TO154" in norm(r.get("Tipo Orden", "")):
                mats = set()
            pend_norm = bool(re.search(r"pendiente\w*\s+(por|de|para|a)\s+(normaliz|instal|cambi)|queda\w*\s+(pendiente|por normaliz)|"
                                       r"por\s+normalizar|sin\s+normalizar|se\s+normaliza\w*\s+(despu|luego|en otra)|falta\s+(normaliz|instalar)",
                                       _n(r.get("Observación", "")), re.I))
            for m in sorted(mats):
                if m == "medidor" and pend_norm and m not in tipos_por_orden.get(r["_orden"], set()):
                    ale.append(f"P01 Pendiente por normalizar (cobra instalación de medidor sin medidor instalado; el comentario lo dice)")
                    continue
                if m not in tipos_por_orden.get(r["_orden"], set()):
                    extra = f" (orden {r['_orden']})"
                    if r["_orden"] not in ordenes_con_material:
                        extra += " — la orden no aparece en el archivo de materiales"
                    inc.append(f"R01 Falta {m.upper()} en materiales instalados{extra}")
            # (R02 y la regla de normalización sin archivo de materiales se quitaron por pedido de Yair)
            if "TO154" in norm(r.get("Tipo Orden", "")):
                pass
            elif "CON ACCESORIOS" in r["_desc"] and \
                    tipos_por_orden.get(r["_orden"], set()) <= {"sello", "sello_transp", "bolsa"}:
                ale.append(linea("A03"))
            if "COMPLETA SUMINISTRO" in r["_desc"] \
                    and not ({"acometida", "accesorio_acometida"} & tipos_por_orden.get(r["_orden"], set())):
                inc.append(f"R01 Falta ACOMETIDA o accesorios de acometida en materiales instalados (orden {r['_orden']})")
        else:
            esp = "—"
            if a["cobro"] == "NO" and r["_real"]:
                inc.append(linea("C01" if es_estrato1(a["cat"]) else "C02", sufijo))
                mal = "cobrado y no debía"
        if r["_sinacta"] and linea("A01") not in ale:
            ale.append(linea("A01"))
        if inc:
            res = "NO CUMPLE"
        elif ale or esp == "?":
            res = "REVISAR"
        elif r["_enlista"]:
            res = "CUMPLE"
        else:
            res = "NO APLICA"
        esperado.append(esp)
        resultado.append(res)
        incump.append("\n".join(sorted(inc)) or None)
        alertas.append("\n".join(sorted(ale)) or None)
        mal_mo.append(f"{r['Descripción']} [{mal}]" if mal else None)

    out_mo = mo[MO_NOMBRES].copy()
    out_mo["Categoría"] = [c if c else ("(no está en CATEGORIAS)" if x else "SIN ACTA")
                           for c, x in zip(mo["_cat"], mo["_excluida"])]
    out_mo["Irregularidad AV341/AV342"] = mo["_irreg"].map({True: "SI", False: "NO"})
    out_mo["En lista de cobrables"] = mo["_enlista"].map({True: "SI", False: "NO"})
    out_mo["Cobro esperado"] = esperado
    out_mo["Resultado"] = resultado
    out_mo["Incumplimientos"] = incump
    out_mo["Alertas"] = alertas
    mo["_res"] = resultado
    mo["_inc"] = incump
    mo["_ale"] = alertas
    mo["_mal"] = mal_mo
    # Cambios de cobro a aplicar en SIPREM (Ventana de Auditorías): uno por orden + código AV
    CAMBIOS_COBRO[:] = []
    vistos_cambio = set()
    fuera_ventana = {norm(x) for x in NO_ENTRAN_VENTANA}
    saltadas = 0
    for orden_c, av_c, desc_c, mal_c in zip(mo["_orden"], mo["_av"], mo["Descripción"], mal_mo):
        if not mal_c or not re.fullmatch(r"AV\d+", av_c or "") or not str(orden_c).isdigit():
            continue
        if norm(desc_c) in fuera_ventana:         # SIPREM no deja cambiar estas manos de obra
            saltadas += 1
            continue
        nuevo = "NO" if "cobrado y no debía" in mal_c else "SI"
        if (orden_c, av_c) not in vistos_cambio:
            vistos_cambio.add((orden_c, av_c))
            CAMBIOS_COBRO.append({"orden": orden_c, "av": av_c, "desc": str(desc_c), "a": nuevo})
    print(f"Cobros por corregir en SIPREM: {len(CAMBIOS_COBRO)} manos de obra "
          f"en {len({c['orden'] for c in CAMBIOS_COBRO})} órdenes "
          f"({saltadas} manos de obra mal cobradas no se intentan porque SIPREM no deja cambiarlas: "
          f"{' / '.join(NO_ENTRAN_VENTANA)})")

    # ---------------- Materiales: fila por fila ----------------
    m_proc, m_cat, m_esp, m_res, m_det = [], [], [], [], []
    for _, r in ma.iterrows():
        a = acc.get(r["_g"])
        if a is None:  # orden que no está en mano de obra
            proc = "PQR" if "PQR" in norm(r["Tipo Proceso"]) else "CAMPANA"
            cat = categoria_del_acta(r["_orden"])
            ya = {"proc": proc, "cat": cat, "irreg": False, "cobro": "SI" if proc == "PQR" else "?"}
            if sin_cobro_por_tipo(r.get("Tipo Orden", ""), r["_orden"], cat, False):
                ya["cobro"] = "NO"
            a = ya
        proc, cat = a["proc"], a["cat"]
        t = r["_tipo"]
        det = None
        if a["cobro"] == "?":
            esp, res, det = "?", "REVISAR", linea("T06")
        elif a["cobro"] == "NO":
            esp = "NO"
            if r["_real"]:
                res, det = "NO CUMPLE", linea("T03" if es_estrato1(cat) else "T04")
            else:
                res = "CUMPLE"
        else:
            no_cobra = t in ("bolsa", "sello", "sello_transp") or (proc == "CAMPANA" and t == "medidor")
            esp = "NO" if no_cobra else "SI"
            if r["_real"] == (esp == "SI"):
                res = "CUMPLE"
            else:
                res = "NO CUMPLE"
                det = linea("T01" if esp == "NO" else "T02")
        m_proc.append(proc)
        m_cat.append(cat or "SIN ACTA")
        m_esp.append(esp)
        m_res.append(res)
        m_det.append(det)
    out_ma = ma[MA_NOMBRES].copy()
    out_ma["Proceso (mano de obra)"] = m_proc
    out_ma["Categoría"] = m_cat
    out_ma["Tipo de material"] = ma["_tipo"]
    out_ma["Cobro esperado"] = m_esp
    out_ma["Resultado"] = m_res
    out_ma["Detalle"] = m_det
    ma["_res"] = m_res
    ma["_det"] = m_det
    ma["_mal"] = [
        (f"{d} [cobrado y no debía]" if isinstance(x, str) and x[:3] in ("T01", "T03", "T04")
         else f"{d} [debía cobrarse y no se cobró]" if isinstance(x, str) and x[:3] == "T02"
         else None)
        for d, x in zip(ma["Descripción"], m_det)
    ]

    # ---------------- Acciones ----------------
    filas = []
    for g, sub in mo.groupby("_g", sort=False):
        a = acc[g]
        orden, nic = g.split("|")
        sm = ma[ma["_g"] == g]
        lineas = [x for v in list(sub["_inc"]) + list(sub["_ale"]) + list(sm["_det"]) if isinstance(v, str) for x in v.split("\n")]
        resultados = list(sub["_res"]) + list(sm["_res"])
        if "NO CUMPLE" in resultados:
            res = "NO CUMPLE"
        elif "REVISAR" in resultados:
            res = "REVISAR"
        else:
            res = "CUMPLE"
        obs = primero(sub["Observación"])
        mal_m = "\n".join(dict.fromkeys(v for v in sub["_mal"] if isinstance(v, str)))
        mal_a = "\n".join(dict.fromkeys(v for v in sm["_mal"] if isinstance(v, str)))
        tipo = unicos(sub["Tipo Orden"])
        mf = re.search(r"FECHA:\s*(\d{1,2}/\d{1,2}/\d{4})", str(obs))
        fecha = mf.group(1) if mf else str(primero(sub["Fecha"]) or "")[:10]
        filas.append({
            "Fecha": fecha,
            "Hora": extraer_hora(obs),
            "Orden": orden,
            "Estado orden": "CAMBIÓ (liberada y vuelta a hacer)" if orden in cambiadas else "",
            "NIC": nic,
            "Técnico": unicos(sub["Técnico"]),
            "Proceso": a["proc"],
            "Categoría": a["cat"] or ("(no está en CATEGORIAS)" if g.split("|")[0] in excluidas else "SIN ACTA"),
            "Irregularidad AV341/AV342": "SI" if a["irreg"] else "NO",
            "Cobro aplica": a["cobro"],
            "MT": extraer_campo(obs, "MT"),
            "CT": extraer_campo(obs, "CT"),
            "Tipo Orden": tipo,
            "Descripción tipo orden": " | ".join(desc_tipo_orden(t.strip()) for t in tipo.split(",") if t.strip()),
            "Observación": obs,
            "Filas de mano de obra": len(sub),
            "Mano de obra": " | ".join(sub["Descripción"].astype(str)),
            "Materiales": len(sm),
            "Resultado": res,
            "Cobro mal": "COBRO MAL" if (mal_m or mal_a) else "",
            "Mano de obra cobrada mal": mal_m or None,
            "Materiales cobrados mal": mal_a or None,
            "Detalle": unir(lineas) or None,
        })
    out_ac = pd.DataFrame(filas)
    out_ac = agregar_liberadas(out_ac)
    seguimiento_liberadas(out_ac)
    # ---------------- Resumen ----------------
    def cuenta(serie, v):
        return int((serie == v).sum())

    resumen = [("Concepto", "Cantidad"),
               ("Acciones (Orden + NIC)", len(out_ac)),
               ("  CUMPLE", cuenta(out_ac["Resultado"], "CUMPLE")),
               ("  REVISAR", cuenta(out_ac["Resultado"], "REVISAR")),
               ("  NO CUMPLE", cuenta(out_ac["Resultado"], "NO CUMPLE")),
               ("  LIBERADA (estaba en el reporte anterior y ya no sale)", cuenta(out_ac["Resultado"], "LIBERADA")),
               ("  Acciones con COBRO MAL", cuenta(out_ac["Cobro mal"], "COBRO MAL")),
               (None, None),
               ("Filas de mano de obra", len(out_mo)),
               ("  NO CUMPLE", cuenta(out_mo["Resultado"], "NO CUMPLE")),
               ("  REVISAR", cuenta(out_mo["Resultado"], "REVISAR")),
               ("Filas de materiales", len(out_ma)),
               ("  NO CUMPLE", cuenta(out_ma["Resultado"], "NO CUMPLE")),
               ("  REVISAR", cuenta(out_ma["Resultado"], "REVISAR")),
               (None, None),
               ("Por criterio", None)]
    todo = pd.concat([out_mo["Incumplimientos"], out_mo["Alertas"], out_ma["Detalle"]]).dropna()
    conteo = {}
    for v in todo:
        for ln in v.split("\n"):
            conteo[ln[:3]] = conteo.get(ln[:3], 0) + 1
    orden_cod = ["C01", "C02", "C03", "C04", "C05", "R01", "R02", "P01", "A01", "A02", "A03", "A06",
                 "T01", "T02", "T03", "T04", "T06"]
    for cod in [c for c in orden_cod if c in conteo]:
        resumen.append((f"{cod}  {TXT[cod]}", conteo[cod]))
    out_re = pd.DataFrame(resumen[1:], columns=resumen[0])

    criterios = [
        "Se eliminan las primeras 4 filas de mano de obra y de materiales.",
        "Filas con la misma Orden + NIC se tratan como UNA acción (hoja Acciones).",
        "Solo se valida el cobro (columna K) de la mano de obra de la lista de cobrables; las demás no se exigen.",
        "CAMPAÑA: cobra si la categoría (TIPO CLIENTE del acta) NO es estrato 1 y la acción tiene AV341 o AV342 en la columna J. Estrato 1 nunca cobra.",
        "Estrato 1 incluye 'ESTRATO 1' y 'RESIDENCIAL E.1 SUBNORMAL'. Todo lo demás (estratos 2 a 8, comercial, industrial, oficial, otros) no es estrato 1.",
        "PQR: la mano de obra de la lista se cobra siempre (SI).",
        "Cuando la orden cobra, TODA mano de obra de la lista debe estar en SI: cada una que esté en NO se marca como mal cobrada (C03/C04 si ninguna cobra, C05 si otra sí cobra). El 'no debe cobrar' (estrato 1, sin irregularidad) también se revisa fila por fila.",
        "Materiales en CAMPAÑA con cobro: se cobra todo menos bolsa de seguridad/custodia, medidor (incluye 'electrónico integral') y sellos.",
        "CAMPAÑA sin cobro (estrato 1, o cualquier estrato sin irregularidad): no se cobra NADA, ni mano de obra (esté o no en la lista) ni materiales.",
        "Materiales en PQR: se cobra todo, INCLUIDO el medidor; no se cobran las bolsas de custodia ni los sellos.",
        "'INST. X' exige el material X en materiales instalados (medidor, caja o acometida). 'INST. COMPLETA SUMINISTRO' exige medidor y caja.",
        "'ADECUACION X' exige que el comentario (columna R) diga que se adecuó X; 'no se adecua' no cuenta.",
        "'ADECUACION ACOMETIDA VARIACION VOLTAJE' es arreglar un daño: no se le exige material instalado ni que el comentario diga que se adecuó la acometida. El cobro sí se valida igual.",
        "Orden sin acta PDF en ORDENES: la categoría queda 'SIN ACTA' y la orden en REVISAR (no se inventa el cobro).",
        "Hoja Acciones: Hora, MT y CT salen del campo Observación (FECHA: ... hh:mm:ss, CT: ..., MT: ...); Tipo Orden va con su significado.",
        "Cobro mal = se cobró algo que no debía [cobrado y no debía] o no se cobró algo que debía [debía cobrarse y no se cobró]; se lista por separado mano de obra y materiales.",
        "'REVISADO REQUIERE NORMALIZACION CON/SIN MEDIDOR' y 'REVISION SERVICIO MD CONFORME' son mano de obra cobrable cuando corresponde.",
        "Lista de cobrables editable al inicio del script (COBRABLES) y AV de irregularidad en AV_IRREGULARIDAD.",
        "Las manos de obra con cobro mal se corrigen solas en SIPREM (Ventana de Auditorías): 'debía cobrarse' pasa a SI (todas las de la lista) y 'cobrado y no debía' pasa a NO. Si la orden ya se fue de ventana no se cambia y se informa. INSPECCION/REVISION SERVICIO MD CONFORME, DAÑO INEXISTENTE y CONEXION CORREGIDA no se intentan porque SIPREM no deja cambiarlas.",
    ]
    out_cr = pd.DataFrame({"Criterios aplicados": ["• " + c for c in criterios]})

    # ---------------- Guardar ----------------
    ilegales = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")

    def limpia(v):
        if isinstance(v, str):
            v = ilegales.sub("", v)
            if v[:1] in ("=", "+", "-", "@"):
                v = " " + v
            return v[:32000]
        return v

    hojas = [("Resumen", out_re), ("Acciones", out_ac), ("Mano de obra", out_mo),
             ("Materiales", out_ma), ("Criterios", out_cr)]
    os.makedirs(DIR_RESULTADO, exist_ok=True)
    salida = os.path.join(DIR_RESULTADO, f"resultado_{datetime.date.today():%Y-%m-%d}.xlsx")
    try:                                   # si está abierto en Excel no se puede reemplazar
        with open(salida, "ab"):
            pass
    except PermissionError:
        abierto = os.path.basename(salida)
        salida = os.path.join(DIR_RESULTADO, f"resultado_{datetime.datetime.now():%Y-%m-%d_%H-%M-%S}.xlsx")
        print(f"AVISO: {abierto} está abierto en Excel; se guarda como {os.path.basename(salida)}")
    verde = PatternFill("solid", fgColor="C6EFCE")
    rojo = PatternFill("solid", fgColor="FFC7CE")
    amar = PatternFill("solid", fgColor="FFEB9C")
    azul = PatternFill("solid", fgColor="BDD7EE")
    with pd.ExcelWriter(salida, engine="openpyxl") as w:
        for nombre, df in hojas:
            df = df.copy()
            for c in df.columns:
                if df[c].dtype == object:
                    df[c] = df[c].map(limpia)
            df.to_excel(w, sheet_name=nombre, index=False)
            ws = w.sheets[nombre]
            ws.freeze_panes = "A2"
            ws.auto_filter.ref = ws.dimensions
            for cell in ws[1]:
                cell.font = Font(bold=True)
            for i, c in enumerate(df.columns, start=1):
                ancho = min(60, max(10, len(str(c)) + 2))
                if c in ("Observación", "Dirección"):
                    ancho = 40
                if c in ("Detalle", "Incumplimientos", "Alertas", "Mano de obra", "Concepto", "Criterios aplicados",
                         "Mano de obra cobrada mal", "Materiales cobrados mal", "Descripción tipo orden"):
                    ancho = 70
                if c in ("Técnico",):
                    ancho = 30
                ws.column_dimensions[get_column_letter(i)].width = ancho
            if "Resultado" in df.columns:
                k = list(df.columns).index("Resultado") + 1
                for fila in ws.iter_rows(min_row=2, min_col=k, max_col=k):
                    c = fila[0]
                    c.fill = {"CUMPLE": verde, "NO CUMPLE": rojo, "REVISAR": amar}.get(c.value, PatternFill())
            if "Estado orden" in df.columns:                  # liberadas / cambiadas: toda la fila en azul
                k2 = list(df.columns).index("Estado orden") + 1
                for fila in ws.iter_rows(min_row=2, min_col=k2, max_col=k2):
                    if fila[0].value:
                        for x in ws[fila[0].row]:
                            x.fill = azul
            if "Cobro mal" in df.columns:
                k = list(df.columns).index("Cobro mal") + 1
                for fila in ws.iter_rows(min_row=2, min_col=k, max_col=k):
                    if fila[0].value == "COBRO MAL":
                        fila[0].fill = rojo
                        fila[0].font = Font(bold=True)
            for fila in ws.iter_rows(min_row=2):
                for c in fila:
                    if isinstance(c.value, str) and "\n" in c.value:
                        c.alignment = Alignment(wrap_text=True, vertical="top")

    # Deja un solo resultado en la carpeta: borra los anteriores
    for viejo in glob.glob(os.path.join(DIR_RESULTADO, "resultado*.xlsx")):
        if os.path.abspath(viejo) != os.path.abspath(salida) and not os.path.basename(viejo).startswith("~"):
            try:
                os.remove(viejo)
                print(f"Borrado el resultado anterior: {os.path.basename(viejo)}")
            except OSError:
                print(f"AVISO: no se pudo borrar {os.path.basename(viejo)} (está abierto en Excel); "
                      "ciérralo y se borra en la próxima corrida")

    print(f"\nListo: {salida}")
    print(f"Acciones: {len(out_ac)}  (NO CUMPLE {cuenta(out_ac['Resultado'], 'NO CUMPLE')}, "
          f"REVISAR {cuenta(out_ac['Resultado'], 'REVISAR')}, CUMPLE {cuenta(out_ac['Resultado'], 'CUMPLE')})")


# ===================== SIPREM: sesión y descarga de actas =====================
# Las claves NO van escritas aquí: en GitHub salen de los secretos del repositorio,
# y en el PC salen del archivo vof_claves.json que está en la carpeta VOF CAMP.
def _clave(nombre):
    v = os.environ.get(nombre) if EN_NUBE else None   # en el PC manda vof_claves.json
    if v:
        return v
    try:
        with open(os.path.join(DIR_BASE, "vof_claves.json"), encoding="utf-8") as f:
            v = json.load(f).get(nombre)
    except (OSError, ValueError):
        v = None
    if not v:
        sys.exit(f"ERROR: falta la clave {nombre}. En el PC va en VOF CAMP/vof_claves.json; en GitHub, como secreto del repositorio.")
    return str(v)


# En el PC se entra con el usuario de Yair (1002134580); en la nube, con el de los Secrets de GitHub.
SIPREM_USUARIO = _clave("SIPREM_USUARIO")   # PC: vof_claves.json | robot: Secrets de GitHub
SIPREM_CLAVE = _clave("SIPREM_CLAVE")
if not EN_NUBE:
    print("Claves leídas de:", os.path.join(DIR_BASE, "vof_claves.json"), "| clave de", len(SIPREM_CLAVE), "caracteres")
SIPREM_EMPRESA = (os.environ.get("SIPREM_EMPRESA") if EN_NUBE else None) or "2210"   # código de empresa en SIPREM (cambió de 4561 a 2210)
# Panel de videos (Reportes de Campo - Grupo S&M)
PANEL_URL = "https://reportes.gruposym.ing"
PANEL_USUARIO = _clave("PANEL_USUARIO")
PANEL_CLAVE = _clave("PANEL_CLAVE")
URL_LOGIN = "https://www.sipremsol.co/index.php"
URL_ACTA = "https://www.sipremsol.co/index.php?opcion=pdf&accion=Acta&orden="
DIR_ORDENES = os.path.join(DIR_BASE, "ORDENES")
_SESION = {"estado": None}          # cookies de la sesión abierta en la descarga
ORDENES_NO_CUMPLEN = []             # lo llena main() al verificar
CAMBIOS_COBRO = []                  # lo llena main(): manos de obra con el cobro mal
TXT_FUERA = "No se cambia mano de obra ya que se fue de ventana"
ESPERA_SIPREM = 120                 # segundos que se espera a que SIPREM responda en cada paso


SIPREM_TERRITORIO = os.environ.get("SIPREM_TERRITORIO") or "ATLANTICO NORTE"
SIPREM_ALIADO = os.environ.get("SIPREM_ALIADO") or "SYM LOG MSV"
SIPREM_ALIADO_COD = os.environ.get("SIPREM_ALIADO_COD") or "284"


def elegir_territorio(page):
    """Desde la versión nueva de SIPREM, después de entrar hay que escoger
    Territorio/Aliado → ATLANTICO NORTE → SYM LOG MSV | 284."""
    # lo más seguro: abrir directo el enlace de SYM LOG MSV | 284 (el que da el menú)
    try:
        page.goto(URL_LOGIN + "?opcion=Contratas&cod=" + SIPREM_ALIADO_COD)
        page.wait_for_load_state("networkidle", timeout=20_000)
        if not page.locator('input[name="username"]').count():
            print(f"Territorio escogido: {SIPREM_TERRITORIO} → {SIPREM_ALIADO} | {SIPREM_ALIADO_COD}")
            return
    except Exception:
        pass
    try:
        menu = page.locator('a:has-text("Territorio"), li:has-text("Territorio/Aliado")').first
        if not menu.count():
            return
        menu.hover()
        page.wait_for_timeout(400)
        ter = page.locator(f'a:has-text("{SIPREM_TERRITORIO}"), li:has-text("{SIPREM_TERRITORIO}")').last
        ter.hover()
        page.wait_for_timeout(400)
        ali = page.locator(f'a:has-text("{SIPREM_ALIADO}")').first
        if not ali.count():
            ter.click()
            page.wait_for_timeout(400)
            ali = page.locator(f'a:has-text("{SIPREM_ALIADO}")').first
        ali.click()
        page.wait_for_load_state("networkidle", timeout=20_000)
        print(f"Territorio escogido: {SIPREM_TERRITORIO} → {SIPREM_ALIADO}")
    except Exception as e:
        print(f"AVISO: no pude escoger el territorio ({str(e)[:100]}). Se sigue igual.")
        try:
            page.screenshot(path=os.path.join(DIR_BASE, "ERRORES", "territorio.png"), full_page=True)
        except Exception:
            pass


def siprem_entrar(page):
    """Inicia sesión en SipremSOL (si ya hay sesión abierta en otro lado, la cierra)."""
    print("Entrando a SipremSOL...")
    page.goto(URL_LOGIN)
    page.wait_for_load_state("domcontentloaded")
    if not page.locator('input[name="username"]').count():
        print("La sesión sigue abierta.")
        if "opcion=Inicio" in page.url or page.locator('a:has-text("Territorio")').count():
            elegir_territorio(page)
        return

    def llenar_y_entrar():
        page.fill('input[name="username"]', SIPREM_USUARIO)
        page.fill('input[name="password"]', SIPREM_CLAVE)
        emp = page.locator('input[name="codempresa"]')
        emp.click(); emp.press("Control+A"); emp.press("Delete")
        emp.fill(""); emp.type(SIPREM_EMPRESA, delay=60)
        page.wait_for_timeout(400)
        if emp.input_value() != SIPREM_EMPRESA:
            page.evaluate("v=>{const e=document.querySelector('input[name=codempresa]');e.value=v;"
                          "e.dispatchEvent(new Event('input',{bubbles:true}));e.dispatchEvent(new Event('change',{bubbles:true}))}",
                          SIPREM_EMPRESA)
        print("Empresa puesta:", emp.input_value())
        page.click('button[type="submit"], input[type="submit"], button:has-text("LOGIN")')
        try:
            page.wait_for_load_state("networkidle", timeout=30_000)
        except Exception:                      # SIPREM a veces deja peticiones abiertas: no es error
            page.wait_for_load_state("domcontentloaded", timeout=30_000)
            page.wait_for_timeout(3000)

    llenar_y_entrar()
    # Aviso "Ya existe una sesion iniciada... ¿Desea cerrar la otra sesion?" -> Si
    boton_si = page.locator('button:text-is("Si"), a:text-is("Si"), input[value="Si"], '
                            'button:text-is("Sí"), a:text-is("Sí")')
    if boton_si.count():
        print("Había otra sesión abierta: se cierra y se entra de nuevo...")
        boton_si.first.click()
        page.wait_for_load_state("networkidle", timeout=20_000)
        if page.locator('input[name="username"]').count():
            llenar_y_entrar()
    if page.locator('input[name="username"]').count():
        try:
            os.makedirs(os.path.join(DIR_BASE, "ERRORES"), exist_ok=True)
            page.screenshot(path=os.path.join(DIR_BASE, "ERRORES", "login.png"), full_page=True)
            msg = page.locator('.alert, .error, .text-danger, .swal2-html-container').all_inner_texts()
            if msg:
                print("SIPREM dice:", " | ".join(t.strip() for t in msg if t.strip()))
        except Exception:
            pass
        sys.exit(f"ERROR: SIPREM no dejó entrar con el usuario {SIPREM_USUARIO} y empresa {SIPREM_EMPRESA}. "
                 "Revisa que la clave en vof_claves.json sea la de ESE usuario. Foto en ERRORES/login.png")
    print(f"Login OK con el usuario {SIPREM_USUARIO}")
    elegir_territorio(page)


_VS_RE = re.compile(r"FECHA:\s*(\d{1,2}/\d{1,2}/\d{4}\s+\d{1,2}:\d{2}(?::\d{2})?)")
_CAMBIADAS = None


def _firmas(df):
    """orden -> (N° acta, hora de visita VS, manos de obra) según el reporte de mano de obra (sin el cobro,
    porque ese lo cambia el mismo script en SIPREM)."""
    f = {}
    for _, r in df.iterrows():
        o = clave(r.get("Orden"))
        if not o.isdigit():
            continue
        acta, vs, mos = f.get(o, ("", "", frozenset()))
        a = clave(r.get("Acta"))
        m = _VS_RE.search(str(r.get("Observación", "")))
        f[o] = (acta or (a if a != o else ""), vs or (m.group(1) if m else ""),
                mos | {(norm(r.get("AV")), norm(r.get("Descripción")))})
    return f


def ordenes_cambiadas(mo):
    """Compara el reporte nuevo con el resultado anterior. Las órdenes que siguen igual se dejan igual; las que
    cambiaron (otra visita, otra acta u otras manos de obra) se liberaron y se volvieron a hacer: se borra su
    acta para bajarla de nuevo y validar el cobro otra vez. Se marcan en azul en el resultado."""
    global _CAMBIADAS
    if _CAMBIADAS is not None:
        return _CAMBIADAS
    _CAMBIADAS = set()
    previos = [f for f in glob.glob(os.path.join(DIR_RESULTADO, "resultado*.xlsx"))
               if not os.path.basename(f).startswith("~")]
    if not previos:
        return _CAMBIADAS
    previo = max(previos, key=os.path.getmtime)
    try:
        ant = pd.read_excel(previo, sheet_name="Mano de obra", dtype=str).fillna("")
    except Exception:
        return _CAMBIADAS
    if not {"Orden", "AV", "Descripción"} <= set(ant.columns):
        return _CAMBIADAS
    nuevo, viejo = _firmas(mo), _firmas(ant)
    for o, fn in nuevo.items():
        fv = viejo.get(o)
        if fv is None:
            continue
        if (fn[0] and fv[0] and fn[0] != fv[0]) or (fn[1] and fv[1] and fn[1] != fv[1]) or fn[2] != fv[2]:
            _CAMBIADAS.add(o)
    for o in _CAMBIADAS:
        try:
            os.remove(os.path.join(DIR_ORDENES, f"{o}.pdf"))
        except OSError:
            pass
        _ACTA_CACHE.pop(o, None)
    if _CAMBIADAS:
        print(f"Órdenes que CAMBIARON frente a {os.path.basename(previo)} (liberadas y vueltas a hacer): "
              f"{len(_CAMBIADAS)} — se baja el acta de nuevo y se validan otra vez: "
              + ", ".join(sorted(_CAMBIADAS)[:15]) + (" ..." if len(_CAMBIADAS) > 15 else ""))
    return _CAMBIADAS


def revisar_actas_viejas(mo, ordenes):
    """Si el acta guardada no es la de la visita que trae el reporte (otro N° de acta u otra hora), se borra
    para bajarla de nuevo (o, si no se descargan actas, la orden queda SIN ACTA en vez de usar datos viejos)."""
    firmas = _firmas(mo)
    viejas = []
    for o in ordenes:
        ruta = os.path.join(DIR_ORDENES, f"{o}.pdf")
        if not os.path.exists(ruta) or o not in firmas:
            continue
        d = leer_acta(o)
        if not d:
            continue
        acta, vs, _ = firmas[o]
        if (acta and d.get("ACTA NO") and acta != d["ACTA NO"]) or (vs and d.get("VS") and vs != d["VS"]):
            viejas.append(o)
            try:
                os.remove(ruta)
            except OSError:
                pass
            _ACTA_CACHE.pop(o, None)
    if viejas:
        print(f"Actas viejas (la visita del reporte es otra): {len(viejas)} — se bajan de nuevo: "
              + ", ".join(viejas[:15]) + (" ..." if len(viejas) > 15 else ""))
    return viejas


def ordenes_del_reporte():
    """Órdenes del reporte de mano de obra que llevan alguna mano de obra de la lista de cobro (COBRABLES),
    menos las que tienen DAÑO INEXISTENTE / INSPECCION SERVICIO MD CONFORME / CONEXION CORREGIDA.
    Primero las de campaña, que necesitan el estrato."""
    f_mo = buscar(DIR_MANO_OBRA, "mano de obra")
    mo = cargar(f_mo, MO_NCOLS, MO_NOMBRES, MO_ORDEN)
    mo["_o"] = mo["Orden"].map(clave)
    excl = {o for o, d in mo.groupby("_o")["Descripción"] if lleva_mo_sin_acta(d)}
    cobr = {norm(c) for c in COBRABLES}
    con_cobro = {o for o, d in mo.groupby("_o")["Descripción"] if any(norm(x) in cobr for x in d)}
    sin_cobro = {o for o in mo["_o"] if o.isdigit()} - con_cobro - excl
    camp, pqr = [], []
    for o, proc in zip(mo["_o"], mo["Tipo Proceso"]):
        if o.isdigit() and o in con_cobro and o not in excl and o not in camp and o not in pqr:
            (pqr if "PQR" in norm(proc) else camp).append(o)
    print(f"Actas a revisar: {len(camp) + len(pqr)} órdenes con mano de obra de cobro. No se bajan: {len(excl)} con "
          f"{' / '.join(NO_DESCARGAR_ACTA)} y {len(sin_cobro)} sin ninguna mano de obra de cobro.")
    ordenes_cambiadas(mo)
    revisar_actas_viejas(mo, camp + pqr)
    return camp + pqr


def descargar_actas(ordenes):
    """Baja el PDF del acta de cada orden a la carpeta ORDENES (una por orden)."""
    ordenes = [o for o in dict.fromkeys(str(x).strip() for x in ordenes) if o.isdigit()]
    if not ordenes:
        print("No hay órdenes para descargar acta.")
        return
    try:
        from playwright.sync_api import sync_playwright
    except ImportError:
        sys.exit("Instala playwright:\n  pip install playwright\n  playwright install chromium")
    os.makedirs(DIR_ORDENES, exist_ok=True)

    def ya_descargada(orden):
        """True si el PDF de la orden ya está en la carpeta y es un PDF válido."""
        ruta = os.path.join(DIR_ORDENES, f"{orden}.pdf")
        try:
            with open(ruta, "rb") as f:
                if f.read(5) != b"%PDF-":
                    return False
                f.seek(max(0, os.path.getsize(ruta) - 1024))
                return b"%%EOF" in f.read()             # si quedó a medias (se cortó), se baja otra vez
        except OSError:
            return False

    total = len(ordenes)
    ordenes = [o for o in ordenes if not ya_descargada(o)]
    print(f"Órdenes con acta: {total}  |  ya están en ORDENES (no se vuelven a bajar): {total - len(ordenes)}  "
          f"|  por descargar: {len(ordenes)}")
    if not ordenes:
        print("No hay actas nuevas por descargar.")
        return
    print(f"Carpeta: {DIR_ORDENES}  (una por una; primero las de campaña)")
    bien, mal, inicio, megas = 0, [], time.time(), 0.0
    with sync_playwright() as p:
        browser = p.chromium.launch(headless=EN_NUBE)
        context = browser.new_context(storage_state=_SESION["estado"]) if _SESION["estado"] \
            else browser.new_context()
        page = context.new_page()
        siprem_entrar(page)

        def bajar(orden):
            r = context.request.get(URL_ACTA + orden, timeout=180_000)
            cuerpo = r.body() if r.ok else b""
            return cuerpo if cuerpo[:5] == b"%PDF-" else None

        for n, orden in enumerate(ordenes, 1):
            t0 = time.time()
            try:
                pdf = bajar(orden)
                if pdf is None:                      # pudo vencerse la sesión: entrar y reintentar
                    siprem_entrar(page)
                    pdf = bajar(orden)
                if pdf is None:
                    raise RuntimeError("SIPREM no devolvió un PDF para esta orden")
                tmp = os.path.join(DIR_ORDENES, f"{orden}.pdf.part")   # se escribe completo y luego se renombra
                with open(tmp, "wb") as f:
                    f.write(pdf)
                os.replace(tmp, os.path.join(DIR_ORDENES, f"{orden}.pdf"))
                bien += 1
                megas += len(pdf) / 1e6
                prom = (time.time() - inicio) / n
                falta = prom * (len(ordenes) - n)
                print(f"  [{n}/{len(ordenes)}] {orden}.pdf  {len(pdf) / 1e6:.1f} MB en {time.time() - t0:.0f} s"
                      f"  | faltan ~{int(falta // 60)} min {int(falta % 60)} s")
            except KeyboardInterrupt:
                print("\nDescarga detenida. Las actas que ya bajaron quedan guardadas y no se vuelven a bajar.")
                raise
            except Exception as e:
                mal.append(orden)
                print(f"  [{n}/{len(ordenes)}] {orden}: ERROR {str(e)[:120]}")
        browser.close()
    print(f"Tiempo: {int((time.time() - inicio) // 60)} min {int((time.time() - inicio) % 60)} s, {megas:.0f} MB")
    print(f"Actas descargadas: {bien} de {len(ordenes)}")
    if mal:
        print("No se pudieron descargar: " + ", ".join(mal))


def corregir_cobros(cambios, probar=False):
    """Ventana de Auditorías: pone en SI/NO el cobro de cada mano de obra mal cobrada.
    probar=True hace todo el recorrido pero al final le da 'No, Cancelar' (no cambia nada)."""
    if not cambios:
        print("No hay manos de obra mal cobradas: no se cambia nada en SIPREM.")
        return
    try:
        from playwright.sync_api import sync_playwright
    except ImportError:
        sys.exit("Instala playwright:\n  pip install playwright\n  playwright install chromium")
    dir_errores = os.path.join(DIR_BASE, "ERRORES")   # solo guarda el último error (se sobrescribe)
    por_orden = {}
    for c in cambios:
        por_orden.setdefault(c["orden"], []).append(c)
    if probar:
        print("MODO PRUEBA: se recorre todo pero NO se cambia nada (se da 'No, Cancelar').")
    informe = []
    ruta_hist = os.path.join(DIR_CAMBIOS, ARCHIVO_CAMBIOS)
    COLS = ["Fecha", "Orden", "Técnico", "Código", "Mano de obra", "Cambio", "Estado", "Fuera de ventana"]
    tec_de = tecnicos_del_resultado()

    # ---- Reportes en CAMBIOS REALIZADOS (no se usan para saltar nada: todo se vuelve a validar) ----
    #   cambios_realizados.xlsx         -> historial acumulado con TODOS los intentos de todas las corridas
    #   cambios_AAAA-MM-DD_HH-MM.xlsx   -> reporte de esta corrida
    os.makedirs(DIR_CAMBIOS, exist_ok=True)
    ruta_corrida = os.path.join(DIR_CAMBIOS, f"cambios_{datetime.datetime.now():%Y-%m-%d_%H-%M}.xlsx")
    previo = None
    if os.path.exists(ruta_hist):
        try:
            previo = pd.read_excel(ruta_hist, dtype=str).fillna("")
            previo = previo.reindex(columns=COLS).fillna("")
            sin = previo["Técnico"] == ""
            previo.loc[sin, "Técnico"] = previo.loc[sin, "Orden"].map(lambda o: tec_de.get(clave(o), ""))
        except Exception as e:
            aparte = os.path.join(DIR_CAMBIOS, f"cambios_realizados_anterior_{datetime.datetime.now():%Y-%m-%d_%H-%M-%S}.xlsx")
            try:
                os.replace(ruta_hist, aparte)
                print(f"AVISO: no pude leer {ARCHIVO_CAMBIOS} ({e}); lo dejé como {os.path.basename(aparte)}")
            except OSError:
                sys.exit(f"ERROR: no pude leer ni mover {ruta_hist}. Ciérralo en Excel y vuelve a correr.")
    avisado = {"ya": False}
    print(f"Se validan en SIPREM los {len(cambios)} cobros del resultado (también los que antes se fueron de ventana).")
    por_orden = {}
    for c in cambios:
        por_orden.setdefault(c["orden"], []).append(c)

    def guardar_historial():
        """Guarda el reporte de esta corrida y el historial acumulado (lo anterior + esta corrida)."""
        if probar or not informe:
            return
        nuevo = pd.DataFrame(informe, columns=COLS)
        todo = pd.concat([previo, nuevo], ignore_index=True) if previo is not None else nuevo
        try:
            for ruta, df in ((ruta_corrida, nuevo), (ruta_hist, todo)):
                tmp = ruta + ".tmp.xlsx"
                df.to_excel(tmp, index=False)
                os.replace(tmp, ruta)
            avisado["ya"] = False
        except Exception as e:
            if not avisado["ya"]:
                avisado["ya"] = True
                print(f"AVISO: no pude guardar los reportes de cambios ({str(e)[:80]}). "
                      "Si están abiertos en Excel, ciérralos: se vuelve a intentar tras la siguiente orden.")

    def anotar(c, estado, fuera=""):
        """fuera: 'ORDEN' (la orden no sale al filtrar) o 'CODIGO' (el código no está en Trabajos)."""
        fila = {"Fecha": f"{datetime.datetime.now():%Y-%m-%d %H:%M:%S}", "Orden": c["orden"],
                "Técnico": tec_de.get(clave(c["orden"]), ""), "Código": c["av"],
                "Mano de obra": c["desc"], "Cambio": f"Cobrable -> {c['a']}", "Estado": estado,
                "Fuera de ventana": fuera}
        informe.append(fila)
        print(f"    {c['av']} {c['desc'][:45]} -> {c['a']}: {estado}")

    with sync_playwright() as p:
        browser = p.chromium.launch(headless=EN_NUBE, args=["--start-maximized"])
        context = browser.new_context(storage_state=_SESION["estado"], no_viewport=True) if _SESION["estado"] \
            else browser.new_context(no_viewport=True)
        page = context.new_page()
        siprem_entrar(page)

        # Enlace del menú Centro Técnico > Ventana De Auditorias
        # (en la versión nueva el menú dice "Ventana Auditorias", sin "De")
        lk = page.locator('a:has-text("Ventana De Auditorias"), a:has-text("Ventana Auditorias"), a[href*="VentanaAuditorias"]')
        href = lk.first.get_attribute("href") if lk.count() else None
        if not href or href.strip().startswith(("#", "javascript")):
            href = "index.php?opcion=VentanaAuditorias&accion=0"
        url_ventana = href if href.startswith("http") else "https://www.sipremsol.co/" + href.lstrip("/")

        def visible(sel):
            return page.locator(sel).locator("visible=true")

        def fila_mo(av):
            return page.locator("tr").filter(has=page.locator("td", has_text=re.compile(rf"^\s*{av}\s*$"))) \
                       .locator("visible=true")

        def cobrable_actual(av):
            f = fila_mo(av)
            if not f.count():
                return None
            for t in f.first.locator("td").all_inner_texts():
                if t.strip().upper() in ("SI", "NO"):
                    return t.strip().upper()
            return None

        def abrir_lista(etiqueta):
            """Abre el desplegable que está debajo de la etiqueta (Trabajos / Cobrable ?)."""
            caja = visible(f'xpath=//*[starts-with(normalize-space(text()),"{etiqueta}") '
                           f'and string-length(normalize-space(text())) < {len(etiqueta) + 4}]'
                           '/following::*[self::button or contains(@class,"select2-selection")][1]')
            if not caja.count() or re.search(r"CAMBIAR|SALIR", caja.first.inner_text() or "", re.I):
                raise RuntimeError(f"no encontré la lista '{etiqueta}' en la ventana de cambio")
            caja.first.click()
            page.wait_for_timeout(250)

        def opcion(patron):
            return page.locator('li, [role="option"]').filter(has_text=patron).locator("visible=true")

        def pulsar(op):
            """Clic en la opción: en su enlace/texto interno si lo tiene, si no en el elemento."""
            dentro = op.first.locator("a, span").locator("visible=true")
            (dentro.first if dentro.count() else op.first).click()

        def cerrar_modal():
            salir = visible('button:has-text("SALIR"), a:has-text("SALIR")')
            if salir.count():
                clic(salir.first)
                page.wait_for_timeout(500)

        def clic(loc, seg=8):
            """Clic normal; si algo lo tapa o no responde, clic directo sobre el elemento."""
            try:
                loc.scroll_into_view_if_needed(timeout=3000)
            except Exception:
                pass
            try:
                loc.click(timeout=seg * 1000, no_wait_after=True)   # no espera a que recargue la página
            except Exception:
                # Si el elemento ya no está, el clic sí entró (la página siguió): no se repite
                try:
                    if loc.count() and loc.is_visible():
                        loc.evaluate("e => e.click()", timeout=5000)
                except Exception:
                    pass

        def soltar_listas():
            """Cierra cualquier lista desplegada tocando el título de la ventana (sin Escape, que la cierra)."""
            try:
                t = visible('text=Cambiar Trabajos Ejecutados')
                if t.count():
                    t.first.click(timeout=3000)
                    page.wait_for_timeout(200)
            except Exception:
                pass

        JS_TRABAJO = r"""(av) => {
            const vis = s => s.getClientRects().length || (s.parentElement && s.parentElement.getClientRects().length);
            const re = new RegExp('^\\s*' + av + '(\\s|$)');
            let hay = false;
            for (const s of document.querySelectorAll('select')) {
                if (!vis(s) || s.options.length < 5) continue;
                if (![...s.options].some(o => /^\s*AV\d+/.test(o.textContent))) continue;
                hay = true;
                const o = [...s.options].find(o => re.test(o.textContent));
                if (!o) continue;
                document.querySelectorAll('select[data-vof]').forEach(x => x.removeAttribute('data-vof'));
                s.setAttribute('data-vof', 't');
                s.value = o.value;
                s.dispatchEvent(new Event('change', {bubbles: true}));
                try { if (window.jQuery && jQuery(s).selectpicker) jQuery(s).selectpicker('refresh'); } catch (e) {}
                try { if (window.jQuery) jQuery(s).trigger('change.select2'); } catch (e) {}
                return 'ok';
            }
            return hay ? 'sin_opcion' : 'sin_select';
        }"""
        JS_COBRABLE = r"""(texto) => {
            const t = document.querySelector('select[data-vof="t"]');
            if (!t) return 'sin_select';
            const vis = s => s.getClientRects().length || (s.parentElement && s.parentElement.getClientRects().length);
            let caja = t.parentElement;
            while (caja && !/Cobrable/i.test(caja.textContent || '')) caja = caja.parentElement;
            if (!caja) return 'sin_cobrable';
            for (const s of caja.querySelectorAll('select')) {
                if (s === t || !vis(s) || s.options.length > 4) continue;
                const o = [...s.options].find(o => o.textContent.trim().toLowerCase() === texto.toLowerCase());
                if (!o) continue;
                s.value = o.value;
                s.dispatchEvent(new Event('change', {bubbles: true}));
                try { if (window.jQuery && jQuery(s).selectpicker) jQuery(s).selectpicker('refresh'); } catch (e) {}
                try { if (window.jQuery) jQuery(s).trigger('change.select2'); } catch (e) {}
                return s.value === o.value ? 'ok' : 'sin_cobrable';
            }
            return 'sin_cobrable';
        }"""

        def reintentar(js, arg, seg=10):
            """Repite la consulta hasta que deje de faltar (las listas pueden tardar en cargar)."""
            limite, r = time.time() + seg, None
            while True:
                r = page.evaluate(js, arg)
                if r == "ok" or time.time() > limite:
                    return r
                page.wait_for_timeout(400)

        def filas_av():
            return page.locator("tr").filter(has=page.locator("td", has_text=re.compile(r"^\s*AV\d+\s*$"))) \
                       .locator("visible=true")

        def tocar_pestana_mo():
            """Baja al final y toca la pestaña 'Mano de Obras' (la tabla solo sale al tocarla)."""
            pest = visible('a:has-text("Mano de Obras"), [role="tab"]:has-text("Mano de Obras")')
            if not pest.count():
                pest = visible('text=Mano de Obras')
            if pest.count():
                try:
                    pest.first.scroll_into_view_if_needed(timeout=5000)
                    pest.first.click(timeout=5000)
                except Exception:
                    pass

        def esperar_tabla_mo(seg=None):
            """Toca la pestaña y espera a que la tabla de Mano de Obras tenga filas."""
            limite, toque = time.time() + (seg or ESPERA_SIPREM), 0
            while time.time() < limite:
                try:
                    if filas_av().count():
                        return True
                    if time.time() - toque > 6:           # vuelve a tocar la pestaña cada 6 s
                        tocar_pestana_mo()
                        toque = time.time()
                except Exception:
                    pass                                  # la página se está recargando
                page.wait_for_timeout(400)
            if seg:
                return False
            raise RuntimeError("la tabla de Mano de Obras no cargó en el acta")

        def cambiar(c):
            av, quiero = c["av"], c["a"]
            esperar_tabla_mo()
            actual = cobrable_actual(av)
            if actual is None:                     # un momento más por si la fila llega tarde
                page.wait_for_timeout(2500)
                actual = cobrable_actual(av)
            if actual is None:
                return "La mano de obra no aparece en la tabla del acta: no se cambia"
            if actual == quiero:
                return f"Ya estaba en {quiero}: no se toca"
            try:                                   # como a mano: primero se señala la fila
                celda = fila_mo(av).first.locator("td").first
                celda.scroll_into_view_if_needed(timeout=5000)
                celda.click(timeout=5000)
                page.wait_for_timeout(250)
            except Exception:
                pass
            boton = fila_mo(av).first.locator("button, a").first
            marca = (boton.evaluate("e => e.outerHTML") or "").lower()
            if "trash" in marca or "danger" in marca or "delete" in marca or "elimin" in marca:
                raise RuntimeError("el primer botón de la fila parece ser el de borrar; no se toca")
            texto = "Si" if quiero == "SI" else "No"
            paso = "abrir la ventana de cambio (flechas)"
            try:
                clic(boton)
                visible('text=Cambiar Trabajos Ejecutados').first.wait_for(timeout=ESPERA_SIPREM * 1000)
                page.wait_for_timeout(500)

                # 1) Trabajos y Cobrable por la lista interna de la página (no depende de la pantalla)
                paso = "elegir el código en Trabajos"
                r = reintentar(JS_TRABAJO, av, 8)
                if r == "sin_opcion":
                    cerrar_modal()
                    return TXT_FUERA               # el código no está en Trabajos: se fue de ventana
                if r == "ok":
                    paso = "elegir Cobrable"
                    if reintentar(JS_COBRABLE, texto, 8) != "ok":
                        raise RuntimeError(f"no se pudo poner '{texto}'")
                else:
                    # 2) Sin lista interna: igual que a mano, con clics
                    paso = "abrir la lista Trabajos"
                    abrir_lista("Trabajos")
                    page.keyboard.type(av, delay=20)
                    paso = "elegir el código en Trabajos"
                    op = opcion(re.compile(rf"\b{av}\b"))
                    try:
                        op.first.wait_for(timeout=10_000)
                    except Exception:
                        pass
                    if not op.count():
                        soltar_listas()
                        cerrar_modal()
                        return TXT_FUERA
                    pulsar(op)
                    page.wait_for_timeout(400)
                    paso = "abrir la lista Cobrable"
                    abrir_lista("Cobrable")
                    paso = "elegir Cobrable"
                    op = opcion(re.compile(rf"^\s*{texto}\s*$", re.I))
                    op.first.wait_for(timeout=10_000)
                    pulsar(op)
                page.wait_for_timeout(300)
                soltar_listas()

                paso = "dar CAMBIAR"
                btn = page.locator("button, a").filter(has_text=re.compile(r"^\s*CAMBIAR\s*$")).locator("visible=true")
                clic(btn.first)
                paso = "esperar el aviso de confirmación"
                si = visible('button:has-text("Si, Cambiar")')
                si.first.wait_for(timeout=ESPERA_SIPREM * 1000)
                # Seguridad: el aviso debe nombrar la misma mano de obra que se quiere cambiar
                aviso = norm(page.locator("body").inner_text())
                try:
                    desc_tabla = norm(fila_mo(av).first.locator("td").nth(1).inner_text())
                except Exception:
                    desc_tabla = ""
                if norm(c["desc"]) not in aviso and not (desc_tabla and desc_tabla in aviso):
                    clic(visible('button:has-text("No, Cancelar")').first)
                    page.wait_for_timeout(400)
                    cerrar_modal()
                    raise RuntimeError("el aviso no nombra esta mano de obra; se canceló sin cambiar")
                if probar:
                    clic(visible('button:has-text("No, Cancelar")').first)
                    page.wait_for_timeout(500)
                    cerrar_modal()
                    return "PRUEBA OK: llegó hasta la confirmación y se canceló (no se cambió)"
                paso = "dar 'Si, Cambiar'"
                clic(si.first)
            except RuntimeError as e:
                raise RuntimeError(f"en el paso '{paso}': {e}")
            except Exception as e:
                raise RuntimeError(f"en el paso '{paso}': {str(e).splitlines()[0][:90]}")
            # Pantalla de carga y validación: la fila debe quedar con el cobro nuevo
            limite = time.time() + ESPERA_SIPREM * 2   # pantalla de carga del cambio
            while time.time() < limite:
                page.wait_for_timeout(400)
                ok = visible('button.swal2-confirm, .sweet-alert button.confirm, button:text-is("OK"), '
                             'button:text-is("Aceptar")')
                try:
                    if ok.count() and not visible('button:has-text("Si, Cambiar")').count():
                        ok.first.click(timeout=2000)
                except Exception:
                    pass
                try:
                    if not visible('text=Cambiar Trabajos Ejecutados').count() \
                            and not visible('button:has-text("Si, Cambiar")').count():
                        if not filas_av().count():
                            esperar_tabla_mo(8)        # la página recargó: toca la pestaña otra vez
                        if cobrable_actual(av) == quiero:
                            return f"CAMBIADO a {quiero} y validado"
                except Exception:
                    pass                      # la página se está recargando
            return "REVISAR A MANO: se dio Cambiar pero no pude validar que quedara en " + quiero


        # ================= MATERIALES: se borra y se vuelve a crear con el cobro correcto =================
        alto = {"mat": ""}                        # si un material queda borrado sin recrear, no se tocan más
        JS_LISTA = r"""([marca, uno, elegir]) => {
            const vis = s => s.getClientRects().length || (s.parentElement && s.parentElement.getClientRects().length);
            const reM = new RegExp(marca), reU = new RegExp(uno);
            let hay = false;
            for (const s of document.querySelectorAll('select')) {
                if (!vis(s)) continue;
                if (![...s.options].some(o => reM.test(o.textContent))) continue;
                hay = true;
                const o = [...s.options].find(o => reU.test(o.textContent));
                if (!o) continue;
                if (elegir) {
                    document.querySelectorAll('select[data-vof]').forEach(x => x.removeAttribute('data-vof'));
                    s.setAttribute('data-vof', 't');
                    s.value = o.value;
                    s.dispatchEvent(new Event('change', {bubbles: true}));
                    try { if (window.jQuery && jQuery(s).selectpicker) jQuery(s).selectpicker('refresh'); } catch (e) {}
                    try { if (window.jQuery) jQuery(s).trigger('change.select2'); } catch (e) {}
                }
                return 'ok';
            }
            return hay ? 'sin_opcion' : 'sin_select';
        }"""

        def num(x):
            try:
                return float(str(x).replace(",", ".").strip())
            except ValueError:
                return None

        def tocar_pestana(nombre):
            pest = visible(f'a:has-text("{nombre}"), [role="tab"]:has-text("{nombre}")')
            if pest.count():
                try:
                    pest.first.scroll_into_view_if_needed(timeout=5000)
                    pest.first.click(timeout=5000)
                except Exception:
                    pass

        def filas_mat(ref=None):
            patron = re.compile(rf"^\s*{ref}\s*$") if ref else re.compile(r"^\s*\d{5,}\s*$")
            return page.locator("tr").filter(has=page.locator("td", has_text=patron)).locator("visible=true")

        def leer_mat(ref):
            """Filas visibles de esa referencia: [(cantidad, descripción, cobrable, índice)]."""
            res, f = [], filas_mat(ref)
            for i in range(f.count()):
                celdas = [t.strip() for t in f.nth(i).locator("td").all_inner_texts()]
                if len(celdas) >= 4 and celdas[1] == str(ref):
                    res.append((celdas[0], celdas[2], celdas[3].upper(), i))
            return res

        def esperar_tabla_mat(seg=None):
            """Toca la pestaña 'Materiales Instalados' y espera a que la tabla tenga filas."""
            limite, toque = time.time() + (seg or ESPERA_SIPREM), 0
            while time.time() < limite:
                try:
                    if filas_mat().count():
                        return True
                    if time.time() - toque > 6:
                        tocar_pestana("Materiales Instalados")
                        toque = time.time()
                except Exception:
                    pass
                page.wait_for_timeout(400)
            return False

        def abrir_nuevo_material():
            btn = page.locator("button, a").filter(has_text=re.compile(r"^\s*\+?\s*NUEVO MATERIAL\s*$")).locator("visible=true")
            clic(btn.first)
            visible('text=NUEVO MATERIAL INSTALADO').first.wait_for(timeout=ESPERA_SIPREM * 1000)
            page.wait_for_timeout(500)

        def lista_material(ref, elegir, seg=8):
            limite = time.time() + seg
            while True:
                r = page.evaluate(JS_LISTA, [r"^\s*\d{5,}\s", rf"^\s*{ref}(\s|$)", elegir])
                if r == "ok" or time.time() > limite:
                    return r
                page.wait_for_timeout(400)

        def crear_material(ref, cant, texto):
            """+ NUEVO MATERIAL: referencia, cantidad y cobrable; AGREGAR; espera la recarga."""
            abrir_nuevo_material()
            if lista_material(ref, True) != "ok":
                cerrar_modal()
                raise RuntimeError("la referencia no está en la lista de NUEVO MATERIAL")
            page.wait_for_timeout(500)
            campo = visible('xpath=//*[starts-with(normalize-space(text()),"Cantidad") '
                            'and string-length(normalize-space(text())) < 12]/following::input[1]')
            campo.first.fill(str(cant))
            page.wait_for_timeout(200)
            if reintentar(JS_COBRABLE, texto, 8) != "ok":
                cerrar_modal()
                raise RuntimeError(f"no se pudo poner Cobrable en '{texto}'")
            # comprobación antes de agregar: la cantidad quedó escrita
            if num(campo.first.input_value()) != num(cant):
                cerrar_modal()
                raise RuntimeError("la cantidad no quedó escrita en la ventana")
            page.wait_for_timeout(300)
            clic(page.locator("button, a").filter(has_text=re.compile(r"^\s*AGREGAR\s*$")).locator("visible=true").first)

        def seguir_pestana_nueva(conocidas):
            """SIPREM, al eliminar/agregar material, abre la orden recargada en una PESTAÑA NUEVA.
            Si apareció una, el script se pasa a ella y cierra la vieja. Devuelve True si cambió."""
            nonlocal page
            nuevas = [pg for pg in context.pages if pg not in conocidas and not pg.is_closed()]
            if not nuevas:
                return False
            vieja, page = page, nuevas[-1]
            conocidas.extend(nuevas)
            try:
                page.wait_for_load_state("domcontentloaded", timeout=ESPERA_SIPREM * 1000)
            except Exception:
                pass
            try:
                page.bring_to_front()
            except Exception:
                pass
            if vieja is not principal and vieja is not page:
                try:
                    vieja.close()
                except Exception:
                    pass
            return True

        def cambiar_material(c):
            ref, quiero = c["ref"], c["a"]
            texto = "Si" if quiero == "SI" else "No"
            if alto["mat"]:
                return "No se intentó: los materiales se detuvieron por " + alto["mat"]
            if not esperar_tabla_mat():
                raise RuntimeError("la tabla de Materiales Instalados no cargó en el acta")
            filas = leer_mat(ref)
            if not filas:
                page.wait_for_timeout(2500)
                filas = leer_mat(ref)
            if not filas:
                return "El material no aparece en Materiales Instalados: no se cambia"
            mal = [f for f in filas if f[2] != quiero]
            if not mal:
                return f"Ya estaba en {quiero}: no se toca"
            # si hay varias filas de la misma referencia, la de la misma cantidad del reporte
            misma = [f for f in mal if num(f[0]) == num(c["cant"])]
            cant, desc, _cob, idx = (misma or mal)[0]
            if num(cant) is None or num(cant) <= 0:
                raise RuntimeError(f"no pude leer la cantidad del material en SIPREM ('{cant}')")
            fila = filas_mat(ref).nth(idx)
            caneca = fila.locator("button, a")
            if not caneca.count():
                return "SIPREM no deja modificar este material (no tiene botón de eliminar)"
            antes = len(leer_mat(ref))

            # Se anotan código y cantidad ANTES de borrar (SIPREM no deja escoger en NUEVO MATERIAL
            # un código que ya está instalado; aparece en la lista solo después de borrarlo).
            print(f"    material {ref}: se borra {cant} x {desc} y se vuelve a crear con Cobrable {texto}")
            paso = "dar eliminar (caneca)"
            try:
                fila = filas_mat(ref).nth(idx)
                try:
                    fila.locator("td").first.click(timeout=5000)
                    page.wait_for_timeout(250)
                except Exception:
                    pass
                clic(fila.locator("button, a").first)
                paso = "esperar el aviso de eliminar"
                si = visible('button:has-text("Si, Eliminar")')
                si.first.wait_for(timeout=ESPERA_SIPREM * 1000)
                aviso = norm(page.locator("body").inner_text())
                if "ELIMINAR " + norm(desc) not in aviso:
                    clic(visible('button:has-text("No, Cancelar")').first)
                    raise RuntimeError("el aviso no nombra este material; se canceló sin borrar")
                if probar:
                    clic(visible('button:has-text("No, Cancelar")').first)
                    page.wait_for_timeout(400)
                    return f"PRUEBA OK: llegó hasta eliminar {cant} x {desc} y se canceló (no se cambió)"
                paso = "dar 'Si, Eliminar'"
                conocidas = list(context.pages)
                clic(si.first)
            except RuntimeError as e:
                raise RuntimeError(f"en el paso '{paso}': {e}")
            except Exception as e:
                raise RuntimeError(f"en el paso '{paso}': {str(e).splitlines()[0][:90]}")

            # Confirmar que se borró (la página recarga y hay que tocar la pestaña otra vez)
            borrado, limite = False, time.time() + ESPERA_SIPREM * 2
            while time.time() < limite and not borrado:
                page.wait_for_timeout(500)
                try:
                    if seguir_pestana_nueva(conocidas):
                        esperar_tabla_mat(ESPERA_SIPREM)
                    if visible('button:has-text("Si, Eliminar")').count():
                        continue
                    if not filas_mat().count():
                        tocar_pestana("Materiales Instalados")
                        page.wait_for_timeout(1200)
                    if visible('text=Materiales Instalados').count() and (filas_mat().count() or
                            visible('text=No se encontraron resultados').count()):
                        if len(leer_mat(ref)) < antes:        # dos lecturas iguales, para no confundir una carga a medias
                            page.wait_for_timeout(1500)
                            borrado = bool(filas_mat().count() or visible('text=No se encontraron resultados').count()) \
                                and len(leer_mat(ref)) < antes
                        else:
                            page.wait_for_timeout(1500)
                except Exception:
                    pass
            if not borrado:
                alto["mat"] = f"un eliminar sin confirmar en la orden {c['orden']}"
                return "REVISAR A MANO: se dio eliminar pero el material sigue en la tabla (no se volvió a crear nada)"

            # Volver a crear: MISMA referencia y MISMA cantidad, con el cobro correcto (hasta 3 intentos)
            ultimo = ""
            for intento in range(3):
                try:
                    conocidas = list(context.pages)
                    if not any(num(f[0]) == num(cant) and f[2] == quiero for f in leer_mat(ref)):
                        crear_material(ref, cant, texto)
                    limite = time.time() + ESPERA_SIPREM * 2
                    while time.time() < limite:
                        page.wait_for_timeout(500)
                        try:
                            if seguir_pestana_nueva(conocidas):
                                esperar_tabla_mat(ESPERA_SIPREM)
                            if visible('text=NUEVO MATERIAL INSTALADO').count():
                                continue
                            if not filas_mat().count():
                                tocar_pestana("Materiales Instalados")
                                page.wait_for_timeout(1200)
                            if any(num(f[0]) == num(cant) and f[2] == quiero for f in leer_mat(ref)):
                                return f"CAMBIADO a {quiero} y validado (borrado y creado de nuevo: {cant} x {desc})"
                        except Exception:
                            pass
                    ultimo = "no apareció en la tabla después de AGREGAR"
                except Exception as e:
                    ultimo = str(e).splitlines()[0][:100]
                try:
                    cerrar_modal()
                except Exception:
                    pass
            alto["mat"] = f"un borrado sin recrear en la orden {c['orden']}"
            aviso_grave = (f"ATENCIÓN: BORRADO Y NO RECREADO. Crear a mano en la orden {c['orden']}: "
                           f"referencia {ref}, cantidad {cant}, Cobrable {texto} ({desc}). Motivo: {ultimo}")
            print("\n" + "!" * 100 + "\n" + aviso_grave + "\n" + "!" * 100 + "\n")
            return aviso_grave

        principal = page

        def abrir_orden(orden):
            """Filtra la orden y abre VER. Devuelve False si la orden no está en ventana."""
            nonlocal page
            for extra in context.pages:               # cierra pestañas que hayan quedado abiertas
                if extra is not principal:
                    try:
                        extra.close()
                    except Exception:
                        pass
            page = principal
            campo = visible('xpath=//*[contains(normalize-space(text()),"# Orden")]/following::input[1]')
            if not campo.count():                     # solo recarga la ventana si no está ya en ella
                page.goto(url_ventana)
                page.wait_for_load_state("domcontentloaded")
            campo.first.fill(orden)
            visible('button:has-text("Filtrar"), a:has-text("Filtrar")').first.click()
            fila = page.locator("tr").filter(has=page.locator("td", has_text=re.compile(rf"^\s*{orden}\s*$")))
            try:
                page.wait_for_load_state("networkidle", timeout=ESPERA_SIPREM * 1000)   # termina la consulta
            except Exception:
                pass
            try:
                fila.first.wait_for(timeout=8_000)
            except Exception:
                # Solo es "fuera de ventana" si SIPREM respondió que no hay resultados
                if visible('text=No se encontraron resultados').count():
                    return False
                raise RuntimeError("el filtro de la Ventana de Auditorías no respondió")
            fila.first.locator('button:has-text("VER"), a:has-text("VER")').first.click()
            # La orden puede abrir en la misma pestaña o en una nueva: se busca en todas
            limite = time.time() + ESPERA_SIPREM
            while time.time() < limite:
                for pg in reversed(context.pages):
                    try:
                        if pg.locator('text=Mano de Obras').locator("visible=true").count():
                            page = pg
                            try:
                                page.wait_for_load_state("networkidle", timeout=ESPERA_SIPREM * 1000)
                            except Exception:
                                pass
                            return True
                    except Exception:
                        pass                          # esa pestaña está cargando
                principal.wait_for_timeout(400)
            raise RuntimeError("SIPREM no abrió la orden al dar VER (no cargó la pantalla del acta)")

        for n, (orden, lista) in enumerate(por_orden.items(), 1):
            print(f"  [{n}/{len(por_orden)}] Orden {orden}")
            try:
                try:
                    abierta = abrir_orden(orden)
                except Exception as e1:               # un reintento: recarga la ventana y vuelve a abrir
                    print(f"    (no abrió a la primera: {str(e1).splitlines()[0][:80]}; reintento)")
                    principal.goto(url_ventana)
                    principal.wait_for_load_state("domcontentloaded")
                    abierta = abrir_orden(orden)
                if not abierta:
                    for c in lista:
                        anotar(c, TXT_FUERA, "ORDEN")
                    guardar_historial()
                    continue
                for c in sorted(lista, key=lambda x: x.get("tipo") == "mat"):   # primero manos de obra
                    try:
                        estado = cambiar_material(c) if c.get("tipo") == "mat" else cambiar(c)
                        anotar(c, estado, "CODIGO" if estado == TXT_FUERA else "")
                    except Exception as e:
                        anotar(c, "ERROR: " + str(e).splitlines()[0][:150])
                        try:
                            os.makedirs(dir_errores, exist_ok=True)
                            base = os.path.join(dir_errores, "ultimo_error")
                            with open(base + ".html", "w", encoding="utf-8") as f:
                                f.write(page.content())
                            page.screenshot(path=base + ".png", full_page=True)
                            print(f"      (captura del error: {base}.png)")
                        except Exception:
                            pass
                        try:
                            page.keyboard.press("Escape")
                            cerrar_modal()
                        except Exception:
                            pass
            except Exception as e:
                for c in lista:
                    if not any(i["Orden"] == c["orden"] and i["Código"] == c["av"] for i in informe):
                        anotar(c, "ERROR: " + str(e).splitlines()[0][:150])
            guardar_historial()                   # queda guardado aunque se cierre la ventana
        _SESION["estado"] = context.storage_state()
        browser.close()

    guardar_historial()
    if not probar and informe:
        if avisado["ya"]:
            print(f"AVISO: los cambios de esta corrida NO quedaron en {ARCHIVO_CAMBIOS} (estaba abierto).")
        else:
            print(f"Reporte de esta corrida: {ruta_corrida}")
            print(f"Historial acumulado:     {ruta_hist}")
    df = pd.DataFrame(informe)
    cambiados = int(df["Estado"].str.startswith("CAMBIADO").sum()) if len(df) else 0
    fuera = int(df["Estado"].str.startswith(TXT_FUERA).sum()) if len(df) else 0
    print(f"Cobros: {cambiados} cambiados, {fuera} sin cambiar porque se fueron de ventana, "
          f"{len(df) - cambiados - fuera} con otro estado (ver arriba)")


def descargar_siprem():
    """Entra a SipremSOL y baja mano de obra y consumo de materiales (mismas fechas)."""
    import os, sys, time, shutil, zipfile
    from datetime import date, timedelta
    from pathlib import Path

    # ══════════════════════════════════════════════════════════════
    # 2. LÓGICA DE FECHAS
    # ══════════════════════════════════════════════════════════════
    # Festivos Colombia (agrega los que necesites)
    FESTIVOS = {
        # 2026
        date(2026,  1,  1), date(2026,  1, 12), date(2026,  3, 23),
        date(2026,  4,  2), date(2026,  4,  3), date(2026,  5,  1),
        date(2026,  5, 18), date(2026,  6,  8), date(2026,  6, 15),
        date(2026,  6, 29), date(2026,  7,  3), date(2026,  7, 20),
        date(2026,  8,  7), date(2026,  8, 17), date(2026, 10, 12),
        date(2026, 11,  2), date(2026, 11, 16), date(2026, 12,  8),
        date(2026, 12, 25),
        # 2027
        date(2027,  1,  1), date(2027,  1, 11), date(2027,  3, 22),
        date(2027,  4,  1), date(2027,  5,  1), date(2027,  5, 17),
        date(2027,  5, 31), date(2027,  6,  7), date(2027,  6, 28),
        date(2027,  7,  5), date(2027,  7, 20), date(2027,  8,  7),
        date(2027,  8, 16), date(2027, 10, 18), date(2027, 11,  1),
        date(2027, 11, 15), date(2027, 12,  8), date(2027, 12, 25),
    }

    def es_no_laborable(d: date) -> bool:
        """Domingo o festivo."""
        return d.weekday() == 6 or d in FESTIVOS

    def calcular_rango() -> tuple[date, date]:
        """Hasta = hoy. Desde = ultimo dia laborado antes de hoy
        (se devuelve saltando domingos y festivos; el sabado cuenta como laborado)."""
        hasta = date.today()
        desde = hasta - timedelta(days=1)
        while es_no_laborable(desde):
            desde -= timedelta(days=1)
        return desde, hasta

    DESDE, HASTA = calcular_rango()
    print(f"Rango: {DESDE.strftime('%d/%m/%Y')} → {HASTA.strftime('%d/%m/%Y')}")

    # ══════════════════════════════════════════════════════════════
    # 3. DESTINO
    # ══════════════════════════════════════════════════════════════
    BASE = Path(DIR_BASE)
    DESTINO_MO  = BASE / "MANO DE OBRA"
    DESTINO_MAT = BASE / "MATERIALES"
    for d in (DESTINO_MO, DESTINO_MAT):
        d.mkdir(parents=True, exist_ok=True)

    # ══════════════════════════════════════════════════════════════
    # 4. PLAYWRIGHT
    # ══════════════════════════════════════════════════════════════
    try:
        from playwright.sync_api import sync_playwright
    except ImportError:
        sys.exit("Instala playwright:\n  pip install playwright\n  playwright install chromium")

    URL_MO    = "https://www.sipremsol.co/index.php?opcion=Consultas&accion=ManoObra"

    with sync_playwright() as p:
        browser = p.chromium.launch(headless=EN_NUBE)
        context = browser.new_context(accept_downloads=True)
        page    = context.new_page()

        siprem_entrar(page)

        def descargar(titulo, texto_menu, carpeta, url=None):
            """Abre la consulta, pone Desde/Hasta, da Descargar y guarda en carpeta."""
            print(f"\n{titulo}...")
            if not url:
                # Toma el enlace del menu Consultas por su texto
                # el nombre del menú cambió en la versión nueva ("Consumo de Materiales", sin "Consulta")
                enlace = page.locator(f'a:has-text("{texto_menu}"), a:has-text("{texto_menu.replace("Consulta ", "")}")')
                if not enlace.count():
                    page.goto(URL_LOGIN + "?opcion=Inicio")
                    page.wait_for_load_state("domcontentloaded")
                    enlace = page.locator(f'a:has-text("{texto_menu}"), a:has-text("{texto_menu.replace("Consulta ", "")}")')
                href = enlace.first.get_attribute("href", timeout=10_000) if enlace.count() else None
                if not href:
                    raise RuntimeError(f"No se encontro en el menu: {texto_menu}")
                url = href if href.startswith("http") else "https://www.sipremsol.co/" + href.lstrip("/")
            page.goto(url)
            page.wait_for_load_state("domcontentloaded")

            fechas = page.locator('input[type="date"]')
            if fechas.count() < 2:
                raise RuntimeError(f"La pantalla de {titulo} no tiene los dos campos de fecha (URL: {page.url})")
            fechas.nth(0).fill(DESDE.strftime("%Y-%m-%d"))
            fechas.nth(1).fill(HASTA.strftime("%Y-%m-%d"))

            # la descarga puede llegar en esta pestaña o en una que SIPREM abra aparte
            llegadas = []
            def _llego(d):
                llegadas.append(d)
            page.on("download", _llego)
            context.on("page", lambda pg: pg.on("download", _llego))
            red = []                                     # lo que responde SIPREM después del clic (para diagnosticar)
            archivo_resp = []                            # la respuesta que trae el archivo (Excel/zip/csv)
            def _resp(r):
                try:
                    h = (r.headers.get("content-type", "") + " " + r.headers.get("content-disposition", "")).lower()
                    if any(t in h for t in ("attachment", "spreadsheet", "excel", "zip", "csv", "octet-stream")):
                        archivo_resp.append(r)
                    if "ajax_Estadisticas" in r.url:
                        return                               # las notificaciones de SIPREM no importan
                    red.append(f"{r.status} {r.headers.get('content-type','')[:40]} {r.headers.get('content-disposition','')[:60]} {r.url}")
                except Exception:
                    pass
            context.on("response", _resp)              # todas las pestañas, también las que abra SIPREM
            page.click('button:has-text("Descargar"), input[value="Descargar"], a:has-text("Descargar")')
            espera = 360 if "materiales" in titulo.lower() else 90
            limite = time.time() + espera               # el de materiales es más pesado
            while not llegadas and not archivo_resp and time.time() < limite:
                page.wait_for_timeout(1000)
            if not llegadas and archivo_resp:
                page.wait_for_timeout(3000)                 # por si el navegador alcanza a entregarlo como descarga
            if not llegadas and archivo_resp:
                # SIPREM mandó el archivo como respuesta del formulario: se toma esa respuesta tal cual
                r = archivo_resp[-1]
                cd = r.headers.get("content-disposition", "")
                m = re.search(r'filename="?([^";]+)', cd)
                nombre_r = m.group(1) if m else f"{titulo.replace(' ', '_')}_{DESDE}_{HASTA}.xlsx"
                contenido = None
                try:
                    contenido = r.body()
                except Exception:
                    req = r.request                      # no se pudo leer: se repite la misma petición
                    print(f"  Se repite la petición {req.method} de {titulo}...")
                    if req.method == "POST":
                        resp2 = context.request.post(req.url, data=req.post_data, timeout=600_000,
                                                     headers={"content-type": req.headers.get("content-type", "application/x-www-form-urlencoded")})
                    else:
                        resp2 = context.request.get(req.url, timeout=600_000)
                    contenido = resp2.body()
                destino = carpeta / nombre_r
                destino.write_bytes(contenido)
                print(f"  Tomado de la respuesta de SIPREM: {nombre_r} ({len(contenido) // 1024} KB, empieza con {contenido[:8]!r})")
                class _D:
                    suggested_filename = destino.name
                    def save_as(self, ruta):
                        if str(ruta) != str(destino):
                            shutil.copy(destino, ruta)
                llegadas.append(_D())
            if not llegadas:
                print(f"  Pestañas abiertas: {[pg.url[:100] for pg in context.pages]}")
                try:
                    os.makedirs(os.path.join(DIR_BASE, "ERRORES"), exist_ok=True)
                    for i, pg in enumerate(context.pages):
                        pg.screenshot(path=os.path.join(DIR_BASE, "ERRORES", f"descarga_{titulo.replace(' ', '_')}_{i}.png"), full_page=True)
                except Exception:
                    pass
                print("  Lo que respondió SIPREM después del clic:")
                for x in red[-25:]:
                    print("    " + x)
                raise RuntimeError(f"SIPREM no entregó el archivo de {titulo} en {espera} segundos (captura en ERRORES)")
            download = llegadas[0]
            print(f"  Llegó en {int(time.time() - (limite - espera))} segundos")
            nombre = download.suggested_filename or f"{titulo}_{DESDE}_{HASTA}.xlsx"
            destino = carpeta / nombre
            download.save_as(str(destino))
            print(f"  Guardado: {destino}")
            # Si llego comprimido: saca el Excel y borra el .zip
            nuevos = {destino.name}
            if destino.suffix.lower() == ".zip":
                nuevos = set()
                with zipfile.ZipFile(destino) as z:
                    for item in z.infolist():
                        nombre_item = Path(item.filename).name
                        if item.is_dir() or not nombre_item:
                            continue
                        with z.open(item) as origen, open(carpeta / nombre_item, "wb") as salida:
                            shutil.copyfileobj(origen, salida)
                        nuevos.add(nombre_item)
                        print(f"  Descomprimido: {nombre_item}")
                if not nuevos:
                    raise RuntimeError("El .zip llego vacio; se deja sin tocar")
                destino.unlink()

            # Deja solo lo nuevo: borra los reportes anteriores de la carpeta
            for viejo in carpeta.iterdir():
                if (viejo.is_file() and viejo.name not in nuevos
                        and viejo.suffix.lower() in (".zip", ".xlsx", ".xls", ".csv")):
                    try:
                        viejo.unlink()
                        print(f"  Borrado el anterior: {viejo.name}")
                    except OSError as e:
                        print(f"  No se pudo borrar {viejo.name}: {e}")

        errores = []
        for args in [
            ("Mano de obra", "Consulta de Mano de Obra", DESTINO_MO, URL_MO),
            ("Consumo de materiales", "Consulta Consumo de Materiales", DESTINO_MAT, None),
        ]:
            try:
                descargar(*args)
            except Exception as e:
                errores.append(args[0])
                print(f"  ERROR en {args[0]}: {e}")

        _SESION["estado"] = context.storage_state()   # se reutiliza para bajar las actas
        time.sleep(2)
        browser.close()

    if errores:
        sys.exit("\nTermino con errores en: " + ", ".join(errores))
    print("\nDescargas listas.")


def cambios_material_desde_resultado():
    """Materiales mal cobrados según la hoja 'Materiales' del último resultado: T02 pasa a SI y
    T01/T03/T04 pasan a NO. No incluye medidores ni nada con serie, ni sellos ni bolsas."""
    archivos = [f for f in glob.glob(os.path.join(DIR_RESULTADO, "resultado*.xlsx"))
                if not os.path.basename(f).startswith("~")]
    if not archivos:
        return []
    df = pd.read_excel(max(archivos, key=os.path.getmtime), sheet_name="Materiales", dtype=str).fillna("")
    falta = [c for c in ("Orden", "Código", "Descripción", "Cantidad", "Detalle") if c not in df.columns]
    if falta:
        print(f"AVISO: la hoja 'Materiales' no trae {falta}; no se corrigen materiales.")
        return []
    cambios, vistos, saltados = [], set(), 0
    for _, r in df.iterrows():
        det = r["Detalle"]
        if re.search(r"(^|\n)T02\b", det):
            nuevo = "SI"
        elif re.search(r"(^|\n)T0[134]\b", det):
            nuevo = "NO"
        else:
            continue
        orden, ref, desc = clave(r["Orden"]), clave(r["Código"]), str(r["Descripción"]).strip()
        tipo = tipo_material(desc)
        serie = norm(r.get("Serie", ""))
        if tipo in ("medidor", "sello", "sello_transp", "bolsa") or (serie and serie not in ("NO APLICA", "N/A", "0", "NAN")):
            saltados += 1                         # medidores, sellos, bolsas y todo lo que lleva serie no se toca
            continue
        if not orden.isdigit() or not re.fullmatch(r"\d{5,}", ref):
            continue
        cant = clave(r["Cantidad"])
        if (orden, ref, cant) in vistos:
            continue
        vistos.add((orden, ref, cant))
        cambios.append({"orden": orden, "av": ref, "ref": ref, "cant": cant, "a": nuevo, "tipo": "mat",
                        "desc": f"[MATERIAL x{cant}] {desc}"})
    print(f"Materiales por corregir en SIPREM: {len(cambios)} en {len({c['orden'] for c in cambios})} órdenes "
          f"({saltados} no se tocan: medidores, sellos, bolsas o con serie)")
    return cambios


# ===================== ANOMALÍAS DEL ACTA (PDF en ORDENES) =====================
# Anomalías sin costo: si la orden SOLO trae estas, no se cobra (campaña). Con otra que sí cobra, se cobra.
# OTROS: se lee la sub-anomalía. Las de esta lista SÍ cobran (anomalía 17); las demás de OTROS quedan como 16 (sin costo).
OTROS_SIN_COBRO = [r"limite de propiedad", r"no registrado en (el )?sgc"]   # las únicas de OTROS que no cobran
ANOMALIAS_SIN_COSTO = {1: "Cambio de uso", 12: "Equipo no adecuado (avance tecnológico)",
                       13: "Medidor no registrado en SGC", 16: "Equipo dentro del límite de propiedad (otros)"}
_CAT_ANOM = [
    (14, r"servicio directo sin medidor"), (9, r"servicio directo sin facturacion"),
    (1, r"cambio de uso|cambio uso de tarifa|cambio de tarifa"), (2, r"reconexion no autorizada"),
    (3, r"conexiones electricas alteradas"), (4, r"equipo de medida adulterado"),
    (6, r"acometida fraudulenta"), (7, r"devolucion de lectura"), (8, r"carga superior"),
    (10, r"alteracion (de la )?posicion"), (11, r"dano o retiro"),
    (12, r"equipo no adecuado|no cumple norma|avance tecnologico"),
    (13, r"medidor no registrado|no registrado en (el )?sgc"), (16, r"^otros\b"),
]


def _pypdf():
    try:
        import pypdf
        return pypdf
    except ImportError:
        print("Instalando pypdf para leer las actas (solo la primera vez)...")
        try:
            subprocess.run([sys.executable, "-m", "pip", "install", "--quiet", "--disable-pip-version-check", "pypdf"], check=True)
            import pypdf
            return pypdf
        except Exception as e:
            print(f"AVISO: no pude instalar pypdf ({e}); no se leen anomalías de las actas.")
            return None




_ACTA_CACHE = {}
COLS_ACTA = ["IRREGULARIDAD", "TIPO DE IRRE", "OBSERVACION IRREGULARIDAD",
             "CONEXIONES", "PRUEBAS PUENTES", "CONTINUIDAD", "DISPLAY", "ESTADO DEL INTEGRADOR",
             "REQUIERE REV. DE LABORATORIO", "GIRO NORMAL", "HAY ROZAMIENTO", "MEDIDOR SE FRENA",
             "MEDIDOR ENCONTRADO"]
COLS_VALIDACION = ["APLICA PARE", "SE NECESITA VIDEO", "LO SUBIÓ AL APLICATIVO", "APOYO CARRO CANASTA",
                   "NOVEDAD IRREGULARIDAD"]
ANOMALIAS_CON_VIDEO = {3, 5, 6, 9, 15}
SUBTIPOS_CON_VIDEO = ["bobina aislada", "disco frenado", "registra sin carga", "no integra",
                      "led de impulsos en mal estado", "puente interno"]
CAMPANA_TO = {"TO253", "TO256", "TO279", "TO280", "TO283"}
TO_SIN_COBRO = {"TO280", "TO826", "TO836"}       # no se cobra (MO ni material) salvo estrato 4+ con irregularidad
ANOMALIAS_CAMBIO_MEDIDOR = {4, 5, 7, 11, 12}     # cada vez que se reportan hay que cambiar el medidor
_CAT_TITULO = re.compile(r"(?:^|(?<=\s))([A-ZÁÉÍÓÚÑ][A-ZÁÉÍÓÚÑ ,/.()]{2,}?)\s+-(?=\s|$)")
SEP = " | "                                      # separa las anomalías cuando el acta trae varias


def leer_acta(orden):
    """Lee ORDENES/<orden>.pdf. Devuelve un dict con las columnas de COLS_ACTA y 'anomalias'
    (set de números), o None si no hay PDF o no se pudo leer.
    Si el acta trae varias anomalías, IRREGULARIDAD, TIPO DE IRRE y OBSERVACION van en el mismo
    orden separadas por ' | ' (la 1ª de cada columna es la misma anomalía)."""
    if orden in _ACTA_CACHE:
        return _ACTA_CACHE[orden]
    ruta = os.path.join(DIR_ORDENES, f"{orden}.pdf")
    res = None
    pypdf = _pypdf() if os.path.exists(ruta) else None
    if pypdf:
        try:
            pag = pypdf.PdfReader(ruta).pages
            res = {c: "" for c in COLS_ACTA}
            res["anomalias"] = set()
            texto, partes = "", []
            for i in range(min(2, len(pag))):
                texto += "\n" + (pag[i].extract_text(
                    visitor_text=lambda t, cm, tm, fd, fs: partes.append((tm[4], tm[5], t.strip())) if t.strip() else None) or "")

            # --- Pruebas de funcionamiento del medidor (fila debajo de los títulos) ---
            m = re.search(r"CONEXIONES PRUEBAS PUENTES CONTINUIDAD DISPLAY ESTADO DEL INTEGRADOR[^\n]*\n([^\n]*)", texto)
            if m and not m.group(1).strip().startswith("CENSO"):
                vals = re.findall(r"NO CONFORME|NO APLICA|NO REGISTRA|[A-ZÁÉÍÓÚÑ/]+", m.group(1).upper())
                for col, v in zip(["CONEXIONES", "PRUEBAS PUENTES", "CONTINUIDAD", "DISPLAY",
                                   "ESTADO DEL INTEGRADOR", "REQUIERE REV. DE LABORATORIO"], vals):
                    res[col] = v
            for col in ("GIRO NORMAL", "HAY ROZAMIENTO", "MEDIDOR SE FRENA"):
                m = re.search(col + r"\s+(SI|NO|NA)\b", texto)
                if m:
                    res[col] = m.group(1)
            # Predio (Ocupado / Desocupado) y censo de carga (TOTAL CENSO x KW, o "CENSO: x Kw" en el comentario)
            m = re.search(r"PREDIO:\s*(Desocupado|Ocupado)", texto, re.I)
            res["PREDIO"] = m.group(1).upper() if m else ""
            m = re.search(r"PREDIO:\s*(?:Desocupado|Ocupado)\s*-\s*(Con|Sin)\s+energ", texto, re.I)
            res["ENERGIA"] = m.group(1).upper() if m else ""
            kw = [float(x.replace(",", ".")) for x in re.findall(r"TOTAL CENSO\s*([\d.,]+)\s*KW", texto, re.I)]
            kw += [float(x.replace(",", ".")) for x in re.findall(r"CENSO:\s*([\d.,]+)\s*K", texto, re.I) if re.match(r"^\d+([.,]\d+)?$", x)]
            res["CENSO KW"] = max(kw) if kw else 0.0
            ic = texto.find("PREDIO:")
            coment = texto[ic: texto.find("Lecturas registradas", ic) if texto.find("Lecturas registradas", ic) > 0 else ic + 2500] if ic >= 0 else ""
            _c = re.sub(r"\s+", "", coment)
            # censo no hecho pero justificado: "no se puede/pudo realizar censo por/porque/ya que <motivo>"
            _t = re.sub(r"\s+", " ", coment)
            _m = re.search(r"(no\s+(se\s+)?(realiz\w*|hizo|hace)\s+(el\s+)?censo|no\s+(se\s+)?(pudo|puede|fue\s+posible|es\s+posible|permit\w*|deja\w*)\s+(realizar|hacer|tomar)?\s*(el\s+)?censo|censo\s*:?\s*no\s+(posible|se\s+pudo|realizad\w*))", _t, re.I)
            res["CENSO NO HECHO"] = bool(_m)
            res["CENSO JUSTIFICADO"] = bool(_m and re.search(r"\b(por|porque|ya\s+que|debido|pues|motivo)\b\s*\w{2,}", _t[_m.end():_m.end() + 120], re.I))
            # Consumo proyectado: los técnicos lo escriben de muchas formas ("consumo proyectado por censo de 211kwh",
            # "censo proyectado dando 866", "proyectado 445Kw", "182kwh consumo proyectado", con errores como
            # "proyetado", "proyecto", "protectado"). Debe dar censo (kW) x 720 h x 0.3 (residencial) o x 0.5 (comercial).
            _t2 = re.sub(r"\s+", " ", coment)
            _mp = list(re.finditer(r"pro[yjt]?e?c?t(ad[oa]|o\b)|proyet\w*", _t2, re.I))
            res["PROYECTADO"] = bool(_mp)
            # Lo que escribió el técnico contradice lo seleccionado (predio ocupado/desocupado, con/sin energía)
            # el comentario libre del técnico arranca después de "... CT: xxx MT: xxx,"
            # y también lo que a veces escriben entre "ATENDIÓ: xxx;" y "VM:"
            _mm = re.search(r"MT:\s*[^,]*,", _t2)
            _lib = _t2[_mm.end():] if _mm else re.sub(r"^PREDIO:[^;]*;", "", _t2, count=1)
            _ma = re.search(r"ATENDI[ÓO]:[^;]*;(.*?)VM:", _t2, re.I)
            if _ma:
                _lib = _ma.group(1) + " " + _lib
            contra = []
            dice_des = re.search(r"desocupad", _lib, re.I)
            dice_ocu = re.search(r"(?<!des)(?<!de)ocupad", _lib, re.I)
            if res["PREDIO"] == "OCUPADO" and dice_des and not dice_ocu:
                contra.append("seleccionó predio OCUPADO y en el comentario dice DESOCUPADO")
            if res["PREDIO"] == "DESOCUPADO" and dice_ocu and not dice_des:
                contra.append("seleccionó predio DESOCUPADO y en el comentario dice OCUPADO")
            dice_sin = re.search(r"sin\s+(servicio\s+de\s+)?energ", _lib, re.I)
            dice_con = re.search(r"con\s+energ", _lib, re.I)
            if res["ENERGIA"] == "CON" and dice_sin and not dice_con:
                contra.append("seleccionó CON energía y en el comentario dice SIN energía")
            if res["ENERGIA"] == "SIN" and dice_con and not dice_sin:
                contra.append("seleccionó SIN energía y en el comentario dice CON energía")
            res["COMENTARIO CONTRADICE"] = "; ".join(contra)
            # Material retirado: solo importan medidor, caja y acometida. Si retiran alguno, el comentario
            # tiene que decir su paradero (laboratorio, bodega, custodia, almacén, se deja al usuario...).
            ret = set()
            i_r = texto.find("MATERIAL RETIRADO")
            if i_r >= 0:
                f_r = texto.find("MATERIAL SERIADO", i_r)
                seg = re.sub(r"\s+", " ", texto[i_r: f_r if f_r > 0 else i_r + 1500]).upper()
                for mr in re.finditer(r"\d+ \d{5,7} (.+?) -?\d+(?:[.,]\d+)? (SI|NO)\b", seg):
                    desc = mr.group(1)
                    if re.search(r"\bT[1-4]\b|CICL[OÓ]N", desc):
                        ret.add("medidor")
                    elif desc.startswith("CAJA"):
                        ret.add("caja")
                    elif re.search(r"ACOMETIDA|CABLE|ALAMBRE|\b\d\s?X\s?\d+(\s?\+\s?\d+)?\b", desc):
                        ret.add("acometida")
            res["RETIRADO"] = ", ".join(sorted(ret))
            res["_COMENTARIO_LIBRE"] = _lib
            # sin medidor registrado al llegar: "VM: MEDIDOR # LECTURA: ..." sin número de medidor
            res["SIN MEDIDOR INICIAL"] = bool(re.search(r"MEDIDOR\s*#\s*(LECTURA|,|$)", _t2, re.I))
            res["RETIRADO SIN PARADERO"] = bool(ret) and not re.search(
                r"laborat|bodega|custodia|almac[eé]n|bolsa|\bBM[GP]\d|enviad|se\s+(lo\s+)?lleva|se\s+traslad|"
                r"(se\s+deja|queda|entrega)\w*\s+(en\s+)?(poder|custodia|manos)\s+del?\s+(usuario|cliente)",
                _lib, re.I)
            res["PROYECTADO KWH"] = ""
            res["PROYECTADO CUADRA"] = False
            res["PROYECTADO MAL ESCRITO"] = False
            if _mp:
                esperado = res["CENSO KW"] * 216
                nums = []
                for m_ in _mp:
                    ventana = _t2[max(0, m_.start() - 45): m_.end() + 110]
                    nums += [float(x.replace(" ", "").replace(",", ".")) for x in re.findall(r"(\d+(?:\s?[.,]\d+)?)", ventana)]
                nums = [n for n in nums if n > 0]
                if nums:
                    # residencial: kW x 720 x 0.3 (= x216); comercial: kW x 720 x 0.5 (= x360). Se acepta entre x160 y x450.
                    kw_ = res["CENSO KW"]
                    buenos = [n for n in nums if kw_ and 160 * kw_ <= n <= 450 * kw_]
                    mejor = buenos[0] if buenos else (min(nums, key=lambda n: abs(n - esperado)) if esperado else max(nums))
                    res["PROYECTADO KWH"] = mejor
                    res["PROYECTADO CUADRA"] = bool(buenos)
                    res["_PROY_NUMS"] = nums
                    # ¿Está bien escrito? Debe llevar la unidad kWh pegada al número, sin "mil", y una cifra lógica (10 a 20.000).
                    unidad, con_mil = "", False
                    for m_ in _mp:
                        ventana = _t2[max(0, m_.start() - 45): m_.end() + 110]
                        for mn in re.finditer(r"(\d+(?:\s?[.,]\d+)?)\s*(mil\b)?\s*(k\s?w\s?h|kw\s?[/-]\s?h|kilovatios?\s+hora|kw|w)?", ventana, re.I):
                            try:
                                v_ = float(mn.group(1).replace(" ", "").replace(",", "."))
                            except ValueError:
                                continue
                            if v_ == mejor:
                                unidad = re.sub(r"\s", "", (mn.group(3) or "")).lower()
                                con_mil = bool(mn.group(2))
                                break
                        if unidad or con_mil:
                            break
                    res["PROYECTADO MAL ESCRITO"] = (con_mil or not re.match(r"kwh|kw[/-]h|kilovatio", unidad)
                                                    or not 10 <= mejor <= 20000)
            m = re.search(r"Acta No\.?\s*(\d+)", texto)
            res["ACTA NO"] = m.group(1) if m else ""
            m = re.search(r"FECHA:\s*(\d{1,2}/\d{1,2}/\d{4}\s+\d{1,2}:\d{2}(?::\d{2})?)", texto)
            res["VS"] = m.group(1) if m else ""
            # Tipo de cliente / estrato: "... NIC RESIDENCIAL ; ESTRATO 1" antes de "USUARIO / CLIENTE"
            i = texto.find("TIPO CLIENTE")
            if i >= 0:
                tramo = texto[i + 12: texto.find("USUARIO / CLIENTE", i) if texto.find("USUARIO / CLIENTE", i) > 0 else i + 400]
                tc = re.findall(r"\b\d{4,}\s+([A-ZÁÉÍÓÚÑ][^\n\r]*)", tramo)
                tc = [t for t in tc if not re.match(r"TO\d", t)]
                if tc:
                    res["TIPO CLIENTE"] = re.sub(r"\s+", " ", tc[-1]).strip()
            # Datos del medidor encontrado: el 1er dato de la fila es el NUMERO (si no hay medidor, la fila
            # empieza por las fases, p. ej. "6 0 0")
            m = re.search(r"NUMERO MARCA T\. MEDIDOR[^\n]*\n([^\n]*)", texto)
            if m:
                prim = (m.group(1).split() or [""])[0].strip(" -")
                if len(prim) >= 4 and re.search(r"\d", prim) and not m.group(1).strip().startswith("SELLOS"):
                    res["MEDIDOR ENCONTRADO"] = prim

            # --- Irregularidad: izquierda = anomalía - tipo ; derecha = observación (una fila por anomalía) ---
            if texto.upper().find("IRREGULARIDAD OBSERVACION") < 0:
                res["IRREGULARIDAD"] = "SIN ANOMALÍA"
            else:
                # izquierda: cada anomalía empieza con "CATEGORÍA EN MAYÚSCULAS - Subtipo"; la categoría
                # puede partirse en 2 renglones. Derecha: observación, que va con la anomalía de su altura.
                anomalias, obs, dentro, x0, y0 = [], [], False, 0, 0
                for x, y, t in partes:
                    if t == "IRREGULARIDAD":
                        dentro = True
                        continue
                    if not dentro:
                        continue
                    if x > 0:
                        x0, y0 = x, y
                    if re.match(r"(MEDIDOR ENVIADO A LABORATORIO|NOTA:|VOLTAJES|AMPERAJE)", t):
                        break
                    if t == "OBSERVACION":
                        continue
                    if x0 >= 120:
                        obs.append((y0, t))
                        continue
                    ult = anomalias[-1] if anomalias else None
                    titulo_completo = ult is not None and " -" in (ult["cat"] + " ")
                    empieza_mayus = re.match(r"[A-ZÁÉÍÓÚÑ]{2,}\b", t) is not None
                    if ult is None or (empieza_mayus and titulo_completo):
                        anomalias.append({"y": y0, "cat": t + " ", "obs": ""})
                    else:
                        ult["cat"] += t + " "
                for a_ in anomalias:                      # separa "CATEGORÍA - Subtipo"
                    txt = re.sub(r"\s+", " ", a_["cat"]).strip()
                    mt = _CAT_TITULO.match(txt)
                    a_["cat"], a_["tipo"] = (mt.group(1).strip(), txt[mt.end():].strip(" -")) if mt else ("", txt)
                for y, t in obs:                          # observación -> anomalía cuyo renglón inicial está a esa altura o encima
                    dueña = [a_ for a_ in anomalias if a_["y"] >= y - 2]
                    (dueña[-1] if dueña else anomalias[0] if anomalias else {"obs": ""})["obs"] += " " + t
                limpia = lambda v: re.sub(r"\s+", " ", v).strip()
                if anomalias:
                    res["IRREGULARIDAD"] = SEP.join(limpia(a["cat"]) or "?" for a in anomalias)
                    res["TIPO DE IRRE"] = SEP.join(limpia(a["tipo"]) for a in anomalias)
                    res["OBSERVACION IRREGULARIDAD"] = SEP.join(limpia(a["obs"]) for a in anomalias)
                else:
                    res["IRREGULARIDAD"] = "SIN ANOMALÍA"
                for a in anomalias:
                    n = norm(a["cat"]).lower()
                    for num_a, pat in _CAT_ANOM:
                        if re.search(pat, n):
                            if num_a == 16 and not any(re.search(p_, norm(a.get("tipo", "")).lower())
                                                       for p_ in OTROS_SIN_COBRO):
                                num_a = 17               # OTROS con otra sub-anomalía: sí cobra
                            res["anomalias"].add(num_a)
                    if "servicio directo con medidor" in n:
                        res["anomalias"].add(15 if re.search(r"(?<!no )registra", norm(a["tipo"]).lower()) else 5)
            # Cambio de tarifa (anomalía 1): el proyectado va por 0.5 (kW x 720 x 0.5 = x360), no por 0.3
            kw_ = res.get("CENSO KW") or 0
            if 1 in res["anomalias"] and res.get("PROYECTADO") and kw_ and res.get("_PROY_NUMS"):
                res["PROYECTADO TARIFA"] = True
                res["PROYECTADO CUADRA"] = any(300 * kw_ <= n <= 450 * kw_ for n in res["_PROY_NUMS"])
        except Exception as e:
            print(f"  AVISO: no pude leer el acta {orden}.pdf ({str(e)[:60]})")
            res = None
    _ACTA_CACHE[orden] = res
    return res


def _n(t):
    return unicodedata.normalize("NFKD", str(t or "")).encode("ascii", "ignore").decode().lower()


def validar_acta(d):
    """Revisa que las pruebas del acta cuadren con las anomalías reportadas.
    Devuelve la lista de novedades (texto) encontradas."""
    nov = []
    if not d or d.get("IRREGULARIDAD") in ("", None):
        return nov
    tipos = _n(d.get("TIPO DE IRRE"))
    todo = tipos + " " + _n(d.get("OBSERVACION IRREGULARIDAD")) + " " + _n(d.get("IRREGULARIDAD"))
    anom = d.get("anomalias", set())
    ver = lambda col: d.get(col) or "VACÍO"

    # 6) DISPLAY
    display_malo = "display" in tipos or bool(re.search(
        r"display\W+(?:\w+\W+){0,4}?(dan|despar|desprog|segment|incomplet|apagad|no enciende|no prende|mal|borros"
        r"|ilegible|impide|quemad|partid|roto|no se ve|no muestra|no visualiza)", todo))
    # si el campo de la prueba viene VACÍO se deja pasar: solo se marcan los que están mal llenados
    if display_malo and d.get("DISPLAY") and d.get("DISPLAY") != "NO CONFORME":
        nov.append(f"Reporta display malo pero DISPLAY dice {ver('DISPLAY')} (debe ser NO CONFORME)")
    # medidor o bornera quemada: el display también se quema, NO CONFORME sin anomalía de display es válido
    quemado = bool(re.search(r"(medidor|bornera|borne)\W+(?:\w+\W+){0,3}?quemad|quemad\w*\W+(?:\w+\W+){0,3}?(medidor|bornera|borne)", todo))
    if d.get("DISPLAY") == "NO CONFORME" and not display_malo and not quemado:
        nov.append("DISPLAY dice NO CONFORME pero no reporta ninguna anomalía de display")

    # 7) CONEXIONES: anomalía 3 -> SIEMPRE NO CONFORME; anomalía 6 con NO CONFORME -> validar
    puente_int = bool(re.search(r"puente interno", todo))
    if 3 in anom and d.get("CONEXIONES") != "NO CONFORME":
        nov.append(f"Reporta anomalía 3 (conexiones eléctricas alteradas) pero CONEXIONES dice {ver('CONEXIONES')} "
                   "(debe ser NO CONFORME)")
    if puente_int and d.get("CONEXIONES") != "NO CONFORME":
        nov.append(f"Reporta puente interno en la bobina pero CONEXIONES dice {ver('CONEXIONES')} (debe ser NO CONFORME)")
    if puente_int and not re.search(r"error (en|de) la medida", tipos):
        nov.append("Reporta puente interno en la bobina pero no reporta 'Medidor presenta error en la medida'")
    if d.get("CONEXIONES") == "NO CONFORME" and 3 not in anom and not puente_int:
        if 6 in anom:
            nov.append("Validar conexiones: anomalía 6 (acometida) con CONEXIONES NO CONFORME")
        else:
            nov.append("CONEXIONES dice NO CONFORME pero no reporta la anomalía 3 (conexiones eléctricas alteradas)")

    # 8) GIRO NORMAL con disco malo / error en la medida
    disco_malo = bool(re.search(r"disco\W+(?:\w+\W+){0,3}?(frenad|doblad|corrid|pegad|no gira|mal|dan|rot)", todo))
    error_medida = bool(re.search(r"error (en|de) la medida|error alto|presenta error", todo))
    if disco_malo and d.get("GIRO NORMAL") == "SI":
        nov.append("Reporta disco malo (frenado/doblado/corrido) pero GIRO NORMAL dice SI")
    if d.get("GIRO NORMAL") == "NO" and not (disco_malo or error_medida):
        nov.append("GIRO NORMAL dice NO pero no reporta anomalía de disco ni de error en la medida")

    # 9) anomalía 14 (servicio directo sin medidor) y medidor retirado por particulares
    if 14 in anom:
        retirado = "retirado por particular" in todo
        num = d.get("MEDIDOR ENCONTRADO")
        if num and not retirado:
            nov.append(f"Servicio directo sin medidor pero en DATOS DEL MEDIDOR ENCONTRADO aparece el medidor {num}: "
                       "falta reportar 'Medidor retirado por particulares'")
        if not num and retirado:
            nov.append("Reporta 'Medidor retirado por particulares' pero el predio no tenía medidor "
                       "(DATOS DEL MEDIDOR ENCONTRADO sin número)")

    # 12) puente externo en bornera -> medidor presenta error en la medida
    if "puente externo" in todo and not re.search(r"error (en|de) la medida", tipos):
        nov.append("Reporta 'Puente externo en bornera' pero no reporta 'Medidor presenta error en la medida'")
    return nov


def necesita_video(d):
    """SÍ si el acta reporta una anomalía que exige video (3, 5, 6, 9, 15) o uno de los subtipos con video."""
    if not d:
        return ""
    if d.get("anomalias", set()) & ANOMALIAS_CON_VIDEO:
        return "SÍ"
    todo = _n(d.get("TIPO DE IRRE")) + " " + _n(d.get("IRREGULARIDAD"))
    return "SÍ" if any(x in todo for x in SUBTIPOS_CON_VIDEO) else "NO"


def aplica_pare(d, categoria):
    """PARE: anomalías de acometida fraudulenta/intervenida (6), línea directa en bornera, puente externo en
    bornera o servicio directo con medidor (5 y 15).
    SÍ: estrato 4 o más / comercial / industrial / oficial (todo lo que no sea estrato 1, 2 o 3) con anomalía PARE.
    VALIDAR: estrato 1, 2 o 3 con cambio de tarifa (anomalía 1) y anomalía PARE.  NO: lo demás."""
    if not d:
        return ""
    anom = d.get("anomalias", set())
    todo = _n(d.get("TIPO DE IRRE")) + " " + _n(d.get("IRREGULARIDAD")) + " " + _n(d.get("OBSERVACION IRREGULARIDAD"))
    pare = bool(anom & {5, 6, 15}) or "acometida fraudulenta" in todo or "acometida intervenida" in todo \
        or "acometida aerea intervenida" in todo or "acometida subterranea intervenida" in todo \
        or bool(re.search(r"linea directa en bornera|puente externo en bornera|servicio directo con medidor", todo))
    if not pare:
        return "NO"
    c = norm(categoria)
    m = re.search(r"ESTRATO\s*(\d+)", c)
    bajo = (m is not None and int(m.group(1)) <= 3) or bool(re.search(r"\bE\.\s*[123]\b", c))
    if not bajo:
        return "SÍ"
    return "VALIDAR" if 1 in anom else "NO"


def _lev(a, b, tope=3):
    """Distancia de edición (cuántas letras cambian) entre dos palabras, cortada en 'tope'."""
    if abs(len(a) - len(b)) > tope:
        return tope + 1
    prev = list(range(len(b) + 1))
    for i, ca in enumerate(a, 1):
        cur = [i]
        for j, cb in enumerate(b, 1):
            cur.append(min(prev[j] + 1, cur[j - 1] + 1, prev[j - 1] + (ca != cb)))
        prev = cur
    return prev[-1]


def _es_canasta(w):
    w = w[4:] if w.startswith("mini") and len(w) > 7 else w
    w = w.replace("k", "c")
    return len(w) >= 6 and w[0] == "c" and "s" in w and _lev(w.rstrip("s"), "canasta") <= 2


def _es_apoyo(w):
    return w in ("apollo", "aollo", "apolo", "apoio", "aoyo", "apoyos", "apollos", "ayollo") or \
        (4 <= len(w) <= 6 and w[0] == "a" and _lev(w, "apoyo", 2) <= 1 and w not in ("apoya", "abajo", "apto"))


def apoyo_canasta(texto):
    """SÍ: usaron canasta / carro canasta (aunque esté mal escrito).
    NO: el 'apoyo' es policivo / de vigilancia, o 'carro' es otra cosa (venta de carro...).
    REVISAR: dice apoyo sin aclarar de qué, o dice que se REQUIERE/NECESITA canasta (no que se usó).
    '' : no menciona nada de eso."""
    pal = re.findall(r"[a-z]+", _n(texto))
    hay_si = hay_rev = hay_no = False
    for i, w in enumerate(pal):
        antes, despues = pal[max(0, i - 4):i], pal[i + 1:i + 4]
        casi = len(w) in (5, 6) and w[0] in "ck" and (w == "casta" or _lev(w.rstrip("s"), "canasta") <= 2)
        if _es_canasta(w) or (casi and any(_es_apoyo(a) or a in ("carro", "caro", "carr") for a in antes[-2:])):
            if any(a in ("requiere", "requieren", "necesita", "necesitan", "solicita", "enviar", "falta",
                         "requerir", "necesario", "requerimiento", "disponibilidad", "no", "sin", "pendiente",
                         "programar", "espera", "esperar", "hubo") for a in antes):
                hay_rev = True
            else:
                hay_si = True
        elif _es_apoyo(w):
            sig = " ".join(despues)
            if re.search(r"polic|vigilan|seguridad|ejercito|militar|comunidad|lider|mantenimiento", sig):
                hay_no = True
            elif not any(_es_canasta(x) or x in ("carro", "caro") for x in despues):
                hay_rev = True
        elif w in ("carro", "caro") and not any(_es_canasta(x) for x in despues):
            if any(a in ("venta", "vende", "lavadero", "taller", "parqueadero", "persiguiendo", "mecanico")
                   for a in antes + despues):
                hay_no = True
            elif any(_es_apoyo(a) or a in ("usa", "uso", "utiliza", "utilizo", "con") for a in antes):
                hay_rev = True
    return "SÍ" if hay_si else "REVISAR" if hay_rev else "NO" if hay_no else ""


def anomalias_del_acta(orden):
    """Set de números de anomalía del acta (vacío si no hay anomalía). None si no hay PDF legible."""
    a = leer_acta(orden)
    return None if a is None else a["anomalias"]


# Columnas de fotos que llegaron a existir en resultados viejos: se borran al exportar (el Python ya no valida fotos)
COLS_FOTOS_VIEJAS = ["SERIAL MEDIDOR ENCONTRADO", "SERIAL MEDIDOR INSTALADO", "SERIAL BOLSA DE CUSTODIA",
                     "PAPELÓGRAFO NIC", "PAPELÓGRAFO OS", "PAPELÓGRAFO IRREGULARIDAD"]


def exportar_acta_al_resultado():
    """Agrega a la hoja Acciones del último resultado, después de 'Irregularidad AV341/AV342',
    lo leído en el acta (columnas de COLS_ACTA)."""
    from openpyxl import load_workbook
    archivos = [f for f in glob.glob(os.path.join(DIR_RESULTADO, "resultado*.xlsx"))
                if not os.path.basename(f).startswith("~")]
    if not archivos:
        return
    ruta = max(archivos, key=os.path.getmtime)
    try:
        wb = load_workbook(ruta)
    except Exception as e:
        print(f"AVISO: no pude abrir {os.path.basename(ruta)} para agregar los datos del acta ({str(e)[:60]})")
        return
    if "Acciones" not in wb.sheetnames:
        return
    ws = wb["Acciones"]
    enc = [str(c.value or "").strip() for c in ws[1]]
    if "Orden" not in enc or "Irregularidad AV341/AV342" not in enc:
        print("AVISO: la hoja Acciones no trae las columnas Orden / Irregularidad AV341/AV342.")
        return
    c_orden = enc.index("Orden") + 1
    c_obs = enc.index("Observación") + 1 if "Observación" in enc else None
    c_tipo = enc.index("Tipo Orden") + 1 if "Tipo Orden" in enc else None
    c_cat = enc.index("Categoría") + 1 if "Categoría" in enc else None
    c_mo = enc.index("Mano de obra") + 1 if "Mano de obra" in enc else None
    c_res = enc.index("Resultado") + 1 if "Resultado" in enc else None
    c_est = enc.index("Estado orden") + 1 if "Estado orden" in enc else None
    c_irr = enc.index("Irregularidad AV341/AV342") + 1
    c0 = enc.index("Irregularidad AV341/AV342") + 2
    # si ya había columnas del acta (de una corrida anterior), se quitan y se ponen de nuevo
    nuevas = COLS_ACTA + COLS_VALIDACION
    viejas = set(nuevas) | set(COLS_FOTOS_VIEJAS) | {"TIPO DE IRRE", "OBSERVACION IRREGULARIDAD", "REQUIERE REV. DE LABORATORIO"}
    n_viejas = 0
    while c0 + n_viejas - 1 < len(enc) and enc[c0 + n_viejas - 1] in viejas:
        n_viejas += 1
    if n_viejas:
        ws.delete_cols(c0, n_viejas)
    ws.insert_cols(c0, len(nuevas))
    corre = lambda c: c if c is None or c < c0 else c - n_viejas + len(nuevas)
    c_obs, c_tipo, c_cat, c_mo, c_res = corre(c_obs), corre(c_tipo), corre(c_cat), corre(c_mo), corre(c_res)
    c_est = corre(c_est)
    azul = PatternFill("solid", fgColor="BDD7EE")
    liberadas = []
    rojo = PatternFill("solid", fgColor="F8CBAD")
    for k, nombre in enumerate(nuevas):
        cel = ws.cell(row=1, column=c0 + k, value=nombre)
        cel.font = Font(bold=True)
        ancho = 45 if k < 3 else 70 if nombre == "NOVEDAD IRREGULARIDAD" else 16
        ws.column_dimensions[get_column_letter(c0 + k)].width = ancho
    leidas = sin = con_nov = canasta = n_pare = n_censo = n_proy = 0
    c_proc = next((corre(enc.index(x) + 1) for x in ("Tipo Proceso", "Proceso") if x in enc), None)
    c_mo = corre(enc.index("Mano de obra") + 1) if "Mano de obra" in enc else None
    for fila in range(2, ws.max_row + 1):
        orden = clave(ws.cell(row=fila, column=c_orden).value)
        if not orden.isdigit():
            continue
        _mos = str(ws.cell(row=fila, column=c_mo).value or "").split(" | ") if c_mo else []
        excluida = c_mo and (lleva_mo_sin_acta(_mos) or not tiene_mo_cobro(_mos))
        liberada = c_res and ws.cell(row=fila, column=c_res).value == "LIBERADA"
        if c_est and ws.cell(row=fila, column=c_est).value:
            liberadas.append(fila)                       # se pinta en azul
        datos = None if (excluida or liberada) else leer_acta(orden)
        if liberada:
            valores = ["LIBERADA"] + [""] * (len(COLS_ACTA) - 1)
            nov = []
        elif excluida:
            valores = ["NO SE VALIDA"] + [""] * (len(COLS_ACTA) - 1)
            nov = []
        elif datos is None:
            sin += 1
            valores = ["SIN ACTA"] + [""] * (len(COLS_ACTA) - 1)
            nov = []
        else:
            leidas += 1
            valores = [datos[c] for c in COLS_ACTA]
            nov = validar_acta(datos)
            if norm(ws.cell(row=fila, column=c_irr).value) == "SI" and datos.get("IRREGULARIDAD") == "SIN ANOMALÍA":
                nov.insert(0, "El reporte de SIPREM trae irregularidad (AV341/AV342) pero el acta descargada no reporta "
                              "anomalía: revisar el acta (pudo cambiar después de bajarla)")
        tipo = norm(ws.cell(row=fila, column=c_tipo).value) if c_tipo else ""
        apoyo = ""
        if any(t.strip() in CAMPANA_TO for t in tipo.split(",")):
            txt = (str(ws.cell(row=fila, column=c_obs).value or "") if c_obs else "") + " " + \
                  (datos.get("OBSERVACION IRREGULARIDAD", "") if datos else "")
            apoyo = apoyo_canasta(txt)
        canasta += apoyo == "SÍ"
        con_nov += bool(nov)
        pare = aplica_pare(datos, ws.cell(row=fila, column=c_cat).value if c_cat else "")
        n_pare += pare in ("SÍ", "VALIDAR")
        # Censo: campaña con predio ocupado lo lleva siempre; PQR solo si el acta trae irregularidad
        censo = proy = ""
        if datos and datos.get("PREDIO") == "OCUPADO":
            proc = norm(ws.cell(row=fila, column=c_proc).value) if c_proc else ""
            es_camp = any(t.strip() in CAMPANA_TO for t in tipo.split(",")) or "CAMPA" in proc
            con_irr = datos.get("IRREGULARIDAD", "") not in ("", "SIN ANOMALÍA")
            if es_camp or con_irr:
                censo = "OK" if datos.get("CENSO KW", 0) > 0 else "VALIDAR" if datos.get("CENSO NO HECHO") else "FALTA"
                if es_camp:                      # el consumo proyectado solo se exige en campaña
                    proy = ("MAL" if datos.get("PROYECTADO MAL ESCRITO") else "OK" if datos.get("PROYECTADO CUADRA") else "VALIDAR") if datos.get("PROYECTADO") else "FALTA"
        n_censo += censo == "FALTA"
        n_proy += proy == "FALTA"
        if censo == "FALTA":
            nov.append("Falta censo")
        elif censo == "VALIDAR":
            nov.append("Censo validar")
        if proy == "FALTA":
            nov.append("Falta consumo proyectado")
        elif proy == "VALIDAR":
            nov.append("Proyectado validar" + (" (cambio de tarifa: debe ser x0.5, no x0.3)"
                                               if datos and datos.get("PROYECTADO TARIFA") else ""))
        elif proy == "MAL":
            nov.append("Proyectado mal escrito")
        # Si instalan medidor o caja, lo viejo debe salir en MATERIAL RETIRADO. No se exige si el predio
        # estaba directo / sin medidor, si el cliente no dejó tocar el medidor, o si la única anomalía es
        # límite de propiedad (normalización en poste).
        if datos:
            mo = norm(ws.cell(row=fila, column=c_mo).value) if c_mo else ""
            inst_med = bool(re.search(r"INST\.?\s*(COMPLETA|MEDIDOR|ACTDA Y MEDIDOR|CAJA Y MEDIDOR)", mo))
            inst_caja = bool(re.search(r"INST\.?\s*(COMPLETA|CAJA|ACTDA Y CAJA)", mo))
            # "Requiere rev. de laboratorio" = SI: cambiaron el medidor y se lo llevan, así que debe salir retirado.
            # Medidor no registrado en SGC (anomalía 13) sin laboratorio: solo actualizan el que ya estaba.
            lab_si = norm(datos.get("REQUIERE REV. DE LABORATORIO", "")).startswith("SI")
            if lab_si:
                inst_med = True
            elif 13 in datos.get("anomalias", set()):
                inst_med = False
            ret_ = datos.get("RETIRADO", "")
            falta_ret = [x for x, inst in (("medidor", inst_med), ("caja", inst_caja)) if inst and x not in ret_]
            solo_limite = datos.get("anomalias") == {16}
            exento = re.search(r"retirad\w*\s+por\s+(particular|tercero)|hurtad|robad|directo|sin\s+medidor|no\s+(permite|deja|dej[oó]|autoriza)|no\s+(hab[ií]a|ten[ií]a|exist[ií]a)\s+(medidor|caja)",
                               datos.get("_COMENTARIO_LIBRE", ""), re.I)
            sin_med = datos.get("SIN MEDIDOR INICIAL") or "TO280" in tipo.upper()
            if falta_ret and not solo_limite and not exento and not sin_med:
                nov.append("No agrega material retirado: " + ", ".join(falta_ret))
        # Si cambian o instalan medidor (menos órdenes TO280) el acta debe reportar alguna irregularidad
        if datos and "TO280" not in tipo.upper():
            mo_ = norm(ws.cell(row=fila, column=c_mo).value) if c_mo else ""
            cambia_med = bool(re.search(r"INST\.?\s*(COMPLETA|MEDIDOR|ACTDA Y MEDIDOR|CAJA Y MEDIDOR)|CAMBIO DE MEDIDOR|INSTALACION(/CAMBIO)? DE MEDIDOR", mo_))
            if cambia_med and datos.get("IRREGULARIDAD", "") in ("", "SIN ANOMALÍA"):
                nov.append("Cambia medidor pero no reporta irregularidad")
        if datos:
            mo_ = norm(ws.cell(row=fila, column=c_mo).value) if c_mo else ""
            cambia_med = bool(re.search(r"INST\.?\s*(COMPLETA|MEDIDOR|ACTDA Y MEDIDOR|CAJA Y MEDIDOR)|CAMBIO DE MEDIDOR|INSTALACION(/CAMBIO)? DE MEDIDOR", mo_))
            exige = sorted(datos.get("anomalias", set()) & ANOMALIAS_CAMBIO_MEDIDOR)
            if exige and not cambia_med:
                nov.append(f"Anomalía {', '.join(map(str, exige))} exige cambio de medidor y no se cambió")
        if datos and datos.get("RETIRADO SIN PARADERO"):
            nov.append("No coloca comentario de material retirado: " + datos["RETIRADO"])
        if datos and datos.get("COMENTARIO CONTRADICE"):
            nov.append("Se contradice en estado del predio: " + datos["COMENTARIO CONTRADICE"])
        valores += [pare, necesita_video(datos), "", apoyo, SEP.join(nov)]
        for k, v in enumerate(valores):
            cel = ws.cell(row=fila, column=c0 + k, value=v)
            if (k < 3 or nuevas[k] == "NOVEDAD IRREGULARIDAD") and SEP in str(v):
                cel.alignment = Alignment(wrap_text=True, vertical="top")
            if nuevas[k] == "NOVEDAD IRREGULARIDAD" and v:
                cel.fill = rojo
            if nuevas[k] == "APLICA PARE" and v in ("SÍ", "VALIDAR"):
                cel.fill = rojo if v == "SÍ" else PatternFill("solid", fgColor="FFEB9C")
    for fila in liberadas:                             # fila completa en azul
        for x in ws[fila]:
            x.fill = azul
    # anchos de todas las columnas por su título (al insertar columnas, Excel no corre los anchos)
    for i, cel in enumerate(ws[1], start=1):
        c = str(cel.value or "")
        ancho = min(60, max(10, len(c) + 2))
        if c in ("Observación", "Dirección", "IRREGULARIDAD", "TIPO DE IRRE", "OBSERVACION IRREGULARIDAD"):
            ancho = 40
        if c in ("Detalle", "Mano de obra", "Mano de obra cobrada mal", "Materiales cobrados mal",
                 "Descripción tipo orden", "NOVEDAD IRREGULARIDAD"):
            ancho = 60
        if c in ("Técnico",):
            ancho = 30
        if c in ("Fecha", "Hora", "Orden", "NIC"):
            ancho = 12
        ws.column_dimensions[get_column_letter(i)].width = ancho
    ws.auto_filter.ref = ws.dimensions
    try:
        wb.save(ruta)
        print(f"Datos del acta agregados a {os.path.basename(ruta)} (hoja Acciones): "
              f"{leidas} órdenes con acta, {sin} sin acta, {con_nov} con NOVEDAD IRREGULARIDAD, "
              f"{canasta} de campaña con apoyo carro canasta, {n_pare} con APLICA PARE en SÍ o VALIDAR, {n_censo} con FALTA CENSO, {n_proy} sin consumo proyectado.")
    except PermissionError:
        print(f"AVISO: no pude guardar {os.path.basename(ruta)}: ciérralo en Excel y vuelve a correr.")


def ajustar_por_anomalias(cambios, df_mo, df_ma=None):
    """Campaña: si el acta solo trae anomalías sin costo (1, 12, 13, 16), la orden NO cobra:
    se quitan los cambios a SI y lo que esté cobrado (mano de obra de la lista y materiales) pasa a NO."""
    if df_mo is None or not len(df_mo):
        return cambios
    camp = df_mo[(df_mo["Tipo Proceso"].map(lambda v: "PQR" not in norm(v)))
                 & (df_mo["Irregularidad AV341/AV342"].map(norm) == "SI")
                 & (df_mo["Cobro esperado"].map(norm) == "SI")]
    excl = {clave(o) for o, d in df_mo.groupby("Orden")["Descripción"] if lleva_mo_sin_acta(d)}
    ordenes = sorted({clave(o) for o in camp["Orden"] if clave(o).isdigit() and clave(o) not in excl})
    if not ordenes:
        return cambios
    # (las actas se bajan en el paso 3; aquí solo se leen las que ya están en ORDENES)
    sin_costo, sin_acta = set(), []
    for o in ordenes:
        a = anomalias_del_acta(o)
        if a is None:
            sin_acta.append(o)
        elif a and a <= set(ANOMALIAS_SIN_COSTO):
            sin_costo.add(o)
    if sin_acta:
        print(f"AVISO: {len(sin_acta)} órdenes de campaña no tienen el acta en ORDENES (o no se pudo leer); "
              f"en esas se sigue la regla normal: {', '.join(sin_acta[:10])}")
    if not sin_costo:
        print(f"Anomalías: revisé {len(ordenes)} actas de campaña; ninguna trae solo anomalías sin costo.")
        return cambios
    print(f"Anomalías: {len(sin_costo)} órdenes de campaña solo traen anomalías sin costo "
          f"(1 cambio de uso, 12 avance tecnológico, 13 no registrado en SGC, 16 límite de propiedad): no se cobran.")
    quitados = [c for c in cambios if c["orden"] in sin_costo and c["a"] == "SI"]
    cambios = [c for c in cambios if not (c["orden"] in sin_costo and c["a"] == "SI")]
    ya = {(c["orden"], c["av"]) for c in cambios}
    nuevos = 0
    lista = df_mo[df_mo["Orden"].map(clave).isin(sin_costo) & (df_mo["En lista de cobrables"].map(norm) == "SI")
                  & (df_mo["Cobrable"].map(norm) == "SI")]
    fuera = {norm(x) for x in NO_ENTRAN_VENTANA}
    for _, r in lista.iterrows():
        o, av, desc = clave(r["Orden"]), norm(r["AV"]), str(r["Descripción"])
        if re.fullmatch(r"AV\d+", av) and (o, av) not in ya and (norm(desc) not in fuera or "--incluir-todas" in sys.argv):
            ya.add((o, av)); nuevos += 1
            cambios.append({"orden": o, "av": av, "desc": desc, "a": "NO"})
    if df_ma is not None and len(df_ma) and "--sin-materiales" not in sys.argv:
        m = df_ma[df_ma["Orden"].map(clave).isin(sin_costo) & (df_ma["Cobrable"].map(norm) == "SI")]
        for _, r in m.iterrows():
            o, ref, desc = clave(r["Orden"]), clave(r["Código"]), str(r["Descripción"]).strip()
            serie = norm(r.get("Serie", ""))
            if tipo_material(desc) in ("medidor", "sello", "sello_transp", "bolsa") or \
                    (serie and serie not in ("NO APLICA", "N/A", "0", "NAN")) or not re.fullmatch(r"\d{5,}", ref):
                continue
            if (o, ref) not in ya:
                ya.add((o, ref)); nuevos += 1
                cant = clave(r["Cantidad"])
                cambios.append({"orden": o, "av": ref, "ref": ref, "cant": cant, "a": "NO", "tipo": "mat",
                                "desc": f"[MATERIAL x{cant}] {desc}"})
    print(f"  -> {len(quitados)} cambios a SI se cancelan y {nuevos} cobros pasan a NO por anomalía sin costo.")
    return cambios


def cambios_desde_resultado():
    """Lee el último resultado_*.xlsx de RESULTADO (hoja 'Mano de obra') y arma los cambios de cobro:
    las que debían cobrarse (C03/C04/C05) pasan a SI y las cobradas de más (C01/C02) pasan a NO."""
    archivos = [f for f in glob.glob(os.path.join(DIR_RESULTADO, "resultado*.xlsx"))
                if not os.path.basename(f).startswith("~")]
    if not archivos:
        sys.exit(f"No hay ningún resultado_*.xlsx en {DIR_RESULTADO}")
    ruta = max(archivos, key=os.path.getmtime)
    print(f"Resultado: {os.path.basename(ruta)}")
    df = pd.read_excel(ruta, sheet_name="Mano de obra", dtype=str)
    falta = [c for c in ("Orden", "AV", "Descripción", "Incumplimientos") if c not in df.columns]
    if falta:
        sys.exit(f"El resultado no trae las columnas {falta} en la hoja 'Mano de obra'")
    fuera = {norm(x) for x in NO_ENTRAN_VENTANA}
    cambios, vistos, saltadas = [], set(), 0
    for _, r in df.iterrows():
        inc = r["Incumplimientos"] if isinstance(r["Incumplimientos"], str) else ""
        if re.search(r"(^|\n)C0[345]\b", inc):
            nuevo = "SI"
        elif re.search(r"(^|\n)C0[12]\b", inc):
            nuevo = "NO"
        else:
            continue
        orden, av, desc = clave(r["Orden"]), norm(r["AV"]), str(r["Descripción"])
        if not orden.isdigit() or not re.fullmatch(r"AV\d+", av):
            continue
        if norm(desc) in fuera and "--incluir-todas" not in sys.argv:
            saltadas += 1
            continue
        if (orden, av) not in vistos:
            vistos.add((orden, av))
            cambios.append({"orden": orden, "av": av, "desc": desc, "a": nuevo})
    print(f"Cobros por corregir en SIPREM: {len(cambios)} manos de obra en "
          f"{len({c['orden'] for c in cambios})} órdenes ({saltadas} no se intentan: {' / '.join(NO_ENTRAN_VENTANA)})")
    return cambios


def videos_cargar():
    """Consolidado de VIDEOS (orden -> fila). Nunca se borra: cada corrida agrega y actualiza."""
    ruta = os.path.join(DIR_VIDEOS, VIDEOS_ARCHIVO)
    if not os.path.exists(ruta):
        return {}
    try:
        df = pd.read_excel(ruta, dtype=str).fillna("")
    except Exception as e:
        print(f"AVISO: no pude leer {VIDEOS_ARCHIVO} ({str(e)[:60]}).")
        return None
    return {clave(r.get("Orden")): {c: str(r.get(c, "")) for c in COLS_VIDEOS} for _, r in df.iterrows()
            if clave(r.get("Orden")).isdigit()}


def videos_guardar(cons):
    os.makedirs(DIR_VIDEOS, exist_ok=True)
    ruta = os.path.join(DIR_VIDEOS, VIDEOS_ARCHIVO)
    def k(r):
        m = re.match(r"(\d{1,2})/(\d{1,2})/(\d{4})", r.get("Fecha", ""))
        return ((m.group(3) + m.group(2).zfill(2) + m.group(1).zfill(2)) if m else "", r.get("Hora", ""))
    filas = sorted(cons.values(), key=k, reverse=True)
    df = pd.DataFrame(filas, columns=COLS_VIDEOS)
    tmp = ruta + ".tmp.xlsx"
    try:
        with pd.ExcelWriter(tmp, engine="openpyxl") as w:
            df.to_excel(w, sheet_name="Videos", index=False)
            ws = w.sheets["Videos"]
            ws.freeze_panes = "A2"
            ws.auto_filter.ref = ws.dimensions
            anchos = {"Técnico": 32, "IRREGULARIDAD": 40, "TIPO DE IRRE": 45, "LO SUBIÓ AL APLICATIVO": 14}
            for i, c in enumerate(COLS_VIDEOS, start=1):
                ws.cell(row=1, column=i).font = Font(bold=True)
                ws.column_dimensions[get_column_letter(i)].width = anchos.get(c, 16)
            k_sub = COLS_VIDEOS.index("LO SUBIÓ AL APLICATIVO") + 1
            for fila in ws.iter_rows(min_row=2, min_col=k_sub, max_col=k_sub):
                v = fila[0].value
                fila[0].fill = PatternFill("solid", fgColor="C6EFCE" if v == "SÍ" else "FFC7CE" if v == "NO" else "FFEB9C")
        os.replace(tmp, ruta)
        return ruta
    except PermissionError:
        print(f"AVISO: {VIDEOS_ARCHIVO} está abierto en Excel: ciérralo y se actualiza en la próxima corrida.")
    except Exception as e:
        print(f"AVISO: no pude guardar {VIDEOS_ARCHIVO} ({str(e)[:80]}).")
    try:
        os.remove(tmp)
    except OSError:
        pass
    return None


def verificar_videos():
    """Último paso: entra al Panel Admin de reportes.gruposym.ing (pestaña Reportes) y llena en el resultado
    la columna LO SUBIÓ AL APLICATIVO (SÍ / NO) de cada orden (menos las que no llevan acta)."""
    from openpyxl import load_workbook
    try:
        from playwright.sync_api import sync_playwright
    except ImportError:
        print("AVISO: falta playwright: no se revisan los videos.")
        return
    archivos = [f for f in glob.glob(os.path.join(DIR_RESULTADO, "resultado*.xlsx"))
                if not os.path.basename(f).startswith("~")]
    if not archivos:
        return
    ruta = max(archivos, key=os.path.getmtime)
    wb = load_workbook(ruta)
    if "Acciones" not in wb.sheetnames:
        return
    ws = wb["Acciones"]
    enc = [str(c.value or "").strip() for c in ws[1]]
    falta = [c for c in ("Orden", "Mano de obra", "SE NECESITA VIDEO", "LO SUBIÓ AL APLICATIVO") if c not in enc]
    if falta:
        print(f"AVISO: el resultado no trae las columnas {falta}: no se revisan los videos.")
        return
    c_ord, c_mo = enc.index("Orden") + 1, enc.index("Mano de obra") + 1
    c_nec, c_sub = enc.index("SE NECESITA VIDEO") + 1, enc.index("LO SUBIÓ AL APLICATIVO") + 1
    c_fecha = enc.index("Fecha") + 1 if "Fecha" in enc else None
    filas, fechas = {}, []
    for f in range(2, ws.max_row + 1):
        o = clave(ws.cell(row=f, column=c_ord).value)
        if not o.isdigit() or lleva_mo_sin_acta(str(ws.cell(row=f, column=c_mo).value or "").split(" | ")):
            continue
        if "Resultado" in enc and ws.cell(row=f, column=enc.index("Resultado") + 1).value == "LIBERADA":
            continue
        filas.setdefault(o, []).append(f)
        if c_fecha:
            m = re.match(r"(\d{1,2})/(\d{1,2})/(\d{4})", str(ws.cell(row=f, column=c_fecha).value or ""))
            if m:
                fechas.append(datetime.date(int(m.group(3)), int(m.group(2)), int(m.group(1))))
    if not filas:
        return
    # --- consolidado de VIDEOS: se agregan las órdenes que piden video y se vuelven a buscar las que no lo tenían
    cons = videos_cargar()
    ahora = datetime.datetime.now().strftime("%d/%m/%Y %H:%M")
    if cons is not None:
        col = lambda n: enc.index(n) + 1 if n in enc else None
        for o, fs in filas.items():
            f = fs[0]
            if ws.cell(row=f, column=c_nec).value != "SÍ":
                continue
            d = cons.get(o) or {c: "" for c in COLS_VIDEOS}
            for c in ("Fecha", "Hora", "NIC", "Técnico", "Proceso", "Tipo Orden", "IRREGULARIDAD", "TIPO DE IRRE"):
                if col(c):
                    v = str(ws.cell(row=f, column=col(c)).value or "").strip()
                    if v:
                        d[c] = v
            d["Orden"] = o
            d["Primera vez en el resultado"] = d.get("Primera vez en el resultado") or ahora
            if not d.get("LO SUBIÓ AL APLICATIVO"):
                d["LO SUBIÓ AL APLICATIVO"] = "SIN REVISAR"
            cons[o] = d
    desde = min(fechas) if fechas else datetime.date.today() - datetime.timedelta(days=7)
    def _dias(d):
        m = re.match(r"(\d{1,2})/(\d{1,2})/(\d{4})", str(d.get("Fecha", "")))
        try:
            return (datetime.date.today() - datetime.date(int(m.group(3)), int(m.group(2)), int(m.group(1)))).days
        except Exception:
            return 0
    cerradas = 0
    for o, d in (cons or {}).items():
        if d.get("LO SUBIÓ AL APLICATIVO") == "SÍ":
            d["Búsqueda"] = "ENCONTRADO"
        elif _dias(d) > VIDEOS_DIAS:
            if d.get("Búsqueda") != f"CERRADA ({VIDEOS_DIAS} días sin video)":
                cerradas += 1
            d["Búsqueda"] = f"CERRADA ({VIDEOS_DIAS} días sin video)"
            if d.get("LO SUBIÓ AL APLICATIVO") != "NO":
                d["LO SUBIÓ AL APLICATIVO"] = "NO"
        else:
            d["Búsqueda"] = "ACTIVA"
    viejas = [o for o, d in (cons or {}).items() if d.get("Búsqueda") == "ACTIVA" and o not in filas]
    if cerradas:
        print(f"Videos: {cerradas} órdenes pasaron {VIDEOS_DIAS} días sin video: quedan en NO y ya no se buscan.")
    print(f"Órdenes a revisar en el panel de videos: {len(filas)} del resultado"
          + (f" + {len(viejas)} del consolidado de VIDEOS que aún no tenían video" if viejas else ""))

    con_video = {}                                     # orden -> número de archivos (el mayor)

    def leer_tabla(page):
        datos = page.evaluate(r"""() => {
            const out = [];
            for (const t of document.querySelectorAll('table')) {
                const cab = [...t.querySelectorAll('thead th, tr:first-child th')].map(x => x.innerText.trim().toUpperCase());
                const iO = cab.indexOf('ORDEN'), iA = cab.indexOf('ARCHIVOS');
                if (iO < 0) continue;
                for (const tr of t.querySelectorAll('tbody tr')) {
                    const td = [...tr.querySelectorAll('td')].map(x => x.innerText.trim());
                    if (td.length > iO) out.push([td[iO], iA >= 0 && td.length > iA ? td[iA] : '']);
                }
            }
            return out;
        }""")
        for orden, arch in datos:
            m = re.search(r"\d{6,}", orden or "")
            if not m:
                continue
            n = int(re.sub(r"\D", "", arch) or 0) if re.search(r"\d", arch or "") else 1
            con_video[m.group(0)] = max(con_video.get(m.group(0), 0), n)
        return len(datos)

    def buscar(page, orden="", f1=None, f2=None):
        fechas_in = page.locator('input[type="date"]')
        if fechas_in.count() >= 2:
            fechas_in.nth(0).fill(f1.isoformat() if f1 else "")
            fechas_in.nth(1).fill(f2.isoformat() if f2 else "")
        campo = page.locator('input[placeholder*="ORDEN" i]')
        if campo.count():
            campo.first.fill(orden)
        page.locator('button:has-text("Buscar")').first.click()
        page.wait_for_timeout(1500)
        try:
            page.wait_for_load_state("networkidle", timeout=20_000)
        except Exception:
            pass

    try:
        with sync_playwright() as p:
            browser = p.chromium.launch(headless=EN_NUBE)
            page = browser.new_page()
            # También se leen las respuestas JSON que trae la página (por si la tabla viene por partes)
            def oir(resp):
                try:
                    if "json" not in (resp.headers.get("content-type") or "") or "/admin" not in resp.url:
                        return
                    datos = resp.json()
                except Exception:
                    return
                def recorre(x, d=0):
                    if d > 6:
                        return
                    if isinstance(x, list):
                        for y in x:
                            recorre(y, d + 1)
                    elif isinstance(x, dict):
                        orden = next((str(v) for k, v in x.items() if re.search(r"orden|order", str(k), re.I)
                                      and re.fullmatch(r"#?\d{6,}", str(v).strip())), None)
                        if orden:
                            n = 1
                            for k, v in x.items():
                                if re.search(r"archivo|file|video|adjunto", str(k), re.I):
                                    n = len(v) if isinstance(v, list) else (int(v) if str(v).isdigit() else 1)
                            o = orden.strip().lstrip("#")
                            con_video[o] = max(con_video.get(o, 0), n)
                        for v in x.values():
                            if isinstance(v, (list, dict)):
                                recorre(v, d + 1)
                recorre(datos)
            page.on("response", oir)
            # Entrar: el panel recibe usuario y clave por /admin/login (JSON) y deja la sesión en el navegador
            page.goto(PANEL_URL + "/admin/login", timeout=60_000)
            page.wait_for_load_state("domcontentloaded")
            msj = ""
            try:
                r = page.request.post(PANEL_URL + "/admin/login", data={"user": PANEL_USUARIO, "pass": PANEL_CLAVE},
                                      timeout=60_000)
                j = r.json() if r.ok else {}
                if not j.get("ok"):
                    msj = j.get("error") or f"respuesta {r.status}"
            except Exception as e:
                msj = str(e).splitlines()[0][:100]
            if not msj:
                page.goto(PANEL_URL + "/admin", timeout=60_000)
                page.wait_for_load_state("domcontentloaded")
                page.wait_for_timeout(1500)
            if not msj and "/login" in page.url:          # plan B: llenar el formulario como una persona
                page.fill("#user", PANEL_USUARIO)
                page.fill("#pass", PANEL_CLAVE)
                page.locator('button:has-text("Ingresar")').first.click()
                for _ in range(40):
                    page.wait_for_timeout(500)
                    if "/login" not in page.url:
                        break
            if msj or "/login" in page.url:
                if not msj:
                    try:
                        msj = page.locator("#error").inner_text(timeout=2000).strip()
                    except Exception:
                        msj = ""
                os.makedirs(os.path.join(DIR_BASE, "ERRORES"), exist_ok=True)
                foto = os.path.join(DIR_BASE, "ERRORES", "panel_videos_login.png")
                try:
                    page.screenshot(path=foto, full_page=True)
                except Exception:
                    foto = ""
                print("AVISO: el panel de videos no dejó entrar con el usuario "
                      f"'{PANEL_USUARIO}'{' — dice: ' + msj if msj else ''}. Revisa PANEL_CLAVE en el script."
                      f"{' Foto: ' + foto if foto else ''}")
                browser.close()
                if cons is not None:
                    videos_guardar(cons)   # al menos queda el consolidado con las órdenes nuevas
                return
            print("  Entré al Panel Admin de Reportes de Campo.")
            pest = page.locator('button, a, [role="tab"]').filter(has_text=re.compile(r"^\W*Reportes\s*$"))
            if not pest.count():
                pest = page.locator("li").filter(has_text=re.compile(r"^\W*Reportes\s*$"))
            (pest.first if pest.count() else page.get_by_text("Reportes", exact=True).first).click()
            page.locator('input[placeholder*="ORDEN" i]').first.wait_for(state="visible", timeout=30_000)
            page.wait_for_timeout(1000)
            # 1) todos los reportes desde la fecha más vieja del resultado hasta hoy (una sola búsqueda)
            buscar(page, "", desde, datetime.date.today())
            for _ in range(30):                        # baja hasta el final por si va cargando más filas
                antes = page.locator("tbody tr").count()
                page.mouse.wheel(0, 20000)
                page.wait_for_timeout(700)
                mas = page.locator('button:has-text("Cargar"), button:has-text("Ver más"), button:has-text("Siguiente")')
                if mas.count() and mas.first.is_enabled():
                    mas.first.click()
                    page.wait_for_timeout(1500)
                if page.locator("tbody tr").count() == antes and not mas.count():
                    break
            print(f"  Reportes leídos del panel por fecha: {leer_tabla(page)} filas en la tabla; "
                  f"{len(con_video)} órdenes con archivos")
            # 2) las que piden video y no salieron: se buscan una por una por número de orden
            pendientes = [o for o, fs in filas.items() if o not in con_video
                          and any(ws.cell(row=f, column=c_nec).value == "SÍ" for f in fs)]
            pendientes += [o for o in viejas if o not in con_video and o not in pendientes]
            for k, o in enumerate(pendientes, 1):
                buscar(page, o)
                leer_tabla(page)
                print(f"  [{k}/{len(pendientes)}] orden {o}: {'SÍ' if con_video.get(o) else 'NO'} tiene video")
            browser.close()
    except Exception as e:
        print(f"AVISO: no pude revisar el panel de videos ({str(e).splitlines()[0][:100]}).")
        import traceback; traceback.print_exc() if os.environ.get("VOF_DEBUG") else None
        return
    if cons is not None:
        for o, d in cons.items():
            if con_video.get(o, 0) > 0:
                if d.get("LO SUBIÓ AL APLICATIVO") != "SÍ":
                    d["Video encontrado el"] = ahora
                d["LO SUBIÓ AL APLICATIVO"] = "SÍ"
                d["Archivos en el panel"] = str(con_video[o])
                d["Búsqueda"] = "ENCONTRADO"
            elif o in filas or o in viejas:
                d["LO SUBIÓ AL APLICATIVO"] = "NO"
            d["Última revisión"] = ahora if (o in filas or o in viejas) else d.get("Última revisión", "")
        r = videos_guardar(cons)
        if r:
            n_si = sum(1 for d in cons.values() if d.get("LO SUBIÓ AL APLICATIVO") == "SÍ")
            print(f"Consolidado de VIDEOS: {len(cons)} órdenes que piden video ({n_si} con video, "
                  f"{len(cons) - n_si} sin video) → {r}")
    si = 0
    for o, fs in filas.items():
        v = "SÍ" if con_video.get(o, 0) > 0 else "NO"
        si += v == "SÍ"
        for f in fs:
            cel = ws.cell(row=f, column=c_sub, value=v)
            if v == "NO" and ws.cell(row=f, column=c_nec).value == "SÍ":
                cel.fill = PatternFill("solid", fgColor="F8CBAD")
    try:
        wb.save(ruta)
        faltan = sum(1 for o, fs in filas.items() if con_video.get(o, 0) == 0
                     and any(ws.cell(row=f, column=c_nec).value == "SÍ" for f in fs))
        print(f"Videos: {si} órdenes con video en el panel; {faltan} necesitan video y NO lo tienen (en rojo).")
    except PermissionError:
        print(f"AVISO: no pude guardar {os.path.basename(ruta)}: ciérralo en Excel y vuelve a correr.")


ACUMULADO_ARCHIVO = "acumulado_resultados.xlsx"   # en RESULTADO; no empieza por "resultado" a propósito


def verificar_liberadas_siprem():
    """Para cada orden liberada que siga SIN digitar, abre su acta en SIPREM (sin guardarla) y mira la fecha y el
    técnico. Si el acta es de después de que se liberó, la volvieron a digitar: queda DIGITADA con técnico, fecha y
    hora. Al final todo queda en la hoja "Liberadas" del acumulado."""
    reg = _LIB_REG["reg"] if _LIB_REG["reg"] is not None else _lib_leer()
    # 1) si en el acumulado la orden está viva (su última fila no es LIBERADA), ya la digitaron otra vez
    try:
        acu = pd.read_excel(os.path.join(DIR_RESULTADO, "acumulado_resultados.xlsx"), sheet_name="Acciones", dtype=str).fillna("")
        vivas = acu[acu.get("Resultado", "") != "LIBERADA"].drop_duplicates("Orden", keep="first").set_index("Orden")
        muertas = set(acu.loc[acu.get("Resultado", "") == "LIBERADA", "Orden"])
        for i in reg.index:
            o = str(reg.at[i, "Orden"])
            if reg.at[i, "Estado"] != "DIGITADA" and o in vivas.index and o not in muertas:
                v = vivas.loc[o]
                reg.at[i, "Estado"] = "DIGITADA"
                reg.at[i, "Digitada el"] = datetime.datetime.now().strftime("%d/%m/%Y %H:%M")
                reg.at[i, "Digitada por (técnico)"] = str(v.get("Técnico", ""))
                reg.at[i, "Fecha nueva en SIPREM"] = (str(v.get("Fecha", "")) + " " + str(v.get("Hora", ""))[:5]).strip()
    except Exception:
        pass
    # 2) las que siguen sin digitar se buscan en SIPREM abriendo su acta
    pend = [i for i in reg.index if reg.at[i, "Estado"] != "DIGITADA"]
    if not pend:
        _lib_guardar(reg)
        return
    print(f"Liberadas sin digitar por revisar en SIPREM: {len(pend)}")
    def fecha(v):
        m = re.search(r"(\d{1,2})/(\d{1,2})/(\d{4})(?:\s+(\d{1,2}):(\d{2})(?::(\d{2}))?)?", str(v))
        return datetime.datetime(int(m[3]), int(m[2]), int(m[1]), int(m[4] or 0), int(m[5] or 0), int(m[6] or 0)) if m else None
    try:
        from playwright.sync_api import sync_playwright
        pypdf = _pypdf()
        import io
        hechas = 0
        with sync_playwright() as p:
            browser = p.chromium.launch(headless=EN_NUBE)
            context = browser.new_context(storage_state=_SESION["estado"]) if _SESION["estado"] else browser.new_context()
            page = context.new_page()
            siprem_entrar(page)
            for i in pend:
                o = str(reg.at[i, "Orden"])
                try:
                    r = context.request.get(URL_ACTA + o, timeout=180_000)
                    pdf = r.body() if r.ok else b""
                    if pdf[:5] != b"%PDF-":
                        siprem_entrar(page)
                        r = context.request.get(URL_ACTA + o, timeout=180_000)
                        pdf = r.body() if r.ok else b""
                    if pdf[:5] != b"%PDF-":
                        continue
                    txt = "".join((pg.extract_text() or "") for pg in pypdf.PdfReader(io.BytesIO(pdf)).pages[:2])
                    mf = re.search(r"FECHA:\s*(\d{1,2}/\d{1,2}/\d{4}\s+\d{1,2}:\d{2}(?::\d{2})?)", txt)
                    mt = re.search(r"TECNICO:\s*([^;\n]+)", txt)
                    f_acta, f_lib = fecha(mf.group(1)) if mf else None, fecha(reg.at[i, "Liberada el"])
                    if f_acta and f_lib and f_acta > f_lib:
                        reg.at[i, "Estado"] = "DIGITADA"
                        reg.at[i, "Digitada el"] = datetime.datetime.now().strftime("%d/%m/%Y %H:%M")
                        reg.at[i, "Digitada por (técnico)"] = mt.group(1).strip() if mt else ""
                        reg.at[i, "Fecha nueva en SIPREM"] = f_acta.strftime("%d/%m/%Y %H:%M")
                        hechas += 1
                        print(f"  {o}: DIGITADA otra vez por {reg.at[i, 'Digitada por (técnico)']} el {reg.at[i, 'Fecha nueva en SIPREM']}")
                except Exception as e:
                    print(f"  {o}: no se pudo revisar ({str(e)[:80]})")
            browser.close()
        print(f"Liberadas revisadas en SIPREM: {len(pend)}, digitadas otra vez: {hechas}, siguen sin digitar: {len(pend) - hechas}")
    except Exception as e:
        print(f"AVISO: no se pudieron revisar las liberadas en SIPREM ({str(e)[:100]}).")
    _lib_guardar(reg)


def acumular_resultado():
    """Pasa la hoja Acciones del último resultado al Excel acumulado (RESULTADO\\acumulado_resultados.xlsx):
    agrega las órdenes nuevas, actualiza las que ya estaban (llave Orden + NIC) y nunca borra ninguna."""
    archivos = [f for f in glob.glob(os.path.join(DIR_RESULTADO, "resultado*.xlsx"))
                if not os.path.basename(f).startswith("~") and ".tmp" not in os.path.basename(f)]
    if not archivos:
        return
    ultimo = max(archivos, key=os.path.getmtime)
    try:
        nuevo = pd.read_excel(ultimo, sheet_name="Acciones", dtype=str).fillna("")
    except Exception as e:
        print(f"AVISO: no pude leer {os.path.basename(ultimo)} para el acumulado ({str(e)[:60]}).")
        return
    if "Orden" not in nuevo.columns:
        return
    ruta = os.path.join(DIR_RESULTADO, ACUMULADO_ARCHIVO)
    viejo = pd.DataFrame()
    if os.path.exists(ruta):
        try:
            viejo = pd.read_excel(ruta, sheet_name="Acciones", dtype=str).fillna("")
        except Exception as e:
            print(f"AVISO: no pude leer {ACUMULADO_ARCHIVO} ({str(e)[:60]}); no se toca para no perder datos.")
            return
    ahora = datetime.datetime.now().strftime("%d/%m/%Y %H:%M")
    llave = lambda df: df["Orden"].map(clave) + "|" + (df["NIC"].map(clave) if "NIC" in df.columns else "")
    nuevo = nuevo[nuevo["Orden"].map(clave).str.isdigit()].copy()
    nuevo["_k"] = llave(nuevo)
    nuevo = nuevo.drop_duplicates("_k", keep="last")
    primera = {}
    if len(viejo):
        viejo["_k"] = llave(viejo)
        if "Primera vez" in viejo.columns:
            primera = dict(zip(viejo["_k"], viejo["Primera vez"]))
    nuevo["Primera vez"] = nuevo["_k"].map(lambda k: primera.get(k) or ahora)
    nuevo["Última actualización"] = ahora
    nuevo["Archivo"] = os.path.basename(ultimo)
    agregadas = int((~nuevo["_k"].isin(primera.keys())).sum())
    if len(viejo):
        quedan = viejo[~viejo["_k"].isin(set(nuevo["_k"]))]
        cols = list(dict.fromkeys(list(nuevo.columns) + [c for c in viejo.columns if c not in nuevo.columns]))
        todo = pd.concat([quedan, nuevo], ignore_index=True).reindex(columns=cols).fillna("")
    else:
        todo = nuevo
    todo = todo.drop(columns=["_k"])
    def _orden_fecha(v):
        m = re.match(r"(\d{1,2})/(\d{1,2})/(\d{4})", str(v))
        return (m.group(3) + m.group(2).zfill(2) + m.group(1).zfill(2)) if m else ""
    if "Fecha" in todo.columns:
        todo = todo.assign(_f=todo["Fecha"].map(_orden_fecha)).sort_values(
            ["_f"] + (["Hora"] if "Hora" in todo.columns else []), ascending=False).drop(columns=["_f"])
    tmp = ruta + ".tmp.xlsx"
    try:
        with pd.ExcelWriter(tmp, engine="openpyxl") as w:
            todo.to_excel(w, sheet_name="Acciones", index=False)
            ws = w.sheets["Acciones"]
            ws.freeze_panes = "D2"
            ws.auto_filter.ref = ws.dimensions
            for i, c in enumerate(todo.columns, start=1):
                ws.cell(row=1, column=i).font = Font(bold=True)
                ws.column_dimensions[get_column_letter(i)].width = 40 if c in ("Detalle", "Mano de obra", "NOVEDAD IRREGULARIDAD", "TIPO DE IRRE") else 16
        os.replace(tmp, ruta)
        print(f"Acumulado: {len(todo)} órdenes en total ({agregadas} nuevas, {len(nuevo) - agregadas} actualizadas) "
              f"→ RESULTADO\\{ACUMULADO_ARCHIVO}")
    except PermissionError:
        print(f"AVISO: {ACUMULADO_ARCHIVO} está abierto en Excel: ciérralo y se actualiza en la próxima corrida.")
    except Exception as e:
        print(f"AVISO: no pude guardar {ACUMULADO_ARCHIVO} ({str(e)[:80]}).")
    try:
        os.remove(tmp)
    except OSError:
        pass


def auditar_resultado():
    """Revisa el resultado ya terminado y busca cosas raras:
      - el reporte de SIPREM trae irregularidad (AV341/AV342) y el acta dice SIN ANOMALÍA
      - el reporte NO trae irregularidad y el acta sí reporta anomalía
      - órdenes que deberían tener acta y quedaron SIN ACTA
    A esas les vuelve a bajar el acta. Devuelve la lista de órdenes que se bajaron de nuevo."""
    archivos = [f for f in glob.glob(os.path.join(DIR_RESULTADO, "resultado*.xlsx"))
                if not os.path.basename(f).startswith("~")]
    if not archivos:
        return []
    try:
        ac = pd.read_excel(max(archivos, key=os.path.getmtime), sheet_name="Acciones", dtype=str).fillna("")
    except Exception:
        return []
    if not {"Orden", "IRREGULARIDAD", "Irregularidad AV341/AV342"} <= set(ac.columns):
        return []
    raras = {}
    for _, r in ac.iterrows():
        o, irr, acta = clave(r["Orden"]), norm(r["Irregularidad AV341/AV342"]), str(r["IRREGULARIDAD"])
        if not o.isdigit() or acta in ("NO SE VALIDA", "LIBERADA") or r.get("Resultado") == "LIBERADA":
            continue
        if acta == "SIN ACTA":
            raras[o] = "no tenía acta"
        elif irr == "SI" and acta == "SIN ANOMALÍA":
            raras[o] = "el reporte trae AV341/AV342 y el acta dice SIN ANOMALÍA"
        elif irr == "NO" and acta not in ("SIN ANOMALÍA", ""):
            raras[o] = "el acta reporta anomalía y el reporte no trae AV341/AV342"
    if not raras:
        print("Revisión final: no encontré órdenes raras en el resultado.")
        return []
    print(f"Revisión final: {len(raras)} órdenes raras; se les vuelve a bajar el acta:")
    for o, motivo in list(raras.items())[:20]:
        print(f"  {o}: {motivo}")
    if len(raras) > 20:
        print(f"  ... y {len(raras) - 20} más")
    for o in raras:
        try:
            os.remove(os.path.join(DIR_ORDENES, f"{o}.pdf"))
        except OSError:
            pass
        _ACTA_CACHE.pop(o, None)
    descargar_actas(list(raras))
    return list(raras)


def tecnicos_del_resultado():
    """Orden -> técnico, tomado de los resultados de RESULTADO (el más nuevo manda)."""
    tec = {}
    archivos = sorted((f for f in glob.glob(os.path.join(DIR_RESULTADO, "resultado*.xlsx"))
                       if not os.path.basename(f).startswith("~")), key=os.path.getmtime)
    for f in archivos[-15:]:
        try:
            df = pd.read_excel(f, sheet_name="Acciones", dtype=str, usecols=lambda c: c in ("Orden", "Técnico")).fillna("")
        except Exception:
            continue
        if "Técnico" in df.columns:
            for o, t in zip(df["Orden"], df["Técnico"]):
                if clave(o) and str(t).strip():
                    tec[clave(o)] = str(t).strip()
    return tec


def todos_los_cambios():
    """Manos de obra + materiales del último resultado, ajustados por las anomalías del acta."""
    c = cambios_desde_resultado()
    if "--sin-materiales" not in sys.argv:
        c += cambios_material_desde_resultado()
    if "--sin-anomalias" not in sys.argv:
        archivos = [f for f in glob.glob(os.path.join(DIR_RESULTADO, "resultado*.xlsx"))
                    if not os.path.basename(f).startswith("~")]
        if archivos:
            ruta = max(archivos, key=os.path.getmtime)
            try:
                df_mo = pd.read_excel(ruta, sheet_name="Mano de obra", dtype=str).fillna("")
                try:
                    df_ma = pd.read_excel(ruta, sheet_name="Materiales", dtype=str).fillna("")
                except Exception:
                    df_ma = None
                c = ajustar_por_anomalias(c, df_mo, df_ma)
            except Exception as e:
                print(f"AVISO: no pude revisar las anomalías de las actas ({str(e)[:80]}); se sigue la regla normal.")
        exportar_acta_al_resultado()              # incluye las actas que se bajaron para ver anomalías
    return c


if __name__ == "__main__" and "--solo-videos" in sys.argv:
    print("=== Revisando en el panel de Reportes de Campo qué órdenes tienen video ===")
    verificar_videos()
    sys.exit(0)

if __name__ == "__main__" and "--desde-resultado" in sys.argv:
    # Solo corrige cobros, leyendo lo mal cobrado del Excel que ya está en RESULTADO
    print("=== Corrigiendo en SIPREM lo mal cobrado según el Excel de RESULTADO ===")
    corregir_cobros(todos_los_cambios(), probar="--probar-cobros" in sys.argv)
    sys.exit(0)

if __name__ == "__main__":
    import builtins as _b, time as _t
    _p0, _tp = _b.print, [_t.time(), None]
    def _print(*a, **k):                          # cronómetro: al empezar cada paso dice cuánto duró el anterior
        txt = " ".join(str(x) for x in a)
        if txt.strip().startswith("=== "):
            if _tp[1]:
                _p0(f"   ⏱ {_tp[1]} tardó {(_t.time() - _tp[0]) / 60:.1f} min", flush=True)
            _tp[0], _tp[1] = _t.time(), txt.strip().strip("= ")[:40]
        _p0(*a, **k)
    _b.print = _print
    # 1) Descarga de SIPREM   2) Verificación.   Con --sin-descarga solo verifica lo que ya hay.
    if "--sin-descarga" not in sys.argv:
        print("=== 1. Descargando de SIPREM ===")
        descargar_siprem()
    if "--sin-actas" not in sys.argv:
        # las actas van ANTES de verificar: de ahí sale la categoría/estrato (TIPO CLIENTE)
        print("\n=== 2. Descargando las actas (de ahí sale el estrato) ===")
        _ords = ordenes_del_reporte()
        if globals().get("ANTES_DE_ACTAS"):       # en la nube: trae de Drive las actas que ya estaban
            globals()["ANTES_DE_ACTAS"](_ords)
        descargar_actas(_ords)
    print("\n=== 3. Verificando mano de obra y materiales (estrato tomado del acta) ===")
    ejecutar_con_animacion(main)
    print("\n=== 3b. Pasando al RESULTADO lo que dice cada acta (irregularidad, pruebas, validaciones) ===")
    exportar_acta_al_resultado()
    if "--sin-actas" not in sys.argv:
        print("\n=== 3c. Revisión final del resultado (órdenes raras) ===")
        if auditar_resultado():
            print("\nSe vuelve a verificar con las actas nuevas...")
            ejecutar_con_animacion(main)
            exportar_acta_al_resultado()
    acumular_resultado()                          # el acumulado nunca borra: agrega y actualiza
    if "--sin-actas" not in sys.argv and "--sin-liberadas" not in sys.argv:
        print("\n=== 3d. Liberadas: ¿ya las volvieron a digitar? (se abre su acta en SIPREM) ===")
        verificar_liberadas_siprem()
    if "--sin-cambios" not in sys.argv:
        print("\n=== 4. Corrigiendo en SIPREM el cobro de las manos de obra mal cobradas ===")
        cambios = todos_los_cambios()             # lee el resultado recién generado (+ anomalías del acta)
        if "--orden" in sys.argv:                 # solo una orden:  --orden 171730966
            una = sys.argv[sys.argv.index("--orden") + 1] if sys.argv.index("--orden") + 1 < len(sys.argv) else ""
            cambios = [c for c in cambios if c["orden"] == una.strip()]
            if not cambios:
                print(f"La orden {una} no tiene manos de obra por corregir en este resultado "
                      "(o lleva inspección/revisión conforme, daño inexistente o conexión corregida, o lo mal cobrado es material).")
        corregir_cobros(cambios, probar="--probar-cobros" in sys.argv)
    if "--sin-videos" not in sys.argv:
        print("\n=== 5. Revisando en el panel de Reportes de Campo qué órdenes tienen video ===")
        verificar_videos()
    print("=== Fin ===")
