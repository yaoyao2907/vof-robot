"""ROBOT 2 — Verificador de fotos de las actas (Tesseract).
Solo órdenes con mano de obra de INSTALACIÓN DE MEDIDOR: busca en las fotos del acta
  1) el número del medidor INSTALADO (el que está escrito en el acta)
  2) el número de la BOLSA DE CUSTODIA (material seriado instalado, p. ej. BMP029477)
Lee con códigos de barras, RapidOCR (foto entera, partida en pedazos agrandados y girada) y Tesseract.
En cada vuelta revisa primero las actas nuevas y después vuelve a mirar todas las que quedaron "REVISAR".
Guarda el resultado en Drive (VALIDACION DE FOTOS/fotos_verificacion*.xlsx).
Uso local:   python fotos_ocr.py "G:\\Mi unidad\\VOF CAMP"
En la nube:  lo corre .github/workflows/fotos.yml (con nube.py para bajar/subir de Drive)."""
import os, re, io, sys, time, datetime, warnings
from concurrent.futures import ProcessPoolExecutor, as_completed

warnings.filterwarnings("ignore")
EN_NUBE = bool(os.environ.get("PUENTE_URL"))
BASE = os.environ.get("VOF_DIR") or (sys.argv[1] if len(sys.argv) > 1 else r"G:\Mi unidad\VOF CAMP")
ORD = os.path.join(BASE, "ORDENES")
CARPETA = "VALIDACION DE FOTOS"                    # G:\Mi unidad\VOF CAMP\VALIDACION DE FOTOS
PARTE, PARTES = int(os.environ.get("PARTE", "0")), int(os.environ.get("PARTES", "1"))
NOMBRE = "fotos_verificacion.xlsx" if PARTES == 1 else f"fotos_verificacion_parte{PARTE + 1}.xlsx"
SAL = os.path.join(BASE, CARPETA, NOMBRE)                # cada robot de fotos escribe su propio archivo
if EN_NUBE:                                         # repo público: el log no muestra órdenes ni nombres
    class _Tapar:
        NUM = re.compile(r"\b\d{6,}\b")
        NOM = re.compile(r"\b[A-ZÁÉÍÓÚÑ]{2,}(?:\s+[A-ZÁÉÍÓÚÑ]{2,}){2,}\b")
        def __init__(self, s): self.s = s
        def write(self, t): return self.s.write(self.NOM.sub("[nombre]", self.NUM.sub("######", t)))
        def __getattr__(self, k): return getattr(self.s, k)
    sys.stdout, sys.stderr = _Tapar(sys.stdout), _Tapar(sys.stderr)
MINUTOS = float(os.environ.get("MINUTOS", "24"))          # tiempo de trabajo por vuelta
COLS = ["Orden", "Fecha acta", "Técnico", "Medidor acta", "Medidor en foto", "Bolsa acta", "Bolsa en foto",
        "Resultado", "Fotos revisadas", "Revisado", "Revisado con IA"]

# mano de obra de instalación de medidor (texto de TRABAJOS EJECUTADOS del acta)
MO_CAMBIO_MEDIDOR = [
    "INST. MEDIDOR", "INST. MEDIDOR MASIVO", "INST. ACTDA Y MEDIDOR", "INST. CAJA Y MEDIDOR",
    "INST. CAJA Y MEDIDOR MASIVO", "INST. MEDIDOR Y ADECUACION DE ACOMETIDA", "INST. MEDIDOR Y ADECUACION DE CAJA",
    "INST. MEDIDOR Y ADECUACION DE CAJA Y ACOMETIDA", "INST. COMPLETA SUMINISTRO MD", "INST. COMPLETA SUMINISTRO MASIVO MD",
    "SUMINISTRO REQUIERE NORMALIZACION CON MEDIDOR", "REVISADO REQUIERE NORMALIZACION CON MEDIDOR",
    "CAMBIO DE MEDIDOR MD", "INSTALACION/CAMBIO DE MEDIDOR MD"]
RE_INST = re.compile("|".join(re.escape(m).replace(r"\ ", r"\s+") for m in MO_CAMBIO_MEDIDOR), re.I)
DESDE = datetime.date.today().replace(day=1)          # solo actas de este mes


def _pdf(ruta):
    import pymupdf
    return pymupdf.open(ruta)


def datos_acta(ruta):
    """Del acta: ¿tiene mano de obra de instalación? número del medidor instalado y de la bolsa."""
    d = _pdf(ruta)
    tx = "\n".join(d[i].get_text() for i in range(min(3, len(d))))
    d.close()
    up = tx.upper()
    i0 = up.find("TRABAJOS EJECUT")
    i1 = up.find("MATERIAL INSTALADO", i0 + 1) if i0 >= 0 else -1
    trab = up[i0: i1 if i1 > 0 else i0 + 1500] if i0 >= 0 else ""
    r = {"inst": bool(RE_INST.search(trab)), "medidor": "", "bolsa": "", "fecha": "", "tecnico": ""}
    i = up.find("DATOS DEL MEDIDOR INSTALADO")
    if i >= 0:
        tramo = up[i: i + 400]
        m = re.search(r"PROTOCOLO\s*\n\s*(SI|NO)?\s*\n?\s*([0-9A-Z\-]{5,})", tramo)
        if m and re.search(r"\d{4,}", m.group(2)):
            r["medidor"] = m.group(2).strip("-")
    m = re.search(r"MATERIAL SERIADO INSTALADO\s*\n([^\n]*)", up)
    if m:
        for s in re.split(r"\s*-\s*|\s+", m.group(1)):
            if re.fullmatch(r"B[A-Z]{1,3}\d{4,}", s):
                r["bolsa"] = s
    m = re.search(r"FECHA:\s*(\d{1,2}/\d{1,2}/\d{4})", up)
    r["fecha"] = m.group(1) if m else ""
    m = re.search(r"TECNICO:\s*([A-ZÁÉÍÓÚÑ ]+?)(?:;|\s{2,}|\n|CT:|MT:|$)", up)
    r["tecnico"] = m.group(1).strip() if m else ""
    return r


def _limpio(t):
    t = re.sub(r"[^A-Z0-9]", "", t.upper())
    return t


def _norm_dig(t):
    """Confusiones típicas del OCR al leer números."""
    return t.translate(str.maketrans({"O": "0", "Q": "0", "D": "0", "I": "1", "L": "1", "|": "1",
                                      "Z": "2", "S": "5", "B": "8", "G": "6", "T": "7"}))


def _aparece(objetivo, texto):
    """¿El número aparece en el texto? Permite 1 carácter mal leído (8+ cifras) y prefijo de letras dudoso."""
    if not objetivo:
        return False
    obj = _limpio(objetivo)
    letras = re.match(r"[A-Z]*", obj).group(0)
    dig = obj[len(letras):]
    t = _norm_dig(_limpio(texto))
    dig = _norm_dig(dig)
    if len(dig) < 5:
        return False
    if dig in t:
        return True
    tol = 1 if len(dig) >= 7 else 0
    n = len(dig)
    for k in range(len(t) - n + 1):
        if sum(a != b for a, b in zip(dig, t[k:k + n])) <= tol:
            return True
    return False


_RAPID = None


def _rapid(g):
    """RapidOCR (modelos de PaddleOCR, gratis, en CPU): lee números pequeños y torcidos que Tesseract no ve.
    Devuelve el texto leído ('' si no está instalado)."""
    global _RAPID
    if _RAPID is False:
        return ""
    try:
        if _RAPID is None:
            from rapidocr_onnxruntime import RapidOCR
            _RAPID = RapidOCR()
        import numpy as np
        r, _ = _RAPID(np.array(g.convert("RGB")))
        return " ".join(x[1] for x in (r or []))
    except ImportError:
        _RAPID = False
        return ""
    except Exception:
        return ""


def _trozos(im, n=3, zoom=2):
    """Parte la foto en n x n pedazos que se montan a la mitad (para no cortar el número) y agranda cada uno."""
    from PIL import Image
    W, H = im.size
    tw, th = int(W / n * 1.5), int(H / n * 1.5)
    xs = sorted({min(int(i * W / n), max(0, W - tw)) for i in range(n)})
    ys = sorted({min(int(i * H / n), max(0, H - th)) for i in range(n)})
    for y in ys:
        for x in xs:
            c = im.crop((x, y, min(W, x + tw), min(H, y + th)))
            yield c.resize((c.width * zoom, c.height * zoom), Image.LANCZOS)


def revisar(ruta):
    """Revisa una acta. Devuelve la fila del resultado (o None si no aplica)."""
    import pytesseract
    from PIL import Image, ImageOps
    orden = os.path.splitext(os.path.basename(ruta))[0]
    try:
        a = datos_acta(ruta)
    except Exception as e:
        return {"Orden": orden, "Resultado": f"ERROR leyendo acta: {str(e)[:60]}"}
    try:
        f_ = datetime.datetime.strptime(a["fecha"], "%d/%m/%Y").date()
    except Exception:
        f_ = None
    if f_ and f_ < DESDE:
        return {"Orden": orden, "_viejo": True}          # de meses anteriores: no se revisa
    if not a["inst"] or not a["medidor"]:
        return {"Orden": orden, "_no_aplica": True}
    buscar = {"med": a["medidor"], "bol": a["bolsa"]}
    hallado = {"med": False, "bol": not a["bolsa"]}
    d = _pdf(ruta)
    imgs, vistos = [], set()
    for p in range(1, len(d)):                         # las fotos van de la página 2 en adelante
        for info in d[p].get_image_info(xrefs=True):
            x = info.get("xref")
            if not x or x in vistos:
                continue
            vistos.add(x)
            b = info["bbox"]
            if (b[2] - b[0]) < 60 or (b[3] - b[1]) < 45:    # solo se saltan logos e iconos diminutos
                continue
            imgs.append(x)
    from pyzbar.pyzbar import decode as _dec, ZBarSymbol
    _SIM = [ZBarSymbol.CODE128, ZBarSymbol.CODE39, ZBarSymbol.CODE93, ZBarSymbol.EAN13, ZBarSymbol.I25, ZBarSymbol.QRCODE]
    decode = lambda g: _dec(g, symbols=_SIM)
    n_fotos, guardadas = 0, []
    # 1) códigos de barras (el medidor y la bolsa traen el número con código de barras): rápido y seguro
    for x in imgs:
        if all(hallado.values()):
            break
        try:
            im = Image.open(io.BytesIO(d.extract_image(x)["image"])).convert("L")
        except Exception:
            continue
        n_fotos += 1
        guardadas.append(im)
        lado = max(im.size)
        for esc in ((1.0, 0.5) if lado > 1400 else (1.0, 2.0)):
            g = im if esc == 1.0 else im.resize((int(im.width * esc), int(im.height * esc)))
            for ang in (0, 90):
                try:
                    codigos = " ".join(c.data.decode("latin-1") for c in decode(g.rotate(ang, expand=True) if ang else g))
                except Exception:
                    codigos = ""
                for k in hallado:
                    if not hallado[k] and _aparece(buscar[k], codigos):
                        hallado[k] = True
            if all(hallado.values()):
                break
    # 1b) RapidOCR: primero la foto entera, luego partida en pedazos agrandados x2 (medidor pequeño o lejos)
    #     y por último girada 90°/270°. Lee bien números inclinados, que Tesseract casi nunca ve.
    tope = time.time() + float(os.environ.get("SEG_RAPID", "300"))
    for fase in ("entera", "trozos", "girada"):
        for im in guardadas:
            if all(hallado.values()) or time.time() > tope:
                break
            if fase == "entera":
                partes = [im]
            elif fase == "trozos":
                partes = _trozos(im, 3, 2)
            else:
                partes = [im.rotate(90, expand=True), im.rotate(270, expand=True)]
            for g in partes:
                txt = _rapid(g)
                for k in hallado:
                    if not hallado[k] and _aparece(buscar[k], txt):
                        hallado[k] = True
                if all(hallado.values()) or time.time() > tope:
                    break
            if _RAPID is False:
                break
    # 2) lo que falte, por lectura de texto (Tesseract), derechas y giradas
    tope = time.time() + float(os.environ.get("SEG_TESS", "90"))
    puntos = {}
    for angulos in ((0,), (90, 270)):
        for im in guardadas:
            if all(hallado.values()) or time.time() > tope:
                break
            lado = max(im.size)
            g = im.resize((int(im.width * 1400 / lado), int(im.height * 1400 / lado))) if lado != 1400 else im
            g = ImageOps.autocontrast(g)
            for ang in angulos:
                txt = pytesseract.image_to_string(g.rotate(ang, expand=True) if ang else g, config="--psm 11")
                if ang == 0:
                    puntos[id(im)] = len(re.findall(r"\d", txt))       # fotos con más números = más probables
                for k in hallado:
                    if not hallado[k] and _aparece(buscar[k], txt):
                        hallado[k] = True
                if all(hallado.values()):
                    break
    # 2b) etiquetas pequeñas: se corta la foto en cuadritos, se agranda cada uno x5 y se leen solo números
    tope = time.time() + float(os.environ.get("SEG_CUADROS", "120"))
    for im in sorted(guardadas, key=lambda i: -puntos.get(id(i), 0)):
        if all(hallado.values()) or time.time() > tope:
            break
        g = im
        if max(g.size) > 900:
            f_ = 900 / max(g.size)
            g = g.resize((int(g.width * f_), int(g.height * f_)))
        W, H = g.size
        T, paso = 160, 80
        for y in range(0, max(1, H - T + 1), paso):
            if all(hallado.values()) or time.time() > tope:
                break
            for x in range(0, max(1, W - T + 1), paso):
                c = ImageOps.autocontrast(g.crop((x, y, x + T, y + T)).resize((T * 4, T * 4), Image.LANCZOS))
                txt = pytesseract.image_to_string(c, config="--psm 6 -c tessedit_char_whitelist=0123456789")
                for k in hallado:
                    if not hallado[k] and _aparece(buscar[k], txt):
                        hallado[k] = True
                if all(hallado.values()) or time.time() > tope:
                    break
    d.close()
    # 3) lo que todavía falte: la IA de imágenes (Gemini con las claves de la página) lee los seriales.
    #    No se le dice qué número buscamos: transcribe lo que ve y aquí se compara (así no "inventa" que sí).
    por_ia, ia_ok = set(), all(hallado.values())
    if not all(hallado.values()) and EN_NUBE and os.environ.get("FOTOS_IA", "0") == "1":
        try:
            leidos = leer_con_ia(guardadas)
            ia_ok = True
            for k in hallado:
                if not hallado[k] and _aparece(buscar[k], " ".join(leidos)):
                    hallado[k] = True
                    por_ia.add(k)
        except Exception as e:
            print(f"  IA no disponible: {str(e)[:80]}", flush=True)
    d = None
    med = ("SÍ (IA)" if "med" in por_ia else "SÍ") if hallado["med"] else "NO SE VE"
    bol = "NO APLICA" if not a["bolsa"] else (("SÍ (IA)" if "bol" in por_ia else "SÍ") if hallado["bol"] else "NO SE VE")
    res = "OK" if med.startswith("SÍ") and (bol.startswith("SÍ") or bol == "NO APLICA") else "REVISAR"
    return {"Orden": orden, "Fecha acta": a["fecha"], "Técnico": a["tecnico"], "Medidor acta": a["medidor"],
            "Medidor en foto": med, "Bolsa acta": a["bolsa"] or "—", "Bolsa en foto": bol, "Resultado": res,
            "Fotos revisadas": n_fotos, "Revisado": datetime.datetime.now().strftime("%d/%m/%Y %H:%M"),
            "Revisado con IA": ("SI2" if por_ia else "R3")}   # R3: Tesseract + RapidOCR por pedazos


def ordenes_del_mes():
    """Órdenes de este mes con mano de obra de cambio/instalación de medidor, según el acumulado de resultados."""
    import pandas as pd
    ruta = os.path.join(BASE, "RESULTADO", "acumulado_resultados.xlsx")
    if EN_NUBE:
        try:
            import nube
            nube.bajar_patron("RESULTADO", "acumulado_resultados.xlsx")
        except Exception as e:
            print("No pude bajar el acumulado:", e)
    if not os.path.exists(ruta):
        print("No está el acumulado: se revisan las actas por su texto.")
        return None
    a = pd.read_excel(ruta, sheet_name="Acciones", dtype=str).fillna("")
    f = pd.to_datetime(a["Fecha"], dayfirst=True, errors="coerce").dt.date
    ok = (f >= DESDE) & a["Mano de obra"].str.upper().str.contains(RE_INST.pattern, regex=True)
    return set(a.loc[ok, "Orden"].str.strip())


PROMPT_IA = ("Eres un verificador de fotos de órdenes de servicio de energía. En estas fotos busca y TRANSCRIBE "
             "exactamente, carácter por carácter, todos los números de serie que veas impresos en: (a) la placa o "
             "etiqueta de los MEDIDORES de energía (número de serie, normalmente de 7 a 10 dígitos, a veces con "
             "código de barras), y (b) las BOLSAS DE CUSTODIA o de seguridad (código impreso tipo BMG004800 o "
             "BMP029477, junto a un código de barras). No inventes ni completes números que no se lean bien; si un "
             "carácter no se distingue, omite ese número. Ignora fechas, coordenadas, direcciones, lecturas del "
             "display y números escritos a mano en la planilla. Responde SOLO JSON: "
             '{"medidores": ["..."], "bolsas": ["..."]}')


def leer_con_ia(imagenes):
    """Manda las fotos (en lotes) a la IA del puente y devuelve todos los seriales que leyó."""
    import base64
    import nube
    fotos = []
    for im in imagenes:                                # todas las fotos, del tamaño que sean
        g = im.copy()
        g.thumbnail((1280, 1280))
        b = io.BytesIO()
        g.convert("L").save(b, "JPEG", quality=82)
        fotos.append(base64.b64encode(b.getvalue()).decode())
    vistos = []
    for i in range(0, len(fotos), 12):
        r = nube.llamar("robot_ia", texto=PROMPT_IA, imagenes=fotos[i:i + 12])
        dat = r.get("datos") or {}
        for k in ("medidores", "bolsas"):
            vistos += [str(x) for x in (dat.get(k) or [])]
    return vistos


def cargar_previo():
    """Lo propio (este robot) y lo que ya hicieron los demás robots de fotos (para no repetir)."""
    import pandas as pd, glob
    global REVISAR_TODAS
    propio, na_propio, otros = pd.DataFrame(columns=COLS), set(), set()
    ok_todas, rev = set(), set()
    for ruta in glob.glob(os.path.join(BASE, CARPETA, "fotos_verificacion*.xlsx")):
        if ruta.endswith("_tmp.xlsx"):
            continue
        try:
            x = pd.ExcelFile(ruta)
            df = pd.read_excel(x, sheet_name="Fotos", dtype=str).fillna("")
            na = set(pd.read_excel(x, sheet_name="No aplica", dtype=str).fillna("")["Orden"]) \
                if "No aplica" in x.sheet_names else set()
        except Exception as e:
            print("No pude leer un resultado anterior:", str(e)[:60])
            continue
        ok_todas |= set(df.loc[df["Resultado"] == "OK", "Orden"])
        rev |= set(df.loc[df["Resultado"] != "OK", "Orden"])
        if os.path.abspath(ruta) == os.path.abspath(SAL):
            propio, na_propio = df, na
        else:
            if "Revisado con IA" not in df.columns:
                df["Revisado con IA"] = ""
            otros |= set(df.loc[df["Resultado"] == "OK", "Orden"]) | na   # las "REVISAR" se vuelven a mirar
    REVISAR_TODAS = rev - ok_todas                 # mismas para todos los ayudantes (reparto parejo)
    return propio, na_propio, otros


REVISAR_TODAS = set()
def guardar(df, no_aplica):
    import pandas as pd
    from openpyxl.styles import PatternFill, Font
    os.makedirs(os.path.dirname(SAL), exist_ok=True)
    df = df.drop_duplicates("Orden", keep="last").sort_values("Orden", ascending=False)
    res = pd.DataFrame([["Revisadas (con instalación de medidor)", len(df)],
                        ["OK (medidor y bolsa en la foto)", int((df["Resultado"] == "OK").sum())],
                        ["Revisar (no se ve el número en las fotos)", int((df["Resultado"] == "REVISAR").sum())],
                        ["Actas sin instalación de medidor (no aplica)", len(no_aplica)],
                        ["Última vuelta", datetime.datetime.now().strftime("%d/%m/%Y %H:%M")]],
                       columns=["Dato", "Valor"])
    tmp = SAL[:-5] + "_tmp.xlsx"
    with pd.ExcelWriter(tmp, engine="openpyxl") as w:
        df.reindex(columns=COLS).fillna("").to_excel(w, sheet_name="Fotos", index=False)
        res.to_excel(w, sheet_name="Resumen", index=False)
        pd.DataFrame(sorted(no_aplica), columns=["Orden"]).to_excel(w, sheet_name="No aplica", index=False)
        ws = w.book["Fotos"]
        rojo, verde = PatternFill("solid", fgColor="F8D7DA"), PatternFill("solid", fgColor="D4EDDA")
        for c in ws[1]:
            c.font = Font(bold=True)
        for fila in ws.iter_rows(min_row=2):
            for c in fila:
                if c.value == "NO SE VE" or c.value == "REVISAR":
                    c.fill = rojo
                elif c.value in ("SÍ", "SÍ (IA)", "OK"):
                    c.fill = verde
        for ws in w.book.worksheets:
            ws.freeze_panes = "A2"
            ws.auto_filter.ref = ws.dimensions
            for col in ws.columns:
                ws.column_dimensions[col[0].column_letter].width = min(40, max(10, max(len(str(x.value or "")) for x in col) + 2))
    os.replace(tmp, SAL)


def main():
    import pandas as pd
    t0 = time.time()
    if EN_NUBE:
        import nube
        nube.bajar_patron(CARPETA, "fotos_verificacion*.xlsx")
    df, no_aplica, otros = cargar_previo()
    objetivo = ordenes_del_mes()
    if EN_NUBE and "Revisado con IA" not in df.columns:
        df["Revisado con IA"] = ""
    # las que quedaron "REVISAR" (o con error) se vuelven a revisar en CADA vuelta, después de las nuevas.
    # No se borran del resultado: si esta vuelta no alcanza a repasarlas, siguen como estaban.
    repasar = (set(df.loc[df["Resultado"] != "OK", "Orden"]) - otros) | REVISAR_TODAS
    hechas = (set(df["Orden"]) - repasar) | no_aplica | otros
    locales = {f[:-4] for f in os.listdir(ORD) if f.lower().endswith(".pdf")} if os.path.isdir(ORD) else set()
    if EN_NUBE:                                         # las que están en Drive y no en la caché se bajan al ir
        en_drive = {a["nombre"][:-4]: a for a in nube.lista("ORDENES") if a["nombre"].lower().endswith(".pdf")}
    else:
        en_drive = {}
    if objetivo is not None:                          # guía: el acumulado dice cuáles tienen esa mano de obra
        en_drive = {o: a for o, a in en_drive.items() if o in objetivo}
        locales = {o for o in locales if o in objetivo}
        print(f"Del acumulado: {len(objetivo)} órdenes de este mes con mano de obra de cambio/instalación de medidor "
              f"({len(objetivo - locales - set(en_drive))} todavía sin acta)")
    else:                                             # sin acumulado: por fecha del archivo
        corte = time.mktime((DESDE - datetime.timedelta(days=2)).timetuple())
        locales = {o for o in locales if os.path.getmtime(os.path.join(ORD, f"{o}.pdf")) >= corte}
        en_drive = {o: a for o, a in en_drive.items() if a.get("t", 0) / 1000 >= corte}
    pend = sorted((locales | set(en_drive)) - hechas, reverse=True)
    pend = [o for o in pend if o not in repasar] + [o for o in pend if o in repasar]   # primero las nuevas
    if PARTES > 1:                                   # reparto parejo: se reparten como cartas, una a cada uno
        total = len(pend)                            # (nuevas y REVISAR quedan igual de repartidas)
        pend = [o for i, o in enumerate(pend) if i % PARTES == PARTE]
        print(f"Ayudante de fotos {PARTE + 1} de {PARTES}: de {total} pendientes me tocan {len(pend)} "
              f"({sum(o in repasar for o in pend)} REVISAR)")
    print(f"Actas: {len(locales | set(en_drive))} | ya revisadas: {len(hechas)} | pendientes: {len(pend)} "
          f"(de ellas {sum(o in repasar for o in pend)} 'REVISAR' que se vuelven a mirar)")
    filas, nuevas_na, n, viejos = [], set(), 0, set()
    limite = t0 + MINUTOS * 60
    # primero las que ya están aquí (caché); de Drive se bajan pocas por vuelta (son pesadas)
    md = int(os.environ.get("MAX_DRIVE", "100000"))
    nue = [o for o in pend if o not in repasar]
    rep = [o for o in pend if o in repasar]
    pend = ([o for o in nue if o in locales] + [o for o in nue if o not in locales][:md] +
            [o for o in rep if o in locales] + [o for o in rep if o not in locales][:md])

    def subir():
        if EN_NUBE:
            nube.llamar("robot_subir", ruta=CARPETA, nombre=NOMBRE,
                        b64=__import__("base64").b64encode(open(SAL, "rb").read()).decode())

    def parcial():
        guardar(pd.concat([df, pd.DataFrame(filas)], ignore_index=True).fillna(""), no_aplica | nuevas_na)
        subir()
        print(f"  … guardado parcial: {n} actas en esta vuelta", flush=True)

    ult_guardado = time.time()
    trab = max(2, os.cpu_count() or 2)
    ex = ProcessPoolExecutor(max_workers=trab)
    futs, it = {}, iter(pend)

    def lanzar():
        for o in it:
            if time.time() > limite:
                return
            try:
                r = os.path.join(ORD, f"{o}.pdf")
                if not os.path.exists(r):
                    nube.bajar("ORDENES", en_drive[o])
                futs[ex.submit(revisar, r)] = o
                return
            except Exception as e:
                print(f"  no pude traer un acta: {str(e)[:60]}")
    for _ in range(trab * 2):
        lanzar()
    while futs and time.time() < limite + 180:          # tope duro: 3 min después del límite se corta
        listos = [f for f in futs if f.done()]
        if not listos:
            time.sleep(0.5)
            continue
        for f in listos:
            o = futs.pop(f)
            try:
                r = f.result()
            except Exception as e:
                r = {"Orden": o, "Resultado": f"ERROR: {str(e)[:60]}"}
            n += 1
            if r.get("_viejo"):
                viejos.add(o)
            elif r.get("_no_aplica"):
                nuevas_na.add(o)
            else:
                filas.append(r)
            lanzar()
        if time.time() - ult_guardado > 300:            # cada 5 min deja el avance en Drive
            parcial()
            ult_guardado = time.time()
    ex.shutdown(wait=False, cancel_futures=True)
    df = pd.concat([df, pd.DataFrame(filas)], ignore_index=True).fillna("")
    no_aplica |= nuevas_na
    guardar(df, no_aplica)
    quedan = len(pend) - n
    print(f"\nEsta vuelta: {n} actas ({len(filas)} con instalación de medidor). Quedan pendientes: {max(0, quedan)}. "
          f"Tiempo: {(time.time() - t0) / 60:.1f} min")
    try:
        open(os.path.join(BASE, f".fotos_pendientes{PARTE}"), "w").write(str(max(0, quedan)))
    except Exception:
        pass
    subir()
    print("Resultado guardado: VALIDACION DE FOTOS/fotos_verificacion.xlsx")
    os._exit(0)                                          # no esperar actas que quedaron a medias


if __name__ == "__main__":
    main()
