"""Conexión del robot con la carpeta VOF CAMP de Drive, a través del puente de Apps Script.
Baja lo que el proceso necesita y, al final, sube solo lo nuevo o lo que cambió."""
import base64, fnmatch, os, time
import requests

URL = os.environ["PUENTE_URL"]
ADMIN = os.environ["PUENTE_ADMIN"]
BASE = os.environ["VOF_DIR"]
BAJADOS = {}        # ruta local -> mtime con que se bajó (esos no se vuelven a subir si no cambian)


def llamar(accion, **datos):
    for intento in range(4):
        try:
            r = requests.post(URL, data=__import__("json").dumps(dict(accion=accion, admin=ADMIN, **datos)),
                              headers={"Content-Type": "text/plain;charset=utf-8"}, timeout=300)
            j = r.json()
            if not j.get("ok"):
                raise RuntimeError(j.get("error") or "error del puente")
            return j
        except Exception as e:
            if intento == 3 or "clave" in str(e).lower() or "no existe la carpeta" in str(e).lower():
                raise
            time.sleep(5 * (intento + 1))


def lista(ruta):
    try:
        return llamar("robot_lista", ruta=ruta)["archivos"]
    except RuntimeError as e:
        if "no existe la carpeta" in str(e).lower():
            return []
        raise


def bajar(ruta, archivo):
    j = llamar("robot_bajar", id=archivo["id"])
    destino = os.path.join(BASE, *[x for x in ruta.split("/") if x], archivo["nombre"])
    os.makedirs(os.path.dirname(destino), exist_ok=True)
    with open(destino, "wb") as f:
        f.write(base64.b64decode(j["b64"]))
    t = archivo["t"] / 1000
    os.utime(destino, (t, t))
    BAJADOS[os.path.abspath(destino)] = os.path.getmtime(destino)
    return destino


def bajar_patron(ruta, patron, solo_el_ultimo=False):
    arch = [a for a in lista(ruta) if fnmatch.fnmatch(a["nombre"].lower(), patron.lower())]
    if solo_el_ultimo and arch:
        arch = [max(arch, key=lambda a: a["t"])]
    for a in arch:
        bajar(ruta, a)
        print(f"  Drive → {ruta}/{a['nombre']}")
    return arch


def preparar():
    """Lo que el proceso lee de corridas anteriores."""
    print("Bajando de Drive (VOF CAMP) lo necesario...")
    os.makedirs(BASE, exist_ok=True)
    bajar_patron("", "CATEGORIAS*.xls*")
    bajar_patron("RESULTADO", "resultado*.xlsx", solo_el_ultimo=True)
    bajar_patron("RESULTADO", "acumulado_resultados.xlsx")
    bajar_patron("CAMBIOS REALIZADOS", "cambios_realizados.xlsx")
    bajar_patron("VIDEOS", "videos_consolidado.xlsx")
    registrar_cache()


def registrar_cache():
    """Las actas que GitHub guardó de corridas anteriores (caché) ya están: no se bajan ni se suben otra vez."""
    d = os.path.join(BASE, "ORDENES")
    n = 0
    if os.path.isdir(d):
        for nom in os.listdir(d):
            ruta = os.path.abspath(os.path.join(d, nom))
            if nom.lower().endswith(".pdf") and os.path.getsize(ruta) > 0:
                BAJADOS[ruta] = os.path.getmtime(ruta)
                n += 1
    print(f"Actas guardadas de corridas anteriores (caché de GitHub): {n}")


def bajar_actas(ordenes):
    """Antes de descargar actas de SIPREM: trae de Drive solo las que faltan (de a 6 al tiempo)."""
    from concurrent.futures import ThreadPoolExecutor
    d = os.path.join(BASE, "ORDENES")
    quiero = {f"{o}.pdf" for o in ordenes}
    faltan = {n for n in quiero if not (os.path.exists(os.path.join(d, n)) and os.path.getsize(os.path.join(d, n)) > 0)}
    hay = [a for a in lista("ORDENES") if a["nombre"] in faltan] if faltan else []
    print(f"Actas: {len(quiero) - len(faltan)} ya estaban aquí, {len(hay)} se bajan de Drive, "
          f"{len(faltan) - len(hay)} se descargan de SIPREM.")
    with ThreadPoolExecutor(max_workers=6) as ex:
        for i, _ in enumerate(ex.map(lambda a: bajar("ORDENES", a), hay), 1):
            if i % 25 == 0 or i == len(hay):
                print(f"  {i} de {len(hay)} bajadas de Drive")


def subir_cambios():
    """Sube a Drive todo archivo nuevo o modificado en la corrida (misma carpeta que en VOF CAMP)."""
    n = 0
    for raiz, _, archivos in os.walk(BASE):
        for nom in archivos:
            ruta = os.path.abspath(os.path.join(raiz, nom))
            if nom.startswith("~") or nom.endswith(".part") or nom == "vof_claves.json":
                continue
            if ruta in BAJADOS and abs(os.path.getmtime(ruta) - BAJADOS[ruta]) < 1:
                continue
            rel = os.path.relpath(raiz, BASE).replace("\\", "/")
            rel = "" if rel == "." else rel
            with open(ruta, "rb") as f:
                b64 = base64.b64encode(f.read()).decode()
            llamar("robot_subir", ruta=rel, nombre=nom, b64=b64)
            print(f"  → Drive: {rel + '/' if rel else ''}{nom}")
            n += 1
    print(f"Subidos a Drive: {n} archivos.")


def limpiar_resultados_viejos():
    """Como en el PC: en RESULTADO queda un solo resultado (los anteriores van a la papelera de Drive)."""
    arch = [a for a in lista("RESULTADO") if fnmatch.fnmatch(a["nombre"].lower(), "resultado*.xlsx")]
    if len(arch) > 1:
        ultimo = max(arch, key=lambda a: a["t"])
        for a in arch:
            if a["id"] != ultimo["id"]:
                llamar("robot_papelera", id=a["id"])
                print(f"  Papelera de Drive: RESULTADO/{a['nombre']}")
