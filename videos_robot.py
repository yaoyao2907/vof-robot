"""ROBOT 3 — Videos: revisa en el Panel de Reportes de Campo TODAS las órdenes del consolidado de videos
(VOF CAMP/VIDEOS/videos_consolidado.xlsx) que todavía NO tienen "SÍ" en "LO SUBIÓ AL APLICATIVO",
sin importar la fecha. Las que ya están en SÍ no se tocan. Las demás se buscan una por una, cada vuelta.
Al final vuelve a bajar el consolidado (por si la corrida lo cambió mientras tanto), le pone los SÍ
encontrados y lo sube a Drive."""
import os, re, sys, time, datetime, base64

os.environ.setdefault("VOF_DIR", os.path.abspath("vof"))
import nube
import siprem_mano_obra as S

MINUTOS = float(os.environ.get("MINUTOS", "25"))


class _Tapar:                                   # repo público: el log no muestra órdenes ni nombres
    NUM = re.compile(r"\b\d{6,}\b")
    NOM = re.compile(r"\b[A-ZÁÉÍÓÚÑ]{2,}(?:\s+[A-ZÁÉÍÓÚÑ]{2,}){2,}\b")
    def __init__(self, s): self.s = s
    def write(self, t): return self.s.write(self.NOM.sub("[nombre]", self.NUM.sub("######", t)))
    def __getattr__(self, k): return getattr(self.s, k)


sys.stdout, sys.stderr = _Tapar(sys.stdout), _Tapar(sys.stderr)


def bajar_consolidado():
    try:
        nube.bajar_patron("VIDEOS", S.VIDEOS_ARCHIVO)
    except Exception as e:
        print("No pude bajar el consolidado de videos:", str(e)[:80])
    return S.videos_cargar() or {}


def entrar(page):
    page.goto(S.PANEL_URL + "/admin/login", timeout=60_000)
    page.wait_for_load_state("domcontentloaded")
    r = page.request.post(S.PANEL_URL + "/admin/login", data={"user": S.PANEL_USUARIO, "pass": S.PANEL_CLAVE},
                          timeout=60_000)
    j = r.json() if r.ok else {}
    if not j.get("ok"):
        raise RuntimeError("el panel no dejó entrar: " + str(j.get("error") or r.status))
    page.goto(S.PANEL_URL + "/admin", timeout=60_000)
    page.wait_for_load_state("domcontentloaded")
    page.wait_for_timeout(1500)
    pest = page.locator('button, a, [role="tab"]').filter(has_text=re.compile(r"^\W*Reportes\s*$"))
    (pest.first if pest.count() else page.get_by_text("Reportes", exact=True).first).click()
    page.locator('input[placeholder*="ORDEN" i]').first.wait_for(state="visible", timeout=30_000)
    page.wait_for_timeout(800)


def leer_tabla(page, con_video):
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
        if m:
            n = int(re.sub(r"\D", "", arch) or 0) if re.search(r"\d", arch or "") else 1
            con_video[m.group(0)] = max(con_video.get(m.group(0), 0), n)


def buscar(page, orden):
    f = page.locator('input[type="date"]')
    if f.count() >= 2:
        f.nth(0).fill("")
        f.nth(1).fill("")
    page.locator('input[placeholder*="ORDEN" i]').first.fill(orden)
    page.locator('button:has-text("Buscar")').first.click()
    page.wait_for_timeout(1200)
    try:
        page.wait_for_load_state("networkidle", timeout=15_000)
    except Exception:
        pass


def main():
    from playwright.sync_api import sync_playwright
    t0 = time.time()
    h = datetime.datetime.now()
    cons = bajar_consolidado()
    pend = [o for o, d in cons.items() if d.get("LO SUBIÓ AL APLICATIVO") != "SÍ"]
    # primero las que hace más tiempo no se revisan
    pend.sort(key=lambda o: cons[o].get("Última revisión") or "")
    print(f"Consolidado: {len(cons)} órdenes | ya con video (SÍ): {len(cons) - len(pend)} | a revisar: {len(pend)}")
    if not pend:
        return
    con_video, revisadas = {}, []
    with sync_playwright() as p:
        b = p.chromium.launch(headless=True)
        page = b.new_page()
        entrar(page)
        print("Entré al panel de videos.")
        for k, o in enumerate(pend, 1):
            if time.time() - t0 > MINUTOS * 60:
                break
            try:
                buscar(page, o)
                leer_tabla(page, con_video)
                revisadas.append(o)
            except Exception as e:
                print(f"  falló una búsqueda: {str(e)[:60]}; vuelvo a entrar")
                try:
                    entrar(page)
                except Exception:
                    break
            if k % 25 == 0:
                print(f"  {k}/{len(pend)} revisadas · con video: {sum(1 for x in revisadas if con_video.get(x))}")
        b.close()
    ahora = datetime.datetime.now().strftime("%d/%m/%Y %H:%M")
    # se vuelve a bajar por si la corrida lo cambió mientras tanto, y se mezcla
    cons = bajar_consolidado()
    nuevos = 0
    for o in revisadas:
        d = cons.get(o)
        if not d or d.get("LO SUBIÓ AL APLICATIVO") == "SÍ":
            continue
        d["Última revisión"] = ahora
        if con_video.get(o):
            d["LO SUBIÓ AL APLICATIVO"] = "SÍ"
            d["Archivos en el panel"] = str(con_video[o])
            d["Video encontrado el"] = ahora
            d["Búsqueda"] = "ENCONTRADO"
            nuevos += 1
        else:
            d["LO SUBIÓ AL APLICATIVO"] = "NO"
            d["Búsqueda"] = "ACTIVA (robot de videos)"
    ruta = S.videos_guardar(cons)
    if ruta:
        nube.llamar("robot_subir", ruta="VIDEOS", nombre=S.VIDEOS_ARCHIVO,
                    b64=base64.b64encode(open(ruta, "rb").read()).decode())
    print(f"Esta vuelta: {len(revisadas)} revisadas, {nuevos} ahora SÍ tienen video, "
          f"{len(pend) - len(revisadas)} quedan para la próxima. Tiempo: {(time.time() - t0) / 60:.1f} min")


if __name__ == "__main__":
    main()
