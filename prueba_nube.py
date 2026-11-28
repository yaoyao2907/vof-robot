"""Prueba 1 en GitHub: entra a SIPREM sin ventana, abre la consulta de mano de obra
y deja capturas de pantalla para revisar. No cambia nada en SIPREM."""
import os
os.makedirs("salida", exist_ok=True)
os.environ.setdefault("VOF_DIR", os.path.abspath("salida"))
import siprem_mano_obra as s
from playwright.sync_api import sync_playwright

with sync_playwright() as p:
    b = p.chromium.launch(headless=True)
    page = b.new_context(accept_downloads=True, viewport={"width": 1400, "height": 900}).new_page()
    s.siprem_entrar(page)
    page.screenshot(path="salida/1_login.png", full_page=True)
    page.goto("https://www.sipremsol.co/index.php?opcion=Consultas&accion=ManoObra")
    page.wait_for_load_state("networkidle", timeout=60_000)
    page.screenshot(path="salida/2_mano_de_obra.png", full_page=True)
    print("PRUEBA OK: entró a SIPREM desde la nube. Revisa las capturas en 'Artifacts'.")
    b.close()
