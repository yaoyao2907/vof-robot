"""Corrida completa en GitHub: baja de Drive lo necesario, corre siprem_mano_obra.py y sube los resultados.
Variables: SIN_CAMBIOS=1 no toca los cobros en SIPREM (modo prueba)."""
import os, runpy, sys, time
os.environ.setdefault("VOF_DIR", os.path.abspath("vof"))
import nube
import re as _re


class _Tapar:
    """El repo es público: en el log no salen números de orden/NIC/medidor ni nombres de técnicos."""
    NUM = _re.compile(r"\b\d{6,}\b")
    NOM = _re.compile(r"\b[A-ZÁÉÍÓÚÑ]{2,}(?:\s+[A-ZÁÉÍÓÚÑ]{2,}){2,}\b")

    def __init__(self, s):
        self.s = s

    def write(self, t):
        return self.s.write(self.NOM.sub("[nombre]", self.NUM.sub("######", t)))

    def __getattr__(self, k):
        return getattr(self.s, k)


sys.stdout, sys.stderr = _Tapar(sys.stdout), _Tapar(sys.stderr)

t0 = time.time()
nube.preparar()
print(f"   ⏱ preparar (bajar de Drive) tardó {(time.time() - t0) / 60:.1f} min")
args = ["siprem_mano_obra.py"]
if os.environ.get("SIN_CAMBIOS", "1") == "1":
    args.append("--sin-cambios")
    print("MODO PRUEBA: no se corrigen cobros en SIPREM.")
if os.environ.get("MODO", "completa") == "ligera":
    args += ["--sin-videos", "--sin-liberadas"]
    print("MODO LIGERO: sin videos ni revisión de liberadas.")
sys.argv = args
error = None
try:
    runpy.run_path("siprem_mano_obra.py", run_name="__main__", init_globals={"ANTES_DE_ACTAS": nube.bajar_actas})
except SystemExit as e:
    if e.code not in (None, 0):
        error = e
except Exception as e:
    import traceback
    traceback.print_exc()
    error = e
finally:
    print("\n=== Subiendo a Drive lo nuevo ===")
    t1 = time.time()
    nube.subir_cambios()
    print(f"   ⏱ subir a Drive tardó {(time.time() - t1) / 60:.1f} min")
    nube.limpiar_resultados_viejos()
    print(f"\nTiempo total: {(time.time() - t0) / 60:.1f} minutos")
if error:
    raise SystemExit(f"La corrida terminó con error: {error}")
