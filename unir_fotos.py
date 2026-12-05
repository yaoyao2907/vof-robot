"""Robot unificador de fotos: junta fotos_verificacion.xlsx + parte1..parte10 en UN solo archivo
(VOF CAMP/VALIDACION DE FOTOS/fotos_verificacion.xlsx). Si una orden sale en varios, gana la revisión más nueva."""
import os, sys, glob, base64, datetime
os.environ["PARTES"] = "1"                       # así fotos_ocr apunta al archivo único
os.environ.setdefault("VOF_DIR", os.path.abspath("vof"))
import pandas as pd
import nube
import fotos_ocr as F

nube.bajar_patron(F.CARPETA, "fotos_verificacion*.xlsx")
filas, na = [], set()
for ruta in glob.glob(os.path.join(F.BASE, F.CARPETA, "fotos_verificacion*.xlsx")):
    if ruta.endswith("_tmp.xlsx"):
        continue
    x = pd.ExcelFile(ruta)
    filas.append(pd.read_excel(x, sheet_name="Fotos", dtype=str).fillna(""))
    if "No aplica" in x.sheet_names:
        na |= set(pd.read_excel(x, sheet_name="No aplica", dtype=str).fillna("")["Orden"])
df = pd.concat(filas, ignore_index=True).fillna("") if filas else pd.DataFrame(columns=F.COLS)
df["_t"] = pd.to_datetime(df["Revisado"], dayfirst=True, errors="coerce")
df = df.sort_values("_t").drop_duplicates("Orden", keep="last").drop(columns="_t")
na -= set(df["Orden"])
F.guardar(df, na)
nube.llamar("robot_subir", ruta=F.CARPETA, nombre="fotos_verificacion.xlsx",
            b64=base64.b64encode(open(F.SAL, "rb").read()).decode())
print(f"Unificado: {len(df)} órdenes ({int((df['Resultado'] == 'OK').sum())} OK, "
      f"{int((df['Resultado'] != 'OK').sum())} REVISAR) + {len(na)} sin instalación → fotos_verificacion.xlsx")
