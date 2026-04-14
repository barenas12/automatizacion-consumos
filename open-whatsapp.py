import sys
import io
import os
import time
import pandas as pd
from selenium import webdriver
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.common.by import By
from webdriver_manager.chrome import ChromeDriverManager

sys.stdout.reconfigure(encoding="utf-8")

fecha_inicio = os.environ.get("FECHA_INICIO_WA", "2026-03-01")
fecha_fin    = os.environ.get("FECHA_FIN_WA",    "2026-03-31")
ruta_cw      = os.environ.get("RUTA_WA", r"C:\Users\SISTEMAS\Documents\Consumos\consumos_whatsapp.xlsx")

print(f"Procesando WhatsApp: {fecha_inicio} a {fecha_fin}")

# ── Selenium ──────────────────────────────────────────────────────────────────
opciones = Options()
opciones.add_argument("--disable-extensions")
opciones.add_argument("--no-sandbox")

driver = webdriver.Chrome(service=Service(ChromeDriverManager().install()), options=opciones)
driver.set_page_load_timeout(300)
driver.set_script_timeout(300)

url = f"https://gestionvirtual.co/arcsas/v2/whatsapp_informe_masivos.php?fecha_inicio={fecha_inicio}&fecha_fin={fecha_fin}"

print("Cargando pagina WhatsApp...")
try:
    driver.get(url)
except Exception as e:
    print(f"Advertencia al cargar: {e} - intentando continuar...")

try:
    WebDriverWait(driver, 240).until(EC.presence_of_element_located((By.TAG_NAME, "body")))
    time.sleep(5)
except Exception as e:
    print(f"Timeout esperando body: {e}")

texto = driver.find_element(By.TAG_NAME, "body").text
driver.quit()

print(texto[:300])

df_wa = pd.read_csv(io.StringIO(texto), sep=";")
print("Columnas:", df_wa.columns.tolist())

estados_excluir = ["failed", "canceled", "pending"]
df_wa_filter = df_wa[~df_wa["ESTADO"].isin(estados_excluir)]

df_wa_dept = df_wa_filter.groupby(["DEPARTAMENTO", "USUARIO"]).size().reset_index(name="UNIDADES")
print(df_wa_dept)

# ── Cargar consumos_whatsapp.xlsx ─────────────────────────────────────────────
cw = pd.read_excel(ruta_cw)

for col in ["Consumo en Unidades", "Restante en Unidades", "Presupuesto en unidades",
            "Consumo en Dinero", "Restante en Dinero", "Presupuesto en Dinero"]:
    cw[col] = pd.to_numeric(cw[col], errors="coerce").fillna(0)

# ── Mapeo (USUARIO, DEPARTAMENTO_WEB) → (Departamento Excel, Sede) ────────────
user_mapping = {
    ("Jhon David Ochoa Silva",           "Banco W"):                                ("Banco W",                                        "Bello"),
    ("Jhon David Ochoa Silvia",          "Banco W"):                                ("Banco W",                                        "Bello"),
    ("Sergio Danny Cuartas ",            "Coopantex"):                              ("Coopantex",                                      "Bello"),
    ("Katherine Gomez Velasquez",        "Coopantex"):                              ("Coopantex (Jurídico)",                           "Bello"),
    ("Sergio Danny Cuartas ",            "Cooperativa Financiera de Antioquia"):    ("Cooperativa Financiera de Antioquia",            "Bello"),
    ("Sergio Danny Cuartas ",            "CFA"):                                    ("CFA (Jurídico)",                                 "Bello"),
    ("Sergio Danny Cuartas ",            "Cotrafa"):                                ("Cotrafa",                                        "Bello"),
    ("Katherine Gomez Velasquez",        "Cotrafa"):                                ("Cotrafa (Jurídico)",                             "Bello"),
    ("Sergio Danny Cuartas ",            "Credito 365"):                            ("Crédito 365",                                   "Bello"),
    ("John Alexis Guarin Betancur",      "Credito 365"):                            ("Crédito 365",                                   "Bello"),
    ("John Alexis Guarin Betancur",      "Crédito 365 Propia 1"):                   ("Crédito 365 Propia 1",                          "Bello"),
    ("John Alexis Guarin Betancur",      "Crédito 365 Propia 2"):                   ("Crédito 365 Propia 2",                          "Bello"),
    ("Sergio Danny Cuartas ",            "Doctor Peso"):                            ("Doctor Peso",                                   "Bello"),
    ("John Alexis Guarin Betancur",      "Doctor Peso"):                            ("Doctor Peso",                                   "Bello"),
    ("John Daniel Vasco Granados",       "Dr.Peso Propia"):                         ("Dr.Peso Propia 1",                              "Bello"),
    ("John Daniel Vasco Granados",       "Dr.Peso Propia 2"):                       ("Dr.Peso Propia 2",                              "Bello"),
    ("John Daniel Vasco Granados",       "Dr.Peso Propia 3"):                       ("Dr.Peso Propia 3",                              "Bello"),
    ("John Daniel Vasco Granados",       "Dr.Peso Propia 4"):                       ("Dr.Peso Propia 3",                              "Bello"),
    ("John Daniel Vasco Granados",       "Dr.Peso Propia 5"):                       ("Dr.Peso Propia 3",                              "Bello"),
    ("John Daniel Vasco Granados",       "Dr.Peso Propia 6"):                       ("Dr.Peso Propia 3",                              "Bello"),
    ("John Daniel Vasco Granados",       "Dr.Peso Propia 7"):                       ("Dr.Peso Propia 3",                              "Bello"),
    ("John Daniel Vasco Granados",       "Dr.Peso Propia 8"):                       ("Dr.Peso Propia 8",                              "Bello"),
    ("John Daniel Vasco Granados",       "Dr.Peso Propia 9"):                       ("Dr.Peso Propia 9",                              "Bello"),
    ("John Daniel Vasco Granados",       "Dr.Peso Propia 10"):                      ("Dr.Peso Propia 9",                              "Bello"),
    ("John Alexander Martinez ",         "Findorse"):                               ("Findorse",                                       "Cali"),
    ("Leidy Johana Torres Osorio",       "Findorse"):                               ("Findorse",                                       "Bello"),
    ("Ana Lucia Gomez Lopez",            "Flex Fintech"):                           ("Flex Fintech",                                   "Bello"),
    ("John Alexander Martinez ",         "Flex Fintech"):                           ("Flex Fintech",                                   "Cali"),
    ("Katherine Gomez Velasquez",        "Flex Fintech"):                           ("Flex Fintech (Jurídico)",                        "Bello"),
    ("Katherine Gomez Velasquez",        "Fondo Regional de Garantias del Tolima"): ("Fondo Regional de Garantias del Tolima (Jurídico)", "Bello"),
    ("Ana Lucia Gomez Lopez",            "Garnet"):                                 ("Garnet",                                         "Bello"),
    ("Katherine Gomez Velasquez",        "Garnet"):                                 ("Garnet (Jurídico)",                              "Bello"),
    ("John Daniel Vasco Granados",       "Garnet Propia 1"):                                 ("Garnet Propia 1",                              "Bello"),
    ("Giver Duban Cifuentes Fernandez",        "Garnet Propia 1"):                                 ("Garnet Propia 1",                              "Bello"),
    ("Maria Alejandra Sanchez Martinez", "GRUPO TV MAX"):                           ("Grupo Tv Max",                                   "Bello"),
    ("Sergio Danny Cuartas ",            "Instacrédit"):                            ("Instacredit Administrativa",                                    "Bello"),
    ("Sergio Danny Cuartas ",            "Instacredit Administrativa"):            ("Instacredit Administrativa",                    "Bello"),
    ("John Alexander Martinez ",         "Rapicredit"):                             ("Rapicredit",                                     "Cali"),
    ("Maria Alejandra Sanchez Martinez", "Rapicredit"):                             ("Rapicredit",                                     "Bello"),
    ("German Antonio Robayo Cossio",     "Rapicredit"):                             ("Rapicredit",                                     "Bello"),
    ("Omar Esneider Ospina Guzman",      "Rapiflex Preventivo"):                    ("Rapiflex Preventivo",                            "Bello"),
    ("Katherine Gomez Velasquez",        "Servireencauche"):                        ("Servireencauche (Jurídico)",                     "Bello"),
}

# ── Actualizar consumos ───────────────────────────────────────────────────────
for _, row in df_wa_dept.iterrows():
    usuario  = row["USUARIO"]
    depto_web = row["DEPARTAMENTO"]
    unidades = row["UNIDADES"]
    clave    = (usuario, depto_web)

    if clave not in user_mapping:
        print(f"SIN MAPEO: {usuario} | {depto_web}")
        continue

    depto, sede = user_mapping[clave]
    idx = cw[(cw["Departamento"] == depto) & (cw["Sede"] == sede)].index

    if len(idx) == 0:
        print(f"NO ENCONTRADO: {depto} | {sede}")
        continue

    cw.loc[idx, "Consumo en Unidades"] += unidades
    print(f"OK: {usuario} | {depto_web} -> {depto} ({sede}): +{unidades} unidades")

# ── Calculos finales ──────────────────────────────────────────────────────────
mask_total   = cw["Departamento"].astype(str).str.lower().str.contains("total", na=False)
df_sin_total = cw[~mask_total]

cw.loc[~mask_total, "Consumo en Dinero"]    = cw.loc[~mask_total, "Consumo en Unidades"] * 68
cw.loc[~mask_total, "Restante en Dinero"]   = cw.loc[~mask_total, "Presupuesto en Dinero"] - cw.loc[~mask_total, "Consumo en Dinero"]
cw.loc[~mask_total, "Restante en Unidades"] = cw.loc[~mask_total, "Presupuesto en unidades"] - cw.loc[~mask_total, "Consumo en Unidades"]

total_u = df_sin_total["Consumo en Unidades"].sum()
total_d = total_u * 68
ppto_d  = df_sin_total["Presupuesto en Dinero"].sum()
ppto_u  = df_sin_total["Presupuesto en unidades"].sum()

if mask_total.any():
    cw.loc[mask_total, "Consumo en Unidades"]  = total_u
    cw.loc[mask_total, "Consumo en Dinero"]    = total_d
    cw.loc[mask_total, "Restante en Dinero"]   = ppto_d - total_d
    cw.loc[mask_total, "Restante en Unidades"] = ppto_u - total_u
else:
    cw = pd.concat([cw, pd.DataFrame([{
        "Departamento": "Total WhatsApp", "Sede": "General",
        "Presupuesto en Dinero": ppto_d, "Presupuesto en unidades": ppto_u,
        "Consumo en Dinero": total_d, "Consumo en Unidades": total_u,
        "Restante en Dinero": ppto_d - total_d, "Restante en Unidades": ppto_u - total_u,
    }])], ignore_index=True)

cw.to_excel(ruta_cw, index=False)
print("\nArchivo guardado:", ruta_cw)
print(cw[["Departamento", "Sede", "Consumo en Unidades", "Consumo en Dinero", "Restante en Unidades"]])