import os
import glob
import pandas as pd
import sys

sys.stdout.reconfigure(encoding="utf-8")

# ── Buscar archivo descargado ─────────────────────────────────────────────────
folder_download = os.path.join(os.path.expanduser("~"), "Downloads")
files = glob.glob(os.path.join(folder_download, "Exportado_sms_*.xlsx"))
most_recent_files = max(files, key=os.path.getctime)
print("Archivo encontrado:", most_recent_files)

df = pd.read_excel(most_recent_files)
print(df.columns.tolist())

df_filter = df[df["FECHA"].notna() & (df["FECHA"] != "")]
print(df_filter["FECHA"].value_counts())

df_department = df_filter.groupby(["CARTERA", "USUARIO"])["UNIDADES"].sum().reset_index()
print(df_department)

# ── Cargar consumos_sms.xlsx ──────────────────────────────────────────────────
ruta_cw = os.environ.get("RUTA_SMS", r"C:\Users\SISTEMAS\Documents\Consumos\consumos_sms.xlsx")
cw = pd.read_excel(ruta_cw)
print(cw.columns.tolist())

for col in ["Consumo en Unidades", "Restante en Unidades", "Presupuesto en unidades",
            "Consumo en Dinero", "Restante en Dinero", "Presupuesto en Dinero"]:
    cw[col] = pd.to_numeric(cw[col], errors="coerce").fillna(0)

# ── Mapeo (USUARIO, CARTERA) → (Departamento, Sede) ──────────────────────────
# Formato: clave -> (Departamento, Sede) tal como aparecen en el Excel
user_mapping = {
    ("Jhon David Ochoa Silva",           "BANCO W"):                                ("Banco W",                                        "Bello"),
    ("Sergio Danny Cuartas",             "COOPANTEX"):                              ("Coopantex",                                      "Bello"),
    ("Katherine Gomez Velasquez",        "COOPANTEX"):                              ("Coopantex (Jurídico)",                           "Bello"),
    ("Sergio Danny Cuartas",             "COOPERATIVA FINANCIERA DE ANTIOQUIA"):    ("Cooperativa Financiera de Antioquia",            "Bello"),
    ("Sergio Danny Cuartas",             "CFA"):                                    ("CFA (Jurídico)",                                 "Bello"),
    ("Sergio Danny Cuartas",             "COTRAFA"):                                ("Cotrafa",                                        "Bello"),
    ("Katherine Gomez Velasquez",        "COTRAFA"):                                ("Cotrafa (Jurídico)",                             "Bello"),
    ("Sergio Danny Cuartas",             "CREDITO 365"):                            ("Crédito 365",                                   "Bello"),
    ("John Alexis Guarin Betancur",      "CREDITO 365"):                            ("Crédito 365",                                   "Bello"),
    ("John Alexis Guarin Betancur",      "CREDITO 365 PROPIA 1"):                   ("Crédito 365 Propia 1",                          "Bello"),
    ("John Alexis Guarin Betancur",      "CREDITO 365 PROPIA 2"):                   ("Crédito 365 Propia 2",                          "Bello"),
    ("Sergio Danny Cuartas",             "DOCTOR PESO"):                            ("Doctor Peso",                                   "Bello"),
    ("John Alexis Guarin Betancur",      "DOCTOR PESO"):                            ("Doctor Peso",                                   "Bello"),
    ("John Daniel Vasco Granados",       "DOCTOR PESO PROPIA"):                     ("Dr.Peso Propia 1",                              "Bello"),
    ("John Daniel Vasco Granados",       "DOCTOR PESO PROPIA 180"):                 ("Dr.Peso Propia 2",                              "Bello"),
    ("John Daniel Vasco Granados",       "DOCTOR PESO PROPIA 3"):                   ("Dr.Peso Propia 3",                              "Bello"),
    ("John Daniel Vasco Granados",       "DOCTOR PESO PROPIA 4"):                   ("Dr.Peso Propia 3",                              "Bello"),
    ("John Daniel Vasco Granados",       "DOCTOR PESO PROPIA 5"):                   ("Dr.Peso Propia 3",                              "Bello"),
    ("John Daniel Vasco Granados",       "DOCTOR PESO PROPIA 6"):                   ("Dr.Peso Propia 3",                              "Bello"),
    ("John Daniel Vasco Granados",       "DOCTOR PESO PROPIA 7"):                   ("Dr.Peso Propia 3",                              "Bello"),
    ("John Daniel Vasco Granados",       "DOCTOR PESO PROPIA 8"):                   ("Dr.Peso Propia 8",                              "Bello"),
    ("John Daniel Vasco Granados",       "DOCTOR PESO PROPIA 9"):                   ("Dr.Peso Propia 9",                              "Bello"),
    ("John Alexander Martinez",          "FINDORSE"):                               ("Findorse",                                  "Cali"),
    ("Leidy Torres",                     "FINDORSE"):                               ("Findorse",                                 "Bello"),
    ("Ana Lucia Gomez Lopez",            "FLEXFINTECH"):                            ("Flex Fintech",                             "Bello"),
    ("John Alexander Martinez",          "FLEXFINTECH"):                            ("Flex Fintech",                              "Cali"),
    ("Katherine Gomez Velasquez",        "FLEXFINTECH"):                            ("Flex Fintech (Jurídico)",                        "Bello"),
    ("Katherine Gomez Velasquez",        "FONDO REGIONAL DE GARANTIAS DEL TOLIMA"): ("Fondo Regional de Garantias del Tolima (Jurídico)", "Bello"),
    ("Ana Lucia Gomez Lopez",            "GARNET"):                                 ("Garnet",                                         "Bello"),
    ("Katherine Gomez Velasquez",        "GARNET"):                                 ("Garnet (Jurídico)",                              "Bello"),
    ("Alejandra Sanchez",                "GRUPO TV MAX"):                           ("Grupo Tv Max",                                   "Bello"),
    ("Sergio Danny Cuartas",             "INSTACREDIT"):                            ("Instacredit",                                    "Bello"),
    ("John Alexander Martinez",          "RAPICREDIT"):                             ("Rapicredit",                                "Cali"),
    ("Alejandra Sanchez",                "RAPICREDIT"):                             ("Rapicredit",                               "Bello"),
    ("German Antonio Robayo",            "RAPICREDIT"):                             ("Rapicredit",                               "Bello"),
    ("Omar Esneider Ospina Guzman",      "RAPIFLEX PREVENTIVO"):                    ("Rapiflex Preventivo",                            "Bello"),
    ("Omar Esneider Ospina Guzman",      "PREVENTIVO RAPICREDIT"):                  ("Rapiflex Preventivo",                            "Bello"),
    ("Katherine Gomez Velasquez",        "SERVIREENCAUCHE"):                        ("Servireencauche (Jurídico)",                     "Bello"),
}

# ── Acumular unidades ─────────────────────────────────────────────────────────
for _, row in df_department.iterrows():
    usuario  = row["USUARIO"]
    cartera  = row["CARTERA"]
    unidades = row["UNIDADES"]
    clave    = (usuario, cartera)

    if clave not in user_mapping:
        print(f"SIN MAPEO: {usuario} | {cartera}")
        continue

    depto, sede = user_mapping[clave]

    # Buscar fila por Departamento + Sede
    idx = cw[(cw["Departamento"] == depto) & (cw["Sede"] == sede)].index

    if len(idx) == 0:
        print(f"NO ENCONTRADO: {depto} | {sede}")
        continue

    cw.loc[idx, "Consumo en Unidades"] += unidades
    print(f"OK: {usuario} | {cartera} -> {depto} ({sede}): +{unidades} unidades")

# ── Calculos finales por fila ─────────────────────────────────────────────────
mask_total   = cw["Departamento"].astype(str).str.lower().str.contains("total", na=False)
df_sin_total = cw[~mask_total]

cw.loc[~mask_total, "Consumo en Dinero"]    = cw.loc[~mask_total, "Consumo en Unidades"] * 6.3
cw.loc[~mask_total, "Restante en Dinero"]   = cw.loc[~mask_total, "Presupuesto en Dinero"] - cw.loc[~mask_total, "Consumo en Dinero"]
cw.loc[~mask_total, "Restante en Unidades"] = cw.loc[~mask_total, "Presupuesto en unidades"] - cw.loc[~mask_total, "Consumo en Unidades"]

# Fila total
total_u   = df_sin_total["Consumo en Unidades"].sum()
total_d   = total_u * 6.3
ppto_d    = df_sin_total["Presupuesto en Dinero"].sum()
ppto_u    = df_sin_total["Presupuesto en unidades"].sum()

if mask_total.any():
    cw.loc[mask_total, "Consumo en Unidades"]  = total_u
    cw.loc[mask_total, "Consumo en Dinero"]    = total_d
    cw.loc[mask_total, "Restante en Dinero"]   = ppto_d - total_d
    cw.loc[mask_total, "Restante en Unidades"] = ppto_u - total_u
else:
    cw = pd.concat([cw, pd.DataFrame([{
        "Departamento": "Total SMS", "Sede": "General",
        "Presupuesto en Dinero": ppto_d, "Presupuesto en unidades": ppto_u,
        "Consumo en Dinero": total_d, "Consumo en Unidades": total_u,
        "Restante en Dinero": ppto_d - total_d, "Restante en Unidades": ppto_u - total_u,
    }])], ignore_index=True)

cw.to_excel(ruta_cw, index=False)
print("\nArchivo guardado:", ruta_cw)
print(cw[["Departamento", "Sede", "Consumo en Unidades", "Consumo en Dinero", "Restante en Unidades"]])