"""
procesar_presupuesto.py
-----------------------
Lee presupuesto_aprobado.xlsx, agrupa por Cartera + Herramienta,
suma las unidades y actualiza el campo "Presupuesto en unidades"
y "Presupuesto en Dinero" en consumos_sms.xlsx o consumos_whatsapp.xlsx
según corresponda.

Recibe por variable de entorno:
  HERRAMIENTA  -> "SMS", "WhatsApp" o "TODOS"
  RUTA_SMS     -> ruta al archivo consumos_sms.xlsx
  RUTA_WA      -> ruta al archivo consumos_whatsapp.xlsx
  RUTA_PPTO    -> ruta al archivo presupuesto_aprobado.xlsx
"""

import sys
import os
import pandas as pd

sys.stdout.reconfigure(encoding="utf-8")

HERRAMIENTA = os.environ.get("HERRAMIENTA", "TODOS").upper()
RUTA_SMS    = os.environ.get("RUTA_SMS",  r"C:\Users\SISTEMAS\Documents\Consumos\consumos_sms.xlsx")
RUTA_WA     = os.environ.get("RUTA_WA",   r"C:\Users\SISTEMAS\Documents\Consumos\consumos_whatsapp.xlsx")
RUTA_PPTO   = os.environ.get("RUTA_PPTO", r"C:\Users\SISTEMAS\Documents\Consumos\presupuesto_aprobado.xlsx")

PRECIO_WA  = 68
PRECIO_SMS = 6.3

print(f"Procesando presupuesto aprobado para: {HERRAMIENTA}")

# ── Leer presupuesto_aprobado ─────────────────────────────────────────────────
if not os.path.exists(RUTA_PPTO):
    print(f"NO ENCONTRADO: {RUTA_PPTO}")
    sys.exit(1)

df_ppto = pd.read_excel(RUTA_PPTO)
df_ppto.columns = df_ppto.columns.str.strip()
df_ppto["Herramienta"] = df_ppto["Herramienta"].str.strip()
df_ppto["Cartera"]     = df_ppto["Cartera"].str.strip()
df_ppto["Unidades"]    = pd.to_numeric(df_ppto["Unidades"], errors="coerce").fillna(0)

print(f"Registros en presupuesto_aprobado: {len(df_ppto)}")


def actualizar_presupuesto(ruta_consumos, herramienta_filtro, precio_unidad):
    """
    Lee el archivo de consumos, suma las unidades del presupuesto aprobado
    para cada cartera, actualiza Presupuesto en unidades y Presupuesto en Dinero,
    y guarda el archivo.
    """
    if not os.path.exists(ruta_consumos):
        print(f"NO ENCONTRADO: {ruta_consumos}")
        return

    cw = pd.read_excel(ruta_consumos)

    # Convertir columnas numéricas
    for col in ["Presupuesto en Dinero", "Presupuesto en unidades",
                "Consumo en Dinero", "Consumo en Unidades",
                "Restante en Dinero", "Restante en Unidades"]:
        if col in cw.columns:
            cw[col] = pd.to_numeric(cw[col], errors="coerce").fillna(0)

    # Filtrar solo la herramienta correspondiente y agrupar
    df_filtrado = df_ppto[df_ppto["Herramienta"].str.upper() == herramienta_filtro.upper()]
    resumen = df_filtrado.groupby("Cartera")["Unidades"].sum().reset_index()
    resumen.columns = ["Cartera", "UnidadesExtra"]

    print(f"\nPresupuesto aprobado ({herramienta_filtro}):")
    print(resumen.to_string(index=False))

    # Actualizar cada cartera en el archivo de consumos
    actualizados = 0
    sin_match = []

    for _, row in resumen.iterrows():
        cartera      = row["Cartera"]
        unidades_add = row["UnidadesExtra"]

        idx = cw[cw["Departamento"] == cartera].index

        if len(idx) == 0:
            sin_match.append(cartera)
            continue

        # Sumar al presupuesto existente
        cw.loc[idx, "Presupuesto en unidades"] += unidades_add
        cw.loc[idx, "Presupuesto en Dinero"]   += unidades_add * precio_unidad

        # Recalcular restantes
        cw.loc[idx, "Restante en Unidades"] = (
            cw.loc[idx, "Presupuesto en unidades"] - cw.loc[idx, "Consumo en Unidades"]
        )
        cw.loc[idx, "Restante en Dinero"] = (
            cw.loc[idx, "Presupuesto en Dinero"] - cw.loc[idx, "Consumo en Dinero"]
        )

        print(f"OK: {cartera} -> +{unidades_add:,.0f} unidades (+${unidades_add * precio_unidad:,.1f})")
        actualizados += 1

    if sin_match:
        for c in sin_match:
            print(f"SIN MATCH en consumos: {c}")

    # Recalcular fila total
    mask_total   = cw["Departamento"].astype(str).str.lower().str.contains("total", na=False)
    df_sin_total = cw[~mask_total]

    if mask_total.any():
        cw.loc[mask_total, "Presupuesto en unidades"] = df_sin_total["Presupuesto en unidades"].sum()
        cw.loc[mask_total, "Presupuesto en Dinero"]   = df_sin_total["Presupuesto en Dinero"].sum()
        cw.loc[mask_total, "Consumo en Unidades"]     = df_sin_total["Consumo en Unidades"].sum()
        cw.loc[mask_total, "Consumo en Dinero"]       = df_sin_total["Consumo en Unidades"].sum() * precio_unidad
        cw.loc[mask_total, "Restante en Unidades"]    = (
            df_sin_total["Presupuesto en unidades"].sum() - df_sin_total["Consumo en Unidades"].sum()
        )
        cw.loc[mask_total, "Restante en Dinero"] = (
            df_sin_total["Presupuesto en Dinero"].sum() - df_sin_total["Consumo en Dinero"].sum()
        )

    cw.to_excel(ruta_consumos, index=False)
    print(f"\nGuardado: {ruta_consumos} ({actualizados} carteras actualizadas)")


# ── Ejecutar según herramienta ────────────────────────────────────────────────
if HERRAMIENTA in ("SMS", "TODOS"):
    print("\n=== Actualizando SMS ===")
    actualizar_presupuesto(RUTA_SMS, "SMS", PRECIO_SMS)

if HERRAMIENTA in ("WHATSAPP", "TODOS"):
    print("\n=== Actualizando WhatsApp ===")
    actualizar_presupuesto(RUTA_WA, "WhatsApp", PRECIO_WA)

print("\nProceso de presupuesto aprobado completado.")