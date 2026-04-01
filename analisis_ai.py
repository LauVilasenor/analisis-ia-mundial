
import pandas as pd
 
ARCHIVOS = [
    "notable_ai_models.csv",
    "all_ai_models.csv",
    "frontier_ai_models.csv",
    "large_scale_ai_models.csv"
]
 
resumen_general = {}
datos_paises    = {}
datos_dominios  = {}
datos_años      = {}
 
for ARCHIVO in ARCHIVOS:
    nombre = ARCHIVO.replace("_ai_models.csv", "").replace(".csv", "")
    print(f"\n{'='*50}\nProcesando: {ARCHIVO}\n{'='*50}")
 
    df = pd.read_csv(ARCHIVO)
 
    cols_base = ["Model", "Organization", "Publication date",
                 "Domain", "Country (of organization)"]
    columnas_opcionales = [
        "Training compute cost (2023 USD)",
        "Training compute cost (cloud)",
        "Training compute cost (upfront)",
        "Open model weights?",
    ]
    cols_utiles = cols_base.copy()
    for col in columnas_opcionales:
        if col in df.columns:
            cols_utiles.append(col)
    df = df[cols_utiles].copy()
 
    # Limpiar países
    df["Country (of organization)"] = df["Country (of organization)"].str.split(",")
    df = df.explode("Country (of organization)")
    df["Country (of organization)"] = df["Country (of organization)"].str.strip()
    df = df.drop_duplicates(subset=["Model", "Country (of organization)"])
    df["Country (of organization)"] = df["Country (of organization)"].fillna("Unknown")
 
    # Limpiar fechas
    df["Publication date"] = pd.to_datetime(df["Publication date"], errors="coerce")
    df["Year"] = df["Publication date"].dt.year
 
    # Métricas
    total_modelos = df["Model"].nunique()
 
    # Países con %
    conteo_paises = df["Country (of organization)"].value_counts().head(10)
    pct_paises    = (df["Country (of organization)"].value_counts(normalize=True) * 100).round(1).head(10)
    datos_paises[nombre] = pd.DataFrame({"Modelos": conteo_paises, "%": pct_paises})
 
    # Dominios con %
    dominio_top     = df["Domain"].value_counts().idxmax() if df["Domain"].notna().any() else "N/A"
    conteo_dominios = df["Domain"].value_counts().head(10)
    pct_dominios    = (df["Domain"].value_counts(normalize=True) * 100).round(1).head(10)
    datos_dominios[nombre] = pd.DataFrame({"Modelos": conteo_dominios, "%": pct_dominios})
 
    # Años con %
    df_años_unicos = df.drop_duplicates(subset=["Model", "Year"])
    año_conteo     = df_años_unicos.groupby("Year")["Model"].count()
    año_boom       = int(año_conteo.idxmax()) if len(año_conteo) > 0 else "N/A"
    boom_cantidad  = int(año_conteo.max())    if len(año_conteo) > 0 else 0
    pct_años       = (año_conteo / año_conteo.sum() * 100).round(1)
    datos_años[nombre] = pd.DataFrame({"Modelos": año_conteo, "%": pct_años}).sort_index()
 
    # Abiertos vs cerrados
    col_open = next((c for c in df.columns if "open" in c.lower()), None)
    if col_open:
        abiertos = int(df[col_open].value_counts().get("Yes", 0))
        cerrados = int(df[col_open].value_counts().get("No",  0))
    else:
        abiertos = cerrados = "N/A"
 
    # Costos
    col_costo = next((c for c in df.columns if "cost" in c.lower() and "compute" in c.lower()), None)
    if col_costo:
        costos_limpios = df[col_costo].dropna()
        costo_min  = f"${costos_limpios.min():,.0f}"  if len(costos_limpios) > 0 else "N/A"
        costo_max  = f"${costos_limpios.max():,.0f}"  if len(costos_limpios) > 0 else "N/A"
        costo_prom = f"${costos_limpios.mean():,.0f}" if len(costos_limpios) > 0 else "N/A"
    else:
        costo_min = costo_max = costo_prom = "N/A"
 
    resumen_general[nombre] = {
        "Total modelos"  : total_modelos,
        "Dominio #1"     : dominio_top,
        "Año boom"       : año_boom,
        "Boom (modelos)" : boom_cantidad,
        "Boom %"         : f"{(boom_cantidad/total_modelos*100):.1f}%",
        "Abiertos"       : abiertos,
        "Cerrados"       : cerrados,
        "Costo mínimo"   : costo_min,
        "Costo máximo"   : costo_max,
        "Costo promedio" : costo_prom,
    }
 
    print(f"Listo{nombre} — {total_modelos} modelos | boom {año_boom} ({boom_cantidad})")
 
# Generar Excel
print("\nGenerando Excel...")
df_resumen = pd.DataFrame(resumen_general)
 
ARCHIVO_SALIDA = "comparativo_ai_mundial4.xlsx"
with pd.ExcelWriter(ARCHIVO_SALIDA, engine="openpyxl") as writer:
    df_resumen.to_excel(writer, sheet_name="Resumen General")
    for nombre, tabla in datos_paises.items():
        tabla.to_excel(writer, sheet_name=f"Paises_{nombre}")
    for nombre, tabla in datos_dominios.items():
        tabla.to_excel(writer, sheet_name=f"Dom_{nombre}")
    pd.DataFrame({n: datos_años[n]["Modelos"] for n in datos_años}).fillna(0).astype(int).to_excel(writer, sheet_name="Anos_cantidad")
    pd.DataFrame({n: datos_años[n]["%"] for n in datos_años}).fillna(0).to_excel(writer, sheet_name="Anos_pct")
 
print(f"\nListo: {ARCHIVO_SALIDA}")