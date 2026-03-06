import os
from pathlib import Path
from datetime import datetime
import pandas as pd
import requests
import json

OUTPUT_DIR = Path("output")
OUTPUT_DIR.mkdir(exist_ok=True)

def fetch_inegi_series(lista_ids, token, nombres_indicadores=None, periodicidad="Mensual"):
    if not token:
        raise ValueError("No hay token INEGI_KEY")

    ids_str = ",".join(lista_ids)
    url = (
        "https://www.inegi.org.mx/app/api/indicadores/desarrolladores/jsonxml/"
        f"INDICATOR/{ids_str}/es/00/false/BIE-BISE/2.0/{token}?type=json"
    )

    ahora = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    r = requests.get(url, timeout=20)
    r.raise_for_status()
    content = r.json()

    nombres_indicadores = nombres_indicadores or {}

    frames = []
    for serie in content.get("Series", []):
        id_actual = str(serie.get("INDICADOR", ""))
        nombre = nombres_indicadores.get(id_actual, f"ID_{id_actual}")

        obs = serie.get("OBSERVATIONS") or []
        if not obs:
            continue

        df = pd.DataFrame(obs)
        if df.empty or not {"TIME_PERIOD", "OBS_VALUE"}.issubset(df.columns):
            continue

        df["OBS_VALUE"] = pd.to_numeric(df["OBS_VALUE"], errors="coerce")

        tp = df["TIME_PERIOD"].astype(str).str.replace("/", "-", regex=False)
        df["Fecha"] = pd.to_datetime(tp + "-01", errors="coerce").dt.date

        df = df.dropna(subset=["Fecha"]).copy()

        df["Indicador"] = nombre
        df["Fecha_Procesamiento"] = ahora
        df["Fuente"] = "API_Inegi"
        df["Periodicidad"] = periodicidad

        # Orden y columnas finales: Fecha al inicio
        df = df[["Fecha", "TIME_PERIOD", "OBS_VALUE", "Indicador", "Fecha_Procesamiento", "Fuente", "Periodicidad"]]
        frames.append(df)

    if not frames:
        raise ValueError("No se generaron observaciones. Revisa IDs/token.")

    out = pd.concat(frames, ignore_index=True)
    # Orden cronológico por indicador
    out = out.sort_values(["Indicador", "Fecha"]).reset_index(drop=True)
    return out

def analyze_series(df):
    df = df.copy()
    df["OBS_VALUE"] = pd.to_numeric(df["OBS_VALUE"], errors="coerce")
    df["Fecha"] = pd.to_datetime(df["Fecha"], errors="coerce")

    # Nulos globales
    nulos_global = (
        df.isna().sum().sort_values(ascending=False)
        .rename("n_nulos").to_frame().reset_index(names="columna")
    )

    # Duplicados por llave natural
    dup_mask = df.duplicated(subset=["Indicador", "TIME_PERIOD"], keep=False)
    duplicados = df.loc[dup_mask].sort_values(["Indicador", "TIME_PERIOD"])

    # Negativos (bandera útil)
    negativos = df.loc[df["OBS_VALUE"].notna() & (df["OBS_VALUE"] < 0)].copy()

    def minmax_con_fecha(g):
        g2 = g.dropna(subset=["OBS_VALUE"]).sort_values("Fecha")
        if g2.empty:
            return pd.Series({
                "obs_totales": len(g),
                "obs_validas": 0,
                "primer_fecha": g["Fecha"].min(),
                "ultima_fecha": g["Fecha"].max(),
                "min_valor": None, "min_fecha": None,
                "max_valor": None, "max_fecha": None,
                "nulos_obs_value": g["OBS_VALUE"].isna().sum(),
                "duplicados_time_period": g.duplicated(subset=["TIME_PERIOD"]).sum(),
            })
        imin = g2["OBS_VALUE"].idxmin()
        imax = g2["OBS_VALUE"].idxmax()
        return pd.Series({
            "obs_totales": len(g),
            "obs_validas": g["OBS_VALUE"].notna().sum(),
            "primer_fecha": g2["Fecha"].min(),
            "ultima_fecha": g2["Fecha"].max(),
            "min_valor": g2.loc[imin, "OBS_VALUE"],
            "min_fecha": g2.loc[imin, "Fecha"],
            "max_valor": g2.loc[imax, "OBS_VALUE"],
            "max_fecha": g2.loc[imax, "Fecha"],
            "nulos_obs_value": g["OBS_VALUE"].isna().sum(),
            "duplicados_time_period": g.duplicated(subset=["TIME_PERIOD"]).sum(),
        })

    resumen = df.groupby("Indicador", dropna=False).apply(minmax_con_fecha).reset_index()

    return {
        "Resumen_Indicador": resumen,
        "Nulos_Global": nulos_global,
        "Duplicados": duplicados,
        "Valores_Negativos": negativos,
    }

def export_excel_one_sheet(df, base_name):
    ts = datetime.now().strftime("%Y%m%d_%H%M")
    path = OUTPUT_DIR / f"{base_name}_{ts}.xlsx"
    with pd.ExcelWriter(path, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="Historico_Completo", index=False)

        # formato Fecha yyyy-mm-dd
        ws = writer.sheets["Historico_Completo"]
        headers = [c.value for c in ws[1]]
        if "Fecha" in headers:
            col = headers.index("Fecha") + 1
            for r in range(2, ws.max_row + 1):
                ws.cell(r, col).number_format = "yyyy-mm-dd"
    return path

def export_analysis_excel(dfs_dict, base_name):
    ts = datetime.now().strftime("%Y%m%d_%H%M")
    path = OUTPUT_DIR / f"Analisis_{base_name}_{ts}.xlsx"
    with pd.ExcelWriter(path, engine="openpyxl") as writer:
        for sheet, dfx in dfs_dict.items():
            # Excel limita nombres a 31 chars
            writer_sheet = sheet[:31]
            dfx.to_excel(writer, sheet_name=writer_sheet, index=False)
    return path

def export_audit_json(df, analisis, raw_path, analysis_path, base_name):
    ts = datetime.now().strftime("%Y%m%d_%H%M")
    path = OUTPUT_DIR / f"Auditoria_{base_name}_{ts}.json"

    resumen_df = analisis["Resumen_Indicador"]
    nulos_df = analisis["Nulos_Global"]
    duplicados_df = analisis["Duplicados"]
    negativos_df = analisis["Valores_Negativos"]

    auditoria = {
        "pipeline": base_name,
        "fecha_ejecucion": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "estatus": "ok",
        "archivos_generados": {
            "raw_excel": str(raw_path),
            "analysis_excel": str(analysis_path),
        },
        "metricas_globales": {
            "total_registros": int(len(df)),
            "total_indicadores": int(df["Indicador"].nunique()),
            "fecha_min": str(pd.to_datetime(df["Fecha"], errors="coerce").min().date()) if not df.empty else None,
            "fecha_max": str(pd.to_datetime(df["Fecha"], errors="coerce").max().date()) if not df.empty else None,
            "total_nulos_obs_value": int(df["OBS_VALUE"].isna().sum()),
            "total_duplicados_llave": int(df.duplicated(subset=["Indicador", "TIME_PERIOD"]).sum()),
            "total_valores_negativos": int(len(negativos_df)),
        },
        "nulos_por_columna": {
            str(row["columna"]): int(row["n_nulos"])
            for _, row in nulos_df.iterrows()
        },
        "resumen_por_indicador": []
    }

    for _, row in resumen_df.iterrows():
        auditoria["resumen_por_indicador"].append({
            "indicador": row["Indicador"],
            "obs_totales": int(row["obs_totales"]) if pd.notna(row["obs_totales"]) else 0,
            "obs_validas": int(row["obs_validas"]) if pd.notna(row["obs_validas"]) else 0,
            "primer_fecha": str(row["primer_fecha"].date()) if pd.notna(row["primer_fecha"]) else None,
            "ultima_fecha": str(row["ultima_fecha"].date()) if pd.notna(row["ultima_fecha"]) else None,
            "min_valor": float(row["min_valor"]) if pd.notna(row["min_valor"]) else None,
            "min_fecha": str(row["min_fecha"].date()) if pd.notna(row["min_fecha"]) else None,
            "max_valor": float(row["max_valor"]) if pd.notna(row["max_valor"]) else None,
            "max_fecha": str(row["max_fecha"].date()) if pd.notna(row["max_fecha"]) else None,
            "nulos_obs_value": int(row["nulos_obs_value"]) if pd.notna(row["nulos_obs_value"]) else 0,
            "duplicados_time_period": int(row["duplicados_time_period"]) if pd.notna(row["duplicados_time_period"]) else 0,
        })

    with open(path, "w", encoding="utf-8") as f:
        json.dump(auditoria, f, ensure_ascii=False, indent=2)

    return path

def run_pipeline(lista_ids, token, nombres_indicadores, base_name="INPC_INEGI"):
    df = fetch_inegi_series(lista_ids, token, nombres_indicadores=nombres_indicadores)
    raw_path = export_excel_one_sheet(df, base_name=base_name)
    analisis = analyze_series(df)
    analysis_path = export_analysis_excel(analisis, base_name=Path(raw_path).stem)
    audit_path = export_audit_json(df, analisis, raw_path, analysis_path, base_name=base_name)
    return raw_path, analysis_path, audit_path, analisis

# --- EJEMPLO ---
if __name__ == "__main__":
    from dotenv import load_dotenv
    load_dotenv()
    token = os.getenv("INEGI_KEY")

    mis_ids = ["910392", "910393", "910396", "733674", "733681", "733800", "733671", "737219", "737233", "737268", "444884", "444885", "444875", "444876", "444893", "444894","740987", "740990"] 
    nombres = {
        "910392": "INPC - General",
        "910393": "INPC - Subyacente",
        "910396": "INPC - No subyacente",
        "733674": "PIB - Act. Primarias",
        "733681": "PIB - Act. Secundarias",
        "733800": "PIB - Act. Terciarias",
        "733671": "PIB - Trimestral",
        "737219": "IGAE - Total",
        "737233": "IGAE - Act. Secundarias",
        "737268": "IGAE - Act. Terciarias",
        "444884": "ENOE - Tasa Desocupacion",
        "444885": "ENOE - Tasa Desocupacion Tendencia",
        "444875": "ENOE - Tasa Participacion D",
        "444876": "ENOE - Tasa Participacion T",
        "444893": "ENOE - Informalidad laboral D",
        "444894": "ENOE - Informalidad laboral T",
        "740987": "IMCP - Indice Total D ", #indicador mensual de consumo privado
        "740990": "IMCP - Indice Total T ", #indicador mensual de consumo privado
    }

    raw_path, analysis_path, audit_path, _ = run_pipeline(mis_ids, token, nombres, base_name="INPC_INEGI")
    print("✅ RAW:", raw_path)
    print("✅ ANALISIS:", analysis_path)
    print("✅ AUDITORIA JSON:", audit_path)