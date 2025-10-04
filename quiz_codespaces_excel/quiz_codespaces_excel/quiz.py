import os
import pandas as pd

DATA_PATH = os.path.join(os.path.dirname(__file__), "data", "raw", "encuestas_demo.csv")
OUT_DIR = "reports"
OUT_FILE = os.path.join(OUT_DIR, "quiz_result.xlsx")

def ensure_dirs():
    os.makedirs(OUT_DIR, exist_ok=True)

def load_data(path: str) -> pd.DataFrame:
    """TODO(1): Carga el CSV y retorna un DataFrame."""
    df = pd.read_csv(path)
    return df

def clean_columns(df: pd.DataFrame) -> pd.DataFrame:
    """TODO(2): Devuelve copia con nombres de columnas en minúsculas y espacios->'_'."""
    out = df.copy()
    out.columns = [str(c).strip().lower().replace(" ", "_") for c in out.columns]
    return out

def dist_departamento(df: pd.DataFrame) -> pd.DataFrame:
    """TODO(3): Conteo por 'departamento' (desc), columna 'count'."""
    # El nombre correcto es 'departamento', pero puede tener espacios o mayúsculas
    col = [c for c in df.columns if c.replace(" ", "_").lower() == "departamento"]
    if col:
        colname = col[0]
    else:
        colname = "departamento"
    vc = df[colname].value_counts(dropna=False)
    out = vc.reset_index()
    out.columns = ["departamento", "count"]
    return out.sort_values("count", ascending=False)

def top5_municipio(df: pd.DataFrame) -> pd.DataFrame:
    """TODO(4): Top 5 municipios por cantidad (desc)."""
    col = [c for c in df.columns if c.replace(" ", "_").lower() == "municipio"]
    if col:
        colname = col[0]
    else:
        colname = "municipio"
    vc = df[colname].value_counts().head(5)
    return vc.reset_index().rename(columns={"index": "municipio", colname: "count"})

def gasto_promedio_por_servicio(df: pd.DataFrame) -> pd.DataFrame:
    """TODO(5): Promedio de 'gasto_estimado' por 'servicio' (desc)."""
    # Buscar nombres correctos de columnas
    col_servicio = [c for c in df.columns if c.replace(" ", "_").lower() == "servicio"]
    col_gasto = [c for c in df.columns if c.replace(" ", "_").lower() == "gasto_estimado"]
    if col_servicio and col_gasto:
        out = df.groupby(col_servicio[0])[col_gasto[0]].mean().reset_index()
        out = out.rename(columns={col_gasto[0]: "gasto_promedio"})
        return out.sort_values("gasto_promedio", ascending=False)
    else:
        return pd.DataFrame()

def pivot_municipio_x_punto(df: pd.DataFrame) -> pd.DataFrame:
    """TODO(6): Conteos municipio x punto_atencion como tabla dinámica."""
    col_municipio = [c for c in df.columns if c.replace(" ", "_").lower() == "municipio"]
    col_punto = [c for c in df.columns if c.replace(" ", "_").lower() == "punto_atencion"]
    col_id = [c for c in df.columns if c.replace(" ", "_").lower() == "id"]
    if col_municipio and col_punto and col_id:
        out = pd.pivot_table(
            df,
            index=col_municipio[0],
            columns=col_punto[0],
            values=col_id[0],
            aggfunc="count",
            fill_value=0
        )
        return out.reset_index()
    else:
        return pd.DataFrame()

def export_excel(tables: dict, out_file: str):
    """TODO(7): Exporta a Excel con una hoja por cada clave del dict."""
    with pd.ExcelWriter(out_file, engine="openpyxl") as xw:
        for sheet, tdf in tables.items():
            tdf.to_excel(xw, sheet_name=sheet, index=False)

def main():
    ensure_dirs()
    df = load_data(DATA_PATH)
    df = clean_columns(df)
    t1 = dist_departamento(df)
    t2 = top5_municipio(df)
    t3 = gasto_promedio_por_servicio(df)
    t4 = pivot_municipio_x_punto(df)
    tables = {
        "dist_departamento": t1,
        "top5_municipio": t2,
        "gasto_promedio_por_servicio": t3,
        "pivot_municipio_x_punto": t4,
    }
    export_excel(tables, OUT_FILE)
    print(f"[OK] Entregable generado: {os.path.abspath(OUT_FILE)}")

if __name__ == "__main__":
    main()
