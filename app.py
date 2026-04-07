import re
from io import BytesIO
from pathlib import Path

import numpy as np
import pandas as pd
import streamlit as st

st.set_page_config(page_title="S&OP | Traductor Plan de Demanda", layout="wide")

# ============================================================
# CONSTANTES
# ============================================================
COL_PERIOD = "Periodo"
HIER = ["Compañía", "País", "Categoría", "Marca", "Marca BU", "SKU", "Descripción"]
COL_FORECAST = "Plan de Demanda Ajustada (V2) - Cajas"
COL_PRICE = "Precio Unitario $USD"
COL_COST = "Costo Unitario $USD"
COL_FR_OBJ = "Fill Rate Objetivo"
COL_ABCXYZ = "ABCXYZ"

OUTPUT_COLUMNS = [COL_PERIOD] + HIER + [COL_FORECAST, COL_PRICE, COL_COST, COL_FR_OBJ]
DEFAULT_POLICY = pd.DataFrame(
    {
        "ABCXYZ": ["SAX", "SAY", "SAZ", "AX", "AY", "AZ", "BX", "BY", "BZ", "CX", "CY", "CZ"],
        COL_FR_OBJ: [0.995, 0.99, 0.98, 0.98, 0.97, 0.95, 0.96, 0.94, 0.92, 0.93, 0.90, 0.85],
    }
)

# ============================================================
# ESTILO
# ============================================================

BASE_DIR = Path(__file__).resolve().parent
TEMPLATES_DIR = BASE_DIR / "templates"
TARGET_TEMPLATE_PATH = TEMPLATES_DIR / "Plantilla_Plan_Demanda_12 MARZO FIN.xlsx"

st.markdown(
    """
<style>
.stApp { background:#F7F9FC; }
.header{
  background:#071B3A;color:white;border-radius:16px;padding:16px 18px;
  box-shadow:0 10px 22px rgba(7,27,58,0.18)
}
.header h2{margin:0;font-weight:900}
.header .sub{opacity:.88;margin-top:6px}
.kpi{background:white;border:1px solid rgba(0,0,0,.08);border-radius:14px;padding:10px 12px}
.kpi .t{opacity:.6;font-weight:700;font-size:.8rem}
.kpi .v{font-weight:900;font-size:1.4rem}
.card{background:white;border:1px solid rgba(0,0,0,.08);border-radius:14px;padding:12px 14px}
.small{opacity:.72;font-size:.9rem}
</style>
""",
    unsafe_allow_html=True,
)


def kpi(title: str, value: str):
    st.markdown(
        f'<div class="kpi"><div class="t">{title}</div><div class="v">{value}</div></div>',
        unsafe_allow_html=True,
    )


# ============================================================
# HELPERS
# ============================================================
SPANISH_MONTHS = {
    "ene": 1,
    "feb": 2,
    "mar": 3,
    "abr": 4,
    "may": 5,
    "jun": 6,
    "jul": 7,
    "ago": 8,
    "sep": 9,
    "oct": 10,
    "nov": 11,
    "dic": 12,
}


def to_excel_bytes(sheets: dict[str, pd.DataFrame]) -> bytes:
    bio = BytesIO()
    with pd.ExcelWriter(bio, engine="openpyxl") as writer:
        for name, df in sheets.items():
            df.to_excel(writer, index=False, sheet_name=name[:31])
    return bio.getvalue()


@st.cache_data(show_spinner=False)
def read_excel_all(file_bytes: bytes, filename: str) -> dict[str, pd.DataFrame]:
    xls = pd.ExcelFile(BytesIO(file_bytes))
    result = {}
    for sheet in xls.sheet_names:
        result[sheet] = pd.read_excel(BytesIO(file_bytes), sheet_name=sheet)
    return result


@st.cache_data(show_spinner=False)
def read_first_sheet(file_bytes: bytes) -> pd.DataFrame:
    xls = pd.ExcelFile(BytesIO(file_bytes))
    return pd.read_excel(BytesIO(file_bytes), sheet_name=xls.sheet_names[0])


@st.cache_data(show_spinner=False)
def read_template_columns(file_path: str | Path) -> list[str]:
    df = pd.read_excel(file_path, nrows=0)
    return list(df.columns)


def load_template_bytes(file_path: str | Path) -> bytes:
    return Path(file_path).read_bytes()



def safe_num(series: pd.Series) -> pd.Series:
    return pd.to_numeric(series, errors="coerce").fillna(0)



def normalize_text(series: pd.Series) -> pd.Series:
    return series.astype(str).replace({"nan": "", "None": ""}).str.strip()



def normalize_period_value(v) -> str:
    if pd.isna(v):
        return ""
    s = str(v).strip().lower().replace("/", "-").replace("_", "-")
    m = re.match(r"^(\d{4})-(ene|feb|mar|abr|may|jun|jul|ago|sep|oct|nov|dic)$", s)
    if m:
        return f"{m.group(1)}-{SPANISH_MONTHS[m.group(2)]:02d}"
    m = re.match(r"^(\d{4})-(\d{1,2})$", s)
    if m:
        return f"{m.group(1)}-{int(m.group(2)):02d}"
    dt = pd.to_datetime(v, errors="coerce")
    if pd.notna(dt):
        return dt.to_period("M").strftime("%Y-%m")
    return str(v)



def detect_month_columns(df: pd.DataFrame) -> list[str]:
    cols = []
    for c in df.columns:
        if re.match(r"^\d{4}-(ene|feb|mar|abr|may|jun|jul|ago|sep|oct|nov|dic)$", str(c).strip().lower()):
            cols.append(c)
        elif re.match(r"^\d{4}-\d{1,2}$", str(c).strip()):
            cols.append(c)
    return cols



def split_sku_desc(text: str):
    s = str(text).strip()
    m = re.match(r"^(\d{6,})\s+(.*)$", s)
    if m:
        return m.group(1), s
    only_digits = re.findall(r"\d{6,}", s)
    if only_digits:
        return only_digits[0], s
    return "", s



def standardize_lookup_columns(df: pd.DataFrame, mapping: dict[str, str]) -> pd.DataFrame:
    out = df.copy()
    rename = {}
    for std_col, original in mapping.items():
        if original and original in out.columns:
            rename[original] = std_col
    out = out.rename(columns=rename)
    return out



def consolidate_duplicates(df: pd.DataFrame) -> pd.DataFrame:
    key_cols = [COL_PERIOD] + HIER
    text_first = [c for c in df.columns if c not in key_cols + [COL_FORECAST, COL_PRICE, COL_COST, COL_FR_OBJ]]
    agg = {COL_FORECAST: "sum", COL_PRICE: "first", COL_COST: "first", COL_FR_OBJ: "first"}
    for c in text_first:
        agg[c] = "first"
    return df.groupby(key_cols, dropna=False, as_index=False).agg(agg)



def build_alerts(df: pd.DataFrame) -> pd.DataFrame:
    alerts = []
    missing_price = df[df[COL_PRICE].isna() | (normalize_text(df[COL_PRICE]) == "")]
    missing_abc = df[df[COL_FR_OBJ].isna()]
    missing_master = df[(normalize_text(df["Marca"]) == "") | (normalize_text(df["Categoría"]) == "")]

    if not missing_price.empty:
        tmp = missing_price[[COL_PERIOD, "SKU", "Descripción"]].drop_duplicates().copy()
        tmp["Alerta"] = "SKU sin precio para valorización"
        alerts.append(tmp)
    if not missing_abc.empty:
        tmp = missing_abc[[COL_PERIOD, "SKU", "Descripción"]].drop_duplicates().copy()
        tmp["Alerta"] = "SKU sin clasificación ABCXYZ / Fill Rate Objetivo"
        alerts.append(tmp)
    if not missing_master.empty:
        tmp = missing_master[[COL_PERIOD, "SKU", "Descripción"]].drop_duplicates().copy()
        tmp["Alerta"] = "SKU sin homologación maestra completa"
        alerts.append(tmp)

    if alerts:
        out = pd.concat(alerts, ignore_index=True)
        return out[["Alerta", COL_PERIOD, "SKU", "Descripción"]].sort_values(["Alerta", COL_PERIOD, "SKU"])
    return pd.DataFrame(columns=["Alerta", COL_PERIOD, "SKU", "Descripción"])



def build_plan_demand(
    source_df: pd.DataFrame,
    company_default: str,
    country_default: str,
    category_default: str,
    master_df: pd.DataFrame | None,
    price_df: pd.DataFrame | None,
    abc_df: pd.DataFrame | None,
    policy_df: pd.DataFrame,
):
    df = source_df.copy()
    df.columns = [str(c).strip() for c in df.columns]

    month_cols = detect_month_columns(df)
    if not month_cols:
        raise ValueError("No se identificaron columnas de horizonte mensual con formato tipo 2026-mar o 2026-03.")

    id_vars = [c for c in df.columns if c not in month_cols]
    long_df = df.melt(id_vars=id_vars, value_vars=month_cols, var_name=COL_PERIOD, value_name=COL_FORECAST)
    long_df[COL_PERIOD] = long_df[COL_PERIOD].apply(normalize_period_value)
    long_df[COL_FORECAST] = safe_num(long_df[COL_FORECAST])
    long_df = long_df[long_df[COL_FORECAST] != 0].copy()

    if "Tipo de registro" in long_df.columns:
        mask = normalize_text(long_df["Tipo de registro"]).str.contains("pron", case=False, na=False)
        if mask.any():
            long_df = long_df[mask].copy()

    if "Articulo" in long_df.columns:
        parsed = long_df["Articulo"].apply(split_sku_desc)
        long_df["SKU"] = parsed.apply(lambda x: x[0])
        long_df["Descripción"] = parsed.apply(lambda x: x[1])
    else:
        long_df["SKU"] = ""
        long_df["Descripción"] = ""

    long_df["Compañía"] = company_default
    long_df["País"] = country_default
    long_df["Categoría"] = category_default
    long_df["Marca"] = ""
    if "Marca BU" not in long_df.columns:
        long_df["Marca BU"] = ""

    base = long_df[[COL_PERIOD, "Compañía", "País", "Categoría", "Marca", "Marca BU", "SKU", "Descripción", COL_FORECAST]].copy()

    if master_df is not None and not master_df.empty:
        m = master_df.copy()
        m["SKU"] = normalize_text(m["SKU"])
        m = m.drop_duplicates(subset=["SKU"])
        keep = [c for c in ["SKU", "Compañía", "País", "Categoría", "Marca", "Marca BU", "Descripción", COL_COST] if c in m.columns]
        base = base.merge(m[keep], on="SKU", how="left", suffixes=("", "_m"))
        for c in ["Compañía", "País", "Categoría", "Marca", "Marca BU", "Descripción", COL_COST]:
            mc = f"{c}_m"
            if mc in base.columns:
                base[c] = base[mc].combine_first(base[c])
                base = base.drop(columns=[mc])

    if price_df is not None and not price_df.empty:
        p = price_df.copy()
        p["SKU"] = normalize_text(p["SKU"])
        p = p.drop_duplicates(subset=["SKU"])
        keep = [c for c in ["SKU", COL_PRICE] if c in p.columns]
        base = base.merge(p[keep], on="SKU", how="left")
    else:
        base[COL_PRICE] = np.nan

    if COL_COST not in base.columns:
        base[COL_COST] = 0

    if abc_df is not None and not abc_df.empty:
        a = abc_df.copy()
        a["SKU"] = normalize_text(a["SKU"])
        a[COL_ABCXYZ] = normalize_text(a[COL_ABCXYZ]).str.upper()
        a = a.drop_duplicates(subset=["SKU"])
        base = base.merge(a[["SKU", COL_ABCXYZ]], on="SKU", how="left")
    else:
        base[COL_ABCXYZ] = np.nan

    pol = policy_df.copy()
    pol[COL_ABCXYZ] = normalize_text(pol[COL_ABCXYZ]).str.upper()
    base = base.merge(pol[[COL_ABCXYZ, COL_FR_OBJ]], on=COL_ABCXYZ, how="left")

    for c in ["SKU", "Descripción", "Compañía", "País", "Categoría", "Marca", "Marca BU"]:
        base[c] = normalize_text(base[c])
    base[COL_PRICE] = pd.to_numeric(base[COL_PRICE], errors="coerce")
    base[COL_COST] = pd.to_numeric(base[COL_COST], errors="coerce").fillna(0)

    plan = base[[COL_PERIOD] + HIER + [COL_FORECAST, COL_PRICE, COL_COST, COL_FR_OBJ, COL_ABCXYZ]].copy()
    plan = consolidate_duplicates(plan)
    alerts = build_alerts(plan)
    plan_final = plan[OUTPUT_COLUMNS].copy().sort_values([COL_PERIOD, "Marca BU", "SKU"])
    return plan_final, plan.sort_values([COL_PERIOD, "Marca BU", "SKU"]), alerts



def make_example_price_template() -> pd.DataFrame:
    return pd.DataFrame({"SKU": ["138000010", "138000030"], COL_PRICE: [12.50, 9.75]})



def make_example_abc_template() -> pd.DataFrame:
    return pd.DataFrame({"SKU": ["138000010", "138000030"], COL_ABCXYZ: ["AX", "BY"]})



def make_example_master_template() -> pd.DataFrame:
    return pd.DataFrame(
        {
            "SKU": ["138000010", "138000030"],
            "Compañía": ["PDC", "PDC"],
            "País": ["DOMINICANA", "DOMINICANA"],
            "Categoría": ["LIMPIEZA", "LIMPIEZA"],
            "Marca": ["CONTRASTE", "CONTRASTE"],
            "Marca BU": ["380 CONTRASTE", "380 CONTRASTE"],
            "Descripción": [
                "138000010 PAÑO CONTRASTE MICROFI MYCRO2U UXC.: 36",
                "138000030 PAÑO CONTRASTE LIMPIADOR 3UN UXC.: 36",
            ],
            COL_COST: [7.25, 5.40],
        }
    )


# ============================================================
# HEADER
# ============================================================
st.markdown(
    """
<div class="header">
  <h2>TRADUCTOR · Salida Numérica → Plan de Demanda</h2>
  <div class="sub">Mismo look & feel · conversión a formato estándar · valorización por SKU · política de servicio por ABCXYZ</div>
  <div style="height:4px;background:#12B0A6;border-radius:999px;margin-top:10px"></div>
</div>
""",
    unsafe_allow_html=True,
)
st.write("")

# ============================================================
# SIDEBAR
# ============================================================
st.sidebar.header("Carga de archivos")
source_file = st.sidebar.file_uploader("1) Salida Numérica (.xlsx)", type=["xlsx"])
price_file = st.sidebar.file_uploader("2) Precios por SKU (.xlsx) · opcional", type=["xlsx"])
abc_file = st.sidebar.file_uploader("3) ABCXYZ por SKU (.xlsx) · opcional", type=["xlsx"])
master_file = st.sidebar.file_uploader("4) Maestro homologación (.xlsx) · opcional", type=["xlsx"])

st.sidebar.header("Parámetros default")
company_default = st.sidebar.text_input("Compañía por default", value="PDC")
country_default = st.sidebar.text_input("País por default", value="DOMINICANA")
category_default = st.sidebar.text_input("Categoría por default", value="")

# ============================================================
# CUERPO
# ============================================================
col1, col2, col3, col4 = st.columns(4)
with col1:
    kpi("Horizonte esperado", "12 meses")
with col2:
    kpi("Input principal", "Salida Numérica")
with col3:
    kpi("Enriquecimientos", "Precio + ABCXYZ")
with col4:
    kpi("Output", "Plan_Demanda")

main_tabs = st.tabs(["Proceso", "Descarga de plantillas"])

with main_tabs[0]:
    with st.expander("Plantillas y reglas del traductor", expanded=True):
        st.markdown("<div class='card'>", unsafe_allow_html=True)
        st.write(
            "La app transforma un archivo de salida numérica a la estructura estándar de plan de demanda. "
            "Además permite enriquecer el forecast con precio unitario y con una política de servicio derivada desde ABCXYZ."
        )
        template_cols = read_template_columns(TARGET_TEMPLATE_PATH)
        st.caption("Estructura objetivo detectada desde la plantilla incluida dentro del proyecto.")
        st.dataframe(pd.DataFrame({"Columnas objetivo": template_cols}), use_container_width=True, hide_index=True)
        st.markdown("</div>", unsafe_allow_html=True)

    left, right = st.columns([1.2, 1])
    with left:
        st.subheader("Política Fill Rate por ABCXYZ")
        policy_df = st.data_editor(DEFAULT_POLICY, num_rows="fixed", use_container_width=True, hide_index=True)

with main_tabs[1]:
    st.subheader("Centro de plantillas")
    st.caption("Todas las herramientas del ecosistema deben incluir esta pestaña para descargar archivos base antes de diligenciarlos.")
    cta1, cta2 = st.columns(2)
    with cta1:
        st.download_button(
            "Descargar plantilla objetivo de Plan de Demanda",
            load_template_bytes(TARGET_TEMPLATE_PATH),
            file_name="Plantilla_Plan_Demanda_12 MARZO FIN.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )
        st.download_button(
            "Descargar plantilla de precios",
            to_excel_bytes({"Precios_SKU": make_example_price_template()}),
            file_name="Plantilla_Precios_SKU.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )
    with cta2:
        st.download_button(
            "Descargar plantilla ABCXYZ",
            to_excel_bytes({"ABCXYZ_SKU": make_example_abc_template()}),
            file_name="Plantilla_ABCXYZ_SKU.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )
        st.download_button(
            "Descargar plantilla maestro homologación",
            to_excel_bytes({"Maestro_SKU": make_example_master_template()}),
            file_name="Plantilla_Maestro_Homologacion_SKU.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )
    st.markdown("---")
    st.write("**Qué descargar primero**")
    st.write("1. Plantilla objetivo si necesitas validar la estructura final.")
    st.write("2. Plantilla de precios para valorizar forecast por SKU.")
    st.write("3. Plantilla ABCXYZ para derivar el Fill Rate Objetivo.")
    st.write("4. Plantilla maestro homologación para completar jerarquías y costo.")

with main_tabs[0]:
    if source_file is None:
        st.info("Sube el archivo de salida numérica para iniciar la traducción.")
        st.stop()

    try:
        source_bytes = source_file.getvalue()
        source_sheets = read_excel_all(source_bytes, source_file.name)
        source_sheet_name = list(source_sheets.keys())[0]
        source_df = source_sheets[source_sheet_name]

        price_df = read_first_sheet(price_file.getvalue()) if price_file is not None else None
        abc_df = read_first_sheet(abc_file.getvalue()) if abc_file is not None else None
        master_df = read_first_sheet(master_file.getvalue()) if master_file is not None else None

        if price_df is not None:
            price_options = [""] + list(price_df.columns)
            st.subheader("Mapeo archivo de precios")
            p1, p2 = st.columns(2)
            with p1:
                price_sku_col = st.selectbox("Columna SKU (precios)", price_options, index=price_options.index("SKU") if "SKU" in price_options else 0)
            with p2:
                price_value_col = st.selectbox("Columna Precio Unitario $USD", price_options, index=price_options.index(COL_PRICE) if COL_PRICE in price_options else 0)
            price_df = standardize_lookup_columns(price_df, {"SKU": price_sku_col, COL_PRICE: price_value_col})

        if abc_df is not None:
            abc_options = [""] + list(abc_df.columns)
            st.subheader("Mapeo archivo ABCXYZ")
            a1, a2 = st.columns(2)
            with a1:
                abc_sku_col = st.selectbox("Columna SKU (ABCXYZ)", abc_options, index=abc_options.index("SKU") if "SKU" in abc_options else 0)
            with a2:
                abc_value_col = st.selectbox("Columna ABCXYZ", abc_options, index=abc_options.index(COL_ABCXYZ) if COL_ABCXYZ in abc_options else 0)
            abc_df = standardize_lookup_columns(abc_df, {"SKU": abc_sku_col, COL_ABCXYZ: abc_value_col})

        if master_df is not None:
            master_options = [""] + list(master_df.columns)
            st.subheader("Mapeo archivo maestro homologación")
            std_master_cols = ["SKU", "Compañía", "País", "Categoría", "Marca", "Marca BU", "Descripción", COL_COST]
            mapping = {}
            grid = st.columns(2)
            for i, std_col in enumerate(std_master_cols):
                with grid[i % 2]:
                    default_idx = master_options.index(std_col) if std_col in master_options else 0
                    mapping[std_col] = st.selectbox(f"{std_col} (maestro)", master_options, index=default_idx, key=f"m_{std_col}")
            master_df = standardize_lookup_columns(master_df, mapping)

        st.subheader("Diagnóstico archivo fuente")
        mcols = detect_month_columns(source_df)
        c1, c2, c3 = st.columns(3)
        with c1:
            kpi("Filas fuente", f"{len(source_df):,}")
        with c2:
            kpi("Columnas horizonte", f"{len(mcols)}")
        with c3:
            kpi("Hoja origen", source_sheet_name)

        with st.expander("Vista previa del archivo fuente"):
            st.dataframe(source_df.head(20), use_container_width=True)

        plan_final, plan_trace, alerts = build_plan_demand(
            source_df=source_df,
            company_default=company_default,
            country_default=country_default,
            category_default=category_default,
            master_df=master_df,
            price_df=price_df,
            abc_df=abc_df,
            policy_df=policy_df,
        )

        st.subheader("Resultado de la traducción")
        rc1, rc2, rc3, rc4 = st.columns(4)
        with rc1:
            kpi("Registros traducidos", f"{len(plan_final):,}")
        with rc2:
            kpi("SKU únicos", f"{plan_final['SKU'].nunique():,}")
        with rc3:
            kpi("Forecast total cajas", f"{plan_final[COL_FORECAST].sum():,.0f}")
        with rc4:
            pct = 0 if len(plan_final) == 0 else (plan_final[COL_PRICE].notna().mean() * 100)
            kpi("Cobertura precio", f"{pct:,.1f}%")

        tabs = st.tabs(["Plan_Demanda", "Alertas", "Trazabilidad", "Política ABCXYZ"])
        with tabs[0]:
            st.dataframe(plan_final, use_container_width=True, hide_index=True)
        with tabs[1]:
            st.dataframe(alerts, use_container_width=True, hide_index=True)
        with tabs[2]:
            st.dataframe(plan_trace, use_container_width=True, hide_index=True)
        with tabs[3]:
            st.dataframe(policy_df, use_container_width=True, hide_index=True)

        export_bytes = to_excel_bytes(
            {
                "Plan_Demanda": plan_final,
                "Alertas": alerts,
                "Trazabilidad": plan_trace,
                "Politica_ABCXYZ": policy_df,
            }
        )
        st.download_button(
            "Descargar Plantilla_Plan_Demanda traducida",
            export_bytes,
            file_name="Plantilla_Plan_Demanda_Traducida.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )
    except Exception as exc:
        st.error(f"Se presentó un error en la traducción: {exc}")
    st.stop()
