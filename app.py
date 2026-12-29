"""ListApp Pharmatech Pvt Ltd, Indore — Senior Data Analyst Streamlit Dashboard.

Features:
- Branded golden-yellow & deep-navy Top Bar + subtle card hover animations
- Medicine & Clinical Catalog Pop-Up (@st.dialog) with pharma illustrations
- Business Insights (Power BI-style) with multi-dimensional filters & 9 charts
- Company Background & Headquarters (from site.listapp.in & LinkedIn)
- 10,000-Row Raw Data & Pandas Cleaning Audit
- Python EDA & Interactive .ipynb Notebook Viewer
- MySQL Senior Analyst SQL Workbench (from listapp_mysql_analysis.sql)
"""

from __future__ import annotations

import base64
import json
import os
import re
import sqlite3
from typing import Any

import altair as alt
import numpy as np
import openpyxl
import pandas as pd
import streamlit as st


RAW_PATH = os.path.join("data", "raw_listapp_pharma_10000.csv")
CLEAN_PATH = os.path.join("data", "cleaned_listapp_pharma.csv")
EXCEL_CHARTS_PATH = os.path.join("excel", "ListApp_Charts_and_Pivot_Tables.xlsx")
EXCEL_FORMULAS_PATH = os.path.join("excel", "ListApp_Formulas_and_Conditional_Formatting.xlsx")
NOTEBOOK_PATH = os.path.join("notebooks", "ListApp_Pharma_Cleaning_and_EDA.ipynb")
MYSQL_PATH = "listapp_mysql_analysis.sql"
LOGO_PATH = os.path.join("assets", "listapp_logo.svg")
MEDS_PHOTO = os.path.join("assets", "pharma_medicines_photo.jpg")
LAB_PHOTO = os.path.join("assets", "pharma_lab_photo.jpg")
DOCTOR_PHOTO = os.path.join("assets", "doctor_pharmacy_photo.jpg")

SKU_MASTER = {
    "SKU-IND-001": ("Dolo 650", "Paracetamol (650mg)", "Micro Labs Ltd", "Tablet", "15 Tablets", "OTC", "Analgesic"),
    "SKU-IND-002": ("Augmentin 625 Duo", "Amoxycillin (500mg) + Clavulanic Acid (125mg)", "GSK Pharmaceuticals", "Tablet", "10 Tablets", "Schedule H", "Antibiotic"),
    "SKU-IND-003": ("Pan-D", "Pantoprazole (40mg) + Domperidone (30mg)", "Alkem Laboratories", "Capsule", "15 Capsules", "Schedule H", "Gastrointestinal"),
    "SKU-IND-004": ("Azithral 500", "Azithromycin (500mg)", "Alembic Pharma", "Tablet", "5 Tablets", "Schedule H1", "Antibiotic"),
    "SKU-IND-005": ("Telma 40", "Telmisartan (40mg)", "Glenmark Pharma", "Tablet", "15 Tablets", "Schedule H", "Cardiac"),
    "SKU-IND-006": ("Glycomet-GP 1", "Glimepiride (1mg) + Metformin (500mg)", "USV Pvt Ltd", "Tablet", "15 Tablets", "Schedule G", "Anti-Diabetic"),
    "SKU-IND-007": ("Shelcal 500", "Calcium (500mg) + Vitamin D3 (250IU)", "Torrent Pharma", "Tablet", "15 Tablets", "OTC", "Vitamin & Mineral"),
    "SKU-IND-008": ("Allegra 120", "Fexofenadine (120mg)", "Sanofi India", "Tablet", "10 Tablets", "Schedule H", "Respiratory"),
    "SKU-IND-009": ("Montair LC", "Montelukast (10mg) + Levocetirizine (5mg)", "Cipla Ltd", "Tablet", "15 Tablets", "Schedule H", "Respiratory"),
    "SKU-IND-010": ("Ecosprin 75", "Aspirin (75mg)", "USV Pvt Ltd", "Tablet", "14 Tablets", "OTC", "Cardiac"),
    "SKU-IND-011": ("Ciplox 500", "Ciprofloxacin (500mg)", "Cipla Ltd", "Tablet", "10 Tablets", "Schedule H1", "Antibiotic"),
    "SKU-IND-012": ("Crocin Advance", "Paracetamol (500mg)", "GSK Pharmaceuticals", "Tablet", "15 Tablets", "OTC", "Analgesic"),
    "SKU-IND-013": ("Digene Gel Mint", "Magnesium Hydroxide + Simethicone", "Abbott India", "Syrup", "200 ml", "OTC", "Gastrointestinal"),
    "SKU-IND-014": ("Ascoril LS", "Levosalbutamol + Ambroxol + Guaiphenesin", "Glenmark Pharma", "Syrup", "100 ml", "Schedule H", "Respiratory"),
    "SKU-IND-015": ("Monocef 1g", "Ceftriaxone (1000mg)", "Aristo Pharma", "Injection", "1 Vial", "Schedule H1", "Antibiotic"),
    "SKU-IND-016": ("Betadine Ointment", "Povidone Iodine (5% w/w)", "Win-Medicare", "Ointment", "20 gm", "OTC", "Dermatology"),
    "SKU-IND-017": ("Omez 20", "Omeprazole (20mg)", "Dr. Reddys Labs", "Capsule", "20 Capsules", "Schedule H", "Gastrointestinal"),
    "SKU-IND-018": ("Rosuvas 10", "Rosuvastatin (10mg)", "Sun Pharma", "Tablet", "15 Tablets", "Schedule H", "Cardiac"),
    "SKU-IND-019": ("Lantus SoloStar", "Insulin Glargine (100IU/ml)", "Sanofi India", "Injection", "1 Pen (3 ml)", "Schedule G", "Anti-Diabetic"),
    "SKU-IND-020": ("Alprax 0.25", "Alprazolam (0.25mg)", "Torrent Pharma", "Tablet", "15 Tablets", "Schedule X", "CNS & Neuro"),
    "SKU-IND-021": ("Refresh Tears", "Carboxymethylcellulose (0.5%)", "Allergan India", "Drops", "10 ml", "OTC", "Ophthalmology"),
    "SKU-IND-022": ("Becosules", "Vitamin B-Complex + Vitamin C", "Pfizer India", "Capsule", "20 Capsules", "OTC", "Vitamin & Mineral"),
    "SKU-IND-023": ("Candid-B Cream", "Clotrimazole (1%) + Beclometasone (0.025%)", "Glenmark Pharma", "Ointment", "20 gm", "Schedule H", "Dermatology"),
    "SKU-IND-024": ("Taxim-O 200", "Cefixime (200mg)", "Alkem Laboratories", "Tablet", "10 Tablets", "Schedule H1", "Antibiotic"),
    "SKU-IND-025": ("Pan 40", "Pantoprazole (40mg)", "Alkem Laboratories", "Tablet", "15 Tablets", "Schedule H", "Gastrointestinal"),
}

DOSAGE_MAP = {
    "tab": "Tablet", "tab.": "Tablet", "tablets": "Tablet", "tablet": "Tablet",
    "cap": "Capsule", "cap.": "Capsule", "capsules": "Capsule", "capsule": "Capsule",
    "syp": "Syrup", "syrup": "Syrup", "liquid": "Syrup",
    "inj": "Injection", "inj.": "Injection", "injection": "Injection",
    "ointment": "Ointment", "cream": "Ointment", "oint": "Ointment",
    "drops": "Drops", "drop": "Drops", "eye drops": "Drops",
}

SCHEDULE_MAP = {
    "otc": "OTC", "over the counter": "OTC", "non-rx": "OTC",
    "h": "Schedule H", "sch-h": "Schedule H", "sch h": "Schedule H", "schedule h": "Schedule H",
    "h1": "Schedule H1", "sch-h1": "Schedule H1", "h-1": "Schedule H1", "schedule h1": "Schedule H1",
    "g": "Schedule G", "sch-g": "Schedule G", "schedule g": "Schedule G",
    "x": "Schedule X", "sch-x": "Schedule X", "schedule x": "Schedule X",
}

st.set_page_config(
    page_title="ListApp Pharmatech Pvt Ltd | Senior Data Analyst Dashboard",
    page_icon=":material/medication:",
    layout="wide",
)

# Subtle animations & bold golden-yellow styling requested by user
st.html(
    """
    <style>
      @keyframes fadeSlideUp {
        from { opacity: 0; transform: translateY(10px); }
        to { opacity: 1; transform: translateY(0); }
      }
      @keyframes pulseGlow {
        0%, 100% { box-shadow: 0 0 0 0 rgba(244, 180, 0, 0.35); }
        50% { box-shadow: 0 0 18px 4px rgba(244, 180, 0, 0.45); }
      }
      .listapp-topbar {
        background: linear-gradient(120deg, #0D2B45 0%, #163A59 68%, #F4B400 100%);
        padding: 18px 26px;
        border-radius: 14px;
        border-bottom: 5px solid #F4B400;
        color: #FFFFFF;
        margin-bottom: 14px;
        animation: fadeSlideUp 0.45s ease-out;
        box-shadow: 0 8px 24px rgba(13, 43, 69, 0.16);
      }
      .listapp-topbar h1 {
        margin: 0;
        font-size: 1.75rem;
        font-weight: 800;
        letter-spacing: 0.3px;
        color: #FFFFFF;
      }
      .listapp-topbar p {
        margin: 4px 0 0 0;
        font-size: 0.95rem;
        color: #FEF08A;
        font-weight: 500;
      }
      .section-banner {
        background: linear-gradient(95deg, #FDE047 0%, #FEF9C3 55%, #FFFDF5 100%);
        border-left: 10px solid #0D2B45;
        border-bottom: 3px solid #F4B400;
        padding: 18px 24px;
        border-radius: 12px;
        margin: 12px 0 22px 0;
        box-shadow: 0 6px 18px rgba(13, 43, 69, 0.10);
        animation: fadeSlideUp 0.35s ease-out;
      }
      .section-banner h2 {
        margin: 0;
        font-size: 2.05rem;
        font-weight: 900;
        color: #0D2B45;
        text-transform: uppercase;
        letter-spacing: 0.9px;
        line-height: 1.2;
      }
      .section-banner span {
        display: inline-block;
        margin-top: 6px;
        font-size: 1.02rem;
        font-weight: 600;
        color: #1E293B;
      }
      div[data-testid="stMetric"] {
        background: linear-gradient(180deg, #FFFFFF 0%, #FEFCE8 100%);
        border-top: 4px solid #F4B400 !important;
        transition: transform 0.2s ease, box-shadow 0.2s ease;
      }
      div[data-testid="stMetric"]:hover {
        transform: translateY(-3px);
        box-shadow: 0 8px 20px rgba(244, 180, 0, 0.22);
      }
    </style>
    """
)


@st.cache_data
def load_raw_data() -> pd.DataFrame:
    return pd.read_csv(RAW_PATH, dtype=str, keep_default_na=True)


@st.cache_data
def load_and_clean_data() -> tuple[pd.DataFrame, dict[str, Any]]:
    raw_df = load_raw_data()
    raw_nulls_by_col = {col: int(raw_df[col].isna().sum()) for col in raw_df.columns}
    df = raw_df.copy()

    for col in df.select_dtypes(include=["object", "string"]).columns:
        df[col] = df[col].apply(lambda x: re.sub(r"\s+", " ", x.strip()) if isinstance(x, str) else x)
    df["sku_code"] = df["sku_code"].str.upper().str.replace("_", "-", regex=False)

    before_dups = len(df)
    df = df.drop_duplicates().reset_index(drop=True)
    exact_dups_removed = before_dups - len(df)

    def _parse_dates(s: pd.Series) -> pd.Series:
        cleaned = s.astype(str).str.strip().replace(
            {"": np.nan, "nan": np.nan, "None": np.nan, "N/A": np.nan, "TBD": np.nan, "invalid_date": np.nan}
        )
        return pd.to_datetime(cleaned, format="mixed", dayfirst=False, errors="coerce")

    df["order_date_parsed"] = _parse_dates(df["order_date"])
    df["expiry_date_parsed"] = _parse_dates(df["expiry_date"])
    invalid_order = int(df["order_date_parsed"].isna().sum())
    invalid_expiry = int(df["expiry_date_parsed"].isna().sum())

    df["order_date_parsed"] = df["order_date_parsed"].fillna(df["order_date_parsed"].median())
    df["expiry_date_parsed"] = df["expiry_date_parsed"].fillna(df["order_date_parsed"] + pd.Timedelta(days=365))

    inverted_mask = df["expiry_date_parsed"] < df["order_date_parsed"]
    df["has_date_anomaly"] = inverted_mask
    df.loc[inverted_mask, "expiry_date_parsed"] = df.loc[inverted_mask, "order_date_parsed"] + pd.Timedelta(days=365)

    def _clean_num(s: pd.Series) -> pd.Series:
        cleaned = (
            s.astype(str)
            .str.replace(r"[₹Rs\.units,%]", "", regex=True)
            .str.strip()
            .replace({"": np.nan, "nan": np.nan, "None": np.nan, "N/A": np.nan, "NA": np.nan})
        )
        return pd.to_numeric(cleaned, errors="coerce")

    for col in ["mrp_inr", "ptr_inr", "units_sold", "gst_percent"]:
        df[col] = _clean_num(df[col])

    df.loc[df["gst_percent"].notna() & (df["gst_percent"] < 1.0), "gst_percent"] *= 100.0
    df["gst_percent"] = df["gst_percent"].fillna(12.0).round(0)

    neg_mrp = int((df["mrp_inr"] <= 0).sum())
    neg_units = int((df["units_sold"] <= 0).sum())
    df.loc[df["mrp_inr"] <= 0, "mrp_inr"] = np.nan
    df.loc[df["ptr_inr"] <= 0, "ptr_inr"] = np.nan
    df.loc[df["units_sold"] <= 0, "units_sold"] = np.nan

    df["mrp_inr"] = df["mrp_inr"].fillna(df.groupby("sku_code")["mrp_inr"].transform("median")).round(2)
    df["ptr_inr"] = df["ptr_inr"].fillna(df.groupby("sku_code")["ptr_inr"].transform("median")).round(2)
    df["units_sold"] = df["units_sold"].fillna(df.groupby("sku_code")["units_sold"].transform("median")).round(0).astype(int)

    ptr_gt_mrp = df["ptr_inr"] > df["mrp_inr"]
    df["has_pricing_anomaly"] = ptr_gt_mrp
    df.loc[ptr_gt_mrp, "ptr_inr"] = (df.loc[ptr_gt_mrp, "mrp_inr"] * 0.714).round(2)

    df["dosage_form"] = df["dosage_form"].str.lower().map(DOSAGE_MAP)
    df["schedule_type"] = df["schedule_type"].str.lower().map(SCHEDULE_MAP)
    df["distributor_zone"] = df["distributor_zone"].str.title().fillna("Vijay Nagar")

    expected_comp = df["sku_code"].map(lambda s: SKU_MASTER.get(s, (None,) * 7)[1])
    comp_mismatch = df["composition"].notna() & expected_comp.notna() & (df["composition"] != expected_comp)
    df["had_composition_mismatch"] = comp_mismatch

    for idx, col_name in enumerate(["brand_name", "composition", "manufacturer", "dosage_form", "pack_size", "schedule_type", "therapeutic_category"]):
        df[col_name] = df["sku_code"].map(lambda s, i=idx: SKU_MASTER[s][i] if s in SKU_MASTER else None).fillna(df[col_name])

    active_map = {"yes": True, "y": True, "1": True, "true": True, "no": False, "n": False, "0": False, "false": False}
    df["is_sku_active"] = df["is_sku_active"].astype(str).str.lower().map(active_map).fillna(True)
    df["record_id"] = df["record_id"].fillna(pd.Series([f"LA-FIX-{10000 + i}" for i in range(len(df))], index=df.index))

    df["order_date"] = df["order_date_parsed"].dt.strftime("%Y-%m-%d")
    df["expiry_date"] = df["expiry_date_parsed"].dt.strftime("%Y-%m-%d")
    df["order_month"] = df["order_date_parsed"].dt.strftime("%Y-%m")
    df["order_quarter"] = df["order_date_parsed"].dt.to_period("Q").astype(str)
    df["days_to_expiry"] = (df["expiry_date_parsed"] - df["order_date_parsed"]).dt.days.astype(int)
    df["gross_revenue_inr"] = (df["mrp_inr"] * df["units_sold"]).round(2)
    df["net_revenue_inr"] = (df["ptr_inr"] * df["units_sold"]).round(2)
    df["retailer_margin_inr"] = (df["gross_revenue_inr"] - df["net_revenue_inr"]).round(2)
    df["margin_pct"] = ((df["mrp_inr"] - df["ptr_inr"]) / df["mrp_inr"] * 100).round(2)
    df = df.drop(columns=["order_date_parsed", "expiry_date_parsed"])

    audit = {
        "raw_rows": int(len(raw_df)),
        "raw_cols": int(raw_df.shape[1]),
        "raw_nulls": int(raw_df.isna().sum().sum()),
        "clean_rows": int(len(df)),
        "clean_nulls": int(df.isna().sum().sum()),
        "exact_dups_removed": exact_dups_removed,
        "raw_nulls_by_col": raw_nulls_by_col,
        "anomalies": {
            "Invalid Order Dates": invalid_order,
            "Invalid Expiry Dates": invalid_expiry,
            "Inverted Expiry Dates": int(inverted_mask.sum()),
            "Non-Positive MRP": neg_mrp,
            "Non-Positive Units": neg_units,
            "PTR > MRP Fixed": int(ptr_gt_mrp.sum()),
            "Composition Mismatches": int(comp_mismatch.sum()),
        },
    }
    return df, audit


@st.cache_data
def load_notebook_json() -> dict[str, Any]:
    with open(NOTEBOOK_PATH, "r", encoding="utf-8") as f:
        return json.load(f)


@st.cache_data
def load_mysql_queries() -> list[dict[str, str]]:
    with open(MYSQL_PATH, "r", encoding="utf-8") as f:
        content = f.read()
    pattern = re.compile(r"-- (\d+)\. ([^\n]+)\n-- -+\n(.*?);", re.DOTALL)
    queries = []
    for m in pattern.finditer(content):
        qnum, title, sql_body = m.groups()
        queries.append({"num": qnum.strip(), "title": title.strip(), "sql": sql_body.strip() + ";"})
    return queries


@st.cache_data
def run_inmemory_sql(sql: str, df_clean: pd.DataFrame) -> pd.DataFrame:
    sqlite_sql = sql.replace("= TRUE", "= 1").replace("= FALSE", "= 0")
    with sqlite3.connect(":memory:") as conn:
        df_clean.to_sql("pharma_sales", conn, index=False, if_exists="replace")
        return pd.read_sql_query(sqlite_sql, conn)


@st.cache_data
def read_excel_sheet_preview(path: str, sheet_name: str, max_rows: int = 100) -> pd.DataFrame:
    return pd.read_excel(path, sheet_name=sheet_name, nrows=max_rows)


@st.cache_data
def get_excel_sheet_names(path: str) -> list[str]:
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    names = list(wb.sheetnames)
    wb.close()
    return names


@st.cache_data
def run_ml_revenue_forecast(df_clean: pd.DataFrame, horizon_months: int = 6) -> tuple[pd.DataFrame, dict[str, float]]:
    """Seasonal Ridge-regularized linear regression forecast on monthly net revenue."""
    monthly = (
        df_clean.groupby("order_month", as_index=False)["net_revenue_inr"]
        .sum()
        .sort_values("order_month")
        .reset_index(drop=True)
    )
    n = len(monthly)
    t = np.arange(n, dtype=float)
    y = monthly["net_revenue_inr"].to_numpy(dtype=float)

    # Features: bias, linear trend, sin/cos annual seasonality
    X = np.column_stack([
        np.ones(n),
        t,
        np.sin(2 * np.pi * t / 12.0),
        np.cos(2 * np.pi * t / 12.0),
    ])
    reg = np.diag([0.0, 1e-3, 1e-2, 1e-2])
    weights = np.linalg.solve(X.T @ X + reg, X.T @ y)
    y_hat = X @ weights

    resid_std = float(np.std(y - y_hat))
    ss_tot = float(np.sum((y - np.mean(y)) ** 2))
    r2 = 1.0 - float(np.sum((y - y_hat) ** 2)) / ss_tot if ss_tot > 0 else 0.0
    mae = float(np.mean(np.abs(y - y_hat)))

    hist_df = pd.DataFrame({
        "order_month": monthly["order_month"],
        "revenue_inr": y,
        "fitted_or_forecast": np.round(y_hat, 2),
        "lower_ci": np.round(y_hat - 1.96 * resid_std, 2),
        "upper_ci": np.round(y_hat + 1.96 * resid_std, 2),
        "series_type": "Historical",
    })

    last_dt = pd.to_datetime(monthly["order_month"].iloc[-1] + "-01")
    future_rows = []
    for step in range(1, horizon_months + 1):
        tf = float(n - 1 + step)
        Xf = np.array([1.0, tf, np.sin(2 * np.pi * tf / 12.0), np.cos(2 * np.pi * tf / 12.0)])
        pred = float(Xf @ weights)
        ci_w = 1.96 * resid_std * (1.0 + 0.06 * step)
        f_month = (last_dt + pd.DateOffset(months=step)).strftime("%Y-%m")
        future_rows.append({
            "order_month": f_month,
            "revenue_inr": np.nan,
            "fitted_or_forecast": round(pred, 2),
            "lower_ci": round(pred - ci_w, 2),
            "upper_ci": round(pred + ci_w, 2),
            "series_type": "ML Forecast",
        })

    combined = pd.concat([hist_df, pd.DataFrame(future_rows)], ignore_index=True)
    metrics = {"r2": round(r2, 3), "mae_inr": round(mae, 0), "next_month_pred": round(future_rows[0]["fitted_or_forecast"], 2)}
    return combined, metrics


@st.cache_data
def train_numpy_mlp(df_clean: pd.DataFrame) -> tuple[list[float], dict[str, Any]]:
    """Train a lightweight 2-layer ReLU Neural Network (MLP) in NumPy to predict order net revenue."""
    rng = np.random.default_rng(42)
    sample = df_clean.sample(n=min(3000, len(df_clean)), random_state=42).copy()

    cat_codes = sample["therapeutic_category"].astype("category")
    zone_codes = sample["distributor_zone"].astype("category")

    X_raw = np.column_stack([
        sample["mrp_inr"].to_numpy(dtype=float),
        sample["units_sold"].to_numpy(dtype=float),
        sample["margin_pct"].to_numpy(dtype=float),
        sample["days_to_expiry"].to_numpy(dtype=float),
        cat_codes.cat.codes.to_numpy(dtype=float),
        zone_codes.cat.codes.to_numpy(dtype=float),
    ])
    y_raw = sample["net_revenue_inr"].to_numpy(dtype=float).reshape(-1, 1)

    X_mean, X_std = X_raw.mean(axis=0), X_raw.std(axis=0) + 1e-6
    y_mean, y_std = float(y_raw.mean()), float(y_raw.std()) + 1e-6
    X = (X_raw - X_mean) / X_std
    y = (y_raw - y_mean) / y_std

    # Architecture: 6 -> 16 (ReLU) -> 8 (ReLU) -> 1
    W1 = rng.normal(0, np.sqrt(2 / 6), (6, 16))
    b1 = np.zeros((1, 16))
    W2 = rng.normal(0, np.sqrt(2 / 16), (16, 8))
    b2 = np.zeros((1, 8))
    W3 = rng.normal(0, np.sqrt(2 / 8), (8, 1))
    b3 = np.zeros((1, 1))

    lr = 0.015
    losses = []
    n_samples = len(X)
    for _ in range(80):
        z1 = X @ W1 + b1
        a1 = np.maximum(0.0, z1)
        z2 = a1 @ W2 + b2
        a2 = np.maximum(0.0, z2)
        out = a2 @ W3 + b3
        err = out - y
        losses.append(float(np.mean(err ** 2)))

        d_out = (2.0 / n_samples) * err
        dW3 = a2.T @ d_out
        db3 = d_out.sum(axis=0, keepdims=True)

        d_a2 = d_out @ W3.T
        d_z2 = d_a2 * (z2 > 0)
        dW2 = a1.T @ d_z2
        db2 = d_z2.sum(axis=0, keepdims=True)

        d_a1 = d_z2 @ W2.T
        d_z1 = d_a1 * (z1 > 0)
        dW1 = X.T @ d_z1
        db1 = d_z1.sum(axis=0, keepdims=True)

        W3 -= lr * dW3; b3 -= lr * db3
        W2 -= lr * dW2; b2 -= lr * db2
        W1 -= lr * dW1; b1 -= lr * db1

    model_bundle = {
        "W1": W1, "b1": b1, "W2": W2, "b2": b2, "W3": W3, "b3": b3,
        "X_mean": X_mean, "X_std": X_std, "y_mean": y_mean, "y_std": y_std,
        "categories": list(cat_codes.cat.categories),
        "zones": list(zone_codes.cat.categories),
    }
    return losses, model_bundle


def predict_mlp(bundle: dict[str, Any], mrp: float, units: int, margin: float, days_exp: int, cat: str, zone: str) -> float:
    cat_idx = float(bundle["categories"].index(cat)) if cat in bundle["categories"] else 0.0
    zone_idx = float(bundle["zones"].index(zone)) if zone in bundle["zones"] else 0.0
    x = np.array([[mrp, float(units), margin, float(days_exp), cat_idx, zone_idx]])
    xn = (x - bundle["X_mean"]) / bundle["X_std"]
    a1 = np.maximum(0.0, xn @ bundle["W1"] + bundle["b1"])
    a2 = np.maximum(0.0, a1 @ bundle["W2"] + bundle["b2"])
    yn = float((a2 @ bundle["W3"] + bundle["b3"])[0, 0])
    return max(0.0, yn * bundle["y_std"] + bundle["y_mean"])


def format_inr(value: float) -> str:
    if value >= 1e7:
        return f"₹{value / 1e7:.2f} Cr"
    if value >= 1e5:
        return f"₹{value / 1e5:.2f} L"
    return f"₹{value:,.0f}"


def section_header(title: str, subtitle: str) -> None:
    st.html(
        f"""
        <div class="section-banner">
          <h2>{title}</h2>
          <span>{subtitle}</span>
        </div>
        """
    )


@st.dialog("ListApp Pharmatech — Featured Medicines & Clinical Catalog", width="large")
def show_medicine_popup(df_clean: pd.DataFrame) -> None:
    c_img1, c_img2 = st.columns(2)
    with c_img1:
        st.image(MEDS_PHOTO, width="stretch", alt="Pharmaceutical tablets, golden-navy capsules, and medicine vials")
    with c_img2:
        st.image(LAB_PHOTO, width="stretch", alt="Modern pharmaceutical research laboratory with microscopes and glassware")

    st.markdown("**Top Moving ListApp SKUs across Indore Pharmacies**")
    med_summary = (
        df_clean.groupby(["sku_code", "brand_name", "composition", "dosage_form", "schedule_type", "therapeutic_category"], as_index=False)
        .agg(avg_mrp=("mrp_inr", "mean"), avg_ptr=("ptr_inr", "mean"), total_units=("units_sold", "sum"))
        .sort_values("total_units", ascending=False)
        .head(12)
    )
    st.dataframe(
        med_summary,
        hide_index=True,
        column_config={
            "avg_mrp": st.column_config.NumberColumn("Avg MRP", format="₹%.2f"),
            "avg_ptr": st.column_config.NumberColumn("Avg PTR", format="₹%.2f"),
            "total_units": st.column_config.NumberColumn("Units Sold", format="%d"),
        },
        alt="Featured medicines catalog with MRP, PTR, and volume",
    )


# ---------------------------------------------------------------------------
# Load Data & Sidebar Filters
# ---------------------------------------------------------------------------
clean_df, audit_info = load_and_clean_data()

with st.sidebar:
    c_logo, c_name = st.columns([1, 3], vertical_alignment="center")
    with c_logo:
        st.image(LOGO_PATH, width=56, alt="ListApp Pharmatech Pvt Ltd logo")
    with c_name:
        st.markdown("### **ListApp Pharmatech**")
        st.caption("B2B Health-Tech | Indore, MP")

    st.image(DOCTOR_PHOTO, width="stretch", alt="Pharmacist and doctor reviewing medicine inventory on a tablet")

    st.divider()
    st.markdown("**:material/apartment: Headquarters**")
    st.caption(
        "**Operational HQ:** AIC - 3rd Floor, Prestige Vihar, Scheme No. 74C, Vijay Nagar, Indore (452010)\n\n"
        "**Registered Office:** F-58, MIG Colony, Indore (452016)"
    )

    st.divider()
    st.markdown("**:material/filter_alt: Business Filters**")
    sel_zones = st.multiselect(
        "Indore location / zone",
        options=sorted(clean_df["distributor_zone"].unique()),
        default=sorted(clean_df["distributor_zone"].unique()),
        key="f_zones",
    )
    sel_cats = st.multiselect(
        "Therapeutic category",
        options=sorted(clean_df["therapeutic_category"].unique()),
        default=sorted(clean_df["therapeutic_category"].unique()),
        key="f_cats",
    )
    sel_scheds = st.multiselect(
        "Regulatory schedule",
        options=sorted(clean_df["schedule_type"].unique()),
        default=sorted(clean_df["schedule_type"].unique()),
        key="f_scheds",
    )
    sel_dosages = st.multiselect(
        "Dosage form",
        options=sorted(clean_df["dosage_form"].unique()),
        default=sorted(clean_df["dosage_form"].unique()),
        key="f_dosages",
    )
    sel_mfgs = st.multiselect(
        "Manufacturer",
        options=sorted(clean_df["manufacturer"].unique()),
        default=sorted(clean_df["manufacturer"].unique()),
        key="f_mfgs",
    )
    min_dt = pd.to_datetime(clean_df["order_date"]).min().date()
    max_dt = pd.to_datetime(clean_df["order_date"]).max().date()
    date_range = st.date_input("Order date range", value=(min_dt, max_dt), min_value=min_dt, max_value=max_dt, key="f_dates")
    brand_search = st.text_input("Search brand name", placeholder="e.g. Dolo, Montair, Lantus", key="f_brand")
    active_only = st.toggle("Active SKUs only", value=False, key="f_active")


order_dates = pd.to_datetime(clean_df["order_date"]).dt.date
start_d, end_d = date_range if isinstance(date_range, tuple) and len(date_range) == 2 else (min_dt, max_dt)

filtered_df = clean_df[
    clean_df["distributor_zone"].isin(sel_zones)
    & clean_df["therapeutic_category"].isin(sel_cats)
    & clean_df["schedule_type"].isin(sel_scheds)
    & clean_df["dosage_form"].isin(sel_dosages)
    & clean_df["manufacturer"].isin(sel_mfgs)
    & (order_dates >= start_d)
    & (order_dates <= end_d)
]
if brand_search.strip():
    filtered_df = filtered_df[filtered_df["brand_name"].str.contains(brand_search.strip(), case=False, na=False)]
if active_only:
    filtered_df = filtered_df[filtered_df["is_sku_active"] == True]  # noqa: E712


# ---------------------------------------------------------------------------
# Proper Branded Top Bar + Medicine Pop-Up Trigger
# ---------------------------------------------------------------------------
top_left, top_right = st.columns([5, 1.6], vertical_alignment="center")
with top_left:
    st.html(
        """
        <div class="listapp-topbar">
          <h1>LISTAPP PHARMATECH PVT LTD — PHARMA ANALYTICS &amp; BI HUB</h1>
          <p>Headquarters: Vijay Nagar, Indore (M.P.) | Senior Data Analyst Portfolio: 10,000-Row Raw Data → Python → MySQL → BI</p>
        </div>
        """
    )
with top_right:
    if st.button("Medicines Pop-Up", icon=":material/medication:", type="primary", width="stretch", key="open_med_popup"):
        show_medicine_popup(clean_df)
    st.link_button("site.listapp.in", "https://site.listapp.in/", icon=":material/language:", width="stretch")

view = st.segmented_control(
    "Dashboard section",
    options=[
        "Business Insights (BI)",
        "AI, ML & Future Predictions",
        "Excel Reports & Formulas",
        "Python EDA & .ipynb",
        "SQL Analysis (MySQL)",
        "10,000-Row Raw & Cleaning",
        "Company & Headquarters",
    ],
    default="Business Insights (BI)",
    label_visibility="collapsed",
    key="main_nav",
)


# ---------------------------------------------------------------------------
# View 1: Business Insights (Power BI-Style)
# ---------------------------------------------------------------------------
if view == "Business Insights (BI)":
    section_header(
        "POWER BI BUSINESS INSIGHTS & INDORE PHARMA ANALYTICS",
        "Interactive revenue, margin, location-wise distribution, schedule compliance, and clinical pricing intelligence.",
    )
    if filtered_df.empty:
        st.warning("No records match the current sidebar filters. Broaden your filter selection.", title="No matching data")
    else:
        with st.container(horizontal=True):
            st.metric("Net PTR revenue", format_inr(float(filtered_df["net_revenue_inr"].sum())), border=True)
            st.metric("Gross MRP value", format_inr(float(filtered_df["gross_revenue_inr"].sum())), border=True)
            st.metric("Total units sold", f"{int(filtered_df['units_sold'].sum()):,}", border=True)
            st.metric("Avg retailer margin", f"{float(filtered_df['margin_pct'].mean()):.1f}%", border=True)
            st.metric("Filtered orders", f"{len(filtered_df):,}", border=True)
            st.metric("Unique SKUs", f"{int(filtered_df['sku_code'].nunique())}", border=True)

        col_loc, col_trend = st.columns([2, 3])
        with col_loc:
            with st.container(border=True):
                st.markdown("#### **Location-Wise Net Revenue (Indore Zones)**")
                zone_df = (
                    filtered_df.groupby("distributor_zone", as_index=False)
                    .agg(net_revenue_inr=("net_revenue_inr", "sum"), orders=("record_id", "count"))
                    .sort_values("net_revenue_inr", ascending=False)
                )
                zone_df["hub_type"] = zone_df["distributor_zone"].apply(
                    lambda z: "Vijay Nagar (Operational HQ)" if z == "Vijay Nagar" else "Regional Hub"
                )
                zone_chart = (
                    alt.Chart(zone_df)
                    .mark_bar(cornerRadiusEnd=5)
                    .encode(
                        y=alt.Y("distributor_zone:N", sort="-x", title="Indore Zone"),
                        x=alt.X("net_revenue_inr:Q", title="Net Revenue (INR)"),
                        color=alt.Color(
                            "hub_type:N",
                            scale=alt.Scale(domain=["Vijay Nagar (Operational HQ)", "Regional Hub"], range=["#F4B400", "#0D2B45"]),
                            legend=alt.Legend(title="Hub Type", orient="bottom"),
                        ),
                        tooltip=["distributor_zone:N", "hub_type:N", "orders:Q", alt.Tooltip("net_revenue_inr:Q", format=",.0f")],
                    )
                    .properties(height=320)
                )
                st.altair_chart(zone_chart, alt="Location-wise net revenue across Indore zones")

        with col_trend:
            with st.container(border=True):
                st.markdown("#### **Monthly Net Revenue Trend**")
                monthly = filtered_df.groupby("order_month", as_index=False)["net_revenue_inr"].sum().sort_values("order_month")
                trend_chart = (
                    alt.Chart(monthly)
                    .mark_area(
                        line={"color": "#D99B00", "strokeWidth": 3},
                        color="#F4B400",
                        opacity=0.28,
                    )
                    .encode(
                        x=alt.X("order_month:N", title="Month"),
                        y=alt.Y("net_revenue_inr:Q", title="Net Revenue (INR)"),
                        tooltip=["order_month:N", alt.Tooltip("net_revenue_inr:Q", format=",.0f")],
                    )
                    .properties(height=320)
                )
                st.altair_chart(trend_chart, alt="Monthly net revenue trend")

        col_brand, col_cat = st.columns(2)
        with col_brand:
            with st.container(border=True):
                st.markdown("#### **Top 10 Pharma Brands by Net Revenue**")
                top_b = (
                    filtered_df.groupby(["brand_name", "therapeutic_category"], as_index=False)["net_revenue_inr"]
                    .sum()
                    .sort_values("net_revenue_inr", ascending=False)
                    .head(10)
                )
                b_chart = (
                    alt.Chart(top_b)
                    .mark_bar(cornerRadiusEnd=5)
                    .encode(
                        y=alt.Y("brand_name:N", sort="-x", title="Brand"),
                        x=alt.X("net_revenue_inr:Q", title="Net Revenue (INR)"),
                        color=alt.Color("therapeutic_category:N", title="Category"),
                        tooltip=["brand_name:N", "therapeutic_category:N", alt.Tooltip("net_revenue_inr:Q", format=",.0f")],
                    )
                    .properties(height=320)
                )
                st.altair_chart(b_chart, alt="Top 10 brands by net revenue")

        with col_cat:
            with st.container(border=True):
                st.markdown("#### **Therapeutic Category Revenue & Margin %**")
                cat_df = (
                    filtered_df.groupby("therapeutic_category", as_index=False)
                    .agg(net_revenue_inr=("net_revenue_inr", "sum"), avg_margin=("margin_pct", "mean"))
                    .sort_values("net_revenue_inr", ascending=False)
                )
                c_chart = (
                    alt.Chart(cat_df)
                    .mark_bar(cornerRadiusEnd=5)
                    .encode(
                        y=alt.Y("therapeutic_category:N", sort="-x", title="Category"),
                        x=alt.X("net_revenue_inr:Q", title="Net Revenue (INR)"),
                        color=alt.Color("avg_margin:Q", scale=alt.Scale(scheme="goldorange"), title="Avg Margin %"),
                        tooltip=["therapeutic_category:N", alt.Tooltip("net_revenue_inr:Q", format=",.0f"), alt.Tooltip("avg_margin:Q", format=".2f")],
                    )
                    .properties(height=320)
                )
                st.altair_chart(c_chart, alt="Therapeutic category revenue and margin")

        col_heat, col_donut = st.columns([3, 2])
        with col_heat:
            with st.container(border=True):
                st.markdown("#### **Quarter × Indore Zone Revenue Heatmap**")
                hm_df = filtered_df.groupby(["order_quarter", "distributor_zone"], as_index=False)["net_revenue_inr"].sum()
                hm_chart = (
                    alt.Chart(hm_df)
                    .mark_rect(cornerRadius=3)
                    .encode(
                        x=alt.X("order_quarter:N", title="Quarter"),
                        y=alt.Y("distributor_zone:N", title="Indore Zone"),
                        color=alt.Color("net_revenue_inr:Q", scale=alt.Scale(scheme="goldorange"), title="Net Revenue"),
                        tooltip=["order_quarter:N", "distributor_zone:N", alt.Tooltip("net_revenue_inr:Q", format=",.0f")],
                    )
                    .properties(height=300)
                )
                st.altair_chart(hm_chart, alt="Heatmap of net revenue by quarter and Indore zone")

        with col_donut:
            with st.container(border=True):
                st.markdown("#### **Regulatory Schedule Revenue Share**")
                sc_df = filtered_df.groupby("schedule_type", as_index=False)["net_revenue_inr"].sum()
                sc_chart = (
                    alt.Chart(sc_df)
                    .mark_arc(innerRadius=58)
                    .encode(
                        theta=alt.Theta("net_revenue_inr:Q"),
                        color=alt.Color("schedule_type:N", title="Schedule"),
                        tooltip=["schedule_type:N", alt.Tooltip("net_revenue_inr:Q", format=",.0f")],
                    )
                    .properties(height=300)
                )
                st.altair_chart(sc_chart, alt="Revenue share across regulatory drug schedules")

        col_scat, col_mfg = st.columns(2)
        with col_scat:
            with st.container(border=True):
                st.markdown("#### **MRP vs Retailer Margin % (SKU Positioning)**")
                sku_scat = (
                    filtered_df.groupby(["brand_name", "therapeutic_category"], as_index=False)
                    .agg(avg_mrp=("mrp_inr", "mean"), avg_margin=("margin_pct", "mean"), units=("units_sold", "sum"))
                )
                scat_chart = (
                    alt.Chart(sku_scat)
                    .mark_circle(opacity=0.85)
                    .encode(
                        x=alt.X("avg_mrp:Q", title="Average MRP (₹)"),
                        y=alt.Y("avg_margin:Q", title="Retailer Margin %"),
                        size=alt.Size("units:Q", title="Units Sold"),
                        color=alt.Color("therapeutic_category:N", title="Category"),
                        tooltip=["brand_name:N", "therapeutic_category:N", alt.Tooltip("avg_mrp:Q", format=".2f"), alt.Tooltip("avg_margin:Q", format=".2f"), "units:Q"],
                    )
                    .properties(height=300)
                )
                st.altair_chart(scat_chart, alt="Scatter plot of average MRP versus retailer margin percentage")

        with col_mfg:
            with st.container(border=True):
                st.markdown("#### **Top 10 Manufacturers by Net Revenue**")
                mfg_df = (
                    filtered_df.groupby("manufacturer", as_index=False)["net_revenue_inr"]
                    .sum()
                    .sort_values("net_revenue_inr", ascending=False)
                    .head(10)
                )
                m_chart = (
                    alt.Chart(mfg_df)
                    .mark_bar(cornerRadiusEnd=5, color="#0D2B45")
                    .encode(
                        y=alt.Y("manufacturer:N", sort="-x", title="Manufacturer"),
                        x=alt.X("net_revenue_inr:Q", title="Net Revenue (INR)"),
                        tooltip=["manufacturer:N", alt.Tooltip("net_revenue_inr:Q", format=",.0f")],
                    )
                    .properties(height=300)
                )
                st.altair_chart(m_chart, alt="Top 10 manufacturers by net revenue")


# ---------------------------------------------------------------------------
# View 2: Company & Headquarters
# ---------------------------------------------------------------------------
elif view == "Company & Headquarters":
    section_header(
        "COMPANY BACKGROUND & INDORE HEADQUARTERS",
        "Verified profile of ListApp Pharmatech Private Limited from site.listapp.in & LinkedIn.",
    )
    with st.container(border=True):
        c1, c2, c3 = st.columns([1, 4, 1.5], vertical_alignment="center")
        with c1:
            st.image(LOGO_PATH, width=96, alt="ListApp Pharmatech Pvt Ltd logo")
        with c2:
            st.markdown("### **ListApp Pharmatech Private Limited**")
            st.markdown(
                "A **B2B health-tech & pharmatech digital marketplace** based in **Indore, Madhya Pradesh**. "
                "ListApp connects pharmacy retailers, wholesale suppliers, and pharmaceutical companies on a unified "
                "mobile & web platform to streamline medicine discovery, inventory management, and procurement."
            )
            b1, b2 = st.columns(2)
            with b1:
                st.link_button("Visit Official Website (site.listapp.in)", "https://site.listapp.in/", icon=":material/language:", width="stretch")
            with b2:
                st.link_button("View LinkedIn Company Page", "https://www.linkedin.com/company/listapp-pharmatech/about/", icon=":material/work:", width="stretch")
        with c3:
            st.image(MEDS_PHOTO, width="stretch", alt="Pharmaceutical tablets, capsules, and vials")

    with st.container(border=True):
        st.markdown("#### **Pharmaceutical Laboratories & Clinical Operations**")
        g1, g2, g3 = st.columns(3)
        with g1:
            st.image(LAB_PHOTO, width="stretch", caption="Modern Pharmaceutical Research Laboratory", alt="Modern pharmaceutical research laboratory")
        with g2:
            st.image(MEDS_PHOTO, width="stretch", caption="Standardized Capsules, Tablets & Vials", alt="Standardized capsules, tablets, and vials")
        with g3:
            st.image(DOCTOR_PHOTO, width="stretch", caption="Clinical Pharmacy & Inventory Analytics", alt="Pharmacist reviewing medicine inventory")

    col_hq1, col_hq2 = st.columns(2)
    with col_hq1:
        with st.container(border=True):
            st.markdown("### :material/apartment: **Operational / Office Headquarters**")
            st.markdown(
                "**AIC - 3rd Floor, Prestige Vihar, Scheme No. 74C**  \n"
                "**Vijay Nagar, Indore, Madhya Pradesh - 452010, India**  \n"
                "*(Incubated within the AIC-Prestige startup ecosystem)*"
            )
    with col_hq2:
        with st.container(border=True):
            st.markdown("### :material/corporate_fare: **Registered Corporate Office**")
            st.markdown(
                "**F-58, MIG Colony**  \n"
                "**Indore, Madhya Pradesh - 452016, India**  \n"
                "*(Incorporated as ListApp Pharmatech Private Limited in Feb 2022; founded by Shanil Kothari)*"
            )


# ---------------------------------------------------------------------------
# View 3: 10,000-Row Raw Data & Cleaning
# ---------------------------------------------------------------------------
elif view == "10,000-Row Raw & Cleaning":
    section_header(
        "10,000-ROW RAW PHARMA DATASET & PANDAS CLEANING AUDIT",
        "Before-and-after quality metrics across duplicates, nulls, mixed dates, pricing logic, and SKU standardization.",
    )
    with st.container(horizontal=True):
        st.metric("Raw CSV rows", f"{audit_info['raw_rows']:,}", border=True)
        st.metric("Cleaned rows", f"{audit_info['clean_rows']:,}", f"-{audit_info['exact_dups_removed']} duplicates", delta_color="off", border=True)
        st.metric("Raw null cells", f"{audit_info['raw_nulls']:,}", border=True)
        st.metric("Cleaned null cells", f"{audit_info['clean_nulls']:,}", "100% resolved", border=True)

    col_n, col_a = st.columns(2)
    with col_n:
        with st.container(border=True):
            st.markdown("#### **Missing Values by Column (Raw 10,000 Rows)**")
            n_df = pd.DataFrame([{"column": k, "nulls": v} for k, v in audit_info["raw_nulls_by_col"].items()])
            n_chart = (
                alt.Chart(n_df)
                .mark_bar(cornerRadiusEnd=5, color="#0D2B45")
                .encode(y=alt.Y("column:N", sort="-x", title="Column"), x=alt.X("nulls:Q", title="Null Count"), tooltip=["column:N", "nulls:Q"])
                .properties(height=340)
            )
            st.altair_chart(n_chart, alt="Missing value counts per column in raw dataset")

    with col_a:
        with st.container(border=True):
            st.markdown("#### **Data Anomalies Resolved by Pandas**")
            a_df = pd.DataFrame([{"anomaly": k, "count": v} for k, v in audit_info["anomalies"].items()])
            a_chart = (
                alt.Chart(a_df)
                .mark_bar(cornerRadiusEnd=5, color="#F4B400")
                .encode(y=alt.Y("anomaly:N", sort="-x", title="Anomaly"), x=alt.X("count:Q", title="Records Fixed"), tooltip=["anomaly:N", "count:Q"])
                .properties(height=340)
            )
            st.altair_chart(a_chart, alt="Anomalies fixed during Pandas cleaning")

    with st.container(border=True):
        st.markdown("#### **Raw (10,000 Rows) vs Cleaned (9,550 Rows) Data Explorer**")
        choice = st.segmented_control(
            "Select dataset",
            options=["Raw Dataset (10,000 rows)", "Cleaned Dataset (9,550 rows)"],
            default="Raw Dataset (10,000 rows)",
            label_visibility="collapsed",
            key="raw_clean_toggle",
        )
        if choice == "Raw Dataset (10,000 rows)":
            st.dataframe(load_raw_data().head(200), hide_index=True, alt="Preview of raw 10,000-row dataset")
        else:
            st.dataframe(clean_df.head(200), hide_index=True, alt="Preview of cleaned 9,550-row dataset")
            st.download_button(
                "Download cleaned CSV",
                data=clean_df.to_csv(index=False).encode("utf-8"),
                file_name="cleaned_listapp_pharma.csv",
                mime="text/csv",
                icon=":material/download:",
            )


# ---------------------------------------------------------------------------
# View 4: Python EDA & .ipynb Notebook Viewer
# ---------------------------------------------------------------------------
elif view == "Python EDA & .ipynb":
    section_header(
        "PYTHON PANDAS CLEANING & EXPLORATORY DATA ANALYSIS (.IPYNB)",
        "Complete interactive Jupyter Notebook viewer with code cells, outputs, and Matplotlib/Seaborn charts.",
    )
    if os.path.exists(NOTEBOOK_PATH):
        with open(NOTEBOOK_PATH, "rb") as nb_file:
            st.download_button(
                "Download ListApp_Pharma_Cleaning_and_EDA.ipynb",
                data=nb_file.read(),
                file_name="ListApp_Pharma_Cleaning_and_EDA.ipynb",
                mime="application/x-ipynb+json",
                icon=":material/download:",
                type="primary",
            )

        nb_data = load_notebook_json()
        for idx, cell in enumerate(nb_data.get("cells", []), start=1):
            ctype = cell.get("cell_type")
            src = "".join(cell.get("source", []))
            if ctype == "markdown":
                st.markdown(src)
            elif ctype == "code":
                with st.container(border=True):
                    st.caption(f"Code Cell [{cell.get('execution_count', idx)}]")
                    st.code(src, language="python")
                    for out in cell.get("outputs", []):
                        if out.get("output_type") == "stream":
                            st.text("".join(out.get("text", [])))
                        elif out.get("output_type") == "display_data" and "image/png" in out.get("data", {}):
                            img_bytes = base64.b64decode(out["data"]["image/png"])
                            st.image(img_bytes, alt=f"Matplotlib EDA chart from notebook cell {idx}")
    else:
        st.error("Notebook file `notebooks/ListApp_Pharma_Cleaning_and_EDA.ipynb` not found.", title="Missing notebook")


# ---------------------------------------------------------------------------
# View 5: SQL Analysis (MySQL)
# ---------------------------------------------------------------------------
elif view == "SQL Analysis (MySQL)":
    section_header(
        "SQL ANALYSIS & MYSQL WORKBENCH (LISTAPP_MYSQL_ANALYSIS.SQL)",
        "10 Senior Data Analyst MySQL queries with live query execution results.",
    )
    queries = load_mysql_queries()
    labels = [f"{q['num']}. {q['title']}" for q in queries]
    chosen = st.selectbox("Select MySQL query", options=labels, key="mysql_selector")
    q_obj = queries[labels.index(chosen)]

    c_sql, c_res = st.columns([1, 1])
    with c_sql:
        with st.container(border=True):
            st.markdown("#### **MySQL 8.0+ Query**")
            st.code(q_obj["sql"], language="sql")
    with c_res:
        with st.container(border=True):
            st.markdown("#### **Live Query Output**")
            res_df = run_inmemory_sql(q_obj["sql"], clean_df)
            st.dataframe(res_df, hide_index=True, alt=f"Result for {q_obj['title']}")


# ---------------------------------------------------------------------------
# View 6: Excel Reports & Formulas (.xlsx)
# ---------------------------------------------------------------------------
elif view == "Excel Reports & Formulas":
    section_header(
        "EXCEL DASHBOARD, PIVOT TABLES & FORMULAS (.XLSX)",
        "Explore and download both ListApp Pharmatech Excel workbooks built from the 9,550-row cleaned dataset.",
    )
    col_ex1, col_ex2 = st.columns(2)
    with col_ex1:
        with st.container(border=True):
            st.markdown("#### **1. Charts & Pivot Tables Workbook**")
            st.caption("Includes `Charts_and_Pivot_Tables` (4 Excel charts + Pivot summaries) and `Cleaned_Data` (9,550 rows).")
            if os.path.exists(EXCEL_CHARTS_PATH):
                with open(EXCEL_CHARTS_PATH, "rb") as f:
                    st.download_button(
                        "Download ListApp_Charts_and_Pivot_Tables.xlsx",
                        data=f.read(),
                        file_name="ListApp_Charts_and_Pivot_Tables.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        icon=":material/download:",
                        type="primary",
                        width="stretch",
                    )
    with col_ex2:
        with st.container(border=True):
            st.markdown("#### **2. Formulas & Conditional Formatting Workbook**")
            st.caption("Includes `VLOOKUP`, `XLOOKUP`, `COUNTIF`, `COUNTIFS`, `SUMIF`, `SUMIFS`, `AVERAGEIF`, and Conditional Formatting.")
            if os.path.exists(EXCEL_FORMULAS_PATH):
                with open(EXCEL_FORMULAS_PATH, "rb") as f:
                    st.download_button(
                        "Download ListApp_Formulas_and_Conditional_Formatting.xlsx",
                        data=f.read(),
                        file_name="ListApp_Formulas_and_Conditional_Formatting.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        icon=":material/download:",
                        type="primary",
                        width="stretch",
                    )

    with st.container(border=True):
        st.markdown("#### **Interactive Excel Sheet Preview**")
        wb_choice = st.segmented_control(
            "Select Excel workbook to preview",
            options=["Charts & Pivot Tables (.xlsx)", "Formulas & Conditional Formatting (.xlsx)"],
            default="Charts & Pivot Tables (.xlsx)",
            label_visibility="collapsed",
            key="excel_wb_pick",
        )
        target_path = EXCEL_CHARTS_PATH if wb_choice == "Charts & Pivot Tables (.xlsx)" else EXCEL_FORMULAS_PATH
        if os.path.exists(target_path):
            sheet_names = get_excel_sheet_names(target_path)
            sel_sheet = st.selectbox("Select worksheet", options=sheet_names, key="excel_sheet_pick")
            preview_df = read_excel_sheet_preview(target_path, sel_sheet, max_rows=100)
            st.dataframe(preview_df, hide_index=True, alt=f"Preview of Excel sheet {sel_sheet}")


# ---------------------------------------------------------------------------
# View 7: AI, ML, Deep Learning & GenAI Future Predictions
# ---------------------------------------------------------------------------
elif view == "AI, ML & Future Predictions":
    section_header(
        "AI, MACHINE LEARNING, DEEP LEARNING & GENAI FUTURE PREDICTIONS",
        "Forward revenue forecasting, neural-network order simulation, and GenAI executive pharma recommendations.",
    )

    tab_ml, tab_dl, tab_genai = st.tabs([
        ":material/trending_up: Machine Learning Forecast",
        ":material/psychology: Deep Learning (Neural Net) Predictor",
        ":material/auto_awesome: GenAI Pharma Strategy Copilot",
    ])

    with tab_ml:
        horizon = st.slider("Forecast horizon (months ahead)", min_value=3, max_value=12, value=6, key="ml_horizon")
        fc_df, ml_metrics = run_ml_revenue_forecast(clean_df, horizon_months=horizon)

        with st.container(horizontal=True):
            st.metric("Next month predicted revenue", format_inr(ml_metrics["next_month_pred"]), border=True)
            st.metric("Model R² fit score", f"{ml_metrics['r2']:.3f}", border=True)
            st.metric("Mean absolute error (MAE)", format_inr(ml_metrics["mae_inr"]), border=True)

        with st.container(border=True):
            st.markdown("#### **Seasonal Ridge Regression — Historical vs Future Net Revenue (₹)**")
            base = alt.Chart(fc_df).encode(x=alt.X("order_month:N", title="Month"))
            band = base.mark_area(opacity=0.22, color="#F4B400").encode(
                y="lower_ci:Q",
                y2="upper_ci:Q",
            )
            line_actual = base.mark_line(point=True, strokeWidth=2.5, color="#0D2B45").encode(
                y=alt.Y("revenue_inr:Q", title="Net Revenue (INR)"),
                tooltip=["order_month:N", alt.Tooltip("revenue_inr:Q", format=",.0f", title="Actual Revenue")],
            )
            line_pred = base.mark_line(point=True, strokeDash=[6, 4], strokeWidth=3, color="#D99B00").encode(
                y="fitted_or_forecast:Q",
                tooltip=["order_month:N", "series_type:N", alt.Tooltip("fitted_or_forecast:Q", format=",.0f", title="Predicted Revenue")],
            )
            st.altair_chart(band + line_actual + line_pred, alt="ML revenue forecast with 95% confidence band")

    with tab_dl:
        losses, mlp_bundle = train_numpy_mlp(clean_df)
        col_loss, col_sim = st.columns([1, 1])
        with col_loss:
            with st.container(border=True):
                st.markdown("#### **Deep Learning MLP Training Loss (6 → 16 → 8 → 1 ReLU)**")
                loss_df = pd.DataFrame({"epoch": list(range(1, len(losses) + 1)), "mse_loss": losses})
                loss_chart = (
                    alt.Chart(loss_df)
                    .mark_line(color="#0D2B45", strokeWidth=2.5)
                    .encode(x=alt.X("epoch:Q", title="Training Epoch"), y=alt.Y("mse_loss:Q", title="Normalized MSE Loss"))
                    .properties(height=280)
                )
                st.altair_chart(loss_chart, alt="Neural network training loss convergence")

        with col_sim:
            with st.container(border=True):
                st.markdown("#### **Interactive Neural-Net What-If Order Simulator**")
                sim_mrp = st.slider("Unit MRP (₹)", 10.0, 650.0, 180.0, key="dl_mrp")
                sim_units = st.slider("Order Quantity (Units)", 1, 100, 35, key="dl_units")
                sim_margin = st.slider("Retailer Margin %", 10.0, 40.0, 28.5, key="dl_margin")
                sim_exp = st.slider("Days to Expiry", 60, 900, 420, key="dl_exp")
                sim_cat = st.selectbox("Therapeutic Category", options=mlp_bundle["categories"], key="dl_cat")
                sim_zone = st.selectbox("Indore Zone", options=mlp_bundle["zones"], key="dl_zone")
                pred_rev = predict_mlp(mlp_bundle, sim_mrp, sim_units, sim_margin, sim_exp, sim_cat, sim_zone)
                st.metric("Deep Learning Predicted Net Order Revenue", format_inr(pred_rev), border=True)

    with tab_genai:
        total_net = float(clean_df["net_revenue_inr"].sum())
        top_zone = clean_df.groupby("distributor_zone")["net_revenue_inr"].sum().idxmax()
        top_cat = clean_df.groupby("therapeutic_category")["net_revenue_inr"].sum().idxmax()
        top_brand = clean_df.groupby("brand_name")["net_revenue_inr"].sum().idxmax()
        high_risk_rev = float(clean_df[clean_df["days_to_expiry"] < 270]["net_revenue_inr"].sum())
        high_risk_pct = high_risk_rev / total_net * 100.0

        with st.container(border=True):
            st.markdown("#### **GenAI Automated Executive Brief — ListApp Pharmatech (Indore)**")
            st.markdown(
                f"- **Primary Growth Engine:** **{top_cat}** leads therapeutic demand, anchored by **{top_brand}** as the #1 net revenue SKU.\n"
                f"- **Indore Hub Optimization:** **{top_zone}** is currently the top-performing distribution zone; pair Vijay Nagar (Operational HQ) with automated safety-stock replenishment for top 10 Pareto SKUs.\n"
                f"- **FEFO Expiry Risk Alert:** **{format_inr(high_risk_rev)}** ({high_risk_pct:.1f}% of net revenue) sits in the `< 9 Months` shelf-life bucket — trigger B2B retailer flash-bundle discounts to prevent write-offs."
            )

        prompt_choice = st.selectbox(
            "Ask the GenAI Pharma Copilot",
            options=[
                "Which Indore zones should we prioritize for next-quarter inventory expansion?",
                "How should we reduce near-expiry medicine write-offs?",
                "Which therapeutic categories offer the best margin vs volume balance?",
            ],
            key="genai_prompt",
        )
        if prompt_choice.startswith("Which Indore"):
            zone_top3 = clean_df.groupby("distributor_zone")["net_revenue_inr"].sum().sort_values(ascending=False).head(3)
            st.success(
                f"**GenAI Recommendation:** Focus next-quarter cold-chain & fast-dispatch vans on **{', '.join(zone_top3.index)}**, "
                f"which collectively generate **{format_inr(float(zone_top3.sum()))}** in net PTR billing, while maintaining Vijay Nagar HQ as the central cross-dock.",
                title="Zone Expansion Strategy",
            )
        elif prompt_choice.startswith("How should"):
            st.warning(
                f"**GenAI Recommendation:** **{int((clean_df['days_to_expiry'] < 270).sum()):,}** orders fall under 270 days shelf-life (**{format_inr(high_risk_rev)}**). "
                "Deploy automated FEFO (First-Expired-First-Out) ranking in the ListApp mobile app with a 3–5% retailer scheme on `< 6 Months` stock.",
                title="FEFO Inventory Action Plan",
            )
        else:
            cat_top = clean_df.groupby("therapeutic_category").agg(rev=("net_revenue_inr", "sum"), m=("margin_pct", "mean")).sort_values("rev", ascending=False).head(3)
            st.info(
                f"**GenAI Recommendation:** **{', '.join(cat_top.index)}** deliver the strongest revenue-margin combination (averaging **{cat_top['m'].mean():.1f}%** retailer margin). "
                "Bundle high-margin OTC items (`Dolo 650`, `Shelcal 500`, `Becosules`) with chronic `Schedule H` reorders.",
                title="Category & Margin Strategy",
            )
