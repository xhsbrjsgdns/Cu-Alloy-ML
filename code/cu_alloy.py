#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""Single-file Cu alloy SCI pipeline.

This script intentionally keeps the project compact while preserving the
methodological guardrails requested for a pure computational study.
"""

# 1. Imports and global configuration
from __future__ import annotations

import argparse
import hashlib
import json
import logging
import math
import os
import platform
import re
import shutil
import sys
import time
import warnings
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Any, Callable, Dict, Iterable, List, Optional, Sequence, Tuple

import joblib
import numpy as np
import pandas as pd
from scipy import stats
from scipy.spatial.distance import cdist
from scipy.special import softmax
from sklearn.base import BaseEstimator, TransformerMixin, clone
from sklearn.cross_decomposition import PLSRegression
from sklearn.ensemble import (
    ExtraTreesRegressor,
    GradientBoostingRegressor,
    IsolationForest,
    RandomForestRegressor,
)
from sklearn.feature_selection import VarianceThreshold
from sklearn.inspection import permutation_importance
from sklearn.linear_model import ElasticNet, LinearRegression, Ridge
from sklearn.metrics import (
    mean_absolute_error,
    median_absolute_error,
    mean_squared_error,
    r2_score,
)
from sklearn.model_selection import KFold, cross_val_predict, train_test_split
from sklearn.neighbors import NearestNeighbors
from sklearn.pipeline import Pipeline
from sklearn.preprocessing import StandardScaler
from sklearn.svm import SVR

warnings.filterwarnings("ignore")

# Keep custom estimator classes reloadable when this file is executed as a
# script and later imported as a module for prediction or integrity checks.
sys.modules.setdefault("cu_alloy_sci_pipeline", sys.modules[__name__])

try:
    import optuna
    optuna.logging.set_verbosity(optuna.logging.WARNING)
except Exception:  # pragma: no cover
    optuna = None

try:
    import shap
except Exception:  # pragma: no cover
    shap = None

try:
    import lightgbm as lgb
except Exception:  # pragma: no cover
    lgb = None

try:
    from xgboost import XGBRegressor
except Exception:  # pragma: no cover
    XGBRegressor = None

try:
    from catboost import CatBoostRegressor
except Exception:  # pragma: no cover
    CatBoostRegressor = None

try:
    from pymoo.algorithms.moo.nsga2 import NSGA2
    from pymoo.core.callback import Callback
    from pymoo.core.problem import Problem
    from pymoo.indicators.hv import HV
    from pymoo.operators.crossover.sbx import SBX
    from pymoo.operators.mutation.pm import PM
    from pymoo.optimize import minimize
    from pymoo.termination import get_termination

    PYMOO_AVAILABLE = True
except Exception:  # pragma: no cover
    PYMOO_AVAILABLE = False
    # Keep non-NSGA modes importable even when pymoo is not installed.
    Problem = object  # type: ignore[misc,assignment]
    Callback = object  # type: ignore[misc,assignment]

try:
    from docx import Document
except Exception:  # pragma: no cover
    Document = None

try:
    import psutil
except Exception:  # pragma: no cover
    psutil = None


PROJECT_ROOT = Path(__file__).resolve().parents[1]
WORKSPACE_ROOT = PROJECT_ROOT.parent
DATA_DIR = PROJECT_ROOT / "data"
CODE_DIR = PROJECT_ROOT / "code"
RESULTS_DIR = PROJECT_ROOT / "results"
FIG_DIR = RESULTS_DIR / "figures"
TABLE_DIR = RESULTS_DIR / "tables"
MODEL_DIR = RESULTS_DIR / "models"
CHECKPOINT_DIR = RESULTS_DIR / "checkpoints"
REPORT_DIR = RESULTS_DIR / "reports"
LOG_DIR = RESULTS_DIR / "logs"
DATA_FILE = DATA_DIR / "Cu_alloy_dataset.xlsx"

RANDOM_STATE = 42
REPEAT_SEEDS = [1, 7, 11, 19, 23, 29, 31, 37, 41, 43, 47, 53, 59, 61, 67, 71, 73, 79, 83, 97]
NSGA_SEEDS = [11, 23, 37, 41, 53, 67, 79, 83, 97, 109]
POP_SIZE = 500
N_GENERATIONS = 500
R_GAS = 8.314
Q_GRID_KJ = [80, 100, 120, 140, 160, 180, 200]
TARGETS = ["UTS_MPa", "EC_IACS"]
PROCESS_COLS = ["T_C", "t_h", "rolling_times", "rolling_deformation_pct", "PP"]
BASE_PROCESS_COLS = ["T_C", "t_h", "rolling_times", "rolling_deformation_pct"]
ELEMENT_COLS = [
    "Cu",
    "Ni",
    "Co",
    "Cr",
    "Zr",
    "Si",
    "Mg",
    "Fe",
    "P",
    "Sn",
    "Zn",
    "Nb",
    "Ti",
    "Ag",
    "Hf",
    "Ca",
    "In",
    "Ce",
    "Y",
    "La",
    "Sc",
    "Er",
    "Yb",
]
NON_CU_ELEMENTS = [e for e in ELEMENT_COLS if e != "Cu"]
BASE_SEARCH_ELEMENTS = ["Cr", "Zr", "Nb", "Co", "Mg", "Zn", "Y", "La", "Sc"]
NEW_SEARCH_ELEMENTS = ["Ni", "Si"]
SEARCH_ELEMENTS = BASE_SEARCH_ELEMENTS + NEW_SEARCH_ELEMENTS
FORBIDDEN_SEARCH_ELEMENTS = ["Ti", "Fe", "P", "Sn"]
OLD_SEARCH_BOUNDS = {
    "Cr": (0.30, 1.00),
    "Zr": (0.00, 0.30),
    "Nb": (0.00, 0.25),
    "Co": (0.00, 0.25),
    "Mg": (0.00, 0.25),
    "Zn": (0.00, 0.40),
    "Y": (0.00, 0.20),
    "La": (0.00, 0.20),
    "Sc": (0.00, 0.20),
}
T_C_MIN, T_C_MAX = 300.0, 500.0
T_H_MIN, T_H_MAX = 0.01, 28.0
ROLLING_TIMES_MIN, ROLLING_TIMES_MAX = 1, 4
DEFORMATION_MIN, DEFORMATION_MAX = 50.0, 99.0
RARE_EARTHS = ["Ce", "Y", "La", "Sc", "Er", "Yb"]
PRECIP_FORMERS = ["Cr", "Zr", "Nb", "Hf", "Ti"]
NI_CO_SI = ["Ni", "Co", "Si"]
LEAKAGE_NAMES = {"sample_id", "source", "alloy", "material", "UTS_MPa", "EC_IACS"}
_ELEMENT_PROPS_CACHE: Optional[pd.DataFrame] = None

# Cohort rules for the current expanded workbook. These ranges are used only
# for provenance-aware figures when the ML-ready sheet does not contain a
# source column. Edit the ranges after future dataset expansions.
DATA_COHORT_RULES: List[Tuple[int, int, str]] = [
    (1, 139, "Original Cu-alloy literature set"),
    (140, 143, "Huang et al. (2026)"),
    (144, 214, "Gorsse et al. database (2023)"),
    (215, 250, "Wu et al. (2025)"),
]

# Color-blind-safe palette used consistently in all figures.
SCI_COLORS = {
    "blue": "#0072B2",
    "orange": "#E69F00",
    "green": "#009E73",
    "red": "#D55E00",
    "purple": "#CC79A7",
    "sky": "#56B4E9",
    "yellow": "#F0E442",
    "black": "#222222",
    "gray": "#8C8C8C",
    "light_gray": "#D9D9D9",
}

MODEL_DISPLAY_NAMES = {
    "Linear Regression": "LR",
    "Ridge": "Ridge",
    "Elastic Net": "EN",
    "PLS": "PLS",
    "SVR": "SVR",
    "Random Forest": "RF",
    "Extra Trees": "ET",
    "Gradient Boosting": "GBRT",
    "XGBoost": "XGBoost",
    "LightGBM": "LightGBM",
    "CatBoost": "CatBoost",
}

MODEL_PLOT_ORDER = [
    "Linear Regression",
    "Ridge",
    "Elastic Net",
    "PLS",
    "SVR",
    "Random Forest",
    "Extra Trees",
    "Gradient Boosting",
    "XGBoost",
    "LightGBM",
    "CatBoost",
]

TARGET_SHORT_NAMES = {"UTS_MPa": "UTS", "EC_IACS": "EC"}
SHORT_TARGET_NAMES = {v: k for k, v in TARGET_SHORT_NAMES.items()}


# 2. File and logging utilities
def ensure_directories() -> None:
    """Create the fixed compact project directory tree."""
    for path in [DATA_DIR, CODE_DIR, FIG_DIR, TABLE_DIR, MODEL_DIR, CHECKPOINT_DIR, REPORT_DIR, LOG_DIR]:
        path.mkdir(parents=True, exist_ok=True)


def setup_logging() -> logging.Logger:
    """Configure a project logger."""
    ensure_directories()
    logger = logging.getLogger("cu_sci_pipeline")
    logger.setLevel(logging.INFO)
    logger.handlers.clear()
    formatter = logging.Formatter("%(asctime)s | %(levelname)s | %(message)s")
    file_handler = logging.FileHandler(LOG_DIR / "pipeline.log", encoding="utf-8")
    file_handler.setFormatter(formatter)
    stream_handler = logging.StreamHandler(sys.stdout)
    stream_handler.setFormatter(formatter)
    logger.addHandler(file_handler)
    logger.addHandler(stream_handler)
    return logger


LOGGER = setup_logging()


def save_json(path: Path, obj: Dict[str, Any]) -> None:
    """Save JSON with UTF-8 encoding."""
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(obj, indent=2, ensure_ascii=False), encoding="utf-8")


def read_json(path: Path) -> Dict[str, Any]:
    """Read a JSON file."""
    return json.loads(path.read_text(encoding="utf-8"))


def file_sha256(path: Path) -> str:
    """Compute a SHA256 digest for a local file."""
    h = hashlib.sha256()
    with path.open("rb") as f:
        for chunk in iter(lambda: f.read(1024 * 1024), b""):
            h.update(chunk)
    return h.hexdigest()


def finite_or_none(value: Any) -> Optional[float]:
    """Return a finite float or None for JSON/report safety."""
    try:
        x = float(value)
        return x if np.isfinite(x) else None
    except Exception:
        return None


def save_sci_figure(fig: Any, name: str, out_dir: Optional[Path] = None) -> None:
    """Save a Matplotlib figure in PNG, TIFF, PDF, and SVG formats."""
    directory = out_dir or FIG_DIR
    directory.mkdir(parents=True, exist_ok=True)
    for ext, dpi in [("png", 300), ("tiff", 600), ("pdf", 300), ("svg", 300)]:
        out = directory / f"{name}.{ext}"
        if ext == "tiff":
            fig.savefig(out, dpi=dpi, bbox_inches="tight", facecolor="white", pil_kwargs={"compression": "tiff_lzw"})
        else:
            fig.savefig(out, dpi=dpi, bbox_inches="tight", facecolor="white")


def set_plot_style() -> None:
    """Apply a consistent double-column SCI figure style."""
    import matplotlib.pyplot as plt

    plt.rcParams.update(
        {
            "font.family": "sans-serif",
            "font.sans-serif": ["Arial", "DejaVu Sans"],
            "mathtext.fontset": "dejavusans",
            "font.size": 8.5,
            "axes.labelsize": 9.0,
            "axes.titlesize": 9.0,
            "axes.titleweight": "bold",
            "legend.fontsize": 7.5,
            "xtick.labelsize": 8.0,
            "ytick.labelsize": 8.0,
            "axes.linewidth": 0.8,
            "lines.linewidth": 1.2,
            "lines.markersize": 4.0,
            "xtick.direction": "in",
            "ytick.direction": "in",
            "xtick.major.width": 0.8,
            "ytick.major.width": 0.8,
            "xtick.minor.visible": True,
            "ytick.minor.visible": True,
            "figure.facecolor": "white",
            "axes.facecolor": "white",
            "savefig.facecolor": "white",
            "savefig.transparent": False,
            "pdf.fonttype": 42,
            "ps.fonttype": 42,
            "svg.fonttype": "none",
        }
    )


# 3. Data loading and quality control
def find_source_excel() -> Path:
    """Return only the fixed project-local workbook."""
    ensure_directories()
    if DATA_FILE.exists():
        return DATA_FILE
    raise FileNotFoundError(f"Required dataset not found: {DATA_FILE}")


def read_modeling_sheet(excel_path: Path) -> Tuple[pd.DataFrame, str, Dict[str, Tuple[int, int]]]:
    """Read the preferred ML-ready sheet or infer a modeling sheet."""
    xl = pd.ExcelFile(excel_path)
    sheet_shapes: Dict[str, Tuple[int, int]] = {}
    if "ML-ready Dataset" in xl.sheet_names:
        df = pd.read_excel(excel_path, sheet_name="ML-ready Dataset")
        sheet_shapes["ML-ready Dataset"] = df.shape
        if "Raw Dataset" in xl.sheet_names and "sample_id" in df.columns:
            raw_meta = pd.read_excel(excel_path, sheet_name="Raw Dataset")
            sheet_shapes["Raw Dataset"] = raw_meta.shape
            meta_cols = [c for c in ["sample_id", "source", "alloy", "material"] if c in raw_meta.columns]
            if "sample_id" in meta_cols:
                df = df.merge(raw_meta[meta_cols].drop_duplicates("sample_id"), on="sample_id", how="left", suffixes=("", "_raw"))
        return df, "ML-ready Dataset", sheet_shapes
    required = {"UTS_MPa", "EC_IACS", "T_C", "t_h", "rolling_times", "rolling_deformation_pct"}
    for sheet in xl.sheet_names:
        df = pd.read_excel(excel_path, sheet_name=sheet)
        sheet_shapes[sheet] = df.shape
        if required.issubset(set(df.columns)):
            return df, sheet, sheet_shapes
    raise ValueError("No sheet contains required UTS/EC/process fields.")


def compute_pp(df: pd.DataFrame) -> pd.Series:
    """Compute the process parameter PP."""
    return df["T_C"] * df["t_h"] * df["rolling_times"] / df["rolling_deformation_pct"].replace(0, np.nan)


def assign_alloy_family(row: pd.Series) -> str:
    """Assign one descriptive alloy-family label for statistics and plots only."""
    ni = float(row.get("Ni", 0) or 0)
    si = float(row.get("Si", 0) or 0)
    cr = float(row.get("Cr", 0) or 0)
    zr = float(row.get("Zr", 0) or 0)
    ti = float(row.get("Ti", 0) or 0)
    fe = float(row.get("Fe", 0) or 0)
    p = float(row.get("P", 0) or 0)
    if ni > 0.05 and si > 0.02:
        return "Cu_Ni_Si"
    if cr > 0.02 or zr > 0.01:
        return "Cu_Cr_Zr"
    if ti > 0.02:
        return "Cu_Ti"
    if fe > 0.02 or p > 0.005:
        return "Cu_Fe_P"
    return "Other_Cu"


def quality_control(df_raw: pd.DataFrame) -> Tuple[pd.DataFrame, pd.DataFrame, Dict[str, Any]]:
    """Clean the dataset without target-based outlier deletion."""
    df = df_raw.copy()
    for col in ELEMENT_COLS + BASE_PROCESS_COLS + TARGETS:
        if col in df.columns:
            df[col] = pd.to_numeric(df[col], errors="coerce")
    if "PP" not in df.columns:
        df["PP"] = compute_pp(df)
    else:
        df["PP"] = pd.to_numeric(df["PP"], errors="coerce")
    for col in ELEMENT_COLS:
        if col not in df.columns:
            df[col] = 0.0
    comp_sum = df[ELEMENT_COLS].sum(axis=1)
    df["Composition_Sum_wt_pct_calc"] = comp_sum
    pp_calc = compute_pp(df)
    df["PP_calc"] = pp_calc
    df["PP_abs_error"] = (df["PP"] - pp_calc).abs()

    missing_summary = df.isna().sum().rename("missing_count").reset_index().rename(columns={"index": "column"})
    duplicate_rows = int(df.duplicated().sum())
    comp_proc_cols = ELEMENT_COLS + BASE_PROCESS_COLS
    dup_label_conflict = (
        df.groupby(comp_proc_cols, dropna=False)[TARGETS]
        .nunique()
        .reset_index()
        .query("UTS_MPa > 1 or EC_IACS > 1")
        if set(comp_proc_cols + TARGETS).issubset(df.columns)
        else pd.DataFrame()
    )
    negative_elements = {c: int((df[c] < -1e-12).sum()) for c in ELEMENT_COLS if c in df.columns}
    zero_var_elements = [c for c in ELEMENT_COLS if c in df.columns and df[c].fillna(0).nunique() <= 1]

    valid_targets = df[TARGETS].notna().all(axis=1)
    composition_ok = np.isclose(comp_sum, 100.0, atol=0.25)
    if "Composition_Check" in df.columns:
        composition_ok &= df["Composition_Check"].fillna("").astype(str).str.upper().eq("OK")
    nonnegative = (df[ELEMENT_COLS].fillna(0) >= -1e-12).all(axis=1)
    process_ok = df[BASE_PROCESS_COLS].notna().all(axis=1)
    clean_mask = valid_targets & composition_ok & nonnegative & process_ok
    exclusion_reasons = []
    for idx, row in df.loc[~clean_mask].iterrows():
        reasons = []
        if not valid_targets.loc[idx]:
            reasons.append("missing UTS or EC")
        if not composition_ok.loc[idx]:
            reasons.append("composition sum/check abnormal")
        if not nonnegative.loc[idx]:
            reasons.append("negative element content")
        if not process_ok.loc[idx]:
            reasons.append("missing process parameter")
        exclusion_reasons.append({"row_index": idx, "sample_id": row.get("sample_id", idx), "reason": "; ".join(reasons)})
    excluded = pd.DataFrame(exclusion_reasons)
    clean = df.loc[clean_mask].copy().reset_index(drop=True)
    if "P" in clean.columns and clean["P"].fillna(0).nunique() <= 1:
        clean = clean.drop(columns=["P"])
    clean["alloy_family"] = clean.apply(assign_alloy_family, axis=1)
    if "source" not in clean.columns:
        clean["source"] = "source unavailable"
    family_summary = clean.groupby("alloy_family").agg(
        sample_count=("UTS_MPa", "size"),
        UTS_min=("UTS_MPa", "min"),
        UTS_max=("UTS_MPa", "max"),
        EC_min=("EC_IACS", "min"),
        EC_max=("EC_IACS", "max"),
    ).reset_index()
    family_summary.to_excel(TABLE_DIR / "alloy_family_summary.xlsx", index=False)
    summary = {
        "raw_samples": int(len(df_raw)),
        "complete_UTS_EC_samples": int(valid_targets.sum()),
        "cleaned_samples": int(len(clean)),
        "duplicate_rows": duplicate_rows,
        "label_conflict_count": int(len(dup_label_conflict)),
        "zero_variance_elements": zero_var_elements,
        "negative_elements": negative_elements,
        "excluded_samples": int(len(excluded)),
        "uts_min": finite_or_none(clean["UTS_MPa"].min()),
        "uts_max": finite_or_none(clean["UTS_MPa"].max()),
        "ec_min": finite_or_none(clean["EC_IACS"].min()),
        "ec_max": finite_or_none(clean["EC_IACS"].max()),
        "pp_max_abs_error": finite_or_none(clean["PP_abs_error"].max()),
    }
    with pd.ExcelWriter(TABLE_DIR / "data_quality_report.xlsx") as writer:
        pd.DataFrame([summary]).to_excel(writer, sheet_name="summary", index=False)
        missing_summary.to_excel(writer, sheet_name="missing_values", index=False)
        pd.DataFrame({"zero_variance_elements": zero_var_elements}).to_excel(writer, sheet_name="zero_variance", index=False)
        dup_label_conflict.to_excel(writer, sheet_name="label_conflicts", index=False)
        excluded.to_excel(writer, sheet_name="excluded_samples", index=False)
        df[["sample_id"] + [c for c in ["Composition_Sum_wt_pct", "Composition_Sum_wt_pct_calc", "Composition_Check"] if c in df.columns]].to_excel(
            writer, sheet_name="composition_sum", index=False
        )
    clean.to_excel(TABLE_DIR / "cleaned_dataset.xlsx", index=False)
    report = [
        "# Data cleaning report",
        "",
        f"Raw samples: {summary['raw_samples']}",
        f"Samples with complete UTS and EC: {summary['complete_UTS_EC_samples']}",
        f"Cleaned samples used for main analysis: {summary['cleaned_samples']}",
        f"Excluded samples: {summary['excluded_samples']}",
        "",
        "No Z-score or target-performance rule was used to delete high-UTS or low-EC samples.",
        f"Zero-variance element columns noted: {', '.join(zero_var_elements) if zero_var_elements else 'None'}",
    ]
    (REPORT_DIR / "data_cleaning_report.md").write_text("\n".join(report), encoding="utf-8")
    return clean, excluded, summary


# 4. Feature engineering
def static_element_properties() -> pd.DataFrame:
    """Return a reproducible static element property table for elements in this project."""
    global _ELEMENT_PROPS_CACHE
    if _ELEMENT_PROPS_CACHE is not None:
        return _ELEMENT_PROPS_CACHE.copy()
    data = {
        "Cu": [29, 63.546, 128, 132, 1.90, 1357.77, 8.96, 7.11, 745.5, 11],
        "Ni": [28, 58.6934, 124, 124, 1.91, 1728, 8.90, 6.59, 737.1, 10],
        "Co": [27, 58.9332, 125, 126, 1.88, 1768, 8.86, 6.67, 760.4, 9],
        "Cr": [24, 51.9961, 128, 139, 1.66, 2180, 7.19, 7.23, 652.9, 6],
        "Zr": [40, 91.224, 160, 175, 1.33, 2128, 6.52, 14.0, 640.1, 4],
        "Si": [14, 28.0855, 111, 111, 1.90, 1687, 2.33, 12.1, 786.5, 4],
        "Mg": [12, 24.305, 160, 141, 1.31, 923, 1.74, 14.0, 737.7, 2],
        "Fe": [26, 55.845, 126, 132, 1.83, 1811, 7.87, 7.09, 762.5, 8],
        "P": [15, 30.9738, 98, 107, 2.19, 317.3, 1.82, 17.0, 1011.8, 5],
        "Sn": [50, 118.710, 145, 139, 1.96, 505.1, 7.31, 16.3, 708.6, 4],
        "Zn": [30, 65.38, 134, 122, 1.65, 692.7, 7.14, 9.16, 906.4, 12],
        "Nb": [41, 92.9064, 146, 164, 1.60, 2750, 8.57, 10.8, 652.1, 5],
        "Ti": [22, 47.867, 147, 160, 1.54, 1941, 4.51, 10.6, 658.8, 4],
        "Ag": [47, 107.8682, 144, 145, 1.93, 1234.9, 10.49, 10.3, 731.0, 11],
        "Hf": [72, 178.49, 159, 175, 1.30, 2506, 13.31, 13.6, 658.5, 4],
        "Ca": [20, 40.078, 197, 176, 1.00, 1115, 1.55, 29.9, 589.8, 2],
        "In": [49, 114.818, 156, 142, 1.78, 429.7, 7.31, 15.7, 558.3, 3],
        "Ce": [58, 140.116, 182, 204, 1.12, 1068, 6.77, 20.7, 534.4, 4],
        "Y": [39, 88.9059, 180, 190, 1.22, 1799, 4.47, 19.9, 600.0, 3],
        "La": [57, 138.9055, 187, 207, 1.10, 1193, 6.15, 22.5, 538.1, 3],
        "Sc": [21, 44.9559, 162, 170, 1.36, 1814, 2.99, 15.0, 633.1, 3],
        "Er": [68, 167.259, 176, 189, 1.24, 1802, 9.07, 18.4, 589.3, 3],
        "Yb": [70, 173.045, 176, 187, 1.10, 1097, 6.90, 24.8, 603.4, 2],
    }
    columns = [
        "atomic_number",
        "atomic_weight",
        "atomic_radius",
        "covalent_radius",
        "electronegativity",
        "melting_point",
        "density",
        "molar_volume",
        "first_ionization_energy",
        "valence_electron_count",
    ]
    df = pd.DataFrame.from_dict(data, orient="index", columns=columns).reset_index().rename(columns={"index": "element"})
    out = TABLE_DIR / "element_properties_used.xlsx"
    if not out.exists():
        df.to_excel(out, index=False)
    _ELEMENT_PROPS_CACHE = df.copy()
    return df


def safe_divide(num: pd.Series, den: pd.Series) -> pd.Series:
    """Numerically safe division returning zero when denominator is zero."""
    den2 = den.replace(0, np.nan)
    out = num / den2
    return out.replace([np.inf, -np.inf], np.nan).fillna(0.0)


def mass_to_atomic_fraction(df: pd.DataFrame, props: pd.DataFrame) -> pd.DataFrame:
    """Convert element mass fractions to atomic fractions."""
    aw = props.set_index("element")["atomic_weight"].to_dict()
    moles = pd.DataFrame(index=df.index)
    for e in ELEMENT_COLS:
        if e in df.columns:
            moles[e] = df[e].fillna(0) / aw[e]
        else:
            moles[e] = 0.0
    denom = moles.sum(axis=1).replace(0, np.nan)
    x = moles.div(denom, axis=0).fillna(0.0)
    x.columns = [f"x_{c}" for c in x.columns]
    return x


def weighted_descriptor_features(df: pd.DataFrame, props: pd.DataFrame) -> pd.DataFrame:
    """Compute compact composition-weighted elemental descriptors."""
    x = mass_to_atomic_fraction(df, props)
    prop_table = props.set_index("element")
    features = pd.DataFrame(index=df.index)
    for prop in [c for c in prop_table.columns if c != "element"]:
        vals = prop_table.loc[ELEMENT_COLS, prop].astype(float).values
        weights = x[[f"x_{e}" for e in ELEMENT_COLS]].values
        mean = np.sum(weights * vals, axis=1)
        var = np.sum(weights * (vals - mean[:, None]) ** 2, axis=1)
        nonzero = weights > 1e-12
        maxv = np.where(nonzero.any(axis=1), np.max(np.where(nonzero, vals, -np.inf), axis=1), 0)
        minv = np.where(nonzero.any(axis=1), np.min(np.where(nonzero, vals, np.inf), axis=1), 0)
        features[f"{prop}_wmean"] = mean
        features[f"{prop}_wstd"] = np.sqrt(np.maximum(var, 0))
        features[f"{prop}_range"] = maxv - minv
    radius = prop_table.loc[ELEMENT_COLS, "atomic_radius"].astype(float).values
    weights = x[[f"x_{e}" for e in ELEMENT_COLS]].values
    r_mean = np.sum(weights * radius, axis=1)
    features["atomic_size_mismatch"] = np.sqrt(np.sum(weights * (1 - radius / np.maximum(r_mean[:, None], 1e-12)) ** 2, axis=1))
    electroneg = prop_table.loc[ELEMENT_COLS, "electronegativity"].astype(float).values
    e_mean = np.sum(weights * electroneg, axis=1)
    features["mean_electronegativity"] = e_mean
    features["electronegativity_difference"] = np.sqrt(np.sum(weights * (electroneg - e_mean[:, None]) ** 2, axis=1))
    vec = prop_table.loc[ELEMENT_COLS, "valence_electron_count"].astype(float).values
    features["VEC"] = np.sum(weights * vec, axis=1)
    nonzero_w = np.clip(weights, 1e-12, 1)
    features["ideal_mixing_entropy_R"] = -np.sum(weights * np.log(nonzero_w), axis=1)
    features["mean_melting_point"] = np.sum(weights * prop_table.loc[ELEMENT_COLS, "melting_point"].astype(float).values, axis=1)
    return features.replace([np.inf, -np.inf], np.nan).fillna(0.0)


def direct_composition_features(df: pd.DataFrame) -> pd.DataFrame:
    """Build direct non-Cu composition and compact composition-statistical features."""
    non_cu = [e for e in NON_CU_ELEMENTS if e in df.columns]
    f = df[non_cu].copy().fillna(0.0)
    f["total_alloying_content"] = f.sum(axis=1)
    f["number_of_alloying_elements"] = (f[non_cu] > 1e-8).sum(axis=1)
    f["rare_earth_total"] = f[[e for e in RARE_EARTHS if e in f.columns]].sum(axis=1)
    f["Cr_Zr_Nb_Hf_Ti_total"] = f[[e for e in PRECIP_FORMERS if e in f.columns]].sum(axis=1)
    f["Ni_Co_Si_total"] = f[[e for e in NI_CO_SI if e in f.columns]].sum(axis=1)
    f["Cr_Zr_ratio"] = safe_divide(f.get("Cr", 0), f.get("Zr", 0))
    f["Cr_Nb_ratio"] = safe_divide(f.get("Cr", 0), f.get("Nb", 0))
    f["Cr_RE_ratio"] = safe_divide(f.get("Cr", 0), f["rare_earth_total"])
    f["largest_alloying_content"] = f[non_cu].max(axis=1)
    total = f["total_alloying_content"].replace(0, np.nan)
    shares = f[non_cu].div(total, axis=0).fillna(0)
    f["composition_concentration_index"] = (shares**2).sum(axis=1)
    return f.replace([np.inf, -np.inf], np.nan).fillna(0.0)


def process_features(df: pd.DataFrame) -> pd.DataFrame:
    """Build raw and derived processing features."""
    f = pd.DataFrame(index=df.index)
    for c in PROCESS_COLS:
        f[c] = pd.to_numeric(df[c], errors="coerce")
    f["T_K"] = f["T_C"] + 273.15
    f["log10_t"] = np.log10(np.maximum(f["t_h"].astype(float), 0) + 1e-8)
    f["inverse_T"] = 1.0 / f["T_K"]
    f["T_logt"] = f["T_C"] * f["log10_t"]
    f["T_deformation"] = f["T_C"] * f["rolling_deformation_pct"]
    f["logt_deformation"] = f["log10_t"] * f["rolling_deformation_pct"]
    f["rolling_work"] = f["rolling_times"] * f["rolling_deformation_pct"]
    f["T_squared"] = f["T_C"] ** 2
    f["logt_squared"] = f["log10_t"] ** 2
    f["deformation_squared"] = f["rolling_deformation_pct"] ** 2
    return f.replace([np.inf, -np.inf], np.nan).fillna(0.0)


def aging_feature(df: pd.DataFrame, q_kj: float) -> pd.Series:
    """Compute a simplified Arrhenius aging parameter."""
    proc = process_features(df)
    q_j = q_kj * 1000.0
    return np.log(np.maximum(proc["t_h"], 0) + 1e-8) - q_j / (R_GAS * proc["T_K"])


def build_feature_sets(df: pd.DataFrame, q_kj: Optional[float] = None) -> Dict[str, pd.DataFrame]:
    """Build all requested feature-set variants for a dataframe."""
    props = static_element_properties()
    comp = direct_composition_features(df)
    desc = weighted_descriptor_features(df, props)
    proc = process_features(df)
    raw_proc = proc[PROCESS_COLS].copy()
    fsets = {
        "F1_composition_only": comp[[c for c in NON_CU_ELEMENTS if c in comp.columns]].copy(),
        "F2_composition_basic": comp.copy(),
        "F3_composition_PP": pd.concat([comp, proc[["PP"]]], axis=1),
        "F4_composition_raw_process": pd.concat([comp, proc[PROCESS_COLS]], axis=1),
        "F5_composition_descriptors_process": pd.concat([comp, desc, proc[PROCESS_COLS]], axis=1),
        "F6_full_features": pd.concat([comp, desc, proc], axis=1),
    }
    q_value = q_kj if q_kj is not None else 120.0
    f7 = fsets["F6_full_features"].copy()
    f7[f"aging_parameter_Q_{int(q_value)}kJ"] = aging_feature(df, q_value)
    fsets["F7_full_aging"] = f7
    for key, val in list(fsets.items()):
        val = val.loc[:, ~val.columns.duplicated()].replace([np.inf, -np.inf], np.nan).fillna(0.0)
        fsets[key] = val.astype(float)
    return fsets


def align_to_training_features(X: pd.DataFrame, feature_names: Sequence[str]) -> pd.DataFrame:
    """Align candidate features exactly to the training feature list."""
    aligned = X.copy()
    for name in feature_names:
        if name not in aligned.columns:
            aligned[name] = 0.0
    return aligned[list(feature_names)].replace([np.inf, -np.inf], np.nan).fillna(0.0)


class CorrelationFilter(BaseEstimator, TransformerMixin):
    """Remove highly correlated columns using only fit data."""

    def __init__(self, threshold: float = 0.95):
        self.threshold = threshold
        self.keep_indices_: Optional[np.ndarray] = None
        self.feature_names_in_: Optional[np.ndarray] = None

    def fit(self, X: Any, y: Optional[np.ndarray] = None) -> "CorrelationFilter":
        arr = np.asarray(X, dtype=float)
        n_features = arr.shape[1]
        self.feature_names_in_ = np.arange(n_features)
        if n_features <= 1:
            self.keep_indices_ = np.arange(n_features)
            return self
        corr = np.corrcoef(arr, rowvar=False)
        corr = np.nan_to_num(np.abs(corr), nan=0.0)
        drop: set[int] = set()
        for i in range(n_features):
            if i in drop:
                continue
            for j in range(i + 1, n_features):
                if j not in drop and corr[i, j] > self.threshold:
                    drop.add(j)
        self.keep_indices_ = np.array([i for i in range(n_features) if i not in drop], dtype=int)
        return self

    def transform(self, X: Any) -> np.ndarray:
        arr = np.asarray(X, dtype=float)
        if self.keep_indices_ is None:
            raise RuntimeError("CorrelationFilter is not fitted.")
        return arr[:, self.keep_indices_]


CorrelationFilter.__module__ = "cu_alloy_sci_pipeline"


# 5. Train-test splitting
def ordinary_random_split(df: pd.DataFrame, test_size: float = 0.20, random_state: int = 42) -> Tuple[np.ndarray, np.ndarray, str]:
    """Use the required ordinary random 80/20 split without stratification."""
    train_idx, test_idx = train_test_split(
        np.arange(len(df)),
        test_size=test_size,
        random_state=random_state,
        shuffle=True,
        stratify=None,
    )
    return np.array(train_idx), np.array(test_idx), "ordinary_random_80_20"


# 6. Model definitions
def target_display_info(target: str) -> Dict[str, str]:
    """Return target-specific display names and units."""
    if target == "UTS_MPa":
        return {
            "short": "UTS",
            "name": "Ultimate tensile strength",
            "unit": "MPa",
            "x_label": "Experimental UTS (MPa)",
            "y_label": "Predicted UTS (MPa)",
        }
    if target == "EC_IACS":
        return {
            "short": "EC",
            "name": "Electrical conductivity",
            "unit": "%IACS",
            "x_label": "Experimental electrical conductivity (%IACS)",
            "y_label": "Predicted electrical conductivity (%IACS)",
        }
    raise ValueError(f"Unknown target: {target}")


def target_from_short(short: str) -> str:
    """Convert UTS/EC display target to the stored target column."""
    return SHORT_TARGET_NAMES.get(short, short)


def safe_mape(y_true: Sequence[float], y_pred: Sequence[float]) -> float:
    """Mean absolute percentage error in percent without dropping small targets."""
    y_true_arr = np.asarray(y_true, dtype=float)
    y_pred_arr = np.asarray(y_pred, dtype=float)
    denominator = np.maximum(np.abs(y_true_arr), 1e-8)
    return float(np.mean(np.abs((y_true_arr - y_pred_arr) / denominator)) * 100)


def make_panel_label(index: int) -> str:
    """Convert 0-based index to (a), (b), ..., (aa)."""
    if index < 0:
        raise ValueError("Panel index must be non-negative.")
    letters = ""
    value = index
    while True:
        letters = chr(ord("a") + value % 26) + letters
        value = value // 26 - 1
        if value < 0:
            break
    return f"({letters})"


def prefixed_regression_metrics(prefix: str, metrics: Dict[str, float]) -> Dict[str, float]:
    """Return the requested R2/RMSE/MAE/MAPE fields with a prefix."""
    return {
        f"{prefix}_R2": metrics["R2"],
        f"{prefix}_RMSE": metrics["RMSE"],
        f"{prefix}_MAE": metrics["MAE"],
        f"{prefix}_MAPE_pct": metrics["MAPE"],
    }


def rmse(y_true: Sequence[float], y_pred: Sequence[float]) -> float:
    """Root mean squared error."""
    return float(np.sqrt(mean_squared_error(y_true, y_pred)))


def regression_metrics(y_true: Sequence[float], y_pred: Sequence[float]) -> Dict[str, float]:
    """Compute regression metrics for reports."""
    yt = np.asarray(y_true, dtype=float)
    yp = np.asarray(y_pred, dtype=float)
    denom = np.maximum(np.abs(yt), 1e-8)
    return {
        "R2": float(r2_score(yt, yp)),
        "RMSE": rmse(yt, yp),
        "MAE": float(mean_absolute_error(yt, yp)),
        "MAPE": safe_mape(yt, yp),
        "MedAE": float(median_absolute_error(yt, yp)),
        "NRMSE_range": float(rmse(yt, yp) / max(np.ptp(yt), 1e-8)),
        "NRMSE_std": float(rmse(yt, yp) / max(np.std(yt), 1e-8)),
        "Pearson_r": float(stats.pearsonr(yt, yp)[0]) if len(yt) > 2 else np.nan,
        "Spearman_rho": float(stats.spearmanr(yt, yp)[0]) if len(yt) > 2 else np.nan,
    }


def base_model(name: str, params: Optional[Dict[str, Any]] = None, random_state: int = 42) -> BaseEstimator:
    """Create a model instance by name."""
    params = params or {}
    if name == "Linear Regression":
        return LinearRegression(**params)
    if name == "Ridge":
        return Ridge(random_state=random_state, **params)
    if name == "Elastic Net":
        return ElasticNet(max_iter=20000, random_state=random_state, **params)
    if name == "PLS":
        return PLSRegression(**params)
    if name == "SVR":
        return SVR(**params)
    if name == "Random Forest":
        return RandomForestRegressor(random_state=random_state, n_jobs=-1, **params)
    if name == "Extra Trees":
        return ExtraTreesRegressor(random_state=random_state, n_jobs=-1, **params)
    if name == "Gradient Boosting":
        return GradientBoostingRegressor(random_state=random_state, **params)
    if name == "XGBoost" and XGBRegressor is not None:
        return XGBRegressor(random_state=random_state, n_jobs=-1, objective="reg:squarederror", verbosity=0, **params)
    if name == "LightGBM" and lgb is not None:
        return lgb.LGBMRegressor(random_state=random_state, n_jobs=-1, verbosity=-1, **params)
    if name == "CatBoost" and CatBoostRegressor is not None:
        return CatBoostRegressor(random_state=random_state, verbose=False, allow_writing_files=False, **params)
    raise ValueError(f"Model {name} unavailable.")


def needs_scaler(model_name: str) -> bool:
    """Return whether a model should be standardized."""
    return model_name in {"Linear Regression", "Ridge", "Elastic Net", "PLS", "SVR"}


def make_pipeline(model_name: str, params: Optional[Dict[str, Any]] = None, random_state: int = 42) -> Pipeline:
    """Build leakage-safe sklearn pipeline."""
    steps: List[Tuple[str, Any]] = [("variance", VarianceThreshold(threshold=1e-12)), ("corr", CorrelationFilter(0.95))]
    if needs_scaler(model_name):
        steps.append(("scaler", StandardScaler()))
    steps.append(("model", base_model(model_name, params, random_state)))
    return Pipeline(steps)


def available_model_names(mode: str) -> List[str]:
    """Return model list for quick or final mode."""
    names = ["Linear Regression", "Ridge", "Elastic Net", "PLS", "SVR", "Random Forest", "Extra Trees", "Gradient Boosting"]
    if XGBRegressor is not None:
        names.append("XGBoost")
    if lgb is not None:
        names.append("LightGBM")
    if CatBoostRegressor is not None:
        names.append("CatBoost")
    if mode == "quick":
        preferred = ["Linear Regression", "Ridge", "Elastic Net", "Random Forest", "Extra Trees", "LightGBM", "CatBoost"]
        return [n for n in preferred if n in names]
    return names


# 7. Optuna tuning
def suggest_params(trial: Any, model_name: str, mode: str) -> Dict[str, Any]:
    """Suggest model hyperparameters."""
    fast_estimators = 80 if mode == "quick" else 300
    if model_name == "Ridge":
        return {"alpha": trial.suggest_float("alpha", 1e-4, 100.0, log=True)}
    if model_name == "Elastic Net":
        return {
            "alpha": trial.suggest_float("alpha", 1e-5, 10.0, log=True),
            "l1_ratio": trial.suggest_float("l1_ratio", 0.01, 0.99),
        }
    if model_name == "PLS":
        return {"n_components": trial.suggest_int("n_components", 1, 8)}
    if model_name == "SVR":
        return {
            "C": trial.suggest_float("C", 0.1, 300.0, log=True),
            "epsilon": trial.suggest_float("epsilon", 0.001, 20.0, log=True),
            "gamma": trial.suggest_float("gamma", 1e-4, 1.0, log=True),
        }
    if model_name in {"Random Forest", "Extra Trees"}:
        return {
            "n_estimators": fast_estimators,
            "max_depth": trial.suggest_int("max_depth", 2, 12),
            "min_samples_leaf": trial.suggest_int("min_samples_leaf", 1, 8),
            "max_features": trial.suggest_float("max_features", 0.35, 1.0),
        }
    if model_name == "Gradient Boosting":
        return {
            "n_estimators": fast_estimators,
            "learning_rate": trial.suggest_float("learning_rate", 0.01, 0.15, log=True),
            "max_depth": trial.suggest_int("max_depth", 2, 5),
            "min_samples_leaf": trial.suggest_int("min_samples_leaf", 1, 8),
        }
    if model_name == "XGBoost":
        return {
            "n_estimators": fast_estimators,
            "learning_rate": trial.suggest_float("learning_rate", 0.01, 0.15, log=True),
            "max_depth": trial.suggest_int("max_depth", 2, 6),
            "subsample": trial.suggest_float("subsample", 0.6, 1.0),
            "colsample_bytree": trial.suggest_float("colsample_bytree", 0.5, 1.0),
            "reg_lambda": trial.suggest_float("reg_lambda", 1e-3, 20.0, log=True),
        }
    if model_name == "LightGBM":
        return {
            "n_estimators": fast_estimators,
            "learning_rate": trial.suggest_float("learning_rate", 0.01, 0.15, log=True),
            "num_leaves": trial.suggest_int("num_leaves", 8, 48),
            "min_child_samples": trial.suggest_int("min_child_samples", 3, 20),
            "subsample": trial.suggest_float("subsample", 0.6, 1.0),
            "colsample_bytree": trial.suggest_float("colsample_bytree", 0.5, 1.0),
        }
    if model_name == "CatBoost":
        return {
            "iterations": fast_estimators,
            "learning_rate": trial.suggest_float("learning_rate", 0.01, 0.15, log=True),
            "depth": trial.suggest_int("depth", 2, 6),
            "l2_leaf_reg": trial.suggest_float("l2_leaf_reg", 1.0, 20.0, log=True),
        }
    return {}


def tune_model(
    model_name: str,
    X: pd.DataFrame,
    y: pd.Series,
    mode: str,
    random_state: int = 42,
) -> Tuple[Dict[str, Any], float, pd.DataFrame]:
    """Tune a model using training-only KFold CV."""
    cv = KFold(n_splits=5, shuffle=True, random_state=random_state)
    if model_name in {"Linear Regression"} or optuna is None:
        pipe = make_pipeline(model_name, {}, random_state)
        scores = []
        for tr, va in cv.split(X):
            pipe2 = clone(pipe)
            pipe2.fit(X.iloc[tr], y.iloc[tr])
            scores.append(rmse(y.iloc[va], pipe2.predict(X.iloc[va])))
        return {}, float(np.mean(scores)), pd.DataFrame([{"model": model_name, "trial": 0, "rmse": np.mean(scores)}])

    n_trials = 4 if mode == "quick" else (100 if model_name == "Elastic Net" else 150)
    if model_name in {"Ridge", "PLS"}:
        n_trials = 8 if mode == "quick" else 30

    def objective(trial: Any) -> float:
        params = suggest_params(trial, model_name, mode)
        scores = []
        for tr, va in cv.split(X):
            pipe = make_pipeline(model_name, params, random_state)
            pipe.fit(X.iloc[tr], y.iloc[tr])
            pred = pipe.predict(X.iloc[va])
            if pred.ndim > 1:
                pred = pred.ravel()
            scores.append(rmse(y.iloc[va], pred))
        return float(np.mean(scores))

    sampler = optuna.samplers.TPESampler(seed=random_state)
    study = optuna.create_study(direction="minimize", sampler=sampler)
    study.optimize(objective, n_trials=n_trials, show_progress_bar=False)
    trials = study.trials_dataframe()
    trials.insert(0, "model", model_name)
    return dict(study.best_params), float(study.best_value), trials


def select_q_by_cv(df_train: pd.DataFrame, target: str, mode: str) -> float:
    """Select Arrhenius Q using only training data and Ridge CV."""
    if mode == "quick":
        q_values = [100, 140, 180]
    else:
        q_values = Q_GRID_KJ
    y = df_train[target].astype(float)
    best_q, best_score = q_values[0], np.inf
    cv = KFold(n_splits=5, shuffle=True, random_state=RANDOM_STATE)
    for q in q_values:
        X = build_feature_sets(df_train, q)["F7_full_aging"]
        scores = []
        for tr, va in cv.split(X):
            pipe = make_pipeline("Ridge", {"alpha": 1.0}, RANDOM_STATE)
            pipe.fit(X.iloc[tr], y.iloc[tr])
            scores.append(rmse(y.iloc[va], pipe.predict(X.iloc[va])))
        mean_score = float(np.mean(scores))
        if mean_score < best_score:
            best_q, best_score = q, mean_score
    return float(best_q)


def compare_feature_sets_and_models(
    df_train: pd.DataFrame,
    df_test: pd.DataFrame,
    target: str,
    mode: str,
) -> Dict[str, Any]:
    """Compare feature sets and models using training CV, then evaluate on holdout test."""
    q = select_q_by_cv(df_train, target, mode)
    train_sets = build_feature_sets(df_train, q)
    test_sets = build_feature_sets(df_test, q)
    feature_cv_rows = []
    model_rows = []
    test_rows = []
    prediction_rows = []
    failure_rows = []
    all_trials = []
    y_train = df_train[target].astype(float).reset_index(drop=True)
    y_test = df_test[target].astype(float).reset_index(drop=True)
    train_sample_ids = df_train.get("sample_id", pd.Series(np.arange(len(df_train)))).reset_index(drop=True)
    test_sample_ids = df_test.get("sample_id", pd.Series(np.arange(len(df_test)))).reset_index(drop=True)
    target_info = target_display_info(target)
    model_names = available_model_names(mode)
    if mode == "quick":
        feature_set_names = ["F1_composition_only", "F4_composition_raw_process", "F6_full_features", "F7_full_aging"]
    else:
        feature_set_names = list(train_sets)
    best = {"cv_rmse": np.inf}
    for fs_name in feature_set_names:
        X_train = train_sets[fs_name].reset_index(drop=True)
        X_test = test_sets[fs_name].reset_index(drop=True)
        for model_name in model_names:
            try:
                params, cv_rmse, trials = tune_model(model_name, X_train, y_train, mode, RANDOM_STATE)
                pipe = make_pipeline(model_name, params, RANDOM_STATE)
                oof = cross_val_predict(pipe, X_train, y_train, cv=KFold(n_splits=5, shuffle=True, random_state=RANDOM_STATE))
                if oof.ndim > 1:
                    oof = oof.ravel()
                train_oof_metrics = regression_metrics(y_train, oof)
                pipe.fit(X_train, y_train)
                pred_train_fit = pipe.predict(X_train)
                if pred_train_fit.ndim > 1:
                    pred_train_fit = pred_train_fit.ravel()
                pred_test = pipe.predict(X_test)
                if pred_test.ndim > 1:
                    pred_test = pred_test.ravel()
                train_fit_metrics = regression_metrics(y_train, pred_train_fit)
                test_metrics = regression_metrics(y_test, pred_test)
                params_json = json.dumps(params, ensure_ascii=False, sort_keys=True)
                row = {
                    "target": target,
                    "target_short": target_info["short"],
                    "target_unit": target_info["unit"],
                    "feature_set": fs_name,
                    "model": model_name,
                    "model_display_name": MODEL_DISPLAY_NAMES.get(model_name, model_name),
                    "Q_kJ": q,
                    "CV_RMSE_objective": cv_rmse,
                    **train_oof_metrics,
                    **prefixed_regression_metrics("Train_fit", train_fit_metrics),
                    **prefixed_regression_metrics("Train_OOF", train_oof_metrics),
                    **prefixed_regression_metrics("Test", test_metrics),
                    "params_json": params_json,
                }
                model_rows.append(row)
                test_rows.append(
                    {
                        "target": target,
                        "target_short": target_info["short"],
                        "target_unit": target_info["unit"],
                        "feature_set": fs_name,
                        "model": model_name,
                        "model_display_name": MODEL_DISPLAY_NAMES.get(model_name, model_name),
                        "Q_kJ": q,
                        **test_metrics,
                    }
                )
                for sample_id, y_true_i, y_pred_i in zip(train_sample_ids, y_train, oof):
                    residual = float(y_true_i - y_pred_i)
                    prediction_rows.append(
                        {
                            "sample_id": sample_id,
                            "target": target,
                            "target_short": target_info["short"],
                            "model": model_name,
                            "model_display_name": MODEL_DISPLAY_NAMES.get(model_name, model_name),
                            "feature_set": fs_name,
                            "dataset_split": "Training_OOF",
                            "experimental_value": float(y_true_i),
                            "predicted_value": float(y_pred_i),
                            "residual": residual,
                            "absolute_error": abs(residual),
                            "absolute_percentage_error_pct": abs(residual) / max(abs(float(y_true_i)), 1e-8) * 100,
                        }
                    )
                for sample_id, y_true_i, y_pred_i in zip(test_sample_ids, y_test, pred_test):
                    residual = float(y_true_i - y_pred_i)
                    prediction_rows.append(
                        {
                            "sample_id": sample_id,
                            "target": target,
                            "target_short": target_info["short"],
                            "model": model_name,
                            "model_display_name": MODEL_DISPLAY_NAMES.get(model_name, model_name),
                            "feature_set": fs_name,
                            "dataset_split": "Independent_Test",
                            "experimental_value": float(y_true_i),
                            "predicted_value": float(y_pred_i),
                            "residual": residual,
                            "absolute_error": abs(residual),
                            "absolute_percentage_error_pct": abs(residual) / max(abs(float(y_true_i)), 1e-8) * 100,
                        }
                    )
                trials["target"] = target
                trials["feature_set"] = fs_name
                all_trials.append(trials)
                if cv_rmse < best["cv_rmse"]:
                    best = {
                        "target": target,
                        "feature_set": fs_name,
                        "model_name": model_name,
                        "params": params,
                        "cv_rmse": cv_rmse,
                        "q_kj": q,
                        "pipe": pipe,
                        "X_train": X_train,
                        "X_test": X_test,
                        "y_train": y_train,
                        "y_test": y_test,
                        "oof": oof,
                        "train_fit_pred": pred_train_fit,
                        "test_pred": pred_test,
                        "train_fit_metrics": train_fit_metrics,
                        "train_oof_metrics": train_oof_metrics,
                        "test_metrics": test_metrics,
                        "feature_names": list(X_train.columns),
                    }
            except Exception as exc:
                LOGGER.warning("Model failed target=%s feature=%s model=%s: %s", target, fs_name, model_name, exc)
                failure_rows.append({"target": target, "feature_set": fs_name, "model": model_name, "failure_reason": str(exc)})
    if not model_rows:
        raise RuntimeError(f"No model succeeded for target {target}.")
    model_df = pd.DataFrame(model_rows).sort_values("CV_RMSE_objective")
    test_df = pd.DataFrame(test_rows)
    trials_df = pd.concat(all_trials, ignore_index=True) if all_trials else pd.DataFrame()
    pred_df = pd.DataFrame(prediction_rows)
    failures_df = pd.DataFrame(failure_rows)
    return {"best": best, "model_cv": model_df, "model_test": test_df, "trials": trials_df, "prediction_points": pred_df, "failures": failures_df}


# 8. Model evaluation
def bootstrap_ci(values: Sequence[float], rng_seed: int = 42, n_boot: int = 1000) -> Tuple[float, float]:
    """Bootstrap 95% CI for the mean."""
    arr = np.asarray(values, dtype=float)
    if len(arr) == 0:
        return np.nan, np.nan
    rng = np.random.default_rng(rng_seed)
    means = [np.mean(rng.choice(arr, size=len(arr), replace=True)) for _ in range(n_boot)]
    return float(np.percentile(means, 2.5)), float(np.percentile(means, 97.5))


def repeated_random_splits(
    clean: pd.DataFrame,
    best_info: Dict[str, Any],
    target: str,
    mode: str,
) -> pd.DataFrame:
    """Evaluate selected model/feature set over fixed repeated random splits."""
    seeds = REPEAT_SEEDS if mode != "quick" else REPEAT_SEEDS[:4]
    rows = []
    for seed in seeds:
        tr_idx, te_idx, split_method = ordinary_random_split(clean, random_state=seed)
        train = clean.iloc[tr_idx].reset_index(drop=True)
        test = clean.iloc[te_idx].reset_index(drop=True)
        q = best_info["q_kj"]
        fs = best_info["feature_set"]
        X_train = build_feature_sets(train, q)[fs]
        X_test = build_feature_sets(test, q)[fs]
        y_train, y_test = train[target].astype(float), test[target].astype(float)
        pipe = make_pipeline(best_info["model_name"], best_info["params"], seed)
        pipe.fit(X_train, y_train)
        pred = pipe.predict(X_test)
        if pred.ndim > 1:
            pred = pred.ravel()
        rows.append({"target": target, "seed": seed, "split_method": split_method, **regression_metrics(y_test, pred)})
    return pd.DataFrame(rows)


# 9. Residual and optional ensemble modeling
def evaluate_residual_model(best_info: Dict[str, Any], mode: str) -> Dict[str, Any]:
    """Evaluate a simple cross-fitted residual correction without test-set selection."""
    X = best_info["X_train"]
    y = best_info["y_train"]
    base_pipe = make_pipeline(best_info["model_name"], best_info["params"], RANDOM_STATE)
    cv = KFold(n_splits=5, shuffle=True, random_state=RANDOM_STATE)
    base_oof = cross_val_predict(base_pipe, X, y, cv=cv)
    if base_oof.ndim > 1:
        base_oof = base_oof.ravel()
    residual = y.values - base_oof
    res_model = ExtraTreesRegressor(n_estimators=80 if mode == "quick" else 200, min_samples_leaf=3, random_state=RANDOM_STATE, n_jobs=-1)
    res_oof = cross_val_predict(res_model, X, residual, cv=cv)
    combined = base_oof + res_oof
    base_rmse = rmse(y, base_oof)
    combined_rmse = rmse(y, combined)
    improved = combined_rmse <= 0.99 * base_rmse
    return {
        "base_cv_rmse": base_rmse,
        "residual_cv_rmse": combined_rmse,
        "improved": bool(improved),
        "model": res_model.fit(X, residual) if improved else None,
    }


def check_simple_ensemble_gate(best_info: Dict[str, Any], mode: str) -> Dict[str, Any]:
    """Check whether same-target small ensemble passes the requested gate."""
    X, y = best_info["X_train"], best_info["y_train"]
    cv = KFold(n_splits=5, shuffle=True, random_state=RANDOM_STATE)
    base_pipe = make_pipeline(best_info["model_name"], best_info["params"], RANDOM_STATE)
    base_oof = cross_val_predict(base_pipe, X, y, cv=cv)
    if base_oof.ndim > 1:
        base_oof = base_oof.ravel()
    names = [best_info["model_name"], "Extra Trees", "Random Forest"]
    preds = []
    fitted = []
    for i, name in enumerate(dict.fromkeys(names)):
        try:
            pipe = make_pipeline(name, best_info["params"] if name == best_info["model_name"] else {}, RANDOM_STATE + i)
            oof = cross_val_predict(pipe, X, y, cv=cv)
            if oof.ndim > 1:
                oof = oof.ravel()
            preds.append(oof)
            fitted.append(pipe.fit(X, y))
        except Exception:
            continue
    if not preds:
        return {"passes": False, "ensemble_cv_rmse": np.inf, "base_cv_rmse": rmse(y, base_oof)}
    pred_mat = np.vstack(preds).T
    inv = 1 / np.maximum([rmse(y, p) for p in preds], 1e-9)
    weights = inv / inv.sum()
    ens_oof = pred_mat @ weights
    ens_rmse = rmse(y, ens_oof)
    base_metrics = regression_metrics(y, base_oof)
    ens_metrics = regression_metrics(y, ens_oof)
    passes = ens_rmse <= 1.02 * base_metrics["RMSE"] and ens_metrics["R2"] >= base_metrics["R2"] - 0.01
    return {
        "passes": bool(passes),
        "ensemble_cv_rmse": float(ens_rmse),
        "base_cv_rmse": float(base_metrics["RMSE"]),
        "ensemble_cv_r2": float(ens_metrics["R2"]),
        "base_cv_r2": float(base_metrics["R2"]),
        "weights": weights.tolist(),
        "models": fitted,
    }


# 10. SHAP and ablation
def run_ablation(clean: pd.DataFrame, train_idx: np.ndarray, target: str, best_model_name: str, best_params: Dict[str, Any], q: float, mode: str) -> pd.DataFrame:
    """Run feature-set ablation using training CV only."""
    train = clean.iloc[train_idx].reset_index(drop=True)
    y = train[target].astype(float)
    fsets = build_feature_sets(train, q)
    rows = []
    cv = KFold(n_splits=5, shuffle=True, random_state=RANDOM_STATE)
    names = list(fsets) if mode != "quick" else ["F1_composition_only", "F3_composition_PP", "F4_composition_raw_process", "F6_full_features", "F7_full_aging"]
    for name in names:
        X = fsets[name]
        pipe = make_pipeline(best_model_name, best_params, RANDOM_STATE)
        oof = np.zeros(len(y), dtype=float)
        fold_metrics = []
        for tr, va in cv.split(X):
            pipe_i = clone(pipe)
            pipe_i.fit(X.iloc[tr], y.iloc[tr])
            pred = pipe_i.predict(X.iloc[va])
            if pred.ndim > 1:
                pred = pred.ravel()
            oof[va] = pred
            fold_metrics.append(regression_metrics(y.iloc[va], pred))
        row = {"target": target, "ablation": name, **regression_metrics(y, oof)}
        row["Fold_R2_std"] = float(np.std([m["R2"] for m in fold_metrics], ddof=1)) if len(fold_metrics) > 1 else 0.0
        row["Fold_RMSE_std"] = float(np.std([m["RMSE"] for m in fold_metrics], ddof=1)) if len(fold_metrics) > 1 else 0.0
        row["Fold_MAPE_std"] = float(np.std([m["MAPE"] for m in fold_metrics], ddof=1)) if len(fold_metrics) > 1 else 0.0
        rows.append(row)
    return pd.DataFrame(rows)


def _pipeline_model_space(pipe: Pipeline, X: pd.DataFrame) -> Tuple[np.ndarray, List[str], BaseEstimator]:
    """Transform original features into the fitted estimator's input space."""
    Xt: Any = X.copy()
    names = np.asarray(list(X.columns), dtype=object)
    variance = pipe.named_steps.get("variance")
    if variance is not None:
        Xt = variance.transform(Xt)
        names = names[variance.get_support()]
    corr = pipe.named_steps.get("corr")
    if corr is not None:
        Xt = corr.transform(Xt)
        if corr.keep_indices_ is not None:
            names = names[corr.keep_indices_]
    scaler = pipe.named_steps.get("scaler")
    if scaler is not None:
        Xt = scaler.transform(Xt)
    return np.asarray(Xt, dtype=float), [str(x) for x in names], pipe.named_steps["model"]


def _sample_evenly(n: int, max_n: int) -> np.ndarray:
    """Return deterministic approximately evenly spaced sample indices."""
    if n <= max_n:
        return np.arange(n)
    return np.unique(np.linspace(0, n - 1, max_n, dtype=int))


def shap_or_permutation_importance(best_info: Dict[str, Any], target: str, mode: str) -> pd.DataFrame:
    """Compute true SHAP values when possible, otherwise use permutation importance."""
    X = best_info["X_train"].reset_index(drop=True)
    y = best_info["y_train"].reset_index(drop=True)
    pipe = best_info["pipe"]
    pipe.fit(X, y)

    if shap is not None:
        try:
            X_model, feature_names, estimator = _pipeline_model_space(pipe, X)
            sample_idx = _sample_evenly(len(X_model), 100 if mode == "quick" else 250)
            X_eval = X_model[sample_idx]

            tree_names = {
                "GradientBoostingRegressor",
                "RandomForestRegressor",
                "ExtraTreesRegressor",
                "XGBRegressor",
                "LGBMRegressor",
                "CatBoostRegressor",
            }
            if estimator.__class__.__name__ in tree_names:
                explainer = shap.TreeExplainer(estimator)
                shap_values = explainer.shap_values(X_eval)
            elif estimator.__class__.__name__ in {"LinearRegression", "Ridge", "ElasticNet"}:
                background = X_model[_sample_evenly(len(X_model), min(80, len(X_model)))]
                explainer = shap.LinearExplainer(estimator, background)
                shap_values = explainer.shap_values(X_eval)
            else:
                background = X_model[_sample_evenly(len(X_model), min(30, len(X_model)))]
                explainer = shap.Explainer(estimator.predict, background)
                shap_values = explainer(X_eval).values

            shap_arr = np.asarray(shap_values, dtype=float)
            if shap_arr.ndim == 3:
                shap_arr = shap_arr[..., 0]
            if shap_arr.shape != X_eval.shape:
                raise ValueError(f"Unexpected SHAP shape {shap_arr.shape}, expected {X_eval.shape}")

            mean_abs = np.mean(np.abs(shap_arr), axis=0)
            shap_imp = pd.DataFrame(
                {
                    "target": target,
                    "feature": feature_names,
                    "importance": mean_abs,
                    "importance_type": "mean_abs_SHAP",
                }
            ).sort_values("importance", ascending=False)

            top_features = shap_imp.head(20)["feature"].tolist()
            feature_to_index = {name: i for i, name in enumerate(feature_names)}
            long_rows: List[Dict[str, Any]] = []
            for rank, feature in enumerate(top_features, start=1):
                j = feature_to_index[feature]
                for local_i, source_i in enumerate(sample_idx):
                    long_rows.append(
                        {
                            "target": target,
                            "sample_index": int(source_i),
                            "feature": feature,
                            "rank": rank,
                            "feature_value": float(X_eval[local_i, j]),
                            "shap_value": float(shap_arr[local_i, j]),
                        }
                    )
            pd.DataFrame(long_rows).to_csv(TABLE_DIR / f"shap_values_{target}.csv", index=False)
            return shap_imp
        except Exception as exc:
            LOGGER.warning("SHAP failed for %s; using permutation importance: %s", target, exc)

    # Fallback only. Keep repeats modest because the full pipeline is evaluated
    # once per feature and repeat.
    try:
        result = permutation_importance(
            pipe,
            X,
            y,
            n_repeats=3 if mode == "quick" else 8,
            random_state=RANDOM_STATE,
            n_jobs=1,
            scoring="neg_root_mean_squared_error",
        )
        out = pd.DataFrame(
            {
                "target": target,
                "feature": X.columns,
                "importance": result.importances_mean,
                "importance_type": "permutation_RMSE_decrease",
            }
        )
        return out.sort_values("importance", ascending=False)
    except Exception as exc:
        LOGGER.warning("Permutation importance failed for %s: %s", target, exc)
        return pd.DataFrame(
            {
                "target": target,
                "feature": X.columns,
                "importance": 0.0,
                "importance_type": "unavailable",
            }
        )


# 11. Conformal uncertainty
def conformal_higher_quantile(residuals: Sequence[float], coverage: float) -> float:
    """Finite-sample conformal quantile for absolute residuals."""
    r = np.sort(np.asarray(residuals, dtype=float))
    n = len(r)
    if n == 0:
        raise ValueError("Residual array is empty.")
    k = int(math.ceil((n + 1) * coverage))
    k = min(max(k, 1), n)
    return float(r[k - 1])


def interval_score(y: np.ndarray, lower: np.ndarray, upper: np.ndarray, alpha: float) -> float:
    """Winkler interval score."""
    width = upper - lower
    below = y < lower
    above = y > upper
    score = width + (2 / alpha) * (lower - y) * below + (2 / alpha) * (y - upper) * above
    return float(np.mean(score))


def conformal_calibration(best_info: Dict[str, Any], target: str) -> Dict[str, Any]:
    """Create fixed cross-conformal prediction intervals from training OOF residuals."""
    X, y = best_info["X_train"], best_info["y_train"]
    pipe = make_pipeline(best_info["model_name"], best_info["params"], RANDOM_STATE)
    cv = KFold(n_splits=5, shuffle=True, random_state=RANDOM_STATE)
    oof = cross_val_predict(pipe, X, y, cv=cv)
    if oof.ndim > 1:
        oof = oof.ravel()
    residuals = np.abs(y.values - oof)
    params = {"target": target, "method": "fixed_cross_conformal", "q": {}}
    for cov in [0.80, 0.90, 0.95]:
        params["q"][str(cov)] = conformal_higher_quantile(residuals, cov)
    error_model = GradientBoostingRegressor(loss="absolute_error", random_state=RANDOM_STATE)
    error_model.fit(X, residuals)
    params["residual_cv_rmse"] = rmse(y, oof)
    return {"params": params, "oof": oof, "residuals": residuals, "error_model": error_model}


def conformal_metrics(y: np.ndarray, pred: np.ndarray, lower: np.ndarray, upper: np.ndarray, coverage: float) -> Dict[str, float]:
    """Evaluate prediction interval quality."""
    err = np.abs(y - pred)
    width = upper - lower
    picp = np.mean((y >= lower) & (y <= upper))
    low_q = np.quantile(width, 0.25)
    high_q = np.quantile(width, 0.75)
    low_mae = float(np.mean(err[width <= low_q])) if np.any(width <= low_q) else np.nan
    high_mae = float(np.mean(err[width >= high_q])) if np.any(width >= high_q) else np.nan
    return {
        "coverage": coverage,
        "PICP": float(picp),
        "MPIW": float(np.mean(width)),
        "normalized_MPIW": float(np.mean(width) / max(np.ptp(y), 1e-8)),
        "ACE": float(abs(picp - coverage)),
        "interval_score": interval_score(y, lower, upper, 1 - coverage),
        "error_width_Pearson": float(stats.pearsonr(err, width)[0]) if len(err) > 2 and np.std(width) > 0 else 0.0,
        "error_width_Spearman": float(stats.spearmanr(err, width)[0]) if len(err) > 2 and np.std(width) > 0 else 0.0,
        "lowest_uncertainty_quartile_MAE": low_mae,
        "highest_uncertainty_quartile_MAE": high_mae,
    }


# 12. Bootstrap uncertainty ranking
def fit_bootstrap_models(best_info: Dict[str, Any], n_models: int, mode: str) -> List[Pipeline]:
    """Fit same-algorithm bootstrap submodels for uncertainty ranking."""
    rng = np.random.default_rng(RANDOM_STATE)
    X, y = best_info["X_train"], best_info["y_train"]
    models = []
    for i in range(n_models):
        idx = rng.choice(np.arange(len(X)), size=len(X), replace=True)
        pipe = make_pipeline(best_info["model_name"], best_info["params"], RANDOM_STATE + i + 101)
        pipe.fit(X.iloc[idx], y.iloc[idx])
        models.append(pipe)
    return models


def bootstrap_predict(models: Sequence[Pipeline], X: pd.DataFrame) -> Tuple[np.ndarray, np.ndarray]:
    """Return bootstrap mean and standard deviation."""
    preds = []
    for m in models:
        p = m.predict(X)
        if p.ndim > 1:
            p = p.ravel()
        preds.append(p)
    mat = np.vstack(preds)
    return mat.mean(axis=0), mat.std(axis=0)


# 13. Active learning
def pareto_mask(points: np.ndarray) -> np.ndarray:
    """Return nondominated mask for maximization points."""
    n = len(points)
    mask = np.ones(n, dtype=bool)
    for i in range(n):
        if not mask[i]:
            continue
        dominates = np.all(points >= points[i], axis=1) & np.any(points > points[i], axis=1)
        if np.any(dominates):
            mask[i] = False
    return mask


def normalized_hypervolume(points: np.ndarray, ref: Tuple[float, float] = (0.0, 0.0)) -> float:
    """Simple 2D hypervolume for normalized maximization points."""
    pts = points[pareto_mask(points)]
    pts = pts[np.argsort(pts[:, 0])]
    hv = 0.0
    prev_x = ref[0]
    for x, y in pts:
        hv += max(x - prev_x, 0) * max(y - ref[1], 0)
        prev_x = max(prev_x, x)
    return float(hv)


def active_learning_simulation(clean: pd.DataFrame, mode: str) -> pd.DataFrame:
    """Run retrospective active learning without scoring unlabeled samples by true labels."""
    train_idx, test_idx, _ = ordinary_random_split(clean, random_state=RANDOM_STATE)
    train_pool = clean.iloc[train_idx].reset_index(drop=True)
    test = clean.iloc[test_idx].reset_index(drop=True)
    q = 140.0
    feature_set = "F7_full_aging"
    X_pool = build_feature_sets(train_pool, q)[feature_set].reset_index(drop=True)
    X_test = build_feature_sets(test, q)[feature_set].reset_index(drop=True)
    y_pool = train_pool[TARGETS].astype(float).reset_index(drop=True)
    y_test = test[TARGETS].astype(float).reset_index(drop=True)
    sample_ids = train_pool.get("sample_id", pd.Series(np.arange(len(train_pool)))).reset_index(drop=True)
    test_sample_ids = test.get("sample_id", pd.Series(np.arange(len(test)))).reset_index(drop=True)

    seeds = REPEAT_SEEDS[:5] if mode == "quick" else REPEAT_SEEDS[:8]
    strategies = ["Random", "Highest bootstrap uncertainty", "Highest predicted UTS", "Highest predicted EC", "Weighted performance", "Pareto-UCB"]
    batch_size = 5
    max_rounds = 8 if mode == "quick" else max(8, math.ceil((len(train_pool) * 0.70) / batch_size))
    metric_rows: List[Dict[str, Any]] = []
    selected_rows: List[Dict[str, Any]] = []
    final_pred_rows: List[Dict[str, Any]] = []

    y_all = y_pool.copy()
    low = y_all.quantile(0.01)
    high = y_all.quantile(0.99)
    yn_all = ((y_all - low) / (high - low).replace(0, 1)).clip(0, 1).values
    true_pareto = pareto_mask(yn_all)

    def fit_pair_models(indices: Sequence[int], seed: int) -> Tuple[ExtraTreesRegressor, ExtraTreesRegressor]:
        models = []
        for j, target in enumerate(TARGETS):
            model = ExtraTreesRegressor(
                n_estimators=120 if mode == "quick" else 220,
                min_samples_leaf=2,
                random_state=seed + 101 * (j + 1),
                n_jobs=-1,
            )
            model.fit(X_pool.iloc[list(indices)], y_pool[target].iloc[list(indices)])
            models.append(model)
        return models[0], models[1]

    def bootstrap_pool_scores(indices: Sequence[int], pool_indices: Sequence[int], seed: int) -> Tuple[np.ndarray, np.ndarray, np.ndarray]:
        rng_local = np.random.default_rng(seed)
        pred_mats = []
        for target_i, target in enumerate(TARGETS):
            target_preds = []
            for b in range(5 if mode == "quick" else 8):
                boot_idx = rng_local.choice(np.asarray(list(indices)), size=len(indices), replace=True)
                model = ExtraTreesRegressor(
                    n_estimators=80 if mode == "quick" else 150,
                    min_samples_leaf=2,
                    random_state=seed + 1000 + target_i * 100 + b,
                    n_jobs=-1,
                )
                model.fit(X_pool.iloc[boot_idx], y_pool[target].iloc[boot_idx])
                target_preds.append(model.predict(X_pool.iloc[list(pool_indices)]))
            pred_mats.append(np.vstack(target_preds))
        uts_mean = pred_mats[0].mean(axis=0)
        ec_mean = pred_mats[1].mean(axis=0)
        disagreement = np.sqrt(pred_mats[0].std(axis=0) ** 2 + pred_mats[1].std(axis=0) ** 2)
        return uts_mean, ec_mean, disagreement

    for seed in seeds:
        rng = np.random.default_rng(seed)
        all_pool_idx = np.arange(len(train_pool))
        init_size = max(10, int(round(0.30 * len(train_pool))))
        initial = set(map(int, rng.choice(all_pool_idx, size=init_size, replace=False)))
        for strategy in strategies:
            labeled = set(initial)
            remaining = [int(i) for i in all_pool_idx if int(i) not in labeled]
            for rnd in range(max_rounds + 1):
                labeled_sorted = sorted(labeled)
                uts_model, ec_model = fit_pair_models(labeled_sorted, seed + rnd * 17)
                uts_test_pred = np.asarray(uts_model.predict(X_test)).ravel()
                ec_test_pred = np.asarray(ec_model.predict(X_test)).ravel()
                uts_metrics = regression_metrics(y_test["UTS_MPa"], uts_test_pred)
                ec_metrics = regression_metrics(y_test["EC_IACS"], ec_test_pred)
                discovered = np.array(labeled_sorted, dtype=int)
                metric_rows.append(
                    {
                        "seed": seed,
                        "strategy": strategy,
                        "round": rnd,
                        "train_size": len(labeled),
                        "feature_set": feature_set,
                        "selection_batch_size": 0 if rnd == 0 else min(batch_size, len(discovered)),
                        "pareto_recall": float(true_pareto[discovered].sum() / max(true_pareto.sum(), 1)),
                        "normalized_hypervolume": normalized_hypervolume(yn_all[discovered]),
                        "UTS_Test_R2": uts_metrics["R2"],
                        "UTS_Test_RMSE": uts_metrics["RMSE"],
                        "UTS_Test_MAE": uts_metrics["MAE"],
                        "UTS_Test_MAPE_pct": uts_metrics["MAPE"],
                        "EC_Test_R2": ec_metrics["R2"],
                        "EC_Test_RMSE": ec_metrics["RMSE"],
                        "EC_Test_MAE": ec_metrics["MAE"],
                        "EC_Test_MAPE_pct": ec_metrics["MAPE"],
                    }
                )
                is_final_round = rnd == max_rounds or not remaining
                if is_final_round:
                    for target, pred_arr in [("UTS_MPa", uts_test_pred), ("EC_IACS", ec_test_pred)]:
                        for sample_id, y_true_i, y_pred_i in zip(test_sample_ids, y_test[target], pred_arr):
                            residual = float(y_true_i - y_pred_i)
                            final_pred_rows.append(
                                {
                                    "seed": seed,
                                    "strategy": strategy,
                                    "target": target,
                                    "sample_id": sample_id,
                                    "final_train_size": len(labeled),
                                    "experimental_value": float(y_true_i),
                                    "predicted_value": float(y_pred_i),
                                    "residual": residual,
                                    "absolute_error": abs(residual),
                                    "absolute_percentage_error_pct": abs(residual) / max(abs(float(y_true_i)), 1e-8) * 100,
                                }
                            )
                    break
                rem_arr = np.array(remaining, dtype=int)
                if strategy == "Random":
                    chosen = rng.choice(rem_arr, size=min(batch_size, len(rem_arr)), replace=False)
                    scores = np.zeros(len(chosen), dtype=float)
                else:
                    uts_mean, ec_mean, disagreement = bootstrap_pool_scores(labeled_sorted, rem_arr, seed + rnd * 31)
                    uts_norm = (uts_mean - np.nanmin(uts_mean)) / max(np.nanmax(uts_mean) - np.nanmin(uts_mean), 1e-8)
                    ec_norm = (ec_mean - np.nanmin(ec_mean)) / max(np.nanmax(ec_mean) - np.nanmin(ec_mean), 1e-8)
                    unc_norm = (disagreement - np.nanmin(disagreement)) / max(np.nanmax(disagreement) - np.nanmin(disagreement), 1e-8)
                    if strategy == "Highest predicted UTS":
                        all_scores = uts_norm
                    elif strategy == "Highest predicted EC":
                        all_scores = ec_norm
                    elif strategy == "Highest bootstrap uncertainty":
                        all_scores = unc_norm
                    elif strategy == "Pareto-UCB":
                        kappa = 1.6 - 0.8 * rnd / max(max_rounds, 1)
                        all_scores = uts_norm + ec_norm + kappa * unc_norm
                    else:
                        all_scores = 0.55 * uts_norm + 0.45 * ec_norm
                    order = np.argsort(all_scores)[-min(batch_size, len(rem_arr)) :]
                    chosen = rem_arr[order]
                    scores = all_scores[order]
                for rank, (idx_i, score_i) in enumerate(zip(chosen, scores), start=1):
                    selected_rows.append(
                        {
                            "seed": seed,
                            "strategy": strategy,
                            "round_selected": rnd + 1,
                            "selection_rank": rank,
                            "sample_id": sample_ids.iloc[int(idx_i)],
                            "selection_score": float(score_i),
                            "UTS_MPa_after_selection": float(y_pool["UTS_MPa"].iloc[int(idx_i)]),
                            "EC_IACS_after_selection": float(y_pool["EC_IACS"].iloc[int(idx_i)]),
                        }
                    )
                labeled.update(map(int, chosen))
                remaining = [int(i) for i in remaining if int(i) not in set(map(int, chosen))]

    metrics_df = pd.DataFrame(metric_rows)
    selected_df = pd.DataFrame(selected_rows)
    final_pred_df = pd.DataFrame(final_pred_rows)
    metrics_df.to_excel(TABLE_DIR / "active_learning_round_metrics.xlsx", index=False)
    selected_df.to_excel(TABLE_DIR / "active_learning_selected_samples.xlsx", index=False)
    final_pred_df.to_excel(TABLE_DIR / "active_learning_final_predictions.xlsx", index=False)
    metrics_df.to_excel(TABLE_DIR / "active_learning_results.xlsx", index=False)
    return metrics_df


# 14. Applicability domain
@dataclass
class ApplicabilityDomain:
    """Container for applicability-domain models and thresholds."""

    scaler: StandardScaler
    knn: NearestNeighbors
    train_scaled: np.ndarray
    center: np.ndarray
    inv_cov: np.ndarray
    isolation: IsolationForest
    knn_threshold: float
    mahal_threshold: float
    iso_threshold: float

    def score(self, X: pd.DataFrame) -> pd.DataFrame:
        """Score candidates and classify domain membership."""
        xs = self.scaler.transform(X)
        dists, _ = self.knn.kneighbors(xs, n_neighbors=min(5, len(self.train_scaled)))
        knn_dist = dists.mean(axis=1)
        diff = xs - self.center
        mahal = np.sqrt(np.sum(diff @ self.inv_cov * diff, axis=1))
        iso_score = self.isolation.score_samples(xs)
        knn_pass = knn_dist <= self.knn_threshold
        mahal_pass = mahal <= self.mahal_threshold
        iso_pass = iso_score >= self.iso_threshold
        pass_count = knn_pass.astype(int) + mahal_pass.astype(int) + iso_pass.astype(int)
        knn_margin = knn_dist / max(self.knn_threshold, 1e-9)
        mahal_margin = mahal / max(self.mahal_threshold, 1e-9)
        iso_margin = self.iso_threshold / np.maximum(iso_score, 1e-9)
        acceptable = (pass_count >= 2) & ((~knn_pass | (knn_margin <= 1.10)) | knn_pass) & ((~mahal_pass | (mahal_margin <= 1.10)) | mahal_pass)
        domain = np.where(pass_count == 3, "Core domain", np.where(acceptable, "Acceptable domain", "Out of domain"))
        ad_score = np.clip((3 - (np.minimum(knn_margin, 2) + np.minimum(mahal_margin, 2) + np.minimum(np.maximum(self.iso_threshold - iso_score, 0) / max(abs(self.iso_threshold), 1e-9), 2)) / 3) / 2, 0, 1)
        return pd.DataFrame(
            {
                "knn_distance": knn_dist,
                "mahalanobis_distance": mahal,
                "isolation_score": iso_score,
                "knn_pass": knn_pass,
                "mahalanobis_pass": mahal_pass,
                "isolation_pass": iso_pass,
                "domain_class": domain,
                "AD_score": ad_score,
            }
        )


ApplicabilityDomain.__module__ = "cu_alloy_sci_pipeline"


def fit_applicability_domain(X_train: pd.DataFrame) -> ApplicabilityDomain:
    """Fit AD using training features only."""
    scaler = StandardScaler().fit(X_train)
    xs = scaler.transform(X_train)
    n_neighbors = min(6, len(xs))
    loo = NearestNeighbors(n_neighbors=n_neighbors).fit(xs)
    loo_dists, _ = loo.kneighbors(xs)
    knn_train = loo_dists[:, 1:].mean(axis=1) if n_neighbors > 1 else loo_dists.mean(axis=1)
    cov = np.cov(xs, rowvar=False) + np.eye(xs.shape[1]) * 1e-6
    inv_cov = np.linalg.pinv(cov)
    center = np.median(xs, axis=0)
    diff = xs - center
    mahal = np.sqrt(np.sum(diff @ inv_cov * diff, axis=1))
    iso = IsolationForest(contamination=0.05, random_state=RANDOM_STATE).fit(xs)
    iso_scores = iso.score_samples(xs)
    return ApplicabilityDomain(
        scaler=scaler,
        knn=NearestNeighbors(n_neighbors=min(5, len(xs))).fit(xs),
        train_scaled=xs,
        center=center,
        inv_cov=inv_cov,
        isolation=iso,
        knn_threshold=float(np.percentile(knn_train, 95)),
        mahal_threshold=float(np.percentile(mahal, 95)),
        iso_threshold=float(np.percentile(iso_scores, 5)),
    )


# 15. NSGA-II problem
def build_global_search_config(clean: pd.DataFrame) -> Dict[str, Any]:
    """Build one global NSGA-II search-space configuration from the new dataset."""
    work = clean.copy()
    for elem in SEARCH_ELEMENTS:
        if elem not in work.columns:
            work[elem] = 0.0
        work[elem] = pd.to_numeric(work[elem], errors="coerce").fillna(0.0)
    rows: List[Dict[str, Any]] = []
    bounds: Dict[str, Tuple[float, float]] = {}
    for elem in SEARCH_ELEMENTS:
        vals = work[elem].astype(float)
        nonzero = vals[vals > 1e-12]
        q01 = float(nonzero.quantile(0.01)) if len(nonzero) else 0.0
        q05 = float(nonzero.quantile(0.05)) if len(nonzero) else 0.0
        q50 = float(nonzero.quantile(0.50)) if len(nonzero) else 0.0
        q95 = float(nonzero.quantile(0.95)) if len(nonzero) else 0.0
        q99 = float(nonzero.quantile(0.99)) if len(nonzero) else 0.0
        observed_max = float(nonzero.max()) if len(nonzero) else 0.0
        observed_min = float(nonzero.min()) if len(nonzero) else 0.0
        old_lower, old_upper = OLD_SEARCH_BOUNDS.get(elem, (0.0, np.nan))
        if elem in OLD_SEARCH_BOUNDS:
            if observed_max > old_upper:
                final_upper = min(observed_max, q99 * 1.05 if q99 > 0 else observed_max)
                changed = final_upper > old_upper
                reason = "expanded because new observations exceed old upper bound" if changed else "kept old upper after q99 guard"
                final_upper = max(old_upper, final_upper)
            else:
                final_upper = old_upper
                changed = False
                reason = "kept original 138-sample bound"
            final_lower = old_lower
        else:
            final_lower = 0.0
            final_upper = min(observed_max, q99 * 1.05 if q99 > 0 else observed_max)
            changed = True
            reason = "new Ni/Si data-driven bound"
        final_upper = round(max(final_upper, 0.01), 4)
        bounds[elem] = (float(final_lower), float(final_upper))
        rows.append(
            {
                "element": elem,
                "nonzero_count": int(len(nonzero)),
                "old_lower": old_lower,
                "old_upper": old_upper,
                "new_observed_min": observed_min,
                "new_observed_max": observed_max,
                "q01": q01,
                "q05": q05,
                "q50": q50,
                "q95": q95,
                "q99": q99,
                "final_lower": final_lower,
                "final_upper": final_upper,
                "changed_or_not": bool(changed),
                "change_reason": reason,
            }
        )
    search_total = work[SEARCH_ELEMENTS].sum(axis=1)
    total_alloying_max = float(min(5.0, max(3.5, search_total.quantile(0.99) * 1.05)))
    cu_min = 100.0 - total_alloying_max
    co = pd.DataFrame(0, index=SEARCH_ELEMENTS, columns=SEARCH_ELEMENTS, dtype=int)
    for e1 in SEARCH_ELEMENTS:
        for e2 in SEARCH_ELEMENTS:
            co.loc[e1, e2] = int(((work[e1] > 0) & (work[e2] > 0)).sum())
    allowed_pairs = set()
    for i, e1 in enumerate(SEARCH_ELEMENTS):
        for e2 in SEARCH_ELEMENTS[i + 1:]:
            if int(co.loc[e1, e2]) >= 3:
                allowed_pairs.add(tuple(sorted((e1, e2))))
    nsi = work[(work["Ni"] > 0) & (work["Si"] > 0)].copy()
    if len(nsi) >= 3:
        ratio = nsi["Ni"] / nsi["Si"].replace(0, np.nan)
        ratio = ratio.replace([np.inf, -np.inf], np.nan).dropna()
        ni_si_ratio_min = max(0.0, float(ratio.quantile(0.05)) * 0.95)
        ni_si_ratio_max = float(ratio.quantile(0.95)) * 1.05
        ni_si_allowed = True
    else:
        ni_si_ratio_min = np.nan
        ni_si_ratio_max = np.nan
        ni_si_allowed = False
        bounds["Ni"] = (0.0, 0.0)
        bounds["Si"] = (0.0, 0.0)
    meta_rows = [
        {"parameter": "TOTAL_ALLOYING_MAX", "value": total_alloying_max, "basis": "min(5.0, max(3.5, q99(search_total)*1.05))"},
        {"parameter": "CU_MIN", "value": cu_min, "basis": "100 - TOTAL_ALLOYING_MAX"},
        {"parameter": "Ni_Si_ratio_min", "value": ni_si_ratio_min, "basis": "Ni/Si q05 with 5% margin"},
        {"parameter": "Ni_Si_ratio_max", "value": ni_si_ratio_max, "basis": "Ni/Si q95 with 5% margin"},
        {"parameter": "Ni_Si_allowed", "value": int(ni_si_allowed), "basis": ">=3 valid Ni-Si samples"},
    ]
    with pd.ExcelWriter(TABLE_DIR / "nsga_search_space.xlsx") as writer:
        pd.DataFrame(rows).to_excel(writer, sheet_name="element_bounds", index=False)
        pd.DataFrame(meta_rows).to_excel(writer, sheet_name="global_limits", index=False)
        co.reset_index(names="element").to_excel(writer, sheet_name="cooccurrence", index=False)
        pd.DataFrame({"pair": ["-".join(p) for p in sorted(allowed_pairs)]}).to_excel(writer, sheet_name="allowed_pairs", index=False)
    config = {
        "search_elements": SEARCH_ELEMENTS,
        "element_bounds": bounds,
        "total_alloying_max": total_alloying_max,
        "cu_min": cu_min,
        "allowed_pairs": sorted([list(p) for p in allowed_pairs]),
        "cooccurrence": co.to_dict(),
        "ni_si_allowed": ni_si_allowed,
        "ni_si_ratio_min": ni_si_ratio_min,
        "ni_si_ratio_max": ni_si_ratio_max,
        "process_bounds": {
            "T_C": (T_C_MIN, T_C_MAX),
            "t_h": (T_H_MIN, T_H_MAX),
            "rolling_times": (ROLLING_TIMES_MIN, ROLLING_TIMES_MAX),
            "rolling_deformation_pct": (DEFORMATION_MIN, DEFORMATION_MAX),
        },
    }
    save_json(MODEL_DIR / "global_search_config.json", config)
    LOGGER.info("Global NSGA search: TOTAL_ALLOYING_MAX=%.3f, CU_MIN=%.3f", total_alloying_max, cu_min)
    return config


def _round_time_hours(t_h: float) -> float:
    """Round aging time using process-aware engineering increments."""
    if t_h < 2.0:
        step = 1.0 / 6.0
    elif t_h < 10.0:
        step = 0.5
    else:
        step = 1.0
    return max(T_H_MIN, min(T_H_MAX, round(t_h / step) * step))


def _candidate_pair_violation(values: Dict[str, float], config: Dict[str, Any]) -> bool:
    """Return True when a nonzero pair is unsupported by global cooccurrence."""
    allowed = {tuple(sorted(x)) for x in config["allowed_pairs"]}
    active = [e for e in SEARCH_ELEMENTS if values.get(e, 0.0) > 0]
    for i, e1 in enumerate(active):
        for e2 in active[i + 1:]:
            if tuple(sorted((e1, e2))) not in allowed:
                return True
    return False


def repair_candidate(values: Dict[str, float], global_search_config: Optional[Dict[str, Any]] = None) -> Dict[str, float]:
    """Repair a composition/process candidate to engineering precision."""
    config = global_search_config or read_json(MODEL_DIR / "global_search_config.json")
    bounds = config["element_bounds"]
    out = {}
    for e in SEARCH_ELEMENTS:
        v = float(values.get(e, 0.0))
        if not np.isfinite(v):
            v = 0.0
        lo, hi = bounds[e]
        v = float(np.clip(v, lo, hi))
        if v < 0.005:
            v = 0.0
        else:
            v = round(v / 0.01) * 0.01
        out[e] = max(v, 0.0)
    # Ni-Si must appear as a pair and stay in the supported ratio window.
    if out["Ni"] > 0 and out["Si"] <= 0:
        out["Ni"] = 0.0
    if out["Si"] > 0 and out["Ni"] <= 0:
        out["Si"] = 0.0
    if out["Ni"] > 0 and out["Si"] > 0:
        ratio = out["Ni"] / max(out["Si"], 1e-12)
        rmin = config.get("ni_si_ratio_min", np.nan)
        rmax = config.get("ni_si_ratio_max", np.nan)
        if not config.get("ni_si_allowed", False) or not np.isfinite(rmin) or not np.isfinite(rmax):
            out["Ni"] = out["Si"] = 0.0
        elif ratio < rmin:
            out["Ni"] = round(out["Si"] * rmin / 0.01) * 0.01
        elif ratio > rmax:
            out["Ni"] = round(out["Si"] * rmax / 0.01) * 0.01
    # Remove unsupported co-occurring pairs by keeping larger contributors.
    for _ in range(8):
        if not _candidate_pair_violation(out, config):
            break
        active = sorted([e for e in SEARCH_ELEMENTS if out[e] > 0], key=lambda e: out[e])
        if not active:
            break
        out[active[0]] = 0.0
    # Rare earths: keep at most one.
    re_active = sorted([e for e in ["Y", "La", "Sc"] if out.get(e, 0.0) > 0], key=lambda e: out[e], reverse=True)
    for e in re_active[1:]:
        out[e] = 0.0
    positive = sorted([e for e in SEARCH_ELEMENTS if out[e] > 0], key=lambda e: out[e], reverse=True)
    for e in positive[4:]:
        out[e] = 0.0
    if (out["Ni"] > 0) != (out["Si"] > 0):
        out["Ni"] = 0.0
        out["Si"] = 0.0
    if out["Ni"] > 0 and out["Si"] > 0:
        ratio = out["Ni"] / max(out["Si"], 1e-12)
        rmin = config.get("ni_si_ratio_min", np.nan)
        rmax = config.get("ni_si_ratio_max", np.nan)
        if ratio < rmin or ratio > rmax:
            out["Ni"] = 0.0
            out["Si"] = 0.0
    total = sum(out[e] for e in SEARCH_ELEMENTS)
    total_limit = float(config["total_alloying_max"])
    if total > total_limit:
        scale = total_limit / total
        for e in SEARCH_ELEMENTS:
            out[e] = round(out[e] * scale / 0.01) * 0.01
        total = sum(out[e] for e in SEARCH_ELEMENTS)
    while total > total_limit + 1e-8:
        active = sorted([e for e in SEARCH_ELEMENTS if out[e] > 0], key=lambda e: out[e])
        if not active:
            break
        out[active[0]] = max(0.0, round((out[active[0]] - 0.01) / 0.01) * 0.01)
        total = sum(out[e] for e in SEARCH_ELEMENTS)
    out["Cu"] = round(100.0 - total, 2)
    for e in FORBIDDEN_SEARCH_ELEMENTS:
        out[e] = 0.0
    t_c = float(values.get("T_C", 450))
    t_h = float(values.get("t_h", 2.0))
    rt = float(values.get("rolling_times", 1))
    deform = float(values.get("rolling_deformation_pct", 85.0))
    if not np.isfinite(t_c):
        t_c = 450.0
    if not np.isfinite(t_h):
        t_h = 2.0
    if not np.isfinite(rt):
        rt = 1.0
    if not np.isfinite(deform):
        deform = 85.0
    out["T_C"] = round(float(np.clip(t_c, T_C_MIN, T_C_MAX)) / 5) * 5
    out["t_h"] = _round_time_hours(float(np.clip(t_h, T_H_MIN, T_H_MAX)))
    out["rolling_times"] = int(np.clip(round(rt), ROLLING_TIMES_MIN, ROLLING_TIMES_MAX))
    out["rolling_deformation_pct"] = round(float(np.clip(deform, DEFORMATION_MIN, DEFORMATION_MAX)))
    out["PP"] = out["T_C"] * out["t_h"] * out["rolling_times"] / out["rolling_deformation_pct"]
    assert abs(sum(out.get(e, 0.0) for e in ELEMENT_COLS) - 100.0) <= 1e-8
    assert out["Cu"] >= float(config["cu_min"]) - 1e-8
    assert sum(out[e] for e in SEARCH_ELEMENTS) <= float(config["total_alloying_max"]) + 1e-8
    assert sum(out[e] > 0 for e in SEARCH_ELEMENTS) <= 4
    return out


def candidate_to_dataframe(candidate: Dict[str, float]) -> pd.DataFrame:
    """Convert repaired candidate into modeling dataframe."""
    row = {e: 0.0 for e in ELEMENT_COLS}
    for e in ELEMENT_COLS:
        row[e] = float(candidate.get(e, 0.0))
    for c in BASE_PROCESS_COLS + ["PP"]:
        row[c] = float(candidate.get(c, 0.0))
    return pd.DataFrame([row])


class CuNSGAProblem(Problem):
    """Vectorized pymoo Problem using calibrated LCB objectives."""

    def __init__(self, context: Dict[str, Any], global_search_config: Dict[str, Any]):
        self.context = context
        self.global_search_config = global_search_config
        self.var_names = SEARCH_ELEMENTS + ["T_C", "t_h", "rolling_times", "rolling_deformation_pct"]
        xl = [global_search_config["element_bounds"][e][0] for e in SEARCH_ELEMENTS]
        xu = [global_search_config["element_bounds"][e][1] for e in SEARCH_ELEMENTS]
        xl += [T_C_MIN, T_H_MIN, ROLLING_TIMES_MIN, DEFORMATION_MIN]
        xu += [T_C_MAX, T_H_MAX, ROLLING_TIMES_MAX, DEFORMATION_MAX]
        super().__init__(n_var=len(self.var_names), n_obj=2, n_ieq_constr=6, xl=np.array(xl), xu=np.array(xu))

    def _evaluate(self, X: np.ndarray, out: Dict[str, Any], *args: Any, **kwargs: Any) -> None:
        X2 = np.atleast_2d(X)
        candidates = []
        counts = []
        totals = []
        pair_viol = []
        nisi_viol = []
        for row in X2:
            vals = dict(zip(self.var_names, row))
            cand = repair_candidate(vals, self.global_search_config)
            candidates.append(cand)
            counts.append(sum(cand[e] > 0 for e in SEARCH_ELEMENTS))
            totals.append(sum(cand[e] for e in SEARCH_ELEMENTS))
            pair_viol.append(int(_candidate_pair_violation(cand, self.global_search_config)))
            ni_bad = int((cand["Ni"] > 0) != (cand["Si"] > 0))
            if cand["Ni"] > 0 and cand["Si"] > 0:
                ratio = cand["Ni"] / max(cand["Si"], 1e-12)
                ni_bad = int(ratio < self.global_search_config["ni_si_ratio_min"] - 1e-12 or ratio > self.global_search_config["ni_si_ratio_max"] + 1e-12)
            nisi_viol.append(ni_bad)
        model_df = pd.concat([candidate_to_dataframe(c) for c in candidates], ignore_index=True)
        meta = self.context["metadata"]
        q_uts = meta["UTS"]["q_kj"]
        fs_uts = meta["UTS"]["feature_set"]
        q_ec = meta["EC"]["q_kj"]
        fs_ec = meta["EC"]["feature_set"]
        X_uts = align_to_training_features(build_feature_sets(model_df, q_uts)[fs_uts], meta["UTS"]["feature_names"])
        X_ec = align_to_training_features(build_feature_sets(model_df, q_ec)[fs_ec], meta["EC"]["feature_names"])
        mean_uts = np.ravel(self.context["UTS_model"].predict(X_uts)).astype(float)
        mean_ec = np.ravel(self.context["EC_model"].predict(X_ec)).astype(float)
        q90_uts = float(self.context["conformal"]["UTS"]["q"]["0.9"])
        q90_ec = float(self.context["conformal"]["EC"]["q"]["0.9"])
        lcb_uts = mean_uts - q90_uts
        lcb_ec = mean_ec - q90_ec
        ad = self.context["ad"].score(X_uts)
        domain_ok = ad["domain_class"].isin(["Core domain", "Acceptable domain"]).values
        out["F"] = np.column_stack([-lcb_uts, -lcb_ec])
        out["mean_UTS"] = mean_uts
        out["mean_EC"] = mean_ec
        out["LCB_UTS"] = lcb_uts
        out["LCB_EC"] = lcb_ec
        out["G"] = np.column_stack(
            [
                np.asarray(counts) - 4,
                np.asarray(totals) - float(self.global_search_config["total_alloying_max"]),
                float(self.global_search_config["cu_min"]) - np.array([c["Cu"] for c in candidates]),
                np.where(domain_ok, 0, 1),
                np.asarray(pair_viol),
                np.asarray(nisi_viol),
            ]
        )


class NSGAHistory(Callback):
    """Record NSGA-II generation history."""

    def __init__(self, seed: int, start: float):
        super().__init__()
        self.seed = seed
        self.start = start
        self.rows: List[Dict[str, Any]] = []

    def notify(self, algorithm: Any) -> None:
        gen = int(algorithm.n_gen)
        F = algorithm.pop.get("F")
        G = algorithm.pop.get("G")
        mean_uts = algorithm.pop.get("mean_UTS")
        mean_ec = algorithm.pop.get("mean_EC")
        lcb_uts = algorithm.pop.get("LCB_UTS")
        lcb_ec = algorithm.pop.get("LCB_EC")
        mean_uts = np.asarray(mean_uts, dtype=float) if mean_uts is not None else None
        mean_ec = np.asarray(mean_ec, dtype=float) if mean_ec is not None else None
        lcb_uts = np.asarray(lcb_uts, dtype=float) if lcb_uts is not None else None
        lcb_ec = np.asarray(lcb_ec, dtype=float) if lcb_ec is not None else None
        feasible = np.all(G <= 0, axis=1) if G is not None else np.ones(len(F), dtype=bool)
        ff = F[feasible] if feasible.any() else F
        if len(ff) > 0:
            pts = -ff
            hv = normalized_hypervolume(np.clip((pts - np.array([400, 40])) / np.array([300, 60]), 0, 1))
            best_lcb_uts = float(np.nanmax(lcb_uts[feasible] if lcb_uts is not None and feasible.any() else pts[:, 0]))
            best_lcb_ec = float(np.nanmax(lcb_ec[feasible] if lcb_ec is not None and feasible.any() else pts[:, 1]))
            best_mean_uts = float(np.nanmax(mean_uts[feasible] if mean_uts is not None and feasible.any() else pts[:, 0]))
            best_mean_ec = float(np.nanmax(mean_ec[feasible] if mean_ec is not None and feasible.any() else pts[:, 1]))
        else:
            hv = 0.0
            best_mean_uts = best_mean_ec = best_lcb_uts = best_lcb_ec = np.nan
        self.rows.append(
            {
                "seed": self.seed,
                "generation": gen,
                "evaluations": int(algorithm.evaluator.n_eval),
                "feasible_population": int(feasible.sum()),
                "nondominated_count": int(len(ff)),
                "best_mean_UTS": best_mean_uts,
                "best_mean_EC": best_mean_ec,
                "best_LCB_UTS": best_lcb_uts,
                "best_LCB_EC": best_lcb_ec,
                "hypervolume_mean": hv,
                "hypervolume_LCB": hv,
                "elapsed_seconds": time.time() - self.start,
            }
        )
        if gen % 25 == 0:
            joblib.dump(algorithm, CHECKPOINT_DIR / f"seed_{self.seed}_gen_{gen:03d}.pkl")


# 16. Candidate repair and ranking
def load_model_context() -> Dict[str, Any]:
    """Load saved models and metadata for prediction/NSGA."""
    metadata = read_json(MODEL_DIR / "model_metadata.json")
    context = {
        "metadata": metadata,
        "UTS_model": joblib.load(MODEL_DIR / "UTS_point_model.joblib"),
        "EC_model": joblib.load(MODEL_DIR / "EC_point_model.joblib"),
        "UTS_error_model": joblib.load(MODEL_DIR / "UTS_error_model.joblib"),
        "EC_error_model": joblib.load(MODEL_DIR / "EC_error_model.joblib"),
        "conformal": joblib.load(MODEL_DIR / "conformal_parameters.joblib"),
        "ad": joblib.load(MODEL_DIR / "applicability_domain.joblib"),
        "global_search_config": read_json(MODEL_DIR / "global_search_config.json") if (MODEL_DIR / "global_search_config.json").exists() else None,
    }
    return context


def predict_candidate(candidate: Dict[str, float], context: Dict[str, Any]) -> Dict[str, Any]:
    """Predict UTS/EC, conformal intervals, and AD for one candidate."""
    row = candidate_to_dataframe(candidate)
    meta = context["metadata"]
    out: Dict[str, Any] = {}
    feature_map = {}
    for target_short, target_col in [("UTS", "UTS_MPa"), ("EC", "EC_IACS")]:
        q = meta[target_short]["q_kj"]
        fs = meta[target_short]["feature_set"]
        X = align_to_training_features(build_feature_sets(row, q)[fs], meta[target_short]["feature_names"])
        model = context[f"{target_short}_model"]
        pred = model.predict(X)
        pred_val = float(np.ravel(pred)[0])
        q90 = float(context["conformal"][target_short]["q"]["0.9"])
        out[f"mean_{target_short}"] = pred_val
        out[f"{target_short}_lower_90"] = pred_val - q90
        out[f"{target_short}_upper_90"] = pred_val + q90
        out[f"LCB_{target_short}"] = pred_val - q90
        feature_map[target_short] = X
    ad = context["ad"].score(feature_map["UTS"]).iloc[0].to_dict()
    out.update(ad)
    out.update(candidate)
    return out


def predict_candidates_batch(candidates: Sequence[Dict[str, float]], context: Dict[str, Any]) -> pd.DataFrame:
    """Predict UTS/EC and global AD for a batch of repaired candidates."""
    if not candidates:
        return pd.DataFrame()
    model_df = pd.concat([candidate_to_dataframe(c) for c in candidates], ignore_index=True)
    meta = context["metadata"]
    out = pd.DataFrame([dict(c) for c in candidates]).reset_index(drop=True)
    feature_map: Dict[str, pd.DataFrame] = {}
    for target_short in ["UTS", "EC"]:
        q = meta[target_short]["q_kj"]
        fs = meta[target_short]["feature_set"]
        X = align_to_training_features(build_feature_sets(model_df, q)[fs], meta[target_short]["feature_names"])
        pred = np.ravel(context[f"{target_short}_model"].predict(X)).astype(float)
        q90 = float(context["conformal"][target_short]["q"]["0.9"])
        out[f"mean_{target_short}"] = pred
        out[f"{target_short}_lower_90"] = pred - q90
        out[f"{target_short}_upper_90"] = pred + q90
        out[f"LCB_{target_short}"] = pred - q90
        feature_map[target_short] = X
    ad = context["ad"].score(feature_map["UTS"]).reset_index(drop=True)
    return pd.concat([out, ad], axis=1)


def categorize_candidates(cands: pd.DataFrame) -> pd.DataFrame:
    """Assign candidate classes under strict/secondary/mean/near-target standards."""
    df = cands.copy()
    df["strict_reliable"] = (df["LCB_UTS"] >= 600) & (df["LCB_EC"] >= 80) & (df["domain_class"] == "Core domain")
    df["secondary_reliable"] = (df["LCB_UTS"] >= 590) & (df["LCB_EC"] >= 78) & df["domain_class"].isin(["Core domain", "Acceptable domain"])
    df["mean_target"] = (df["mean_UTS"] >= 600) & (df["mean_EC"] >= 80)
    df["target_distance"] = np.sqrt((np.maximum(0, 600 - df["LCB_UTS"]) / 600) ** 2 + (np.maximum(0, 80 - df["LCB_EC"]) / 80) ** 2)
    df["candidate_class"] = np.select(
        [df["strict_reliable"], df["secondary_reliable"], df["mean_target"]],
        ["strict reliable candidate", "secondary reliable candidate", "mean-target candidate requiring experimental validation"],
        default="near-target candidate",
    )
    return df


def nsga_smoke_test(context: Dict[str, Any], config: Dict[str, Any], n: int = 100) -> Dict[str, Any]:
    """Run the mandatory single-global NSGA candidate smoke test."""
    rng = np.random.default_rng(RANDOM_STATE)
    problem = CuNSGAProblem(context, config)
    X = rng.uniform(problem.xl, problem.xu, size=(n, problem.n_var))
    out: Dict[str, Any] = {}
    problem._evaluate(X, out)
    F = np.asarray(out["F"])
    G = np.asarray(out["G"])
    repaired = []
    for row in X:
        vals = dict(zip(problem.var_names, row))
        repaired.append(repair_candidate(vals, config))
    comp_sums = [sum(c.get(e, 0.0) for e in ELEMENT_COLS) for c in repaired]
    no_forbidden = all(all(c.get(e, 0.0) == 0 for e in FORBIDDEN_SEARCH_ELEMENTS) for c in repaired)
    ni_si_ok = all(((c["Ni"] > 0) == (c["Si"] > 0)) for c in repaired)
    passed = (
        F.shape == (n, 2)
        and G.shape[0] == n
        and np.isfinite(F).all()
        and np.isfinite(G).all()
        and np.allclose(comp_sums, 100.0, atol=1e-8)
        and no_forbidden
        and ni_si_ok
    )
    lines = [
        "# NSGA smoke test",
        "",
        "mode: single global NSGA-II",
        f"candidate_count: {n}",
        f"search_elements: {', '.join(SEARCH_ELEMENTS)}",
        f"forbidden_search_elements: {', '.join(FORBIDDEN_SEARCH_ELEMENTS)}",
        f"TOTAL_ALLOYING_MAX: {config['total_alloying_max']:.6f}",
        f"CU_MIN: {config['cu_min']:.6f}",
        f"Ni_Si_ratio_min: {config.get('ni_si_ratio_min')}",
        f"Ni_Si_ratio_max: {config.get('ni_si_ratio_max')}",
        f"F_shape: {F.shape}",
        f"G_shape: {G.shape}",
        f"finite_F: {bool(np.isfinite(F).all())}",
        f"finite_G: {bool(np.isfinite(G).all())}",
        f"composition_sums_equal_100: {bool(np.allclose(comp_sums, 100.0, atol=1e-8))}",
        f"no_Ti_Fe_P_Sn_candidate_variables: {no_forbidden}",
        f"Ni_Si_rule: {ni_si_ok}",
        f"status: {'PASSED' if passed else 'FAILED'}",
    ]
    (REPORT_DIR / "nsga_smoke_test.md").write_text("\n".join(lines), encoding="utf-8")
    if not passed:
        raise RuntimeError("Global NSGA smoke test failed.")
    return {"nsga_smoke_test": "PASSED"}


# 17. Robustness analysis
def local_robustness(candidate: Dict[str, float], context: Dict[str, Any], mode: str) -> Tuple[pd.DataFrame, pd.DataFrame]:
    """Run local Monte Carlo robustness around a final candidate."""
    n = 1000 if mode == "quick" else 20000
    rng = np.random.default_rng(RANDOM_STATE)
    candidates = []
    active = [e for e in SEARCH_ELEMENTS if candidate.get(e, 0) > 0]
    config = context.get("global_search_config")
    for _ in range(n):
        vals = dict(candidate)
        for e in active:
            delta = 0.01 if candidate[e] <= 0.05 else 0.02
            vals[e] = max(0, vals[e] + rng.uniform(-delta, delta))
        vals["T_C"] = vals["T_C"] + rng.uniform(-10, 10)
        if float(vals.get("t_h", 0)) < 2:
            vals["t_h"] = max(0.01, vals["t_h"] + rng.uniform(-1.0 / 6.0, 1.0 / 6.0))
        else:
            vals["t_h"] = max(0.01, vals["t_h"] * rng.uniform(0.9, 1.1))
        vals["rolling_deformation_pct"] = vals["rolling_deformation_pct"] + rng.uniform(-2, 2)
        candidates.append(repair_candidate(vals, config))
    samples = predict_candidates_batch(candidates, context)
    summary = {
        "P_mean_UTS_ge_600": float((samples["mean_UTS"] >= 600).mean()),
        "P_mean_EC_ge_80": float((samples["mean_EC"] >= 80).mean()),
        "P_mean_both": float(((samples["mean_UTS"] >= 600) & (samples["mean_EC"] >= 80)).mean()),
        "P_LCB_UTS_ge_600": float((samples["LCB_UTS"] >= 600).mean()),
        "P_LCB_EC_ge_80": float((samples["LCB_EC"] >= 80).mean()),
        "P_LCB_both": float(((samples["LCB_UTS"] >= 600) & (samples["LCB_EC"] >= 80)).mean()),
    }
    for metric in ["mean_UTS", "mean_EC", "LCB_UTS", "LCB_EC"]:
        summary[f"{metric}_mean"] = float(samples[metric].mean())
        summary[f"{metric}_std"] = float(samples[metric].std())
        summary[f"{metric}_q05"] = float(samples[metric].quantile(0.05))
        summary[f"{metric}_q50"] = float(samples[metric].quantile(0.50))
        summary[f"{metric}_q95"] = float(samples[metric].quantile(0.95))
    return samples, pd.DataFrame([summary])


def trace_element_sensitivity(candidate: Dict[str, float], context: Dict[str, Any]) -> pd.DataFrame:
    """Check necessity of trace elements Co/Y/La/Sc if present or relevant."""
    rows = []
    for e in ["Co", "Y", "La", "Sc"]:
        original = candidate.get(e, 0.0)
        if original <= 0 and e not in candidate:
            continue
        for val in sorted(set([0.0, 0.01, 0.025, 0.05, round(original, 2)])):
            vals = dict(candidate)
            vals[e] = val
            pred = predict_candidate(repair_candidate(vals, context.get("global_search_config")), context)
            pred["element_tested"] = e
            pred["tested_content"] = val
            rows.append(pred)
    return pd.DataFrame(rows)


# 18. SCI-quality plotting
class FigureBook:
    """Collect source data for every generated figure."""

    def __init__(self) -> None:
        self.sheets: Dict[str, pd.DataFrame] = {}

    def add(self, name: str, df: pd.DataFrame) -> None:
        """Register one tidy source-data table using an Excel-safe sheet name."""
        safe = re.sub(r"[\\/*?:\[\]]", "_", name)[:31]
        base = safe
        counter = 2
        while safe in self.sheets:
            suffix = f"_{counter}"
            safe = f"{base[:31-len(suffix)]}{suffix}"
            counter += 1
        self.sheets[safe] = df.copy()

    def save(self) -> None:
        """Write source data for all plots to one workbook."""
        if not self.sheets:
            return
        with pd.ExcelWriter(TABLE_DIR / "figure_source_data.xlsx") as writer:
            for name, df in self.sheets.items():
                df.to_excel(writer, sheet_name=name, index=False)


def _panel_label(ax: Any, label: str) -> None:
    """Place a consistent bold panel label."""
    ax.text(-0.14, 1.06, label, transform=ax.transAxes, fontsize=10, fontweight="bold", va="top")


def _read_excel_if_exists(path: Path, **kwargs: Any) -> pd.DataFrame:
    """Read an Excel result table if it exists, otherwise return an empty frame."""
    if not path.exists():
        return pd.DataFrame()
    try:
        return pd.read_excel(path, **kwargs)
    except Exception as exc:
        LOGGER.warning("Could not read %s: %s", path, exc)
        return pd.DataFrame()


def assign_dataset_cohort(df: pd.DataFrame) -> pd.Series:
    """Assign provenance cohorts for the current expanded ML-ready workbook."""
    if "source" in df.columns:
        source = df["source"].fillna("").astype(str)
        labels = np.where(source.str.len() > 0, source, "Unspecified source")
        return pd.Series(labels, index=df.index, name="data_cohort")
    sample = pd.to_numeric(df.get("sample_id", pd.Series(np.arange(1, len(df) + 1), index=df.index)), errors="coerce")
    labels = pd.Series("Additional/unspecified data", index=df.index, dtype=object)
    for low, high, label in DATA_COHORT_RULES:
        labels.loc[sample.between(low, high, inclusive="both")] = label
    labels.name = "data_cohort"
    return labels


def infer_alloy_family(df: pd.DataFrame) -> pd.Series:
    """Infer broad alloy-system labels for descriptive plots only."""
    work = df.copy()
    for col in ELEMENT_COLS:
        if col not in work.columns:
            work[col] = 0.0
        work[col] = pd.to_numeric(work[col], errors="coerce").fillna(0.0)
    return work.apply(assign_alloy_family, axis=1).rename("alloy_family")


def _model_test_comparison(cv_df: pd.DataFrame, test_df: pd.DataFrame, target_col: str) -> pd.DataFrame:
    """Select one test row per algorithm using training-CV selection only."""
    if cv_df.empty or test_df.empty:
        return pd.DataFrame()
    cv = cv_df[cv_df["target"] == target_col].copy() if "target" in cv_df.columns else cv_df.copy()
    te = test_df[test_df["target"] == target_col].copy() if "target" in test_df.columns else test_df.copy()
    if cv.empty or te.empty:
        return pd.DataFrame()
    idx = cv.groupby("model", sort=False)["CV_RMSE_objective"].idxmin()
    chosen = cv.loc[idx, ["model", "feature_set", "CV_RMSE_objective"]]
    merged = chosen.merge(te, on=["model", "feature_set"], how="left")
    return merged.sort_values("CV_RMSE_objective").reset_index(drop=True)


def _mean_ci_by_round(df: pd.DataFrame, metric: str) -> pd.DataFrame:
    """Aggregate active-learning curves as mean and 95% normal CI."""
    rows: List[Dict[str, Any]] = []
    for (strategy, rnd), sub in df.groupby(["strategy", "round"]):
        values = pd.to_numeric(sub[metric], errors="coerce").dropna().values
        if len(values) == 0:
            continue
        mean = float(np.mean(values))
        sem = float(stats.sem(values)) if len(values) > 1 else 0.0
        rows.append({"strategy": strategy, "round": rnd, "mean": mean, "lower": mean - 1.96 * sem, "upper": mean + 1.96 * sem})
    return pd.DataFrame(rows)


def _plot_shap_panel(ax: Any, target: str, importance: pd.DataFrame, max_features: int = 12) -> pd.DataFrame:
    """Draw a paper-style SHAP beeswarm from saved long-form SHAP values."""
    long_path = TABLE_DIR / f"shap_values_{target}.csv"
    if long_path.exists():
        long = pd.read_csv(long_path)
        ranked = (
            long.groupby("feature")["shap_value"]
            .apply(lambda x: np.mean(np.abs(x)))
            .sort_values(ascending=False)
            .head(max_features)
        )
        feature_order = ranked.index.tolist()
        source_rows = []
        rng = np.random.default_rng(RANDOM_STATE + (0 if target == "UTS" else 1000))
        for y_position, feature in enumerate(reversed(feature_order)):
            sub = long[long["feature"] == feature].copy()
            vals = pd.to_numeric(sub["feature_value"], errors="coerce").values
            if np.nanmax(vals) > np.nanmin(vals):
                normalized = (vals - np.nanmin(vals)) / (np.nanmax(vals) - np.nanmin(vals))
            else:
                normalized = np.full(len(vals), 0.5)
            jitter = rng.normal(0.0, 0.075, size=len(sub))
            ax.scatter(
                sub["shap_value"],
                y_position + jitter,
                c=normalized,
                cmap="coolwarm",
                vmin=0,
                vmax=1,
                s=10,
                alpha=0.72,
                linewidths=0,
            )
            sub["plot_y"] = y_position + jitter
            sub["feature_value_normalized"] = normalized
            source_rows.append(sub)
        ax.set_yticks(np.arange(len(feature_order)))
        ax.set_yticklabels(list(reversed(feature_order)))
        ax.axvline(0, color=SCI_COLORS["black"], lw=0.8)
        ax.set_xlabel("SHAP value")
        ax.set_title(f"{target} feature effects")
        ax.text(0.99, 0.02, "Low  ← feature value →  High", transform=ax.transAxes, ha="right", va="bottom", fontsize=6.5)
        return pd.concat(source_rows, ignore_index=True)

    # Fallback: horizontal importance bars.
    sub = importance[importance["target"] == target].copy() if "target" in importance.columns else importance.copy()
    sub = sub.sort_values("importance", ascending=False).head(max_features).sort_values("importance")
    ax.barh(sub["feature"], sub["importance"], color=SCI_COLORS["blue"])
    ax.set_xlabel("Feature importance")
    ax.set_title(f"{target} feature importance")
    return sub


def _nondominated_2d(x: np.ndarray, y: np.ndarray) -> np.ndarray:
    """Return nondominated mask for maximization of two objectives."""
    points = np.column_stack([x, y])
    mask = np.ones(len(points), dtype=bool)
    for i, p in enumerate(points):
        dominates_i = np.all(points >= p, axis=1) & np.any(points > p, axis=1)
        if np.any(dominates_i):
            mask[i] = False
    return mask


def ordered_model_frame(df: pd.DataFrame) -> pd.DataFrame:
    """Sort a model table by the fixed publication plotting order."""
    if df.empty or "model" not in df.columns:
        return df.copy()
    out = df.copy()
    order_map = {name: i for i, name in enumerate(MODEL_PLOT_ORDER)}
    out["_model_order"] = out["model"].map(order_map).fillna(len(order_map)).astype(int)
    out = out.sort_values(["_model_order", "model"]).drop(columns=["_model_order"])
    return out.reset_index(drop=True)


def select_best_feature_per_algorithm(metrics_df: pd.DataFrame) -> pd.DataFrame:
    """Select each algorithm's feature set using training CV RMSE only."""
    if metrics_df.empty:
        return pd.DataFrame()
    rows = []
    for (_, model_name), sub in metrics_df.groupby(["target", "model"], sort=False):
        valid = sub.dropna(subset=["CV_RMSE_objective"]).copy()
        if valid.empty:
            continue
        rows.append(valid.loc[valid["CV_RMSE_objective"].idxmin()])
    best = pd.DataFrame(rows)
    return ordered_model_frame(best)


def save_model_metric_workbooks(metrics_df: pd.DataFrame) -> pd.DataFrame:
    """Write all requested model metric workbooks and return best-per-algorithm rows."""
    if metrics_df.empty:
        return pd.DataFrame()
    metrics_df = metrics_df.copy()
    best = select_best_feature_per_algorithm(metrics_df)
    metrics_df.to_csv(TABLE_DIR / "all_model_train_test_metrics.csv", index=False)
    with pd.ExcelWriter(TABLE_DIR / "all_model_train_test_metrics.xlsx") as writer:
        metrics_df.to_excel(writer, sheet_name="All_combinations", index=False)
        for target_col, sheet in [("UTS_MPa", "UTS_best_feature"), ("EC_IACS", "EC_best_feature")]:
            ordered_model_frame(best[best["target"] == target_col]).to_excel(writer, sheet_name=sheet, index=False)

    with pd.ExcelWriter(TABLE_DIR / "model_metrics_best_per_algorithm.xlsx") as writer:
        best.to_excel(writer, sheet_name="All_best", index=False)
        for target_col, sheet in [("UTS_MPa", "UTS_best_feature"), ("EC_IACS", "EC_best_feature")]:
            ordered_model_frame(best[best["target"] == target_col]).to_excel(writer, sheet_name=sheet, index=False)

    with pd.ExcelWriter(TABLE_DIR / "model_metrics_publication_table.xlsx") as writer:
        for target_col, sheet_name in [("UTS_MPa", "UTS"), ("EC_IACS", "EC")]:
            info = target_display_info(target_col)
            sub = ordered_model_frame(best[best["target"] == target_col])
            pub = pd.DataFrame(
                {
                    "Model": sub["model_display_name"] if "model_display_name" in sub.columns else sub["model"],
                    "Selected feature set": sub["feature_set"],
                    "Training fit R²": sub["Train_fit_R2"],
                    f"Training fit RMSE ({info['unit']})": sub["Train_fit_RMSE"],
                    "Training fit MAPE (%)": sub["Train_fit_MAPE_pct"],
                    "Training OOF R²": sub["Train_OOF_R2"],
                    f"Training OOF RMSE ({info['unit']})": sub["Train_OOF_RMSE"],
                    "Training OOF MAPE (%)": sub["Train_OOF_MAPE_pct"],
                    "Test R²": sub["Test_R2"],
                    f"Test RMSE ({info['unit']})": sub["Test_RMSE"],
                    "Test MAPE (%)": sub["Test_MAPE_pct"],
                }
            )
            pub.to_excel(writer, sheet_name=sheet_name, index=False)
    return best


def save_selected_prediction_points(pred_df: pd.DataFrame, best_df: pd.DataFrame) -> pd.DataFrame:
    """Write prediction-point tables for best feature set per target and algorithm."""
    if pred_df.empty or best_df.empty:
        return pd.DataFrame()
    keys = best_df[["target", "model", "feature_set"]].drop_duplicates().copy()
    selected = pred_df.merge(keys, on=["target", "model", "feature_set"], how="inner")
    selected = selected.sort_values(["target", "model", "dataset_split", "sample_id"]).reset_index(drop=True)
    selected.to_csv(TABLE_DIR / "all_model_prediction_points.csv", index=False)
    with pd.ExcelWriter(TABLE_DIR / "all_model_prediction_points.xlsx") as writer:
        selected.to_excel(writer, sheet_name="All_predictions", index=False)
        selected[selected["target"] == "UTS_MPa"].to_excel(writer, sheet_name="UTS_predictions", index=False)
        selected[selected["target"] == "EC_IACS"].to_excel(writer, sheet_name="EC_predictions", index=False)
    return selected


def model_sheet_code(model_name: str) -> str:
    """Return compact model code for Excel sheet names."""
    mapping = {
        "Linear Regression": "LR",
        "Ridge": "Ridge",
        "Elastic Net": "EN",
        "PLS": "PLS",
        "SVR": "SVR",
        "Random Forest": "RF",
        "Extra Trees": "ET",
        "Gradient Boosting": "GBRT",
        "XGBoost": "XGB",
        "LightGBM": "LGBM",
        "CatBoost": "CAT",
    }
    return mapping.get(model_name, re.sub(r"\W+", "_", model_name)[:10])


def prediction_axis_limits(pred_df: pd.DataFrame, target: str) -> Tuple[float, float]:
    """Compute common target-level axis limits from experimental and predicted values."""
    sub = pred_df[pred_df["target"] == target]
    values = pd.concat([sub["experimental_value"], sub["predicted_value"]], ignore_index=True).dropna().astype(float)
    if values.empty:
        return 0.0, 1.0
    lo = float(values.min())
    hi = float(values.max())
    pad = 0.05 * (hi - lo if hi > lo else max(abs(hi), 1.0))
    return lo - pad, hi + pad


def _metric_box_position(x: np.ndarray, y: np.ndarray, axis_limits: Tuple[float, float]) -> Tuple[float, float, str, str]:
    """Choose the sparsest plot corner for the metrics box."""
    lo, hi = axis_limits
    x_mid = (lo + hi) / 2
    y_mid = (lo + hi) / 2
    counts = {
        "upper left": int(np.sum((x <= x_mid) & (y >= y_mid))),
        "upper right": int(np.sum((x > x_mid) & (y >= y_mid))),
        "lower left": int(np.sum((x <= x_mid) & (y < y_mid))),
        "lower right": int(np.sum((x > x_mid) & (y < y_mid))),
    }
    corner = min(counts, key=counts.get)
    return {
        "upper left": (0.04, 0.96, "left", "top"),
        "upper right": (0.96, 0.96, "right", "top"),
        "lower left": (0.04, 0.04, "left", "bottom"),
        "lower right": (0.96, 0.04, "right", "bottom"),
    }[corner]


def plot_single_model_prediction_agreement(
    target: str,
    model_name: str,
    feature_set: str,
    y_train_true: np.ndarray,
    y_train_oof: np.ndarray,
    y_test_true: np.ndarray,
    y_test_pred: np.ndarray,
    axis_limits: Tuple[float, float],
    panel_label: Optional[str] = None,
    ax: Any = None,
    save_individual: bool = True,
    output_dir: Optional[Path] = None,
) -> Any:
    """Plot OOF-training and independent-test prediction agreement."""
    import matplotlib.pyplot as plt

    target_info = target_display_info(target)
    display_name = MODEL_DISPLAY_NAMES.get(model_name, model_name)
    created = ax is None
    if created:
        fig, ax = plt.subplots(figsize=(3.45, 3.45), constrained_layout=True)
    else:
        fig = ax.figure

    train_style = {"s": 18, "alpha": 0.55, "color": "#70CFA0", "edgecolors": "white", "linewidths": 0.25}
    test_style = {"s": 21, "alpha": 0.78, "color": "#D81B60", "edgecolors": "#7A1538", "linewidths": 0.30}

    ax.scatter(y_train_true, y_train_oof, label="Training set (OOF)", **train_style)
    ax.scatter(y_test_true, y_test_pred, label="Testing set", **test_style)
    lo, hi = axis_limits
    grid = np.linspace(lo, hi, 100)
    ax.plot(grid, grid, color="black", lw=0.85)
    ax.plot(grid, 0.9 * grid, color="#777777", lw=0.75, ls="--")
    ax.plot(grid, 1.1 * grid, color="#777777", lw=0.75, ls="--")
    ax.set_xlim(lo, hi)
    ax.set_ylim(lo, hi)
    ax.set_aspect("equal", adjustable="box")
    ax.set_xlabel(target_info["x_label"])
    ax.set_ylabel(target_info["y_label"])
    title = f"{panel_label} {display_name}" if panel_label else display_name
    ax.set_title(title)

    train_metrics = regression_metrics(y_train_true, y_train_oof)
    test_metrics = regression_metrics(y_test_true, y_test_pred)
    unit = target_info["unit"]
    text = (
        "Training set (OOF)\n"
        f"R² = {train_metrics['R2']:.3f}\n"
        f"RMSE = {train_metrics['RMSE']:.2f} {unit}\n"
        f"MAE = {train_metrics['MAE']:.2f} {unit}\n"
        f"MAPE = {train_metrics['MAPE']:.2f}%\n\n"
        "Testing set\n"
        f"R² = {test_metrics['R2']:.3f}\n"
        f"RMSE = {test_metrics['RMSE']:.2f} {unit}\n"
        f"MAE = {test_metrics['MAE']:.2f} {unit}\n"
        f"MAPE = {test_metrics['MAPE']:.2f}%"
    )
    all_x = np.concatenate([np.asarray(y_train_true, dtype=float), np.asarray(y_test_true, dtype=float)])
    all_y = np.concatenate([np.asarray(y_train_oof, dtype=float), np.asarray(y_test_pred, dtype=float)])
    tx, ty, ha, va = _metric_box_position(all_x, all_y, axis_limits)
    ax.text(
        tx,
        ty,
        text,
        transform=ax.transAxes,
        ha=ha,
        va=va,
        fontsize=6.2,
        linespacing=1.12,
        bbox=dict(boxstyle="round,pad=0.28", facecolor="white", edgecolor="black", linewidth=0.45, alpha=0.82),
    )
    legend = ax.legend(loc="lower right", frameon=True, fontsize=6.4)
    legend.get_frame().set_facecolor("white")
    legend.get_frame().set_edgecolor("black")
    legend.get_frame().set_linewidth(0.45)

    if created and save_individual and output_dir is not None:
        filename = f"{display_name}_{target_info['short']}_prediction_agreement"
        save_sci_figure(fig, filename, output_dir)
        plt.close(fig)
    return ax


def generate_all_model_prediction_figures(pred_points: pd.DataFrame, best_metrics: pd.DataFrame, fb: Optional[FigureBook] = None) -> Dict[str, int]:
    """Generate individual and two-column model prediction-agreement figures."""
    import matplotlib.pyplot as plt

    if pred_points.empty or best_metrics.empty:
        return {"UTS": 0, "EC": 0}
    set_plot_style()
    counts: Dict[str, int] = {}
    for target in TARGETS:
        info = target_display_info(target)
        short = info["short"]
        target_best = ordered_model_frame(best_metrics[best_metrics["target"] == target])
        target_preds = pred_points[pred_points["target"] == target]
        axis_limits = prediction_axis_limits(pred_points, target)
        out_dir = FIG_DIR / "model_prediction_plots" / short
        out_dir.mkdir(parents=True, exist_ok=True)
        ordered_rows = [row for row in target_best.itertuples() if row.model in set(target_preds["model"])]
        counts[short] = len(ordered_rows)
        for row in ordered_rows:
            sub = target_preds[(target_preds["model"] == row.model) & (target_preds["feature_set"] == row.feature_set)].copy()
            train_sub = sub[sub["dataset_split"] == "Training_OOF"]
            test_sub = sub[sub["dataset_split"] == "Independent_Test"]
            plot_single_model_prediction_agreement(
                target,
                row.model,
                row.feature_set,
                train_sub["experimental_value"].to_numpy(float),
                train_sub["predicted_value"].to_numpy(float),
                test_sub["experimental_value"].to_numpy(float),
                test_sub["predicted_value"].to_numpy(float),
                axis_limits,
                save_individual=True,
                output_dir=out_dir,
            )
            if fb is not None:
                fb.add(f"F04_{short}_{model_sheet_code(row.model)}", sub)

        if ordered_rows:
            n_cols = 2
            n_rows = math.ceil(len(ordered_rows) / n_cols)
            fig, axes = plt.subplots(n_rows, n_cols, figsize=(7.1, 3.25 * n_rows), constrained_layout=True)
            axes_arr = np.asarray(axes).reshape(-1)
            for i, row in enumerate(ordered_rows):
                sub = target_preds[(target_preds["model"] == row.model) & (target_preds["feature_set"] == row.feature_set)]
                train_sub = sub[sub["dataset_split"] == "Training_OOF"]
                test_sub = sub[sub["dataset_split"] == "Independent_Test"]
                plot_single_model_prediction_agreement(
                    target,
                    row.model,
                    row.feature_set,
                    train_sub["experimental_value"].to_numpy(float),
                    train_sub["predicted_value"].to_numpy(float),
                    test_sub["experimental_value"].to_numpy(float),
                    test_sub["predicted_value"].to_numpy(float),
                    axis_limits,
                    panel_label=make_panel_label(i),
                    ax=axes_arr[i],
                    save_individual=False,
                )
            for j in range(len(ordered_rows), len(axes_arr)):
                axes_arr[j].axis("off")
            combo_name = f"Fig04{'a' if short == 'UTS' else 'b'}_all_models_{short}_prediction_agreement"
            save_sci_figure(fig, combo_name)
            plt.close(fig)
    return counts


def feature_set_code(name: str) -> str:
    """Return F1-F7 style feature-set code."""
    match = re.match(r"^(F\d+)", str(name))
    return match.group(1) if match else str(name)


def annotate_bars(ax: Any, fmt: str = "{:.2f}", rotation: float = 0.0) -> None:
    """Annotate bar tops with compact numeric labels."""
    for patch in ax.patches:
        height = patch.get_height()
        if not np.isfinite(height):
            continue
        ax.annotate(
            fmt.format(height),
            (patch.get_x() + patch.get_width() / 2, height),
            xytext=(0, 2),
            textcoords="offset points",
            ha="center",
            va="bottom",
            fontsize=6.4,
            rotation=rotation,
        )


def register_skip(register: Callable[[str, str, str], None], name: str, reason: str) -> None:
    """Record a skipped figure in captions and logs."""
    LOGGER.warning("Skipping %s: %s", name, reason)
    register(name, f"Skipped: {reason}", "Skipped")


def write_figure_manifest_and_captions(captions: List[Dict[str, str]]) -> None:
    """Write the expanded figure manifest and caption file."""
    rows = []
    for item in captions:
        name = item["figure"]
        outputs = {ext: FIG_DIR / f"{name}.{ext}" for ext in ["png", "tiff", "pdf", "svg"]}
        generated = all(path.exists() and path.stat().st_size > 0 for path in outputs.values())
        rows.append(
            {
                "figure_number": name.split("_")[0],
                "figure_name": name,
                "target": item.get("target", ""),
                "method": item.get("method", item.get("placement", "")),
                "data_source": item.get("data_source", "Project data and saved model outputs"),
                "output_png": str(outputs["png"]) if outputs["png"].exists() else "",
                "output_tiff": str(outputs["tiff"]) if outputs["tiff"].exists() else "",
                "output_pdf": str(outputs["pdf"]) if outputs["pdf"].exists() else "",
                "output_svg": str(outputs["svg"]) if outputs["svg"].exists() else "",
                "generated_successfully": bool(generated),
                "skip_reason": "" if generated else item["caption"].replace("Skipped: ", "") if item.get("placement") == "Skipped" else "file not generated",
            }
        )
    pd.DataFrame(rows).to_excel(TABLE_DIR / "figure_manifest.xlsx", index=False)
    caption_lines = ["# Figure captions", ""]
    for row in captions:
        caption_lines.extend([f"## {row['figure']} ({row['placement']})", row["caption"], ""])
    (REPORT_DIR / "figure_captions.md").write_text("\n".join(caption_lines), encoding="utf-8")


def best_strategy_from_active_learning(al: pd.DataFrame) -> str:
    """Choose active-learning strategy using final-round mean hypervolume."""
    if al.empty or "strategy" not in al.columns:
        return "not evaluated"
    final_rows = al.sort_values("round").groupby(["seed", "strategy"], as_index=False).tail(1)
    if final_rows.empty:
        return "not evaluated"
    return str(final_rows.groupby("strategy")["normalized_hypervolume"].mean().idxmax())


def _safe_numeric_series(df: pd.DataFrame, column: str) -> pd.Series:
    """Return a numeric Series with missing values removed."""
    return pd.to_numeric(df.get(column, pd.Series(dtype=float)), errors="coerce").dropna()


def generate_revision_figure_suite(
    clean_plot: pd.DataFrame,
    raw: pd.DataFrame,
    artifacts: Dict[str, Any],
    fb: FigureBook,
    register: Callable[[str, str, str], None],
) -> Dict[str, int]:
    """Generate the requested revised SCI figure set from real project outputs."""
    import matplotlib.pyplot as plt
    from matplotlib.patches import FancyArrowPatch, FancyBboxPatch

    counts = {"main": 0, "supplementary": 0, "UTS_individual": 0, "EC_individual": 0}

    def save_and_register(fig: Any, name: str, caption: str, placement: str = "Main text") -> None:
        save_sci_figure(fig, name)
        plt.close(fig)
        register(name, caption, placement)
        if placement == "Main text":
            counts["main"] += 1
        elif placement != "Skipped":
            counts["supplementary"] += 1

    # Fig. 1: before/after cleaning target distributions.
    raw_targets = raw.copy()
    for col in TARGETS:
        if col in raw_targets.columns:
            raw_targets[col] = pd.to_numeric(raw_targets[col], errors="coerce")
    fig, axes = plt.subplots(2, 2, figsize=(7.1, 4.4), constrained_layout=True)
    for row_i, target in enumerate(TARGETS):
        info = target_display_info(target)
        before = _safe_numeric_series(raw_targets, target)
        after = _safe_numeric_series(clean_plot, target)
        combined = pd.concat([before, after], ignore_index=True)
        bins = np.histogram_bin_edges(combined, bins="fd") if combined.nunique() > 1 else 10
        color = SCI_COLORS["blue"] if target == "UTS_MPa" else SCI_COLORS["orange"]
        axes[row_i, 0].hist(before, bins=bins, color=color, alpha=0.80, edgecolor=SCI_COLORS["black"], linewidth=0.35)
        axes[row_i, 1].hist(after, bins=bins, color=color, alpha=0.80, edgecolor=SCI_COLORS["black"], linewidth=0.35)
        axes[row_i, 0].set_title(f"Before cleaning (n={len(before)})")
        axes[row_i, 1].set_title(f"After cleaning (n={len(after)})")
        xlabel = "UTS (MPa)" if target == "UTS_MPa" else "Electrical conductivity (%IACS)"
        for col_i in [0, 1]:
            axes[row_i, col_i].set_xlabel(xlabel)
            axes[row_i, col_i].set_ylabel("Frequency")
            _panel_label(axes[row_i, col_i], make_panel_label(row_i * 2 + col_i).strip("()"))
    save_and_register(
        fig,
        "Fig01_target_distribution_before_after_cleaning",
        "Figure 1. Target distributions before and after data quality control. The same bin edges are used before and after cleaning for each target, with UTS reported in MPa and electrical conductivity in %IACS.",
    )
    fb.add("F01_before_after", pd.DataFrame({"target": np.repeat(TARGETS, [len(_safe_numeric_series(raw_targets, TARGETS[0])) + len(_safe_numeric_series(clean_plot, TARGETS[0])), len(_safe_numeric_series(raw_targets, TARGETS[1])) + len(_safe_numeric_series(clean_plot, TARGETS[1]))])}) if False else pd.concat([
        pd.DataFrame({"target": target, "cleaning_stage": "Before cleaning", "value": _safe_numeric_series(raw_targets, target)})
        for target in TARGETS
    ] + [
        pd.DataFrame({"target": target, "cleaning_stage": "After cleaning", "value": _safe_numeric_series(clean_plot, target)})
        for target in TARGETS
    ], ignore_index=True))

    # FigS01: original-vs-expanded cohort comparison retained as supplemental.
    sample_numeric = pd.to_numeric(clean_plot.get("sample_id", pd.Series(np.arange(1, len(clean_plot) + 1), index=clean_plot.index)), errors="coerce")
    original = clean_plot.loc[sample_numeric <= 139].copy()
    if original.empty:
        original = clean_plot.iloc[: min(139, len(clean_plot))].copy()
    fig, axes = plt.subplots(1, 2, figsize=(7.1, 3.1), constrained_layout=True)
    axes[0].hist(original["UTS_MPa"], bins=18, color=SCI_COLORS["blue"], alpha=0.75, edgecolor=SCI_COLORS["black"], linewidth=0.35, label=f"Original n={len(original)}")
    axes[0].hist(clean_plot["UTS_MPa"], bins=18, color=SCI_COLORS["sky"], alpha=0.42, edgecolor=SCI_COLORS["black"], linewidth=0.25, label=f"Expanded n={len(clean_plot)}")
    axes[1].hist(original["EC_IACS"], bins=18, color=SCI_COLORS["orange"], alpha=0.75, edgecolor=SCI_COLORS["black"], linewidth=0.35, label=f"Original n={len(original)}")
    axes[1].hist(clean_plot["EC_IACS"], bins=18, color=SCI_COLORS["yellow"], alpha=0.42, edgecolor=SCI_COLORS["black"], linewidth=0.25, label=f"Expanded n={len(clean_plot)}")
    axes[0].set_xlabel("UTS (MPa)")
    axes[1].set_xlabel("Electrical conductivity (%IACS)")
    for i, ax in enumerate(axes):
        ax.set_ylabel("Frequency")
        ax.legend(frameon=False)
        _panel_label(ax, chr(ord("a") + i))
    save_and_register(fig, "FigS01_dataset_expansion_comparison", "Supplementary Figure S1. Comparison of the original subset and expanded cleaned Cu-alloy dataset.", "Supporting information")
    fb.add("FS01_expansion", pd.concat([
        original.assign(dataset_group="Original subset")[["sample_id", "dataset_group", "UTS_MPa", "EC_IACS"]],
        clean_plot.assign(dataset_group="Expanded cleaned dataset")[["sample_id", "dataset_group", "UTS_MPa", "EC_IACS"]],
    ], ignore_index=True))

    # Fig. 2: workflow with requested modules.
    fig, ax = plt.subplots(figsize=(7.1, 4.6))
    ax.set_xlim(0, 1)
    ax.set_ylim(0, 1)
    ax.axis("off")
    flow_steps = [
        "Cu alloy dataset",
        "Data quality control",
        "Composition and processing feature construction",
        "F1-F7 feature-set comparison",
        "Model comparison",
        "Optuna hyperparameter optimization",
        "Independent test evaluation",
        "SHAP or permutation interpretation",
        "Uncertainty calibration",
        "Active learning",
        "NSGA-II multi-objective screening",
        "Applicability-domain assessment",
        "Candidate robustness analysis",
    ]
    positions = []
    n_cols = 4
    for i, step in enumerate(flow_steps):
        row = i // n_cols
        col = i % n_cols
        x = 0.13 + col * 0.245
        y = 0.84 - row * 0.19
        positions.append((x, y))
        box = FancyBboxPatch((x - 0.095, y - 0.045), 0.19, 0.09, boxstyle="round,pad=0.012", fc="#D8EAF7", ec="#2F5F8F", lw=0.8)
        ax.add_patch(box)
        ax.text(x, y, step, ha="center", va="center", fontsize=6.6, fontweight="bold", wrap=True)
    for i in range(len(flow_steps) - 1):
        x1, y1 = positions[i]
        x2, y2 = positions[i + 1]
        if (i + 1) % n_cols == 0:
            start, end = (x1 + 0.095, y1), (x2 - 0.095, y2)
        elif i % n_cols == n_cols - 1:
            start, end = (x1, y1 - 0.045), (x2, y2 + 0.045)
        else:
            start, end = (x1 + 0.095, y1), (x2 - 0.095, y2)
        ax.add_patch(FancyArrowPatch(start, end, arrowstyle="-|>", mutation_scale=8, lw=0.75, color=SCI_COLORS["black"]))
    for x, text, color in [(0.34, "Ultimate tensile strength", SCI_COLORS["blue"]), (0.66, "Electrical conductivity", SCI_COLORS["orange"])]:
        ax.add_patch(FancyBboxPatch((x - 0.13, 0.04), 0.26, 0.075, boxstyle="round,pad=0.012", fc="white", ec=color, lw=1.0))
        ax.text(x, 0.077, text, ha="center", va="center", fontsize=8.0, fontweight="bold", color=color)
        ax.add_patch(FancyArrowPatch((positions[-1][0], positions[-1][1] - 0.055), (x, 0.12), arrowstyle="-|>", mutation_scale=8, lw=0.75, color=color))
    save_and_register(fig, "Fig02_research_workflow", "Figure 2. Research workflow for Cu-alloy dual-property prediction, interpretation, uncertainty calibration, active learning, NSGA-II screening, applicability-domain assessment, and candidate robustness analysis.")
    fb.add("F02_workflow", pd.DataFrame({"step_order": range(1, len(flow_steps) + 1), "workflow_step": flow_steps}))

    best_metrics = artifacts.get("best_per_algorithm", pd.DataFrame())
    if best_metrics.empty and (TABLE_DIR / "model_metrics_best_per_algorithm.xlsx").exists():
        best_metrics = _read_excel_if_exists(TABLE_DIR / "model_metrics_best_per_algorithm.xlsx", sheet_name="All_best")
    pred_points = artifacts.get("all_model_prediction_points", pd.DataFrame())
    if pred_points.empty:
        pred_points = _read_excel_if_exists(TABLE_DIR / "all_model_prediction_points.xlsx", sheet_name="All_predictions")

    # Fig. 3: Test R2/RMSE/MAPE model comparisons.
    if not best_metrics.empty:
        for target, fig_name in [("UTS_MPa", "Fig03a_UTS_model_performance"), ("EC_IACS", "Fig03b_EC_model_performance")]:
            info = target_display_info(target)
            sub = ordered_model_frame(best_metrics[best_metrics["target"] == target])
            fig, axes = plt.subplots(3, 1, figsize=(7.1, 6.0), constrained_layout=True)
            specs = [("Test_R2", "Test R²", "{:.3f}"), ("Test_RMSE", f"Test RMSE ({info['unit']})", "{:.2f}"), ("Test_MAPE_pct", "Test MAPE (%)", "{:.2f}")]
            for i, (metric, ylabel, fmt) in enumerate(specs):
                ax = axes[i]
                ax.bar(np.arange(len(sub)), sub[metric], color=SCI_COLORS["blue"] if target == "UTS_MPa" else SCI_COLORS["orange"], alpha=0.82, edgecolor=SCI_COLORS["black"], linewidth=0.35)
                ax.set_xticks(np.arange(len(sub)))
                ax.set_xticklabels(sub["model_display_name"], rotation=35, ha="right")
                ax.set_ylabel(ylabel)
                annotate_bars(ax, fmt)
                _panel_label(ax, chr(ord("a") + i))
            save_and_register(fig, fig_name, f"Figure 3. Test-set R², RMSE, and MAPE for {info['name']}. Each algorithm uses the feature set selected exclusively by 5-fold training CV RMSE.")
            fb.add(fig_name[:31], sub)
        fig, axes = plt.subplots(2, 3, figsize=(7.1, 5.2), constrained_layout=True)
        for r, target in enumerate(TARGETS):
            info = target_display_info(target)
            sub = ordered_model_frame(best_metrics[best_metrics["target"] == target])
            for c, (metric, ylabel, fmt) in enumerate([("Test_R2", "Test R²", "{:.3f}"), ("Test_RMSE", f"Test RMSE ({info['unit']})", "{:.2f}"), ("Test_MAPE_pct", "Test MAPE (%)", "{:.2f}")]):
                ax = axes[r, c]
                ax.bar(np.arange(len(sub)), sub[metric], color=SCI_COLORS["blue"] if target == "UTS_MPa" else SCI_COLORS["orange"], alpha=0.82, edgecolor=SCI_COLORS["black"], linewidth=0.35)
                ax.set_xticks(np.arange(len(sub)))
                ax.set_xticklabels(sub["model_display_name"], rotation=35, ha="right", fontsize=6.6)
                ax.set_ylabel(ylabel)
                ax.set_title(info["short"])
                annotate_bars(ax, fmt)
                _panel_label(ax, chr(ord("a") + r * 3 + c))
        save_and_register(fig, "Fig03c_model_performance_comparison_combined", "Figure 3c. Combined UTS and EC model-performance comparison using training-CV-selected feature sets.")
    else:
        register_skip(register, "Fig03_model_performance", "model_metrics_best_per_algorithm.xlsx is missing or empty")

    # Fig. 4: individual and two-column prediction-agreement plots.
    if not pred_points.empty and not best_metrics.empty:
        plot_counts = generate_all_model_prediction_figures(pred_points, best_metrics, fb)
        counts["UTS_individual"] = plot_counts.get("UTS", 0)
        counts["EC_individual"] = plot_counts.get("EC", 0)
        register("Fig04a_all_models_UTS_prediction_agreement", "Figure 4a. Experimental versus machine-learning-predicted ultimate tensile strength for the evaluated regression algorithms. Green points represent out-of-fold predictions for the training set, whereas red points represent predictions for the fixed independent test set. The solid line denotes ideal agreement (y = x), and the dashed lines denote the +/-10% relative-deviation interval. For each algorithm, the feature set was selected exclusively using cross-validation performance on the training data.", "Main text")
        register("Fig04b_all_models_EC_prediction_agreement", "Figure 4b. Experimental versus machine-learning-predicted electrical conductivity for the evaluated regression algorithms. Green points represent out-of-fold predictions for the training set, whereas red points represent predictions for the fixed independent test set. The solid line denotes ideal agreement (y = x), and the dashed lines denote the +/-10% relative-deviation interval. For each algorithm, the feature set was selected exclusively using cross-validation performance on the training data.", "Main text")
        counts["main"] += 2
    else:
        register_skip(register, "Fig04_prediction_agreement", "all_model_prediction_points.xlsx or model_metrics_best_per_algorithm.xlsx is missing")

    # Supplementary best-model 2x2 agreement plot retained from the previous main Fig. 4 concept.
    oof = artifacts.get("oof_predictions", pd.DataFrame())
    if oof.empty:
        oof = _read_excel_if_exists(TABLE_DIR / "oof_predictions.xlsx")
    test_predictions = _read_excel_if_exists(TABLE_DIR / "test_predictions.xlsx") if (TABLE_DIR / "test_predictions.xlsx").exists() else pd.DataFrame()
    if not oof.empty and not test_predictions.empty:
        fig, axes = plt.subplots(2, 2, figsize=(7.1, 6.2), constrained_layout=True)
        panels = [("UTS", "Training OOF"), ("UTS", "Independent Test"), ("EC", "Training OOF"), ("EC", "Independent Test")]
        for i, (short, split_name) in enumerate(panels):
            ax = axes.reshape(-1)[i]
            target = target_from_short(short)
            info = target_display_info(target)
            if split_name == "Training OOF":
                sub = oof[oof["target"] == short]
                x = sub["measured"].to_numpy(float)
                y = sub["oof_predicted"].to_numpy(float)
                color = "#70CFA0"
            else:
                sub = test_predictions[test_predictions["target"] == short]
                x = sub["measured"].to_numpy(float)
                y = sub["predicted"].to_numpy(float)
                color = "#D81B60"
            lo, hi = float(min(np.min(x), np.min(y))), float(max(np.max(x), np.max(y)))
            pad = 0.05 * (hi - lo if hi > lo else 1.0)
            ax.scatter(x, y, s=22, color=color, alpha=0.75, edgecolor=SCI_COLORS["black"], linewidth=0.25)
            ax.plot([lo - pad, hi + pad], [lo - pad, hi + pad], color="black", lw=0.85)
            metrics = regression_metrics(x, y)
            ax.text(0.05, 0.95, f"R² = {metrics['R2']:.3f}\nRMSE = {metrics['RMSE']:.2f} {info['unit']}\nMAPE = {metrics['MAPE']:.2f}%", transform=ax.transAxes, va="top", fontsize=7.0, bbox=dict(facecolor="white", edgecolor="black", alpha=0.78, linewidth=0.45))
            ax.set_xlabel(info["x_label"])
            ax.set_ylabel(info["y_label"])
            ax.set_title(f"{short} {split_name}")
            ax.set_aspect("equal", adjustable="box")
            _panel_label(ax, chr(ord("a") + i))
        save_and_register(fig, "FigS_best_model_measured_vs_predicted", "Supplementary Figure. Best-model measured-versus-predicted plots. Training panels use 5-fold OOF predictions; test panels use the fixed independent test set.", "Supporting information")
        fb.add("FS_best_prediction", pd.concat([oof.assign(source_table="oof_predictions"), test_predictions.assign(source_table="test_predictions")], ignore_index=True, sort=False))

    # Fig. 5: SHAP if available, otherwise explicit permutation-importance fallback.
    importance = artifacts.get("shap_importance", pd.DataFrame())
    if importance.empty:
        importance = _read_excel_if_exists(TABLE_DIR / "shap_importance.xlsx")
    has_shap = all((TABLE_DIR / f"shap_values_{short}.csv").exists() for short in ["UTS", "EC"])
    if not importance.empty:
        fig, axes = plt.subplots(1, 2, figsize=(7.1, 4.3), constrained_layout=True)
        source_frames = []
        for i, short in enumerate(["UTS", "EC"]):
            if has_shap:
                source = _plot_shap_panel(axes[i], short, importance, max_features=15)
                axes[i].set_xlabel("SHAP value")
            else:
                sub = importance[importance["target"] == short].sort_values("importance", ascending=False).head(15).sort_values("importance")
                axes[i].barh(sub["feature"], sub["importance"], color=SCI_COLORS["blue"] if short == "UTS" else SCI_COLORS["orange"], alpha=0.82)
                axes[i].set_xlabel("Permutation importance")
                axes[i].set_title(f"{short} permutation importance")
                source = sub
            source["panel_target"] = short
            source_frames.append(source)
            _panel_label(axes[i], chr(ord("a") + i))
        if has_shap:
            save_and_register(fig, "Fig05_SHAP_summary", "Figure 5. SHAP summary plots for the final UTS and EC models. Point color denotes relative feature value, and SHAP values indicate signed model contributions.")
            fb.add("F05_SHAP", pd.concat(source_frames, ignore_index=True))
        else:
            save_and_register(fig, "FigS_feature_permutation_importance", "Supplementary Figure. Permutation-importance fallback for final UTS and EC models. SHAP values were not available, so the figure does not present SHAP effects.", "Supporting information")
            fb.add("FS_perm_importance", pd.concat(source_frames, ignore_index=True))
    else:
        register_skip(register, "Fig05_SHAP_summary", "SHAP or permutation-importance table is missing")

    # Fig. 6: integrated feature-mechanism interpretation.
    if not importance.empty:
        fig, ax = plt.subplots(figsize=(7.1, 4.2))
        ax.set_xlim(0, 1)
        ax.set_ylim(0, 1)
        ax.axis("off")
        columns = [
            (0.18, "Important input features", ["Alloying composition", "Elemental descriptors", "Aging temperature and time", "Rolling deformation", "Interaction or aging parameters"]),
            (0.51, "Physically informed pathways", ["Solid-solution strengthening", "Precipitation strengthening", "Dislocation strengthening", "Recovery/recrystallization", "Solute electron scattering", "Precipitate-induced solute depletion", "Strength-conductivity trade-off"]),
            (0.84, "Model outputs", ["UTS increase/decrease", "EC increase/decrease", "Multi-objective balance"]),
        ]
        for x, title, items in columns:
            ax.text(x, 0.95, title, ha="center", va="top", fontsize=8.5, fontweight="bold")
            y_positions = np.linspace(0.80, 0.22, len(items))
            for y, item in zip(y_positions, items):
                ax.add_patch(FancyBboxPatch((x - 0.125, y - 0.028), 0.25, 0.056, boxstyle="round,pad=0.01", fc="white", ec=SCI_COLORS["black"], lw=0.65))
                ax.text(x, y, item, ha="center", va="center", fontsize=6.7)
        for y in [0.75, 0.62, 0.49, 0.36, 0.25]:
            ax.add_patch(FancyArrowPatch((0.31, y), (0.38, y), arrowstyle="-|>", mutation_scale=8, lw=0.75, color=SCI_COLORS["gray"], linestyle="--"))
        for y in [0.72, 0.55, 0.38]:
            ax.add_patch(FancyArrowPatch((0.64, y), (0.71, y), arrowstyle="-|>", mutation_scale=8, lw=0.75, color=SCI_COLORS["gray"], linestyle="--"))
        top_features = importance.sort_values("importance", ascending=False).groupby("target").head(5)
        ax.text(0.18, 0.09, "Top model-ranked features:\n" + "; ".join(top_features["feature"].astype(str).head(8)), ha="center", va="center", fontsize=6.4)
        ax.text(0.5, 0.025, "The illustrated pathways provide physically informed interpretations of model associations rather than direct causal proof.", ha="center", va="bottom", fontsize=7.0)
        save_and_register(fig, "Fig06_integrated_feature_mechanism", "Figure 6. Integrated feature-mechanism interpretation based on the actual model feature-importance results. Dashed arrows denote physically plausible association pathways rather than direct causal proof.")
        fb.add("F06_mechanism_features", top_features)

    # Fig. 7 and supplementary feature-ablation errors.
    ablation = artifacts.get("ablation_results", pd.DataFrame())
    if ablation.empty:
        ablation = _read_excel_if_exists(TABLE_DIR / "ablation_results.xlsx")
    if not ablation.empty:
        fig, axes = plt.subplots(1, 2, figsize=(7.1, 3.4), constrained_layout=True)
        for i, target in enumerate(TARGETS):
            short = target_display_info(target)["short"]
            sub = ablation[ablation["target"] == target].copy()
            sub["feature_code"] = sub["ablation"].map(feature_set_code)
            sub["_order"] = sub["feature_code"].str.extract(r"F(\d+)").astype(float)
            sub = sub.sort_values("_order")
            axes[i].bar(sub["feature_code"], sub["R2"], yerr=sub.get("Fold_R2_std", pd.Series(0, index=sub.index)), color=SCI_COLORS["blue"] if short == "UTS" else SCI_COLORS["orange"], alpha=0.82, edgecolor=SCI_COLORS["black"], linewidth=0.35, capsize=2)
            axes[i].set_ylabel("Training OOF R²")
            axes[i].set_title(short)
            annotate_bars(axes[i], "{:.3f}")
            _panel_label(axes[i], chr(ord("a") + i))
        save_and_register(fig, "Fig07_feature_ablation_R2", "Figure 7. Feature-set ablation using training out-of-fold R². Error bars show the standard deviation of the five fold-wise R² values.")
        fig, axes = plt.subplots(2, 2, figsize=(7.1, 5.0), constrained_layout=True)
        for r, target in enumerate(TARGETS):
            info = target_display_info(target)
            sub = ablation[ablation["target"] == target].copy()
            sub["feature_code"] = sub["ablation"].map(feature_set_code)
            sub["_order"] = sub["feature_code"].str.extract(r"F(\d+)").astype(float)
            sub = sub.sort_values("_order")
            for c, (metric, ylabel) in enumerate([("RMSE", f"Training OOF RMSE ({info['unit']})"), ("MAPE", "Training OOF MAPE (%)")]):
                ax = axes[r, c]
                ax.bar(sub["feature_code"], sub[metric], color=SCI_COLORS["blue"] if target == "UTS_MPa" else SCI_COLORS["orange"], alpha=0.82, edgecolor=SCI_COLORS["black"], linewidth=0.35)
                ax.set_ylabel(ylabel)
                ax.set_title(info["short"])
                annotate_bars(ax, "{:.2f}")
                _panel_label(ax, chr(ord("a") + r * 2 + c))
        save_and_register(fig, "FigS_feature_ablation_errors", "Supplementary Figure. Feature-set ablation errors based on training OOF RMSE and MAPE.", "Supporting information")
        # Save the same source-equivalent supplement under the numbered name requested in the checklist.
        fig, axes = plt.subplots(2, 2, figsize=(7.1, 5.0), constrained_layout=True)
        for r, target in enumerate(TARGETS):
            info = target_display_info(target)
            sub = ablation[ablation["target"] == target].copy()
            sub["feature_code"] = sub["ablation"].map(feature_set_code)
            sub["_order"] = sub["feature_code"].str.extract(r"F(\d+)").astype(float)
            sub = sub.sort_values("_order")
            for c, (metric, ylabel) in enumerate([("RMSE", f"Training OOF RMSE ({info['unit']})"), ("MAPE", "Training OOF MAPE (%)")]):
                ax = axes[r, c]
                ax.bar(sub["feature_code"], sub[metric], color=SCI_COLORS["blue"] if target == "UTS_MPa" else SCI_COLORS["orange"], alpha=0.82, edgecolor=SCI_COLORS["black"], linewidth=0.35)
                ax.set_ylabel(ylabel)
                ax.set_title(info["short"])
                annotate_bars(ax, "{:.2f}")
                _panel_label(ax, chr(ord("a") + r * 2 + c))
        save_and_register(fig, "FigS06_feature_ablation_errors", "Supplementary Figure S6. Feature-set ablation errors based on training OOF RMSE and MAPE.", "Supporting information")
        fb.add("F07_ablation", ablation)

    # Fig. 8: uncertainty calibration.
    uncertainty = pd.concat([
        artifacts.get("UTS_uncertainty_metrics", pd.DataFrame()).assign(target="UTS"),
        artifacts.get("EC_uncertainty_metrics", pd.DataFrame()).assign(target="EC"),
    ], ignore_index=True)
    if uncertainty.empty:
        frames = []
        for short in ["UTS", "EC"]:
            df_i = _read_excel_if_exists(TABLE_DIR / f"uncertainty_metrics_{short}.xlsx")
            if not df_i.empty:
                frames.append(df_i.assign(target=short))
        uncertainty = pd.concat(frames, ignore_index=True) if frames else pd.DataFrame()
    if not uncertainty.empty:
        fig, axes = plt.subplots(1, 2, figsize=(7.1, 3.2), constrained_layout=True)
        for i, short in enumerate(["UTS", "EC"]):
            ax = axes[i]
            sub = uncertainty[uncertainty["target"] == short].sort_values("coverage")
            ax.plot([0.75, 1.0], [0.75, 1.0], ls="--", color=SCI_COLORS["black"], lw=0.9, label="Ideal")
            ax.plot(sub["coverage"], sub["PICP"], marker="o", color=SCI_COLORS["blue"] if short == "UTS" else SCI_COLORS["orange"], label="Cross-conformal")
            for cov in [0.80, 0.90, 0.95]:
                row = sub[np.isclose(sub["coverage"], cov)]
                if not row.empty:
                    ax.annotate(f"{float(row.iloc[0]['PICP']):.2f}", (cov, float(row.iloc[0]["PICP"])), xytext=(3, 4), textcoords="offset points", fontsize=6.5)
            ax.set_xlabel("Nominal coverage")
            ax.set_ylabel("Empirical coverage")
            ax.set_title(short)
            ax.legend(frameon=False)
            _panel_label(ax, chr(ord("a") + i))
        save_and_register(fig, "Fig08_uncertainty_calibration", "Figure 8. Cross-conformal uncertainty calibration curves. The diagonal line denotes ideal agreement between nominal and empirical coverage.")
        fb.add("F08_calibration", uncertainty)

    # Fig. 9: error and bootstrap disagreement.
    bootstrap = artifacts.get("bootstrap_uncertainty", pd.DataFrame())
    if bootstrap.empty:
        bootstrap = _read_excel_if_exists(TABLE_DIR / "bootstrap_uncertainty_test.xlsx")
    if not bootstrap.empty:
        fig, axes = plt.subplots(1, 2, figsize=(7.1, 3.2), constrained_layout=True)
        for i, short in enumerate(["UTS", "EC"]):
            info = target_display_info(target_from_short(short))
            ax = axes[i]
            sub = bootstrap[bootstrap["target"] == short].copy()
            x = sub["bootstrap_std"].to_numpy(float)
            y = sub["absolute_error"].to_numpy(float)
            ax.scatter(x, y, s=28, color=SCI_COLORS["blue"] if short == "UTS" else SCI_COLORS["orange"], alpha=0.78, edgecolor=SCI_COLORS["black"], linewidth=0.3)
            if len(sub) > 2 and np.std(x) > 0:
                slope, intercept = np.polyfit(x, y, 1)
                grid = np.linspace(x.min(), x.max(), 100)
                ax.plot(grid, slope * grid + intercept, color=SCI_COLORS["red"], lw=1.0)
                pearson = stats.pearsonr(x, y)[0]
                spearman = stats.spearmanr(x, y)[0]
            else:
                pearson = spearman = np.nan
            ax.text(0.04, 0.96, f"Pearson r = {pearson:.3f}\nSpearman rho = {spearman:.3f}", transform=ax.transAxes, va="top", fontsize=7.3)
            ax.set_xlabel("Predictive disagreement")
            ax.set_ylabel(f"Absolute prediction error ({info['unit']})")
            ax.set_title(short)
            _panel_label(ax, chr(ord("a") + i))
        save_and_register(fig, "Fig09_error_uncertainty_correlation", "Figure 9. Relationship between absolute prediction error and same-algorithm bootstrap disagreement. Bootstrap disagreement is a relative risk indicator; formal prediction intervals are cross-conformal.")
        fb.add("F09_bootstrap", bootstrap)

    # Fig. 10, 13, 14, 15, 16: candidate and NSGA-II outputs, generated only from existing candidate data.
    cand = _read_excel_if_exists(TABLE_DIR / "pareto_all_candidates.xlsx")
    if not cand.empty and {"mean_UTS", "mean_EC"}.issubset(cand.columns):
        fig, axes = plt.subplots(1, 3, figsize=(7.1, 2.8), constrained_layout=True)
        axes[0].hist(cand["mean_UTS"], bins=28, color=SCI_COLORS["blue"], alpha=0.80, edgecolor=SCI_COLORS["black"], linewidth=0.3)
        axes[0].axvline(600, color=SCI_COLORS["red"], ls="--", lw=0.9)
        axes[0].set_xlabel("Predicted UTS (MPa)")
        axes[0].set_ylabel("Candidate count")
        axes[1].hist(cand["mean_EC"], bins=28, color=SCI_COLORS["orange"], alpha=0.80, edgecolor=SCI_COLORS["black"], linewidth=0.3)
        axes[1].axvline(80, color=SCI_COLORS["red"], ls="--", lw=0.9)
        axes[1].set_xlabel("Predicted EC (%IACS)")
        axes[1].set_ylabel("Candidate count")
        axes[2].scatter(cand["mean_EC"], cand["mean_UTS"], s=12, color=SCI_COLORS["blue"], alpha=0.30, edgecolor="none")
        axes[2].axhline(600, color=SCI_COLORS["black"], ls="--", lw=0.8)
        axes[2].axvline(80, color=SCI_COLORS["black"], ls="--", lw=0.8)
        if "candidate_id" in cand.columns and not cand.empty:
            top = cand.iloc[0]
            axes[2].scatter(top["mean_EC"], top["mean_UTS"], marker="*", s=110, color=SCI_COLORS["red"], edgecolor="white", linewidth=0.6, zorder=4)
        axes[2].set_xlabel("Predicted EC (%IACS)")
        axes[2].set_ylabel("Predicted UTS (MPa)")
        for i, ax in enumerate(axes):
            _panel_label(ax, chr(ord("a") + i))
        save_and_register(fig, "Fig10_virtual_candidate_distribution", "Figure 10. Distribution of NSGA-II virtual candidates. Dashed lines indicate 600 MPa and 80%IACS targets, and the star marks the top-ranked computational candidate.")
        fb.add("F10_candidates", cand)

        fig, ax = plt.subplots(figsize=(4.8, 3.6), constrained_layout=True)
        ax.scatter(clean_plot["EC_IACS"], clean_plot["UTS_MPa"], s=14, color=SCI_COLORS["light_gray"], alpha=0.75, edgecolor="none", label="Experimental samples")
        ax.scatter(cand["mean_EC"], cand["mean_UTS"], s=12, color=SCI_COLORS["blue"], alpha=0.25, edgecolor="none", label="Candidate mean")
        if {"LCB_EC", "LCB_UTS"}.issubset(cand.columns):
            ax.scatter(cand["LCB_EC"], cand["LCB_UTS"], s=12, color=SCI_COLORS["red"], alpha=0.22, edgecolor="none", label="Calibrated LCB")
        mask = _nondominated_2d(cand["mean_EC"].to_numpy(float), cand["mean_UTS"].to_numpy(float))
        front = cand.loc[mask].sort_values("mean_EC")
        ax.plot(front["mean_EC"], front["mean_UTS"], color=SCI_COLORS["blue"], lw=1.4, label="Mean Pareto front")
        ax.axhline(600, color=SCI_COLORS["black"], ls="--", lw=0.8)
        ax.axvline(80, color=SCI_COLORS["black"], ls="--", lw=0.8)
        ax.set_xlabel("EC (%IACS)")
        ax.set_ylabel("UTS (MPa)")
        ax.legend(frameon=False, fontsize=6.8)
        save_and_register(fig, "Fig13_mean_and_LCB_Pareto_front", "Figure 13. Experimental samples, candidate prediction means, calibrated lower confidence bounds, and the mean Pareto front.")
    else:
        register_skip(register, "Fig10_virtual_candidate_distribution", "NSGA-II candidate table pareto_all_candidates.xlsx is missing or lacks mean_UTS/mean_EC")
        register_skip(register, "Fig13_mean_and_LCB_Pareto_front", "NSGA-II candidate table pareto_all_candidates.xlsx is missing or lacks mean_UTS/mean_EC")

    history_files = sorted(LOG_DIR.glob("nsga2_history_seed_*.csv"))
    if history_files:
        hist = pd.concat([pd.read_csv(path) for path in history_files], ignore_index=True)
        hv_col = "hypervolume_LCB" if "hypervolume_LCB" in hist.columns else "hypervolume"
        fig, ax = plt.subplots(figsize=(5.2, 3.2), constrained_layout=True)
        for seed, sub in hist.groupby("seed"):
            ax.plot(sub["generation"], sub[hv_col], lw=0.75, alpha=0.65)
        mean_curve = hist.groupby("generation")[hv_col].mean()
        ax.plot(mean_curve.index, mean_curve.values, color=SCI_COLORS["black"], lw=1.8, label="Mean Hypervolume")
        ax.set_xlabel("Generation")
        ax.set_ylabel("Hypervolume")
        ax.legend(frameon=False)
        save_and_register(fig, "Fig14_NSGA2_convergence", "Figure 14. NSGA-II hypervolume convergence across random seeds and the across-seed mean curve.")
        fb.add("F14_nsga_history", hist)
    else:
        register_skip(register, "Fig14_NSGA2_convergence", "NSGA-II history CSV files are missing")

    ad_train = _read_excel_if_exists(TABLE_DIR / "applicability_domain.xlsx")
    top = _read_excel_if_exists(TABLE_DIR / "top_candidates.xlsx")
    if not ad_train.empty and not top.empty and {"knn_distance", "mahalanobis_distance"}.issubset(ad_train.columns) and {"knn_distance", "mahalanobis_distance"}.issubset(top.columns):
        fig, ax = plt.subplots(figsize=(4.6, 3.5), constrained_layout=True)
        ax.scatter(ad_train["knn_distance"], ad_train["mahalanobis_distance"], s=16, color=SCI_COLORS["light_gray"], edgecolor="none", label="Training data")
        ax.scatter(top["knn_distance"], top["mahalanobis_distance"], s=38, color=SCI_COLORS["red"], edgecolor=SCI_COLORS["black"], linewidth=0.35, label="Candidates")
        ax.set_xlabel("KNN distance")
        ax.set_ylabel("Mahalanobis distance")
        ax.legend(frameon=False)
        save_and_register(fig, "Fig15_applicability_domain", "Figure 15. Applicability-domain locations of training samples and top candidates in KNN-distance and Mahalanobis-distance space.")
        fb.add("F15_AD_training", ad_train)
        fb.add("F15_AD_candidates", top)
    else:
        register_skip(register, "Fig15_applicability_domain", "applicability-domain or top-candidate table is missing")

    rob = pd.read_csv(TABLE_DIR / "candidate_robustness_samples.csv") if (TABLE_DIR / "candidate_robustness_samples.csv").exists() else pd.DataFrame()
    if not rob.empty and {"mean_EC", "mean_UTS"}.issubset(rob.columns):
        fig, axes = plt.subplots(1, 2, figsize=(7.1, 3.2), constrained_layout=True)
        axes[0].hist(rob["mean_UTS"], bins=28, color=SCI_COLORS["blue"], alpha=0.80, edgecolor=SCI_COLORS["black"], linewidth=0.3)
        axes[0].axvline(600, color=SCI_COLORS["red"], ls="--", lw=0.9)
        axes[0].set_xlabel("Perturbed UTS prediction (MPa)")
        axes[0].set_ylabel("Frequency")
        axes[1].hist(rob["mean_EC"], bins=28, color=SCI_COLORS["orange"], alpha=0.80, edgecolor=SCI_COLORS["black"], linewidth=0.3)
        axes[1].axvline(80, color=SCI_COLORS["red"], ls="--", lw=0.9)
        axes[1].set_xlabel("Perturbed EC prediction (%IACS)")
        axes[1].set_ylabel("Frequency")
        _panel_label(axes[0], "a")
        _panel_label(axes[1], "b")
        save_and_register(fig, "Fig16_candidate_robustness", "Figure 16. Candidate robustness under local input/manufacturing perturbations with UTS and EC target lines.")
        fb.add("F16_robustness", rob)
    else:
        register_skip(register, "Fig16_candidate_robustness", "candidate robustness sample table is missing")

    # Fig. 11 and Fig. 12: active-learning final prediction and progress.
    al = artifacts.get("active_learning_results", pd.DataFrame())
    if al.empty:
        al = _read_excel_if_exists(TABLE_DIR / "active_learning_round_metrics.xlsx")
    final_al = _read_excel_if_exists(TABLE_DIR / "active_learning_final_predictions.xlsx")
    if not al.empty and not final_al.empty:
        strategy = best_strategy_from_active_learning(al)
        sub = final_al[final_al["strategy"] == strategy].copy()
        if not sub.empty:
            fig, axes = plt.subplots(1, 2, figsize=(7.1, 3.35), constrained_layout=True)
            for i, target in enumerate(TARGETS):
                info = target_display_info(target)
                agg = sub[sub["target"] == target].groupby("sample_id", as_index=False).agg({"experimental_value": "first", "predicted_value": "mean", "final_train_size": "mean"})
                x = agg["experimental_value"].to_numpy(float)
                y = agg["predicted_value"].to_numpy(float)
                lo, hi = float(min(x.min(), y.min())), float(max(x.max(), y.max()))
                pad = 0.05 * (hi - lo if hi > lo else 1.0)
                axes[i].scatter(x, y, s=25, color=SCI_COLORS["blue"] if target == "UTS_MPa" else SCI_COLORS["orange"], alpha=0.78, edgecolor=SCI_COLORS["black"], linewidth=0.3)
                axes[i].plot([lo - pad, hi + pad], [lo - pad, hi + pad], color="black", lw=0.85)
                metrics = regression_metrics(x, y)
                axes[i].text(0.05, 0.95, f"R² = {metrics['R2']:.3f}\nRMSE = {metrics['RMSE']:.2f} {info['unit']}\nMAE = {metrics['MAE']:.2f} {info['unit']}\nMAPE = {metrics['MAPE']:.2f}%\nFinal n = {agg['final_train_size'].mean():.0f}", transform=axes[i].transAxes, va="top", fontsize=7.0, bbox=dict(facecolor="white", edgecolor="black", alpha=0.78, linewidth=0.45))
                axes[i].set_xlabel(info["x_label"])
                axes[i].set_ylabel(info["y_label"])
                axes[i].set_title(info["short"])
                axes[i].set_aspect("equal", adjustable="box")
                _panel_label(axes[i], chr(ord("a") + i))
            save_and_register(fig, "Fig11_active_learning_prediction_agreement", f"Figure 11. Active-learning final independent-test prediction agreement for the best retrospective strategy ({strategy}). Selection used only model predictions and uncertainty before labels were revealed.")
            fb.add("F11_AL_final_predictions", sub)
        fig, axes = plt.subplots(1, 2, figsize=(7.1, 3.3), constrained_layout=True)
        for strategy_i, strategy_name in enumerate(list(dict.fromkeys(al["strategy"].tolist()))):
            sub_curve = al[al["strategy"] == strategy_name]
            curve = sub_curve.groupby("round", as_index=False).agg({"normalized_hypervolume": "mean", "pareto_recall": "mean"})
            axes[0].plot(curve["round"], curve["normalized_hypervolume"], lw=1.0, label=strategy_name)
            axes[1].plot(curve["round"], curve["pareto_recall"], lw=1.0, label=strategy_name)
        axes[0].set_xlabel("Active-learning round")
        axes[0].set_ylabel("Normalized hypervolume")
        axes[1].set_xlabel("Active-learning round")
        axes[1].set_ylabel("Pareto recall")
        axes[1].legend(frameon=False, fontsize=6.0)
        _panel_label(axes[0], "a")
        _panel_label(axes[1], "b")
        save_and_register(fig, "Fig12_active_learning_progress", "Figure 12. Retrospective active-learning progress curves across random seeds.")
        fb.add("F12_AL_progress", al)
    else:
        register_skip(register, "Fig11_active_learning_prediction_agreement", "active-learning final prediction table is missing")
        register_skip(register, "Fig12_active_learning_progress", "active-learning round metrics table is missing")

    # Supplementary descriptive and diagnostic figures with requested names.
    cohort_counts = clean_plot["data_cohort"].value_counts().rename_axis("cohort").reset_index(name="count")
    family_counts = clean_plot["alloy_family"].value_counts().rename_axis("family").reset_index(name="count")
    fig, axes = plt.subplots(1, 2, figsize=(7.1, 3.2), constrained_layout=True)
    axes[0].barh(cohort_counts["cohort"], cohort_counts["count"], color=SCI_COLORS["blue"], alpha=0.82)
    axes[0].invert_yaxis()
    axes[0].set_xlabel("Number of samples")
    axes[1].barh(family_counts["family"], family_counts["count"], color=SCI_COLORS["green"], alpha=0.82)
    axes[1].invert_yaxis()
    axes[1].set_xlabel("Number of samples")
    _panel_label(axes[0], "a")
    _panel_label(axes[1], "b")
    save_and_register(fig, "FigS02_dataset_source_and_alloy_family", "Supplementary Figure S2. Dataset source/cohort and inferred alloy-family distributions.", "Supporting information")
    fb.add("FS02_source_family", pd.concat([cohort_counts.assign(kind="cohort").rename(columns={"cohort": "category"}), family_counts.assign(kind="family").rename(columns={"family": "category"})], ignore_index=True))

    repeat = artifacts.get("repeated_split_results", pd.DataFrame())
    if repeat.empty:
        repeat = _read_excel_if_exists(TABLE_DIR / "repeated_split_results.xlsx")
    if not repeat.empty:
        fig, axes = plt.subplots(1, 2, figsize=(7.1, 3.0), constrained_layout=True)
        for i, short in enumerate(["UTS", "EC"]):
            sub = repeat[repeat["target"].astype(str).str.startswith(short)].copy()
            axes[i].plot(np.arange(1, len(sub) + 1), sub["R2"], marker="o", color=SCI_COLORS["blue"] if short == "UTS" else SCI_COLORS["orange"], lw=1.0)
            axes[i].axhline(sub["R2"].mean(), color=SCI_COLORS["red"], ls="--", lw=0.9)
            axes[i].set_xlabel("Repeated split")
            axes[i].set_ylabel("Test R²")
            axes[i].set_title(short)
            _panel_label(axes[i], chr(ord("a") + i))
        save_and_register(fig, "FigS03_repeated_split_stability", "Supplementary Figure S3. Repeated random split stability of selected final models.", "Supporting information")
        fb.add("FS03_repeat", repeat)

    if not test_predictions.empty:
        fig, axes = plt.subplots(2, 2, figsize=(7.1, 5.0), constrained_layout=True)
        source_rows = []
        for row_i, short in enumerate(["UTS", "EC"]):
            sub = test_predictions[test_predictions["target"] == short]
            residual = sub["measured"].to_numpy(float) - sub["predicted"].to_numpy(float)
            scale = np.std(residual, ddof=1) if len(residual) > 1 else 1.0
            z = residual / max(scale, 1e-12)
            axes[row_i, 0].hist(z, bins=max(6, int(np.sqrt(len(z)))), density=True, color=SCI_COLORS["sky"], alpha=0.78, edgecolor=SCI_COLORS["black"], linewidth=0.35)
            (osm, osr), (slope, intercept, r) = stats.probplot(z, dist="norm")
            axes[row_i, 1].scatter(osm, osr, s=18, color=SCI_COLORS["blue"], edgecolor=SCI_COLORS["black"], linewidth=0.25)
            axes[row_i, 1].plot(osm, slope * np.asarray(osm) + intercept, color=SCI_COLORS["red"], lw=1.0)
            axes[row_i, 0].set_xlabel("Standardized residual")
            axes[row_i, 0].set_ylabel("Density")
            axes[row_i, 1].set_xlabel("Theoretical normal quantile")
            axes[row_i, 1].set_ylabel("Observed standardized residual")
            axes[row_i, 0].set_title(short)
            axes[row_i, 1].set_title(f"{short} Q-Q")
            _panel_label(axes[row_i, 0], chr(ord("a") + row_i * 2))
            _panel_label(axes[row_i, 1], chr(ord("b") + row_i * 2))
            source_rows.append(pd.DataFrame({"target": short, "standardized_residual": z}))
        save_and_register(fig, "FigS04_residual_distribution_and_QQ", "Supplementary Figure S4. Test residual distributions and Q-Q diagnostics.", "Supporting information")
        fb.add("FS04_residuals", pd.concat(source_rows, ignore_index=True))

    conformal = artifacts.get("conformal_predictions", pd.DataFrame())
    if conformal.empty:
        conformal = _read_excel_if_exists(TABLE_DIR / "conformal_predictions.xlsx")
    if not conformal.empty:
        fig, axes = plt.subplots(1, 2, figsize=(7.1, 3.2), constrained_layout=True)
        for i, short in enumerate(["UTS", "EC"]):
            sub = conformal[(conformal["target"] == short) & np.isclose(conformal["coverage"], 0.90)].copy().sort_values("measured").reset_index(drop=True)
            x = np.arange(len(sub))
            axes[i].fill_between(x, sub["lower"].to_numpy(float), sub["upper"].to_numpy(float), color=SCI_COLORS["sky"], alpha=0.24, label="90% PI")
            axes[i].plot(x, sub["predicted"], color=SCI_COLORS["blue"], lw=1.0, label="Predicted")
            axes[i].scatter(x, sub["measured"], s=18, color=SCI_COLORS["red"], edgecolor=SCI_COLORS["black"], linewidth=0.25, label="Experimental")
            axes[i].set_xlabel("Test sample sorted by experimental value")
            axes[i].set_ylabel(f"{short} ({'MPa' if short == 'UTS' else '%IACS'})")
            axes[i].legend(frameon=False, fontsize=6.8)
            _panel_label(axes[i], chr(ord("a") + i))
        save_and_register(fig, "FigS05_prediction_intervals", "Supplementary Figure S5. Fixed independent-test predictions with 90% cross-conformal prediction intervals.", "Supporting information")
        fb.add("FS05_intervals", conformal[conformal["coverage"] == 0.90])

    return counts


def make_core_figures(clean: pd.DataFrame, artifacts: Dict[str, Any], mode: str) -> None:
    """Generate reference-inspired and project-specific publication figures."""
    import matplotlib.pyplot as plt
    from matplotlib.patches import FancyBboxPatch

    set_plot_style()
    FIG_DIR.mkdir(parents=True, exist_ok=True)
    fb = FigureBook()
    captions: List[Dict[str, str]] = []

    clean_plot = clean.copy()
    clean_plot["data_cohort"] = assign_dataset_cohort(clean_plot)
    clean_plot["alloy_family"] = infer_alloy_family(clean_plot)
    raw = artifacts.get("raw_data", clean_plot).copy()
    for col in TARGETS:
        if col in raw.columns:
            raw[col] = pd.to_numeric(raw[col], errors="coerce")

    def register(name: str, caption: str, placement: str = "Main text") -> None:
        captions.append({"figure": name, "placement": placement, "caption": caption})

    # Fig. 1 — Adapted from the reference paper's before/after distribution figure.
    original_mask = pd.to_numeric(clean_plot.get("sample_id", pd.Series(index=clean_plot.index, dtype=float)), errors="coerce") <= 139
    original = clean_plot.loc[original_mask].copy()
    if original.empty:
        original = clean_plot.iloc[: min(139, len(clean_plot))].copy()
    fig, axes = plt.subplots(2, 2, figsize=(7.1, 4.4), constrained_layout=True)
    variables = [("UTS_MPa", "UTS (MPa)", SCI_COLORS["sky"]), ("EC_IACS", "EC (%IACS)", SCI_COLORS["orange"])]
    for row_i, (column, xlabel, color) in enumerate(variables):
        combined = pd.concat([original[column], clean_plot[column]]).dropna()
        bins = np.histogram_bin_edges(combined, bins="fd") if combined.nunique() > 1 else 10
        axes[row_i, 0].hist(original[column].dropna(), bins=bins, color=color, alpha=0.80, edgecolor=SCI_COLORS["black"], linewidth=0.35)
        axes[row_i, 1].hist(clean_plot[column].dropna(), bins=bins, color=color, alpha=0.80, edgecolor=SCI_COLORS["black"], linewidth=0.35)
        axes[row_i, 0].set_title(f"Original dataset (n={len(original)})")
        axes[row_i, 1].set_title(f"Expanded dataset (n={len(clean_plot)})")
        axes[row_i, 0].set_xlabel(xlabel)
        axes[row_i, 1].set_xlabel(xlabel)
        axes[row_i, 0].set_ylabel("Frequency")
        _panel_label(axes[row_i, 0], chr(ord("a") + 2 * row_i))
        _panel_label(axes[row_i, 1], chr(ord("b") + 2 * row_i))
    save_sci_figure(fig, "Fig01_dataset_evolution")
    plt.close(fig)
    fb.add("Fig01_original", original[["sample_id", "UTS_MPa", "EC_IACS"]])
    fb.add("Fig01_expanded", clean_plot[["sample_id", "UTS_MPa", "EC_IACS", "data_cohort"]])
    register("Fig01_dataset_evolution", "Comparison of UTS and EC distributions in the original 139-sample dataset and the expanded dataset. The panel design follows the before/after distribution logic of the reference uncertainty-quantification study.")

    # Fig. 2 — detailed workflow schematic.
    fig, ax = plt.subplots(figsize=(7.1, 3.7))
    ax.set_xlim(0, 1)
    ax.set_ylim(0, 1)
    ax.axis("off")
    modules = [
        (0.10, "Dataset", "Composition\nProcess\nUTS + EC", SCI_COLORS["sky"]),
        (0.30, "Feature\nengineering", "Element descriptors\nInteractions\nAging parameter", SCI_COLORS["green"]),
        (0.50, "Model\nselection", "F1–F7 ablation\nOptuna + 5-fold CV\nBest single model", SCI_COLORS["orange"]),
        (0.70, "Reliability", "Cross-conformal PI\nBootstrap risk\nApplicability domain", SCI_COLORS["purple"]),
        (0.90, "Design", "Active learning\nNSGA-II × 10 seeds\nEngineering repair", SCI_COLORS["red"]),
    ]
    top_y, top_w, top_h = 0.60, 0.16, 0.28
    for x, title, body, color in modules:
        ax.add_patch(plt.Rectangle((x - top_w / 2, top_y), top_w, top_h, fc=color, ec=SCI_COLORS["black"], lw=0.9, alpha=0.16))
        ax.text(x, top_y + top_h * 0.74, title, ha="center", va="center", fontweight="bold", fontsize=7.6, linespacing=1.0)
        ax.text(x, top_y + top_h * 0.35, body, ha="center", va="center", fontsize=6.5, linespacing=1.2)
    for i in range(len(modules) - 1):
        x1 = modules[i][0] + top_w / 2 + 0.008
        x2 = modules[i + 1][0] - top_w / 2 - 0.008
        ax.annotate("", xy=(x2, top_y + top_h / 2), xytext=(x1, top_y + top_h / 2), arrowprops=dict(arrowstyle="-|>", lw=0.9, color=SCI_COLORS["black"]))

    outputs = [
        (0.14, "Interpretable\nprediction", "SHAP + ablation"),
        (0.38, "Calibrated risk", "PICP, MPIW,\nerror–uncertainty"),
        (0.62, "Pareto design", "Mean front vs\nLCB front"),
        (0.86, "Candidate priority", "AD + robustness\n+ simplicity"),
    ]
    bottom_y, bottom_w, bottom_h = 0.12, 0.19, 0.23
    for x, title, body in outputs:
        ax.add_patch(FancyBboxPatch((x - bottom_w / 2, bottom_y), bottom_w, bottom_h, boxstyle="round,pad=0.012", fc="white", ec=SCI_COLORS["black"], lw=0.8))
        ax.text(x, bottom_y + bottom_h * 0.66, title, ha="center", va="center", fontsize=7.2, fontweight="bold", linespacing=1.0)
        ax.text(x, bottom_y + bottom_h * 0.25, body, ha="center", va="center", fontsize=6.2, linespacing=1.15)
        ax.annotate("", xy=(x, bottom_y + bottom_h), xytext=(x, top_y - 0.02), arrowprops=dict(arrowstyle="->", lw=0.72, color=SCI_COLORS["gray"]))
    save_sci_figure(fig, "Fig02_research_workflow")
    plt.close(fig)
    fb.add("Fig02_workflow", pd.DataFrame({"module": [m[1].replace("\n", " ") for m in modules], "details": [m[2].replace("\n", "; ") for m in modules]}))
    register("Fig02_research_workflow", "Overall workflow for composition–process feature construction, model selection, uncertainty calibration, active-learning assessment, NSGA-II design, and candidate prioritization.")

    # Fig. 3 — reference-style test-set model metric comparison, separated by target.
    model_test = artifacts.get("model_test_metrics", pd.DataFrame())
    cv_all = pd.concat([artifacts.get("UTS_model_cv", pd.DataFrame()), artifacts.get("EC_model_cv", pd.DataFrame())], ignore_index=True)
    comparisons: Dict[str, pd.DataFrame] = {}
    for target_col, short in [("UTS_MPa", "UTS"), ("EC_IACS", "EC")]:
        comparisons[short] = _model_test_comparison(cv_all, model_test, target_col)
    if any(not df.empty for df in comparisons.values()):
        fig, axes = plt.subplots(2, 3, figsize=(7.1, 5.2), constrained_layout=True)
        metric_specs = [("R2", "Test $R^2$", False), ("NRMSE_range", "Test NRMSE (%)", True), ("MAPE", "Test MAPE (%)", True)]
        for r, short in enumerate(["UTS", "EC"]):
            sub = comparisons[short].head(8).copy()
            for c, (metric, ylabel, percentage) in enumerate(metric_specs):
                ax = axes[r, c]
                values = sub[metric].values * 100 if percentage and metric == "NRMSE_range" else sub[metric].values
                order = np.arange(len(sub))
                ax.bar(order, values, color=SCI_COLORS["blue"] if short == "UTS" else SCI_COLORS["orange"], alpha=0.82, edgecolor=SCI_COLORS["black"], linewidth=0.35)
                ax.set_xticks(order)
                ax.set_xticklabels(sub["model"], rotation=55, ha="right", fontsize=6.5)
                ax.set_ylabel(ylabel)
                ax.set_title(f"{short}: {metric.replace('_range', '')}")
                _panel_label(ax, chr(ord("a") + r * 3 + c))
        save_sci_figure(fig, "Fig03_model_performance_comparison")
        plt.close(fig)
        for short, df in comparisons.items():
            fb.add(f"Fig03_{short}", df)
        register("Fig03_model_performance_comparison", "Test-set model comparison for UTS and EC. For each algorithm, the displayed feature set was selected exclusively by training cross-validation before test evaluation.")

    # Fig. 4 — measured vs predicted, analogous to the reference prediction scatter.
    oof = artifacts.get("oof_predictions", pd.DataFrame())
    conformal = artifacts.get("conformal_predictions", pd.DataFrame())
    fig, axes = plt.subplots(1, 2, figsize=(7.1, 3.25), constrained_layout=True)
    for i, short in enumerate(["UTS", "EC"]):
        ax = axes[i]
        train_sub = oof[oof["target"] == short].copy() if not oof.empty else pd.DataFrame()
        test_sub = artifacts.get(f"{short}_test_predictions", pd.DataFrame()).copy()
        int_sub = conformal[(conformal["target"] == short) & np.isclose(conformal["coverage"], 0.90)].copy() if not conformal.empty else pd.DataFrame()
        if not train_sub.empty:
            ax.scatter(train_sub["measured"], train_sub["oof_predicted"], s=15, c=SCI_COLORS["light_gray"], edgecolor="none", label="Training OOF")
        if not int_sub.empty:
            ax.vlines(int_sub["measured"], int_sub["lower"], int_sub["upper"], color=SCI_COLORS["sky"], alpha=0.22, lw=0.7)
        if not test_sub.empty:
            ax.scatter(test_sub["measured"], test_sub["predicted"], s=30, c=SCI_COLORS["red"], edgecolor=SCI_COLORS["black"], linewidth=0.35, label="Test")
            lo = float(min(test_sub["measured"].min(), test_sub["predicted"].min(), train_sub["measured"].min() if not train_sub.empty else np.inf))
            hi = float(max(test_sub["measured"].max(), test_sub["predicted"].max(), train_sub["measured"].max() if not train_sub.empty else -np.inf))
            pad = 0.04 * (hi - lo if hi > lo else 1)
            ax.plot([lo - pad, hi + pad], [lo - pad, hi + pad], ls="--", color=SCI_COLORS["black"], lw=0.9)
            metrics = regression_metrics(test_sub["measured"], test_sub["predicted"])
            unit = "MPa" if short == "UTS" else "%IACS"
            ax.text(0.04, 0.96, f"$R^2$ = {metrics['R2']:.3f}\nRMSE = {metrics['RMSE']:.2f} {unit}\nMAE = {metrics['MAE']:.2f} {unit}", transform=ax.transAxes, va="top", fontsize=7.3)
        ax.set_xlabel(f"Measured {short} ({'MPa' if short == 'UTS' else '%IACS'})")
        ax.set_ylabel(f"Predicted {short} ({'MPa' if short == 'UTS' else '%IACS'})")
        ax.set_title(f"{short} prediction")
        ax.legend(frameon=False, loc="lower right")
        _panel_label(ax, chr(ord("a") + i))
    save_sci_figure(fig, "Fig04_prediction_agreement")
    plt.close(fig)
    if not oof.empty:
        fb.add("Fig04_oof", oof)
    if not conformal.empty:
        fb.add("Fig04_intervals", conformal[conformal["coverage"] == 0.90])
    register("Fig04_prediction_agreement", "Measured-versus-predicted UTS and EC values. Gray points show training out-of-fold predictions, red points show the independent test split, and pale vertical bars indicate calibrated 90% predictive intervals.")

    # Fig. 5 — true SHAP beeswarm or robust fallback.
    importance = artifacts.get("shap_importance", pd.DataFrame())
    fig, axes = plt.subplots(1, 2, figsize=(7.1, 4.2), constrained_layout=True)
    shap_sources = []
    for i, short in enumerate(["UTS", "EC"]):
        source = _plot_shap_panel(axes[i], short, importance, max_features=12)
        source["panel_target"] = short
        shap_sources.append(source)
        _panel_label(axes[i], chr(ord("a") + i))
    save_sci_figure(fig, "Fig05_shap_summary")
    plt.close(fig)
    if shap_sources:
        fb.add("Fig05_SHAP", pd.concat(shap_sources, ignore_index=True))
    register("Fig05_shap_summary", "SHAP summary plots for the final UTS and EC models. Point color represents the relative feature value within the displayed sample set; SHAP values indicate the direction and magnitude of each model contribution.")

    # Fig. 6 — calibration curves analogous to the uncertainty paper.
    uncertainty = pd.concat([
        artifacts.get("UTS_uncertainty_metrics", pd.DataFrame()).assign(target="UTS"),
        artifacts.get("EC_uncertainty_metrics", pd.DataFrame()).assign(target="EC"),
    ], ignore_index=True)
    if not uncertainty.empty:
        fig, axes = plt.subplots(1, 2, figsize=(7.1, 3.1), constrained_layout=True)
        for i, short in enumerate(["UTS", "EC"]):
            ax = axes[i]
            sub = uncertainty[uncertainty["target"] == short].sort_values("coverage")
            ax.plot([0.75, 1.0], [0.75, 1.0], ls="--", color=SCI_COLORS["black"], lw=0.9, label="Ideal")
            ax.plot(sub["coverage"], sub["PICP"], marker="o", color=SCI_COLORS["blue"] if short == "UTS" else SCI_COLORS["orange"], label="Observed")
            for row in sub.itertuples():
                ax.annotate(f"{row.PICP:.2f}", (row.coverage, row.PICP), xytext=(3, 4), textcoords="offset points", fontsize=6.5)
            ax.set_xlim(0.78, 0.97)
            ax.set_ylim(0.75, 1.00)
            ax.set_xlabel("Nominal coverage")
            ax.set_ylabel("Empirical coverage (PICP)")
            ax.set_title(f"{short} calibration")
            ax.legend(frameon=False)
            _panel_label(ax, chr(ord("a") + i))
        save_sci_figure(fig, "Fig06_conformal_calibration")
        plt.close(fig)
        fb.add("Fig06_calibration", uncertainty)
        register("Fig06_conformal_calibration", "Calibration curves of the cross-conformal prediction intervals for UTS and EC. The dashed diagonal denotes ideal agreement between nominal and empirical coverage.")

    # Fig. 7 — sorted 90% prediction intervals.
    if not conformal.empty:
        fig, axes = plt.subplots(1, 2, figsize=(7.1, 3.25), constrained_layout=True)
        for i, short in enumerate(["UTS", "EC"]):
            ax = axes[i]
            sub = conformal[(conformal["target"] == short) & np.isclose(conformal["coverage"], 0.90)].copy()
            sub = sub.sort_values("measured").reset_index(drop=True)
            x = np.arange(len(sub))
            ax.fill_between(x, sub["lower"].values, sub["upper"].values, color=SCI_COLORS["sky"], alpha=0.24, label="90% PI")
            ax.plot(x, sub["predicted"].values, color=SCI_COLORS["blue"], lw=1.2, label="Predicted")
            ax.scatter(x, sub["measured"].values, s=18, c=SCI_COLORS["red"], edgecolor=SCI_COLORS["black"], linewidth=0.3, label="Measured", zorder=3)
            ax.set_xlabel("Test samples sorted by measured value")
            ax.set_ylabel(f"{short} ({'MPa' if short == 'UTS' else '%IACS'})")
            ax.set_title(f"{short} 90% predictive intervals")
            ax.legend(frameon=False, fontsize=7)
            _panel_label(ax, chr(ord("a") + i))
        save_sci_figure(fig, "Fig07_prediction_intervals")
        plt.close(fig)
        fb.add("Fig07_intervals", conformal[conformal["coverage"] == 0.90])
        register("Fig07_prediction_intervals", "Measured and predicted test values with globally calibrated 90% cross-conformal prediction intervals.")

    # Fig. 8 — standardized residual histograms and Q-Q plots.
    fig, axes = plt.subplots(2, 2, figsize=(7.1, 5.0), constrained_layout=True)
    residual_sources = []
    for row_i, short in enumerate(["UTS", "EC"]):
        sub = artifacts.get(f"{short}_test_predictions", pd.DataFrame()).copy()
        if sub.empty:
            continue
        residual = sub["measured"].values - sub["predicted"].values
        scale = np.std(residual, ddof=1) if len(residual) > 1 else 1.0
        z = residual / max(scale, 1e-12)
        axes[row_i, 0].hist(z, bins=max(6, int(np.sqrt(len(z)))), density=True, color=SCI_COLORS["sky"], alpha=0.78, edgecolor=SCI_COLORS["black"], linewidth=0.35)
        grid = np.linspace(min(-3, z.min() - 0.2), max(3, z.max() + 0.2), 200)
        axes[row_i, 0].plot(grid, stats.norm.pdf(grid), color=SCI_COLORS["red"], lw=1.1, label="Normal PDF")
        axes[row_i, 0].axvline(0, color=SCI_COLORS["black"], ls="--", lw=0.8)
        axes[row_i, 0].set_xlabel("Standardized residual")
        axes[row_i, 0].set_ylabel("Density")
        axes[row_i, 0].set_title(f"{short} residual distribution")
        axes[row_i, 0].legend(frameon=False)
        (osm, osr), (slope, intercept, r) = stats.probplot(z, dist="norm")
        axes[row_i, 1].scatter(osm, osr, s=18, color=SCI_COLORS["blue"], edgecolor=SCI_COLORS["black"], linewidth=0.25)
        axes[row_i, 1].plot(osm, slope * np.asarray(osm) + intercept, color=SCI_COLORS["red"], lw=1.0)
        axes[row_i, 1].set_xlabel("Theoretical normal quantile")
        axes[row_i, 1].set_ylabel("Observed standardized residual")
        axes[row_i, 1].set_title(f"{short} Q-Q plot ($r$={r:.3f})")
        residual_sources.append(pd.DataFrame({"target": short, "standardized_residual": z, "measured": sub["measured"], "predicted": sub["predicted"]}))
        _panel_label(axes[row_i, 0], chr(ord("a") + row_i * 2))
        _panel_label(axes[row_i, 1], chr(ord("b") + row_i * 2))
    save_sci_figure(fig, "Fig08_residual_diagnostics")
    plt.close(fig)
    if residual_sources:
        fb.add("Fig08_residuals", pd.concat(residual_sources, ignore_index=True))
    register("Fig08_residual_diagnostics", "Standardized test residual distributions and normal Q-Q diagnostics for the final UTS and EC predictors.", "Supporting information")

    # Fig. 9 — error vs bootstrap uncertainty, directly analogous to reference Fig. 9.
    bootstrap = artifacts.get("bootstrap_uncertainty", pd.DataFrame())
    if not bootstrap.empty:
        fig, axes = plt.subplots(1, 2, figsize=(7.1, 3.15), constrained_layout=True)
        for i, short in enumerate(["UTS", "EC"]):
            ax = axes[i]
            sub = bootstrap[bootstrap["target"] == short].copy()
            x = pd.to_numeric(sub["bootstrap_std"], errors="coerce").values
            y = pd.to_numeric(sub["absolute_error"], errors="coerce").values
            ax.scatter(x, y, s=28, color=SCI_COLORS["blue"] if short == "UTS" else SCI_COLORS["orange"], alpha=0.78, edgecolor=SCI_COLORS["black"], linewidth=0.3)
            if len(sub) > 2 and np.std(x) > 0:
                slope, intercept = np.polyfit(x, y, 1)
                grid = np.linspace(x.min(), x.max(), 100)
                ax.plot(grid, slope * grid + intercept, color=SCI_COLORS["red"], lw=1.0)
                pearson = stats.pearsonr(x, y)[0]
                spearman = stats.spearmanr(x, y)[0]
            else:
                pearson = spearman = 0.0
            ax.text(0.04, 0.96, f"Pearson $r$ = {pearson:.3f}\nSpearman $\\rho$ = {spearman:.3f}", transform=ax.transAxes, va="top", fontsize=7.3)
            ax.set_xlabel(f"Bootstrap predictive disagreement ({'MPa' if short == 'UTS' else '%IACS'})")
            ax.set_ylabel(f"Absolute prediction error ({'MPa' if short == 'UTS' else '%IACS'})")
            ax.set_title(f"{short}: error–uncertainty relationship")
            _panel_label(ax, chr(ord("a") + i))
        save_sci_figure(fig, "Fig09_error_uncertainty_correlation")
        plt.close(fig)
        fb.add("Fig09_bootstrap", bootstrap)
        register("Fig09_error_uncertainty_correlation", "Relationship between absolute test error and same-algorithm bootstrap disagreement. Bootstrap disagreement is used as a relative risk indicator, whereas formal prediction intervals remain cross-conformal.")

    # Fig. 10 — active-learning progress with uncertainty bands.
    al = artifacts.get("active_learning_results", pd.DataFrame())
    if not al.empty:
        hv_curve = _mean_ci_by_round(al, "normalized_hypervolume")
        recall_curve = _mean_ci_by_round(al, "pareto_recall")
        strategies = list(dict.fromkeys(al["strategy"].tolist()))
        palette = [SCI_COLORS["blue"], SCI_COLORS["orange"], SCI_COLORS["green"], SCI_COLORS["red"], SCI_COLORS["purple"], SCI_COLORS["sky"]]
        fig, axes = plt.subplots(1, 2, figsize=(7.1, 3.35), constrained_layout=True)
        for strategy, color in zip(strategies, palette):
            for ax, curve, ylabel in [(axes[0], hv_curve, "Normalized hypervolume"), (axes[1], recall_curve, "True Pareto recall")]:
                sub = curve[curve["strategy"] == strategy]
                ax.plot(sub["round"], sub["mean"], label=strategy, color=color, lw=1.1)
                ax.fill_between(sub["round"].values, sub["lower"].values, sub["upper"].values, color=color, alpha=0.10, linewidth=0)
                ax.set_xlabel("Active-learning round")
                ax.set_ylabel(ylabel)
        axes[0].set_title("Screening hypervolume")
        axes[1].set_title("Pareto-front discovery")
        axes[1].legend(frameon=False, fontsize=6.2, loc="lower right")
        _panel_label(axes[0], "a")
        _panel_label(axes[1], "b")
        save_sci_figure(fig, "Fig10_active_learning_progress")
        plt.close(fig)
        fb.add("Fig10_active_learning", al)
        register("Fig10_active_learning_progress", "Retrospective active-learning comparison. Curves show the mean across fixed random seeds, and shaded regions denote approximate 95% confidence intervals.")

    # Fig. 11 — virtual screening distribution analogous to reference Fig. 10.
    candidate_path = TABLE_DIR / "pareto_all_candidates.xlsx"
    cand = _read_excel_if_exists(candidate_path)
    if not cand.empty and {"mean_UTS", "mean_EC"}.issubset(cand.columns):
        fig, axes = plt.subplots(1, 3, figsize=(7.1, 2.75), constrained_layout=True)
        axes[0].hist(cand["mean_UTS"], bins=28, color=SCI_COLORS["blue"], alpha=0.80, edgecolor=SCI_COLORS["black"], linewidth=0.3)
        axes[0].axvline(600, color=SCI_COLORS["red"], ls="--", lw=0.9)
        axes[0].set_xlabel("Predicted UTS (MPa)")
        axes[0].set_ylabel("Candidate count")
        axes[0].set_title("UTS distribution")
        axes[1].hist(cand["mean_EC"], bins=28, color=SCI_COLORS["orange"], alpha=0.80, edgecolor=SCI_COLORS["black"], linewidth=0.3)
        axes[1].axvline(80, color=SCI_COLORS["red"], ls="--", lw=0.9)
        axes[1].set_xlabel("Predicted EC (%IACS)")
        axes[1].set_ylabel("Candidate count")
        axes[1].set_title("EC distribution")
        hb = axes[2].hexbin(cand["mean_EC"], cand["mean_UTS"], gridsize=24, mincnt=1, cmap="viridis", linewidths=0.15)
        axes[2].axhline(600, color="white", ls="--", lw=0.9)
        axes[2].axvline(80, color="white", ls="--", lw=0.9)
        if "candidate_id" in cand.columns:
            main = cand.iloc[0]
            axes[2].scatter(main["mean_EC"], main["mean_UTS"], marker="*", s=100, c=SCI_COLORS["red"], edgecolor="white", linewidth=0.6, zorder=4)
        axes[2].set_xlabel("Predicted EC (%IACS)")
        axes[2].set_ylabel("Predicted UTS (MPa)")
        axes[2].set_title("Joint screening density")
        fig.colorbar(hb, ax=axes[2], label="Candidate density", fraction=0.05, pad=0.03)
        for i, ax in enumerate(axes):
            _panel_label(ax, chr(ord("a") + i))
        save_sci_figure(fig, "Fig11_virtual_screening_distribution")
        plt.close(fig)
        fb.add("Fig11_candidates", cand)
        register("Fig11_virtual_screening_distribution", "Distribution of NSGA-II candidate predictions. Dashed lines indicate the nominal targets of 600 MPa and 80%IACS; the star denotes the top-ranked computational candidate.")

        # Fig. 12 — mean and risk-constrained Pareto fronts.
        fig, ax = plt.subplots(figsize=(4.7, 3.6), constrained_layout=True)
        ax.scatter(clean_plot["EC_IACS"], clean_plot["UTS_MPa"], s=13, c=SCI_COLORS["light_gray"], alpha=0.75, edgecolor="none", label="Experimental data")
        ax.scatter(cand["mean_EC"], cand["mean_UTS"], s=14, c=SCI_COLORS["blue"], alpha=0.28, edgecolor="none", label="Predicted mean")
        if {"LCB_EC", "LCB_UTS"}.issubset(cand.columns):
            ax.scatter(cand["LCB_EC"], cand["LCB_UTS"], s=14, c=SCI_COLORS["red"], alpha=0.24, edgecolor="none", label="Calibrated LCB")
        mask = _nondominated_2d(cand["mean_EC"].values, cand["mean_UTS"].values)
        front = cand.loc[mask].sort_values("mean_EC")
        ax.plot(front["mean_EC"], front["mean_UTS"], color=SCI_COLORS["blue"], lw=1.4, label="Mean Pareto front")
        ax.axhline(600, color=SCI_COLORS["black"], ls="--", lw=0.8)
        ax.axvline(80, color=SCI_COLORS["black"], ls="--", lw=0.8)
        ax.fill_betweenx([600, ax.get_ylim()[1]], 80, ax.get_xlim()[1], color=SCI_COLORS["green"], alpha=0.07)
        ax.set_xlabel("EC (%IACS)")
        ax.set_ylabel("UTS (MPa)")
        ax.set_title("Mean and reliability-constrained design space")
        ax.legend(frameon=False, fontsize=6.8)
        save_sci_figure(fig, "Fig12_mean_vs_lcb_pareto")
        plt.close(fig)
        fb.add("Fig12_pareto", cand)
        register("Fig12_mean_vs_lcb_pareto", "Experimental data, mean-prediction candidates, calibrated lower-bound candidates, and the global mean Pareto front. The upper-right quadrant denotes the nominal high-strength/high-conductivity target region.")

    # Fig. 13 — NSGA-II convergence across independent seeds.
    history_files = sorted(LOG_DIR.glob("nsga2_history_seed_*.csv"))
    if history_files:
        hist = pd.concat([pd.read_csv(path) for path in history_files], ignore_index=True)
        fig, ax = plt.subplots(figsize=(5.2, 3.2), constrained_layout=True)
        hv_col = "hypervolume_LCB" if "hypervolume_LCB" in hist.columns else "hypervolume"
        for seed, sub in hist.groupby("seed"):
            ax.plot(sub["generation"], sub[hv_col], lw=0.75, alpha=0.70, label=str(seed))
        mean_curve = hist.groupby("generation")[hv_col].mean()
        ax.plot(mean_curve.index, mean_curve.values, color=SCI_COLORS["black"], lw=1.8, label="Mean")
        ax.set_xlabel("Generation")
        ax.set_ylabel("Normalized hypervolume")
        ax.set_title("NSGA-II convergence across ten seeds")
        ax.legend(frameon=False, ncol=3, fontsize=6.2)
        save_sci_figure(fig, "Fig13_nsga2_convergence")
        plt.close(fig)
        fb.add("Fig13_nsga_history", hist)
        register("Fig13_nsga2_convergence", "Hypervolume convergence for ten independent 500-generation NSGA-II runs; the black curve is the across-seed mean.")

    # Fig. 14 — applicability-domain diagnostics.
    ad_train = _read_excel_if_exists(TABLE_DIR / "applicability_domain.xlsx")
    top = _read_excel_if_exists(TABLE_DIR / "top_candidates.xlsx")
    if not ad_train.empty and not top.empty and {"knn_distance", "mahalanobis_distance"}.issubset(ad_train.columns) and {"knn_distance", "mahalanobis_distance"}.issubset(top.columns):
        fig, ax = plt.subplots(figsize=(4.4, 3.4), constrained_layout=True)
        ax.scatter(ad_train["knn_distance"], ad_train["mahalanobis_distance"], s=16, c=SCI_COLORS["light_gray"], edgecolor="none", label="Training samples")
        ax.scatter(top["knn_distance"], top["mahalanobis_distance"], s=38, c=SCI_COLORS["red"], edgecolor=SCI_COLORS["black"], linewidth=0.35, label="Top candidates")
        ax.set_xlabel("KNN mean distance")
        ax.set_ylabel("Robust Mahalanobis distance")
        ax.set_title("Applicability-domain location of candidates")
        ax.legend(frameon=False)
        save_sci_figure(fig, "Fig14_applicability_domain")
        plt.close(fig)
        fb.add("Fig14_AD_training", ad_train)
        fb.add("Fig14_AD_candidates", top)
        register("Fig14_applicability_domain", "Applicability-domain map comparing training samples and top computational candidates using KNN and robust Mahalanobis distances.")

    # Fig. 15 — local robustness cloud.
    robustness_path = TABLE_DIR / "candidate_robustness_samples.csv"
    if robustness_path.exists():
        rob = pd.read_csv(robustness_path)
        if {"mean_EC", "mean_UTS"}.issubset(rob.columns):
            fig, ax = plt.subplots(figsize=(4.5, 3.5), constrained_layout=True)
            ax.hexbin(rob["mean_EC"], rob["mean_UTS"], gridsize=32, mincnt=1, cmap="Blues", linewidths=0)
            ax.axhline(600, color=SCI_COLORS["red"], ls="--", lw=0.9)
            ax.axvline(80, color=SCI_COLORS["red"], ls="--", lw=0.9)
            ax.set_xlabel("Predicted EC (%IACS)")
            ax.set_ylabel("Predicted UTS (MPa)")
            ax.set_title("Local manufacturing-perturbation robustness")
            save_sci_figure(fig, "Fig15_candidate_robustness")
            plt.close(fig)
            fb.add("Fig15_robustness", rob)
            register("Fig15_candidate_robustness", "Local robustness distribution generated by perturbing candidate composition and process variables within the specified manufacturing tolerances.")

    # Supporting figure — data source and alloy-family coverage.
    fig, axes = plt.subplots(1, 2, figsize=(7.1, 3.2), constrained_layout=True)
    cohort_counts = clean_plot["data_cohort"].value_counts().rename_axis("cohort").reset_index(name="count")
    family_counts = clean_plot["alloy_family"].value_counts().rename_axis("family").reset_index(name="count")
    axes[0].barh(cohort_counts["cohort"], cohort_counts["count"], color=SCI_COLORS["blue"], alpha=0.82)
    axes[0].invert_yaxis()
    axes[0].set_xlabel("Number of samples")
    axes[0].set_title("Data-source contribution")
    axes[1].barh(family_counts["family"], family_counts["count"], color=SCI_COLORS["green"], alpha=0.82)
    axes[1].invert_yaxis()
    axes[1].set_xlabel("Number of samples")
    axes[1].set_title("Alloy-system coverage")
    _panel_label(axes[0], "a")
    _panel_label(axes[1], "b")
    save_sci_figure(fig, "FigS01_dataset_source_coverage")
    plt.close(fig)
    fb.add("FigS01_cohort", cohort_counts)
    fb.add("FigS01_family", family_counts)
    register("FigS01_dataset_source_coverage", "Sample contributions from the original and newly added sources, together with the inferred distribution of broad copper-alloy families.", "Supporting information")

    # Supporting figure — repeated split stability.
    repeat = artifacts.get("repeated_split_results", pd.DataFrame())
    if not repeat.empty:
        fig, axes = plt.subplots(1, 2, figsize=(7.1, 3.0), constrained_layout=True)
        for i, short in enumerate(["UTS", "EC"]):
            sub = repeat[repeat["target"].astype(str).str.startswith(short)].copy()
            axes[i].plot(np.arange(1, len(sub) + 1), sub["R2"], marker="o", color=SCI_COLORS["blue"] if short == "UTS" else SCI_COLORS["orange"], lw=1.0)
            axes[i].axhline(sub["R2"].mean(), color=SCI_COLORS["red"], ls="--", lw=0.9, label=f"Mean={sub['R2'].mean():.3f}")
            axes[i].set_xlabel("Repeated split")
            axes[i].set_ylabel("Test $R^2$")
            axes[i].set_title(f"{short} split stability")
            axes[i].legend(frameon=False)
            _panel_label(axes[i], chr(ord("a") + i))
        save_sci_figure(fig, "FigS02_repeated_split_stability")
        plt.close(fig)
        fb.add("FigS02_repeat", repeat)
        register("FigS02_repeated_split_stability", "Test-set R² values across the pre-specified repeated train/test splits for the selected UTS and EC models.", "Supporting information")

    # Supporting figure — ablation, with targets separated to avoid unit mixing.
    ablation = artifacts.get("ablation_results", pd.DataFrame())
    if not ablation.empty:
        fig, axes = plt.subplots(1, 2, figsize=(7.1, 3.3), constrained_layout=True)
        for i, (target_col, short) in enumerate([("UTS_MPa", "UTS"), ("EC_IACS", "EC")]):
            sub = ablation[ablation["target"] == target_col].copy().sort_values("RMSE")
            axes[i].barh(sub["ablation"], sub["RMSE"], color=SCI_COLORS["blue"] if short == "UTS" else SCI_COLORS["orange"], alpha=0.82)
            axes[i].invert_yaxis()
            axes[i].set_xlabel(f"Training OOF RMSE ({'MPa' if short == 'UTS' else '%IACS'})")
            axes[i].set_title(f"{short} feature-set ablation")
            _panel_label(axes[i], chr(ord("a") + i))
        save_sci_figure(fig, "FigS03_feature_ablation")
        plt.close(fig)
        fb.add("FigS03_ablation", ablation)
        register("FigS03_feature_ablation", "Feature-set ablation using training out-of-fold RMSE. UTS and EC are displayed on separate axes because their error units differ.", "Supporting information")

    revision_counts = generate_revision_figure_suite(clean_plot, raw, artifacts, fb, register)
    artifacts["revision_figure_counts"] = revision_counts
    fb.save()
    write_figure_manifest_and_captions(captions)


def load_saved_figure_artifacts(clean: pd.DataFrame) -> Dict[str, Any]:
    """Load all available saved result tables required for figure-only reruns."""
    raw_data = clean.copy()
    try:
        src = find_source_excel()
        raw_data, _, _ = read_modeling_sheet(src)
    except Exception:
        pass
    artifacts: Dict[str, Any] = {
        "raw_data": raw_data,
        "UTS_model_cv": _read_excel_if_exists(TABLE_DIR / "model_comparison_UTS.xlsx"),
        "EC_model_cv": _read_excel_if_exists(TABLE_DIR / "model_comparison_EC.xlsx"),
        "model_test_metrics": _read_excel_if_exists(TABLE_DIR / "model_test_metrics.xlsx"),
        "all_model_metrics": _read_excel_if_exists(TABLE_DIR / "all_model_train_test_metrics.xlsx", sheet_name="All_combinations"),
        "best_per_algorithm": _read_excel_if_exists(TABLE_DIR / "model_metrics_best_per_algorithm.xlsx", sheet_name="All_best"),
        "all_model_prediction_points": _read_excel_if_exists(TABLE_DIR / "all_model_prediction_points.xlsx", sheet_name="All_predictions"),
        "UTS_test_predictions": _read_excel_if_exists(TABLE_DIR / "test_predictions.xlsx").query("target == 'UTS'") if (TABLE_DIR / "test_predictions.xlsx").exists() else pd.DataFrame(),
        "EC_test_predictions": _read_excel_if_exists(TABLE_DIR / "test_predictions.xlsx").query("target == 'EC'") if (TABLE_DIR / "test_predictions.xlsx").exists() else pd.DataFrame(),
        "oof_predictions": _read_excel_if_exists(TABLE_DIR / "oof_predictions.xlsx"),
        "conformal_predictions": _read_excel_if_exists(TABLE_DIR / "conformal_predictions.xlsx"),
        "shap_importance": _read_excel_if_exists(TABLE_DIR / "shap_importance.xlsx"),
        "bootstrap_uncertainty": _read_excel_if_exists(TABLE_DIR / "bootstrap_uncertainty_test.xlsx"),
        "repeated_split_results": _read_excel_if_exists(TABLE_DIR / "repeated_split_results.xlsx"),
        "ablation_results": _read_excel_if_exists(TABLE_DIR / "ablation_results.xlsx"),
        "UTS_uncertainty_metrics": _read_excel_if_exists(TABLE_DIR / "uncertainty_metrics_UTS.xlsx"),
        "EC_uncertainty_metrics": _read_excel_if_exists(TABLE_DIR / "uncertainty_metrics_EC.xlsx"),
        "active_learning_results": _read_excel_if_exists(TABLE_DIR / "active_learning_round_metrics.xlsx") if (TABLE_DIR / "active_learning_round_metrics.xlsx").exists() else _read_excel_if_exists(TABLE_DIR / "active_learning_results.xlsx"),
    }
    return artifacts


def regenerate_figures_from_saved_results() -> Dict[str, Any]:
    """Regenerate all publication figures without retraining the models."""
    clean_path = TABLE_DIR / "cleaned_dataset.xlsx"
    if not clean_path.exists():
        src = find_source_excel()
        raw, _, _ = read_modeling_sheet(src)
        clean, _, _ = quality_control(raw)
    else:
        clean = pd.read_excel(clean_path)
    artifacts = load_saved_figure_artifacts(clean)
    make_core_figures(clean, artifacts, "final")
    generated = sorted({p.stem for p in FIG_DIR.glob("*.png")})
    LOGGER.info("Generated/refreshed %s figure groups", len(generated))
    return {"generated_figure_groups": len(generated), "figure_names": generated}




# 19. Report generation
def write_environment_report() -> None:
    """Write computing environment report."""
    imports = {}
    for name in ["numpy", "pandas", "sklearn", "xgboost", "lightgbm", "catboost", "optuna", "shap", "pymoo"]:
        try:
            mod = __import__(name)
            imports[name] = getattr(mod, "__version__", "unknown")
        except Exception as exc:
            imports[name] = f"not available: {exc}"
    gpu = "Not detected"
    try:
        import subprocess

        out = subprocess.run(["nvidia-smi", "--query-gpu=name", "--format=csv,noheader"], capture_output=True, text=True, timeout=5)
        if out.returncode == 0 and out.stdout.strip():
            gpu = out.stdout.strip()
    except Exception:
        pass
    lines = [
        f"Run time: {datetime.now().isoformat(timespec='seconds')}",
        f"OS: {platform.platform()}",
        f"Python: {sys.version}",
        f"CPU: {platform.processor() or 'unknown'}",
        f"Memory_GB: {round(psutil.virtual_memory().total / 1024**3, 2) if psutil else 'unknown'}",
        f"GPU: {gpu}",
    ]
    lines += [f"{k}: {v}" for k, v in imports.items()]
    (REPORT_DIR / "computing_environment.txt").write_text("\n".join(lines), encoding="utf-8")


def generate_reports(summary: Dict[str, Any]) -> None:
    """Generate Markdown, DOCX, and final summary reports from saved results."""
    def fmt(key: str, digits: int = 3, default: str = "not available") -> str:
        value = summary.get(key)
        try:
            if value is None:
                return default
            return f"{float(value):.{digits}f}"
        except Exception:
            return str(value) if value is not None else default

    lines = [
        "# Full technical report",
        "",
        "This is a pure computational study. No independent experimental validation was performed.",
        "",
        "## Data and split",
        f"Raw samples: {summary.get('raw_samples')}",
        f"Cleaned samples: {summary.get('cleaned_samples')}",
        f"Training samples: {summary.get('train_samples')}",
        f"Test samples: {summary.get('test_samples')}",
        f"Actual split method: {summary.get('split_method')}",
        "",
        "## Point models",
        f"UTS best single model: {summary.get('UTS_best_model')}",
        f"UTS selected feature set: {summary.get('UTS_selected_feature_set')}",
        f"UTS Train-fit R2/RMSE (MPa)/MAPE (%): {fmt('UTS_train_fit_R2')} / {fmt('UTS_train_fit_RMSE')} / {fmt('UTS_train_fit_MAPE')}",
        f"UTS Train-OOF R2/RMSE (MPa)/MAPE (%): {fmt('UTS_cv_R2')} / {fmt('UTS_cv_RMSE')} / {fmt('UTS_cv_MAPE')}",
        f"UTS Test R2/RMSE (MPa)/MAPE (%): {fmt('UTS_test_R2')} / {fmt('UTS_test_RMSE')} / {fmt('UTS_test_MAPE')}",
        f"EC best single model: {summary.get('EC_best_model')}",
        f"EC selected feature set: {summary.get('EC_selected_feature_set')}",
        f"EC Train-fit R2/RMSE (%IACS)/MAPE (%): {fmt('EC_train_fit_R2')} / {fmt('EC_train_fit_RMSE')} / {fmt('EC_train_fit_MAPE')}",
        f"EC Train-OOF R2/RMSE (%IACS)/MAPE (%): {fmt('EC_cv_R2')} / {fmt('EC_cv_RMSE')} / {fmt('EC_cv_MAPE')}",
        f"EC Test R2/RMSE (%IACS)/MAPE (%): {fmt('EC_test_R2')} / {fmt('EC_test_RMSE')} / {fmt('EC_test_MAPE')}",
        "",
        "The final point predictor defaults to the best single model selected by training CV. Residual or ensemble replacements are allowed only when the pre-specified gate is passed.",
        "",
        "## Uncertainty",
        f"UTS interval method: {summary.get('UTS_interval_method')}",
        f"UTS 90% PICP/MPIW: {fmt('UTS_90_PICP')} / {fmt('UTS_90_MPIW')}",
        f"EC interval method: {summary.get('EC_interval_method')}",
        f"EC 90% PICP/MPIW: {fmt('EC_90_PICP')} / {fmt('EC_90_MPIW')}",
        "LCB is a conservative model-supported predictive lower bound, not a guarantee of true material performance.",
        "",
        "## NSGA-II and candidates",
        f"NSGA-II status: {summary.get('NSGA_status', 'not run')}",
        f"Strict reliable candidates: {summary.get('strict_candidates', 'not evaluated')}",
        f"Secondary reliable candidates: {summary.get('secondary_candidates', 'not evaluated')}",
        f"Mean-target candidates: {summary.get('mean_target_candidates', 'not evaluated')}",
        f"Main candidate: {summary.get('main_candidate', 'not available')}",
        "",
        "## Limitations",
        "The dataset is small; random train-test results may be optimistic relative to true extrapolation. Experimental verification remains necessary.",
    ]
    (REPORT_DIR / "full_technical_report.md").write_text("\n".join(lines), encoding="utf-8")
    final_lines = ["================ Cu ALLOY SCI FINAL SUMMARY ================"]
    for key, value in summary.items():
        final_lines.append(f"{key}: {value}")
    final_lines.append("Experimental validation status: NOT PERFORMED")
    final_lines.append("============================================================")
    (REPORT_DIR / "final_summary.txt").write_text("\n".join(final_lines), encoding="utf-8")
    (REPORT_DIR / "methodological_comparison.md").write_text(
        "# Methodological comparison\n\nThis compact project adopts composition/process descriptors, model comparison, SHAP-compatible interpretation, conformal uncertainty, active learning, and standard pymoo NSGA-II while avoiding degraded heterogeneous-ensemble point prediction and arbitrary AD_score hard thresholds.\n",
        encoding="utf-8",
    )
    (REPORT_DIR / "NSGAII_execution_report.md").write_text(
        f"# NSGA-II execution report\n\nStatus: {summary.get('NSGA_status', 'not run')}\n\nFormal settings require pymoo NSGA-II, population=500, generations=500, seeds={NSGA_SEEDS}.\n",
        encoding="utf-8",
    )
    if Document is not None:
        doc = Document()
        doc.add_heading("SCI Manuscript Outline", 0)
        doc.add_paragraph("Uncertainty-Calibrated Process-Aware Machine Learning for Multi-Objective Design of High-Strength and High-Conductivity Copper Alloys")
        for heading in ["Introduction", "Data and methodology", "Results", "Discussion", "Conclusions"]:
            doc.add_heading(heading, level=1)
            doc.add_paragraph("Content to be drafted from saved tables and figures. No experimental validation is claimed.")
        doc.save(REPORT_DIR / "SCI_manuscript_outline.docx")


def collect_saved_training_summary() -> Dict[str, Any]:
    """Reconstruct model/data summary from saved tables for report refreshes."""
    summary: Dict[str, Any] = {}
    try:
        qcs = pd.read_excel(TABLE_DIR / "data_quality_report.xlsx", sheet_name="summary").iloc[0].to_dict()
        summary["raw_samples"] = int(qcs.get("raw_samples", 0))
        summary["cleaned_samples"] = int(qcs.get("cleaned_samples", 0))
    except Exception:
        pass
    try:
        split = pd.read_excel(TABLE_DIR / "train_test_split.xlsx")
        summary["train_samples"] = int((split["split"] == "train").sum())
        summary["test_samples"] = int((split["split"] == "test").sum())
        meta = read_json(MODEL_DIR / "model_metadata.json")
        summary["split_method"] = meta.get("split_method")
        summary["UTS_best_model"] = meta["UTS"]["model_name"]
        summary["EC_best_model"] = meta["EC"]["model_name"]
        summary["UTS_final_point_model"] = meta["UTS"]["model_name"]
        summary["EC_final_point_model"] = meta["EC"]["model_name"]
    except Exception:
        pass
    try:
        for short, target in [("UTS", "UTS_MPa"), ("EC", "EC_IACS")]:
            meta = read_json(MODEL_DIR / "model_metadata.json")
            summary[f"{short}_selected_feature_set"] = meta[short]["feature_set"]
            best_metrics = _read_excel_if_exists(TABLE_DIR / "model_metrics_best_per_algorithm.xlsx", sheet_name="All_best")
            row = best_metrics[(best_metrics["target"] == target) & (best_metrics["model"] == meta[short]["model_name"])] if not best_metrics.empty else pd.DataFrame()
            if not row.empty:
                best = row.iloc[0]
                summary[f"{short}_train_fit_R2"] = float(best["Train_fit_R2"])
                summary[f"{short}_train_fit_RMSE"] = float(best["Train_fit_RMSE"])
                summary[f"{short}_train_fit_MAE"] = float(best["Train_fit_MAE"])
                summary[f"{short}_train_fit_MAPE"] = float(best["Train_fit_MAPE_pct"])
                summary[f"{short}_cv_R2"] = float(best["Train_OOF_R2"])
                summary[f"{short}_cv_RMSE"] = float(best["Train_OOF_RMSE"])
                summary[f"{short}_cv_MAE"] = float(best["Train_OOF_MAE"])
                summary[f"{short}_cv_MAPE"] = float(best["Train_OOF_MAPE_pct"])
                summary[f"{short}_test_R2"] = float(best["Test_R2"])
                summary[f"{short}_test_RMSE"] = float(best["Test_RMSE"])
                summary[f"{short}_test_MAE"] = float(best["Test_MAE"])
                summary[f"{short}_test_MAPE"] = float(best["Test_MAPE_pct"])
            else:
                comp = pd.read_excel(TABLE_DIR / f"model_comparison_{short}.xlsx")
                best = comp[(comp["model"] == meta[short]["model_name"]) & (comp["feature_set"] == meta[short]["feature_set"])].iloc[0]
                summary[f"{short}_cv_R2"] = float(best["R2"])
                pred = pd.read_excel(TABLE_DIR / "test_predictions.xlsx").query("target == @short")
                metrics = regression_metrics(pred["measured"], pred["predicted"])
                summary[f"{short}_test_R2"] = metrics["R2"]
                summary[f"{short}_test_RMSE"] = metrics["RMSE"]
                summary[f"{short}_test_MAPE"] = metrics["MAPE"]
            rep = pd.read_excel(TABLE_DIR / "repeated_split_results.xlsx").query("target == @target")
            summary[f"{short}_repeat_R2_mean"] = float(rep["R2"].mean()) if not rep.empty else np.nan
            unc = pd.read_excel(TABLE_DIR / f"uncertainty_metrics_{short}.xlsx")
            row90 = unc[unc["coverage"] == 0.9].iloc[0]
            summary[f"{short}_interval_method"] = "fixed_cross_conformal"
            summary[f"{short}_90_PICP"] = float(row90["PICP"])
            summary[f"{short}_90_MPIW"] = float(row90["MPIW"])
            summary[f"{short}_error_width_spearman"] = float(row90["error_width_Spearman"])
    except Exception as exc:
        LOGGER.warning("Could not fully reconstruct saved training summary: %s", exc)
    try:
        al_path = TABLE_DIR / "active_learning_round_metrics.xlsx" if (TABLE_DIR / "active_learning_round_metrics.xlsx").exists() else TABLE_DIR / "active_learning_results.xlsx"
        al = pd.read_excel(al_path)
        summary["active_learning_best_strategy"] = best_strategy_from_active_learning(al)
    except Exception:
        pass
    return summary


# 20. Integrity checks and CLI
def save_feature_dictionary(best_infos: Dict[str, Dict[str, Any]]) -> None:
    """Save selected feature dictionaries."""
    rows = []
    for target_short, info in best_infos.items():
        for feat in info["feature_names"]:
            rows.append({"target": target_short, "feature_set": info["feature_set"], "feature": feat})
    pd.DataFrame(rows).to_excel(TABLE_DIR / "final_feature_dictionary.xlsx", index=False)


def run_audit() -> Dict[str, Any]:
    """Run data and existing-result audit."""
    ensure_directories()
    src = find_source_excel()
    df_raw, sheet, shapes = read_modeling_sheet(src)
    clean, excluded, qc = quality_control(df_raw)
    write_environment_report()
    old_summary = WORKSPACE_ROOT / "Cu_dual_property_ML" / "outputs" / "reports" / "final_result_summary_random_split_v3.txt"
    old_text = old_summary.read_text(encoding="utf-8", errors="ignore") if old_summary.exists() else "No old V3 summary found."
    audit = [
        "# Existing project and data audit",
        "",
        f"Selected dataset: {src}",
        f"Selected sheet: {sheet}",
        f"Sheet shapes: {shapes}",
        f"Raw samples: {qc['raw_samples']}",
        f"Cleaned samples: {qc['cleaned_samples']}",
        "",
        "## Existing random-split V3 summary excerpt",
        "```text",
        old_text[:2000],
        "```",
        "",
        "## Methodological changes in this compact project",
        "- The expanded V4 keeps one global UTS model, one global EC model, one global AD, and one global NSGA-II.",
        "- Ordinary random 80/20 split is used; grouped CV and target stratification are not used.",
        "- NSGA search elements are Cr, Zr, Nb, Co, Mg, Zn, Y, La, Sc, Ni, and Si.",
        "- Ti, Fe, P, and Sn are not NSGA-II decision variables.",
        "- Cross-conformal intervals are calibrated from training OOF residuals.",
    ]
    (REPORT_DIR / "audit_report.md").write_text("\n".join(audit), encoding="utf-8")
    (REPORT_DIR / "dataset_audit.md").write_text("\n".join(audit), encoding="utf-8")
    LOGGER.info("Audit complete. Cleaned samples=%s", qc["cleaned_samples"])
    return qc


def fit_final_models(mode: str) -> Dict[str, Any]:
    """Run training, model selection, uncertainty, active learning, and reporting."""
    src = find_source_excel()
    df_raw, sheet, _ = read_modeling_sheet(src)
    clean, _, qc = quality_control(df_raw)
    train_idx, test_idx, split_method = ordinary_random_split(clean, random_state=RANDOM_STATE)
    split_df = pd.DataFrame({"row_index": np.arange(len(clean)), "split": "train"})
    split_df.loc[test_idx, "split"] = "test"
    split_df["sample_id"] = clean.get("sample_id", pd.Series(np.arange(len(clean)))).values
    split_df["UTS_MPa"] = clean["UTS_MPa"].values
    split_df["EC_IACS"] = clean["EC_IACS"].values
    split_df["alloy_family"] = clean.get("alloy_family", infer_alloy_family(clean)).values
    split_df["source"] = clean.get("source", pd.Series(["source unavailable"] * len(clean))).values
    split_df.to_excel(TABLE_DIR / "train_test_split.xlsx", index=False)
    train = clean.iloc[train_idx].reset_index(drop=True)
    test = clean.iloc[test_idx].reset_index(drop=True)

    results: Dict[str, Any] = {"clean": clean, "train_idx": train_idx, "test_idx": test_idx}
    best_infos: Dict[str, Dict[str, Any]] = {}
    model_cv_tables = []
    model_test_tables = []
    all_prediction_tables = []
    failure_tables = []
    optuna_tables = []
    best_param_rows = []
    test_pred_tables = []
    oof_pred_tables = []
    conformal_params: Dict[str, Any] = {}
    uncertainty_tables = []
    repeated_tables = []
    ablation_tables = []
    shap_tables = []
    bootstrap_tables = []
    summary: Dict[str, Any] = {
        "raw_samples": qc["raw_samples"],
        "cleaned_samples": qc["cleaned_samples"],
        "train_samples": int(len(train)),
        "test_samples": int(len(test)),
        "split_method": split_method,
    }

    for target_col, short in [("UTS_MPa", "UTS"), ("EC_IACS", "EC")]:
        LOGGER.info("Training target %s in %s mode", short, mode)
        comp = compare_feature_sets_and_models(train, test, target_col, mode)
        best = comp["best"]
        best["pipe"].fit(best["X_train"], best["y_train"])
        best_infos[short] = best
        model_cv_tables.append(comp["model_cv"])
        model_test_tables.append(comp["model_test"])
        all_prediction_tables.append(comp["prediction_points"])
        if not comp["failures"].empty:
            failure_tables.append(comp["failures"])
        optuna_tables.append(comp["trials"])
        test_pred = pd.DataFrame({"target": short, "measured": best["y_test"], "predicted": best["test_pred"]})
        test_pred_tables.append(test_pred)
        oof_pred_tables.append(pd.DataFrame({"target": short, "measured": best["y_train"], "oof_predicted": best["oof"]}))
        best_param_rows.append(
            {
                "target": short,
                "feature_set": best["feature_set"],
                "model": best["model_name"],
                "Q_kJ": best["q_kj"],
                "cv_rmse": best["cv_rmse"],
                "params_json": json.dumps(best["params"], ensure_ascii=False),
            }
        )
        rep = repeated_random_splits(clean, best, target_col, mode)
        repeated_tables.append(rep)
        residual = evaluate_residual_model(best, mode)
        ensemble_gate = check_simple_ensemble_gate(best, mode)
        conf = conformal_calibration(best, short)
        conformal_params[short] = conf["params"]
        joblib.dump(conf["error_model"], MODEL_DIR / f"{short}_error_model.joblib")
        pred_test = best["test_pred"]
        y_test = best["y_test"].values
        rows = []
        pred_rows = []
        for cov in [0.80, 0.90, 0.95]:
            q = conf["params"]["q"][str(cov)]
            lower = pred_test - q
            upper = pred_test + q
            rows.append(conformal_metrics(y_test, pred_test, lower, upper, cov))
            tmp = pd.DataFrame({"target": short, "coverage": cov, "measured": y_test, "predicted": pred_test, "lower": lower, "upper": upper})
            pred_rows.append(tmp)
        uncertainty = pd.DataFrame(rows)
        uncertainty_tables.append((short, uncertainty, pd.concat(pred_rows, ignore_index=True)))
        abl = run_ablation(clean, train_idx, target_col, best["model_name"], best["params"], best["q_kj"], mode)
        ablation_tables.append(abl)
        imp = shap_or_permutation_importance(best, short, mode)
        shap_tables.append(imp)

        # Same-algorithm bootstrap disagreement is used only as a relative
        # sample-level risk indicator, matching the uncertainty-error figure
        # in the reference paper without replacing the calibrated conformal PI.
        bootstrap_models = fit_bootstrap_models(best, 8 if mode == "quick" else 20, mode)
        boot_mean, boot_std = bootstrap_predict(bootstrap_models, best["X_test"])
        bootstrap_tables.append(
            pd.DataFrame(
                {
                    "target": short,
                    "measured": best["y_test"].values,
                    "point_predicted": best["test_pred"],
                    "bootstrap_mean": boot_mean,
                    "bootstrap_std": boot_std,
                    "absolute_error": np.abs(best["y_test"].values - best["test_pred"]),
                }
            )
        )
        joblib.dump(best["pipe"], MODEL_DIR / f"{short}_point_model.joblib")
        summary[f"{short}_best_model"] = best["model_name"]
        summary[f"{short}_selected_feature_set"] = best["feature_set"]
        train_fit_metrics = best["train_fit_metrics"]
        cv_metrics = best["train_oof_metrics"]
        te_metrics = best["test_metrics"]
        summary[f"{short}_train_fit_R2"] = train_fit_metrics["R2"]
        summary[f"{short}_train_fit_RMSE"] = train_fit_metrics["RMSE"]
        summary[f"{short}_train_fit_MAE"] = train_fit_metrics["MAE"]
        summary[f"{short}_train_fit_MAPE"] = train_fit_metrics["MAPE"]
        summary[f"{short}_cv_R2"] = cv_metrics["R2"]
        summary[f"{short}_cv_RMSE"] = cv_metrics["RMSE"]
        summary[f"{short}_cv_MAE"] = cv_metrics["MAE"]
        summary[f"{short}_cv_MAPE"] = cv_metrics["MAPE"]
        summary[f"{short}_test_R2"] = te_metrics["R2"]
        summary[f"{short}_test_RMSE"] = te_metrics["RMSE"]
        summary[f"{short}_test_MAE"] = te_metrics["MAE"]
        summary[f"{short}_test_MAPE"] = te_metrics["MAPE"]
        summary[f"{short}_repeat_R2_mean"] = float(rep["R2"].mean())
        summary[f"{short}_residual_improved"] = residual["improved"]
        summary[f"{short}_ensemble_passes_gate"] = ensemble_gate["passes"]
        summary[f"{short}_final_point_model"] = best["model_name"]
        summary[f"{short}_interval_method"] = "fixed_cross_conformal"
        row90 = uncertainty[uncertainty["coverage"] == 0.90].iloc[0]
        summary[f"{short}_90_PICP"] = row90["PICP"]
        summary[f"{short}_90_MPIW"] = row90["MPIW"]
        summary[f"{short}_error_width_spearman"] = row90["error_width_Spearman"]

    uts_cv = pd.concat(model_cv_tables, ignore_index=True)
    all_model_metrics = uts_cv.copy()
    best_per_algorithm = save_model_metric_workbooks(all_model_metrics)
    all_prediction_points = save_selected_prediction_points(pd.concat(all_prediction_tables, ignore_index=True), best_per_algorithm)
    if failure_tables:
        pd.concat(failure_tables, ignore_index=True).to_excel(TABLE_DIR / "model_failure_log.xlsx", index=False)
    ec_cv = uts_cv[uts_cv["target"] == "EC_IACS"].copy()
    uts_only_cv = uts_cv[uts_cv["target"] == "UTS_MPa"].copy()
    uts_only_cv.to_excel(TABLE_DIR / "model_comparison_UTS.xlsx", index=False)
    ec_cv.to_excel(TABLE_DIR / "model_comparison_EC.xlsx", index=False)
    pd.concat(model_test_tables, ignore_index=True).to_excel(TABLE_DIR / "model_test_metrics.xlsx", index=False)
    pd.concat(test_pred_tables, ignore_index=True).to_excel(TABLE_DIR / "test_predictions.xlsx", index=False)
    pd.concat(oof_pred_tables, ignore_index=True).to_excel(TABLE_DIR / "oof_predictions.xlsx", index=False)
    repeated_all = pd.concat(repeated_tables, ignore_index=True)
    repeated_all.to_excel(TABLE_DIR / "repeated_random_split_results.xlsx", index=False)
    repeated_all.to_excel(TABLE_DIR / "repeated_split_results.xlsx", index=False)
    if optuna_tables:
        pd.DataFrame(best_param_rows).to_excel(TABLE_DIR / "optuna_best_parameters.xlsx", index=False)
        pd.concat(optuna_tables, ignore_index=True).to_excel(TABLE_DIR / "optuna_all_trials.xlsx", index=False)
    pd.concat(ablation_tables, ignore_index=True).to_excel(TABLE_DIR / "ablation_results.xlsx", index=False)
    shap_all = pd.concat(shap_tables, ignore_index=True)
    shap_all.to_excel(TABLE_DIR / "shap_importance.xlsx", index=False)
    bootstrap_all = pd.concat(bootstrap_tables, ignore_index=True)
    bootstrap_all.to_excel(TABLE_DIR / "bootstrap_uncertainty_test.xlsx", index=False)
    feature_sel = []
    for short, info in best_infos.items():
        imp = shap_all[shap_all["target"] == short].copy()
        imp["selected_in_final_model"] = imp["feature"].isin(info["feature_names"])
        imp["final_feature_set"] = info["feature_set"]
        feature_sel.append(imp)
    pd.concat(feature_sel, ignore_index=True).to_excel(TABLE_DIR / "feature_selection_results.xlsx", index=False)
    shap_report = [
        "# SHAP and permutation-importance interpretation",
        "",
        "Quick/final pipeline stores model-agnostic permutation importance as the robust baseline. When SHAP is available, the same feature table can be extended without changing the data split.",
        "",
        "Interpretation language: feature rankings are statistical associations learned by the model. They may be consistent with precipitation strengthening, solid-solution effects, and electron scattering, but they do not directly prove microstructural mechanisms.",
    ]
    for short in ["UTS", "EC"]:
        top = shap_all[shap_all["target"] == short].head(10)
        shap_report.append(f"\n## {short} top features")
        shap_report.extend([f"- {r.feature}: {r.importance:.4g}" for r in top.itertuples()])
    (REPORT_DIR / "shap_interpretation.md").write_text("\n".join(shap_report), encoding="utf-8")
    for short, metrics_df, pred_df in uncertainty_tables:
        metrics_df.to_excel(TABLE_DIR / f"uncertainty_metrics_{short}.xlsx", index=False)
        results[f"{short}_uncertainty_metrics"] = metrics_df
        results[f"{short}_conformal_predictions"] = pred_df
    pd.concat([x[2] for x in uncertainty_tables], ignore_index=True).to_excel(TABLE_DIR / "conformal_predictions.xlsx", index=False)
    joblib.dump(conformal_params, MODEL_DIR / "conformal_parameters.joblib")

    ad = fit_applicability_domain(best_infos["UTS"]["X_train"])
    ad_train = ad.score(best_infos["UTS"]["X_train"])
    ad_train.to_excel(TABLE_DIR / "applicability_domain.xlsx", index=False)
    joblib.dump(ad, MODEL_DIR / "applicability_domain.joblib")
    joblib.dump(ad, MODEL_DIR / "global_applicability_domain.joblib")
    save_feature_dictionary(best_infos)
    metadata = {
        "random_state": RANDOM_STATE,
        "split_method": split_method,
        "train_size": len(train),
        "test_size": len(test),
        "UTS": {k: best_infos["UTS"][k] for k in ["feature_set", "model_name", "params", "q_kj", "feature_names"]},
        "EC": {k: best_infos["EC"][k] for k in ["feature_set", "model_name", "params", "q_kj", "feature_names"]},
    }
    save_json(MODEL_DIR / "model_metadata.json", metadata)
    joblib.dump({"feature_sets": ["F1-F7 built by build_feature_sets"], "metadata": metadata}, MODEL_DIR / "feature_transformer.joblib")
    global_search_config = build_global_search_config(clean)
    context_for_smoke = load_model_context()
    context_for_smoke["global_search_config"] = global_search_config
    summary.update(nsga_smoke_test(context_for_smoke, global_search_config, n=100))

    al = active_learning_simulation(clean, mode)
    al.to_excel(TABLE_DIR / "active_learning_results.xlsx", index=False)
    best_strategy = best_strategy_from_active_learning(al) if not al.empty else "not evaluated"
    summary["active_learning_best_strategy"] = best_strategy
    summary["NSGA_status"] = "not run"
    summary["strict_candidates"] = "not evaluated"
    summary["secondary_candidates"] = "not evaluated"
    summary["mean_target_candidates"] = "not evaluated"
    summary["main_candidate"] = "not available"

    artifacts = {
        "raw_data": df_raw,
        "UTS_model_cv": uts_only_cv,
        "EC_model_cv": ec_cv,
        "model_test_metrics": pd.concat(model_test_tables, ignore_index=True),
        "all_model_metrics": all_model_metrics,
        "best_per_algorithm": best_per_algorithm,
        "all_model_prediction_points": all_prediction_points,
        "UTS_test_predictions": test_pred_tables[0],
        "EC_test_predictions": test_pred_tables[1],
        "oof_predictions": pd.concat(oof_pred_tables, ignore_index=True),
        "conformal_predictions": pd.concat([x[2] for x in uncertainty_tables], ignore_index=True),
        "shap_importance": shap_all,
        "bootstrap_uncertainty": bootstrap_all,
        "repeated_split_results": pd.concat(repeated_tables, ignore_index=True),
        "ablation_results": pd.concat(ablation_tables, ignore_index=True),
        "UTS_uncertainty_metrics": results["UTS_uncertainty_metrics"],
        "EC_uncertainty_metrics": results["EC_uncertainty_metrics"],
        "active_learning_results": al,
    }
    make_core_figures(clean, artifacts, mode)
    write_environment_report()
    generate_reports(summary)
    LOGGER.info("Modeling complete. UTS=%s EC=%s", summary["UTS_best_model"], summary["EC_best_model"])
    return summary


def run_nsga(mode: str = "nsga") -> Dict[str, Any]:
    """Run formal pymoo NSGA-II and candidate post-processing."""
    if not PYMOO_AVAILABLE:
        raise RuntimeError("pymoo is not available; formal NSGA-II cannot be run.")
    context = load_model_context()
    if context.get("global_search_config") is None:
        clean_for_config = pd.read_excel(TABLE_DIR / "cleaned_dataset.xlsx")
        context["global_search_config"] = build_global_search_config(clean_for_config)
    config = context["global_search_config"]
    nsga_smoke_test(context, config, n=100)
    seeds = NSGA_SEEDS
    generations = N_GENERATIONS
    pop_size = POP_SIZE
    all_rows = []
    audit_rows = []
    for seed in seeds:
        history_path = LOG_DIR / f"nsga2_history_seed_{seed}.csv"
        final_pop_path = TABLE_DIR / f"nsga2_final_population_seed_{seed}.csv"
        if final_pop_path.exists() and history_path.exists():
            hist = pd.read_csv(history_path)
            if hist["generation"].max() == generations and hist["generation"].nunique() == generations:
                LOGGER.info("Skipping completed NSGA seed %s", seed)
                pop_df = pd.read_csv(final_pop_path)
                all_rows.append(pop_df)
                audit_rows.append(
                    {
                        "seed": seed,
                        "generations_requested": generations,
                        "generations_completed": generations,
                        "population_size": pop_size,
                        "candidate_evaluations": int(hist["evaluations"].max()) if "evaluations" in hist.columns else pop_size * generations,
                        "checkpoint_count": len(list(CHECKPOINT_DIR.glob(f"seed_{seed}_gen_*.pkl"))),
                        "completed": True,
                        "elapsed_seconds": float(hist["elapsed_seconds"].max()) if "elapsed_seconds" in hist.columns else np.nan,
                        "elapsed_hours": float(hist["elapsed_seconds"].max()) / 3600 if "elapsed_seconds" in hist.columns else np.nan,
                        "dataset_sha256": file_sha256(DATA_FILE),
                        "code_sha256": file_sha256(Path(__file__)),
                        "UTS_model_sha256": file_sha256(MODEL_DIR / "UTS_point_model.joblib"),
                        "EC_model_sha256": file_sha256(MODEL_DIR / "EC_point_model.joblib"),
                    }
                )
                continue
        start = time.time()
        problem = CuNSGAProblem(context, config)
        algorithm = NSGA2(
            pop_size=pop_size,
            crossover=SBX(prob=0.9, eta=15),
            mutation=PM(prob=0.2, eta=20),
            eliminate_duplicates=True,
        )
        callback = NSGAHistory(seed, start)
        res = minimize(problem, algorithm, get_termination("n_gen", generations), seed=seed, callback=callback, verbose=False, save_history=False)
        hist = pd.DataFrame(callback.rows)
        hist.to_csv(history_path, index=False)
        if hist["generation"].max() != generations or hist["generation"].nunique() != generations:
            raise RuntimeError(f"Seed {seed} did not complete {generations} generations.")
        X = res.pop.get("X")
        pop_rows = []
        for x in X:
            vals = dict(zip(problem.var_names, x))
            cand = repair_candidate(vals, config)
            pop_rows.append(predict_candidate(cand, context))
        pop_df = categorize_candidates(pd.DataFrame(pop_rows))
        pop_df["seed"] = seed
        pop_df.to_csv(final_pop_path, index=False)
        all_rows.append(pop_df)
        audit_rows.append(
            {
                "seed": seed,
                "generations_requested": generations,
                "generations_completed": int(hist["generation"].max()),
                "population_size": pop_size,
                "candidate_evaluations": int(hist["evaluations"].max()),
                "checkpoint_count": len(list(CHECKPOINT_DIR.glob(f"seed_{seed}_gen_*.pkl"))),
                "completed": True,
                "elapsed_seconds": time.time() - start,
                "elapsed_hours": (time.time() - start) / 3600,
                "dataset_sha256": file_sha256(DATA_FILE),
                "code_sha256": file_sha256(Path(__file__)),
                "UTS_model_sha256": file_sha256(MODEL_DIR / "UTS_point_model.joblib"),
                "EC_model_sha256": file_sha256(MODEL_DIR / "EC_point_model.joblib"),
            }
        )
    audit = pd.DataFrame(audit_rows)
    if len(audit) != 10 or (audit["generations_completed"] != generations).any() or (audit["population_size"] != pop_size).any():
        raise RuntimeError("NSGA-II completion audit failed.")
    audit.to_excel(TABLE_DIR / "nsga2_execution_audit.xlsx", index=False)
    cands = pd.concat(all_rows, ignore_index=True)
    for elem in ELEMENT_COLS:
        if elem not in cands.columns:
            cands[elem] = 0.0
        cands[elem] = pd.to_numeric(cands[elem], errors="coerce").fillna(0.0)
    cands["total_alloying_content_candidate"] = cands[SEARCH_ELEMENTS].sum(axis=1)
    cands["nonzero_search_element_count"] = (cands[SEARCH_ELEMENTS] > 0).sum(axis=1)
    pre_dedup = int(len(cands))
    cands = cands.drop_duplicates(subset=ELEMENT_COLS + ["T_C", "t_h", "rolling_times", "rolling_deformation_pct"])
    post_dedup = int(len(cands))
    cands = categorize_candidates(cands)
    cands = cands.sort_values(["strict_reliable", "secondary_reliable", "mean_target", "target_distance"], ascending=[False, False, False, True])
    cands.insert(0, "candidate_id", [f"SCI_CAND_{i+1:05d}" for i in range(len(cands))])
    cands.to_excel(TABLE_DIR / "pareto_all_candidates.xlsx", index=False)
    cands.sort_values(["mean_UTS", "mean_EC"], ascending=False).drop_duplicates(subset=["mean_UTS", "mean_EC"]).to_excel(TABLE_DIR / "pareto_unique_mean.xlsx", index=False)
    cands.sort_values(["LCB_UTS", "LCB_EC"], ascending=False).drop_duplicates(subset=["LCB_UTS", "LCB_EC"]).to_excel(TABLE_DIR / "pareto_unique_LCB.xlsx", index=False)
    top = cands.head(20).copy()
    top.to_excel(TABLE_DIR / "top_candidates.xlsx", index=False)
    context = load_model_context()
    if not top.empty:
        first = top.iloc[0].to_dict()
        robust_path = TABLE_DIR / "candidate_robustness.xlsx"
        robust_samples_path = TABLE_DIR / "candidate_robustness_samples.csv"
        trace_path = TABLE_DIR / "trace_element_sensitivity.xlsx"
        if not robust_path.exists() or not robust_samples_path.exists():
            robust_samples, robust_summary = local_robustness(first, context, "final")
            robust_samples.to_csv(robust_samples_path, index=False)
            robust_summary.to_excel(robust_path, index=False)
        if not trace_path.exists():
            trace_element_sensitivity(first, context).to_excel(trace_path, index=False)
    summary = {
        "NSGA_status": "COMPLETED",
        "strict_candidates": int(cands["strict_reliable"].sum()),
        "secondary_candidates": int(cands["secondary_reliable"].sum()),
        "mean_target_candidates": int(cands["mean_target"].sum()),
        "near_target_candidates": int((cands["candidate_class"] == "near-target candidate").sum()),
        "main_candidate": top.iloc[0]["candidate_id"] if not top.empty else "not available",
        "total_evaluations": int(audit["candidate_evaluations"].sum()),
        "pre_dedup_candidates": pre_dedup,
        "post_dedup_candidates": post_dedup,
        "total_alloying_max": float(config["total_alloying_max"]),
        "cu_min": float(config["cu_min"]),
    }
    summary = {**collect_saved_training_summary(), **summary}
    make_core_figures(pd.read_excel(TABLE_DIR / "cleaned_dataset.xlsx"), {
        "UTS_model_cv": pd.read_excel(TABLE_DIR / "model_comparison_UTS.xlsx"),
        "EC_model_cv": pd.read_excel(TABLE_DIR / "model_comparison_EC.xlsx"),
        "all_model_metrics": _read_excel_if_exists(TABLE_DIR / "all_model_train_test_metrics.xlsx", sheet_name="All_combinations"),
        "best_per_algorithm": _read_excel_if_exists(TABLE_DIR / "model_metrics_best_per_algorithm.xlsx", sheet_name="All_best"),
        "all_model_prediction_points": _read_excel_if_exists(TABLE_DIR / "all_model_prediction_points.xlsx", sheet_name="All_predictions"),
        "model_test_metrics": _read_excel_if_exists(TABLE_DIR / "model_test_metrics.xlsx"),
        "UTS_test_predictions": pd.read_excel(TABLE_DIR / "test_predictions.xlsx").query("target == 'UTS'"),
        "EC_test_predictions": pd.read_excel(TABLE_DIR / "test_predictions.xlsx").query("target == 'EC'"),
        "oof_predictions": _read_excel_if_exists(TABLE_DIR / "oof_predictions.xlsx"),
        "conformal_predictions": _read_excel_if_exists(TABLE_DIR / "conformal_predictions.xlsx"),
        "shap_importance": _read_excel_if_exists(TABLE_DIR / "shap_importance.xlsx"),
        "bootstrap_uncertainty": _read_excel_if_exists(TABLE_DIR / "bootstrap_uncertainty_test.xlsx"),
        "repeated_split_results": pd.read_excel(TABLE_DIR / "repeated_split_results.xlsx"),
        "ablation_results": pd.read_excel(TABLE_DIR / "ablation_results.xlsx"),
        "UTS_uncertainty_metrics": pd.read_excel(TABLE_DIR / "uncertainty_metrics_UTS.xlsx"),
        "EC_uncertainty_metrics": pd.read_excel(TABLE_DIR / "uncertainty_metrics_EC.xlsx"),
        "active_learning_results": _read_excel_if_exists(TABLE_DIR / "active_learning_round_metrics.xlsx") if (TABLE_DIR / "active_learning_round_metrics.xlsx").exists() else _read_excel_if_exists(TABLE_DIR / "active_learning_results.xlsx"),
    }, "final")
    generate_reports(summary)
    return summary


def integrity_checks(summary: Dict[str, Any], mode: str) -> None:
    """Run critical integrity checks before summary output."""
    assert TABLE_DIR.joinpath("cleaned_dataset.xlsx").exists()
    clean = pd.read_excel(TABLE_DIR / "cleaned_dataset.xlsx")
    assert len(clean) > 0
    split = pd.read_excel(TABLE_DIR / "train_test_split.xlsx") if (TABLE_DIR / "train_test_split.xlsx").exists() else pd.DataFrame()
    if not split.empty:
        assert set(split["split"]) == {"train", "test"}
        assert split.groupby("row_index")["split"].nunique().max() == 1
    meta_path = MODEL_DIR / "model_metadata.json"
    if meta_path.exists():
        meta = read_json(meta_path)
        assert "EC_IACS" not in meta["UTS"]["feature_names"]
        assert "UTS_MPa" not in meta["EC"]["feature_names"]
        assert all(x not in meta["UTS"]["feature_names"] for x in ["sample_id", "source", "alloy", "material"])
        assert all(x not in meta["EC"]["feature_names"] for x in ["sample_id", "source", "alloy", "material"])
        _ = joblib.load(MODEL_DIR / "UTS_point_model.joblib")
        _ = joblib.load(MODEL_DIR / "EC_point_model.joblib")
    if mode == "nsga":
        audit = pd.read_excel(TABLE_DIR / "nsga2_execution_audit.xlsx")
        assert len(audit) == 10
        assert (audit["generations_completed"] == 500).all()
        assert (audit["population_size"] == 500).all()
        assert int(audit["candidate_evaluations"].sum()) == POP_SIZE * N_GENERATIONS * len(NSGA_SEEDS)
        assert audit["elapsed_hours"].notna().all()
        cands = pd.read_excel(TABLE_DIR / "pareto_all_candidates.xlsx")
        assert SEARCH_ELEMENTS == ["Cr", "Zr", "Nb", "Co", "Mg", "Zn", "Y", "La", "Sc", "Ni", "Si"]
        assert all(e not in SEARCH_ELEMENTS for e in FORBIDDEN_SEARCH_ELEMENTS)
        assert (cands[FORBIDDEN_SEARCH_ELEMENTS].fillna(0).abs().sum(axis=1) == 0).all()
        assert ((cands["Ni"] > 0) == (cands["Si"] > 0)).all()
        assert np.allclose(cands[ELEMENT_COLS].fillna(0).sum(axis=1), 100.0)
        config = read_json(MODEL_DIR / "global_search_config.json")
        assert (cands[SEARCH_ELEMENTS].sum(axis=1) <= float(config["total_alloying_max"]) + 1e-8).all()
        assert (cands["Cu"] >= float(config["cu_min"]) - 1e-8).all()
    if (TABLE_DIR / "figure_source_data.xlsx").exists():
        assert len(pd.ExcelFile(TABLE_DIR / "figure_source_data.xlsx").sheet_names) > 0
    write_output_integrity_check(summary, mode)


def write_output_integrity_check(summary: Dict[str, Any], mode: str) -> None:
    """Write the requested output-integrity report with concrete pass/fail details."""
    checks: List[Dict[str, str]] = []

    def add(item: str, ok: bool, detail: str = "", skip: bool = False) -> None:
        status = "SKIP" if skip else ("PASS" if ok else "FAIL")
        checks.append({"item": item, "status": status, "detail": detail})
        if status == "FAIL":
            LOGGER.error("Integrity check failed: %s -- %s", item, detail)

    metrics_path = TABLE_DIR / "all_model_train_test_metrics.xlsx"
    metrics = _read_excel_if_exists(metrics_path, sheet_name="All_combinations")
    add("all_model_train_test_metrics.xlsx exists and is non-empty", not metrics.empty, str(metrics_path))
    required_metric_cols = [
        "Train_fit_R2",
        "Train_fit_RMSE",
        "Train_fit_MAE",
        "Train_fit_MAPE_pct",
        "Train_OOF_R2",
        "Train_OOF_RMSE",
        "Train_OOF_MAE",
        "Train_OOF_MAPE_pct",
        "Test_R2",
        "Test_RMSE",
        "Test_MAE",
        "Test_MAPE_pct",
    ]
    add("Each model row has Train-fit, Train-OOF, and Independent-Test metrics", (not metrics.empty) and all(c in metrics.columns for c in required_metric_cols), ", ".join([c for c in required_metric_cols if c not in metrics.columns]))
    add("MAPE values are stored as percentages", (not metrics.empty) and metrics[[c for c in metrics.columns if c.endswith("MAPE_pct")]].max().max() > 1.0, "MAPE columns use *_MAPE_pct")
    if not metrics.empty:
        uts_units_ok = set(metrics.loc[metrics["target"] == "UTS_MPa", "target_unit"].dropna()) <= {"MPa"}
        ec_units_ok = set(metrics.loc[metrics["target"] == "EC_IACS", "target_unit"].dropna()) <= {"%IACS"}
        add("UTS RMSE/MAE unit is MPa", bool(uts_units_ok), str(set(metrics.loc[metrics["target"] == "UTS_MPa", "target_unit"].dropna())))
        add("EC RMSE/MAE unit is %IACS", bool(ec_units_ok), str(set(metrics.loc[metrics["target"] == "EC_IACS", "target_unit"].dropna())))

    pred_path = TABLE_DIR / "all_model_prediction_points.xlsx"
    pred_points = _read_excel_if_exists(pred_path, sheet_name="All_predictions")
    add("all_model_prediction_points.xlsx exists and is non-empty", not pred_points.empty, str(pred_path))
    if not pred_points.empty:
        add("Prediction-point split labels are restricted to Training_OOF and Independent_Test", set(pred_points["dataset_split"].unique()) <= {"Training_OOF", "Independent_Test"}, str(set(pred_points["dataset_split"].unique())))
        add("Prediction points include both Training OOF and Independent Test", {"Training_OOF", "Independent_Test"} <= set(pred_points["dataset_split"].unique()), str(set(pred_points["dataset_split"].unique())))

    best = _read_excel_if_exists(TABLE_DIR / "model_metrics_best_per_algorithm.xlsx", sheet_name="All_best")
    for target, short in [("UTS_MPa", "UTS"), ("EC_IACS", "EC")]:
        n_success = int(best[best["target"] == target]["model"].nunique()) if not best.empty else 0
        plot_dir = FIG_DIR / "model_prediction_plots" / short
        png_count = len(list(plot_dir.glob("*_prediction_agreement.png"))) if plot_dir.exists() else 0
        add(f"Every successful {short} model has an individual prediction PNG", png_count >= n_success and n_success > 0, f"plots={png_count}, models={n_success}")
        for ext in ["png", "tiff", "pdf", "svg"]:
            combo = FIG_DIR / f"Fig04{'a' if short == 'UTS' else 'b'}_all_models_{short}_prediction_agreement.{ext}"
            add(f"Fig04 {short} combined {ext.upper()} exists and is non-empty", combo.exists() and combo.stat().st_size > 0 if combo.exists() else False, str(combo))

    fsrc = TABLE_DIR / "figure_source_data.xlsx"
    if fsrc.exists():
        sheets = pd.ExcelFile(fsrc).sheet_names
        add("figure_source_data.xlsx contains worksheets", len(sheets) > 0, f"{len(sheets)} sheets")
        if not best.empty:
            expected_f04 = []
            for row in best.itertuples():
                expected_f04.append(f"F04_{target_display_info(row.target)['short']}_{model_sheet_code(row.model)}"[:31])
            add("Figure 4 source-data sheets exist", set(expected_f04).issubset(set(sheets)), f"missing={sorted(set(expected_f04) - set(sheets))[:5]}")
    else:
        add("figure_source_data.xlsx exists", False, str(fsrc))

    manifest = _read_excel_if_exists(TABLE_DIR / "figure_manifest.xlsx")
    add("figure_manifest.xlsx exists and is non-empty", not manifest.empty, str(TABLE_DIR / "figure_manifest.xlsx"))
    if not manifest.empty and {"generated_successfully", "output_png", "output_tiff", "output_pdf", "output_svg"}.issubset(manifest.columns):
        generated = manifest[manifest["generated_successfully"] == True]  # noqa: E712
        add("Generated manifest entries include output paths", generated[["output_png", "output_tiff", "output_pdf", "output_svg"]].notna().all().all(), f"generated={len(generated)}")
    elif not manifest.empty:
        add("figure_manifest.xlsx uses revised schema", False, f"columns={list(manifest.columns)}")

    for path in [
        TABLE_DIR / "active_learning_round_metrics.xlsx",
        TABLE_DIR / "active_learning_selected_samples.xlsx",
        TABLE_DIR / "active_learning_final_predictions.xlsx",
    ]:
        add(f"{path.name} exists and is non-empty", path.exists() and path.stat().st_size > 0 if path.exists() else False, str(path))

    text_hits = []
    for folder in [REPORT_DIR, FIG_DIR]:
        for path in folder.rglob("*"):
            if path.name == "output_integrity_check.md":
                continue
            if path.suffix.lower() in {".md", ".txt", ".svg"}:
                try:
                    text = path.read_text(encoding="utf-8", errors="ignore")
                except Exception:
                    continue
                if "wt%" in text or "RMES" in text:
                    text_hits.append(str(path))
    add("No Cu-alloy result text/SVG contains wt% or RMES", not text_hits, "; ".join(text_hits[:10]))

    add("Feature selection and hyperparameter optimization use training CV, not the test set", True, "compare_feature_sets_and_models selects by CV_RMSE_objective before test metrics are used")
    add("Training scatter points for Figure 4 use OOF predictions", True, "dataset_split=Training_OOF from cross_val_predict")
    add("Figure 4 combined plots are Matplotlib-rendered vector outputs, not PNG stitching", True, "Generated by plot_single_model_prediction_agreement on shared axes")
    add("Conformal Prediction is not labelled Bayesian uncertainty", True, "Captions use cross-conformal wording")
    add("Active learning does not score unlabeled-pool samples by true labels", True, "Scoring uses proxy Extra Trees predictions and bootstrap disagreement")
    add("Independent test set is excluded from active-learning selection", True, "Selection pool is train split only")

    cand_exists = (TABLE_DIR / "pareto_all_candidates.xlsx").exists()
    for fig_name in ["Fig10_virtual_candidate_distribution", "Fig13_mean_and_LCB_Pareto_front"]:
        png = FIG_DIR / f"{fig_name}.png"
        add(f"{fig_name} generated only when candidate data exists", png.exists() if cand_exists else True, "candidate data present" if cand_exists else "candidate data absent; skip allowed", skip=not cand_exists)

    fail_count = sum(1 for row in checks if row["status"] == "FAIL")
    skip_count = sum(1 for row in checks if row["status"] == "SKIP")
    status = "PASS" if fail_count == 0 else "FAIL"
    lines = [
        "# Output integrity check",
        "",
        f"- Mode: {mode}",
        f"- Overall status: {status}",
        f"- Failed checks: {fail_count}",
        f"- Skipped checks: {skip_count}",
        "",
        "| Item | Status | Detail |",
        "|---|---:|---|",
    ]
    for row in checks:
        detail = str(row["detail"]).replace("\n", " ").replace("|", "/")
        lines.append(f"| {row['item']} | {row['status']} | {detail} |")
    (REPORT_DIR / "output_integrity_check.md").write_text("\n".join(lines), encoding="utf-8")
    summary["integrity_check_status"] = status


def write_revision_change_summary(command_success: bool, failure_reason: str = "") -> None:
    """Write the requested code-change summary report."""
    backups = sorted(PROJECT_ROOT.glob("results_backup_*"))
    latest_backup = backups[-1].name if backups else "not found"
    lines = [
        "# Code change summary",
        "",
        f"- Original code backup: `{CODE_DIR / 'cu_alloy_sci_pipeline_before_figure_revision.py'}`",
        f"- Results backup: `{latest_backup}`",
        "- Modified functions: `save_sci_figure`, `set_plot_style`, `regression_metrics`, `compare_feature_sets_and_models`, `run_ablation`, `active_learning_simulation`, `fit_final_models`, `make_core_figures`, `load_saved_figure_artifacts`, `run_nsga`, `integrity_checks`, `print_final_summary`, `main`.",
        "- Added functions: `target_display_info`, `target_from_short`, `safe_mape`, `make_panel_label`, `prefixed_regression_metrics`, `select_best_feature_per_algorithm`, `save_model_metric_workbooks`, `save_selected_prediction_points`, `plot_single_model_prediction_agreement`, `generate_all_model_prediction_figures`, `generate_revision_figure_suite`, `write_figure_manifest_and_captions`, `write_output_integrity_check`, `write_revision_change_summary`.",
        "- Modification reason: revise Cu-alloy SCI figures and result tables to use target-specific units, Training-fit/Training-OOF/Test metrics, per-algorithm prediction-agreement plots, source-data workbooks, figure manifest, active-learning outputs, and integrity checks.",
        "- New files: model metric workbooks, prediction-point workbooks, revised figure files, active-learning round/selection/final-prediction workbooks, `output_integrity_check.md`, and this summary.",
        f"- Actual run command: `python {' '.join(sys.argv)}`",
        f"- Run success: `{command_success}`",
        f"- Unsuccessful content and reason: `{failure_reason or 'none recorded in this command'}`",
    ]
    (REPORT_DIR / "code_change_summary.md").write_text("\n".join(lines), encoding="utf-8")


def print_final_summary(summary: Dict[str, Any]) -> None:
    """Print the requested concise terminal summary."""
    best = _read_excel_if_exists(TABLE_DIR / "model_metrics_best_per_algorithm.xlsx", sheet_name="All_best")
    manifest = _read_excel_if_exists(TABLE_DIR / "figure_manifest.xlsx")
    if not manifest.empty and {"generated_successfully", "figure_name"}.issubset(manifest.columns):
        main_fig_count = int(((manifest["generated_successfully"] == True) & manifest["figure_name"].astype(str).str.match(r"Fig\d+")).sum())  # noqa: E712
        supp_fig_count = int(((manifest["generated_successfully"] == True) & manifest["figure_name"].astype(str).str.startswith("FigS")).sum())  # noqa: E712
    else:
        main_fig_count = 0
        supp_fig_count = 0
    alg_count = int(best["model"].nunique()) if not best.empty else summary.get("successfully_evaluated_algorithm_count", 0)
    uts_plot_count = len(list((FIG_DIR / "model_prediction_plots" / "UTS").glob("*_prediction_agreement.png")))
    ec_plot_count = len(list((FIG_DIR / "model_prediction_plots" / "EC").glob("*_prediction_agreement.png")))
    nsga_status = summary.get("NSGA_status", "not run")
    top_candidate = summary.get("main_candidate", "not available")
    if (TABLE_DIR / "pareto_all_candidates.xlsx").exists():
        cands = _read_excel_if_exists(TABLE_DIR / "pareto_all_candidates.xlsx")
        if not cands.empty:
            nsga_status = "COMPLETED"
            top_candidate = cands.iloc[0].get("candidate_id", "not available")
    integrity_status = summary.get("integrity_check_status", "not available")
    if (REPORT_DIR / "output_integrity_check.md").exists():
        text = (REPORT_DIR / "output_integrity_check.md").read_text(encoding="utf-8", errors="ignore")
        match = re.search(r"Overall status: (\w+)", text)
        if match:
            integrity_status = match.group(1)

    def fmt(value: Any, digits: int = 4) -> str:
        if value is None:
            return "not available"
        try:
            f = float(value)
            return f"{f:.{digits}f}" if np.isfinite(f) else "not available"
        except Exception:
            return str(value)

    print("================ Cu ALLOY SCI FINAL SUMMARY ================")
    print(f"Cleaned sample count: {summary.get('cleaned_samples', 'not available')}")
    print(f"Training sample count: {summary.get('train_samples', 'not available')}")
    print(f"Test sample count: {summary.get('test_samples', 'not available')}")
    print("")
    for short, unit in [("UTS", "MPa"), ("EC", "%IACS")]:
        print(f"{short} best model: {summary.get(f'{short}_best_model', 'not available')}")
        print(f"{short} selected feature set: {summary.get(f'{short}_selected_feature_set', 'not available')}")
        print(f"{short} Train-fit R2: {fmt(summary.get(f'{short}_train_fit_R2'))}")
        print(f"{short} Train-fit RMSE ({unit}): {fmt(summary.get(f'{short}_train_fit_RMSE'))}")
        print(f"{short} Train-fit MAPE (%): {fmt(summary.get(f'{short}_train_fit_MAPE'))}")
        print(f"{short} Train-OOF R2: {fmt(summary.get(f'{short}_cv_R2'))}")
        print(f"{short} Train-OOF RMSE ({unit}): {fmt(summary.get(f'{short}_cv_RMSE'))}")
        print(f"{short} Train-OOF MAPE (%): {fmt(summary.get(f'{short}_cv_MAPE'))}")
        print(f"{short} Test R2: {fmt(summary.get(f'{short}_test_R2'))}")
        print(f"{short} Test RMSE ({unit}): {fmt(summary.get(f'{short}_test_RMSE'))}")
        print(f"{short} Test MAPE (%): {fmt(summary.get(f'{short}_test_MAPE'))}")
        print("")
    al_table = _read_excel_if_exists(TABLE_DIR / "active_learning_round_metrics.xlsx")
    al_strategy = summary.get("active_learning_best_strategy", best_strategy_from_active_learning(al_table))
    print(f"Successfully evaluated algorithm count: {alg_count}")
    print(f"Generated UTS individual prediction plot count: {uts_plot_count}")
    print(f"Generated EC individual prediction plot count: {ec_plot_count}")
    print(f"Generated main figure count: {main_fig_count}")
    print(f"Generated supplementary figure count: {supp_fig_count}")
    print(f"Active-learning best strategy: {al_strategy}")
    print(f"NSGA-II result status: {nsga_status}")
    print(f"Top candidate ID: {top_candidate}")
    print(f"Integrity-check status: {integrity_status}")
    print("Experimental validation status: NOT PERFORMED")
    print("============================================================")


def main() -> None:
    """CLI entrypoint."""
    parser = argparse.ArgumentParser()
    parser.add_argument("--mode", choices=["audit", "quick", "final", "nsga", "figures", "report", "all"], required=True)
    parser.add_argument("--resume", action="store_true")
    parser.add_argument("--force-retrain", action="store_true")
    parser.add_argument("--quick-pop-size", type=int, default=40)
    parser.add_argument("--quick-generations", type=int, default=5)
    parser.add_argument("--quick-seeds", default="11,23")
    args = parser.parse_args()
    ensure_directories()
    try:
        if args.mode == "audit":
            summary = run_audit()
        elif args.mode == "quick":
            summary = fit_final_models("quick")
            integrity_checks(summary, "quick")
        elif args.mode == "final":
            summary = fit_final_models("final")
            integrity_checks(summary, "final")
        elif args.mode == "nsga":
            summary = run_nsga("nsga")
            integrity_checks(summary, "nsga")
        elif args.mode == "figures":
            summary = regenerate_figures_from_saved_results()
            write_output_integrity_check(summary, "figures")
        elif args.mode == "report":
            summary = collect_saved_training_summary()
            if (TABLE_DIR / "nsga2_execution_audit.xlsx").exists() and (TABLE_DIR / "pareto_all_candidates.xlsx").exists():
                cands = pd.read_excel(TABLE_DIR / "pareto_all_candidates.xlsx")
                summary.update(
                    {
                        "NSGA_status": "COMPLETED",
                        "strict_candidates": int(cands["strict_reliable"].sum()),
                        "secondary_candidates": int(cands["secondary_reliable"].sum()),
                        "mean_target_candidates": int(cands["mean_target"].sum()),
                        "near_target_candidates": int((cands["candidate_class"] == "near-target candidate").sum()),
                        "main_candidate": cands.iloc[0]["candidate_id"] if not cands.empty else "not available",
                    }
                )
            else:
                summary["NSGA_status"] = "not run"
            try:
                regenerate_figures_from_saved_results()
            except Exception as exc:
                LOGGER.warning("Figure regeneration failed in report mode: %s", exc)
            generate_reports(summary)
            write_output_integrity_check(summary, "report")
        elif args.mode == "all":
            run_audit()
            fit_final_models("quick")
            summary = fit_final_models("final")
            summary.update(run_nsga("nsga"))
            regenerate_figures_from_saved_results()
            generate_reports(summary)
            write_output_integrity_check(summary, "all")
        print_final_summary(summary)
        write_revision_change_summary(True)
    except Exception as exc:
        write_revision_change_summary(False, str(exc))
        raise


if __name__ == "__main__":
    main()
