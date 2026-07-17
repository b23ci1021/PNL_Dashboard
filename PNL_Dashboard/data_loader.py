"""
Data loading & processing utilities for the Europe SBU P&L Dashboard.

Handles:
  - Loading a user-uploaded P&L workbook (.xlsb) — the ONLY data source
  - Column standardisation
  - Derived / recomputed measures (margins are recomputed from sums,
    never averaged, so they stay mathematically correct after filtering)

There is no bundled sample dataset and no local/hardcoded data source —
every number on the dashboard comes from whatever file the user uploads
in the current browser session.
"""

from __future__ import annotations
import io
import pandas as pd
import streamlit as st

MONTH_ORDER = ["JAN", "FEB", "MAR", "APR", "MAY", "JUN",
               "JUL", "AUG", "SEP", "OCT", "NOV", "DEC"]

HIERARCHY = ["Customer Group Description", "Engagement Name", "Program Name"]

# Core measures that must be present (summed, never averaged)
BASE_MEASURES = [
    "Revenue Offshore", "Revenue Onsite", "Revenue Bought Out", "Revenue Total",
    "Salary Costs Onsite", "Salary Costs Offshore", "Salary Total",
    "VISA & WP", "Travel Foreign", "Travel Inland", "Travel Total Cost",
    "Total Sub-con expenses", "Bought Out Cost", "Project Specific Expenses",
    "Anticipated Loss on FP Project", "Cloud Services", "Contribution Margin",
    "Buffer Cost", "Allocated Direct Cost", "Other Expenses", "Total Direct Cost",
    "Gross Margin", "Sales & Marketing Total", "G&A Total", "SG&A", "Managed Margin",
]

REQUIRED_COLUMNS = HIERARCHY + [
    "Fiscal Year", "Month", "IBU Name", "Service Line Description",
    "Sales SBU Name", "Customer Name",
] + BASE_MEASURES


def _standardize(df: pd.DataFrame) -> pd.DataFrame:
    """Clean column names, coerce types, add helper time columns."""
    df = df.copy()
    df.columns = [str(c).strip() for c in df.columns]

    # Make sure every expected numeric measure exists (fill 0 if a source
    # file is missing an optional column so the app never crashes).
    for col in BASE_MEASURES:
        if col not in df.columns:
            df[col] = 0.0
        df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0.0)

    for col in HIERARCHY + ["IBU Name", "Service Line Description", "Sales SBU Name", "Customer Name"]:
        if col not in df.columns:
            df[col] = "Unspecified"
        df[col] = df[col].astype(str).str.strip().replace({"nan": "Unspecified", "": "Unspecified", "-": "Unspecified"})

    if "Fiscal Year" not in df.columns:
        df["Fiscal Year"] = 0
    if "Month" not in df.columns:
        df["Month"] = "JAN"
    df["Month"] = df["Month"].astype(str).str.strip().str.upper()

    # Build a sortable period key + label (independent of the source's
    # own Month2/Qtr helper columns so it works for any uploaded file).
    month_num = {m: i + 1 for i, m in enumerate(MONTH_ORDER)}
    df["_month_num"] = df["Month"].map(month_num).fillna(1).astype(int)
    df["Period"] = df["Fiscal Year"].astype(str) + "-" + df["Month"]
    df["_period_sort"] = df["Fiscal Year"].astype(int) * 100 + df["_month_num"]
    # Display FY one year ahead of the source FY
    display_fy = df["Fiscal Year"].astype(int) + 1

    df["Period Label"] = (
        df["Month"].str.title() + " FY" + display_fy.astype(str)
    )
    # Recompute % margins from the summed base ($) figures so they are
    # always internally consistent, no matter how the data is sliced.
    return df


def _pick_sheet(sheet_names: list[str]) -> str:
    for candidate in ["Base Data", "BaseData", "Base_Data"]:
        for s in sheet_names:
            if s.strip().lower() == candidate.lower():
                return s
    # fall back: the sheet with the most plausible name, else the first one
    for s in sheet_names:
        if "base" in s.lower():
            return s
    return sheet_names[0]


@st.cache_data(show_spinner=False)
def load_uploaded_file(file_bytes: bytes, filename: str) -> pd.DataFrame:
    """Load the 'Base Data' extract from an uploaded .xlsb or .xlsx P&L workbook."""
    name = filename.lower()
    if name.endswith(".xlsb"):
        engine = "pyxlsb"
        try:
            import pyxlsb  # noqa: F401
        except ImportError as e:
            raise RuntimeError(
                "Reading .xlsb files needs the 'pyxlsb' package. "
                "Install it with:  pip install pyxlsb"
            ) from e
    elif name.endswith(".xlsx"):
        engine = "openpyxl"
        try:
            import openpyxl  # noqa: F401
        except ImportError as e:
            raise RuntimeError(
                "Reading .xlsx files needs the 'openpyxl' package. "
                "Install it with:  pip install openpyxl"
            ) from e
    else:
        raise ValueError("Only .xlsb or .xlsx P&L workbooks are supported.")

    buf = io.BytesIO(file_bytes)
    xls = pd.ExcelFile(buf, engine=engine)
    sheet = _pick_sheet(xls.sheet_names)
    df = pd.read_excel(xls, sheet_name=sheet)

    df = df.loc[:, ~df.columns.astype(str).str.contains("^Unnamed")]
    return _standardize(df)


def weighted_margin_pct(numerator_col_sum: float, denominator_col_sum: float) -> float:
    if denominator_col_sum == 0:
        return 0.0
    return numerator_col_sum / denominator_col_sum * 100


def aggregate_kpis(df: pd.DataFrame) -> dict:
    """Sum-level P&L roll-up for the current filtered slice."""
    s = df[BASE_MEASURES].sum()
    revenue = s["Revenue Total"]
    kpis = {
        "Revenue Total": s["Revenue Total"],
        "Salary Total": s["Salary Total"],
        "Travel Total Cost": s["Travel Total Cost"],
        "Total Sub-con expenses": s["Total Sub-con expenses"],
        "Bought Out Cost": s["Bought Out Cost"],
        "Cloud Services": s["Cloud Services"],
        "Contribution Margin": s["Contribution Margin"],
        "Total Direct Cost": s["Total Direct Cost"],
        "Gross Margin": s["Gross Margin"],
        "Sales & Marketing Total": s["Sales & Marketing Total"],
        "G&A Total": s["G&A Total"],
        "SG&A": s["SG&A"],
        "Managed Margin": s["Managed Margin"],
        "Contribution Margin %": weighted_margin_pct(s["Contribution Margin"], revenue),
        "Gross Margin %": weighted_margin_pct(s["Gross Margin"], revenue),
        "Managed Margin %": weighted_margin_pct(s["Managed Margin"], revenue),
    }
    return kpis
