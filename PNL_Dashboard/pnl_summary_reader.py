"""
Expense Structure (Tab 3) builder
===================================
Tab 3 no longer reads the workbook's "PNL Summary" pivot sub-sheet at all.
Every figure shown on this tab is now re-derived live from the "Base Data"
sheet (the same rows/measures the rest of the dashboard uses), grouped by
month, so it always matches the currently applied sidebar filters and stays
in sync with Base Data even if the source workbook's PNL Summary pivot is
stale, missing, or absent.

ROW_MAP maps: (Base Data column, display label, highlight colour)
"""

import pandas as pd

# (Base Data column name, display label, highlight colour)
ROW_MAP = [
    ("Revenue Total", "Revenue Total", "blue"),
    ("Salary Total", "Salary Total", "purple"),
    ("Total Sub-con expenses", "Sub-Con Expenses Total", "purple"),
    ("Contribution Margin", "Contribution Margin", "cyan"),
    ("Total Direct Cost", "Total Direct Cost", "green"),
    ("Gross Margin", "Gross Margin", "cyan"),
    ("Sales & Marketing Total", "Sales & Marketing Total", "purple"),
    ("G&A Total", "G&A Total", "purple"),
    ("SG&A", "SG&A", "purple"),
    ("Managed Margin", "Managed Margin", "blue"),
]

# Kept under the old name too, for backwards-compatible imports.
PNL_SUMMARY_ROW_MAP = ROW_MAP

HIGHLIGHT_COLORS = {
    "blue": "#0F9ED5",
    "purple": "#A02B93",
    "cyan": "#00B0F0",
    "green": "#196B24",
}


def build_pnl_summary_from_base(df: pd.DataFrame):
    """
    Re-derive the Tab 3 "Expense Structure" figures directly from the
    (already filtered) Base Data dataframe, grouped by month.

    Returns:
        {
            "Revenue Total": {"JAN": 123, "FEB": 456, ..., "Grand Total": 999},
            ...
            "_months_in_order": ["JAN", "FEB", ...],
        }
    """
    if df is None or df.empty:
        return None

    base_cols = [c for c, _, _ in ROW_MAP if c in df.columns]
    if not base_cols:
        return None

    monthly = (
        df.groupby(["Month", "_month_num"], as_index=False)[base_cols]
        .sum()
        .sort_values("_month_num")
    )
    months_in_order = monthly["Month"].tolist()

    out = {}
    for col, label, _hl in ROW_MAP:
        if col not in df.columns:
            continue
        row_vals = {m: float(v) for m, v in zip(monthly["Month"], monthly[col])}
        row_vals["Grand Total"] = float(df[col].sum())
        out[label] = row_vals

    out["_months_in_order"] = months_in_order
    return out if len(out) > 1 else None
