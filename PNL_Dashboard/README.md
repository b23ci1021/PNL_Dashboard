# Europe SBU — P&L Performance Dashboard

An interactive Streamlit dashboard for the Europe SBU P&L workbook, built on
the **Base Data** (transaction-level) and **PNL Summary** structure of the
source file.

**Data source:** the dashboard has no bundled data of any kind. On load it
shows a landing page asking you to upload your P&L workbook. Everything —
KPIs, charts, drilldowns, and tables — is computed live, in your browser
session, from the `.xlsb` file you upload. Nothing is written to disk or
persisted between sessions or users.

## Features

- **Upload-only data source** — a sidebar `.xlsb` uploader is the single
  entry point for data. Until a file is uploaded, a landing page prompts:
  *"Please upload a P&L (.xlsb) file to begin analysis."*
- **KPI header** — Revenue, Contribution / Gross / Managed Margin, Managed
  Margin %, Total Direct Cost, each with a vs-prior-period delta.
- **Gauge row** — visual Revenue / Contribution Margin / Managed Margin /
  Profitability % dials.
- **Overview & Dynamics tab** — monthly Revenue / Cost / Margin combo chart,
  Revenue & Margin by Customer Group, current-vs-prior-period comparison table.
- **Hierarchy Drilldown tab** — a true 3-level **Customer Group → Engagement
  Name → Program Name** drilldown, offered three ways:
  1. **Treemap** — click any box to zoom in a level, click the breadcrumb to
     zoom back out.
  2. **Sunburst** — click a ring segment to drill in, click the centre to
     step back out.
  3. **Guided cascade** — three linked dropdowns (Customer Group →
     Engagement → Program) with live KPIs, a breakdown chart for whichever
     level you're on, and an expandable raw-rows table.
- **PNL Summary tab** — parsed directly from the workbook's own "PNL Summary"
  pivot sub-sheet (not recomputed from Base Data): expense structure chart,
  a Revenue → Managed Margin waterfall bridge, monthly trend charts, and a
  full monthly detail table, all colour-matched to the source sheet's own
  highlight colours.
- **Data Explorer tab** — the fully filtered table with a CSV export.
- **All filters** — Period, IBU Name, Service Line, and a cascading
  Customer Group → Engagement → Program hierarchy filter, with a one-click
  reset.

## Running it

```bash
pip install -r requirements.txt
streamlit run app.py
```

The app opens at `http://localhost:8501`.

## Expected file format

The uploaded `.xlsb` workbook should contain:

- A **`Base Data`** sheet (or a sheet with "base" in its name) with, at
  minimum, these columns:
  - **Hierarchy:** `Customer Group Description`, `Engagement Name`, `Program Name`
  - **Time:** `Fiscal Year`, `Month` (JAN…DEC)
  - **Optional dimensions:** `IBU Name`, `Service Line Description`,
    `Customer Name`, `Sales SBU Name`
  - **Measures (numeric):** `Revenue Total`, `Salary Total`,
    `Travel Total Cost`, `Total Sub-con expenses`, `Bought Out Cost`,
    `Cloud Services`, `Contribution Margin`, `Total Direct Cost`,
    `Gross Margin`, `Sales & Marketing Total`, `G&A Total`, `SG&A`,
    `Managed Margin` (see `data_loader.py::BASE_MEASURES` for the full list)
- A **`PNL Summary`** sheet (pivot-style), used only by the PNL Summary tab.

Missing optional Base Data columns are auto-filled with 0 / "Unspecified"
rather than crashing the app, so partial extracts still work. If no
`PNL Summary` sheet is found, that tab simply shows a message — the rest
of the dashboard is unaffected.

## Project structure

```
.
├── app.py                     # Streamlit UI, charts, tabs, landing page
├── data_loader.py             # .xlsb upload handling, cleaning, KPI aggregation
├── pnl_summary_reader.py      # Parses the "PNL Summary" sub-sheet directly
├── requirements.txt
└── .streamlit/
    └── config.toml            # Theme
```

No sample data, snapshots, or company data of any kind are included in this
repository — every figure the dashboard shows comes from the file a user
uploads in their own session.

## Notes on `.xlsb` uploads

Reading `.xlsb` (Excel Binary Workbook) needs the `pyxlsb` package, which is
already listed in `requirements.txt`.

## Deploying to Streamlit Community Cloud

This app has no local file dependencies and no server-side storage, so it
deploys as-is:

1. Push this repository to GitHub (source code only — see above).
2. On [share.streamlit.io](https://share.streamlit.io), create a new app
   pointing at this repo and `app.py`.
3. Streamlit Cloud installs `requirements.txt` automatically. No secrets or
   extra configuration are required.
