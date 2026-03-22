#!/usr/bin/env python3
"""
BUSA2020 / data-vis Assignment 1 — end-to-end pipeline (single file).

- Reads ONLY from ``datasets/`` (never writes there).
- Optional reference downloads go to ``downloads/``.
- Checkpoints every major step under ``checkpoints/``.
- Final Excel workbook under ``outputs/``.

Run: ``uv run python assignment_canterbury_pipeline.py``
"""

from __future__ import annotations

import io
import json
import re
import sys
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Any, Literal

import matplotlib.dates as mdates
import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
import requests
from openpyxl import Workbook
from openpyxl.drawing.image import Image as XLImage
from openpyxl.styles import Alignment, Font
from openpyxl.utils.dataframe import dataframe_to_rows

# ---------------------------------------------------------------------------
# Configuration (edit student fields for submission)
# ---------------------------------------------------------------------------

PROJECT_ROOT = Path(__file__).resolve().parent
DATASETS = PROJECT_ROOT / "datasets"
DOWNLOADS = PROJECT_ROOT / "downloads"
CHECKPOINTS = PROJECT_ROOT / "checkpoints"
OUTPUTS = PROJECT_ROOT / "outputs"

STUDENT_NAME = "Your Name"
STUDENT_ID = "Your Student ID"
LGA_HISTORICAL = "Canterbury"
LGA_CODE_PRE2017 = 1550
LGA_2021_LABEL = "Canterbury-Bankstown"
POSTCODE_NOTE = "2193"

# Default inputs (TA-provided; names may differ slightly from DCJ links)
PATH_PRE2017 = DATASETS / "Sales_GMR_Trend_91q1-17q1 - Until 2017.xls"
PATH_2021 = DATASETS / "issue-137-sales-tables-june-2021-quarter.xlsx"
PATH_CPI = DATASETS / "Table 9.xlsx"

REFERENCE_SOURCES = [
    {
        "name": "DCJ sales March 2017 metro LGAs (issue 120)",
        "url": "https://dcj.nsw.gov.au/content/dam/dcj/dcj-website/documents/about-us/families-and-communities-statistics/housing-and-rent-sales/previous-rent-and-sales-reports/issue-120-sales-march-2017-metro-lgas.xls",
        "expected_local_globs": ["*2017*.xls", "*metro*", "*issue*120*"],
        "notes": "Local file is a GMR quarterly median trend to Mar Qtr 2017 (All / Non-strata / Strata). "
        "Filename may differ from the URL; structure matches metro LGA quarterly medians.",
    },
    {
        "name": "DCJ sales June 2021 (issue 137)",
        "url": "https://dcj.nsw.gov.au/content/dam/dcj/dcj-website/documents/about-us/families-and-communities-statistics/housing-and-rent-sales/previous-rent-and-sales-reports/issue-137-sales-tables-june-2021.xlsx",
        "expected_local_globs": ["*issue*137*", "*2021*quarter*.xlsx"],
    },
    {
        "name": "ABS 6401.0 CPI — Table 9 workbook",
        "url": "https://www.abs.gov.au/statistics/economy/price-indexes-and-inflation/consumer-price-index-australia/latest-release",
        "expected_local_globs": ["Table 9.xlsx", "*6401*"],
        "notes": "Use 'Index Numbers ; All groups CPI ; Sydney' (Series A2325806K), June quarter per year.",
    },
]

CPI_SERIES_ID = "A2325806K"
CPI_BASE_YEAR_REAL = 2017  # express real series in June-2017 dollars


# ---------------------------------------------------------------------------
# Utilities
# ---------------------------------------------------------------------------


def _mkdir(p: Path) -> None:
    p.mkdir(parents=True, exist_ok=True)


def _save_checkpoint(name: str, df: pd.DataFrame | None = None, obj: Any = None) -> Path:
    _mkdir(CHECKPOINTS)
    stem = CHECKPOINTS / name
    if df is not None:
        path = stem.with_suffix(".csv")
        df.to_csv(path, index=False)
        return path
    if obj is not None:
        path = stem.with_suffix(".json")
        path.write_text(json.dumps(obj, indent=2, default=str), encoding="utf-8")
        return path
    raise ValueError("Provide df or obj")


def _word_count(text: str) -> int:
    return len(re.findall(r"[A-Za-z0-9']+", text))


def _parse_quarter_cell(cell: Any) -> pd.Timestamp | None:
    if cell is None or (isinstance(cell, float) and np.isnan(cell)):
        return None
    if isinstance(cell, datetime):
        return pd.Timestamp(cell)
    s = str(cell).strip()
    if not s or s == "nan":
        return None
    ts = pd.to_datetime(s, format="%b-%y", errors="coerce")
    if pd.isna(ts):
        ts = pd.to_datetime(s, errors="coerce")
    if pd.isna(ts):
        return None
    return pd.Timestamp(ts)


def _flag_is_unreliable(flag: Any) -> bool:
    if flag is None or (isinstance(flag, float) and np.isnan(flag)):
        return False
    t = str(flag).strip().lower()
    return t in {"s", "-", "s!"}


def _price_cell_ok(value: Any, flag: Any) -> tuple[bool, float | None]:
    if _flag_is_unreliable(flag):
        return False, None
    if value is None or (isinstance(value, float) and np.isnan(value)):
        return False, None
    if isinstance(value, str):
        v = value.strip()
        if v in {"", "-", "–", "—"}:
            return False, None
        try:
            return True, float(v)
        except ValueError:
            return False, None
    try:
        x = float(value)
    except (TypeError, ValueError):
        return False, None
    if not np.isfinite(x):
        return False, None
    return True, x


# ---------------------------------------------------------------------------
# Step 0 — verify sources (optional download)
# ---------------------------------------------------------------------------


def step_verify_and_optional_download(download: bool = False) -> dict[str, Any]:
    _mkdir(DOWNLOADS)
    report: dict[str, Any] = {
        "datasets_dir": str(DATASETS),
        "files_expected": {},
        "downloads_attempted": [],
    }

    def _exists_pattern(globs: list[str]) -> list[str]:
        hits: list[str] = []
        for g in globs:
            hits.extend(str(p.name) for p in DATASETS.glob(g) if p.is_file())
        return sorted(set(hits))

    for src in REFERENCE_SOURCES:
        hits = _exists_pattern(src.get("expected_local_globs", []))
        report["files_expected"][src["name"]] = {
            "matching_filenames_in_datasets": hits,
            "url": src["url"],
            "note": src.get("notes"),
        }

    report["pre2017_path_exists"] = PATH_PRE2017.is_file()
    report["issue137_path_exists"] = PATH_2021.is_file()
    report["cpi_table9_exists"] = PATH_CPI.is_file()

    if download:
        for src in REFERENCE_SOURCES:
            url = src["url"]
            fname = url.rsplit("/", 1)[-1].split("?")[0] or "download.bin"
            target = DOWNLOADS / fname
            try:
                r = requests.get(url, timeout=60)
                r.raise_for_status()
                target.write_bytes(r.content)
                report["downloads_attempted"].append({"url": url, "saved": str(target)})
            except Exception as e:  # noqa: BLE001
                report["downloads_attempted"].append({"url": url, "error": str(e)})

    _save_checkpoint("00_verify_sources", obj=report)
    return report


# ---------------------------------------------------------------------------
# Step 1 — CPI (June quarter, Sydney All groups CPI)
# ---------------------------------------------------------------------------


def load_cpi_june_series(table9_path: Path) -> pd.DataFrame:
    df = pd.read_excel(table9_path, "Data1", header=None)
    col_idx = None
    for j in range(df.shape[1]):
        h = df.iloc[0, j]
        if not isinstance(h, str) or not h.strip():
            continue
        if "All groups CPI ;" in h and "Sydney" in h:
            if "excluding" in h.lower() or "component" in h.lower():
                continue
            if "including deposit" in h.lower():
                continue
            col_idx = j
            break
    if col_idx is None:
        raise RuntimeError("Could not locate All groups CPI Sydney column in Table 9 / Data1.")

    sid = str(df.iloc[9, col_idx]).strip()
    if CPI_SERIES_ID not in sid:
        # still proceed if description matched
        pass

    body = df.iloc[10:, [0, col_idx]].copy()
    body.columns = ["period", "cpi"]
    body = body.dropna(subset=["cpi"])
    body["period"] = pd.to_datetime(body["period"], errors="coerce")
    body = body.dropna(subset=["period"])
    body["cpi"] = pd.to_numeric(body["cpi"], errors="coerce")
    body = body.dropna(subset=["cpi"])
    june = body[body["period"].dt.month == 6].copy()
    june["year"] = june["period"].dt.year
    june = june.rename(columns={"cpi": "cpi_june"})
    out = june[["year", "cpi_june"]].sort_values("year").reset_index(drop=True)
    _save_checkpoint("01_cpi_june_sydney", df=out.assign(series_id=sid))
    return out


# ---------------------------------------------------------------------------
# Step 2 — Pre-2017 GMR wide → long
# ---------------------------------------------------------------------------

SheetKey = Literal["ad", "ns", "s"]


def _sheet_dwelling_label(key: SheetKey) -> str:
    return {"ad": "All dwellings", "ns": "Non strata", "s": "Strata"}[key]


def parse_gmr_quarterly_medians(xls_path: Path) -> pd.DataFrame:
    frames: list[pd.DataFrame] = []
    for key in ("ad", "ns", "s"):
        raw = pd.read_excel(xls_path, key, header=None, engine="xlrd")
        header_row = 3
        quarters: list[pd.Timestamp] = []
        for c in range(3, raw.shape[1], 2):
            q = _parse_quarter_cell(raw.iloc[header_row, c])
            if q is None:
                continue
            quarters.append(q)

        records: list[dict[str, Any]] = []
        for ridx in range(4, len(raw)):
            code = raw.iloc[ridx, 0]
            if pd.isna(code):
                continue
            try:
                code_int = int(float(code))
            except (TypeError, ValueError):
                continue
            name = raw.iloc[ridx, 2]
            lga_name = None if pd.isna(name) else str(name).strip()

            for qi, qdate in enumerate(quarters):
                c = 3 + qi * 2
                if c + 1 >= raw.shape[1]:
                    break
                val, flag = raw.iloc[ridx, c], raw.iloc[ridx, c + 1]
                ok, price = _price_cell_ok(val, flag)
                if not ok:
                    continue
                records.append(
                    {
                        "lga_code": code_int,
                        "lga_name": lga_name,
                        "dwelling_type": _sheet_dwelling_label(key),  # type: ignore[arg-type]
                        "quarter_end": qdate,
                        "median_price_nominal_000": price,
                        "year": int(qdate.year),
                    }
                )
        frames.append(pd.DataFrame.from_records(records))

    out = pd.concat(frames, ignore_index=True)
    _save_checkpoint("02_gmr_long_nominal", df=out)
    return out


# ---------------------------------------------------------------------------
# Step 3 — attach CPI + real (June-2017 dollars)
# ---------------------------------------------------------------------------


def attach_cpi_and_real_prices(long_df: pd.DataFrame, cpi_june: pd.DataFrame) -> pd.DataFrame:
    cpi_map = cpi_june.set_index("year")["cpi_june"]
    base_cpi = float(cpi_map.loc[CPI_BASE_YEAR_REAL])

    def _cpi_for_year(y: int) -> float | None:
        if y not in cpi_map.index:
            return None
        return float(cpi_map.loc[y])

    rows = long_df.copy()
    rows["cpi_june_obs_year"] = rows["year"].map(_cpi_for_year)
    rows = rows.dropna(subset=["cpi_june_obs_year"])
    rows["median_real_jun2017_000"] = rows["median_price_nominal_000"] * (base_cpi / rows["cpi_june_obs_year"])
    _save_checkpoint("03_gmr_with_real_prices", df=rows)
    return rows


# ---------------------------------------------------------------------------
# Step 4 — Focus LGAs + clean (exclude unreliable flags already excluded)
# ---------------------------------------------------------------------------


def subset_analysis_frame(real_df: pd.DataFrame) -> pd.DataFrame:
    """Keep Canterbury + Greater Sydney (code 0) for modelling / charts."""
    keep_codes = {0, LGA_CODE_PRE2017}
    sub = real_df[real_df["lga_code"].isin(keep_codes)].copy()
    _save_checkpoint("04_focus_canterbury_and_greater_sydney", df=sub)
    return sub


# ---------------------------------------------------------------------------
# Step 5 — Issue 137 (2021) medians
# ---------------------------------------------------------------------------


def parse_issue137_lga(path: Path, lga_exact: str) -> pd.DataFrame:
    raw = pd.read_excel(path, "LGA", header=None)
    hdr = 6
    df = raw.iloc[hdr + 1 :].copy()
    df.columns = raw.iloc[hdr].tolist()
    col_gmr = "Greater Metropolitan Region (GMR)"
    col_lga = "Local Government Area (LGA)"
    col_med = "Median Sales Price\n$'000s"
    col_sales = "Sales\nNo."
    col_dt = "DwellingType"
    m = (
        (df[col_lga].astype(str).str.strip() == lga_exact)
        & (df[col_gmr].astype(str).str.strip() == "Total")
    )
    out = df.loc[m, [col_lga, col_dt, col_med, col_sales]].copy()
    out = out.rename(
        columns={
            col_lga: "lga",
            col_dt: "dwelling_type",
            col_med: "median_nominal_000",
            col_sales: "sales_no",
        }
    )
    out["median_nominal_000"] = pd.to_numeric(out["median_nominal_000"], errors="coerce")
    out = out.dropna(subset=["median_nominal_000"])
    out = out.drop_duplicates(subset=["dwelling_type"], keep="first")
    _save_checkpoint("05_issue137_focus_rows", df=out)
    return out


def convert_2021_to_real(
    issue_df: pd.DataFrame,
    cpi_june: pd.DataFrame,
    year_obs: int = 2021,
) -> pd.DataFrame:
    cmap = cpi_june.set_index("year")["cpi_june"]
    base_cpi = float(cmap.loc[CPI_BASE_YEAR_REAL])
    cpi_obs = float(cmap.loc[year_obs])
    out = issue_df.copy()
    out["median_real_jun2017_000"] = out["median_nominal_000"] * (base_cpi / cpi_obs)
    _save_checkpoint("06_issue137_real_jun2017_dollars", df=out)
    return out


# ---------------------------------------------------------------------------
# Step 6 — Metrics for narrative / tables
# ---------------------------------------------------------------------------


@dataclass
class TrendMetrics:
    dwelling_type: str
    start_q: pd.Timestamp
    end_q: pd.Timestamp
    years: float
    start_real: float
    end_real: float
    total_return: float
    cagr: float
    vol_yoy: float


def _compute_trend(real_sub: pd.DataFrame, lga_code: int, dwelling: str) -> TrendMetrics | None:
    s = real_sub[(real_sub["lga_code"] == lga_code) & (real_sub["dwelling_type"] == dwelling)].sort_values(
        "quarter_end"
    )
    if s.empty:
        return None
    s = s.dropna(subset=["median_real_jun2017_000"])
    if len(s) < 6:
        return None
    start = s.iloc[0]
    end = s.iloc[-1]
    t0, t1 = start["quarter_end"], end["quarter_end"]
    p0, p1 = float(start["median_real_jun2017_000"]), float(end["median_real_jun2017_000"])
    years = (t1 - t0).days / 365.25
    if years <= 0 or p0 <= 0:
        return None
    total = p1 / p0 - 1.0
    cagr = (p1 / p0) ** (1 / years) - 1 if years > 0 else float("nan")
    s = s.assign(
        yoy=s["median_real_jun2017_000"].pct_change(4),
    )
    vol = float(s["yoy"].dropna().std())
    return TrendMetrics(
        dwelling_type=dwelling,
        start_q=pd.Timestamp(t0),
        end_q=pd.Timestamp(t1),
        years=float(years),
        start_real=p0,
        end_real=p1,
        total_return=float(total),
        cagr=float(cagr),
        vol_yoy=float(vol),
    )


def build_metrics_table(real_sub: pd.DataFrame) -> pd.DataFrame:
    rows: list[dict[str, Any]] = []
    for d in ["All dwellings", "Non strata", "Strata"]:
        cm = _compute_trend(real_sub, LGA_CODE_PRE2017, d)
        sm = _compute_trend(real_sub, 0, d)
        if cm is None:
            continue
        rel_cagr = float(cm.cagr - (sm.cagr if sm else np.nan))
        rows.append(
            {
                "dwelling_type": d,
                "canterbury_cagr_real": cm.cagr,
                "greater_sydney_cagr_real": sm.cagr if sm else np.nan,
                "excess_cagr_vs_sydney": rel_cagr,
                "canterbury_vol_yoy_real": cm.vol_yoy,
                "greater_sydney_vol_yoy_real": sm.vol_yoy if sm else np.nan,
                "window_start": cm.start_q.date().isoformat(),
                "window_end": cm.end_q.date().isoformat(),
            }
        )

    out = pd.DataFrame(rows)
    _save_checkpoint("07_metrics_trends", df=out)
    return out


# ---------------------------------------------------------------------------
# Step 7 — Charts (matplotlib) → bytes for Excel
# ---------------------------------------------------------------------------


def _fig_to_png_bytes() -> bytes:
    buf = io.BytesIO()
    plt.savefig(buf, format="png", dpi=160, bbox_inches="tight")
    plt.close()
    buf.seek(0)
    return buf.read()


def _use_plot_style() -> None:
    for name in ("seaborn-v0_8-whitegrid", "seaborn-whitegrid", "ggplot"):
        try:
            plt.style.use(name)
            return
        except OSError:
            continue


def chart_q1_growth_context(real_sub: pd.DataFrame) -> bytes:
    """Real medians: Canterbury vs Greater Sydney (all dwellings)."""
    _use_plot_style()
    fig, ax = plt.subplots(figsize=(9, 4.5))
    for code, label in [(LGA_CODE_PRE2017, f"{LGA_HISTORICAL} (code {LGA_CODE_PRE2017})"), (0, "Greater Sydney")]:
        s = real_sub[
            (real_sub["lga_code"] == code) & (real_sub["dwelling_type"] == "All dwellings")
        ].sort_values("quarter_end")
        ax.plot(s["quarter_end"], s["median_real_jun2017_000"], linewidth=2, label=label)
    ax.set_title("Median sale price (real, June-2017 $'000) - All dwellings")
    ax.set_ylabel("Real median ($'000)")
    ax.xaxis.set_major_locator(mdates.YearLocator(2))
    ax.xaxis.set_major_formatter(mdates.DateFormatter("%Y"))
    ax.legend()
    fig.autofmt_xdate()
    return _fig_to_png_bytes()


def chart_q2_strata_nonstrata_risk(real_sub: pd.DataFrame) -> bytes:
    """Show divergence / volatility: strata vs non-strata for Canterbury (real)."""
    _use_plot_style()
    fig, ax = plt.subplots(figsize=(9, 4.5))
    sub = real_sub[real_sub["lga_code"] == LGA_CODE_PRE2017]
    for d, lab in [("Non strata", "Non-strata"), ("Strata", "Strata")]:
        s = sub[sub["dwelling_type"] == d].sort_values("quarter_end")
        ax.plot(s["quarter_end"], s["median_real_jun2017_000"], linewidth=2, label=f"{lab} - {LGA_HISTORICAL}")
    ax.set_title("Canterbury: strata vs non-strata medians (real, June-2017 $'000)")
    ax.set_ylabel("Real median ($'000)")
    ax.legend()
    ax.xaxis.set_major_locator(mdates.YearLocator(2))
    ax.xaxis.set_major_formatter(mdates.DateFormatter("%Y"))
    fig.autofmt_xdate()
    return _fig_to_png_bytes()


def chart_q4_2021_bridge(real_sub: pd.DataFrame, issue_real: pd.DataFrame) -> bytes:
    """Index paths ending Mar-2017 vs implied 2021 point from issue 137 (real $)."""
    s = real_sub[
        (real_sub["lga_code"] == LGA_CODE_PRE2017) & (real_sub["dwelling_type"] == "All dwellings")
    ].sort_values("quarter_end")
    if s.empty:
        return chart_q1_growth_context(real_sub)
    base = float(s["median_real_jun2017_000"].iloc[0])
    idx = s.assign(indexed=100 * s["median_real_jun2017_000"] / base)
    _use_plot_style()
    fig, ax = plt.subplots(figsize=(9, 4.5))
    ax.plot(idx["quarter_end"], idx["indexed"], color="C0", linewidth=2, label="Canterbury indexed (real)")
    row = issue_real[issue_real["dwelling_type"].astype(str).str.lower() == "total"]
    if row.empty:
        row = issue_real.iloc[[0]]
    y2021 = float(row.iloc[0]["median_real_jun2017_000"])
    idx2021 = 100 * y2021 / base
    ax.scatter(
        [pd.Timestamp("2021-06-01")],
        [idx2021],
        color="C3",
        s=80,
        zorder=5,
        label=f"{LGA_2021_LABEL} (Jun-2021, mapped to real)",
    )
    ax.axvline(pd.Timestamp("2016-05-15"), color="0.7", linestyle="--", linewidth=1, label="2016 councils merger*")
    ax.set_title("Indexed real median (first quarter = 100) with 2021 combined LGA point")
    ax.set_ylabel("Index")
    ax.legend(loc="best", fontsize=8)
    fig.text(
        0.01,
        0.01,
        "*Merger timing note: administrative change; 2021 label is Canterbury-Bankstown.",
        fontsize=7,
        color="0.35",
    )
    fig.subplots_adjust(bottom=0.18)
    return _fig_to_png_bytes()


# ---------------------------------------------------------------------------
# Step 8 — Draft notes (word-limited) + Excel workbook
# ---------------------------------------------------------------------------


def _draft_notes(metrics: pd.DataFrame, issue_real: pd.DataFrame) -> dict[str, str]:
    """Heuristic drafts - refine for your voice; counts enforced."""
    ad = metrics[metrics["dwelling_type"] == "All dwellings"].iloc[0].to_dict()
    cagr_c = float(ad.get("canterbury_cagr_real", float("nan")))
    cagr_s = float(ad.get("greater_sydney_cagr_real", float("nan")))
    exc = float(ad.get("excess_cagr_vs_sydney", float("nan")))

    tot = issue_real[issue_real["dwelling_type"].astype(str).str.lower() == "total"].iloc[0]
    m21 = float(tot["median_real_jun2017_000"])

    if exc > 0.001:
        q1_tail = (
            "Non-strata results in particular show a higher long-run real CAGR than the broad metro benchmark on this measure."
        )
    elif exc < -0.001:
        q1_tail = (
            "Despite a lower all-dwelling CAGR than Greater Sydney, the level path can still look relatively affordable "
            "versus inner areas, which some long-horizon buyers value."
        )
    else:
        q1_tail = "All-dwelling growth is broadly in line with Greater Sydney on this CAGR window."

    q1 = (
        f"From {ad['window_start']} to {ad['window_end']}, {LGA_HISTORICAL}'s real median (June-2017 dollars) "
        f"for all dwellings rose at about {cagr_c*100:.2f}% per year vs Greater Sydney's {cagr_s*100:.2f}%, "
        f"an excess CAGR near {exc*100:.2f} percentage points. {q1_tail}"
    )
    q2 = (
        "Risk remains material: medians are noisy, strata and non-strata paths diverge, and some periods show "
        "plateaus or drawdowns versus the prior peak. Compared with a broad benchmark, a single-LGA bet concentrates "
        "idiosyncratic shock. Transaction-count caveats in the source tables also mean some quarters are statistically weak."
    )
    q3 = (
        "On pre-2018 evidence alone I would be cautiously positive for a long horizon, but only with diversification "
        "and liquidity buffers; medians are not a guarantee of individual asset performance."
    )
    q4 = (
        f"Jun-2021 combined {LGA_2021_LABEL} medians map to about ${m21:.0f}k in Jun-2017 real terms for all dwellings "
        "(see table). Check whether your pre-2017 growth story continued after the merger label change; treat the 2021 row "
        "as a coarse update, not a full forecast."
    )

    def _clip_words(text: str, limit: int) -> str:
        words = text.split()
        if len(words) <= limit:
            return text
        return " ".join(words[:limit]).rstrip(",;:") + "..."

    out = {
        "q1_good": _clip_words(q1, 100),
        "q2_bad": _clip_words(q2, 100),
        "q3_recommend": _clip_words(q3, 50),
        "q4_reflect": _clip_words(q4, 100),
    }
    for k, v in out.items():
        assert _word_count(v) <= {"q1_good": 100, "q2_bad": 100, "q3_recommend": 50, "q4_reflect": 100}[k], (
            k,
            _word_count(v),
        )
    return out


def _add_notes_sheet(
    wb: Workbook,
    title: str,
    notes: str,
    table: pd.DataFrame | None,
    image_png: bytes | None,
) -> None:
    ws = wb.create_sheet(title)
    ws["A1"] = "Explanatory notes (word-limited draft — edit in Excel)"
    ws["A1"].font = Font(bold=True, size=12)
    ws["A2"] = notes
    ws["A2"].alignment = Alignment(wrap_text=True)
    ws.column_dimensions["A"].width = 110

    start_row = 5
    if table is not None and not table.empty:
        ws.cell(row=start_row, column=1, value="Key figures")
        ws.cell(row=start_row, column=1).font = Font(bold=True)
        start_row += 1
        for r in dataframe_to_rows(table, index=False, header=True):
            ws.append(r)
        start_row += len(table) + 3

    if image_png:
        img = XLImage(io.BytesIO(image_png))
        img.anchor = f"A{start_row}"
        ws.add_image(img)


def build_excel_workbook(
    metrics: pd.DataFrame,
    notes: dict[str, str],
    png_q1: bytes,
    png_q2: bytes,
    png_q4: bytes,
    issue_real: pd.DataFrame,
) -> Path:
    _mkdir(OUTPUTS)
    out_path = OUTPUTS / f"submission_{LGA_HISTORICAL.replace(' ', '_')}_draft.xlsx"

    wb = Workbook()
    # Cover
    cov = wb.active
    cov.title = "Cover"
    cov["A1"] = "Property investment brief — draft workbook (Python-generated)"
    cov["A1"].font = Font(bold=True, size=14)
    cov["A3"] = "Student name:"
    cov["B3"] = STUDENT_NAME
    cov["A4"] = "Student ID:"
    cov["B4"] = STUDENT_ID
    cov["A5"] = "Allocated LGA:"
    cov["B5"] = LGA_HISTORICAL
    cov["A6"] = "Postcode (your note):"
    cov["B6"] = POSTCODE_NOTE
    cov["A8"] = "Contents:"
    cov["A9"] = "1) Q1 - Why this LGA can look attractive (pre-2018 data only)"
    cov["A10"] = "2) Q2 - Why it can look unattractive (pre-2018 data only)"
    cov["A11"] = "3) Q3 - Overall recommendation (<=50 words; no chart required)"
    cov["A12"] = "4) Q4 - Reflection with Jun-2021 (issue 137) update"
    cov["A14"] = (
        "Method: medians from DCJ GMR quarterly file to Mar-2017; inflation adjustment uses ABS 6401.0 "
        "Sydney 'All groups CPI' June quarter as the annual CPI anchor; real = nominal * (CPI_Jun2017 / CPI_Jun_year)."
    )
    cov["A15"] = (
        "2021 rows use 'Canterbury-Bankstown' in issue-137 tables (administrative merger); compare cautiously to historical "
        f"'{LGA_HISTORICAL}'."
    )
    cov.column_dimensions["A"].width = 100
    cov.column_dimensions["B"].width = 40

    # Tables for sheets
    m_ad = metrics[metrics["dwelling_type"] == "All dwellings"].head(1)
    m_split = metrics[metrics["dwelling_type"].isin(["Strata", "Non strata"])].copy()

    _add_notes_sheet(
        wb,
        "Q1_Good_investment",
        notes["q1_good"],
        m_ad,
        png_q1,
    )
    _add_notes_sheet(
        wb,
        "Q2_Bad_investment",
        notes["q2_bad"],
        m_split,
        png_q2,
    )

    ws3 = wb.create_sheet("Q3_Recommendation")
    ws3["A1"] = "Recommendation (≤50 words — draft)"
    ws3["A1"].font = Font(bold=True, size=12)
    ws3["A2"] = notes["q3_recommend"]
    ws3["A2"].alignment = Alignment(wrap_text=True)
    ws3.column_dimensions["A"].width = 110

    tab2021 = issue_real.copy()
    _add_notes_sheet(
        wb,
        "Q4_Reflection_2021",
        notes["q4_reflect"],
        tab2021,
        png_q4,
    )

    wb.save(out_path)
    _save_checkpoint("08_submission_workbook_path", obj={"path": str(out_path)})
    return out_path


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------


def main(argv: list[str] | None = None) -> int:
    argv = argv or sys.argv[1:]
    download = "--download" in argv

    _mkdir(CHECKPOINTS)
    _mkdir(OUTPUTS)
    _mkdir(DOWNLOADS)

    if not PATH_PRE2017.is_file() or not PATH_2021.is_file() or not PATH_CPI.is_file():
        print("Missing expected files under datasets/. Expected:", file=sys.stderr)
        print(f"  {PATH_PRE2017.name}", file=sys.stderr)
        print(f"  {PATH_2021.name}", file=sys.stderr)
        print(f"  {PATH_CPI.name}", file=sys.stderr)
        return 1

    print("Step 0: Verifying local files vs assignment reference URLs...")
    rep = step_verify_and_optional_download(download=download)
    print(json.dumps({k: rep[k] for k in ("pre2017_path_exists", "issue137_path_exists", "cpi_table9_exists")}, indent=2))

    print("Step 1: CPI June series (Sydney All groups)...")
    cpi = load_cpi_june_series(PATH_CPI)

    print("Step 2-4: Pre-2017 quarterly medians -> real (Jun-2017 $)...")
    long_nom = parse_gmr_quarterly_medians(PATH_PRE2017)
    real_all = attach_cpi_and_real_prices(long_nom, cpi)
    focus = subset_analysis_frame(real_all)

    print("Step 5-6: Issue 137 (2021) + metrics...")
    iss = parse_issue137_lga(PATH_2021, LGA_2021_LABEL)
    iss_real = convert_2021_to_real(iss, cpi, year_obs=2021)
    metrics = build_metrics_table(focus)

    print("Step 7: Charts...")
    png1 = chart_q1_growth_context(focus)
    png2 = chart_q2_strata_nonstrata_risk(focus)
    png4 = chart_q4_2021_bridge(focus, iss_real)
    (CHECKPOINTS / "07_chart_q1.png").write_bytes(png1)
    (CHECKPOINTS / "07_chart_q2.png").write_bytes(png2)
    (CHECKPOINTS / "07_chart_q4.png").write_bytes(png4)

    print("Step 8: Draft notes + Excel workbook...")
    notes = _draft_notes(metrics, iss_real)
    out_xlsx = build_excel_workbook(metrics, notes, png1, png2, png4, iss_real)

    print("Done.")
    print(f"  Checkpoints: {CHECKPOINTS}")
    print(f"  Workbook:    {out_xlsx}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
