#!/usr/bin/env python3

"""

pptx_reporter_plus.py — Data → PPTX with analytics, charts, and images.

Features

- Loads CSV or Excel

- Summary stats for numeric columns

- Outliers via IQR and Z-score (|z| > 3 by default)

- Problem area flags (missingness, outliers, coefficient of variation)

- Histograms (mean/median/±3σ) & boxplots

- Categorical bar charts (top-N)

- Correlation heatmap across numeric columns

- Optional time-series charts with rolling mean (if a date column is provided)

- "Worst offenders" slide showing rows with largest absolute z-scores

- Optional logo and images folder to include in the deck

- Clean widescreen PPTX output


Usage

  python pptx_reporter_plus.py --in data.xlsx --sheet "Sheet1" --out report.pptx --title "QA Review" --images ./imgs --logo ./imgs/logo.png

  python pptx_reporter_plus.py --in data.csv --out report.pptx --date-col Timestamp --rolling 7


Dependencies

  pip install pandas numpy matplotlib python-pptx

"""


import argparse

import os

import sys

import math

import textwrap

from pathlib import Path


import numpy as np

import pandas as pd


import matplotlib

matplotlib.use("Agg")  # headless

import matplotlib.pyplot as plt


from pptx import Presentation

from pptx.util import Inches, Pt

from pptx.enum.text import PP_ALIGN

from pptx.dml.color import RGBColor


# ---------------------- I/O helpers ----------------------


def load_data(path, sheet=None):

    p = Path(path)

    if not p.exists():

        raise FileNotFoundError(f"Input not found: {p}")

    if p.suffix.lower() in [".csv", ".txt"]:

        df = pd.read_csv(p)

    elif p.suffix.lower() in [".xlsx", ".xls"]:

        df = pd.read_excel(p, sheet_name=sheet or 0)

    else:

        raise ValueError("Unsupported file type. Use .csv, .xlsx, or .xls")

    return df


def ensure_dir(path):

    Path(path).mkdir(parents=True, exist_ok=True)


def safe_str(x, max_len=60):

    s = str(x)

    return s if len(s) <= max_len else s[:max_len-1] + "…"


# ---------------------- Stats helpers ----------------------


def iqr_outliers(series: pd.Series):

    s = pd.to_numeric(series, errors="coerce")

    s = s.dropna()

    if s.empty:

        return pd.Series([False]*len(series), index=series.index)

    q1 = s.quantile(0.25)

    q3 = s.quantile(0.75)

    iqr = q3 - q1

    if iqr == 0:

        return pd.Series([False]*len(series), index=series.index)

    lower = q1 - 1.5 * iqr

    upper = q3 + 1.5 * iqr

    mask = (series < lower) | (series > upper)

    return mask.fillna(False)


def z_scores(series: pd.Series):

    s = pd.to_numeric(series, errors="coerce")

    mu = s.mean()

    sd = s.std()

    if sd == 0 or np.isnan(sd):

        return pd.Series([np.nan]*len(series), index=series.index)

    return (s - mu) / sd


def coeff_var(series: pd.Series):

    s = pd.to_numeric(series, errors="coerce")

    mu, sd = s.mean(), s.std()

    if mu == 0 or np.isnan(mu) or np.isnan(sd):

        return np.nan

    return abs(sd / mu)


# ---------------------- Plot helpers ----------------------


def save_histogram(series, out_path, title, show_sigma=True):

    fig = plt.figure()

    s = pd.to_numeric(series, errors="coerce").dropna()

    if s.empty:

        plt.text(0.5, 0.5, "No numeric data", ha="center", va="center")

    else:

        plt.hist(s, bins="auto")

        mu = s.mean()

        med = s.median()

        sd = s.std()

        plt.axvline(mu, linestyle="--", linewidth=1.5, label=f"Mean = {mu:.2f}")

        plt.axvline(med, linestyle="-.", linewidth=1.5, label=f"Median = {med:.2f}")

        if show_sigma and not np.isnan(sd) and sd > 0:

            plt.axvline(mu + 3*sd, linestyle=":", linewidth=1.2, label="+3σ")

            plt.axvline(mu - 3*sd, linestyle=":", linewidth=1.2, label="-3σ")

        plt.legend()

    plt.title(title)

    plt.xlabel("Value")

    plt.ylabel("Frequency")

    fig.tight_layout()

    fig.savefig(out_path, dpi=180)

    plt.close(fig)


def save_boxplot(series, out_path, title):

    fig = plt.figure()

    s = pd.to_numeric(series, errors="coerce").dropna()

    if s.empty:

        plt.text(0.5, 0.5, "No numeric data", ha="center", va="center")

    else:

        plt.boxplot(s, vert=True, labels=[""])

    plt.title(title)

    fig.tight_layout()

    fig.savefig(out_path, dpi=180)

    plt.close(fig)


def save_bar_counts(series, out_path, title, top_n=20):

    fig = plt.figure()

    counts = series.astype(str).fillna("NaN").value_counts().head(top_n)

    counts.plot(kind="bar")

    plt.title(title)

    plt.xlabel("Category")

    plt.ylabel("Count")

    fig.tight_layout()

    fig.savefig(out_path, dpi=180)

    plt.close(fig)


def save_corr_heatmap(df_num, out_path, title="Correlation Heatmap"):

    if df_num.shape[1] < 2:

        # not enough columns

        fig = plt.figure()

        plt.text(0.5, 0.5, "Not enough numeric columns", ha="center", va="center")

        plt.title(title)

        fig.tight_layout()

        fig.savefig(out_path, dpi=180)

        plt.close(fig)

        return


    corr = df_num.corr(numeric_only=True)

    fig = plt.figure()

    im = plt.imshow(corr, aspect='auto')

    plt.colorbar(im, fraction=0.046, pad=0.04)

    plt.xticks(range(len(corr.columns)), corr.columns, rotation=90)

    plt.yticks(range(len(corr.columns)), corr.columns)

    plt.title(title)

    fig.tight_layout()

    fig.savefig(out_path, dpi=180, bbox_inches="tight")

    plt.close(fig)


def save_time_series(date_series, value_series, out_path, title, rolling=None):

    fig = plt.figure()

    x = pd.to_datetime(date_series, errors="coerce")

    y = pd.to_numeric(value_series, errors="coerce")

    mask = x.notna() & y.notna()

    x, y = x[mask], y[mask]


    if len(x) == 0:

        plt.text(0.5, 0.5, "No time-series data", ha="center", va="center")

    else:

        order = np.argsort(x.values)

        x_sorted = x.values[order]

        y_sorted = y.values[order]

        plt.plot(x_sorted, y_sorted, linewidth=1.5, label="Value")

        if rolling and rolling > 1:

            # rolling mean on chronological order

            s = pd.Series(y_sorted).rolling(int(rolling)).mean()

            plt.plot(x_sorted, s.values, linewidth=1.5, label=f"Rolling mean ({rolling})")

        plt.legend()

        plt.xlabel("Date")

        plt.ylabel("Value")

    plt.title(title)

    fig.autofmt_xdate()

    fig.tight_layout()

    fig.savefig(out_path, dpi=180)

    plt.close(fig)


# ---------------------- PPT helpers ----------------------


def add_title_slide(prs, title, logo_path=None):

    slide_layout = prs.slide_layouts[0]

    slide = prs.slides.add_slide(slide_layout)

    slide.shapes.title.text = title

    try:

        slide.placeholders[1].text = ""

    except Exception:

        pass

    if logo_path and Path(logo_path).exists():

        # place a small logo at top-right

        slide.shapes.add_picture(str(logo_path), Inches(11.0), Inches(0.2), width=Inches(1.8))

    return slide


def add_title_and_content_slide(prs, title):

    layout = prs.slide_layouts[1]

    slide = prs.slides.add_slide(layout)

    slide.shapes.title.text = title

    return slide


def textbox(slide, left, top, width, height, text, font_size=14, bold=False):

    tx = slide.shapes.add_textbox(left, top, width, height)

    tf = tx.text_frame

    tf.clear()

    p = tf.paragraphs[0]

    run = p.add_run()

    run.text = text

    run.font.size = Pt(font_size)

    run.font.bold = bold

    return tx


def add_table(slide, data: pd.DataFrame, left, top, width, height, font_size=12):

    rows, cols = data.shape

    table = slide.shapes.add_table(rows+1, cols, left, top, width, height).table

    # headers

    for j, col in enumerate(data.columns):

        cell = table.cell(0, j)

        cell.text = str(col)

        for p in cell.text_frame.paragraphs:

            for run in p.runs:

                run.font.bold = True

    # body

    for i in range(rows):

        for j in range(cols):

            val = data.iat[i, j]

            table.cell(i+1, j).text = "" if pd.isna(val) else str(val)

    # font size

    for row in table.rows:

        for cell in row.cells:

            for p in cell.text_frame.paragraphs:

                for run in p.runs:

                    run.font.size = Pt(font_size)

    return table


# ---------------------- Report builder ----------------------


def build_report(

    df: pd.DataFrame,

    output_pptx: str,

    title: str,

    images_dir: str = None,

    logo_path: str = None,

    max_charts: int = 10,

    problem_missing: float = 20.0,       # percent

    problem_outlier_rate: float = 5.0,   # percent of rows flagged as |z|>3

    problem_cov: float = 1.0,            # Coefficient of Variation threshold

    date_col: str = None,

    rolling: int = None

):

    prs = Presentation()

    prs.slide_width = Inches(13.33)

    prs.slide_height = Inches(7.5)


    # Title slide

    add_title_slide(prs, title, logo_path=logo_path)


    # Identify numeric/categorical

    df_original = df.copy()

    # Auto-coerce numeric-looking object columns to numeric when mostly numeric

    for c in df.columns:

        if df[c].dtype == object:

            coerced = pd.to_numeric(df[c], errors="coerce")

            if coerced.notna().mean() > 0.8:

                df[c] = coerced


    num_cols = [c for c in df.columns if pd.api.types.is_numeric_dtype(df[c])]

    cat_cols = [c for c in df.columns if c not in num_cols]


    # Table of contents

    toc = add_title_and_content_slide(prs, "Contents")

    bullets = toc.shapes.placeholders[1].text_frame

    bullets.clear()

    for line in [

        "Overview",

        "Summary Stats",

        "Problem Areas",

        "Correlation Heatmap",

        "Column Profiles",

        "Worst Offenders",

        "Images (optional)"

    ]:

        p = bullets.add_paragraph()

        p.text = line

        p.level = 0


    # Overview

    s_over = add_title_and_content_slide(prs, "Overview")

    lines = [

        f"Rows: {len(df):,}",

        f"Columns: {len(df.columns)}",

        f"Numeric columns: {len(num_cols)}",

        f"Categorical columns: {len(cat_cols)}",

    ]

    if date_col and date_col in df.columns:

        lines.append(f"Date column: {date_col}")

    s_over.shapes.placeholders[1].text = "\n".join(lines)


    # Summary stats for numeric

    summary = []

    z_outlier_counts = {}

    iqr_outlier_counts = {}

    for c in num_cols:

        s = pd.to_numeric(df[c], errors="coerce")

        z = z_scores(s)

        z_out = z.abs() > 3

        iqr_out = iqr_outliers(s)

        z_outlier_counts[c] = int(z_out.sum())

        iqr_outlier_counts[c] = int(iqr_out.sum())

        summary.append({

            "Column": c,

            "Count": int(s.count()),

            "Missing%": round(100 * (s.isna().sum()/len(s)) if len(s) else 0, 1),

            "Mean": round(s.mean(), 3) if s.count() else None,

            "Median": round(s.median(), 3) if s.count() else None,

            "Std": round(s.std(), 3) if s.count() else None,

            "Min": round(s.min(), 3) if s.count() else None,

            "Max": round(s.max(), 3) if s.count() else None,

            "Outliers_Z(|z|>3)": z_outlier_counts[c],

            "Outliers_IQR": iqr_outlier_counts[c],

            "CoV": round(coeff_var(s), 3) if s.count() else None,

        })

    summary_df = pd.DataFrame(summary)


    s_sum = add_title_and_content_slide(prs, "Summary Stats (Numeric)")

    show_df = summary_df.sort_values("Outliers_Z(|z|>3)", ascending=False).head(20) if len(summary_df) > 20 else summary_df

    add_table(

        s_sum,

        show_df.fillna(""),

        left=Inches(0.4),

        top=Inches(1.7),

        width=Inches(12.5),

        height=Inches(5.4),

        font_size=11

    )


    # Problem Areas

    s_prob = add_title_and_content_slide(prs, "Problem Areas")

    tf = s_prob.shapes.placeholders[1].text_frame

    tf.clear()


    def add_bullet(txt, level=0):

        p = tf.add_paragraph()

        p.text = txt

        p.level = level


    # Missingness

    miss_rates = []

    for c in df.columns:

        miss = df[c].isna().sum() / len(df) if len(df) else 0

        miss_rates.append((c, miss))

    miss_rates.sort(key=lambda x: x[1], reverse=True)

    top_missing = [f"{c}: {round(100*m,1)}%" for c, m in miss_rates[:5] if 100*m >= problem_missing]


    # Outlier rate via Z

    z_rates = []

    n = len(df)

    if n > 0:

        for c in num_cols:

            z_rates.append((c, 100 * (z_outlier_counts[c] / n)))

    z_rates.sort(key=lambda x: x[1], reverse=True)

    top_z = [f"{c}: {rate:.1f}%" for c, rate in z_rates[:5] if rate >= problem_outlier_rate]


    # High CoV

    cov_series = summary_df.set_index("Column")["CoV"]

    cov_series = cov_series.dropna().sort_values(ascending=False)

    cov_items = [f"{idx}: CoV={val:.3f}" for idx, val in cov_series.items() if val >= problem_cov][:5]


    add_bullet(f"Missing ≥ {problem_missing:.1f}%:")

    if top_missing:

        for t in top_missing:

            add_bullet(t, level=1)

    else:

        add_bullet("No columns above threshold.", level=1)


    add_bullet(f"Z-outlier rate ≥ {problem_outlier_rate:.1f}%:")

    if top_z:

        for t in top_z:

            add_bullet(t, level=1)

    else:

        add_bullet("No columns above threshold.", level=1)


    add_bullet(f"High variability (CoV ≥ {problem_cov:.2f}):")

    if cov_items:

        for t in cov_items:

            add_bullet(t, level=1)

    else:

        add_bullet("No columns above threshold.", level=1)


    # Correlation heatmap

    s_corr = add_title_and_content_slide(prs, "Correlation Heatmap")

    charts_dir = Path(output_pptx).with_suffix("").as_posix() + "_charts"

    ensure_dir(charts_dir)


    df_num = df[num_cols].copy() if num_cols else pd.DataFrame()

    corr_path = os.path.join(charts_dir, "correlation_heatmap.png")

    save_corr_heatmap(df_num, corr_path, title="Correlation Heatmap (numeric)")

    s_corr.shapes.add_picture(corr_path, Inches(0.8), Inches(1.6), width=Inches(11.7))


    # Column Profiles

    # Numeric → histogram + boxplot (and time series if date_col provided)

    for c in num_cols[:max_charts]:

        s = df[c]

        # hist + box

        hist_path = os.path.join(charts_dir, f"{c}_hist.png")

        box_path = os.path.join(charts_dir, f"{c}_box.png")

        save_histogram(s, hist_path, f"{c} – Histogram", show_sigma=True)

        save_boxplot(s, box_path, f"{c} – Boxplot")


        slide = add_title_and_content_slide(prs, f"Profile: {c}")

        left = Inches(0.4)

        top = Inches(1.6)

        slide.shapes.add_picture(hist_path, left, top, width=Inches(6.1))

        slide.shapes.add_picture(box_path, left + Inches(6.3), top, width=Inches(6.1))


        # quick stats textbox

        s_num = pd.to_numeric(s, errors="coerce")

        z = z_scores(s_num)

        stats_txt = textwrap.dedent(f"""

        Count: {int(s_num.count())}

        Missing%: {round(100 * (s_num.isna().sum()/len(s_num)) if len(s_num) else 0, 1)}%

        Mean: {s_num.mean():.3f} | Median: {s_num.median():.3f}

        Std: {s_num.std():.3f} | Min: {s_num.min():.3f} | Max: {s_num.max():.3f}

        Outliers (IQR): {int(iqr_outliers(s_num).sum())}

        Outliers (|z|>3): {int((z.abs()>3).sum())}

        """).strip()

        textbox(slide, left, Inches(5.2), Inches(12.3), Inches(1.8), stats_txt, font_size=12)


        # Optional time-series slide for this column

        if date_col and date_col in df.columns:

            ts_path = os.path.join(charts_dir, f"{c}_timeseries.png")

            save_time_series(df[date_col], s, ts_path, f"{c} – Time Series", rolling=rolling)

            ts_slide = add_title_and_content_slide(prs, f"Time Series: {c}")

            ts_slide.shapes.add_picture(ts_path, Inches(0.6), Inches(1.7), width=Inches(12.1))


    # Categorical → bar charts

    for c in [col for col in cat_cols if col != date_col][:max_charts]:

        s = df[c]

        bar_path = os.path.join(charts_dir, f"{c}_bar.png")

        save_bar_counts(s, bar_path, f"{c} – Top Categories")

        slide = add_title_and_content_slide(prs, f"Profile: {c}")

        slide.shapes.add_picture(bar_path, Inches(0.6), Inches(1.7), width=Inches(12.1))


        nunique = s.nunique(dropna=True)

        top_cat = s.value_counts().head(3)

        top_txt = "Top 3:\n" + "\n".join([f"{safe_str(idx)}: {val}" for idx, val in top_cat.items()])

        stats_txt = textwrap.dedent(f"""

        Unique categories: {nunique}

        Missing%: {round(100 * (s.isna().sum()/len(s)) if len(s) else 0, 1)}%

        {top_txt}

        """).strip()

        textbox(slide, Inches(0.6), Inches(5.2), Inches(12.1), Inches(1.8), stats_txt, font_size=12)


    # Worst offenders (rows with highest absolute z across numeric cols)

    worst_slide = add_title_and_content_slide(prs, "Worst Offenders (by |z| across numeric columns)")

    if num_cols:

        Z = pd.DataFrame({c: z_scores(df[c]) for c in num_cols})

        max_abs_z = Z.abs().max(axis=1)

        which_col = Z.abs().idxmax(axis=1)

        top_idx = max_abs_z.nlargest(min(10, len(max_abs_z))).index


        worst_df = pd.DataFrame({

            "Row": top_idx,

            "Column": [which_col.loc[i] for i in top_idx],

            "AbsZ": [round(max_abs_z.loc[i], 3) for i in top_idx]

        })

        add_table(

            worst_slide,

            worst_df,

            left=Inches(0.6),

            top=Inches(1.9),

            width=Inches(12.1),

            height=Inches(4.8),

            font_size=12

        )

    else:

        textbox(

            worst_slide,

            Inches(0.6),

            Inches(2.2),

            Inches(12.1),

            Inches(1.0),

            "No numeric columns for z-score analysis.",

            font_size=14

        )


    # Optional images

    if images_dir and Path(images_dir).exists():

        imgs = []

        for ext in ("*.png", "*.jpg", "*.jpeg", "*.webp", "*.bmp"):

            imgs.extend(Path(images_dir).glob(ext))

        if imgs:

            for i in range(0, len(imgs), 6):

                batch = imgs[i:i+6]

                slide = add_title_and_content_slide(prs, "Images")

                coords = [

                    (Inches(0.6), Inches(1.7)), (Inches(4.8), Inches(1.7)), (Inches(9.0), Inches(1.7)),

                    (Inches(0.6), Inches(4.1)), (Inches(4.8), Inches(4.1)), (Inches(9.0), Inches(4.1)),

                ]

                for (x, y), img in zip(coords, batch):

                    try:

                        slide.shapes.add_picture(str(img), x, y, width=Inches(3.9))

                    except Exception:

                        pass


    prs.save(output_pptx)

    return output_pptx


# ---------------------- CLI ----------------------

'''
def main():

    
    ap = argparse.ArgumentParser(description="Build a PowerPoint report from a dataset with analytics and charts.")

    ap.add_argument("--in", dest="infile", required=True, help="Input CSV/XLSX/XLS path")

    ap.add_argument("--sheet", dest="sheet", default=None, help="Excel sheet name (optional)")

    ap.add_argument("--out", dest="outfile", default="report.pptx", help="Output PPTX path")

    ap.add_argument("--title", dest="title", default="Data Quality & Insights", help="Report title")

    ap.add_argument("--images", dest="images", default=None, help="Optional images folder to include")

    ap.add_argument("--logo", dest="logo", default=None, help="Optional logo image for title slide")

    ap.add_argument("--max-charts", dest="max_charts", type=int, default=10, help="Max numeric & categorical charts")

    ap.add_argument("--problem-missing", dest="problem_missing", type=float, default=20.0, help="Missing%% threshold (flag if ≥)")

    ap.add_argument("--problem-outlier-rate", dest="problem_outlier_rate", type=float, default=5.0, help="Z-outlier rate threshold in %%")

    ap.add_argument("--problem-cov", dest="problem_cov", type=float, default=1.0, help="Coefficient of Variation threshold")

    ap.add_argument("--date-col", dest="date_col", default=None, help="Optional date column for time-series charts")

    ap.add_argument("--rolling", dest="rolling", type=int, default=None, help="Rolling window size for time-series mean")

    args = ap.parse_args()


    df = load_data(args.infile, sheet=args.sheet)


    out_path = build_report(

        df=df,

        output_pptx=args.outfile,

        title=args.title,

        images_dir=args.images,

        logo_path=args.logo,

        max_charts=args.max_charts,

        problem_missing=args.problem_missing,

        problem_outlier_rate=args.problem_outlier_rate,

        problem_cov=args.problem_cov,

        date_col=args.date_col,

        rolling=args.rolling

    )

    print(f"Report saved to: {out_path}")
    '''

def main():
    import argparse
    from pptx.dml.color import RGBColor
from pptx.util import Inches

print(" Starting argument parsing...")
ap = argparse.ArgumentParser(description="Build a PowerPoint report from a dataset with analytics and charts.")

ap.add_argument("--in", dest="infile", required=True, help="Input CSV/XLSX/XLS path")
ap.add_argument("--sheet", dest="sheet", default=None, help="Excel sheet name (optional)")
ap.add_argument("--out", dest="outfile", default="report.pptx", help="Output PPTX path")
ap.add_argument("--title", dest="title", default="Data Quality & Insights", help="Report title")
ap.add_argument("--images", dest="images", default=None, help="Optional images folder to include")
ap.add_argument("--logo", dest="logo", default=None, help="Optional logo image for title slide")
ap.add_argument("--max-charts", dest="max_charts", type=int, default=10, help="Max numeric & categorical charts")
ap.add_argument("--problem-missing", dest="problem_missing", type=float, default=20.0, help="Missing% threshold (flag if ≥)")
ap.add_argument("--problem-outlier-rate", dest="problem_outlier_rate", type=float, default=5.0, help="Z-outlier rate threshold in %")
ap.add_argument("--problem-cov", dest="problem_cov", type=float, default=1.0, help="Coefficient of Variation threshold")
ap.add_argument("--date-col", dest="date_col", default=None, help="Optional date column for time-series charts")
ap.add_argument("--rolling", dest="rolling", type=int, default=None, help="Rolling window size for time-series mean")

args = ap.parse_args()
print("Arguments parsed successfully.")
print(f"Input file: {args.infile}")
print(f"Sheet name: {args.sheet}")
print(f"Output file: {args.outfile}")
print(f"Images folder: {args.images}")
print(f"Title: {args.title}")
print(f"Logo path: {args.logo}")
print(f"Max charts: {args.max_charts}")
print(f"Problem thresholds - Missing: {args.problem_missing}%, Outlier Rate: {args.problem_outlier_rate}%, CoV: {args.problem_cov}")
print(f"Date column: {args.date_col}, Rolling window: {args.rolling}")

print("Loading data...")
df = load_data(args.infile, sheet=args.sheet)
print("Data loaded successfully.")

print("Building report...")
out_path = build_report(
        df=df,
        output_pptx=args.outfile,
        title=args.title,
        images_dir=args.images,
        logo_path=args.logo,
        max_charts=args.max_charts,
        problem_missing=args.problem_missing,
        problem_outlier_rate=args.problem_outlier_rate,
        problem_cov=args.problem_cov,
        date_col=args.date_col,
        rolling=args.rolling
    )
print("Report built successfully.")
print(f"Report saved to: {out_path}")

def create_chart(data, title):
    print(f"Creating chart for: {title}")
    # Example function to create a chart
    chart = ...  # Create your chart object here
    print("Chart object created")

    chart.title.text = title  # Set the title of the chart
    print("Chart title set")

    chart.series[0].fill.solid()  # Set the fill color
    chart.series[0].fill.fore_color.rgb = RGBColor(255, 22, 12)  # Example color (bright red)
    print("Primary series color set to bright red")

    # Customize additional series colors
    for idx, series in enumerate(chart.series):
        series.fill.solid()
        series.fill.fore_color.rgb = RGBColor(211, 211, 211)  # Example color (light grey)
        print(f"Series {idx} color set to light grey")

    # Add more customization as needed
    print("Chart customization complete")
    return chart


def apply_designer_feature(slide):
    print("Applying designer feature (placeholder)")
    # This function applies the designer feature to the slide
    # Note: This is a placeholder as the actual designer feature requires PowerPoint API access
    pass


def build_report(df, output_pptx, title, images_dir, logo_path, max_charts, problem_missing, problem_outlier_rate, problem_cov, date_col, rolling):
    print("Starting report build...")
    for i in range(max_charts):
        chart_title = f"Chart Title {i+1}"  # Example title
        print(f"Generating chart {i+1} of {max_charts}")
        chart = create_chart(df, chart_title)

        # Add chart to slide
        slide = ...  # Create or get your slide here
        print(f"Adding chart to slide {i+1}")
        slide.shapes.add_chart(chart)  # Add chart to slide

        apply_designer_feature(slide)  # Apply designer feature to the slide
        print(f"Slide {i+1} complete")

    print(f"Report saved to: {output_pptx}")


if __name__ == "__main__":
    print("Running main()")
    main()
