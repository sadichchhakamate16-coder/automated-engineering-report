"""
generate_report.py
Reads an engineering test data file, cleans it, checks every test against
the allowable stress limit, makes charts, and writes a finished Word report
plus an Excel summary.

Run:  python src/generate_report.py
Input : data/test_data.csv   (or .xlsx - just change INPUT_FILE)
Output: outputs/Test_Report_<date>.docx, outputs/summary.xlsx, outputs/figs/*.png
"""
import os
from datetime import date

import matplotlib
matplotlib.use("Agg")                       # draw charts without opening windows
import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Inches, Pt

# ------------------------------------------------------------------ SETTINGS
INPUT_FILE = "data/test_data.csv"
OUT_DIR = "outputs"
FIG_DIR = os.path.join(OUT_DIR, "figs")

# Allowable stress per material in MPa (yield / safety factor 1.5)
ALLOWABLE = {
    "Ti-6Al-4V": 587,
    "Inconel 718": 687,
    "Al 7075": 335,
}

os.makedirs(FIG_DIR, exist_ok=True)


# ------------------------------------------------------------------ 1. LOAD
def load_data(path):
    if path.lower().endswith((".xlsx", ".xls")):
        return pd.read_excel(path)
    return pd.read_csv(path)


# ------------------------------------------------------------------ 2. CLEAN
def clean_data(df):
    log = {"rows_read": len(df)}
    df = df.drop_duplicates()
    log["duplicates_removed"] = log["rows_read"] - len(df)

    before = len(df)
    df = df.dropna(subset=["max_stress_MPa"])        # a test with no stress result is unusable
    log["missing_stress_removed"] = before - len(df)

    log["missing_deflection_kept"] = int(df["deflection_mm"].isna().sum())
    log["rows_used"] = len(df)
    return df.reset_index(drop=True), log


# ------------------------------------------------------------------ 3. CHECK LIMITS
def check_limits(df):
    df = df.copy()
    df["allowable_MPa"] = df["material"].map(ALLOWABLE)
    df["utilisation"] = df["max_stress_MPa"] / df["allowable_MPa"]   # 1.0 = exactly at the limit
    df["status"] = np.where(df["utilisation"] <= 1.0, "PASS", "FAIL")
    df.loc[df["allowable_MPa"].isna(), "status"] = "NO LIMIT"
    return df


def make_summary(df):
    g = df.groupby("material")
    summary = pd.DataFrame({
        "Tests": g.size(),
        "Mean stress (MPa)": g["max_stress_MPa"].mean().round(1),
        "Max stress (MPa)": g["max_stress_MPa"].max().round(1),
        "Allowable (MPa)": g["allowable_MPa"].first(),
        "Pass rate (%)": g["status"].apply(lambda s: round(100 * (s == "PASS").mean(), 1)),
    }).reset_index().rename(columns={"material": "Material"})
    return summary


# ------------------------------------------------------------------ 4. CHARTS
def make_charts(df):
    paths = {}

    # Chart 1: pass / fail per material
    counts = df.groupby(["material", "status"]).size().unstack(fill_value=0)
    colors = {"PASS": "#2e8b57", "FAIL": "#d62728", "NO LIMIT": "#999999"}
    ax = counts.plot(kind="bar", stacked=True, figsize=(7, 4.5),
                     color=[colors.get(c, "#999999") for c in counts.columns])
    ax.set_ylabel("Number of tests")
    ax.set_xlabel("")
    ax.set_title("Pass / Fail by material")
    plt.xticks(rotation=0)
    plt.tight_layout()
    paths["passfail"] = os.path.join(FIG_DIR, "pass_fail.png")
    plt.savefig(paths["passfail"], dpi=150)
    plt.close()

    # Chart 2: stress vs temperature
    plt.figure(figsize=(7, 4.5))
    for mat, sub in df.groupby("material"):
        plt.scatter(sub["temperature_C"], sub["max_stress_MPa"], label=mat, alpha=0.75)
    plt.xlabel("Temperature (deg C)")
    plt.ylabel("Max stress (MPa)")
    plt.title("Max stress vs test temperature")
    plt.legend()
    plt.grid(alpha=0.3)
    plt.tight_layout()
    paths["stress_temp"] = os.path.join(FIG_DIR, "stress_vs_temp.png")
    plt.savefig(paths["stress_temp"], dpi=150)
    plt.close()

    # Chart 3: utilisation histogram
    plt.figure(figsize=(7, 4.5))
    plt.hist(df["utilisation"].dropna(), bins=20, color="#4c72b0", edgecolor="white")
    plt.axvline(1.0, color="red", linestyle="--", label="Limit (1.0)")
    plt.xlabel("Utilisation (stress / allowable)")
    plt.ylabel("Number of tests")
    plt.title("Distribution of utilisation")
    plt.legend()
    plt.tight_layout()
    paths["util"] = os.path.join(FIG_DIR, "utilisation_hist.png")
    plt.savefig(paths["util"], dpi=150)
    plt.close()

    return paths


# ------------------------------------------------------------------ 5. WORD REPORT
def add_table(doc, dataframe):
    table = doc.add_table(rows=1, cols=len(dataframe.columns))
    table.style = "Table Grid"
    for i, col in enumerate(dataframe.columns):
        cell = table.rows[0].cells[i]
        cell.text = ""
        run = cell.paragraphs[0].add_run(str(col))
        run.bold = True
    for _, row in dataframe.iterrows():
        cells = table.add_row().cells
        for i, val in enumerate(row):
            cells[i].text = "" if pd.isna(val) else str(val)
    return table


def build_report(df, summary, log, figs, path):
    n = len(df)
    n_fail = int((df["status"] == "FAIL").sum())
    pct_fail = 100 * n_fail / n if n else 0
    worst = summary.sort_values("Pass rate (%)").iloc[0]

    doc = Document()
    doc.styles["Normal"].font.name = "Calibri"
    doc.styles["Normal"].font.size = Pt(11)

    title = doc.add_heading("Structural Test Report", level=0)
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p = doc.add_paragraph(f"Generated automatically on {date.today():%d %B %Y}")
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER

    doc.add_heading("1. Purpose", level=1)
    doc.add_paragraph(
        "This report checks every test result against the allowable stress for its "
        "material and highlights any test that exceeds the limit."
    )

    doc.add_heading("2. Data quality", level=1)
    doc.add_paragraph(f"Rows read from file: {log['rows_read']}")
    doc.add_paragraph(f"Duplicate rows removed: {log['duplicates_removed']}")
    doc.add_paragraph(f"Rows removed for missing stress result: {log['missing_stress_removed']}")
    doc.add_paragraph(f"Rows kept with missing deflection: {log['missing_deflection_kept']}")
    doc.add_paragraph(f"Rows used in analysis: {log['rows_used']}")

    doc.add_heading("3. Results summary", level=1)
    add_table(doc, summary)
    doc.add_paragraph()

    doc.add_heading("4. Charts", level=1)
    for key in ("passfail", "stress_temp", "util"):
        doc.add_picture(figs[key], width=Inches(5.8))
        doc.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER

    doc.add_heading("5. Tests exceeding the limit", level=1)
    failed = df[df["status"] == "FAIL"].sort_values("utilisation", ascending=False).head(15)
    if failed.empty:
        doc.add_paragraph("No tests exceeded the allowable stress.")
    else:
        show = failed[["test_id", "material", "temperature_C", "max_stress_MPa",
                       "allowable_MPa", "utilisation"]].copy()
        show["utilisation"] = show["utilisation"].round(2)
        doc.add_paragraph("Top 15 worst cases, sorted by utilisation:")
        add_table(doc, show)

    doc.add_heading("6. Conclusion", level=1)
    doc.add_paragraph(
        f"{n_fail} of {n} valid tests ({pct_fail:.1f}%) exceeded the allowable stress. "
        f"The material with the lowest pass rate was {worst['Material']} "
        f"({worst['Pass rate (%)']}% passed). "
        "Failed cases should be reviewed for design changes, material change, or re-test."
    )

    doc.save(path)


# ------------------------------------------------------------------ MAIN
def main():
    raw = load_data(INPUT_FILE)
    df, log = clean_data(raw)
    df = check_limits(df)
    summary = make_summary(df)
    figs = make_charts(df)

    report_path = os.path.join(OUT_DIR, f"Test_Report_{date.today():%Y-%m-%d}.docx")
    build_report(df, summary, log, figs, report_path)

    with pd.ExcelWriter(os.path.join(OUT_DIR, "summary.xlsx")) as writer:
        summary.to_excel(writer, sheet_name="Summary", index=False)
        df[df["status"] == "FAIL"].to_excel(writer, sheet_name="Failed tests", index=False)
        df.to_excel(writer, sheet_name="All clean data", index=False)

    print("Data cleaning log:", log)
    print("Report saved to:", report_path)
    print("Excel summary saved to:", os.path.join(OUT_DIR, "summary.xlsx"))


if __name__ == "__main__":
    main()
