"""
Reproducible Data Profiling, Cleaning, Transformation, EDA, and Statistical Analysis
for Employee Workforce Planning, KPI & Compensation Analysis.

Reads raw source workbook:
    dataset/Employee Management & Compensation Dataset.xlsx
Writes cleaned & transformed derivatives:
    dataset/data_karyawan_cleaned.csv
    dataset/data_karyawan_transformed.csv
    dataset/analysis_summary.json
"""

from __future__ import annotations

import datetime as dt
import json
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path

import numpy as np
import pandas as pd
from scipy import stats

ROOT = Path(__file__).resolve().parent.parent
RAW_XLSX = ROOT / "dataset" / "Employee Management & Compensation Dataset.xlsx"
CLEANED_CSV = ROOT / "dataset" / "data_karyawan_cleaned.csv"
TRANSFORMED_CSV = ROOT / "dataset" / "data_karyawan_transformed.csv"
SUMMARY_JSON = ROOT / "dataset" / "analysis_summary.json"

NS = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}


def excel_serial_to_date(serial: float | int | str | None) -> dt.date | None:
    if serial is None or str(serial).strip() == "":
        return None
    return dt.date(1899, 12, 30) + dt.timedelta(days=int(round(float(serial))))


def load_workbook_sheets(xlsx_path: Path) -> dict[str, list[tuple[int, dict[str, str | None], dict[str, str]]]]:
    """Parse all worksheets (values + formulas) directly from XLSX XML."""
    with zipfile.ZipFile(xlsx_path) as z:
        shared_strings: list[str] = []
        if "xl/sharedStrings.xml" in z.namelist():
            ss_root = ET.fromstring(z.read("xl/sharedStrings.xml"))
            for si in ss_root.findall("m:si", NS):
                shared_strings.append("".join(t.text or "" for t in si.findall(".//m:t", NS)))

        wb_xml = ET.fromstring(z.read("xl/workbook.xml"))
        rels_xml = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
        rel_map = {r.attrib["Id"]: r.attrib["Target"] for r in rels_xml}

        sheets: dict[str, list[tuple[int, dict[str, str | None], dict[str, str]]]] = {}
        for s in wb_xml.findall(".//m:sheet", NS):
            name = s.attrib["name"]
            rid = s.attrib["{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"]
            target = "xl/" + rel_map[rid].lstrip("/")
            root = ET.fromstring(z.read(target))
            rows = []
            for r in root.findall(".//m:sheetData/m:row", NS):
                rnum = int(r.attrib["r"])
                vals: dict[str, str | None] = {}
                forms: dict[str, str] = {}
                for c in r.findall("m:c", NS):
                    ref = c.attrib.get("r", "")
                    col = "".join(ch for ch in ref if ch.isalpha())
                    t = c.attrib.get("t", "")
                    v_el = c.find("m:v", NS)
                    f_el = c.find("m:f", NS)
                    val = v_el.text if v_el is not None else None
                    if t == "s" and val is not None:
                        val = shared_strings[int(val)]
                    elif t == "inlineStr":
                        is_el = c.find("m:is/m:t", NS)
                        val = is_el.text if is_el is not None else None
                    vals[col] = val
                    if f_el is not None and f_el.text:
                        forms[col] = f_el.text
                rows.append((rnum, vals, forms))
            sheets[name] = rows
    return sheets


def col_letters(n_cols: int) -> list[str]:
    return [chr(ord("A") + i) for i in range(n_cols)]


def main() -> None:
    sheets = load_workbook_sheets(RAW_XLSX)

    # 1. Inspect Data Karyawan raw structure
    dk_rows = sheets["Data Karyawan"]
    ref_date_serial = dk_rows[0][1].get("O")
    ref_date = excel_serial_to_date(ref_date_serial)
    header_row = dk_rows[1][1]
    cols = col_letters(17)  # A..Q
    headers = [header_row[c] for c in cols]

    raw_records = []
    blank_row_numbers = []
    partial_blank_rows = []

    for rnum, vals, forms in dk_rows:
        if rnum <= 2:
            continue
        row_vals = [vals.get(c) for c in cols]
        if all(v is None or str(v).strip() == "" for v in row_vals):
            blank_row_numbers.append(rnum)
        elif any(v is None or str(v).strip() == "" for v in row_vals):
            partial_blank_rows.append(rnum)
            raw_records.append((rnum, vals, forms))
        else:
            raw_records.append((rnum, vals, forms))

    # Master tables
    mp_rows = sheets["Master Position"]
    mp_data = [
        {"Divisi_Master": v.get("A"), "No_ID": v.get("B"), "Jabatan_Master": v.get("C")}
        for rnum, v, _ in mp_rows
        if rnum >= 2 and any(v.get(k) for k in ("A", "B", "C"))
    ]
    mp_blank_rows = [
        rnum
        for rnum, v, _ in mp_rows
        if rnum >= 2 and not any(v.get(k) for k in ("A", "B", "C"))
    ]
    df_mp = pd.DataFrame(mp_data)

    ms_rows = sheets["Master Salary"]
    df_ms = pd.DataFrame(
        [
            {"Kode Jabatan": v.get("A"), "Jabatan": v.get("B"), "Gaji_Master": int(float(v["C"]))}
            for rnum, v, _ in ms_rows
            if rnum >= 2 and v.get("B")
        ]
    )

    mb_rows = sheets["Master Bonus"]
    df_mb = pd.DataFrame(
        [
            {"Jabatan": v.get("A"), "Pengali_Master": int(float(v["B"]))}
            for rnum, v, _ in mb_rows
            if rnum >= 3 and v.get("A")
        ]
    )

    mg_rows = sheets["Master Gender"]
    df_mg = pd.DataFrame(
        [
            {"Jenis_Kelamin_Detail": v.get("A"), "Kode": v.get("B")}
            for rnum, v, _ in mg_rows
            if rnum >= 2 and v.get("A")
        ]
    )

    # Build raw populated DataFrame
    records = []
    for rnum, vals, forms in raw_records:
        rec = {"excel_row": rnum}
        for c, h in zip(cols, headers):
            rec[h] = vals.get(c)
        records.append(rec)
    df_raw = pd.DataFrame(records)

    # Profiling checks before cleaning
    whitespace_issues = {}
    for col in ["No ID", "Nama Karyawan", "Base", "Tipe Karyawan", "Agama", "Jenis Kelamin", "Tempat", "Divisi", "Jabatan", "Jenis Kelamin (Detail)"]:
        s = df_raw[col].astype(str)
        n_ws = int((s != s.str.strip()).sum())
        if n_ws > 0:
            whitespace_issues[col] = n_ws

    # Clean dataset
    df_clean = df_raw.copy()
    str_cols = [
        "No ID", "Nama Karyawan", "Base", "Tipe Karyawan", "Agama",
        "Jenis Kelamin", "Tempat", "Divisi", "Jabatan", "Jenis Kelamin (Detail)"
    ]
    for col in str_cols:
        df_clean[col] = df_clean[col].astype(str).str.strip()

    df_clean["Mulai Bekerja"] = df_clean["Mulai Bekerja"].apply(excel_serial_to_date)
    df_clean["Tanggal Lahir"] = df_clean["Tanggal Lahir"].apply(excel_serial_to_date)
    df_clean["KPI Performance"] = df_clean["KPI Performance"].astype(float)
    df_clean["Gaji"] = df_clean["Gaji"].astype(float).astype(int)
    df_clean["Usia"] = df_clean["Usia"].astype(float).astype(int)
    df_clean["Pengali Haji Bonus"] = df_clean["Pengali Haji Bonus"].astype(float).astype(int)
    df_clean["Bonus Gaji"] = df_clean["Bonus Gaji"].astype(float).astype(int)

    # Rename typo column in cleaned/transformed while documenting original name
    df_clean = df_clean.rename(columns={"Pengali Haji Bonus": "Pengali Gaji Bonus"})
    df_clean_out = df_clean.drop(columns=["excel_row"])
    df_clean_out.to_csv(CLEANED_CSV, index=False, encoding="utf-8-sig")

    # Cross-table validation against Master tables
    mp_merged = df_clean.merge(df_mp, left_on="No ID", right_on="No_ID", how="left")
    div_mismatch = int((mp_merged["Divisi"] != mp_merged["Divisi_Master"]).sum())
    jab_mismatch = int((mp_merged["Jabatan"] != mp_merged["Jabatan_Master"]).sum())

    ms_merged = df_clean.merge(df_ms, on="Jabatan", how="left")
    gaji_mismatch = int((ms_merged["Gaji"] != ms_merged["Gaji_Master"]).sum())

    mb_merged = df_clean.merge(df_mb, on="Jabatan", how="left")
    expected_mult = np.where(mb_merged["KPI Performance"] > 0.90, mb_merged["Pengali_Master"], 0)
    mult_mismatch = int((mb_merged["Pengali Gaji Bonus"] != expected_mult).sum())

    # Feature engineering / Transformation
    df_tx = df_clean.copy()
    ref_dt = pd.Timestamp(ref_date)

    df_tx["Mulai_Bekerja_dt"] = pd.to_datetime(df_tx["Mulai Bekerja"])
    df_tx["Tanggal_Lahir_dt"] = pd.to_datetime(df_tx["Tanggal Lahir"])

    df_tx["Tahun_Masuk"] = df_tx["Mulai_Bekerja_dt"].dt.year
    df_tx["Tahun_Lahir"] = df_tx["Tanggal_Lahir_dt"].dt.year

    # Exact tenure & exact age at 2025-12-31
    df_tx["Masa_Kerja_Tahun"] = ((ref_dt - df_tx["Mulai_Bekerja_dt"]).dt.days / 365.25).round(2)
    df_tx["Usia_Exact_2025"] = ((ref_dt - df_tx["Tanggal_Lahir_dt"]).dt.days / 365.25).round(2)
    df_tx["Usia_Floor_2025"] = (
        ref_dt.year - df_tx["Tanggal_Lahir_dt"].dt.year
        - ((ref_dt.month < df_tx["Tanggal_Lahir_dt"].dt.month) |
           ((ref_dt.month == df_tx["Tanggal_Lahir_dt"].dt.month) & (ref_dt.day < df_tx["Tanggal_Lahir_dt"].dt.day))).astype(int)
    )
    df_tx["Status_Pensiun_2025_ExcelRound"] = np.where(df_tx["Usia"] >= 50, "Pensiun (>=50 Thn)", "Aktif (<50 Thn)")
    df_tx["Status_Pensiun_2025_ExactFloor"] = np.where(df_tx["Usia_Floor_2025"] >= 50, "Pensiun (>=50 Thn)", "Aktif (<50 Thn)")
    df_tx["Tahun_Capai_Usia_50"] = df_tx["Tahun_Lahir"] + 50

    def kpi_category(v: float) -> str:
        if v < 0.70:
            return "Poor (<70%)"
        if v <= 0.80:
            return "Fair (70%-80%)"
        if v <= 0.90:
            return "Good (>80%-90%)"
        return "Excellent (>90%)"

    df_tx["KPI_Persen"] = (df_tx["KPI Performance"] * 100).round(1)
    df_tx["KPI_Category"] = df_tx["KPI Performance"].apply(kpi_category)
    df_tx["Eligible_Bonus"] = df_tx["KPI Performance"] > 0.90
    df_tx["Total_Kompensasi_Dengan_Bonus"] = df_tx["Gaji"] + df_tx["Bonus Gaji"]
    df_tx["Total_Gaji_Tahunan_Base"] = df_tx["Gaji"] * 12
    df_tx["Total_Kompensasi_Tahunan_Est"] = df_tx["Total_Gaji_Tahunan_Base"] + df_tx["Bonus Gaji"]

    jabatan_order = {
        "Staff": 1,
        "Senior Staff": 2,
        "Supervisor": 3,
        "Junior Manager": 4,
        "Senior Manager": 5,
        "General Manager": 6,
        "CEO": 7,
    }
    df_tx["Jabatan_Level"] = df_tx["Jabatan"].map(jabatan_order)
    df_tx["Kelompok_Level"] = np.where(
        df_tx["Jabatan_Level"] >= 4, "Managerial & Executive", "Operational & Supervisory"
    )
    df_tx["Kelompok_Usia"] = pd.cut(
        df_tx["Usia"],
        bins=[0, 29, 39, 49, 100],
        labels=["<30 Tahun", "30-39 Tahun", "40-49 Tahun", ">=50 Tahun"],
    ).astype(str)
    df_tx["Kategori_Masa_Kerja"] = pd.cut(
        df_tx["Masa_Kerja_Tahun"],
        bins=[-1, 3, 7, 15, 100],
        labels=["<=3 Tahun", ">3-7 Tahun", ">7-15 Tahun", ">15 Tahun"],
    ).astype(str)

    # Standardize Base and Tempat casing as helper columns while keeping original Base
    df_tx["Base_Title"] = df_tx["Base"].str.title()
    df_tx["Tempat_Title"] = df_tx["Tempat"].str.title()

    tx_export = df_tx.drop(columns=["excel_row", "Mulai_Bekerja_dt", "Tanggal_Lahir_dt"])
    tx_export.to_csv(TRANSFORMED_CSV, index=False, encoding="utf-8-sig")

    # 2. Analytical Calculations & Question Answers
    total_emp = int(len(df_tx))
    total_salary = int(df_tx["Gaji"].sum())
    total_bonus = int(df_tx["Bonus Gaji"].sum())
    avg_kpi = float(df_tx["KPI Performance"].mean())
    med_kpi = float(df_tx["KPI Performance"].median())

    # Q1: Total karyawan tetap dengan Base Jakarta
    q1_val = int(((df_tx["Tipe Karyawan"] == "Karyawan Tetap") & (df_tx["Base"] == "JAKARTA")).sum())

    # Q2: Usia pensiun 50 tahun pada akhir tahun 2025
    q2_excel = df_tx[df_tx["Usia"] >= 50][
        ["No ID", "Nama Karyawan", "Divisi", "Jabatan", "Base", "Tanggal Lahir", "Usia", "Usia_Exact_2025", "Usia_Floor_2025", "Gaji", "KPI Performance"]
    ].sort_values("Usia", ascending=False)
    q2_exact = df_tx[df_tx["Usia_Floor_2025"] >= 50]

    # Q3: KPI Category Poor (<70%)
    q3_poor = df_tx[df_tx["KPI Performance"] < 0.70]

    # Q4: Kontribusi gaji berdasarkan jabatan
    q4_tbl = (
        df_tx.groupby("Jabatan")
        .agg(
            Jumlah_Karyawan=("No ID", "count"),
            Gaji_Per_Orang=("Gaji", "first"),
            Total_Gaji=("Gaji", "sum"),
            Avg_KPI=("KPI Performance", "mean"),
            Total_Bonus=("Bonus Gaji", "sum"),
            Jabatan_Level=("Jabatan_Level", "first"),
        )
        .sort_values("Total_Gaji", ascending=False)
        .reset_index()
    )
    q4_tbl["Kontribusi_Gaji_Pct"] = (q4_tbl["Total_Gaji"] / total_salary * 100).round(2)
    q4_tbl["Kontribusi_Headcount_Pct"] = (q4_tbl["Jumlah_Karyawan"] / total_emp * 100).round(2)
    q4_tbl["Kontribusi_Bonus_Pct"] = (q4_tbl["Total_Bonus"] / total_bonus * 100).round(2)

    # Q5: Bonus per jabatan (include all 7 master positions even if 0)
    q5_tbl = df_ms[["Jabatan", "Gaji_Master"]].merge(
        df_tx.groupby("Jabatan").agg(
            Jumlah_Karyawan=("No ID", "count"),
            Eligible_Bonus_Count=("Eligible_Bonus", "sum"),
            Total_Bonus=("Bonus Gaji", "sum"),
            Total_Gaji=("Gaji", "sum"),
        ).reset_index(),
        on="Jabatan",
        how="left",
    ).fillna(0)
    for c in ["Jumlah_Karyawan", "Eligible_Bonus_Count", "Total_Bonus", "Total_Gaji"]:
        q5_tbl[c] = q5_tbl[c].astype(int)
    q5_tbl["Bonus_Share_Pct"] = (q5_tbl["Total_Bonus"] / total_bonus * 100).round(2)

    # Q6: Gender distribution
    q6_tbl = (
        df_tx.groupby("Jenis Kelamin (Detail)")
        .agg(
            Headcount=("No ID", "count"),
            Avg_KPI=("KPI Performance", "mean"),
            Total_Gaji=("Gaji", "sum"),
            Avg_Gaji=("Gaji", "mean"),
            Total_Bonus=("Bonus Gaji", "sum"),
        )
        .reset_index()
    )
    q6_tbl["Pct"] = (q6_tbl["Headcount"] / total_emp * 100).round(2)

    # Q7: Recruitment timeline per year
    q7_tbl = (
        df_tx.groupby("Tahun_Masuk")
        .agg(Headcount=("No ID", "count"), Total_Gaji=("Gaji", "sum"), Avg_KPI=("KPI Performance", "mean"))
        .reset_index()
        .sort_values("Tahun_Masuk")
    )

    # Additional segmentation breakdowns
    by_div = (
        df_tx.groupby("Divisi")
        .agg(
            Headcount=("No ID", "count"),
            Tetap=("Tipe Karyawan", lambda x: int((x == "Karyawan Tetap").sum())),
            Kontrak=("Tipe Karyawan", lambda x: int((x == "Kontrak").sum())),
            Avg_KPI=("KPI Performance", "mean"),
            Med_KPI=("KPI Performance", "median"),
            Poor_Count=("KPI Performance", lambda x: int((x < 0.70).sum())),
            Eligible_Bonus=("Eligible_Bonus", "sum"),
            Total_Gaji=("Gaji", "sum"),
            Avg_Gaji=("Gaji", "mean"),
            Total_Bonus=("Bonus Gaji", "sum"),
            Avg_Usia=("Usia", "mean"),
            Avg_Tenure=("Masa_Kerja_Tahun", "mean"),
        )
        .sort_values("Total_Gaji", ascending=False)
        .reset_index()
    )
    by_div["Gaji_Pct"] = (by_div["Total_Gaji"] / total_salary * 100).round(2)

    by_base = (
        df_tx.groupby("Base")
        .agg(
            Headcount=("No ID", "count"),
            Tetap=("Tipe Karyawan", lambda x: int((x == "Karyawan Tetap").sum())),
            Kontrak=("Tipe Karyawan", lambda x: int((x == "Kontrak").sum())),
            Avg_KPI=("KPI Performance", "mean"),
            Total_Gaji=("Gaji", "sum"),
            Total_Bonus=("Bonus Gaji", "sum"),
        )
        .sort_values("Headcount", ascending=False)
        .reset_index()
    )
    by_base["Headcount_Pct"] = (by_base["Headcount"] / total_emp * 100).round(2)

    by_status = (
        df_tx.groupby("Tipe Karyawan")
        .agg(
            Headcount=("No ID", "count"),
            Avg_KPI=("KPI Performance", "mean"),
            Med_KPI=("KPI Performance", "median"),
            Poor_Count=("KPI Performance", lambda x: int((x < 0.70).sum())),
            Eligible_Bonus=("Eligible_Bonus", "sum"),
            Total_Gaji=("Gaji", "sum"),
            Avg_Gaji=("Gaji", "mean"),
            Total_Bonus=("Bonus Gaji", "sum"),
            Avg_Usia=("Usia", "mean"),
            Avg_Tenure=("Masa_Kerja_Tahun", "mean"),
        )
        .reset_index()
    )

    by_kpi_cat = (
        df_tx.groupby("KPI_Category")
        .agg(Headcount=("No ID", "count"), Total_Gaji=("Gaji", "sum"), Total_Bonus=("Bonus Gaji", "sum"), Avg_Gaji=("Gaji", "mean"))
        .reset_index()
    )
    by_kpi_cat["Pct"] = (by_kpi_cat["Headcount"] / total_emp * 100).round(2)

    # Retirement forecast 2025 - 2030 (using exact floor age vs Excel rounded age)
    retire_proj = (
        df_tx[df_tx["Tahun_Capai_Usia_50"] <= 2030]
        .groupby("Tahun_Capai_Usia_50")
        .agg(
            Headcount=("No ID", "count"),
            Total_Gaji=("Gaji", "sum"),
            Divisi_List=("Divisi", lambda x: ", ".join(sorted(set(x)))),
        )
        .reset_index()
        .sort_values("Tahun_Capai_Usia_50")
    )

    # Statistical tests
    # 1. Correlation numeric pairs
    r_kpi_gaji, p_kpi_gaji = stats.spearmanr(df_tx["KPI Performance"], df_tx["Gaji"])
    r_kpi_usia, p_kpi_usia = stats.spearmanr(df_tx["KPI Performance"], df_tx["Usia_Exact_2025"])
    r_kpi_tenure, p_kpi_tenure = stats.spearmanr(df_tx["KPI Performance"], df_tx["Masa_Kerja_Tahun"])
    r_usia_gaji, p_usia_gaji = stats.spearmanr(df_tx["Usia_Exact_2025"], df_tx["Gaji"])
    r_tenure_gaji, p_tenure_gaji = stats.spearmanr(df_tx["Masa_Kerja_Tahun"], df_tx["Gaji"])
    r_level_kpi, p_level_kpi = stats.spearmanr(df_tx["Jabatan_Level"], df_tx["KPI Performance"])

    # 2. Group comparisons
    g_tetap = df_tx[df_tx["Tipe Karyawan"] == "Karyawan Tetap"]
    g_kontrak = df_tx[df_tx["Tipe Karyawan"] == "Kontrak"]
    u_status_kpi, p_status_kpi = stats.mannwhitneyu(g_tetap["KPI Performance"], g_kontrak["KPI Performance"], alternative="two-sided")
    u_status_gaji, p_status_gaji = stats.mannwhitneyu(g_tetap["Gaji"], g_kontrak["Gaji"], alternative="two-sided")

    g_m = df_tx[df_tx["Jenis Kelamin (Detail)"] == "Laki-Laki"]
    g_f = df_tx[df_tx["Jenis Kelamin (Detail)"] == "Perempuan"]
    u_gender_kpi, p_gender_kpi = stats.mannwhitneyu(g_m["KPI Performance"], g_f["KPI Performance"], alternative="two-sided")
    u_gender_gaji, p_gender_gaji = stats.mannwhitneyu(g_m["Gaji"], g_f["Gaji"], alternative="two-sided")

    div_groups_kpi = [grp["KPI Performance"].values for _, grp in df_tx.groupby("Divisi")]
    kw_div_kpi, p_div_kpi = stats.kruskal(*div_groups_kpi)
    div_groups_gaji = [grp["Gaji"].values for _, grp in df_tx.groupby("Divisi")]
    kw_div_gaji, p_div_gaji = stats.kruskal(*div_groups_gaji)

    jab_groups_kpi = [grp["KPI Performance"].values for _, grp in df_tx.groupby("Jabatan") if len(grp) >= 2]
    kw_jab_kpi, p_jab_kpi = stats.kruskal(*jab_groups_kpi)

    # Chi-square: Gender vs Employment Status, Division vs Employment Status
    ct_gender_status = pd.crosstab(df_tx["Jenis Kelamin (Detail)"], df_tx["Tipe Karyawan"])
    chi2_gs, p_gs, _, _ = stats.chi2_contingency(ct_gender_status)

    # Descriptive stats for numeric fields
    desc_cols = ["KPI Performance", "Gaji", "Bonus Gaji", "Total_Kompensasi_Dengan_Bonus", "Usia", "Usia_Exact_2025", "Masa_Kerja_Tahun"]
    desc_stats = {}
    for c in desc_cols:
        s = df_tx[c]
        q1 = float(s.quantile(0.25))
        q3 = float(s.quantile(0.75))
        iqr = q3 - q1
        lower = q1 - 1.5 * iqr
        upper = q3 + 1.5 * iqr
        outliers = df_tx[(s < lower) | (s > upper)]
        desc_stats[c] = {
            "count": int(s.count()),
            "mean": round(float(s.mean()), 4),
            "std": round(float(s.std(ddof=1)), 4),
            "min": round(float(s.min()), 4),
            "q1": round(q1, 4),
            "median": round(float(s.median()), 4),
            "q3": round(q3, 4),
            "max": round(float(s.max()), 4),
            "iqr": round(iqr, 4),
            "iqr_lower": round(lower, 4),
            "iqr_upper": round(upper, 4),
            "outlier_count": int(len(outliers)),
            "skewness": round(float(s.skew()), 4),
        }

    # Check Pivot reconciliation
    pivot_rows = sheets["Pivot"]
    pivot_summary = {}
    for rnum, vals, _ in pivot_rows:
        if rnum == 15:
            pivot_summary["overall_kpi_row15"] = {
                "Sum_Gaji": vals.get("H"),
                "Avg_KPI": vals.get("I"),
                "Count_No_ID": vals.get("J"),
            }
        if rnum == 9:
            pivot_summary["q1_tetap_grand_total_row9"] = vals.get("B")
        if rnum == 6:
            pivot_summary["q1_tetap_jakarta_row6"] = vals.get("B")
        if rnum == 19:
            pivot_summary["q2_retirement_grand_total_row19"] = vals.get("B")
        if rnum == 66:
            pivot_summary["q3_poor_kpi_grand_total_row66"] = vals.get("B")
        if rnum == 105:
            pivot_summary["q5_bonus_grand_total_row105"] = vals.get("B")

    # Unique counts & data quality metrics
    summary = {
        "metadata": {
            "source_file": str(RAW_XLSX.relative_to(ROOT)),
            "reference_date_O1": ref_date.isoformat() if ref_date else None,
            "raw_data_karyawan_rows_total_elements": len(dk_rows),
            "raw_populated_employee_rows": len(raw_records),
            "raw_trailing_blank_rows": blank_row_numbers,
            "partial_blank_rows": partial_blank_rows,
            "master_position_rows": len(df_mp),
            "master_position_trailing_blank_rows": mp_blank_rows,
            "whitespace_issues": whitespace_issues,
            "duplicate_no_id": int(df_clean["No ID"].duplicated().sum()),
            "duplicate_nama": int(df_clean["Nama Karyawan"].duplicated().sum()),
            "cross_table_mismatches": {
                "divisi_vs_master_position": div_mismatch,
                "jabatan_vs_master_position": jab_mismatch,
                "gaji_vs_master_salary": gaji_mismatch,
                "bonus_multiplier_vs_master_bonus": mult_mismatch,
            },
            "tenure_range_dates": [
                str(df_clean["Mulai Bekerja"].min()),
                str(df_clean["Mulai Bekerja"].max()),
            ],
            "birth_range_dates": [
                str(df_clean["Tanggal Lahir"].min()),
                str(df_clean["Tanggal Lahir"].max()),
            ],
        },
        "unique_counts": {col: int(df_clean[col].nunique()) for col in df_clean_out.columns},
        "categorical_distributions": {
            "Agama": df_clean["Agama"].value_counts().to_dict(),
            "Base": df_clean["Base"].value_counts().to_dict(),
            "Tipe_Karyawan": df_clean["Tipe Karyawan"].value_counts().to_dict(),
            "Divisi": df_clean["Divisi"].value_counts().to_dict(),
            "Jabatan": df_clean["Jabatan"].value_counts().to_dict(),
            "Jenis_Kelamin": df_clean["Jenis Kelamin (Detail)"].value_counts().to_dict(),
            "Tempat_Top10": df_clean["Tempat"].value_counts().head(10).to_dict(),
        },
        "kpis": {
            "total_employees": total_emp,
            "total_monthly_salary_idr": total_salary,
            "total_annual_base_salary_idr": total_salary * 12,
            "total_bonus_idr": total_bonus,
            "total_payroll_plus_bonus_month_idr": total_salary + total_bonus,
            "avg_monthly_salary_idr": round(float(df_tx["Gaji"].mean()), 2),
            "median_monthly_salary_idr": float(df_tx["Gaji"].median()),
            "avg_kpi": round(avg_kpi, 4),
            "median_kpi": round(med_kpi, 4),
            "poor_kpi_count_lt_70": int(len(q3_poor)),
            "poor_kpi_pct": round(len(q3_poor) / total_emp * 100, 2),
            "eligible_bonus_count_gt_90": int(df_tx["Eligible_Bonus"].sum()),
            "eligible_bonus_pct": round(float(df_tx["Eligible_Bonus"].mean()) * 100, 2),
            "tetap_jakarta_count": q1_val,
            "retirement_2025_excel_round_count": int(len(q2_excel)),
            "retirement_2025_exact_floor_count": int(len(q2_exact)),
        },
        "descriptive_stats": desc_stats,
        "question_answers": {
            "Q1_tetap_base_jakarta": q1_val,
            "Q2_retirement_2025_excel_round": json.loads(q2_excel.to_json(orient="records", date_format="iso")),
            "Q2_retirement_2025_exact_floor_count": int(len(q2_exact)),
            "Q3_poor_kpi_count": int(len(q3_poor)),
            "Q3_poor_kpi_by_div": q3_poor["Divisi"].value_counts().to_dict(),
            "Q3_poor_kpi_by_jabatan": q3_poor["Jabatan"].value_counts().to_dict(),
            "Q4_salary_by_position": q4_tbl.to_dict(orient="records"),
            "Q5_bonus_by_position": q5_tbl.to_dict(orient="records"),
            "Q6_gender_distribution": q6_tbl.to_dict(orient="records"),
            "Q7_recruitment_timeline": q7_tbl.to_dict(orient="records"),
        },
        "breakdowns": {
            "by_division": by_div.round(4).to_dict(orient="records"),
            "by_base": by_base.round(4).to_dict(orient="records"),
            "by_status": by_status.round(4).to_dict(orient="records"),
            "by_kpi_category": by_kpi_cat.round(4).to_dict(orient="records"),
            "retirement_forecast_2025_2030": retire_proj.to_dict(orient="records"),
        },
        "statistical_tests": {
            "spearman_kpi_vs_gaji": {"rho": round(float(r_kpi_gaji), 4), "p": round(float(p_kpi_gaji), 4)},
            "spearman_kpi_vs_usia": {"rho": round(float(r_kpi_usia), 4), "p": round(float(p_kpi_usia), 4)},
            "spearman_kpi_vs_tenure": {"rho": round(float(r_kpi_tenure), 4), "p": round(float(p_kpi_tenure), 4)},
            "spearman_usia_vs_gaji": {"rho": round(float(r_usia_gaji), 4), "p": round(float(p_usia_gaji), 4)},
            "spearman_tenure_vs_gaji": {"rho": round(float(r_tenure_gaji), 4), "p": round(float(p_tenure_gaji), 4)},
            "spearman_level_vs_kpi": {"rho": round(float(r_level_kpi), 4), "p": round(float(p_level_kpi), 4)},
            "mannwhitney_status_kpi": {"U": round(float(u_status_kpi), 4), "p": round(float(p_status_kpi), 4)},
            "mannwhitney_status_gaji": {"U": round(float(u_status_gaji), 4), "p": round(float(p_status_gaji), 4)},
            "mannwhitney_gender_kpi": {"U": round(float(u_gender_kpi), 4), "p": round(float(p_gender_kpi), 4)},
            "mannwhitney_gender_gaji": {"U": round(float(u_gender_gaji), 4), "p": round(float(p_gender_gaji), 4)},
            "kruskal_divisi_kpi": {"H": round(float(kw_div_kpi), 4), "p": round(float(p_div_kpi), 4)},
            "kruskal_divisi_gaji": {"H": round(float(kw_div_gaji), 4), "p": round(float(p_div_gaji), 4)},
            "kruskal_jabatan_kpi": {"H": round(float(kw_jab_kpi), 4), "p": round(float(p_jab_kpi), 4)},
            "chi2_gender_vs_status": {"chi2": round(float(chi2_gs), 4), "p": round(float(p_gs), 4)},
        },
        "pivot_reconciliation": pivot_summary,
    }

    SUMMARY_JSON.write_text(json.dumps(summary, indent=2, default=str), encoding="utf-8")
    print("Analysis complete! Summary written to:", SUMMARY_JSON)
    print("KPIs:", json.dumps(summary["kpis"], indent=2))
    print("Pivot reconciliation:", json.dumps(pivot_summary, indent=2))
    print("Cross-table mismatches:", summary["metadata"]["cross_table_mismatches"])
    print("Q2 Excel round >=50:", len(q2_excel), "Exact floor >=50:", len(q2_exact))
    print("Statistical tests:", json.dumps(summary["statistical_tests"], indent=2))


if __name__ == "__main__":
    main()
