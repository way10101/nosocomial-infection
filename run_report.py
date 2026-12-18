# -*- coding: utf-8 -*-
"""
院內感染統計報表自動彙總工具 (run_report.py)

功能：
1. 自動掃描 ./raw_data/ 內所有 .xlsx 來源檔，依表頭關鍵字自動分流：
   - 含「細菌名稱」欄位 -> 菌種與抗藥性處理模組
   - 含「病房」且含「佔床日數」欄位 -> 病房與感染率處理模組
2. 執行資料清理防呆（eCIM 右偏校準、排除小計/合計/空白列、菌種合併、抗藥性分類）。
3. 輸出與 v8 範本結構完全一致的 10 個工作表至 ./output/統計彙總.xlsx。

相容 Windows 本機 Anaconda Python 環境。
"""

import argparse
import os
import re
import sys
from pathlib import Path
from typing import Dict, List, Optional, Tuple

import openpyxl
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
import pandas as pd

import config


# ---------------------------------------------------------------------------
# 樣式定義
# ---------------------------------------------------------------------------
FONT_FAMILY = "Microsoft JhengHei"
TITLE_FONT = Font(name=FONT_FAMILY, size=13, bold=True, color="1F4E79")
SUBTITLE_FONT = Font(name=FONT_FAMILY, size=10, italic=True, color="595959")
SECTION_FONT = Font(name=FONT_FAMILY, size=11, bold=True, color="1F4E79")
HEADER_FONT = Font(name=FONT_FAMILY, size=10, bold=True, color="FFFFFF")
BOLD_FONT = Font(name=FONT_FAMILY, size=10, bold=True)
BODY_FONT = Font(name=FONT_FAMILY, size=10)

HEADER_FILL = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
SUBHEADER_FILL = PatternFill(start_color="2F5597", end_color="2F5597", fill_type="solid")
TOTAL_FILL = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
ZEBRA_FILL = PatternFill(start_color="F9FAFC", end_color="F9FAFC", fill_type="solid")

THIN_SIDE = Side(style="thin", color="D9D9D9")
BORDER_ALL = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)


def to_int(val) -> int:
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return 0
    try:
        return int(round(float(val)))
    except (ValueError, TypeError):
        return 0


def to_float(val) -> float:
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return 0.0
    try:
        return float(val)
    except (ValueError, TypeError):
        return 0.0


def extract_metadata_from_row(row_vals: List) -> Tuple[Optional[str], Optional[str]]:
    """從報表第一欄標題與第二欄日期區間擷取院區與年度。"""
    campus = None
    year = None
    if row_vals:
        title_str = str(row_vals[0] or "")
        m_campus = re.search(r"醫院(.+?)院區", title_str)
        if m_campus:
            campus = m_campus.group(1).strip()
        if len(row_vals) > 1 and row_vals[1] is not None:
            date_str = str(row_vals[1])
            m_year = re.search(r"(20\d{2})\d{4}", date_str)
            if m_year:
                year = m_year.group(1)
    return campus, year


def detect_file_type(ws) -> Tuple[Optional[str], Optional[int], List]:
    """
    掃描工作表前 10 列，判斷檔案類型與表頭列位置 (1-indexed)。
    回傳: (file_type, header_row_idx, header_values)
      file_type: "bacteria" | "ward" | None
    """
    max_scan = min(10, ws.max_row or 0)
    for r in range(1, max_scan + 1):
        row_vals = [ws.cell(r, c).value for c in range(1, (ws.max_column or 0) + 1)]
        str_vals = [str(v).strip() if v is not None else "" for v in row_vals]
        if "細菌名稱" in str_vals:
            return "bacteria", r, row_vals
        if "病房" in str_vals and "佔床日數" in str_vals:
            return "ward", r, row_vals
    return None, None, []


# ---------------------------------------------------------------------------
# 菌種與抗藥性處理模組
# ---------------------------------------------------------------------------
def classify_resistance(raw_name: str) -> str:
    for pat in config.CR_PATTERNS:
        if pat in raw_name:
            return "CR"
    for pat in config.MDR_PATTERNS:
        if pat in raw_name:
            return "MDR"
    for pat in config.VR_PATTERNS:
        if pat in raw_name:
            return "VR"
    for pat in config.MRSA_PATTERNS:
        if pat in raw_name:
            return "MRSA"
    return "一般菌株"


def normalize_species_name(raw_name: str) -> str:
    name = raw_name.strip()
    for pattern in config.NAME_CLEAN_REGEXES:
        name = re.sub(pattern, "", name).strip()
    # 合併 Acinetobacter baumannii 複合群與其他 Acinetobacter 屬
    if name in config.A_BAUMANNII_SPECIES:
        return config.A_BAUMANNII_MERGED_NAME
    if name.startswith("Acinetobacter "):
        return config.ACINETOBACTER_SPP_MERGED_NAME
    return name


def map_report_group(merged_species: str, category: str) -> str:
    if merged_species in config.EXACT_SPECIES_TO_GROUP:
        return config.EXACT_SPECIES_TO_GROUP[merged_species]
    if category == "革蘭氏陽性菌" and merged_species.startswith("Staphylococcus "):
        return "CONS"
    if category == "真菌":
        if merged_species in config.OTHER_CANDIDA_EXTRA_NAMES or "Candida" in merged_species:
            return "other Candida"
        return "other fungi"
    return "其他細菌"


def parse_bacteria_sheet(ws, header_row: int, header_vals: List) -> Tuple[List[Dict], Optional[str], Optional[str]]:
    """解析單一菌種報表工作表，含 eCIM 右偏自動校準與大類分區辨識。"""
    str_headers = [str(v).strip() if v is not None else "" for v in header_vals]
    col_name = str_headers.index("細菌名稱") + 1  # 1-indexed
    col_qty = str_headers.index("數量") + 1      # 1-indexed
    col_ecim_check = col_name + 1                # Unnamed: 3 (1-indexed = 4)

    site_cols = []
    for site in config.INFECTION_SITES:
        if site in str_headers:
            site_cols.append((site, str_headers.index(site) + 1))
        else:
            site_cols.append((site, None))

    campus, year = None, None
    records: List[Dict] = []
    current_block: List[Dict] = []

    for r in range(header_row + 1, (ws.max_row or 0) + 1):
        row_vals = [ws.cell(r, c).value for c in range(1, (ws.max_column or 0) + 1)]
        if campus is None or year is None:
            c_found, y_found = extract_metadata_from_row(row_vals)
            campus = campus or c_found
            year = year or y_found

        raw_name = ws.cell(r, col_name).value
        col4_val = ws.cell(r, col_ecim_check).value if col_ecim_check <= (ws.max_column or 0) else None

        raw_name_str = str(raw_name).strip() if raw_name is not None else ""
        col4_str = str(col4_val).strip() if col4_val is not None else ""

        # 排除合計列或完全空白尾列
        if "合計" in raw_name_str or "合計" in col4_str:
            continue
        if not raw_name_str:
            continue

        # 遇見「小計 ...」列：為當前區塊賦予細菌大類，並排除小計列本身
        if "小計" in raw_name_str:
            cat = config.SUBTOTAL_TO_CATEGORY.get(raw_name_str, raw_name_str.replace("小計", "").strip())
            for item in current_block:
                item["大類"] = cat
            records.extend(current_block)
            current_block = []
            continue

        # 防呆：偵測 Unnamed: 3 是否含 eCIM，若是則數量與 13 個部位向右偏移了 1 欄，須向右取 col+1（即向左校準還原）
        shift = 1 if "eCIM" in col4_str else 0

        qty = to_int(ws.cell(r, col_qty + shift).value)
        site_counts = {}
        for site, s_col in site_cols:
            if s_col is not None and (s_col + shift) <= (ws.max_column or 0):
                site_counts[site] = to_int(ws.cell(r, s_col + shift).value)
            else:
                site_counts[site] = 0

        # 避免讀到空白列
        if qty == 0 and sum(site_counts.values()) == 0:
            continue

        res_type = classify_resistance(raw_name_str)
        merged_sp = normalize_species_name(raw_name_str)

        rec = {
            "原始菌名": raw_name_str,
            "合併菌種": merged_sp,
            "抗藥類別": res_type,
            "大類": "未分類",
            "數量": qty,
        }
        rec.update(site_counts)
        current_block.append(rec)

    # 若檔案末尾沒有小計列，仍保留剩餘資料
    if current_block:
        records.extend(current_block)

    for rec in records:
        rec["報表對應群組"] = map_report_group(rec["合併菌種"], rec["大類"])

    return records, campus, year


# ---------------------------------------------------------------------------
# 病房與感染率處理模組
# ---------------------------------------------------------------------------
def parse_ward_sheet(ws, header_row: int, header_vals: List) -> Tuple[List[Dict], Optional[str], Optional[str]]:
    """解析病房與感染率報表工作表。"""
    str_headers = [str(v).strip() if v is not None else "" for v in header_vals]

    def find_col(name: str) -> Optional[int]:
        return (str_headers.index(name) + 1) if name in str_headers else None

    col_ward = find_col("病房")
    col_inf = find_col("感染人次")
    col_bed = find_col("佔床日數")
    col_dis = find_col("出院人數")
    site_cols = [(s, find_col(s)) for s in config.INFECTION_SITES]

    campus, year = None, None
    records: List[Dict] = []

    for r in range(header_row + 1, (ws.max_row or 0) + 1):
        row_vals = [ws.cell(r, c).value for c in range(1, (ws.max_column or 0) + 1)]
        if campus is None or year is None:
            c_found, y_found = extract_metadata_from_row(row_vals)
            campus = campus or c_found
            year = year or y_found

        ward_val = ws.cell(r, col_ward).value if col_ward else None
        ward_str = str(ward_val).strip() if ward_val is not None else ""
        if not ward_str or "合計" in ward_str or "小計" in ward_str:
            continue

        inf_cnt = to_int(ws.cell(r, col_inf).value) if col_inf else 0
        bed_days = to_int(ws.cell(r, col_bed).value) if col_bed else 0
        discharges = to_int(ws.cell(r, col_dis).value) if col_dis else 0

        rec = {
            "病房": ward_str,
            "感染人次": inf_cnt,
            "佔床日數": bed_days,
            "出院人數": discharges,
        }
        for site, s_col in site_cols:
            rec[site] = to_int(ws.cell(r, s_col).value) if s_col else 0
        records.append(rec)

    return records, campus, year


# ---------------------------------------------------------------------------
# 輔助計算函式
# ---------------------------------------------------------------------------
def lookup_site_count(merged_df: pd.DataFrame, site: str, item: Dict) -> int:
    mtype = item["match_type"]
    targets = item["targets"]
    if mtype == "zero" or merged_df.empty:
        return 0
    if mtype == "species":
        mask = merged_df["合併菌種"].isin(targets)
        return int(merged_df.loc[mask, site].sum())
    if mtype == "contains":
        mask = merged_df["合併菌種"].apply(lambda x: any(t in str(x) for t in targets))
        return int(merged_df.loc[mask, site].sum())
    return 0


def style_header_row(ws, row_idx: int, max_col: int, fill=HEADER_FILL):
    for c in range(1, max_col + 1):
        cell = ws.cell(row_idx, c)
        cell.font = HEADER_FONT
        cell.fill = fill
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = BORDER_ALL


def auto_fit_columns(ws, min_width: int = 10, max_width: int = 42):
    for col in ws.columns:
        col_letter = get_column_letter(col[0].column)
        max_len = 0
        for cell in col:
            if cell.row in (1, 2) and ws.title in (
                "總覽", "單一菌種23頁_合併總數", "BSI_2025", "UTI_2025",
                "SSI_2025", "LRI_2025", "CR_MDR_VR明細", "部位與千人日率",
            ):
                continue
            val = cell.value
            if val is None:
                continue
            s = str(val)
            if s.startswith("="):
                s = "12345.67"
            # 中文字元寬度估算為 2
            length = sum(2 if ord(ch) > 127 else 1 for ch in s)
            if length > max_len:
                max_len = length
        ws.column_dimensions[col_letter].width = max(min_width, min(max_width, max_len + 3))


# ---------------------------------------------------------------------------
# 10 個輸出工作表建構函式
# ---------------------------------------------------------------------------
def build_overview_sheet(
    wb: openpyxl.Workbook,
    year_str: str,
    campus_str: str,
    df_bac: pd.DataFrame,
    df_ward: pd.DataFrame,
):
    ws = wb.create_sheet("總覽")
    ws.views.sheetView[0].showGridLines = True

    ws["A1"] = f"{year_str} {campus_str} 醫療照護相關感染統計彙總".strip()
    ws["A1"].font = TITLE_FONT
    ws["A2"] = "註：BSI / UTI / SSI / LRI 已依各自獨立清單拆表，數值與公式可直接整欄複製貼上。"
    ws["A2"].font = SUBTITLE_FONT

    # 一、全院細菌大類分佈
    ws["A4"] = "一、全院細菌大類分佈"
    ws["A4"].font = SECTION_FONT
    ws.append(["細菌大類", "菌株數", "佔比 (%)"])  # row 5
    style_header_row(ws, 5, 3)

    cat_counts = df_bac.groupby("大類")["數量"].sum().to_dict() if not df_bac.empty else {}
    for idx, cat in enumerate(config.CATEGORY_DISPLAY_ORDER, start=6):
        ws.cell(idx, 1, cat).font = BODY_FONT
        c_cnt = ws.cell(idx, 2, int(cat_counts.get(cat, 0)))
        c_cnt.font = BODY_FONT
        c_cnt.number_format = "#,##0"
        c_pct = ws.cell(idx, 3, f"=IF($B$10>0, B{idx}/$B$10, 0)")
        c_pct.font = BODY_FONT
        c_pct.number_format = "0.0%"
        for c in range(1, 4):
            ws.cell(idx, c).border = BORDER_ALL

    ws.cell(10, 1, "總菌株數").font = BOLD_FONT
    ws.cell(10, 2, "=SUM(B6:B9)").font = BOLD_FONT
    ws.cell(10, 2).number_format = "#,##0"
    ws.cell(10, 3, "=SUM(C6:C9)").font = BOLD_FONT
    ws.cell(10, 3).number_format = "0.0%"
    for c in range(1, 4):
        ws.cell(10, c).fill = TOTAL_FILL
        ws.cell(10, c).border = BORDER_ALL

    # 柱狀圖
    chart = BarChart()
    chart.type = "col"
    chart.style = 10
    chart.title = f"{year_str} 細菌大類菌株數分佈"
    chart.y_axis.title = "菌株數"
    chart.x_axis.title = "細菌大類"
    chart.legend = None
    data_ref = Reference(ws, min_col=2, min_row=5, max_row=9)
    cats_ref = Reference(ws, min_col=1, min_row=6, max_row=9)
    chart.add_data(data_ref, titles_from_data=True)
    chart.set_categories(cats_ref)
    chart.width = 14
    chart.height = 8.5
    ws.add_chart(chart, "E4")

    # 二、全院抗藥性菌株總覽
    total_bac = int(df_bac["數量"].sum()) if not df_bac.empty else 0
    res_counts = df_bac.groupby("抗藥類別")["數量"].sum().to_dict() if not df_bac.empty else {}
    cr_mdr_cnt = int(res_counts.get("CR", 0) + res_counts.get("MDR", 0))
    vr_cnt = int(res_counts.get("VR", 0))
    mrsa_cnt = int(res_counts.get("MRSA", 0))
    normal_cnt = int(res_counts.get("一般菌株", 0))

    ws["A12"] = f"二、全院抗藥性菌株總覽（佔總菌株數 {total_bac:,} 株）"
    ws["A12"].font = SECTION_FONT
    for c, h in enumerate(["抗藥類別", "菌株數", "佔全院總株數比例 (%)"], start=1):
        ws.cell(13, c, h)
    style_header_row(ws, 13, 3)

    res_rows = [
        ("CR (含MDR)", cr_mdr_cnt),
        ("VR", vr_cnt),
        ("MRSA", mrsa_cnt),
        ("一般菌株", normal_cnt),
    ]
    for idx, (label, val) in enumerate(res_rows, start=14):
        ws.cell(idx, 1, label).font = BODY_FONT
        c_v = ws.cell(idx, 2, val)
        c_v.font = BODY_FONT
        c_v.number_format = "#,##0"
        c_p = ws.cell(idx, 3, f"=IF($B$10>0, B{idx}/$B$10, 0)")
        c_p.font = BODY_FONT
        c_p.number_format = "0.0%"
        for c in range(1, 4):
            ws.cell(idx, c).border = BORDER_ALL

    # 三、全院感染率指標
    tot_inf = int(df_ward["感染人次"].sum()) if not df_ward.empty else 0
    tot_bed = int(df_ward["佔床日數"].sum()) if not df_ward.empty else 0
    tot_dis = int(df_ward["出院人數"].sum()) if not df_ward.empty else 0

    ws["A20"] = "三、全院感染率指標"
    ws["A20"].font = SECTION_FONT
    for c, h in enumerate(["指標項目", "數值", "單位"], start=1):
        ws.cell(21, c, h)
    style_header_row(ws, 21, 3)

    ward_metrics = [
        ("總感染人次", tot_inf, "人次", "#,##0"),
        ("總佔床日數", tot_bed, "人日", "#,##0"),
        ("總出院人數", tot_dis, "人", "#,##0"),
        ("全院感染千人日率", "=IF(B23>0, B22/B23*1000, 0)", "‰", "0.00"),
        ("全院感染人數率", "=IF(B24>0, B22/B24, 0)", "%", "0.00%"),
    ]
    for idx, (label, val, unit, num_fmt) in enumerate(ward_metrics, start=22):
        ws.cell(idx, 1, label).font = BODY_FONT
        c_v = ws.cell(idx, 2, val)
        c_v.font = BOLD_FONT if isinstance(val, str) and val.startswith("=") else BODY_FONT
        c_v.number_format = num_fmt
        ws.cell(idx, 3, unit).font = BODY_FONT
        ws.cell(idx, 3).alignment = Alignment(horizontal="center")
        for c in range(1, 4):
            ws.cell(idx, c).border = BORDER_ALL

    ws.column_dimensions["A"].width = 24
    ws.column_dimensions["B"].width = 16
    ws.column_dimensions["C"].width = 22


def build_single_species_summary_sheet(wb: openpyxl.Workbook, year_int: int, df_merged: pd.DataFrame):
    ws = wb.create_sheet("單一菌種23頁_合併總數")
    ws["A1"] = f"{year_int} 單一菌種總數彙總（已合併一般／CR／MDR／VR）"
    ws["A1"].font = TITLE_FONT
    ws["A2"] = "欄位順序：年度 | Total | BSI | UTI | SSI | CVS | SKN | Others | Total_校對 | BSI_% | UTI_% | SSI_% | CVS_% | SKN_% | Others_%"
    ws["A2"].font = SUBTITLE_FONT

    headers = [
        "群組/工作表", "年度", "Total", "BSI", "UTI", "SSI", "CVS", "SKN", "Others",
        "Total_校對", "BSI_%", "UTI_%", "SSI_%", "CVS_%", "SKN_%", "Others_%",
    ]
    for c, h in enumerate(headers, start=1):
        ws.cell(4, c, h)
    style_header_row(ws, 4, len(headers))

    # 先依「報表對應群組」彙總
    group_totals: Dict[str, Dict[str, int]] = {}
    if not df_merged.empty:
        grp_df = df_merged.groupby("報表對應群組")[["數量"] + config.INFECTION_SITES].sum()
        for grp_name, row in grp_df.iterrows():
            bsi = int(row["BSI"])
            uti = int(row["UTI"])
            ssi = int(row["SSI"])
            cvs = int(row["CVS"])
            skn = int(row["SKN"])
            total = int(row["數量"])
            others = total - (bsi + uti + ssi + cvs + skn)
            group_totals[grp_name] = {
                "Total": total, "BSI": bsi, "UTI": uti, "SSI": ssi,
                "CVS": cvs, "SKN": skn, "Others": others,
            }

    zero_dict = {"Total": 0, "BSI": 0, "UTI": 0, "SSI": 0, "CVS": 0, "SKN": 0, "Others": 0}

    for r_idx, spec in enumerate(config.SINGLE_SPECIES_SUMMARY_ROWS, start=5):
        agg = zero_dict.copy()
        for src in spec["sources"]:
            src_vals = group_totals.get(src, zero_dict)
            for k in agg:
                agg[k] += src_vals[k]

        ws.cell(r_idx, 1, spec["label"]).font = BODY_FONT
        ws.cell(r_idx, 2, year_int).font = BODY_FONT
        ws.cell(r_idx, 2).alignment = Alignment(horizontal="center")

        vals = [agg["Total"], agg["BSI"], agg["UTI"], agg["SSI"], agg["CVS"], agg["SKN"], agg["Others"]]
        for offset, v in enumerate(vals):
            c = ws.cell(r_idx, 3 + offset, v)
            c.font = BODY_FONT
            c.number_format = "#,##0"

        # Total_校對
        c_chk = ws.cell(r_idx, 10, f"=SUM(D{r_idx}:I{r_idx})")
        c_chk.font = BODY_FONT
        c_chk.number_format = "#,##0"

        # 百分比公式 (BSI_% .. Others_%)
        for col_offset, col_letter in enumerate(["D", "E", "F", "G", "H", "I"]):
            c_pct = ws.cell(r_idx, 11 + col_offset, f"=IF(C{r_idx}>0, {col_letter}{r_idx}/C{r_idx}*100, 0)")
            c_pct.font = BODY_FONT
            c_pct.number_format = "0.0"

        for c in range(1, len(headers) + 1):
            ws.cell(r_idx, c).border = BORDER_ALL

    auto_fit_columns(ws)
    ws.column_dimensions["A"].width = 32


def build_site_species_sheets(wb: openpyxl.Workbook, year_int: int, df_merged: pd.DataFrame):
    """建立 BSI_2025、UTI_2025、SSI_2025、LRI_2025 四個獨立菌種工作表。"""
    for site in ["BSI", "UTI", "SSI", "LRI"]:
        sheet_name = f"{site}_{year_int}"
        ws = wb.create_sheet(sheet_name)
        ws["A1"] = f"各年度主要 {site} 院內感染細菌 ({year_int})"
        ws["A1"].font = TITLE_FONT
        ws["A2"] = f"菌種順序對齊歷年 {site} 總表清單，整欄數值可直接複製貼回 {year_int} 欄。"
        ws["A2"].font = SUBTITLE_FONT

        ws.cell(4, 1, "年度 / 菌種")
        ws.cell(4, 2, year_int)
        style_header_row(ws, 4, 2)

        for r_idx, item in enumerate(config.SITE_SPECIES_LISTS[site], start=5):
            cnt = lookup_site_count(df_merged, site, item)
            c1 = ws.cell(r_idx, 1, item["label"])
            c1.font = BODY_FONT
            c1.border = BORDER_ALL
            c2 = ws.cell(r_idx, 2, cnt)
            c2.font = BODY_FONT
            c2.number_format = "#,##0"
            c2.border = BORDER_ALL

        ws.column_dimensions["A"].width = 32
        ws.column_dimensions["B"].width = 14


def build_cr_mdr_vr_sheet(wb: openpyxl.Workbook, year_int: int, df_bac: pd.DataFrame, df_merged: pd.DataFrame):
    ws = wb.create_sheet("CR_MDR_VR明細")
    ws["A1"] = f"{year_int} CR（含 MDR）與 VR / MRSA 抗藥性菌種統計明細"
    ws["A1"].font = TITLE_FONT

    headers = [
        "菌種", "總株數", "CR株數", "MDR株數", "CR(含MDR)合計", "CR(含MDR)佔比",
    ] + [f"CR/MDR_{s}" for s in config.INFECTION_SITES]

    for c, h in enumerate(headers, start=1):
        ws.cell(3, c, h)
    style_header_row(ws, 3, len(headers))

    # 依合併菌種計算總株數
    total_by_sp = df_merged.set_index("合併菌種")["數量"].to_dict() if not df_merged.empty else {}

    # 篩選 CR 與 MDR 菌株
    df_cr_mdr = df_bac[df_bac["抗藥類別"].isin(["CR", "MDR"])] if not df_bac.empty else pd.DataFrame()
    cr_rows = []
    if not df_cr_mdr.empty:
        for sp, grp in df_cr_mdr.groupby("合併菌種"):
            cr_cnt = int(grp.loc[grp["抗藥類別"] == "CR", "數量"].sum())
            mdr_cnt = int(grp.loc[grp["抗藥類別"] == "MDR", "數量"].sum())
            tot_res = cr_cnt + mdr_cnt
            tot_sp = int(total_by_sp.get(sp, tot_res))
            site_vals = [int(grp[s].sum()) for s in config.INFECTION_SITES]
            cr_rows.append((sp, tot_sp, cr_cnt, mdr_cnt, tot_res, site_vals))

    # 依 CR(含MDR)合計 降冪、菌種 升冪排序
    cr_rows.sort(key=lambda x: (-x[4], x[0]))

    start_row = 4
    for idx, (sp, tot_sp, cr_cnt, mdr_cnt, tot_res, site_vals) in enumerate(cr_rows):
        r = start_row + idx
        ws.cell(r, 1, sp).font = BODY_FONT
        ws.cell(r, 2, tot_sp).number_format = "#,##0"
        ws.cell(r, 3, cr_cnt).number_format = "#,##0"
        ws.cell(r, 4, mdr_cnt).number_format = "#,##0"
        ws.cell(r, 5, tot_res).number_format = "#,##0"
        ws.cell(r, 6, tot_res / tot_sp if tot_sp > 0 else 0.0).number_format = "0.0%"
        for s_idx, sv in enumerate(site_vals):
            ws.cell(r, 7 + s_idx, sv).number_format = "#,##0"
        for c in range(1, len(headers) + 1):
            ws.cell(r, c).font = BODY_FONT
            ws.cell(r, c).border = BORDER_ALL

    end_data_row = start_row + len(cr_rows) - 1
    sum_row = end_data_row + 1 if cr_rows else start_row
    ws.cell(sum_row, 1, "CR(含MDR) 相關菌種合計").font = BOLD_FONT
    if cr_rows:
        for c in [2, 3, 4, 5] + list(range(7, len(headers) + 1)):
            col_l = get_column_letter(c)
            cell = ws.cell(sum_row, c, f"=SUM({col_l}{start_row}:{col_l}{end_data_row})")
            cell.font = BOLD_FONT
            cell.number_format = "#,##0"
        c_pct = ws.cell(sum_row, 6, f"=IF(B{sum_row}>0, E{sum_row}/B{sum_row}, 0)")
        c_pct.font = BOLD_FONT
        c_pct.number_format = "0.0%"
    for c in range(1, len(headers) + 1):
        ws.cell(sum_row, c).fill = TOTAL_FILL
        ws.cell(sum_row, c).border = BORDER_ALL

    # 下方附 VRE 與 MRSA 統計
    vr_title_row = sum_row + 2
    ws.cell(vr_title_row, 1, "VRE 與 MRSA 抗藥性菌株統計").font = SECTION_FONT
    vr_header_row = vr_title_row + 1
    vr_headers = [
        "菌種 / 抗藥類別", "總株數", "抗藥株數", "抗藥佔比",
    ] + [f"部位_{s}" for s in config.INFECTION_SITES]
    for c, h in enumerate(vr_headers, start=1):
        ws.cell(vr_header_row, c, h)
    style_header_row(ws, vr_header_row, len(vr_headers), fill=SUBHEADER_FILL)

    vr_targets = [
        ("Enterococcus faecium (VRE)", "VR", "Enterococcus faecium"),
        ("Staphylococcus aureus (MRSA)", "MRSA", "Staphylococcus aureus"),
    ]
    for offset, (label, res_code, base_sp) in enumerate(vr_targets, start=1):
        r = vr_header_row + offset
        sub = df_bac[df_bac["抗藥類別"] == res_code] if not df_bac.empty else pd.DataFrame()
        res_cnt = int(sub["數量"].sum()) if not sub.empty else 0
        tot_sp = int(total_by_sp.get(base_sp, res_cnt))
        ws.cell(r, 1, label).font = BODY_FONT
        ws.cell(r, 2, tot_sp).number_format = "#,##0"
        ws.cell(r, 3, res_cnt).number_format = "#,##0"
        ws.cell(r, 4, f"=IF(B{r}>0, C{r}/B{r}, 0)").number_format = "0.0%"
        for s_idx, s in enumerate(config.INFECTION_SITES):
            sv = int(sub[s].sum()) if not sub.empty else 0
            ws.cell(r, 5 + s_idx, sv).number_format = "#,##0"
        for c in range(1, len(vr_headers) + 1):
            ws.cell(r, c).font = BODY_FONT
            ws.cell(r, c).border = BORDER_ALL

    auto_fit_columns(ws)
    ws.column_dimensions["A"].width = 34


def build_site_rate_sheet(wb: openpyxl.Workbook, year_int: int, df_ward: pd.DataFrame):
    ws = wb.create_sheet("部位與千人日率")
    roc_year = year_int - 1911
    ws["A1"] = f"{roc_year}年 ({year_int}) 院內感染主要部位分佈率與千人日率"
    ws["A1"].font = TITLE_FONT

    headers = ["感染部位"] + config.INFECTION_SITES + ["total", "總佔床數"]
    for c, h in enumerate(headers, start=1):
        ws.cell(3, c, h)
    style_header_row(ws, 3, len(headers))

    tot_bed = int(df_ward["佔床日數"].sum()) if not df_ward.empty else 0
    ws.cell(4, 1, "各部位感染人次").font = BOLD_FONT
    for s_idx, s in enumerate(config.INFECTION_SITES):
        cnt = int(df_ward[s].sum()) if not df_ward.empty else 0
        c = ws.cell(4, 2 + s_idx, cnt)
        c.font = BODY_FONT
        c.number_format = "#,##0"

    c_tot = ws.cell(4, 15, "=SUM(B4:N4)")
    c_tot.font = BOLD_FONT
    c_tot.number_format = "#,##0"
    c_bed = ws.cell(4, 16, tot_bed)
    c_bed.font = BOLD_FONT
    c_bed.number_format = "#,##0"

    ws.cell(5, 1, "各部位感染百分比 (%)").font = BOLD_FONT
    ws.cell(6, 1, "各部位感染千人日率 (‰)").font = BOLD_FONT
    for s_idx in range(len(config.INFECTION_SITES)):
        col_l = get_column_letter(2 + s_idx)
        c_pct = ws.cell(5, 2 + s_idx, f"=IF($O$4>0, {col_l}4/$O$4*100, 0)")
        c_pct.font = BODY_FONT
        c_pct.number_format = "0.00"
        c_rate = ws.cell(6, 2 + s_idx, f"=IF($P$4>0, {col_l}4/$P$4*1000, 0)")
        c_rate.font = BODY_FONT
        c_rate.number_format = "0.00"

    c_pct_sum = ws.cell(5, 15, "=SUM(B5:N5)")
    c_pct_sum.font = BOLD_FONT
    c_pct_sum.number_format = "0.00"

    ws.cell(7, 1, "總感染千人日率 (‰) =").font = BOLD_FONT
    c_tot_rate = ws.cell(7, 2, "=IF(P4>0, O4/P4*1000, 0)")
    c_tot_rate.font = BOLD_FONT
    c_tot_rate.number_format = "0.00"

    for r in range(4, 7):
        for c in range(1, len(headers) + 1):
            ws.cell(r, c).border = BORDER_ALL
    ws.cell(7, 1).border = BORDER_ALL
    ws.cell(7, 2).border = BORDER_ALL
    ws.cell(7, 1).fill = TOTAL_FILL
    ws.cell(7, 2).fill = TOTAL_FILL

    auto_fit_columns(ws, min_width=9)
    ws.column_dimensions["A"].width = 24


def build_merged_species_detail_sheet(wb: openpyxl.Workbook, df_merged: pd.DataFrame):
    ws = wb.create_sheet("菌種合併明細")
    headers = ["大類", "合併菌種", "報表對應群組", "數量"] + config.INFECTION_SITES
    for c, h in enumerate(headers, start=1):
        ws.cell(1, c, h)
    style_header_row(ws, 1, len(headers))

    if not df_merged.empty:
        df_sorted = df_merged.sort_values(["大類", "合併菌種"]).reset_index(drop=True)
        for idx, row in df_sorted.iterrows():
            r = idx + 2
            ws.cell(r, 1, row["大類"])
            ws.cell(r, 2, row["合併菌種"])
            ws.cell(r, 3, row["報表對應群組"])
            ws.cell(r, 4, int(row["數量"])).number_format = "#,##0"
            for s_idx, s in enumerate(config.INFECTION_SITES):
                ws.cell(r, 5 + s_idx, int(row[s])).number_format = "#,##0"
            for c in range(1, len(headers) + 1):
                ws.cell(r, c).font = BODY_FONT
                ws.cell(r, c).border = BORDER_ALL
        last_row = len(df_sorted) + 1
    else:
        last_row = 1

    ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{last_row}"
    ws.freeze_panes = "A2"
    auto_fit_columns(ws, min_width=8)
    ws.column_dimensions["A"].width = 16
    ws.column_dimensions["B"].width = 38
    ws.column_dimensions["C"].width = 28


def build_ward_detail_sheet(wb: openpyxl.Workbook, df_ward: pd.DataFrame):
    ws = wb.create_sheet("病房明細")
    headers = [
        "病房", "是否ICU(暫估)", "感染人次", "佔床日數", "人日率", "出院人數", "人數率",
    ] + config.INFECTION_SITES
    for c, h in enumerate(headers, start=1):
        ws.cell(1, c, h)
    style_header_row(ws, 1, len(headers))

    if not df_ward.empty:
        df_sorted = df_ward.sort_values("病房").reset_index(drop=True)
        for idx, row in df_sorted.iterrows():
            r = idx + 2
            ward = row["病房"]
            is_icu = "ICU/RCC" if any(k in ward.upper() for k in config.ICU_WARD_KEYWORDS) else "non-ICU"
            inf_cnt = int(row["感染人次"])
            bed_days = int(row["佔床日數"])
            discharges = int(row["出院人數"])
            pd_rate = round(inf_cnt / bed_days * 1000, 1) if bed_days > 0 else 0.0
            pt_rate = round(inf_cnt / discharges * 100, 1) if discharges > 0 else 0.0

            ws.cell(r, 1, ward)
            ws.cell(r, 2, is_icu)
            ws.cell(r, 3, inf_cnt).number_format = "#,##0"
            ws.cell(r, 4, bed_days).number_format = "#,##0"
            ws.cell(r, 5, pd_rate).number_format = "0.0"
            ws.cell(r, 6, discharges).number_format = "#,##0"
            ws.cell(r, 7, pt_rate).number_format = "0.0"
            for s_idx, s in enumerate(config.INFECTION_SITES):
                ws.cell(r, 8 + s_idx, int(row[s])).number_format = "#,##0"
            for c in range(1, len(headers) + 1):
                ws.cell(r, c).font = BODY_FONT
                ws.cell(r, c).border = BORDER_ALL
        last_row = len(df_sorted) + 1
    else:
        last_row = 1

    ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{last_row}"
    ws.freeze_panes = "A2"
    auto_fit_columns(ws, min_width=8)
    ws.column_dimensions["A"].width = 14
    ws.column_dimensions["B"].width = 16


# ---------------------------------------------------------------------------
# 主流程
# ---------------------------------------------------------------------------
def main():
    parser = argparse.ArgumentParser(description="院內感染統計報表批次處理工具")
    parser.add_argument("--input-dir", default=config.DEFAULT_RAW_DIR, help="原始 Excel 來源資料夾 (預設: raw_data)")
    parser.add_argument("--output", default=config.DEFAULT_OUTPUT_FILE, help="輸出彙總檔路徑 (預設: output/統計彙總.xlsx)")
    parser.add_argument("--campus", default=None, help="指定院區名稱（選填，預設自動從來源表頭擷取）")
    parser.add_argument("--year", type=int, default=None, help="指定統計年度（選填，預設自動從來源表頭擷取）")
    args = parser.parse_args()

    raw_dir = Path(args.input_dir)
    out_path = Path(args.output)
    raw_dir.mkdir(parents=True, exist_ok=True)
    out_path.parent.mkdir(parents=True, exist_ok=True)

    excel_files = sorted(
        f for f in raw_dir.glob("*.xlsx")
        if not f.name.startswith("~$")
    )

    if not excel_files:
        print(f"[提示] 在 {raw_dir} 中找不到任何 .xlsx 來源檔案，請先放入原始報表後再執行。")
        sys.exit(0)

    print(f"[開始] 掃描資料夾: {raw_dir}（共 {len(excel_files)} 個 .xlsx 檔案）")

    all_bac_records: List[Dict] = []
    all_ward_records: List[Dict] = []
    detected_campus = None
    detected_year = None
    success_count = 0
    fail_count = 0

    for fpath in excel_files:
        try:
            wb_in = openpyxl.load_workbook(fpath, data_only=True)
            ws_in = wb_in.active
            ftype, h_row, h_vals = detect_file_type(ws_in)

            if ftype == "bacteria":
                recs, c_name, y_name = parse_bacteria_sheet(ws_in, h_row, h_vals)
                all_bac_records.extend(recs)
                detected_campus = detected_campus or c_name
                detected_year = detected_year or y_name
                print(f"  [成功] {fpath.name} -> 菌種與抗藥性模組（讀取 {len(recs)} 筆有效菌株紀錄）")
                success_count += 1
            elif ftype == "ward":
                recs, c_name, y_name = parse_ward_sheet(ws_in, h_row, h_vals)
                all_ward_records.extend(recs)
                detected_campus = detected_campus or c_name
                detected_year = detected_year or y_name
                print(f"  [成功] {fpath.name} -> 病房與感染率模組（讀取 {len(recs)} 筆病房紀錄）")
                success_count += 1
            else:
                print(f"  [略過] {fpath.name} -> 無法辨識表頭關鍵字（非菌種或病房報表）")
                fail_count += 1
        except Exception as exc:
            print(f"  [失敗] {fpath.name} -> 處理發生錯誤: {exc}")
            fail_count += 1

    if not all_bac_records and not all_ward_records:
        print("[結束] 無有效資料可供彙總，未產生輸出檔案。")
        sys.exit(1)

    year_int = args.year or (int(detected_year) if detected_year else 2025)
    campus_str = args.campus or detected_campus or ""

    # 彙整菌種資料
    if all_bac_records:
        df_bac = pd.DataFrame(all_bac_records)
        df_merged = (
            df_bac.groupby(["大類", "合併菌種", "報表對應群組"], as_index=False)[["數量"] + config.INFECTION_SITES]
            .sum()
        )
    else:
        cols = ["大類", "合併菌種", "報表對應群組", "抗藥類別", "數量"] + config.INFECTION_SITES
        df_bac = pd.DataFrame(columns=cols)
        df_merged = pd.DataFrame(columns=["大類", "合併菌種", "報表對應群組", "數量"] + config.INFECTION_SITES)

    # 彙整病房資料（跨月/多檔時依病房加總）
    if all_ward_records:
        df_ward_raw = pd.DataFrame(all_ward_records)
        df_ward = (
            df_ward_raw.groupby("病房", as_index=False)[["感染人次", "佔床日數", "出院人數"] + config.INFECTION_SITES]
            .sum()
        )
    else:
        df_ward = pd.DataFrame(columns=["病房", "感染人次", "佔床日數", "出院人數"] + config.INFECTION_SITES)

    # 產生 10 個工作表
    wb_out = openpyxl.Workbook()
    wb_out.remove(wb_out.active)

    build_overview_sheet(wb_out, str(year_int), campus_str, df_bac, df_ward)
    build_single_species_summary_sheet(wb_out, year_int, df_merged)
    build_site_species_sheets(wb_out, year_int, df_merged)
    build_cr_mdr_vr_sheet(wb_out, year_int, df_bac, df_merged)
    build_site_rate_sheet(wb_out, year_int, df_ward)
    build_merged_species_detail_sheet(wb_out, df_merged)
    build_ward_detail_sheet(wb_out, df_ward)

    wb_out.save(out_path)
    print(f"[完成] 檔案處理摘要：成功 {success_count} 檔，略過/失敗 {fail_count} 檔")
    print(f"[輸出] 已儲存至：{out_path}（共 {len(wb_out.sheetnames)} 個工作表）")


if __name__ == "__main__":
    main()
