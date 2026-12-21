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


SUSPICIOUS_RESISTANCE_RE = re.compile(
    r"(?<![A-Za-z])(CR|MDR|XDR|PDR|CRE|CRAB|CRPA|VRE|MRSA|ESBL)(?![A-Za-z])"
)


def make_issue(level: str, file_name: str, row, category: str, target: str, message: str) -> Dict:
    return {
        "等級": level,  # "error" | "warning" | "info"
        "檔案": file_name or "-",
        "列號": str(row) if row is not None else "-",
        "檢查項目": category,
        "對象": target or "-",
        "說明": message,
    }


def parse_int_checked(val) -> Tuple[int, bool, bool]:
    """回傳 (int_val, is_valid, is_negative)。空白或 None 視為合法的 0。"""
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return 0, True, False
    if isinstance(val, str) and val.strip() == "":
        return 0, True, False
    try:
        f = float(val)
        iv = int(round(f))
        return iv, True, (iv < 0)
    except (ValueError, TypeError):
        return 0, False, False


def to_int(val) -> int:
    iv, _, _ = parse_int_checked(val)
    return iv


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


class _GridCell:
    __slots__ = ("value",)

    def __init__(self, value):
        self.value = value


class GridSheet:
    """將 Tab 分隔的 .txt 文字檔包裝成與 openpyxl Worksheet 相同介面的物件。"""

    def __init__(self, rows: List[List[str]]):
        self._rows = rows
        self.max_row = len(rows)
        self.max_column = max((len(r) for r in rows), default=0)

    def cell(self, row: int, column: int) -> _GridCell:
        if 1 <= row <= self.max_row:
            r_vals = self._rows[row - 1]
            if 1 <= column <= len(r_vals):
                v = r_vals[column - 1]
                return _GridCell(v if v != "" else None)
        return _GridCell(None)


def decode_txt_bytes(raw_bytes: bytes) -> str:
    for enc in ("utf-8-sig", "cp950", "big5", "utf-8"):
        try:
            return raw_bytes.decode(enc)
        except UnicodeDecodeError:
            continue
    return raw_bytes.decode("cp950", errors="replace")


def _strip_none_wrapper(val: str) -> str:
    s = val.strip()
    if s == "None":
        return ""
    if s.startswith("None") and s.endswith("None") and len(s) >= 8:
        return s[4:-4].strip()
    return s


def _split_txt_line(line: str, delimiter: str) -> List[str]:
    if delimiter != ",":
        return [_strip_none_wrapper(tok) for tok in line.split(delimiter)]

    # 逗號分隔時，將「None...None」視為文字辨識符號（類似 CSV 引號），
    # 避免欄位內的逗號（如 mCIM(+),eCIM(+)）被誤切為兩欄
    fields: List[str] = []
    n = len(line)
    i = 0
    while i < n:
        if line.startswith("None", i):
            j = i + 4
            found_end = -1
            while True:
                idx = line.find("None", j)
                if idx == -1:
                    break
                after = idx + 4
                if after == n or line[after] == ",":
                    found_end = idx
                    break
                j = idx + 1
            if found_end != -1:
                fields.append(line[i + 4:found_end].strip())
                i = found_end + 4
                if i < n and line[i] == ",":
                    i += 1
                    if i == n:
                        fields.append("")
                continue

        comma_idx = line.find(",", i)
        if comma_idx == -1:
            fields.append(_strip_none_wrapper(line[i:]))
            break
        fields.append(_strip_none_wrapper(line[i:comma_idx]))
        i = comma_idx + 1
        if i == n:
            fields.append("")
    return fields


def _normalize_ward_txt_rows(rows: List[List[str]]) -> List[List[str]]:
    """
    將 Crystal Reports / HIS 匯出、含空白欄位移位的病房 .TXT 列還原為標準 21 欄格式：
    [標題, 日期, 病房, 感染人次, 佔床日數, 人日率, 出院人數, 人數率, BSI..USI(13欄)]
    """
    std_header_tail = [
        "病房", "感染人次", "佔床日數", "人日率", "出院人數", "人數率",
    ] + config.INFECTION_SITES

    out_rows: List[List[str]] = []
    for row in rows:
        if len(row) < 3:
            continue
        title = row[0] if len(row) > 0 else ""
        date_str = row[1] if len(row) > 1 else ""
        tokens = [t for t in row[2:] if t != ""]
        if not tokens:
            continue

        # 表頭列（含 佔床日數 與 BSI）
        if "佔床日數" in tokens and "BSI" in tokens:
            out_rows.append([title, date_str] + std_header_tail)
            continue

        # 合計列
        if any("合計" in t for t in tokens):
            # 取最後 13 個數字作為 BSI..USI
            nums = []
            for t in reversed(tokens):
                _, ok, _ = parse_int_checked(t)
                if ok and "." not in t:
                    nums.append(t)
                    if len(nums) == len(config.INFECTION_SITES):
                        break
                elif len(nums) > 0:
                    break
            if len(nums) == len(config.INFECTION_SITES):
                nums.reverse()
                out_rows.append([title, date_str, "", "合計", "", "", "", ""] + nums)
            continue

        # 一般病房資料列：病房 + 5 指標 + 13 部位 = 19 個非空欄位
        if len(tokens) == 19:
            out_rows.append([title, date_str] + tokens)
        else:
            # 若欄位數不同，仍保留原始非空內容以便健檢捕捉異常
            out_rows.append([title, date_str] + tokens)

    return out_rows


def load_txt_as_sheet(raw_bytes: bytes) -> GridSheet:
    text = decode_txt_bytes(raw_bytes)
    lines = [ln.rstrip("\r") for ln in text.splitlines() if ln.strip() != ""]
    if not lines:
        return GridSheet([])

    # 自動偵測分隔符號（逗號 vs Tab）
    sample = "\n".join(lines[:5])
    delimiter = "," if (sample.count(",") >= sample.count("\t") and "," in sample) else "\t"
    rows = [_split_txt_line(ln, delimiter) for ln in lines]

    # 偵測是否為需要欄位對齊的病房報表（表頭含 佔床日數 且不含 細菌名稱）
    is_sparse_ward = False
    for r in rows[:10]:
        joined = " ".join(r)
        if "佔床日數" in r and "細菌名稱" not in r:
            # 若表頭有重複部位欄（如 BSI, BSI）或中間夾雜空白欄，執行自動對齊
            if len(r) > 22 or r.count("BSI") > 1:
                is_sparse_ward = True
            break
        if "各病房" in joined and "佔床日數" in joined:
            if len(r) > 22 or r.count("BSI") > 1:
                is_sparse_ward = True
            break

    if is_sparse_ward:
        rows = _normalize_ward_txt_rows(rows)

    return GridSheet(rows)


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
        if ("病房" in str_vals or (str_vals and "各病房" in str_vals[0])) and "佔床日數" in str_vals:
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


TRAILING_SYNONYM_RE = re.compile(r"\s*\([^)]+\)\s*$")


def normalize_species_name(raw_name: str) -> str:
    name = raw_name.strip()
    for pattern in config.NAME_CLEAN_REGEXES:
        name = re.sub(pattern, "", name).strip()
    # 去除尾端舊名／同義學名括號，例如 Citrobacter koseri (Citrobacter diversus) -> Citrobacter koseri
    name = TRAILING_SYNONYM_RE.sub("", name).strip()
    # 合併 Acinetobacter baumannii 複合群與其他 Acinetobacter 屬
    if name in config.A_BAUMANNII_SPECIES:
        return config.A_BAUMANNII_MERGED_NAME
    if name.startswith("Acinetobacter "):
        return config.ACINETOBACTER_SPP_MERGED_NAME
    return name


def map_report_group(merged_species: str, category: str, raw_name: str = "") -> str:
    if merged_species in config.EXACT_SPECIES_TO_GROUP:
        return config.EXACT_SPECIES_TO_GROUP[merged_species]
    if category == "革蘭氏陽性菌" and merged_species.startswith("Staphylococcus "):
        return "CONS"
    if category == "真菌":
        if (
            merged_species in config.OTHER_CANDIDA_EXTRA_NAMES
            or "Candida" in merged_species
            or "Candida" in raw_name
        ):
            return "other Candida"
        return "other fungi"
    return "其他細菌"


def parse_bacteria_sheet(
    ws, header_row: int, header_vals: List, file_name: str = ""
) -> Tuple[List[Dict], Optional[str], Optional[str], List[Dict]]:
    """解析單一菌種報表工作表，含 eCIM 右偏自動校準、大類分區辨識與資料品質健檢。"""
    issues: List[Dict] = []
    str_headers = [str(v).strip() if v is not None else "" for v in header_vals]
    col_name = str_headers.index("細菌名稱") + 1  # 1-indexed
    if "數量" not in str_headers:
        issues.append(make_issue("error", file_name, header_row, "表頭缺欄", "表頭", "缺少「數量」欄位，無法解析此菌種報表。"))
        return [], None, None, issues
    col_qty = str_headers.index("數量") + 1      # 1-indexed
    col_ecim_check = col_name + 1                # Unnamed: 3 (1-indexed = 4)

    site_cols = []
    missing_sites = []
    for site in config.INFECTION_SITES:
        if site in str_headers:
            site_cols.append((site, str_headers.index(site) + 1))
        else:
            site_cols.append((site, None))
            missing_sites.append(site)

    if missing_sites:
        issues.append(make_issue(
            "warning", file_name, header_row, "表頭缺欄", "表頭",
            f"缺少感染部位欄位：{', '.join(missing_sites)}（缺漏部位將以 0 計）。"
        ))

    campus, year = None, None
    records: List[Dict] = []
    current_block: List[Dict] = []
    ecim_fixed_rows: List[int] = []
    raw_grand_total: Optional[Tuple[int, int, Dict[str, int]]] = None
    max_col = ws.max_column or 0

    for r in range(header_row + 1, (ws.max_row or 0) + 1):
        row_vals = [ws.cell(r, c).value for c in range(1, max_col + 1)]
        if campus is None or year is None:
            c_found, y_found = extract_metadata_from_row(row_vals)
            campus = campus or c_found
            year = year or y_found

        raw_name = ws.cell(r, col_name).value
        col4_val = ws.cell(r, col_ecim_check).value if col_ecim_check <= max_col else None

        raw_name_str = str(raw_name).strip() if raw_name is not None else ""
        col4_str = str(col4_val).strip() if col4_val is not None else ""

        # 捕捉「合計」列供最終核對，然後略過不納入明細
        if "合計" in raw_name_str or "合計" in col4_str:
            gt_qty = to_int(ws.cell(r, col_qty).value)
            gt_sites = {
                site: (to_int(ws.cell(r, s_col).value) if s_col is not None else 0)
                for site, s_col in site_cols
            }
            raw_grand_total = (r, gt_qty, gt_sites)
            continue
        if not raw_name_str:
            continue

        # 遇見「小計 ...」列：為當前區塊賦予細菌大類，並核對小計數字是否吻合
        if "小計" in raw_name_str:
            cat = config.SUBTOTAL_TO_CATEGORY.get(raw_name_str, raw_name_str.replace("小計", "").strip())
            raw_sub_qty = to_int(ws.cell(r, col_qty).value)
            calc_sub_qty = sum(item["數量"] for item in current_block)
            if raw_sub_qty != calc_sub_qty:
                issues.append(make_issue(
                    "error", file_name, r, "小計核對不符", raw_name_str,
                    f"明細加總={calc_sub_qty}，但原始小計列={raw_sub_qty}（差額 {calc_sub_qty - raw_sub_qty:+d}），請檢查此區間是否有漏讀或欄位跑版。"
                ))
            for item in current_block:
                item["大類"] = cat
            records.extend(current_block)
            current_block = []
            continue

        # 防呆：偵測 Unnamed: 3 是否含 eCIM，若是則數量與 13 個部位向右偏移了 1 欄，須向右取 col+1（即向左校準還原）
        shift = 1 if "eCIM" in col4_str else 0
        if shift == 1:
            ecim_fixed_rows.append(r)

        raw_qty_val = ws.cell(r, col_qty + shift).value if (col_qty + shift) <= max_col else None

        # 偵測「非 eCIM」的新型欄位右偏跑版
        if shift == 0 and (raw_qty_val is None or str(raw_qty_val).strip() == ""):
            next_val = ws.cell(r, col_qty + 1).value if (col_qty + 1) <= max_col else None
            next_int, next_ok, _ = parse_int_checked(next_val)
            if next_ok and next_int > 0:
                issues.append(make_issue(
                    "error", file_name, r, "疑似新型欄位右偏", raw_name_str,
                    f"Unnamed: 3 未含 eCIM（值為「{col4_str or '空白'}」），但「數量」欄為空且右側一欄有數值 {next_int}，疑似報表格式異動導致欄位右偏！"
                ))

        qty, qty_ok, qty_neg = parse_int_checked(raw_qty_val)
        if not qty_ok:
            issues.append(make_issue(
                "error", file_name, r, "數值格式異常", raw_name_str,
                f"「數量」欄包含非數字內容：{raw_qty_val!r}。"
            ))
        elif qty_neg:
            issues.append(make_issue(
                "error", file_name, r, "負數異常", raw_name_str,
                f"「數量」欄為負數：{qty}。"
            ))

        site_counts = {}
        for site, s_col in site_cols:
            if s_col is not None and (s_col + shift) <= max_col:
                raw_sv = ws.cell(r, s_col + shift).value
                sv, sv_ok, sv_neg = parse_int_checked(raw_sv)
                if not sv_ok:
                    issues.append(make_issue(
                        "error", file_name, r, "數值格式異常", raw_name_str,
                        f"「{site}」欄包含非數字內容：{raw_sv!r}。"
                    ))
                elif sv_neg:
                    issues.append(make_issue(
                        "error", file_name, r, "負數異常", raw_name_str,
                        f"「{site}」欄為負數：{sv}。"
                    ))
                site_counts[site] = sv
            else:
                site_counts[site] = 0

        site_sum = sum(site_counts.values())
        # 避免讀到空白列
        if qty == 0 and site_sum == 0:
            continue

        # 單列加總校對：數量 vs 13 個感染部位加總
        if qty != site_sum:
            issues.append(make_issue(
                "error", file_name, r, "單列加總不符", raw_name_str,
                f"數量={qty}，但 13 個感染部位總和={site_sum}（差額 {qty - site_sum:+d}）。"
            ))

        res_type = classify_resistance(raw_name_str)
        if res_type == "一般菌株":
            m_sus = SUSPICIOUS_RESISTANCE_RE.search(raw_name_str)
            if m_sus:
                issues.append(make_issue(
                    "warning", file_name, r, "抗藥命名提醒", raw_name_str,
                    f"菌名含有疑似抗藥標記「{m_sus.group(1)}」，但未命中現行 CR/MDR/VR/MRSA 規則，目前歸類為「一般菌株」，請確認是否需更新規則。"
                ))

        merged_sp = normalize_species_name(raw_name_str)
        # 檢查是否有去除尾端同義學名括號（排除抗藥/分型標記）
        cleaned_no_res = raw_name_str
        for pattern in config.NAME_CLEAN_REGEXES:
            cleaned_no_res = re.sub(pattern, "", cleaned_no_res).strip()
        synonym_stripped = TRAILING_SYNONYM_RE.search(cleaned_no_res) is not None

        rec = {
            "原始菌名": raw_name_str,
            "合併菌種": merged_sp,
            "抗藥類別": res_type,
            "大類": "未分類",
            "數量": qty,
            "_synonym_note": (raw_name_str, merged_sp, r) if synonym_stripped else None,
        }
        rec.update(site_counts)
        current_block.append(rec)

    # 若檔案末尾沒有小計列，仍保留剩餘資料並發出提醒
    if current_block:
        sample_names = ", ".join(item["原始菌名"] for item in current_block[:3])
        if len(current_block) > 3:
            sample_names += f" 等共 {len(current_block)} 筆"
        issues.append(make_issue(
            "warning", file_name, None, "大類歸屬提醒", sample_names,
            "檔案末端缺少「小計 ...」分區列，上述菌株已暫時歸類為「未分類」，可能不會計入總覽四大類。"
        ))
        records.extend(current_block)

    synonym_merges: List[Tuple[str, str, int]] = []
    for rec in records:
        rec["報表對應群組"] = map_report_group(rec["合併菌種"], rec["大類"], rec["原始菌名"])
        note = rec.pop("_synonym_note", None)
        if note is not None:
            synonym_merges.append(note)

    if synonym_merges:
        unique_pairs = []
        seen_pairs = set()
        for orig, target, row_num in synonym_merges:
            pair = (orig, target)
            if pair not in seen_pairs:
                seen_pairs.add(pair)
                unique_pairs.append(f"列{row_num}: {orig} → {target}")
        preview = "；".join(unique_pairs[:8])
        if len(unique_pairs) > 8:
            preview += f" ...（共 {len(unique_pairs)} 種）"
        issues.append(make_issue(
            "info", file_name, "-", "同義學名合併提示", f"共 {len(unique_pairs)} 種",
            f"已自動去除括號內舊名／同義學名並合併計算：{preview}"
        ))

    if ecim_fixed_rows:
        row_preview = ", ".join(str(x) for x in ecim_fixed_rows[:12])
        if len(ecim_fixed_rows) > 12:
            row_preview += f" ...（共 {len(ecim_fixed_rows)} 列）"
        issues.append(make_issue(
            "info", file_name, row_preview, "eCIM 自動校準", "eCIM(+)/(-)",
            f"已偵測並自動向左校準 {len(ecim_fixed_rows)} 列 eCIM 右偏資料。"
        ))

    # 核對原始「合計」列
    if raw_grand_total is not None:
        gt_row, gt_qty, gt_sites = raw_grand_total
        calc_tot_qty = sum(rec["數量"] for rec in records)
        site_diffs = []
        for s in config.INFECTION_SITES:
            cs = sum(rec[s] for rec in records)
            if cs != gt_sites[s]:
                site_diffs.append(f"{s}({cs} vs {gt_sites[s]})")
        if calc_tot_qty != gt_qty or site_diffs:
            diff_detail = f"部位差異：{', '.join(site_diffs)}" if site_diffs else ""
            issues.append(make_issue(
                "error", file_name, gt_row, "合計核對不符", "合計列",
                f"明細總株數={calc_tot_qty}，原始合計列={gt_qty}（差額 {calc_tot_qty - gt_qty:+d}）。{diff_detail}"
            ))

    return records, campus, year, issues


# ---------------------------------------------------------------------------
# 病房與感染率處理模組
# ---------------------------------------------------------------------------
def parse_ward_sheet(
    ws, header_row: int, header_vals: List, file_name: str = ""
) -> Tuple[List[Dict], Optional[str], Optional[str], List[Dict]]:
    """解析病房與感染率報表工作表，並執行數值與加總健檢。"""
    issues: List[Dict] = []
    str_headers = [str(v).strip() if v is not None else "" for v in header_vals]

    def find_col(name: str) -> Optional[int]:
        return (str_headers.index(name) + 1) if name in str_headers else None

    col_ward = find_col("病房")
    col_inf = find_col("感染人次")
    col_bed = find_col("佔床日數")
    col_dis = find_col("出院人數")
    site_cols = [(s, find_col(s)) for s in config.INFECTION_SITES]

    missing_req = [n for n, c in [("感染人次", col_inf), ("出院人數", col_dis)] if c is None]
    missing_sites = [s for s, c in site_cols if c is None]
    if missing_req or missing_sites:
        issues.append(make_issue(
            "warning", file_name, header_row, "表頭缺欄", "表頭",
            f"缺少欄位：{', '.join(missing_req + missing_sites)}（缺漏欄將以 0 計）。"
        ))

    campus, year = None, None
    records: List[Dict] = []
    raw_total_sites: Optional[Tuple[int, Dict[str, int]]] = None
    max_col = ws.max_column or 0

    for r in range(header_row + 1, (ws.max_row or 0) + 1):
        row_vals = [ws.cell(r, c).value for c in range(1, max_col + 1)]
        if campus is None or year is None:
            c_found, y_found = extract_metadata_from_row(row_vals)
            campus = campus or c_found
            year = year or y_found

        ward_val = ws.cell(r, col_ward).value if col_ward else None
        ward_str = str(ward_val).strip() if ward_val is not None else ""
        col_next_str = str(ws.cell(r, col_ward + 1).value or "").strip() if (col_ward and col_ward + 1 <= max_col) else ""

        # 捕捉「合計」列供核對
        if "合計" in ward_str or "合計" in col_next_str:
            raw_total_sites = (
                r,
                {s: (to_int(ws.cell(r, s_col).value) if s_col else 0) for s, s_col in site_cols},
            )
            continue
        if not ward_str or "小計" in ward_str:
            continue

        raw_inf = ws.cell(r, col_inf).value if col_inf else None
        raw_bed = ws.cell(r, col_bed).value if col_bed else None
        raw_dis = ws.cell(r, col_dis).value if col_dis else None

        inf_cnt, inf_ok, inf_neg = parse_int_checked(raw_inf)
        bed_days, bed_ok, bed_neg = parse_int_checked(raw_bed)
        discharges, dis_ok, dis_neg = parse_int_checked(raw_dis)

        for label, raw_v, ok, neg, iv in [
            ("感染人次", raw_inf, inf_ok, inf_neg, inf_cnt),
            ("佔床日數", raw_bed, bed_ok, bed_neg, bed_days),
            ("出院人數", raw_dis, dis_ok, dis_neg, discharges),
        ]:
            if not ok:
                issues.append(make_issue("error", file_name, r, "數值格式異常", ward_str, f"「{label}」欄包含非數字內容：{raw_v!r}。"))
            elif neg:
                issues.append(make_issue("error", file_name, r, "負數異常", ward_str, f"「{label}」欄為負數：{iv}。"))

        rec = {
            "病房": ward_str,
            "感染人次": inf_cnt,
            "佔床日數": bed_days,
            "出院人數": discharges,
        }
        site_sum = 0
        for site, s_col in site_cols:
            if s_col:
                raw_sv = ws.cell(r, s_col).value
                sv, sv_ok, sv_neg = parse_int_checked(raw_sv)
                if not sv_ok:
                    issues.append(make_issue("error", file_name, r, "數值格式異常", ward_str, f"「{site}」欄包含非數字內容：{raw_sv!r}。"))
                elif sv_neg:
                    issues.append(make_issue("error", file_name, r, "負數異常", ward_str, f"「{site}」欄為負數：{sv}。"))
                rec[site] = sv
                site_sum += sv
            else:
                rec[site] = 0

        if inf_cnt != site_sum:
            issues.append(make_issue(
                "error", file_name, r, "單列加總不符", ward_str,
                f"感染人次={inf_cnt}，但 13 個感染部位總和={site_sum}（差額 {inf_cnt - site_sum:+d}）。"
            ))
        if inf_cnt > 0 and bed_days == 0:
            issues.append(make_issue(
                "warning", file_name, r, "分母為零提醒", ward_str,
                f"佔床日數為 0，但感染人次為 {inf_cnt}，人日率將顯示為 0.0。"
            ))
        if inf_cnt > 0 and discharges == 0:
            issues.append(make_issue(
                "warning", file_name, r, "分母為零提醒", ward_str,
                f"出院人數為 0，但感染人次為 {inf_cnt}，人數率將顯示為 0.0。"
            ))

        records.append(rec)

    # 核對病房報表底部「合計」列各部位人次
    if raw_total_sites is not None:
        tot_r, gt_sites = raw_total_sites
        site_diffs = []
        for s in config.INFECTION_SITES:
            cs = sum(rec[s] for rec in records)
            if cs != gt_sites[s]:
                site_diffs.append(f"{s}({cs} vs {gt_sites[s]})")
        if site_diffs:
            issues.append(make_issue(
                "error", file_name, tot_r, "合計核對不符", "合計列",
                f"病房明細加總與原始合計列不符：{', '.join(site_diffs)}。"
            ))

    return records, campus, year, issues


def validate_cross_files(file_metas: List[Dict]) -> List[Dict]:
    """
    跨檔案完整性檢查：
    file_metas 每筆含 {"name", "type", "campus", "year"}
    """
    issues: List[Dict] = []
    seen_names = set()
    dup_names = set()
    for m in file_metas:
        if m["name"] in seen_names:
            dup_names.add(m["name"])
        seen_names.add(m["name"])
    for dn in sorted(dup_names):
        issues.append(make_issue(
            "warning", dn, None, "重複上傳檔案", dn,
            "偵測到相同檔名重複上傳，數據可能會被重複加總，請確認是否為誤傳。"
        ))

    bac_files = [m for m in file_metas if m["type"] == "bacteria"]
    ward_files = [m for m in file_metas if m["type"] == "ward"]
    if bac_files and not ward_files:
        issues.append(make_issue(
            "warning", "跨檔案檢查", None, "缺少對應報表", "病房/科別報表",
            "尚未上傳病房／科別報表，「總覽」之感染率指標、「部位與千人日率」及「病房明細」將為空值。"
        ))
    if ward_files and not bac_files:
        issues.append(make_issue(
            "warning", "跨檔案檢查", None, "缺少對應報表", "菌種報表",
            "尚未上傳菌種報表，細菌大類、單一菌種、四大部位與抗藥性工作表將為空值。"
        ))

    campuses = {m["campus"] for m in file_metas if m.get("campus")}
    if len(campuses) > 1:
        detail = "、".join(f"{m['name']}({m['campus']})" for m in file_metas if m.get("campus"))
        issues.append(make_issue(
            "warning", "跨檔案檢查", None, "跨院區混用提醒", ", ".join(sorted(campuses)),
            f"上傳檔案偵測到多個不同院區：{detail}，請確認是否刻意合併統計。"
        ))

    years = {m["year"] for m in file_metas if m.get("year")}
    if len(years) > 1:
        detail = "、".join(f"{m['name']}({m['year']})" for m in file_metas if m.get("year"))
        issues.append(make_issue(
            "warning", "跨檔案檢查", None, "跨年度混用提醒", ", ".join(sorted(years)),
            f"上傳檔案偵測到多個不同年度：{detail}，請確認是否刻意跨年合併。"
        ))

    return issues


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
# 輸出工作表建構函式（首頁為原始資料 + 10 個統計工作表）
# ---------------------------------------------------------------------------
def build_raw_data_sheet(wb: openpyxl.Workbook, df_bac: pd.DataFrame, df_ward: pd.DataFrame):
    ws = wb.create_sheet("原始資料")
    r_cursor = 1

    if not df_bac.empty:
        ws.cell(r_cursor, 1, "一、原始菌種報表資料（已自動修正 eCIM 右偏）").font = SECTION_FONT
        r_cursor += 1
        bac_headers = ["原始菌名", "大類", "抗藥類別", "數量"] + config.INFECTION_SITES
        for c, h in enumerate(bac_headers, start=1):
            ws.cell(r_cursor, c, h)
        style_header_row(ws, r_cursor, len(bac_headers))
        r_cursor += 1
        for _, row in df_bac.iterrows():
            ws.cell(r_cursor, 1, row.get("原始菌名", ""))
            ws.cell(r_cursor, 2, row.get("大類", ""))
            ws.cell(r_cursor, 3, row.get("抗藥類別", ""))
            ws.cell(r_cursor, 4, int(row.get("數量", 0))).number_format = "#,##0"
            for s_idx, s in enumerate(config.INFECTION_SITES):
                ws.cell(r_cursor, 5 + s_idx, int(row.get(s, 0))).number_format = "#,##0"
            for c in range(1, len(bac_headers) + 1):
                ws.cell(r_cursor, c).font = BODY_FONT
                ws.cell(r_cursor, c).border = BORDER_ALL
            r_cursor += 1
        r_cursor += 1

    if not df_ward.empty:
        ws.cell(r_cursor, 1, "二、原始病房報表資料").font = SECTION_FONT
        r_cursor += 1
        ward_headers = ["病房", "感染人次", "佔床日數", "出院人數"] + config.INFECTION_SITES
        for c, h in enumerate(ward_headers, start=1):
            ws.cell(r_cursor, c, h)
        style_header_row(ws, r_cursor, len(ward_headers), fill=SUBHEADER_FILL)
        r_cursor += 1
        for _, row in df_ward.iterrows():
            ws.cell(r_cursor, 1, row.get("病房", ""))
            ws.cell(r_cursor, 2, int(row.get("感染人次", 0))).number_format = "#,##0"
            ws.cell(r_cursor, 3, int(row.get("佔床日數", 0))).number_format = "#,##0"
            ws.cell(r_cursor, 4, int(row.get("出院人數", 0))).number_format = "#,##0"
            for s_idx, s in enumerate(config.INFECTION_SITES):
                ws.cell(r_cursor, 5 + s_idx, int(row.get(s, 0))).number_format = "#,##0"
            for c in range(1, len(ward_headers) + 1):
                ws.cell(r_cursor, c).font = BODY_FONT
                ws.cell(r_cursor, c).border = BORDER_ALL
            r_cursor += 1

    auto_fit_columns(ws, min_width=8)
    ws.column_dimensions["A"].width = 42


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

    def compute_row(spec: Dict) -> Dict[str, int]:
        if df_merged.empty:
            return {"Total": 0, "BSI": 0, "UTI": 0, "SSI": 0, "CVS": 0, "SKN": 0, "Others": 0}
        mtype = spec["match_type"]
        targets = spec["targets"]
        if mtype == "group":
            sub = df_merged[df_merged["報表對應群組"].isin(targets)]
        elif mtype == "species":
            sub = df_merged[df_merged["合併菌種"].isin(targets)]
        elif mtype == "contains":
            sub = df_merged[df_merged["合併菌種"].apply(lambda x: any(t in str(x) for t in targets))]
        elif mtype == "all":
            sub = df_merged
        else:
            sub = df_merged.iloc[0:0]

        total = int(sub["數量"].sum())
        bsi = int(sub["BSI"].sum())
        uti = int(sub["UTI"].sum())
        ssi = int(sub["SSI"].sum())
        cvs = int(sub["CVS"].sum())
        skn = int(sub["SKN"].sum())
        others = total - (bsi + uti + ssi + cvs + skn)
        return {
            "Total": total, "BSI": bsi, "UTI": uti, "SSI": ssi,
            "CVS": cvs, "SKN": skn, "Others": others,
        }

    for r_idx, spec in enumerate(config.SINGLE_SPECIES_SUMMARY_ROWS, start=5):
        agg = compute_row(spec)
        is_total_row = spec["match_type"] == "all"
        row_font = BOLD_FONT if is_total_row else BODY_FONT

        ws.cell(r_idx, 1, spec["label"]).font = row_font
        ws.cell(r_idx, 2, year_int).font = row_font
        ws.cell(r_idx, 2).alignment = Alignment(horizontal="center")

        vals = [agg["Total"], agg["BSI"], agg["UTI"], agg["SSI"], agg["CVS"], agg["SKN"], agg["Others"]]
        for offset, v in enumerate(vals):
            c = ws.cell(r_idx, 3 + offset, v)
            c.font = row_font
            c.number_format = "#,##0"

        # Total_校對
        c_chk = ws.cell(r_idx, 10, f"=SUM(D{r_idx}:I{r_idx})")
        c_chk.font = row_font
        c_chk.number_format = "#,##0"

        # 百分比公式 (BSI_% .. Others_%)
        for col_offset, col_letter in enumerate(["D", "E", "F", "G", "H", "I"]):
            c_pct = ws.cell(r_idx, 11 + col_offset, f"=IF(C{r_idx}>0, {col_letter}{r_idx}/C{r_idx}*100, 0)")
            c_pct.font = row_font
            c_pct.number_format = "0.0"

        for c in range(1, len(headers) + 1):
            ws.cell(r_idx, c).border = BORDER_ALL
            if is_total_row:
                ws.cell(r_idx, c).fill = TOTAL_FILL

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

    input_files = sorted(
        f for f in raw_dir.iterdir()
        if f.is_file() and f.suffix.lower() in (".xlsx", ".txt") and not f.name.startswith("~$")
    )

    if not input_files:
        print(f"[提示] 在 {raw_dir} 中找不到任何 .xlsx 或 .txt 來源檔案，請先放入原始報表後再執行。")
        sys.exit(0)

    print(f"[開始] 掃描資料夾: {raw_dir}（共 {len(input_files)} 個來源檔案）")

    all_bac_records: List[Dict] = []
    all_ward_records: List[Dict] = []
    all_issues: List[Dict] = []
    file_metas: List[Dict] = []
    detected_campus = None
    detected_year = None
    success_count = 0
    fail_count = 0

    for fpath in input_files:
        try:
            if fpath.suffix.lower() == ".txt":
                ws_in = load_txt_as_sheet(fpath.read_bytes())
            else:
                wb_in = openpyxl.load_workbook(fpath, data_only=True)
                ws_in = wb_in.active
            ftype, h_row, h_vals = detect_file_type(ws_in)

            if ftype == "bacteria":
                recs, c_name, y_name, f_issues = parse_bacteria_sheet(ws_in, h_row, h_vals, file_name=fpath.name)
                all_bac_records.extend(recs)
                all_issues.extend(f_issues)
                file_metas.append({"name": fpath.name, "type": "bacteria", "campus": c_name, "year": y_name})
                detected_campus = detected_campus or c_name
                detected_year = detected_year or y_name
                print(f"  [成功] {fpath.name} -> 菌種與抗藥性模組（讀取 {len(recs)} 筆有效菌株紀錄）")
                success_count += 1
            elif ftype == "ward":
                recs, c_name, y_name, f_issues = parse_ward_sheet(ws_in, h_row, h_vals, file_name=fpath.name)
                all_ward_records.extend(recs)
                all_issues.extend(f_issues)
                file_metas.append({"name": fpath.name, "type": "ward", "campus": c_name, "year": y_name})
                detected_campus = detected_campus or c_name
                detected_year = detected_year or y_name
                print(f"  [成功] {fpath.name} -> 病房與感染率模組（讀取 {len(recs)} 筆病房紀錄）")
                success_count += 1
            else:
                all_issues.append(make_issue(
                    "error", fpath.name, None, "無法辨識檔案", fpath.name,
                    "工作表前 10 列找不到「細菌名稱」或「病房 + 佔床日數」表頭關鍵字。"
                ))
                print(f"  [略過] {fpath.name} -> 無法辨識表頭關鍵字（非菌種或病房報表）")
                fail_count += 1
        except Exception as exc:
            all_issues.append(make_issue(
                "error", fpath.name, None, "檔案讀取錯誤", fpath.name, str(exc)
            ))
            print(f"  [失敗] {fpath.name} -> 處理發生錯誤: {exc}")
            fail_count += 1

    all_issues.extend(validate_cross_files(file_metas))

    # 印出資料健檢摘要
    err_list = [i for i in all_issues if i["等級"] == "error"]
    warn_list = [i for i in all_issues if i["等級"] == "warning"]
    info_list = [i for i in all_issues if i["等級"] == "info"]
    if not err_list and not warn_list:
        print(f"[健檢] 通過（0 項異常、0 項提醒、{len(info_list)} 項自動校準資訊）")
    else:
        print(f"[健檢] 偵測到 {len(err_list)} 項異常、{len(warn_list)} 項提醒、{len(info_list)} 項自動校準資訊：")
        for it in (err_list + warn_list):
            tag = "異常" if it["等級"] == "error" else "提醒"
            print(f"  [{tag}] {it['檔案']} (列 {it['列號']}) [{it['檢查項目']}] {it['對象']}：{it['說明']}")
    for it in info_list:
        print(f"  [資訊] {it['檔案']} (列 {it['列號']}) [{it['檢查項目']}] {it['說明']}")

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

    # 產生工作表（第一頁為原始資料 + 10 個彙總/明細工作表）
    wb_out = openpyxl.Workbook()
    wb_out.remove(wb_out.active)

    build_raw_data_sheet(wb_out, df_bac, df_ward)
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
