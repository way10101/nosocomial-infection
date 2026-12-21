# -*- coding: utf-8 -*-
"""
院內感染統計自動彙總系統 - Streamlit 網頁版 (app.py)
直接共用 config.py 與 run_report.py 的核心清理、合併與 Excel 匯出邏輯，
可一鍵部署至 Streamlit Community Cloud (share.streamlit.io)。
所有上傳檔案僅於記憶體中即時處理，不寫入伺服器硬碟。
"""

import importlib
import io
import openpyxl
import pandas as pd
import streamlit as st

import config
import run_report as rr

importlib.reload(config)
importlib.reload(rr)


st.set_page_config(
    page_title="院內感染統計自動彙總系統",
    page_icon="🏥",
    layout="wide",
)

st.title("🏥 院內感染統計自動彙總系統")
st.caption(
    "支援多院區（如全院、各分院／兒童院區等）原始 Excel 月報表批次清理、合併與 10 工作表彙總匯出｜"
    "🔒 上傳資料僅於記憶體中即時運算，不留存於伺服器"
)

# ---------------------------------------------------------------------------
# 側邊欄：上傳檔案與參數設定
# ---------------------------------------------------------------------------
with st.sidebar:
    st.header("1. 上傳原始報表 (.xlsx / .txt)")
    uploaded_files = st.file_uploader(
        "選擇或拖曳一個或多個 .xlsx 或 .txt 檔案",
        type=["xlsx", "txt"],
        accept_multiple_files=True,
        help="系統會依表頭自動分流：含「細菌名稱」走菌種模組；含「病房」與「佔床日數」走病房模組。",
    )

    st.header("2. 報表參數（選填）")
    campus_override = st.text_input(
        "院區名稱（留空則自動從表頭擷取）",
        value="",
        placeholder="例如：全院、A院區、兒童院區",
    )
    year_override = st.number_input(
        "統計年度（0 代表自動從表頭擷取）",
        min_value=0,
        max_value=2099,
        value=0,
        step=1,
    )

if not uploaded_files:
    st.info("👈 請從左側上傳原始 `.xlsx` 或 `.txt` 報表（菌種分佈月報表、科別／病房月報表），系統將自動完成清理與彙總。")
    st.stop()

# ---------------------------------------------------------------------------
# 解析上傳檔案（全記憶體處理）
# ---------------------------------------------------------------------------
all_bac_records = []
all_ward_records = []
all_issues = []
file_metas = []
detected_campus = None
detected_year = None
file_statuses = []

for uf in uploaded_files:
    try:
        if uf.name.lower().endswith(".txt"):
            ws_in = rr.load_txt_as_sheet(uf.getvalue())
        else:
            wb_in = openpyxl.load_workbook(io.BytesIO(uf.getvalue()), data_only=True)
            ws_in = wb_in.active
        ftype, h_row, h_vals = rr.detect_file_type(ws_in)

        if ftype == "bacteria":
            recs, c_name, y_name, f_issues = rr.parse_bacteria_sheet(ws_in, h_row, h_vals, file_name=uf.name)
            all_bac_records.extend(recs)
            all_issues.extend(f_issues)
            file_metas.append({"name": uf.name, "type": "bacteria", "campus": c_name, "year": y_name})
            detected_campus = detected_campus or c_name
            detected_year = detected_year or y_name
            file_statuses.append({"檔名": uf.name, "辨識類型": "菌種與抗藥性報表", "有效筆數": len(recs), "狀態": "✅ 成功"})
        elif ftype == "ward":
            recs, c_name, y_name, f_issues = rr.parse_ward_sheet(ws_in, h_row, h_vals, file_name=uf.name)
            all_ward_records.extend(recs)
            all_issues.extend(f_issues)
            file_metas.append({"name": uf.name, "type": "ward", "campus": c_name, "year": y_name})
            detected_campus = detected_campus or c_name
            detected_year = detected_year or y_name
            file_statuses.append({"檔名": uf.name, "辨識類型": "病房與感染率報表", "有效筆數": len(recs), "狀態": "✅ 成功"})
        else:
            all_issues.append(rr.make_issue(
                "error", uf.name, None, "無法辨識檔案", uf.name,
                "工作表前 10 列找不到「細菌名稱」或「病房 + 佔床日數」表頭關鍵字。"
            ))
            file_statuses.append({"檔名": uf.name, "辨識類型": "無法辨識表頭", "有效筆數": 0, "狀態": "⚠️ 略過"})
    except Exception as exc:
        all_issues.append(rr.make_issue("error", uf.name, None, "檔案讀取錯誤", uf.name, str(exc)))
        file_statuses.append({"檔名": uf.name, "辨識類型": f"錯誤: {exc}", "有效筆數": 0, "狀態": "❌ 失敗"})

all_issues.extend(rr.validate_cross_files(file_metas))

with st.expander("📄 檔案解析摘要", expanded=False):
    st.dataframe(pd.DataFrame(file_statuses), use_container_width=True, hide_index=True)

# ---------------------------------------------------------------------------
# 資料品質健檢與除錯面板
# ---------------------------------------------------------------------------
err_issues = [i for i in all_issues if i["等級"] == "error"]
warn_issues = [i for i in all_issues if i["等級"] == "warning"]
info_issues = [i for i in all_issues if i["等級"] == "info"]

if err_issues:
    st.error(f"🔍 資料健檢發現 **{len(err_issues)} 項異常**、{len(warn_issues)} 項提醒（另有 {len(info_issues)} 項自動校準資訊），請展開下方明細檢查原始檔。")
elif warn_issues:
    st.warning(f"🔍 資料健檢通過無重大錯誤，但有 **{len(warn_issues)} 項提醒**（另有 {len(info_issues)} 項自動校準資訊），建議展開確認。")
else:
    st.success(f"🔍 資料健檢完全通過！0 項異常、0 項提醒（自動校準資訊：{len(info_issues)} 項）。")

if all_issues:
    level_badge = {"error": "🔴 異常", "warning": "🟡 提醒", "info": "ℹ️ 自動校準"}
    df_diag = pd.DataFrame([
        {
            "等級": level_badge.get(i["等級"], i["等級"]),
            "檔案": i["檔案"],
            "列號": i["列號"],
            "檢查項目": i["檢查項目"],
            "對象": i["對象"],
            "說明": i["說明"],
        }
        for i in (err_issues + warn_issues + info_issues)
    ])
    with st.expander("🔍 查看資料健檢與除錯明細", expanded=bool(err_issues or warn_issues)):
        st.dataframe(df_diag, use_container_width=True, hide_index=True)

if not all_bac_records and not all_ward_records:
    st.error("找不到任何有效的菌種或病房報表資料，請確認上傳的 Excel 格式。")
    st.stop()

year_int = int(year_override) if year_override > 0 else (int(detected_year) if detected_year else 2025)
campus_str = campus_override.strip() or detected_campus or ""

# 彙整菌種與病房資料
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

if all_ward_records:
    df_ward_raw = pd.DataFrame(all_ward_records)
    df_ward = (
        df_ward_raw.groupby("病房", as_index=False)[["感染人次", "佔床日數", "出院人數"] + config.INFECTION_SITES]
        .sum()
    )
else:
    df_ward = pd.DataFrame(columns=["病房", "感染人次", "佔床日數", "出院人數"] + config.INFECTION_SITES)

# ---------------------------------------------------------------------------
# 產生工作表（第一頁為原始資料 + 10 個彙總/明細工作表）
# ---------------------------------------------------------------------------
wb_out = openpyxl.Workbook()
wb_out.remove(wb_out.active)

rr.build_raw_data_sheet(wb_out, df_bac, df_ward)
rr.build_overview_sheet(wb_out, str(year_int), campus_str, df_bac, df_ward)
rr.build_single_species_summary_sheet(wb_out, year_int, df_merged)
rr.build_site_species_sheets(wb_out, year_int, df_merged)
rr.build_cr_mdr_vr_sheet(wb_out, year_int, df_bac, df_merged)
rr.build_site_rate_sheet(wb_out, year_int, df_ward)
rr.build_merged_species_detail_sheet(wb_out, df_merged)
rr.build_ward_detail_sheet(wb_out, df_ward)

excel_buf = io.BytesIO()
wb_out.save(excel_buf)
excel_buf.seek(0)

out_filename = f"{year_int}{campus_str}_統計彙總.xlsx" if campus_str else f"{year_int}_統計彙總.xlsx"

# ---------------------------------------------------------------------------
# 頂部 KPI 與下載按鈕
# ---------------------------------------------------------------------------
tot_bac = int(df_bac["數量"].sum()) if not df_bac.empty else 0
res_counts = df_bac.groupby("抗藥類別")["數量"].sum().to_dict() if not df_bac.empty else {}
cr_mdr_cnt = int(res_counts.get("CR", 0) + res_counts.get("MDR", 0))
vr_cnt = int(res_counts.get("VR", 0))
mrsa_cnt = int(res_counts.get("MRSA", 0))
tot_inf = int(df_ward["感染人次"].sum()) if not df_ward.empty else 0
tot_bed = int(df_ward["佔床日數"].sum()) if not df_ward.empty else 0
pd_rate = (tot_inf / tot_bed * 1000) if tot_bed > 0 else 0.0

c1, c2, c3, c4, c5 = st.columns([1, 1, 1, 1, 1.2])
c1.metric("總菌株數", f"{tot_bac:,}")
c2.metric("CR (含MDR)", f"{cr_mdr_cnt:,}", f"{(cr_mdr_cnt / tot_bac * 100) if tot_bac else 0:.1f}%")
c3.metric("VRE / MRSA", f"{vr_cnt:,} / {mrsa_cnt:,}")
c4.metric("總感染人次", f"{tot_inf:,}", f"千人日率 {pd_rate:.2f} ‰")
with c5:
    st.write("")
    st.download_button(
        label="⬇️ 下載統計彙總 (.xlsx)",
        data=excel_buf,
        file_name=out_filename,
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
        use_container_width=True,
    )

# ---------------------------------------------------------------------------
# 工作表即時預覽（第一頁：原始資料）
# ---------------------------------------------------------------------------
sheet_names = wb_out.sheetnames
tabs = st.tabs(sheet_names)

with tabs[0]:  # 原始資料
    if not df_bac.empty:
        st.subheader("一、原始菌種報表資料（已自動修正 eCIM 右偏）")
        st.dataframe(df_bac[["原始菌名", "大類", "抗藥類別", "數量"] + config.INFECTION_SITES], use_container_width=True, hide_index=True)
    if not df_ward.empty:
        st.subheader("二、原始病房報表資料")
        st.dataframe(df_ward[["病房", "感染人次", "佔床日數", "出院人數"] + config.INFECTION_SITES], use_container_width=True, hide_index=True)

with tabs[1]:  # 總覽
    col_l, col_r = st.columns(2)
    with col_l:
        st.subheader("一、全院細菌大類分佈")
        cat_counts = df_bac.groupby("大類")["數量"].sum().to_dict() if not df_bac.empty else {}
        cat_rows = []
        for cat in config.CATEGORY_DISPLAY_ORDER:
            cnt = int(cat_counts.get(cat, 0))
            cat_rows.append({"細菌大類": cat, "菌株數": cnt, "佔比 (%)": f"{(cnt / tot_bac * 100) if tot_bac else 0:.1f}%"})
        st.dataframe(pd.DataFrame(cat_rows), use_container_width=True, hide_index=True)

        st.subheader("二、全院抗藥性菌株總覽")
        res_rows = [
            {"抗藥類別": k, "菌株數": v, "佔比 (%)": f"{(v / tot_bac * 100) if tot_bac else 0:.1f}%"}
            for k, v in [
                ("CR (含MDR)", cr_mdr_cnt),
                ("VR", vr_cnt),
                ("MRSA", mrsa_cnt),
                ("一般菌株", int(res_counts.get("一般菌株", 0))),
            ]
        ]
        st.dataframe(pd.DataFrame(res_rows), use_container_width=True, hide_index=True)
    with col_r:
        st.subheader(f"{year_int} 細菌大類菌株數分佈")
        chart_df = pd.DataFrame(
            {"菌株數": [int(cat_counts.get(c, 0)) for c in config.CATEGORY_DISPLAY_ORDER]},
            index=config.CATEGORY_DISPLAY_ORDER,
        )
        st.bar_chart(chart_df)

with tabs[2]:  # 單一菌種23頁_合併總數
    ws2 = wb_out["單一菌種23頁_合併總數"]
    headers2 = [ws2.cell(4, c).value for c in range(1, 10)]
    rows2 = [[ws2.cell(r, c).value for c in range(1, 10)] for r in range(5, ws2.max_row + 1)]
    st.dataframe(pd.DataFrame(rows2, columns=headers2), use_container_width=True, hide_index=True)

for idx, sname in enumerate([f"BSI_{year_int}", f"UTI_{year_int}", f"SSI_{year_int}", f"LRI_{year_int}"], start=3):
    with tabs[idx]:
        ws_s = wb_out[sname]
        rows_s = [{"年度 / 菌種": ws_s.cell(r, 1).value, str(year_int): ws_s.cell(r, 2).value} for r in range(5, ws_s.max_row + 1)]
        st.dataframe(pd.DataFrame(rows_s), use_container_width=True, hide_index=True)

with tabs[7]:  # CR_MDR_VR明細
    ws7 = wb_out["CR_MDR_VR明細"]
    hdr7 = [ws7.cell(3, c).value for c in range(1, ws7.max_column + 1)]
    rows7 = []
    for r in range(4, ws7.max_row + 1):
        v1 = ws7.cell(r, 1).value
        if v1 == "CR(含MDR) 相關菌種合計":
            break
        row_d = [ws7.cell(r, c).value for c in range(1, ws7.max_column + 1)]
        row_d[5] = f"{float(row_d[5] or 0) * 100:.1f}%"
        rows7.append(row_d)
    st.dataframe(pd.DataFrame(rows7, columns=hdr7), use_container_width=True, hide_index=True)

with tabs[8]:  # 部位與千人日率
    site_sums = {s: int(df_ward[s].sum()) if not df_ward.empty else 0 for s in config.INFECTION_SITES}
    df_site_rate = pd.DataFrame([
        {"項目": "各部位感染人次", **site_sums, "total": tot_inf, "總佔床數": tot_bed},
        {"項目": "各部位感染百分比 (%)", **{s: round(site_sums[s] / tot_inf * 100, 2) if tot_inf else 0.0 for s in config.INFECTION_SITES}, "total": 100.0 if tot_inf else 0.0, "總佔床數": None},
        {"項目": "各部位感染千人日率 (‰)", **{s: round(site_sums[s] / tot_bed * 1000, 2) if tot_bed else 0.0 for s in config.INFECTION_SITES}, "total": round(pd_rate, 2), "總佔床數": None},
    ])
    st.dataframe(df_site_rate, use_container_width=True, hide_index=True)

with tabs[9]:  # 菌種合併明細
    st.dataframe(df_merged.sort_values(["大類", "合併菌種"]), use_container_width=True, hide_index=True)

with tabs[10]:  # 病房明細
    if not df_ward.empty:
        df_w_disp = df_ward.copy()
        df_w_disp.insert(1, "是否ICU(暫估)", df_w_disp["病房"].apply(
            lambda w: "ICU/RCC" if any(k in str(w).upper() for k in config.ICU_WARD_KEYWORDS) else "non-ICU"
        ))
        df_w_disp.insert(4, "人日率", df_w_disp.apply(lambda r: round(r["感染人次"] / r["佔床日數"] * 1000, 1) if r["佔床日數"] > 0 else 0.0, axis=1))
        df_w_disp.insert(6, "人數率", df_w_disp.apply(lambda r: round(r["感染人次"] / r["出院人數"] * 100, 1) if r["出院人數"] > 0 else 0.0, axis=1))
        st.dataframe(df_w_disp.sort_values("病房"), use_container_width=True, hide_index=True)
    else:
        st.info("尚未上傳病房報表")
