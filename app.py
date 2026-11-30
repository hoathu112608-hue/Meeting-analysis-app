import io
import zipfile
import xml.etree.ElementTree as ET
import numpy as np
import pandas as pd
import plotly.express as px
import streamlit as st

st.set_page_config(page_title="Meeting Analysis App (LT)", layout="wide")
st.title("📊 Meeting Analysis App")
st.caption("Báo cáo tần suất Meeting & Meal của từng Sales theo 9 giai đoạn dự án (khối Plan màu vàng) và Non-Relevant")

STAGES_9 = [
    "Chance",
    "Get Design info",
    "Design In",
    "1st quotation",
    "Approval Sample",
    "Final Quotation",
    "Reliability Approval",
    "Design Win",
    "PO",
]
ALL_STAGES = STAGES_9 + ["Non-Relevant"]


def read_excel_positional(uploaded_file, sheet_index: int = 1) -> pd.DataFrame:
    """Đọc .xlsx theo vị trí cột để tránh lỗi trùng tên cột (Plan vs DO) và lỗi kiểu dữ liệu."""
    raw_bytes = uploaded_file.getvalue()
    ns = {"main": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
    with zipfile.ZipFile(io.BytesIO(raw_bytes), "r") as z:
        shared_strings = []
        if "xl/sharedStrings.xml" in z.namelist():
            root = ET.fromstring(z.read("xl/sharedStrings.xml"))
            for si in root.findall("main:si", ns):
                txt = "".join(
                    t.text or ""
                    for t in si.iter("{http://schemas.openxmlformats.org/spreadsheetml/2006/main}t")
                )
                shared_strings.append(txt)

        wb_root = ET.fromstring(z.read("xl/workbook.xml"))
        rels_root = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
        rel_map = {
            rel.attrib["Id"]: rel.attrib["Target"]
            for rel in rels_root
            if "Id" in rel.attrib and "Target" in rel.attrib
        }
        sheets = wb_root.findall(".//main:sheet", ns)
        idx = max(0, min(sheet_index - 1, len(sheets) - 1))
        r_id = sheets[idx].attrib.get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id")
        target = rel_map.get(r_id, "xl/worksheets/sheet1.xml")
        if not target.startswith("xl/"):
            target = "xl/" + target.lstrip("/")

        s_root = ET.fromstring(z.read(target))
        rows = []
        for row_el in s_root.findall(".//main:sheetData/main:row", ns):
            vals = []
            for c_el in row_el.findall("main:c", ns):
                t_attr = c_el.attrib.get("t", "")
                v_el = c_el.find("main:v", ns)
                is_el = c_el.find("main:is", ns)
                val = None
                if t_attr == "s" and v_el is not None and v_el.text is not None:
                    s_idx = int(v_el.text)
                    if 0 <= s_idx < len(shared_strings):
                        val = shared_strings[s_idx]
                elif t_attr == "inlineStr" and is_el is not None:
                    val = "".join(
                        t.text or ""
                        for t in is_el.iter("{http://schemas.openxmlformats.org/spreadsheetml/2006/main}t")
                    )
                elif v_el is not None and v_el.text is not None:
                    val = v_el.text
                vals.append(val)
            rows.append(vals)

    if not rows:
        return pd.DataFrame()

    raw_headers = [
        str(h).strip() if h is not None and str(h).strip() != "" else f"col_{i}"
        for i, h in enumerate(rows[0])
    ]
    seen = {}
    headers = []
    for h in raw_headers:
        if h in seen:
            seen[h] += 1
            headers.append(f"{h}_{seen[h]}")
        else:
            seen[h] = 1
            headers.append(h)

    max_len = max([len(headers)] + [len(r) for r in rows[1:]])
    if len(headers) < max_len:
        headers += [f"col_{i}" for i in range(len(headers), max_len)]

    records = [r + [None] * (len(headers) - len(r)) for r in rows[1:]]
    return pd.DataFrame(records, columns=headers)


def parse_date_series(series: pd.Series) -> pd.Series:
    num = pd.to_numeric(series, errors="coerce")
    # Loại trừ số lớn bất thường không phải serial ngày Excel (1900-2150 ~ 1..90000)
    valid_serial = num.where((num >= 1) & (num <= 100000))
    dt_serial = pd.to_datetime(valid_serial, unit="D", origin="1899-12-30", errors="coerce")
    dt_text = pd.to_datetime(series.astype(str).str.strip(), errors="coerce")
    return dt_serial.fillna(dt_text).dt.normalize()


def norm_text(val) -> str:
    if val is None or (isinstance(val, float) and np.isnan(val)):
        return ""
    return " ".join(str(val).strip().upper().split())


def get_plan_stage_columns(df_didw: pd.DataFrame) -> list[str]:
    """Lấy đúng 9 cột stage thuộc khối Plan (màu vàng), tránh khối DO phía sau."""
    cols = []
    for st in STAGES_9:
        if st in df_didw.columns:
            cols.append(st)
        elif f"{st}_1" in df_didw.columns:
            cols.append(f"{st}_1")
    return cols


def build_project_intervals(df_didw: pd.DataFrame, plan_cols: list[str]):
    """Xây dựng khoảng ngày [Start Date, End Date] của từng stage theo dự án."""
    didw = df_didw.copy()
    didw["_cust_key"] = didw["Customer Name"].apply(norm_text) if "Customer Name" in didw.columns else ""
    didw["_pjt_key"] = didw["Project Name"].apply(norm_text) if "Project Name" in didw.columns else ""

    stage_dt_cols = []
    for st, col_name in zip(STAGES_9, plan_cols):
        dt_col = f"_dt_{st}"
        didw[dt_col] = parse_date_series(didw[col_name])
        stage_dt_cols.append((st, dt_col))

    by_pjt = {}
    by_cust = {}

    for _, row in didw.iterrows():
        p_key = row["_pjt_key"]
        c_key = row["_cust_key"]
        pts = [(st, row[dt_col]) for st, dt_col in stage_dt_cols if pd.notna(row[dt_col])]
        if not pts:
            continue

        # Sắp xếp theo ngày tăng dần để tạo khoảng [start, end]
        pts_sorted = sorted(pts, key=lambda x: x[1])
        intervals = []
        for idx, (st_name, start_d) in enumerate(pts_sorted):
            if idx + 1 < len(pts_sorted):
                end_d = pts_sorted[idx + 1][1]
            else:
                end_d = start_d
            intervals.append((st_name, start_d, end_d))

        entry = (c_key, p_key, intervals)
        if p_key:
            by_pjt.setdefault(p_key, []).append(entry)
        if c_key:
            by_cust.setdefault(c_key, []).append(entry)

    return by_pjt, by_cust


def match_activity_stage(row, by_pjt: dict, by_cust: dict) -> tuple[str, str]:
    act_d = row["_act_date"]
    if pd.isna(act_d):
        return "Non-Relevant", row.get("Project Name") or "Non-Relevant"

    c_key = row["_cust_key"]
    p_key = row["_pjt_key"]
    candidates = []

    if p_key and p_key in by_pjt:
        # Nếu có cả Customer thì ưu tiên khớp cả Project + Customer trước
        exact_both = [e for e in by_pjt[p_key] if not c_key or e[0] == c_key]
        candidates = exact_both if exact_both else by_pjt[p_key]
    elif c_key and c_key in by_cust:
        candidates = by_cust[c_key]

    for _, _, intervals in candidates:
        for st_name, start_d, end_d in intervals:
            if start_d <= act_d <= end_d:
                return st_name, row.get("Project Name") or "Unassigned"

    return "Non-Relevant", row.get("Project Name") or "Non-Relevant"


# --- SIDEBAR: INPUT RAW DATA ---
st.sidebar.header("📂 Upload Raw Data")
act_file = st.sidebar.file_uploader("Upload Activity Detail (.xlsx)", type=["xlsx"])
didw_file = st.sidebar.file_uploader("Upload DIDW (.xlsx)", type=["xlsx"])

if act_file and didw_file:
    df_act_raw = read_excel_positional(act_file, sheet_index=1)
    df_didw_raw = read_excel_positional(didw_file, sheet_index=1)

    plan_cols = get_plan_stage_columns(df_didw_raw)
    if len(plan_cols) < 9:
        st.error(f"Không tìm thấy đủ 9 cột stage ở khối Plan trong file DIDW. Tìm thấy: {plan_cols}")
        st.stop()

    # Lọc loại hình hoạt động: Meeting + Meeting(On-line) -> Meeting; Meal -> Meal
    type_clean = df_act_raw["Type"].astype(str).str.lower().str.replace(" ", "", regex=False).str.replace("-", "", regex=False)
    df_act = df_act_raw[type_clean.isin(["meeting", "meeting(online)", "meal"])].copy()
    df_act["Activity_Category"] = np.where(
        type_clean.loc[df_act.index] == "meal", "Meal", "Meeting"
    )

    df_act["_act_date"] = parse_date_series(df_act["Date"])
    df_act["_cust_key"] = df_act["Customer."].apply(norm_text) if "Customer." in df_act.columns else ""
    df_act["_pjt_key"] = df_act["Project Name"].apply(norm_text) if "Project Name" in df_act.columns else ""

    # Bổ sung Group / Region từ DIDW nếu file Activity chưa có Group
    if "Group" not in df_act.columns and "Group" in df_didw_raw.columns:
        didw_meta = df_didw_raw[["Project Name", "Group"]].drop_duplicates(subset=["Project Name"])
        df_act = df_act.merge(didw_meta, on="Project Name", how="left")
    if "Group" not in df_act.columns:
        df_act["Group"] = "All"
    df_act["Group"] = df_act["Group"].fillna("Unassigned").astype(str)

    # Map Stage theo khoảng ngày của khối Plan (cột màu vàng)
    by_pjt, by_cust = build_project_intervals(df_didw_raw, plan_cols)
    matched = df_act.apply(lambda r: match_activity_stage(r, by_pjt, by_cust), axis=1)
    df_act["Project Stage"] = [m[0] for m in matched]
    df_act["Display Project Name"] = df_act["Project Name"].fillna("Non-Relevant").astype(str)

    # Tạo cột Quarter / Period (VD: 2025-Q1, Q1...)
    df_act["Year_Quarter"] = df_act["_act_date"].dt.to_period("Q").astype(str)
    df_act["Quarter"] = df_act["_act_date"].dt.quarter.map({1: "Q1", 2: "Q2", 3: "Q3", 4: "Q4"}).fillna("Unknown")

    # --- SIDEBAR: FILTERS ---
    st.sidebar.header("🔍 Filters")

    def select_filter(label: str, col: str, df_in: pd.DataFrame) -> pd.DataFrame:
        vals = sorted([v for v in df_in[col].dropna().unique().tolist() if str(v).strip() != ""])
        chosen = st.sidebar.multiselect(label, options=vals, default=vals)
        if not chosen:
            return df_in.iloc[0:0]
        return df_in[df_in[col].isin(chosen)]

    df_f = df_act.copy()
    if "Sales Member" in df_f.columns:
        df_f = select_filter("Sales Member", "Sales Member", df_f)
    df_f = select_filter("Group", "Group", df_f)
    if "Region" in df_f.columns:
        df_f = select_filter("Region", "Region", df_f)
    df_f = select_filter("Project Name", "Display Project Name", df_f)
    df_f = select_filter("Period (Quarter)", "Quarter", df_f)

    valid_dates = df_f["_act_date"].dropna()
    if not valid_dates.empty:
        min_d, max_d = valid_dates.min().date(), valid_dates.max().date()
        date_range = st.sidebar.date_input("Date Range", value=(min_d, max_d), min_value=min_d, max_value=max_d)
        if isinstance(date_range, (list, tuple)) and len(date_range) == 2:
            d_from, d_to = pd.to_datetime(date_range[0]), pd.to_datetime(date_range[1])
            df_f = df_f[(df_f["_act_date"] >= d_from) & (df_f["_act_date"] <= d_to)]

    # --- KPI SUMMARY ---
    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Total Meetings", int((df_f["Activity_Category"] == "Meeting").sum()))
    c2.metric("Total Meals", int((df_f["Activity_Category"] == "Meal").sum()))
    c3.metric("Matched 9 Stages", int((df_f["Project Stage"] != "Non-Relevant").sum()))
    c4.metric("Non-Relevant", int((df_f["Project Stage"] == "Non-Relevant").sum()))

    # --- CHART: 9 STAGES + NON-RELEVANT ---
    st.subheader("📈 Meeting & Meal Frequency by Project Stage")
    grp = (
        df_f.groupby(["Project Stage", "Activity_Category"])
        .size()
        .reset_index(name="Count")
    )
    full_idx = pd.MultiIndex.from_product([ALL_STAGES, ["Meeting", "Meal"]], names=["Project Stage", "Activity_Category"])
    chart_df = grp.set_index(["Project Stage", "Activity_Category"]).reindex(full_idx, fill_value=0).reset_index()

    fig = px.bar(
        chart_df,
        x="Project Stage",
        y="Count",
        color="Activity_Category",
        barmode="group",
        text="Count",
        category_orders={"Project Stage": ALL_STAGES},
        color_discrete_map={"Meeting": "#4C78A8", "Meal": "#E45756"},
    )
    fig.update_traces(textposition="outside")
    fig.update_layout(xaxis_title="Project Stage", yaxis_title="Count", height=480)
    st.plotly_chart(fig, use_container_width=True)

    # --- BẢNG TỔNG HỢP THEO SALES & STAGE ---
    st.subheader("📋 Tần suất theo Sales Member & Project Stage")
    pivot_sales = pd.pivot_table(
        df_f[df_f["Activity_Category"] == "Meeting"],
        values="Type",
        index="Sales Member",
        columns="Project Stage",
        aggfunc="count",
        fill_value=0,
    ).reindex(columns=ALL_STAGES, fill_value=0)
    pivot_sales["Total Meetings"] = pivot_sales.sum(axis=1)
    st.dataframe(pivot_sales, use_container_width=True)

    # --- EXPORT EXCEL ---
    out_buf = io.BytesIO()
    with pd.ExcelWriter(out_buf, engine="openpyxl") as writer:
        chart_df.pivot(index="Project Stage", columns="Activity_Category", values="Count").reindex(ALL_STAGES).to_excel(
            writer, sheet_name="Summary_Stages"
        )
        pivot_sales.to_excel(writer, sheet_name="Meetings_By_Sales")
        export_cols = [c for c in df_f.columns if not c.startswith("_")]
        df_f[export_cols].to_excel(writer, sheet_name="Detail_Data", index=False)

    st.download_button(
        label="📥 Download Báo Cáo Excel (.xlsx)",
        data=out_buf.getvalue(),
        file_name="Meeting_Stage_Report.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
else:
    st.info("👈 Vui lòng upload đủ 2 file **Activity Detail (.xlsx)** và **DIDW (.xlsx)** ở thanh bên trái.")
