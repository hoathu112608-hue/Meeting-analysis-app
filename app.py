import io
import zipfile
import xml.etree.ElementTree as ET
import numpy as np
import pandas as pd
import plotly.express as px
import streamlit as st

st.set_page_config(page_title="Meeting Analysis App (LT)", layout="wide")
st.title("📊 Meeting Analysis App (LT)")
st.caption("Báo cáo tần suất Meeting & Meal theo 9 giai đoạn dự án (khối Plan) và Non-Relevant — Tổng quan LT, theo Region & theo Sales")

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
    valid_serial = num.where((num >= 1) & (num <= 100000))
    dt_serial = pd.to_datetime(valid_serial, unit="D", origin="1899-12-30", errors="coerce")
    dt_text = pd.to_datetime(series.astype(str).str.strip(), errors="coerce")
    return dt_serial.fillna(dt_text).dt.normalize()


def norm_text(val) -> str:
    if val is None or (isinstance(val, float) and np.isnan(val)):
        return ""
    return " ".join(str(val).strip().upper().split())


def get_plan_stage_columns(df_didw: pd.DataFrame) -> list[str]:
    cols = []
    for st in STAGES_9:
        if st in df_didw.columns:
            cols.append(st)
        elif f"{st}_1" in df_didw.columns:
            cols.append(f"{st}_1")
    return cols


def build_project_intervals(df_didw: pd.DataFrame, plan_cols: list[str]):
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

        pts_sorted = sorted(pts, key=lambda x: x[1])
        intervals = []
        for idx, (st_name, start_d) in enumerate(pts_sorted):
            end_d = pts_sorted[idx + 1][1] if idx + 1 < len(pts_sorted) else start_d
            intervals.append((st_name, start_d, end_d))

        entry = (c_key, p_key, intervals)
        if p_key:
            by_pjt.setdefault(p_key, []).append(entry)
        if c_key:
            by_cust.setdefault(c_key, []).append(entry)

    return by_pjt, by_cust


def match_activity_stage(row, by_pjt: dict, by_cust: dict) -> str:
    act_d = row["_act_date"]
    if pd.isna(act_d):
        return "Non-Relevant"

    c_key = row["_cust_key"]
    p_key = row["_pjt_key"]
    candidates = []

    if p_key and p_key in by_pjt:
        exact_both = [e for e in by_pjt[p_key] if not c_key or e[0] == c_key]
        candidates = exact_both if exact_both else by_pjt[p_key]
    elif c_key and c_key in by_cust:
        candidates = by_cust[c_key]

    for _, _, intervals in candidates:
        for st_name, start_d, end_d in intervals:
            if start_d <= act_d <= end_d:
                return st_name

    return "Non-Relevant"


def make_stage_chart_df(df_sub: pd.DataFrame) -> pd.DataFrame:
    grp = df_sub.groupby(["Project Stage", "Activity_Category"]).size().reset_index(name="Count")
    full_idx = pd.MultiIndex.from_product(
        [ALL_STAGES, ["Meeting", "Meal"]],
        names=["Project Stage", "Activity_Category"],
    )
    return grp.set_index(["Project Stage", "Activity_Category"]).reindex(full_idx, fill_value=0).reset_index()


def plot_stage_bar(chart_df: pd.DataFrame, title: str, height: int = 380):
    fig = px.bar(
        chart_df,
        x="Project Stage",
        y="Count",
        color="Activity_Category",
        barmode="group",
        text="Count",
        category_orders={"Project Stage": ALL_STAGES},
        color_discrete_map={"Meeting": "#4C78A8", "Meal": "#E45756"},
        title=title,
    )
    fig.update_traces(textposition="outside")
    fig.update_layout(xaxis_title="Project Stage", yaxis_title="Count", height=height, margin=dict(t=45, b=20))
    return fig


def sidebar_cascading_select(label: str, options_without_all: list[str], key: str) -> str:
    opts = ["All"] + sorted(options_without_all)
    current = st.session_state.get(key, "All")
    idx = opts.index(current) if current in opts else 0
    return st.sidebar.selectbox(label, opts, index=idx, key=key)


# --- SIDEBAR: INPUT RAW DATA ---
st.sidebar.header("📂 Input Raw Data")
act_file = st.sidebar.file_uploader("Upload Activity Detail (.xlsx)", type=["xlsx"])
didw_file = st.sidebar.file_uploader("Upload DIDW (.xlsx)", type=["xlsx"])

if act_file and didw_file:
    df_act_raw = read_excel_positional(act_file, sheet_index=1)
    df_didw_raw = read_excel_positional(didw_file, sheet_index=1)

    plan_cols = get_plan_stage_columns(df_didw_raw)
    if len(plan_cols) < 9:
        st.error(f"Không tìm thấy đủ 9 cột stage khối Plan trong DIDW. Tìm thấy: {plan_cols}")
        st.stop()

    type_clean = (
        df_act_raw["Type"]
        .astype(str)
        .str.lower()
        .str.replace(" ", "", regex=False)
        .str.replace("-", "", regex=False)
    )
    df_act = df_act_raw[type_clean.isin(["meeting", "meeting(online)", "meal"])].copy()
    df_act["Activity_Category"] = np.where(
        type_clean.loc[df_act.index] == "meal", "Meal", "Meeting"
    )

    df_act["_act_date"] = parse_date_series(df_act["Date"])
    df_act["_cust_key"] = df_act["Customer."].apply(norm_text) if "Customer." in df_act.columns else ""
    df_act["_pjt_key"] = df_act["Project Name"].apply(norm_text) if "Project Name" in df_act.columns else ""

    if "Group" not in df_act.columns and "Group" in df_didw_raw.columns:
        didw_meta = df_didw_raw[["Project Name", "Group"]].drop_duplicates(subset=["Project Name"])
        df_act = df_act.merge(didw_meta, on="Project Name", how="left")
    if "Group" not in df_act.columns:
        df_act["Group"] = "All"
    df_act["Group"] = df_act["Group"].fillna("Unassigned").astype(str)
    df_act["Sales Member"] = df_act.get("Sales Member", pd.Series("Unassigned", index=df_act.index)).fillna("Unassigned").astype(str)
    df_act["Region"] = df_act.get("Region", pd.Series("Unassigned", index=df_act.index)).fillna("Unassigned").astype(str)
    df_act["Display Project Name"] = df_act["Project Name"].fillna("Non-Relevant").astype(str)
    df_act["Period"] = df_act["_act_date"].dt.quarter.map({1: "Q1", 2: "Q2", 3: "Q3", 4: "Q4"}).fillna("Unknown")

    by_pjt, by_cust = build_project_intervals(df_didw_raw, plan_cols)
    df_act["Project Stage"] = df_act.apply(lambda r: match_activity_stage(r, by_pjt, by_cust), axis=1)

    # --- SIDEBAR: CASCADING FILTERS + OK BUTTON ---
    st.sidebar.markdown("---")
    st.sidebar.header("🔍 Filters")

    all_sales = [v for v in df_act["Sales Member"].dropna().unique() if str(v).strip() != ""]
    sel_sales = sidebar_cascading_select("Sales Member", all_sales, key="sb_sales")

    scope_sales = df_act if sel_sales == "All" else df_act[df_act["Sales Member"] == sel_sales]
    all_groups = [v for v in scope_sales["Group"].dropna().unique() if str(v).strip() != ""]
    sel_group = sidebar_cascading_select("Group", all_groups, key="sb_group")

    scope_group = scope_sales if sel_group == "All" else scope_sales[scope_sales["Group"] == sel_group]
    valid_regions = [v for v in scope_group["Region"].dropna().unique() if str(v).strip() != ""]
    sel_region = sidebar_cascading_select("Region", valid_regions, key="sb_region")

    scope_region = scope_group if sel_region == "All" else scope_group[scope_group["Region"] == sel_region]
    valid_projects = [v for v in scope_region["Display Project Name"].dropna().unique() if str(v).strip() != ""]
    sel_pjt = sidebar_cascading_select("Project Name", valid_projects, key="sb_pjt")

    sel_period = st.sidebar.selectbox("Period", ["All", "Q1", "Q2", "Q3", "Q4"], index=0, key="sb_period")

    valid_d = df_act["_act_date"].dropna()
    d_min = valid_d.min().date() if not valid_d.empty else pd.Timestamp("2025-01-01").date()
    d_max = valid_d.max().date() if not valid_d.empty else pd.Timestamp("2026-12-31").date()
    sel_start = st.sidebar.date_input("Start Date", value=d_min, min_value=d_
