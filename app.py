import io
import zipfile
import xml.etree.ElementTree as ET
import numpy as np
import pandas as pd
import plotly.express as px
import streamlit as st

st.set_page_config(page_title="Meeting Analysis App (LT Only)", layout="wide")
st.title("📊 Meeting Analysis App — LT Only")
st.caption("Chỉ phân tích dữ liệu LT: Tần suất Meeting & Meal theo 9 giai đoạn dự án (khối Plan) và Non-Relevant — Tổng quan LT, theo Region & theo Sales")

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


@st.cache_data(show_spinner="Đang đọc dữ liệu Excel...")
def read_excel_positional_cached(raw_bytes: bytes, sheet_index: int = 1) -> pd.DataFrame:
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


@st.cache_data(show_spinner="Đang lọc và khớp dữ liệu LT...")
def process_datasets_lt_only(act_bytes: bytes, didw_bytes: bytes) -> pd.DataFrame:
    df_act_raw = read_excel_positional_cached(act_bytes, sheet_index=1)
    df_didw_raw = read_excel_positional_cached(didw_bytes, sheet_index=1)

    # Chỉ giữ Sector == LT ở cả 2 file
    if "Sector" in df_act_raw.columns:
        df_act_raw = df_act_raw[df_act_raw["Sector"].astype(str).str.strip().str.upper() == "LT"].copy()
    if "Sector" in df_didw_raw.columns:
        df_didw_raw = df_didw_raw[df_didw_raw["Sector"].astype(str).str.strip().str.upper() == "LT"].copy()

    # Chỉ giữ các Region thuộc LT có trong DIDW LT (nếu DIDW có cột Region)
    if "Region" in df_didw_raw.columns and "Region" in df_act_raw.columns:
        lt_regions = {
            norm_text(r) for r in df_didw_raw["Region"].dropna().unique() if str(r).strip() != ""
        }
        if lt_regions:
            df_act_raw = df_act_raw[df_act_raw["Region"].apply(norm_text).isin(lt_regions)].copy()

    plan_cols = []
    for st_name in STAGES_9:
        if st_name in df_didw_raw.columns:
            plan_cols.append(st_name)
        elif f"{st_name}_1" in df_didw_raw.columns:
            plan_cols.append(f"{st_name}_1")

    if len(plan_cols) < 9:
        raise ValueError(f"Không tìm thấy đủ 9 cột stage khối Plan trong DIDW. Tìm thấy: {plan_cols}")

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
    cust_s = df_act["Customer."] if "Customer." in df_act.columns else pd.Series("", index=df_act.index)
    pjt_s = df_act["Project Name"] if "Project Name" in df_act.columns else pd.Series("", index=df_act.index)
    cust_keys = cust_s.apply(norm_text).tolist()
    pjt_keys = pjt_s.apply(norm_text).tolist()
    act_dates = df_act["_act_date"].tolist()

    if "Group" not in df_act.columns and "Group" in df_didw_raw.columns:
        didw_meta = df_didw_raw[["Project Name", "Group"]].drop_duplicates(subset=["Project Name"])
        df_act = df_act.merge(didw_meta, on="Project Name", how="left")
    if "Group" not in df_act.columns:
        df_act["Group"] = "LT GT"

    df_act["Group"] = df_act["Group"].fillna("LT GT").astype(str)
    df_act["Sales Member"] = (
        df_act["Sales Member"] if "Sales Member" in df_act.columns else pd.Series("Unassigned", index=df_act.index)
    ).fillna("Unassigned").astype(str)
    df_act["Region"] = (
        df_act["Region"] if "Region" in df_act.columns else pd.Series("Unassigned", index=df_act.index)
    ).fillna("Unassigned").astype(str)
    df_act["Display Project Name"] = df_act["Project Name"].fillna("Non-Relevant").astype(str)
    df_act["Period"] = df_act["_act_date"].dt.quarter.map({1: "Q1", 2: "Q2", 3: "Q3", 4: "Q4"}).fillna("Unknown")

    didw_cust_keys = (
        df_didw_raw["Customer Name"].apply(norm_text).tolist()
        if "Customer Name" in df_didw_raw.columns
        else [""] * len(df_didw_raw)
    )
    didw_pjt_keys = (
        df_didw_raw["Project Name"].apply(norm_text).tolist()
        if "Project Name" in df_didw_raw.columns
        else [""] * len(df_didw_raw)
    )
    stage_dt_lists = [parse_date_series(df_didw_raw[col]).tolist() for col in plan_cols]

    by_pjt = {}
    by_cust = {}
    n_didw = len(df_didw_raw)
    for i in range(n_didw):
        pts = []
        for s_idx, st_name in enumerate(STAGES_9):
            d_val = stage_dt_lists[s_idx][i]
            if pd.notna(d_val):
                pts.append((st_name, d_val))
        if not pts:
            continue
        pts.sort(key=lambda x: x[1])
        intervals = []
        for j, (st_name, start_d) in enumerate(pts):
            end_d = pts[j + 1][1] if j + 1 < len(pts) else start_d
            intervals.append((st_name, start_d, end_d))
        ck = didw_cust_keys[i]
        pk = didw_pjt_keys[i]
        entry = (ck, intervals)
        if pk:
            by_pjt.setdefault(pk, []).append(entry)
        if ck:
            by_cust.setdefault(ck, []).append(entry)

    matched_stages = []
    for act_d, ck, pk in zip(act_dates, cust_keys, pjt_keys):
        if pd.isna(act_d):
            matched_stages.append("Non-Relevant")
            continue
        candidates = None
        if pk and pk in by_pjt:
            pjt_entries = by_pjt[pk]
            exact_both = [iv for c_d, iv in pjt_entries if not ck or c_d == ck]
            candidates = exact_both if exact_both else [iv for _, iv in pjt_entries]
        elif ck and ck in by_cust:
            candidates = [iv for _, iv in by_cust[ck]]

        found = "Non-Relevant"
        if candidates:
            for intervals in candidates:
                for st_name, start_d, end_d in intervals:
                    if start_d <= act_d <= end_d:
                        found = st_name
                        break
                if found != "Non-Relevant":
                    break
        matched_stages.append(found)

    df_act["Project Stage"] = matched_stages
    return df_act


def make_stage_chart_df(df_sub: pd.DataFrame) -> pd.DataFrame:
    grp = df_sub.groupby(["Project Stage", "Activity_Category"]).size().reset_index(name="Count")
    full_idx = pd.MultiIndex.from_product(
        [ALL_STAGES, ["Meeting", "Meal"]],
        names=["Project Stage", "Activity_Category"],
    )
    return grp.set_index(["Project Stage", "Activity_Category"]).reindex(full_idx, fill_value=0).reset_index()


def plot_stage_bar(chart_df: pd.DataFrame, title: str, height: int = 360):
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
    try:
        df_act = process_datasets_lt_only(act_file.getvalue(), didw_file.getvalue())
    except Exception as exc:
        st.error(f"Lỗi xử lý dữ liệu: {exc}")
        st.stop()

    # --- SIDEBAR: CASCADING FILTERS + OK BUTTON ---
    st.sidebar.markdown("---")
    st.sidebar.header("🔍 Filters (LT)")

    all_sales = [v for v in df_act["Sales Member"].unique() if str(v).strip() != ""]
    sel_sales = sidebar_cascading_select("Sales Member", all_sales, key="sb_sales")

    scope_sales = df_act if sel_sales == "All" else df_act[df_act["Sales Member"] == sel_sales]
    all_groups = [v for v in scope_sales["Group"].unique() if str(v).strip() != ""]
    sel_group = sidebar_cascading_select("Group", all_groups, key="sb_group")

    scope_group = scope_sales if sel_group == "All" else scope_sales[scope_sales["Group"] == sel_group]
    valid_regions = [v for v in scope_group["Region"].unique() if str(v).strip() != ""]
    sel_region = sidebar_cascading_select("Region", valid_regions, key="sb_region")

    scope_region = scope_group if sel_region == "All" else scope_group[scope_group["Region"] == sel_region]
    valid_projects = [v for v in scope_region["Display Project Name"].unique() if str(v).strip() != ""]
    sel_pjt = sidebar_cascading_select("Project Name", valid_projects, key="sb_pjt")

    sel_period = st.sidebar.selectbox("Period", ["All", "Q1", "Q2", "Q3", "Q4"], index=0, key="sb_period")

    valid_d = df_act["_act_date"].dropna()
    d_min = valid_d.min().date() if not valid_d.empty else pd.Timestamp("2025-01-01").date()
    d_max = valid_d.max().date() if not valid_d.empty else pd.Timestamp("2026-12-31").date()
    sel_start = st.sidebar.date_input("Start Date", value=d_min, min_value=d_min, max_value=d_max, key="sb_start")
    sel_end = st.sidebar.date_input("End Date", value=d_max, min_value=d_min, max_value=d_max, key="sb_end")

    ok_clicked = st.sidebar.button("OK", type="primary", use_container_width=True)

    current_selection = {
        "sales": sel_sales,
        "group": sel_group,
        "region": sel_region,
        "project": sel_pjt,
        "period": sel_period,
        "start": sel_start,
        "end": sel_end,
    }

    if "applied_filters" not in st.session_state or ok_clicked:
        st.session_state["applied_filters"] = current_selection

    applied = st.session_state["applied_filters"]

    df_f = df_act.copy()
    if applied["sales"] != "All":
        df_f = df_f[df_f["Sales Member"] == applied["sales"]]
    if applied["group"] != "All":
        df_f = df_f[df_f["Group"] == applied["group"]]
    if applied["region"] != "All":
        df_f = df_f[df_f["Region"] == applied["region"]]
    if applied["project"] != "All":
        df_f = df_f[df_f["Display Project Name"] == applied["project"]]
    if applied["period"] != "All":
        df_f = df_f[df_f["Period"] == applied["period"]]
    df_f = df_f[
        (df_f["_act_date"].isna())
        | (
            (df_f["_act_date"] >= pd.to_datetime(applied["start"]))
            & (df_f["_act_date"] <= pd.to_datetime(applied["end"]))
        )
    ]

    # --- KHỐI THÔNG TIN TỔNG QUAN LT ---
    st.markdown("---")
    st.subheader("📌 Tổng quan số liệu LT")
    valid_projects_f = [p for p in df_f["Project Name"].dropna().unique() if str(p).strip() != ""]
    valid_sales_f = [
        s for s in df_f["Sales Member"].dropna().unique() if str(s).strip() not in ("", "Unassigned")
    ]
    total_meetings_f = int((df_f["Activity_Category"] == "Meeting").sum())
    total_meals_f = int((df_f["Activity_Category"] == "Meal").sum())
    matched_9_f = int((df_f["Project Stage"] != "Non-Relevant").sum())
    non_rel_f = int((df_f["Project Stage"] == "Non-Relevant").sum())

    k1, k2, k3, k4, k5, k6 = st.columns(6)
    k1.metric("Total Projects (LT)", f"{len(valid_projects_f):,}")
    k2.metric("Participating Sales (LT)", f"{len(valid_sales_f):,}")
    k3.metric("Total Meetings (LT)", f"{total_meetings_f:,}")
    k4.metric("Total Meals (LT)", f"{total_meals_f:,}")
    k5.metric("Matched (9 Stages)", f"{matched_9_f:,}")
    k6.metric("Non-Relevant", f"{non_rel_f:,}")

    # --- SECTION 1: GLOBAL OVERVIEW (CẢ LT) ---
    st.markdown("---")
    st.header("🌐 1. Tổng quan cả LT")
    overview_df = make_stage_chart_df(df_f)
    st.plotly_chart(
        plot_stage_bar(overview_df, "Global Overview (LT): Meeting & Meal Frequency by Project Stage", height=400),
        use_container_width=True,
    )

    # --- SECTION 2: BREAKDOWN BY REGION (LT) ---
    st.markdown("---")
    st.header("🌍 2. Tần suất theo từng Region (LT)")
    regions_to_show = sorted([r for r in df_f["Region"].unique() if str(r).strip() != ""])
    if not regions_to_show:
        st.info("Không có dữ liệu Region của LT theo bộ lọc hiện tại.")
    else:
        for reg in regions_to_show:
            df_reg = df_f[df_f["Region"] == reg]
            st.plotly_chart(
                plot_stage_bar(make_stage_chart_df(df_reg), f"Region (LT): {reg}", height=340),
                use_container_width=True,
            )

    # --- SECTION 3: BREAKDOWN BY SALES MEMBER (LT) ---
    st.markdown("---")
    st.header("👤 3. Tần suất theo từng Sales Member (LT)")
    sales_to_show = sorted([s for s in df_f["Sales Member"].unique() if str(s).strip() != ""])
    if not sales_to_show:
        st.info("Không có dữ liệu Sales Member của LT theo bộ lọc hiện tại.")
    else:
        for sls in sales_to_show:
            df_sls = df_f[df_f["Sales Member"] == sls]
            st.plotly_chart(
                plot_stage_bar(make_stage_chart_df(df_sls), f"Sales Member (LT): {sls}", height=340),
                use_container_width=True,
            )

    # --- BẢNG TỔNG HỢP & DOWNLOAD EXCEL ---
    st.markdown("---")
    st.subheader("📋 Bảng tổng hợp Meeting theo Sales Member (LT) & Download Excel")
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

    out_buf = io.BytesIO()
    with pd.ExcelWriter(out_buf, engine="openpyxl") as writer:
        overview_df.pivot(index="Project Stage", columns="Activity_Category", values="Count").reindex(ALL_STAGES).to_excel(
            writer, sheet_name="Summary_Stages_LT"
        )
        pivot_sales.to_excel(writer, sheet_name="Meetings_By_Sales_LT")
        export_cols = [c for c in df_f.columns if not c.startswith("_")]
        df_f[export_cols].to_excel(writer, sheet_name="Detail_Data_LT", index=False)

    st.download_button(
        label="📥 Download Báo Cáo Excel LT (.xlsx)",
        data=out_buf.getvalue(),
        file_name="Meeting_Stage_Report_LT_Only.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
else:
    st.info("👈 Upload đủ 2 file **Activity Detail (.xlsx)** và **DIDW (.xlsx)** ở thanh bên trái.")
