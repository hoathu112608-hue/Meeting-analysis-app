import io
import zipfile
import xml.etree.ElementTree as ET
import numpy as np
import pandas as pd
import plotly.express as px
from openpyxl.chart import BarChart, Reference
import streamlit as st

try:
    import matplotlib.pyplot as plt
    from openpyxl.drawing.image import Image as XLImage
    HAS_MATPLOTLIB = True
except ModuleNotFoundError:
    plt = None
    XLImage = None
    HAS_MATPLOTLIB = False

st.set_page_config(page_title="Meeting Analysis App (LT Only)", layout="wide")
st.title("📊 Meeting Analysis App — LT Only")
st.caption(
    "LT Sector Analytics: Meeting & Meal Frequency across 9 Project Stages (Plan block) and Non-Relevant — "
    "Global LT Overview, By Region, and By Sales Member"
)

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


@st.cache_data(show_spinner="Reading Excel files...")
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
        r_id = sheets[idx].attrib.get(
            "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
        )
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


@st.cache_data(show_spinner="Filtering LT data and matching 9 project stages...")
def process_datasets_lt_only(act_bytes: bytes, didw_bytes: bytes) -> pd.DataFrame:
    df_act_raw = read_excel_positional_cached(act_bytes, sheet_index=1)
    df_didw_raw = read_excel_positional_cached(didw_bytes, sheet_index=1)

    if "Sector" in df_act_raw.columns:
        df_act_raw = df_act_raw[
            df_act_raw["Sector"].astype(str).str.strip().str.upper() == "LT"
        ].copy()
    if "Sector" in df_didw_raw.columns:
        df_didw_raw = df_didw_raw[
            df_didw_raw["Sector"].astype(str).str.strip().str.upper() == "LT"
        ].copy()

    if "Region" in df_didw_raw.columns and "Region" in df_act_raw.columns:
        lt_regions = {
            norm_text(r) for r in df_didw_raw["Region"].dropna().unique() if str(r).strip() != ""
        }
        if lt_regions:
            df_act_raw = df_act_raw[
                df_act_raw["Region"].apply(norm_text).isin(lt_regions)
            ].copy()

    plan_cols = []
    for st_name in STAGES_9:
        if st_name in df_didw_raw.columns:
            plan_cols.append(st_name)
        elif f"{st_name}_1" in df_didw_raw.columns:
            plan_cols.append(f"{st_name}_1")

    if len(plan_cols) < 9:
        raise ValueError(
            f"Missing one or more of the 9 Plan stage columns in DIDW. Found: {plan_cols}"
        )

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
    cust_s = (
        df_act["Customer."]
        if "Customer." in df_act.columns
        else pd.Series("", index=df_act.index)
    )
    pjt_s = (
        df_act["Project Name"]
        if "Project Name" in df_act.columns
        else pd.Series("", index=df_act.index)
    )
    cust_keys = cust_s.apply(norm_text).tolist()
    pjt_keys = pjt_s.apply(norm_text).tolist()
    act_dates = df_act["_act_date"].tolist()

    df_act["Sales Member"] = (
        df_act["Sales Member"]
        if "Sales Member" in df_act.columns
        else pd.Series("Unassigned", index=df_act.index)
    ).fillna("Unassigned").astype(str)
    df_act["Region"] = (
        df_act["Region"]
        if "Region" in df_act.columns
        else pd.Series("Unassigned", index=df_act.index)
    ).fillna("Unassigned").astype(str)
    df_act["Display Project Name"] = df_act["Project Name"].fillna("Non-Relevant").astype(str)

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
    grp = (
        df_sub.groupby(["Project Stage", "Activity_Category"])
        .size()
        .reset_index(name="Count")
    )
    full_idx = pd.MultiIndex.from_product(
        [ALL_STAGES, ["Meeting", "Meal"]],
        names=["Project Stage", "Activity_Category"],
    )
    return (
        grp.set_index(["Project Stage", "Activity_Category"])
        .reindex(full_idx, fill_value=0)
        .reset_index()
    )


def build_app_bar_fig(chart_df: pd.DataFrame, title: str, height: int = 380):
    fig = px.bar(
        chart_df,
        x="Project Stage",
        y="Count",
        color="Activity_Category",
        barmode="group",
        text="Count",
        category_orders={
            "Project Stage": ALL_STAGES,
            "Activity_Category": ["Meeting", "Meal"],
        },
        color_discrete_map={"Meeting": "#2B6CB0", "Meal": "#D9534F"},
        title=title,
    )
    fig.update_traces(
        textposition="outside",
        textfont=dict(size=11, color="#1A202C"),
        marker_line_width=0.5,
        marker_line_color="#FFFFFF",
    )
    max_y = int(chart_df["Count"].max()) if not chart_df.empty else 0
    y_upper = max(10, int(max_y * 1.18))
    fig.update_layout(
        template="plotly_white",
        font=dict(family="Arial, sans-serif", size=12, color="#1A202C"),
        title=dict(text=title, font=dict(size=16, color="#0F172A"), x=0.01, xanchor="left"),
        xaxis=dict(
            title="Project Stage",
            tickangle=-18,
            showgrid=False,
            linecolor="#CBD5E1",
        ),
        yaxis=dict(
            title="Frequency (Count)",
            range=[0, y_upper],
            gridcolor="#E2E8F0",
            zeroline=True,
            zerolinecolor="#94A3B8",
        ),
        legend=dict(
            title="Activity Type",
            orientation="h",
            yanchor="bottom",
            y=1.02,
            xanchor="right",
            x=1.0,
        ),
        height=height,
        margin=dict(t=68, b=48, l=52, r=24),
        bargap=0.22,
        bargroupgap=0.08,
    )
    return fig


def render_styled_matplotlib_chart_png(
    chart_df: pd.DataFrame,
    title: str,
    width_px: int,
    height_px: int,
    scale_factor: float,
) -> bytes:
    dpi = 150
    fig_w = max(4.0, (width_px * scale_factor) / dpi)
    fig_h = max(2.5, (height_px * scale_factor) / dpi)

    piv = (
        chart_df.pivot(index="Project Stage", columns="Activity_Category", values="Count")
        .reindex(ALL_STAGES)
        .fillna(0)
    )
    for c_name in ["Meeting", "Meal"]:
        if c_name not in piv.columns:
            piv[c_name] = 0
    piv = piv[["Meeting", "Meal"]]

    plt.rcParams["font.sans-serif"] = "DejaVu Sans"
    fig, ax = plt.subplots(figsize=(fig_w, fig_h), dpi=dpi)
    fig.patch.set_facecolor("#FFFFFF")
    ax.set_facecolor("#FFFFFF")

    x = np.arange(len(ALL_STAGES))
    bar_w = 0.36
    m_vals = piv["Meeting"].astype(int).to_numpy()
    meal_vals = piv["Meal"].astype(int).to_numpy()

    rects1 = ax.bar(
        x - bar_w / 2,
        m_vals,
        width=bar_w,
        label="Meeting",
        color="#2B6CB0",
        edgecolor="#FFFFFF",
        linewidth=0.6,
    )
    rects2 = ax.bar(
        x + bar_w / 2,
        meal_vals,
        width=bar_w,
        label="Meal",
        color="#D9534F",
        edgecolor="#FFFFFF",
        linewidth=0.6,
    )

    label_fs = max(7.0, 8.5 * scale_factor)
    tick_fs = max(7.5, 9.0 * scale_factor)
    title_fs = max(10.0, 12.0 * scale_factor)

    for rect in rects1:
        h = int(rect.get_height())
        ax.annotate(
            f"{h}",
            xy=(rect.get_x() + rect.get_width() / 2, h),
            xytext=(0, 3),
            textcoords="offset points",
            ha="center",
            va="bottom",
            fontsize=label_fs,
            color="#1A202C",
            fontweight="bold",
        )
    for rect in rects2:
        h = int(rect.get_height())
        ax.annotate(
            f"{h}",
            xy=(rect.get_x() + rect.get_width() / 2, h),
            xytext=(0, 3),
            textcoords="offset points",
            ha="center",
            va="bottom",
            fontsize=label_fs,
            color="#1A202C",
            fontweight="bold",
        )

    max_y = max(
        int(m_vals.max()) if len(m_vals) else 0,
        int(meal_vals.max()) if len(meal_vals) else 0,
    )
    ax.set_ylim(0, max(10, max_y * 1.18))
    ax.set_xticks(x)
    ax.set_xticklabels(
        ALL_STAGES, rotation=20, ha="right", fontsize=tick_fs, color="#1A202C"
    )
    ax.tick_params(axis="y", labelsize=tick_fs, colors="#1A202C")
    ax.set_xlabel("Project Stage", fontsize=tick_fs + 0.5, color="#1A202C")
    ax.set_ylabel("Frequency (Count)", fontsize=tick_fs + 0.5, color="#1A202C")
    ax.set_title(
        title, loc="left", fontsize=title_fs, fontweight="bold", color="#0F172A", pad=18
    )

    ax.yaxis.grid(True, linestyle="-", alpha=0.6, color="#E2E8F0")
    ax.set_axisbelow(True)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.spines["left"].set_color("#CBD5E1")
    ax.spines["bottom"].set_color("#CBD5E1")

    ax.legend(
        title="Activity Type",
        frameon=False,
        loc="upper right",
        bbox_to_anchor=(1.0, 1.13),
        ncol=2,
        fontsize=tick_fs,
        title_fontsize=tick_fs,
    )

    plt.tight_layout()
    img_buf = io.BytesIO()
    fig.savefig(img_buf, format="png", dpi=dpi, bbox_inches="tight", facecolor="#FFFFFF")
    plt.close(fig)
    img_buf.seek(0)
    return img_buf.getvalue()


def sidebar_cascading_select(label: str, options_without_all: list[str], key: str) -> str:
    opts = ["All"] + sorted(options_without_all)
    current = st.session_state.get(key, "All")
    idx = opts.index(current) if current in opts else 0
    return st.sidebar.selectbox(label, opts, index=idx, key=key)


def build_excel_with_styled_charts(
    overview_df: pd.DataFrame,
    region_charts: list[tuple[str, pd.DataFrame]],
    sales_charts: list[tuple[str, pd.DataFrame]],
    pivot_sales_df: pd.DataFrame,
    detail_df: pd.DataFrame,
    base_width_px: int,
    base_height_px: int,
    chart_scale: float,
) -> bytes:
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        ov_piv = (
            overview_df.pivot(index="Project Stage", columns="Activity_Category", values="Count")
            .reindex(ALL_STAGES)
            .fillna(0)
        )
        for col_c in ["Meeting", "Meal"]:
            if col_c not in ov_piv.columns:
                ov_piv[col_c] = 0
        ov_piv = ov_piv[["Meeting", "Meal"]]
        ov_piv.to_excel(writer, sheet_name="Summary_LT")

        pivot_sales_df.to_excel(writer, sheet_name="Meetings_By_Sales_LT")
        detail_df.to_excel(writer, sheet_name="Detail_Data_LT", index=False)

        wb = writer.book
        ws_charts = wb.create_sheet(title="Charts_LT")
        ws_charts.views.sheetView[0].showGridLines = True

        all_chart_blocks: list[tuple[str, pd.DataFrame]] = [
            ("Global Overview (LT): Meeting & Meal Frequency by Project Stage", overview_df)
        ]
        for reg_name, rdf in region_charts:
            all_chart_blocks.append((f"Region (LT): {reg_name}", rdf))
        for sls_name, sdf in sales_charts:
            all_chart_blocks.append((f"Sales Member (LT): {sls_name}", sdf))

        if HAS_MATPLOTLIB and XLImage is not None:
            current_row = 2
            for chart_title, cdf in all_chart_blocks:
                png_bytes = render_styled_matplotlib_chart_png(
                    chart_df=cdf,
                    title=chart_title,
                    width_px=base_width_px,
                    height_px=base_height_px,
                    scale_factor=chart_scale,
                )
                xl_img = XLImage(io.BytesIO(png_bytes))
                ws_charts.add_image(xl_img, f"B{current_row}")
                img_h_px = xl_img.height or int(base_height_px * chart_scale)
                approx_rows = max(18, int(round(img_h_px / 19.5)) + 3)
                current_row += approx_rows
        else:
            ws_data = wb.create_sheet(title="Chart_Source_Data")
            ws_data.append(["Scope", "Project Stage", "Meeting", "Meal"])
            chart_w_cm = max(10.0, round(((base_width_px * chart_scale) / 96.0) * 2.54, 2))
            chart_h_cm = max(6.0, round(((base_height_px * chart_scale) / 96.0) * 2.54, 2))
            current_data_row = 2
            anchor_row = 2
            for chart_title, cdf in all_chart_blocks:
                piv = (
                    cdf.pivot(index="Project Stage", columns="Activity_Category", values="Count")
                    .reindex(ALL_STAGES)
                    .fillna(0)
                )
                for col_c in ["Meeting", "Meal"]:
                    if col_c not in piv.columns:
                        piv[col_c] = 0
                start_r = current_data_row
                for st_name in ALL_STAGES:
                    ws_data.append(
                        [
                            chart_title,
                            st_name,
                            int(piv.loc[st_name, "Meeting"]),
                            int(piv.loc[st_name, "Meal"]),
                        ]
                    )
                    current_data_row += 1
                end_r = current_data_row - 1

                bar = BarChart()
                bar.type = "col"
                bar.style = 10
                bar.grouping = "clustered"
                bar.overlap = -15
                bar.title = chart_title
                bar.y_axis.title = "Frequency (Count)"
                bar.x_axis.title = "Project Stage"
                bar.width = chart_w_cm
                bar.height = chart_h_cm
                data_ref = Reference(
                    ws_data, min_col=3, min_row=start_r - 1, max_col=4, max_row=end_r
                )
                cats_ref = Reference(ws_data, min_col=2, min_row=start_r, max_row=end_r)
                bar.add_data(data_ref, titles_from_data=True)
                bar.set_categories(cats_ref)
                ws_charts.add_chart(bar, f"B{anchor_row}")
                anchor_row += max(18, int(round(chart_h_cm / 0.52)) + 4)

    return buf.getvalue()


# --- SIDEBAR: INPUT RAW DATA ---
st.sidebar.header("📂 Input Raw Data")
act_file = st.sidebar.file_uploader("Upload Activity Detail (.xlsx)", type=["xlsx"])
didw_file = st.sidebar.file_uploader("Upload DIDW (.xlsx)", type=["xlsx"])

if act_file and didw_file:
    try:
        df_act = process_datasets_lt_only(act_file.getvalue(), didw_file.getvalue())
    except Exception as exc:
        st.error(f"Data processing error: {exc}")
        st.stop()

    # --- SIDEBAR: CASCADING FILTERS (LT ONLY) + OK BUTTON ---
    st.sidebar.markdown("---")
    st.sidebar.header("🔍 Filters (LT Only)")

    all_sales = [v for v in df_act["Sales Member"].unique() if str(v).strip() != ""]
    sel_sales = sidebar_cascading_select("Sales Member", all_sales, key="sb_sales")

    scope_sales = df_act if sel_sales == "All" else df_act[df_act["Sales Member"] == sel_sales]
    valid_regions = [v for v in scope_sales["Region"].unique() if str(v).strip() != ""]
    sel_region = sidebar_cascading_select("Region", valid_regions, key="sb_region")

    scope_region = (
        scope_sales if sel_region == "All" else scope_sales[scope_sales["Region"] == sel_region]
    )
    valid_projects = [
        v for v in scope_region["Display Project Name"].unique() if str(v).strip() != ""
    ]
    sel_pjt = sidebar_cascading_select("Project Name", valid_projects, key="sb_pjt")

    valid_d = df_act["_act_date"].dropna()
    d_min = valid_d.min().date() if not valid_d.empty else pd.Timestamp("2025-01-01").date()
    d_max = valid_d.max().date() if not valid_d.empty else pd.Timestamp("2026-12-31").date()
    sel_start = st.sidebar.date_input(
        "Start Date", value=d_min, min_value=d_min, max_value=d_max, key="sb_start"
    )
    sel_end = st.sidebar.date_input(
        "End Date", value=d_max, min_value=d_min, max_value=d_max, key="sb_end"
    )

    ok_clicked = st.sidebar.button("OK", type="primary", use_container_width=True)

    current_selection = {
        "sales": sel_sales,
        "region": sel_region,
        "project": sel_pjt,
        "start": sel_start,
        "end": sel_end,
    }

    if "applied_filters" not in st.session_state or ok_clicked:
        st.session_state["applied_filters"] = current_selection

    applied = st.session_state["applied_filters"]

    df_f = df_act.copy()
    if applied["sales"] != "All":
        df_f = df_f[df_f["Sales Member"] == applied["sales"]]
    if applied["region"] != "All":
        df_f = df_f[df_f["Region"] == applied["region"]]
    if applied["project"] != "All":
        df_f = df_f[df_f["Display Project Name"] == applied["project"]]
    df_f = df_f[
        (df_f["_act_date"].isna())
        | (
            (df_f["_act_date"] >= pd.to_datetime(applied["start"]))
            & (df_f["_act_date"] <= pd.to_datetime(applied["end"]))
        )
    ]

    # --- SUMMARY KPIs (LT ONLY) ---
    st.markdown("---")
    st.subheader("📌 LT Overview Summary")
    valid_projects_f = [
        p for p in df_f["Project Name"].dropna().unique() if str(p).strip() != ""
    ]
    valid_sales_f = [
        s
        for s in df_f["Sales Member"].dropna().unique()
        if str(s).strip() not in ("", "Unassigned")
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

    region_chart_data: list[tuple[str, pd.DataFrame]] = []
    sales_chart_data: list[tuple[str, pd.DataFrame]] = []

    # --- SECTION 1: GLOBAL OVERVIEW (LT) ---
    st.markdown("---")
    st.header("🌐 1. Global Overview (LT)")
    overview_df = make_stage_chart_df(df_f)
    st.plotly_chart(
        build_app_bar_fig(
            overview_df,
            "Global Overview (LT): Meeting & Meal Frequency by Project Stage",
            height=400,
        ),
        use_container_width=True,
    )

    # --- SECTION 2: BY REGION (LT) ---
    st.markdown("---")
    st.header("🌍 2. Frequency by Region (LT)")
    regions_to_show = sorted([r for r in df_f["Region"].unique() if str(r).strip() != ""])
    if not regions_to_show:
        st.info("No LT Region data matches the current filter.")
    else:
        for reg in regions_to_show:
            df_reg = df_f[df_f["Region"] == reg]
            reg_df = make_stage_chart_df(df_reg)
            st.plotly_chart(
                build_app_bar_fig(reg_df, f"Region (LT): {reg}", height=360),
                use_container_width=True,
            )
            region_chart_data.append((reg, reg_df))

    # --- SECTION 3: BY SALES MEMBER (LT) ---
    st.markdown("---")
    st.header("👤 3. Frequency by Sales Member (LT)")
    sales_to_show = sorted([s for s in df_f["Sales Member"].unique() if str(s).strip() != ""])
    if not sales_to_show:
        st.info("No LT Sales Member data matches the current filter.")
    else:
        for sls in sales_to_show:
            df_sls = df_f[df_f["Sales Member"] == sls]
            sls_df = make_stage_chart_df(df_sls)
            st.plotly_chart(
                build_app_bar_fig(sls_df, f"Sales Member (LT): {sls}", height=360),
                use_container_width=True,
            )
            sales_chart_data.append((sls, sls_df))

    # --- SUMMARY TABLE & EXCEL DOWNLOAD WITH ADJUSTABLE CHART SCALE ---
    st.markdown("---")
    st.subheader("📋 Meetings Summary by Sales Member (LT) & Excel Download")
    pivot_sales = (
        pd.pivot_table(
            df_f[df_f["Activity_Category"] == "Meeting"],
            values="Type",
            index="Sales Member",
            columns="Project Stage",
            aggfunc="count",
            fill_value=0,
        )
        .reindex(columns=ALL_STAGES, fill_value=0)
    )
    pivot_sales["Total Meetings"] = pivot_sales.sum(axis=1)
    st.dataframe(pivot_sales, use_container_width=True)

    st.markdown("#### 📐 Excel Chart Scale Settings")
    sc1, sc2, sc3 = st.columns(3)
    excel_chart_scale = sc1.slider(
        "Chart Scale", min_value=0.6, max_value=2.0, value=1.0, step=0.1, key="xl_scale"
    )
    excel_base_w = sc2.number_input(
        "Base Width (px)", min_value=500, max_value=2000, value=1100, step=50, key="xl_w"
    )
    excel_base_h = sc3.number_input(
        "Base Height (px)", min_value=250, max_value=1000, value=420, step=20, key="xl_h"
    )

    export_cols = [c for c in df_f.columns if not c.startswith("_")]
    excel_bytes = build_excel_with_styled_charts(
        overview_df=overview_df,
        region_charts=region_chart_data,
        sales_charts=sales_chart_data,
        pivot_sales_df=pivot_sales,
        detail_df=df_f[export_cols],
        base_width_px=int(excel_base_w),
        base_height_px=int(excel_base_h),
        chart_scale=float(excel_chart_scale),
    )

    st.download_button(
        label="📥 Download Excel Report with Charts (.xlsx)",
        data=excel_bytes,
        file_name="Meeting_Stage_Report_LT_Only.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
else:
    st.info("👈 Please upload both **Activity Detail (.xlsx)** and **DIDW (.xlsx)** in the left sidebar.")
