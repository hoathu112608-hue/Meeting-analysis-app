import io
import zipfile
import xml.etree.ElementTree as ET
import numpy as np
import pandas as pd
import plotly.express as px
from openpyxl.chart import BarChart, Reference
import streamlit as st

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


def build_clean_bar_fig(
    chart_df: pd.DataFrame,
    title: str,
    width: int | None = None,
    height: int = 380,
    font_scale: float = 1.0,
):
    base_font = max(9, int(round(12 * font_scale)))
    title_font = max(12, int(round(16 * font_scale)))
    text_font = max(9, int(round(11 * font_scale)))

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
        textfont=dict(size=text_font, color="#1A202C"),
        marker_line_width=0.5,
        marker_line_color="#FFFFFF",
    )
    max_y = int(chart_df["Count"].max()) if not chart_df.empty else 0
    y_upper = max(10, int(max_y * 1.18))

    layout_kwargs = dict(
        template="plotly_white",
        font=dict(family="Arial, sans-serif", size=base_font, color="#1A202C"),
        title=dict(text=title, font=dict(size=title_font, color="#0F172A"), x=0.01, xanchor="left"),
        xaxis=dict(
            title="Project Stage",
            title_font=dict(size=base_font + 1),
            tickfont=dict(size=base_font),
            tickangle=-18,
            showgrid=False,
            linecolor="#CBD5E1",
        ),
        yaxis=dict(
            title="Frequency (Count)",
            title_font=dict(size=base_font + 1),
            tickfont=dict(size=base_font),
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
            font=dict(size=base_font),
        ),
        height=height,
        margin=dict(t=68, b=48, l=52, r=24),
        bargap=0.22,
        bargroupgap=0.08,
    )
    if width is not None:
        layout_kwargs["width"] = width
    fig.update_layout(**layout_kwargs)
    return fig


def sidebar_cascading_select(label: str, options_without_all: list[str], key: str) -> str:
    opts = ["All"] + sorted(options_without_all)
    current = st.session_state.get(key, "All")
    idx = opts.index(current) if current in opts else 0
    return st.sidebar.selectbox(label, opts, index=idx, key=key)


def build_html_report(
    figures_with_titles: list[tuple[str, object]],
    kpi_summary: dict,
    pivot_sales_df: pd.DataFrame,
    export_width: int,
    export_height: int,
    font_scale: float,
) -> bytes:
    chart_blocks = []
    for idx, (section_label, fig) in enumerate(figures_with_titles):
        fig_copy = px.bar(
            fig.data[0].x,
        )
        # Clone original figure cleanly with export dimensions & scale
        import copy

        f_exp = copy.deepcopy(fig)
        f_exp.update_layout(
            width=export_width,
            height=export_height,
            font=dict(size=max(9, int(round(12 * font_scale)))),
            title=dict(font=dict(size=max(12, int(round(16 * font_scale))))),
        )
        f_exp.update_traces(textfont=dict(size=max(9, int(round(11 * font_scale)))))
        chart_html = f_exp.to_html(full_html=False, include_plotlyjs="cdn" if idx == 0 else False)
        chart_blocks.append(
            f"""
            <div class="chart-card">
                <div class="section-tag">{section_label}</div>
                <div class="chart-scroll">{chart_html}</div>
            </div>
            """
        )

    table_html = pivot_sales_df.to_html(classes="data-table", border=0)

    html_doc = f"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="utf-8" />
<title>Meeting Analysis Report — LT Only</title>
<style>
  body {{
    font-family: Arial, Helvetica, sans-serif;
    margin: 24px 36px;
    background: #F8FAFC;
    color: #0F172A;
  }}
  h1 {{ margin-bottom: 4px; font-size: 24px; }}
  .subtitle {{ color: #475569; margin-bottom: 20px; font-size: 13px; }}
  .kpi-grid {{
    display: grid;
    grid-template-columns: repeat(6, 1fr);
    gap: 12px;
    margin-bottom: 24px;
  }}
  .kpi-box {{
    background: #FFFFFF;
    border: 1px solid #E2E8F0;
    border-radius: 8px;
    padding: 12px 14px;
  }}
  .kpi-label {{ font-size: 12px; color: #64748B; }}
  .kpi-val {{ font-size: 20px; font-weight: 700; margin-top: 4px; color: #0F172A; }}
  .chart-card {{
    background: #FFFFFF;
    border: 1px solid #E2E8F0;
    border-radius: 8px;
    padding: 14px 18px;
    margin-bottom: 20px;
  }}
  .section-tag {{
    font-size: 12px;
    font-weight: 700;
    color: #2B6CB0;
    text-transform: uppercase;
    margin-bottom: 6px;
  }}
  .chart-scroll {{ overflow-x: auto; }}
  .table-card {{
    background: #FFFFFF;
    border: 1px solid #E2E8F0;
    border-radius: 8px;
    padding: 16px 18px;
    overflow-x: auto;
  }}
  table.data-table {{
    border-collapse: collapse;
    width: 100%;
    font-size: 12px;
  }}
  table.data-table th, table.data-table td {{
    border: 1px solid #E2E8F0;
    padding: 6px 8px;
    text-align: right;
  }}
  table.data-table th:first-child, table.data-table td:first-child {{
    text-align: left;
  }}
  table.data-table th {{
    background: #F1F5F9;
    font-weight: 700;
  }}
</style>
</head>
<body>
  <h1>Meeting Analysis Report — LT Only</h1>
  <div class="subtitle">Exported with Chart Scale: {export_width}px × {export_height}px (Font Scale: {font_scale:.2f}x)</div>
  <div class="kpi-grid">
    <div class="kpi-box"><div class="kpi-label">Total Projects (LT)</div><div class="kpi-val">{kpi_summary['projects']:,}</div></div>
    <div class="kpi-box"><div class="kpi-label">Participating Sales (LT)</div><div class="kpi-val">{kpi_summary['sales']:,}</div></div>
    <div class="kpi-box"><div class="kpi-label">Total Meetings (LT)</div><div class="kpi-val">{kpi_summary['meetings']:,}</div></div>
    <div class="kpi-box"><div class="kpi-label">Total Meals (LT)</div><div class="kpi-val">{kpi_summary['meals']:,}</div></div>
    <div class="kpi-box"><div class="kpi-label">Matched (9 Stages)</div><div class="kpi-val">{kpi_summary['matched']:,}</div></div>
    <div class="kpi-box"><div class="kpi-label">Non-Relevant</div><div class="kpi-val">{kpi_summary['non_rel']:,}</div></div>
  </div>
  {''.join(chart_blocks)}
  <div class="table-card">
    <h2 style="margin-top:0; font-size:17px;">Meetings Summary by Sales Member (LT)</h2>
    {table_html}
  </div>
</body>
</html>
"""
    return html_doc.encode("utf-8")


def build_excel_with_charts(
    overview_df: pd.DataFrame,
    region_charts: list[tuple[str, pd.DataFrame]],
    sales_charts: list[tuple[str, pd.DataFrame]],
    pivot_sales_df: pd.DataFrame,
    detail_df: pd.DataFrame,
    export_width: int,
    export_height: int,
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
        ws_charts = wb.create_sheet(title="Charts_Report_LT")
        ws_data = wb.create_sheet(title="Chart_Source_Data")
        ws_data.append(["Scope", "Project Stage", "Meeting", "Meal"])

        # Convert px to approximate Excel chart dimensions (1 px ≈ 0.75 pt; openpyxl width/height in cm)
        chart_w_cm = max(12.0, round((export_width / 96.0) * 2.54, 2))
        chart_h_cm = max(7.0, round((export_height / 96.0) * 2.54, 2))

        all_series_blocks: list[tuple[str, pd.DataFrame]] = [("Global Overview (LT)", ov_piv)]
        for reg_name, rdf in region_charts:
            rpiv = (
                rdf.pivot(index="Project Stage", columns="Activity_Category", values="Count")
                .reindex(ALL_STAGES)
                .fillna(0)
            )
            for col_c in ["Meeting", "Meal"]:
                if col_c not in rpiv.columns:
                    rpiv[col_c] = 0
            all_series_blocks.append((f"Region: {reg_name}", rpiv[["Meeting", "Meal"]]))

        for sls_name, sdf in sales_charts:
            spiv = (
                sdf.pivot(index="Project Stage", columns="Activity_Category", values="Count")
                .reindex(ALL_STAGES)
                .fillna(0)
            )
            for col_c in ["Meeting", "Meal"]:
                if col_c not in spiv.columns:
                    spiv[col_c] = 0
            all_series_blocks.append((f"Sales: {sls_name}", spiv[["Meeting", "Meal"]]))

        current_data_row = 2
        anchor_row = 2
        for title_txt, piv_block in all_series_blocks:
            start_r = current_data_row
            for st_name in ALL_STAGES:
                m_val = int(piv_block.loc[st_name, "Meeting"])
                meal_val = int(piv_block.loc[st_name, "Meal"])
                ws_data.append([title_txt, st_name, m_val, meal_val])
                current_data_row += 1
            end_r = current_data_row - 1

            bar = BarChart()
            bar.type = "col"
            bar.style = 10
            bar.grouping = "clustered"
            bar.overlap = -15
            bar.title = title_txt
            bar.y_axis.title = "Frequency (Count)"
            bar.x_axis.title = "Project Stage"
            bar.width = chart_w_cm
            bar.height = chart_h_cm

            data_ref = Reference(ws_data, min_col=3, min_row=start_r - 1, max_col=4, max_row=end_r)
            cats_ref = Reference(ws_data, min_col=2, min_row=start_r, max_row=end_r)
            bar.add_data(data_ref, titles_from_data=True)
            bar.set_categories(cats_ref)

            ws_charts.add_chart(bar, f"A{anchor_row}")
            approx_rows_needed = max(18, int(round(chart_h_cm / 0.52)) + 4)
            anchor_row += approx_rows_needed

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

    # --- SIDEBAR: CASCADING FILTERS (LT ONLY, NO GROUP, NO PERIOD) + OK BUTTON ---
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

    # --- SIDEBAR: CHART SCALE SETTINGS FOR DOWNLOAD & DISPLAY ---
    st.sidebar.markdown("---")
    st.sidebar.header("📐 Chart Download Scale")
    chart_width = st.sidebar.slider("Chart Width (px)", min_value=600, max_value=1800, value=1100, step=50)
    chart_height = st.sidebar.slider("Chart Height (px)", min_value=300, max_value=900, value=400, step=20)
    font_scale = st.sidebar.slider("Text & Label Scale", min_value=0.8, max_value=1.6, value=1.0, step=0.05)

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

    kpi_dict = {
        "projects": len(valid_projects_f),
        "sales": len(valid_sales_f),
        "meetings": total_meetings_f,
        "meals": total_meals_f,
        "matched": matched_9_f,
        "non_rel": non_rel_f,
    }

    k1, k2, k3, k4, k5, k6 = st.columns(6)
    k1.metric("Total Projects (LT)", f"{kpi_dict['projects']:,}")
    k2.metric("Participating Sales (LT)", f"{kpi_dict['sales']:,}")
    k3.metric("Total Meetings (LT)", f"{kpi_dict['meetings']:,}")
    k4.metric("Total Meals (LT)", f"{kpi_dict['meals']:,}")
    k5.metric("Matched (9 Stages)", f"{kpi_dict['matched']:,}")
    k6.metric("Non-Relevant", f"{kpi_dict['non_rel']:,}")

    all_rendered_figs: list[tuple[str, object]] = []
    region_chart_data: list[tuple[str, pd.DataFrame]] = []
    sales_chart_data: list[tuple[str, pd.DataFrame]] = []

    # --- SECTION 1: GLOBAL OVERVIEW (LT) ---
    st.markdown("---")
    st.header("🌐 1. Global Overview (LT)")
    overview_df = make_stage_chart_df(df_f)
    fig_global = build_clean_bar_fig(
        overview_df,
        "Global Overview (LT): Meeting & Meal Frequency by Project Stage",
        width=None,
        height=chart_height,
        font_scale=font_scale,
    )
    st.plotly_chart(fig_global, use_container_width=True)
    all_rendered_figs.append(("Global Overview (LT)", fig_global))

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
            fig_reg = build_clean_bar_fig(
                reg_df,
                f"Region (LT): {reg}",
                width=None,
                height=chart_height,
                font_scale=font_scale,
            )
            st.plotly_chart(fig_reg, use_container_width=True)
            all_rendered_figs.append((f"Region (LT): {reg}", fig_reg))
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
            fig_sls = build_clean_bar_fig(
                sls_df,
                f"Sales Member (LT): {sls}",
                width=None,
                height=chart_height,
                font_scale=font_scale,
            )
            st.plotly_chart(fig_sls, use_container_width=True)
            all_rendered_figs.append((f"Sales Member (LT): {sls}", fig_sls))
            sales_chart_data.append((sls, sls_df))

    # --- SUMMARY TABLE & FULL DOWNLOADABLE REPORTS ---
    st.markdown("---")
    st.subheader("📋 Meetings Summary by Sales Member (LT) & Full Report Download")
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

    export_cols = [c for c in df_f.columns if not c.startswith("_")]
    excel_bytes = build_excel_with_charts(
        overview_df=overview_df,
        region_charts=region_chart_data,
        sales_charts=sales_chart_data,
        pivot_sales_df=pivot_sales,
        detail_df=df_f[export_cols],
        export_width=chart_width,
        export_height=chart_height,
    )
    html_report_bytes = build_html_report(
        figures_with_titles=all_rendered_figs,
        kpi_summary=kpi_dict,
        pivot_sales_df=pivot_sales,
        export_width=chart_width,
        export_height=chart_height,
        font_scale=font_scale,
    )

    dl1, dl2 = st.columns(2)
    with dl1:
        st.download_button(
            label="📥 Download Excel Report with Charts (.xlsx)",
            data=excel_bytes,
            file_name="Meeting_Stage_Report_LT_Only.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )
    with dl2:
        st.download_button(
            label="🌐 Download Full Visual Report (.html)",
            data=html_report_bytes,
            file_name="Meeting_Stage_Visual_Report_LT_Only.html",
            mime="text/html",
            use_container_width=True,
        )
else:
    st.info("👈 Please upload both **Activity Detail (.xlsx)** and **DIDW (.xlsx)** in the left sidebar.")
