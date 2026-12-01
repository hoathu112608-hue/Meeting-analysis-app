import io
import re
import zipfile
import xml.etree.ElementTree as ET
import numpy as np
import pandas as pd
import plotly.express as px
from openpyxl.chart import BarChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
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


def loose_key(val) -> str:
    s = norm_text(val)
    if not s:
        return ""
    return re.sub(r"[^A-Z0-9]+", "", s)


def extract_keywords(val) -> set[str]:
    s = norm_text(val)
    if not s:
        return set()
    return {t for t in re.findall(r"[A-Z0-9]{2,}", s) if len(t) >= 2}


def keyword_match_score(act_tokens: set[str], act_pjt_loose: str, rec: dict) -> float:
    didw_tokens = rec["pjt_tokens"]
    didw_pjt_loose = rec["pk_l"]
    score = 0.0

    if act_tokens and didw_tokens:
        overlap = act_tokens & didw_tokens
        if overlap:
            cov_act = len(overlap) / len(act_tokens)
            cov_didw = len(overlap) / len(didw_tokens)
            score += 10.0 * cov_act + 3.0 * cov_didw + len(overlap)

    if act_pjt_loose and didw_pjt_loose:
        if act_pjt_loose == didw_pjt_loose:
            score += 20.0
        elif len(act_pjt_loose) >= 4 and (
            act_pjt_loose in didw_pjt_loose or didw_pjt_loose in act_pjt_loose
        ):
            score += 6.0

    return score


def find_didw_sales_col(df_didw_raw: pd.DataFrame) -> str | None:
    candidate_names = [
        "Sales Member",
        "Sales",
        "Sales Rep",
        "Salesperson",
        "Owner",
        "PIC",
        "Account Manager",
    ]
    col_map = {norm_text(c): c for c in df_didw_raw.columns}
    for cand in candidate_names:
        k = norm_text(cand)
        if k in col_map:
            return col_map[k]
    return None


@st.cache_data(show_spinner="Filtering LT data and matching 9 project stages...")
def process_datasets_lt_only(act_bytes: bytes, didw_bytes: bytes) -> tuple[pd.DataFrame, pd.DataFrame]:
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
    sales_s = (
        df_act["Sales Member"]
        if "Sales Member" in df_act.columns
        else pd.Series("Unassigned", index=df_act.index)
    ).fillna("Unassigned").astype(str)

    cust_keys = cust_s.apply(norm_text).tolist()
    cust_loose = cust_s.apply(loose_key).tolist()
    pjt_loose = pjt_s.apply(loose_key).tolist()
    pjt_tokens_list = pjt_s.apply(extract_keywords).tolist()
    sales_keys = sales_s.apply(norm_text).tolist()
    act_dates = df_act["_act_date"].tolist()

    df_act["Sales Member"] = sales_s
    df_act["Region"] = (
        df_act["Region"]
        if "Region" in df_act.columns
        else pd.Series("Unassigned", index=df_act.index)
    ).fillna("Unassigned").astype(str)
    df_act["Display Project Name"] = df_act["Project Name"].fillna("Non-Relevant").astype(str)

    didw_cust_s = (
        df_didw_raw["Customer Name"]
        if "Customer Name" in df_didw_raw.columns
        else pd.Series("", index=df_didw_raw.index)
    )
    didw_pjt_s = (
        df_didw_raw["Project Name"]
        if "Project Name" in df_didw_raw.columns
        else pd.Series("", index=df_didw_raw.index)
    )
    didw_sales_col = find_didw_sales_col(df_didw_raw)
    didw_sales_s = (
        df_didw_raw[didw_sales_col]
        if didw_sales_col
        else pd.Series("", index=df_didw_raw.index)
    )

    didw_cust_keys = didw_cust_s.apply(norm_text).tolist()
    didw_pjt_keys = didw_pjt_s.apply(norm_text).tolist()
    didw_cust_loose = didw_cust_s.apply(loose_key).tolist()
    didw_pjt_loose = didw_pjt_s.apply(loose_key).tolist()
    didw_pjt_tokens = didw_pjt_s.apply(extract_keywords).tolist()
    didw_sales_keys = didw_sales_s.apply(norm_text).tolist()
    stage_dt_lists = [parse_date_series(df_didw_raw[col]).tolist() for col in plan_cols]

    by_cust = {}
    by_cust_loose = {}
    all_didw_recs = []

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
        first_stage_name, first_stage_date = pts[0][0], pts[0][1]
        last_stage_name, last_stage_date = pts[-1][0], pts[-1][1]

        intervals = []
        for j, (st_name, start_d) in enumerate(pts):
            end_d = pts[j + 1][1] if j + 1 < len(pts) else start_d
            intervals.append((st_name, start_d, end_d))

        ck, pk, sk = didw_cust_keys[i], didw_pjt_keys[i], didw_sales_keys[i]
        ck_l, pk_l = didw_cust_loose[i], didw_pjt_loose[i]
        rec = {
            "ck": ck,
            "ck_l": ck_l,
            "pk": pk,
            "pk_l": pk_l,
            "sk": sk,
            "pjt_tokens": didw_pjt_tokens[i],
            "first_stage": first_stage_name,
            "first_date": first_stage_date,
            "last_stage": last_stage_name,
            "last_date": last_stage_date,
            "intervals": intervals,
        }
        all_didw_recs.append(rec)
        if ck:
            by_cust.setdefault(ck, []).append(rec)
        if ck_l:
            by_cust_loose.setdefault(ck_l, []).append(rec)

    def select_best_by_date_and_sales(act_d, recs, act_sk):
        if not recs:
            return None, None

        def rank_rec(r):
            same_sales = 1 if (act_sk and r["sk"] and act_sk == r["sk"]) else 0
            in_span = 1 if (r["first_date"] <= act_d <= r["last_date"]) else 0
            if act_d < r["first_date"]:
                dist_days = (r["first_date"] - act_d).days
            elif act_d > r["last_date"]:
                dist_days = (act_d - r["last_date"]).days
            else:
                dist_days = 0
            return (-same_sales, -in_span, dist_days)

        best_rec = min(recs, key=rank_rec)

        for st_name, start_d, end_d in best_rec["intervals"]:
            if start_d <= act_d <= end_d:
                return st_name, "Matched: Stage Window"

        if act_d < best_rec["first_date"]:
            return best_rec["first_stage"], "Matched: Pre-Stage (Nearest Project)"

        if act_d > best_rec["last_date"]:
            return best_rec["last_stage"], "Matched: Post-Stage (Latest/Prior Stage)"

        return best_rec["first_stage"], "Matched: Stage Window"

    matched_stages = []
    match_reasons = []

    for act_d, ck, ck_l, pk_l, p_toks, act_sk in zip(
        act_dates, cust_keys, cust_loose, pjt_loose, pjt_tokens_list, sales_keys
    ):
        if pd.isna(act_d):
            matched_stages.append("Non-Relevant")
            match_reasons.append("Non-Relevant: Missing/Invalid Date")
            continue

        cust_recs = []
        if ck and ck in by_cust:
            cust_recs = by_cust[ck]
        elif ck_l and ck_l in by_cust_loose:
            cust_recs = by_cust_loose[ck_l]

        candidates = []
        if cust_recs:
            if p_toks or pk_l:
                scored = [(keyword_match_score(p_toks, pk_l, r), r) for r in cust_recs]
                max_sc = max(sc for sc, _ in scored)
                if max_sc > 0:
                    candidates = [r for sc, r in scored if sc == max_sc]
                else:
                    candidates = cust_recs
            else:
                candidates = cust_recs
        elif p_toks or len(pk_l) >= 4:
            scored_all = [(keyword_match_score(p_toks, pk_l, r), r) for r in all_didw_recs]
            max_sc_all = max((sc for sc, _ in scored_all), default=0.0)
            if max_sc_all >= 3.0:
                candidates = [r for sc, r in scored_all if sc == max_sc_all]

        if not candidates:
            matched_stages.append("Non-Relevant")
            match_reasons.append("Non-Relevant: Unmatched Customer & Project")
            continue

        st_res, rsn_res = select_best_by_date_and_sales(act_d, candidates, act_sk)
        matched_stages.append(st_res)
        match_reasons.append(rsn_res)

    df_act["Project Stage"] = matched_stages
    df_act["Match_Reason"] = match_reasons
    df_act["Match_Status"] = np.where(
        df_act["Project Stage"] == "Non-Relevant", "Non-Relevant", "Relevant (9 Stages)"
    )
    df_act["Clean Date"] = df_act["_act_date"].dt.strftime("%Y-%m-%d").fillna("")

    orig_cols = [c for c in df_act_raw.columns if not str(c).startswith("_")]
    return df_act, df_act_raw[orig_cols].copy()


@st.cache_data(show_spinner="Aggregating filtered report...")
def compute_filtered_report_cached(
    act_bytes: bytes,
    didw_bytes: bytes,
    sales_sel: str,
    region_sel: str,
    project_sel: str,
    start_iso: str,
    end_iso: str,
):
    df_act, _ = process_datasets_lt_only(act_bytes, didw_bytes)
    df_f = df_act
    if sales_sel != "All":
        df_f = df_f[df_f["Sales Member"] == sales_sel]
    if region_sel != "All":
        df_f = df_f[df_f["Region"] == region_sel]
    if project_sel != "All":
        df_f = df_f[df_f["Display Project Name"] == project_sel]

    s_dt = pd.to_datetime(start_iso)
    e_dt = pd.to_datetime(end_iso)
    df_f = df_f[
        (df_f["_act_date"].isna())
        | ((df_f["_act_date"] >= s_dt) & (df_f["_act_date"] <= e_dt))
    ].copy()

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

    kpis = {
        "projects": len(valid_projects_f),
        "sales": len(valid_sales_f),
        "meetings": total_meetings_f,
        "meals": total_meals_f,
        "matched": matched_9_f,
        "non_rel": non_rel_f,
    }

    full_idx = pd.MultiIndex.from_product(
        [ALL_STAGES, ["Meeting", "Meal"]],
        names=["Project Stage", "Activity_Category"],
    )

    def to_chart_df(sub: pd.DataFrame) -> pd.DataFrame:
        grp = sub.groupby(["Project Stage", "Activity_Category"]).size()
        return grp.reindex(full_idx, fill_value=0).reset_index(name="Count")

    overview_df = to_chart_df(df_f)

    regions_to_show = sorted([r for r in df_f["Region"].unique() if str(r).strip() != ""])
    region_pairs = []
    if len(regions_to_show) > 0:
        reg_grp = df_f.groupby(["Region", "Project Stage", "Activity_Category"]).size()
        reg_full = pd.MultiIndex.from_product(
            [regions_to_show, ALL_STAGES, ["Meeting", "Meal"]],
            names=["Region", "Project Stage", "Activity_Category"],
        )
        reg_all = reg_grp.reindex(reg_full, fill_value=0).reset_index(name="Count")
        for reg in regions_to_show:
            region_pairs.append(
                (
                    reg,
                    reg_all[reg_all["Region"] == reg][
                        ["Project Stage", "Activity_Category", "Count"]
                    ].copy(),
                )
            )

    sales_to_show = sorted([s for s in df_f["Sales Member"].unique() if str(s).strip() != ""])
    sales_pairs = []
    if len(sales_to_show) > 0:
        sls_grp = df_f.groupby(["Sales Member", "Project Stage", "Activity_Category"]).size()
        sls_full = pd.MultiIndex.from_product(
            [sales_to_show, ALL_STAGES, ["Meeting", "Meal"]],
            names=["Sales Member", "Project Stage", "Activity_Category"],
        )
        sls_all = sls_grp.reindex(sls_full, fill_value=0).reset_index(name="Count")
        for sls in sales_to_show:
            sales_pairs.append(
                (
                    sls,
                    sls_all[sls_all["Sales Member"] == sls][
                        ["Project Stage", "Activity_Category", "Count"]
                    ].copy(),
                )
            )

    preferred_cols = [
        "Clean Date",
        "Sales Member",
        "Region",
        "Customer.",
        "Project Name",
        "Type",
        "Activity_Category",
        "Project Stage",
        "Match_Status",
        "Match_Reason",
    ]
    extra_cols = [
        c
        for c in df_f.columns
        if not c.startswith("_") and c not in preferred_cols and c != "Display Project Name"
    ]
    raw_table_cols = [c for c in preferred_cols if c in df_f.columns] + extra_cols
    raw_detail_df = df_f[raw_table_cols].copy()

    return kpis, overview_df, region_pairs, sales_pairs, raw_detail_df


def stage_pivot_df(chart_df: pd.DataFrame, stage_col_name: str = "Assigned_Stage") -> pd.DataFrame:
    piv = (
        chart_df.pivot(index="Project Stage", columns="Activity_Category", values="Count")
        .reindex(ALL_STAGES)
        .fillna(0)
        .astype(int)
    )
    for c_name in ["Meeting", "Meal"]:
        if c_name not in piv.columns:
            piv[c_name] = 0
    piv = piv[["Meeting", "Meal"]].copy()
    piv["Total"] = piv["Meeting"] + piv["Meal"]
    piv = piv.reset_index()
    piv.rename(columns={"Project Stage": stage_col_name}, inplace=True)
    return piv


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
        color_discrete_map={"Meeting": "#1D4ED8", "Meal": "#DC2626"},
        title=title,
    )
    fig.update_traces(
        textposition="outside",
        textfont=dict(size=11, color="#0F172A"),
        marker_line_width=0.6,
        marker_line_color="#FFFFFF",
        cliponaxis=False,
    )
    max_y = int(chart_df["Count"].max()) if not chart_df.empty else 0
    y_upper = max(10, int(np.ceil(max_y * 1.22)))
    fig.update_layout(
        template="plotly_white",
        plot_bgcolor="#FFFFFF",
        paper_bgcolor="#FFFFFF",
        font=dict(family="Inter, Arial, sans-serif", size=12, color="#1E293B"),
        title=dict(text=title, font=dict(size=15, color="#0F172A"), x=0.0, xanchor="left"),
        xaxis=dict(
            title=dict(text="Project Stage", font=dict(size=12, color="#334155")),
            tickfont=dict(size=11, color="#1E293B"),
            tickangle=-15,
            showgrid=False,
            showline=True,
            linecolor="#CBD5E1",
        ),
        yaxis=dict(
            title=dict(text="Count", font=dict(size=12, color="#334155")),
            tickfont=dict(size=11, color="#475569"),
            range=[0, y_upper],
            showgrid=True,
            gridcolor="#F1F5F9",
            zeroline=True,
            zerolinecolor="#94A3B8",
        ),
        legend=dict(
            title=dict(text="Activity", font=dict(size=12, color="#334155")),
            orientation="h",
            yanchor="bottom",
            y=1.03,
            xanchor="right",
            x=1.0,
        ),
        height=height,
        margin=dict(t=72, b=50, l=54, r=24),
        bargap=0.24,
        bargroupgap=0.1,
    )
    return fig


def sidebar_cascading_select(label: str, options_without_all: list[str], key: str) -> str:
    opts = ["All"] + sorted(options_without_all)
    current = st.session_state.get(key, "All")
    idx = opts.index(current) if current in opts else 0
    return st.sidebar.selectbox(label, opts, index=idx, key=key)


def style_summary_table(ws, start_row: int, df_tbl: pd.DataFrame):
    header_fill = PatternFill(start_color="1E3A8A", end_color="1E3A8A", fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    zebra_fill = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")
    total_fill = PatternFill(start_color="E2E8F0", end_color="E2E8F0", fill_type="solid")
    body_font = Font(name="Calibri", size=11, color="0F172A")
    total_font = Font(name="Calibri", size=11, bold=True, color="0F172A")

    thin_side = Side(border_style="thin", color="CBD5E1")
    top_bottom_heavy = Side(border_style="medium", color="1E3A8A")
    cell_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
    total_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=top_bottom_heavy)

    for c_idx, col_name in enumerate(df_tbl.columns, start=1):
        cell = ws.cell(row=start_row, column=c_idx, value=col_name)
        cell.fill = header_fill
        cell.font = header_font
        cell.border = cell_border
        cell.alignment = Alignment(horizontal="left" if c_idx == 1 else "right", vertical="center")
    ws.row_dimensions[start_row].height = 24

    for r_offset, row in enumerate(df_tbl.itertuples(index=False), start=1):
        r_idx = start_row + r_offset
        ws.row_dimensions[r_idx].height = 20
        is_zebra = r_offset % 2 == 0
        for c_idx, val in enumerate(row, start=1):
            cell = ws.cell(row=r_idx, column=c_idx, value=val)
            cell.font = body_font
            cell.border = cell_border
            if is_zebra:
                cell.fill = zebra_fill
            if c_idx == 1:
                cell.alignment = Alignment(horizontal="left", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="right", vertical="center")
                cell.number_format = "#,##0"

    tot_row = start_row + len(df_tbl) + 1
    ws.row_dimensions[tot_row].height = 22
    c1 = ws.cell(row=tot_row, column=1, value="Total")
    c1.font = total_font
    c1.fill = total_fill
    c1.border = total_border
    c1.alignment = Alignment(horizontal="left", vertical="center")

    for c_idx in range(2, len(df_tbl.columns) + 1):
        col_let = get_column_letter(c_idx)
        cell = ws.cell(
            row=tot_row,
            column=c_idx,
            value=f"=SUM({col_let}{start_row + 1}:{col_let}{start_row + len(df_tbl)})",
        )
        cell.font = total_font
        cell.fill = total_fill
        cell.border = total_border
        cell.alignment = Alignment(horizontal="right", vertical="center")
        cell.number_format = "#,##0"

    return tot_row


def add_clean_barchart_to_sheet(
    ws,
    title: str,
    cat_col: int,
    cat_start_row: int,
    cat_end_row: int,
    val_start_col: int,
    val_end_col: int,
    val_start_row: int,
    val_end_row: int,
    anchor_cell: str,
    width_cm: float = 38.0,
    height_cm: float = 17.5,
):
    chart = BarChart()
    chart.type = "col"
    chart.style = 2
    chart.grouping = "clustered"
    chart.overlap = -20
    chart.gapWidth = 110
    chart.title = title
    chart.y_axis.title = "Count"
    chart.x_axis.title = "Project Stage"
    chart.width = width_cm
    chart.height = height_cm

    chart.x_axis.delete = False
    chart.y_axis.delete = False
    chart.x_axis.majorGridlines = None
    chart.y_axis.majorGridlines = None
    chart.x_axis.tickLblPos = "low"
    chart.y_axis.tickLblPos = "nextTo"

    chart.legend.position = "b"
    chart.legend.overlay = False

    chart.dataLabels = DataLabelList()
    chart.dataLabels.showVal = True
    chart.dataLabels.showCatName = False
    chart.dataLabels.showSerName = False
    chart.dataLabels.showPercent = False
    chart.dataLabels.showLegendKey = False

    data_ref = Reference(
        ws,
        min_col=val_start_col,
        min_row=val_start_row,
        max_col=val_end_col,
        max_row=val_end_row,
    )
    cats_ref = Reference(
        ws,
        min_col=cat_col,
        min_row=cat_start_row,
        max_row=cat_end_row,
    )
    chart.add_data(data_ref, titles_from_data=True)
    chart.set_categories(cats_ref)

    if len(chart.series) >= 1:
        chart.series[0].graphicalProperties.solidFill = "1D4ED8"
        chart.series[0].graphicalProperties.line.solidFill = "FFFFFF"
    if len(chart.series) >= 2:
        chart.series[1].graphicalProperties.solidFill = "DC2626"
        chart.series[1].graphicalProperties.line.solidFill = "FFFFFF"

    ws.add_chart(chart, anchor_cell)


def auto_fit_columns(ws, max_col_index: int = 4):
    for c_idx in range(1, max_col_index + 1):
        col_letter = get_column_letter(c_idx)
        max_len = 0
        for row in ws.iter_rows(min_col=c_idx, max_col=c_idx, values_only=True):
            val = row[0]
            if val is not None and not str(val).startswith("="):
                max_len = max(max_len, len(str(val)))
        current_w = ws.column_dimensions[col_letter].width or 12
        ws.column_dimensions[col_letter].width = max(current_w, min(36, max_len + 5))


@st.cache_data(show_spinner="Building Excel report...")
def build_report_excel_cached(
    act_bytes: bytes,
    didw_bytes: bytes,
    sales_sel: str,
    region_sel: str,
    project_sel: str,
    start_iso: str,
    end_iso: str,
) -> bytes:
    _, df_orig_lt = process_datasets_lt_only(act_bytes, didw_bytes)
    kpis, overview_df, region_pairs, sales_pairs, filtered_details_df = compute_filtered_report_cached(
        act_bytes, didw_bytes, sales_sel, region_sel, project_sel, start_iso, end_iso
    )

    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        filtered_details_df.to_excel(writer, sheet_name="Filtered Details", index=False)
        df_orig_lt.to_excel(writer, sheet_name="Original Raw Data", index=False)

        wb = writer.book

        ws_glob = wb.create_sheet(title="Global Summary")
        ws_glob.views.sheetView[0].showGridLines = True

        kpi_df = pd.DataFrame(
            [
                {"Metric": "Total Projects (LT)", "Value": kpis["projects"]},
                {"Metric": "Participating Sales (LT)", "Value": kpis["sales"]},
                {"Metric": "Total Meetings (LT)", "Value": kpis["meetings"]},
                {"Metric": "Total Meals (LT)", "Value": kpis["meals"]},
                {"Metric": "Matched (9 Stages)", "Value": kpis["matched"]},
                {"Metric": "Non-Relevant", "Value": kpis["non_rel"]},
            ]
        )
        hdr_fill = PatternFill(start_color="1E3A8A", end_color="1E3A8A", fill_type="solid")
        hdr_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
        bdr = Border(
            left=Side(border_style="thin", color="CBD5E1"),
            right=Side(border_style="thin", color="CBD5E1"),
            top=Side(border_style="thin", color="CBD5E1"),
            bottom=Side(border_style="thin", color="CBD5E1"),
        )
        ws_glob.cell(row=1, column=1, value="KPI Summary (LT)").fill = hdr_fill
        ws_glob.cell(row=1, column=1).font = hdr_font
        ws_glob.cell(row=1, column=1).border = bdr
        ws_glob.cell(row=1, column=2, value="Count").fill = hdr_fill
        ws_glob.cell(row=1, column=2).font = hdr_font
        ws_glob.cell(row=1, column=2).border = bdr
        ws_glob.cell(row=1, column=2).alignment = Alignment(horizontal="right", vertical="center")

        for idx_k, r_k in enumerate(kpi_df.itertuples(index=False), start=2):
            c_m = ws_glob.cell(row=idx_k, column=1, value=r_k.Metric)
            c_m.font = Font(name="Calibri", size=11, color="0F172A")
            c_m.border = bdr
            c_v = ws_glob.cell(row=idx_k, column=2, value=int(r_k.Value))
            c_v.font = Font(name="Calibri", size=11, bold=True, color="0F172A")
            c_v.border = bdr
            c_v.alignment = Alignment(horizontal="right", vertical="center")
            c_v.number_format = "#,##0"

        glob_tbl_start = len(kpi_df) + 3
        glob_tbl = stage_pivot_df(overview_df, "Assigned_Stage")
        style_summary_table(ws_glob, start_row=glob_tbl_start, df_tbl=glob_tbl)
        add_clean_barchart_to_sheet(
            ws=ws_glob,
            title="Global Overview (LT): Meeting & Meal by Project Stage",
            cat_col=1,
            cat_start_row=glob_tbl_start + 1,
            cat_end_row=glob_tbl_start + len(glob_tbl),
            val_start_col=2,
            val_end_col=3,
            val_start_row=glob_tbl_start,
            val_end_row=glob_tbl_start + len(glob_tbl),
            anchor_cell="F2",
            width_cm=38.0,
            height_cm=18.5,
        )
        auto_fit_columns(ws_glob, max_col_index=4)

        ws_reg = wb.create_sheet(title="Region Breakdown")
        ws_reg.views.sheetView[0].showGridLines = True
        curr_row = 1
        for reg_name, rdf in region_pairs:
            sec_cell = ws_reg.cell(row=curr_row, column=1, value=f"Region (LT): {reg_name}")
            sec_cell.font = Font(name="Calibri", size=12, bold=True, color="1E3A8A")
            ws_reg.row_dimensions[curr_row].height = 24
            tbl_start = curr_row + 1
            rtbl = stage_pivot_df(rdf, "Assigned_Stage")
            tot_r = style_summary_table(ws_reg, start_row=tbl_start, df_tbl=rtbl)
            tbl_end = tbl_start + len(rtbl)
            add_clean_barchart_to_sheet(
                ws=ws_reg,
                title=f"Region (LT): {reg_name}",
                cat_col=1,
                cat_start_row=tbl_start + 1,
                cat_end_row=tbl_end,
                val_start_col=2,
                val_end_col=3,
                val_start_row=tbl_start,
                val_end_row=tbl_end,
                anchor_cell=f"F{curr_row}",
                width_cm=38.0,
                height_cm=17.0,
            )
            curr_row = max(tot_r + 3, curr_row + 35)
        auto_fit_columns(ws_reg, max_col_index=4)

        ws_sls = wb.create_sheet(title="Sales Breakdown")
        ws_sls.views.sheetView[0].showGridLines = True
        curr_row = 1
        for sls_name, sdf in sales_pairs:
            sec_cell = ws_sls.cell(row=curr_row, column=1, value=f"Sales Member (LT): {sls_name}")
            sec_cell.font = Font(name="Calibri", size=12, bold=True, color="1E3A8A")
            ws_sls.row_dimensions[curr_row].height = 24
            tbl_start = curr_row + 1
            stbl = stage_pivot_df(sdf, "Assigned_Stage")
            tot_r = style_summary_table(ws_sls, start_row=tbl_start, df_tbl=stbl)
            tbl_end = tbl_start + len(stbl)
            add_clean_barchart_to_sheet(
                ws=ws_sls,
                title=f"Sales Member (LT): {sls_name}",
                cat_col=1,
                cat_start_row=tbl_start + 1,
                cat_end_row=tbl_end,
                val_start_col=2,
                val_end_col=3,
                val_start_row=tbl_start,
                val_end_row=tbl_end,
                anchor_cell=f"F{curr_row}",
                width_cm=38.0,
                height_cm=17.0,
            )
            curr_row = max(tot_r + 3, curr_row + 35)
        auto_fit_columns(ws_sls, max_col_index=4)

        desired_order = [
            "Global Summary",
            "Region Breakdown",
            "Sales Breakdown",
            "Filtered Details",
            "Original Raw Data",
        ]
        wb._sheets = [wb[s] for s in desired_order if s in wb.sheetnames]

    return buf.getvalue()


# --- SIDEBAR: INPUT RAW DATA ---
st.sidebar.header("📂 Input Raw Data")
act_file = st.sidebar.file_uploader("Upload Activity Detail (.xlsx)", type=["xlsx"])
didw_file = st.sidebar.file_uploader("Upload DIDW (.xlsx)", type=["xlsx"])

if act_file and didw_file:
    act_bytes = act_file.getvalue()
    didw_bytes = didw_file.getvalue()
    file_sig = (len(act_bytes), hash(act_bytes), len(didw_bytes), hash(didw_bytes))

    try:
        df_act, _ = process_datasets_lt_only(act_bytes, didw_bytes)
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
        "start_iso": sel_start.isoformat(),
        "end_iso": sel_end.isoformat(),
    }

    if (
        "applied_filters" not in st.session_state
        or st.session_state.get("applied_file_sig") != file_sig
        or ok_clicked
    ):
        st.session_state["applied_filters"] = current_selection
        st.session_state["applied_file_sig"] = file_sig

    applied = st.session_state["applied_filters"]

    kpis, overview_df, region_chart_data, sales_chart_data, raw_detail_df = compute_filtered_report_cached(
        act_bytes=act_bytes,
        didw_bytes=didw_bytes,
        sales_sel=applied["sales"],
        region_sel=applied["region"],
        project_sel=applied["project"],
        start_iso=applied["start_iso"],
        end_iso=applied["end_iso"],
    )

    # --- SUMMARY KPIs (LT ONLY) ---
    st.markdown("---")
    st.subheader("📌 LT Overview Summary")
    k1, k2, k3, k4, k5, k6 = st.columns(6)
    k1.metric("Total Projects (LT)", f"{kpis['projects']:,}")
    k2.metric("Participating Sales (LT)", f"{kpis['sales']:,}")
    k3.metric("Total Meetings (LT)", f"{kpis['meetings']:,}")
    k4.metric("Total Meals (LT)", f"{kpis['meals']:,}")
    k5.metric("Matched (9 Stages)", f"{kpis['matched']:,}")
    k6.metric("Non-Relevant", f"{kpis['non_rel']:,}")

    # --- SECTION 1: GLOBAL OVERVIEW (LT) ---
    st.markdown("---")
    st.header("🌐 1. Global Overview (LT)")
    st.plotly_chart(
        build_app_bar_fig(
            overview_df,
            "Global Overview (LT): Meeting & Meal Frequency by Project Stage",
            height=410,
        ),
        use_container_width=True,
    )

    # --- SECTION 2: BY REGION (LT) ---
    st.markdown("---")
    st.header("🌍 2. Frequency by Region (LT)")
    if not region_chart_data:
        st.info("No LT Region data matches the current filter.")
    else:
        for reg, reg_df in region_chart_data:
            st.plotly_chart(
                build_app_bar_fig(reg_df, f"Region (LT): {reg}", height=360),
                use_container_width=True,
            )

    # --- SECTION 3: BY SALES MEMBER (LT) ---
    st.markdown("---")
    st.header("👤 3. Frequency by Sales Member (LT)")
    if not sales_chart_data:
        st.info("No LT Sales Member data matches the current filter.")
    else:
        for sls, sls_df in sales_chart_data:
            st.plotly_chart(
                build_app_bar_fig(sls_df, f"Sales Member (LT): {sls}", height=360),
                use_container_width=True,
            )

    # --- RAW / DETAIL DATA TABLE & EXCEL DOWNLOAD ---
    st.markdown("---")
    st.subheader("📋 Raw / Detail Data (LT) & Excel Download")
    st.caption(f"Showing {len(raw_detail_df):,} underlying records counted in the charts above.")
    st.dataframe(raw_detail_df, use_container_width=True, height=420)

    excel_bytes = build_report_excel_cached(
        act_bytes=act_bytes,
        didw_bytes=didw_bytes,
        sales_sel=applied["sales"],
        region_sel=applied["region"],
        project_sel=applied["project"],
        start_iso=applied["start_iso"],
        end_iso=applied["end_iso"],
    )

    report_filename = (
        f"Meeting_Stage_Report_LT_{applied['start_iso']}_to_{applied['end_iso']}.xlsx"
    )
    st.download_button(
        label="📥 Download Excel Report (.xlsx)",
        data=excel_bytes,
        file_name=report_filename,
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
else:
    st.info("👈 Please upload both **Activity Detail (.xlsx)** and **DIDW (.xlsx)** in the left sidebar.")
