import io
import os
import re
import xml.etree.ElementTree as ET
import zipfile
import openpyxl
from openpyxl.chart import BarChart, Reference
from openpyxl.utils.dataframe import dataframe_to_rows
import pandas as pd
import plotly.express as px
import streamlit as st

st.set_page_config(
    page_title="Meeting Analysis App",
    layout="wide",
    initial_sidebar_state="expanded",
)

st.title("📊 Meeting Analysis App")
st.markdown(
    "Management and tracking application for sales meeting & meal frequency by"
    " project stage (Division: LT)"
)

STAGES = [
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
STAGE_COLS_DIDW = [
    "Chance.1",
    "Get Design info.1",
    "Design In.1",
    "1st quotation.1",
    "Approval Sample.1",
    "Final Quotation.1",
    "Reliability Approval.1",
    "Design Win.1",
    "PO.1",
]


def _norm(val) -> str:
  if val is None or isinstance(
      val, (list, tuple, dict, pd.Series, pd.DataFrame)
  ):
    return ""
  try:
    if pd.isna(val):
      return ""
  except Exception:
    pass
  s = str(val).strip().lower()
  if s in ("nan", "none", "nat", ""):
    return ""
  return re.sub(r"\s+", " ", s)


def _dedup_columns(cols) -> list:
  seen = {}
  result = []
  for c in cols:
    base = str(c).strip(".").strip()
    if not base:
      base = "Unnamed"
    if base not in seen:
      seen[base] = 0
      result.append(base)
    else:
      seen[base] += 1
      result.append(f"{base}.{seen[base]}")
  return result


def _as_series(col_obj) -> pd.Series:
  if isinstance(col_obj, pd.Series):
    return col_obj
  if isinstance(col_obj, pd.DataFrame):
    if col_obj.shape[1] == 1:
      return col_obj.iloc[:, 0]
    best_idx = 0
    best_cnt = -1
    for i in range(col_obj.shape[1]):
      cnt = int(col_obj.iloc[:, i].notna().sum())
      if cnt > best_cnt:
        best_cnt = cnt
        best_idx = i
    return col_obj.iloc[:, best_idx]
  return pd.Series(col_obj)


def _parse_dates_series(series) -> pd.Series:
  s = _as_series(series)
  if s.empty:
    return pd.to_datetime(s, errors="coerce")

  parsed = pd.to_datetime(s, errors="coerce")

  missing_mask = parsed.isna() & s.notna()
  if missing_mask.any():
    str_vals = (
        s[missing_mask]
        .astype(str)
        .str.strip()
        .replace({"": None, "nan": None, "NaT": None, "-": None})
    )
    for fmt in (
        "%Y.%m.%d",
        "%Y/%m/%d",
        "%Y-%m-%d",
        "%d.%m.%Y",
        "%d/%m/%Y",
        "%d-%m-%Y",
        "%Y%m%d",
    ):
      still_na = parsed[missing_mask].isna()
      if not still_na.any():
        break
      try_fmt = pd.to_datetime(
          str_vals[still_na], format=fmt, errors="coerce"
      )
      parsed.loc[try_fmt.dropna().index] = try_fmt.dropna()

    still_na = parsed[missing_mask].isna()
    if still_na.any():
      try_dayfirst = pd.to_datetime(
          str_vals[still_na], dayfirst=True, errors="coerce"
      )
      parsed.loc[try_dayfirst.dropna().index] = try_dayfirst.dropna()

  still_na_all = parsed.isna() & s.notna()
  if still_na_all.any():
    s_num = pd.to_numeric(s[still_na_all], errors="coerce")
    valid_serial = s_num.notna() & (s_num >= 20000) & (s_num <= 60000)
    if valid_serial.any():
      parsed.loc[s_num[valid_serial].index] = pd.to_datetime(
          s_num[valid_serial],
          unit="D",
          origin="1899-12-30",
          errors="coerce",
      )

  return pd.to_datetime(parsed, errors="coerce").dt.normalize()


def _col_ref_to_idx(cell_ref: str) -> int:
  letters = "".join(ch for ch in cell_ref if ch.isalpha()).upper()
  idx = 0
  for ch in letters:
    idx = idx * 26 + (ord(ch) - ord("A") + 1)
  return max(0, idx - 1)


def _read_xlsx_zip_raw(raw_bytes: bytes) -> pd.DataFrame:
  with zipfile.ZipFile(io.BytesIO(raw_bytes), "r") as zf:
    names = zf.namelist()
    sheet_files = sorted(
        [
            n
            for n in names
            if n.startswith("xl/worksheets/sheet") and n.endswith(".xml")
        ],
        key=lambda x: x,
    )
    if not sheet_files:
      raise ValueError("Không tìm thấy sheet XML nào trong file ZIP")

    shared_strings = []
    if "xl/sharedStrings.xml" in names:
      ss_root = ET.fromstring(zf.read("xl/sharedStrings.xml"))
      for si in ss_root.iter():
        if si.tag.endswith("}si"):
          texts = [t.text or "" for t in si.iter() if t.tag.endswith("}t")]
          shared_strings.append("".join(texts))

    best_df = None
    best_cells = 0

    known_tokens = {
        "sales member",
        "project name",
        "customer name",
        "customer",
        "sector",
        "div",
        "type",
        "date",
        "region",
        "chance",
        "chance.1",
        "get design info",
        "get design info.1",
        "design in",
        "design in.1",
        "1st quotation",
        "1st quotation.1",
        "approval sample",
        "approval sample.1",
        "final quotation",
        "final quotation.1",
        "reliability approval",
        "reliability approval.1",
        "design win",
        "design win.1",
        "po",
        "po.1",
    }

    for sf in sheet_files:
      root = ET.fromstring(zf.read(sf))
      parsed_rows = []
      max_col = 0

      for row_el in root.iter():
        if not row_el.tag.endswith("}row"):
          continue
        row_map = {}
        for c_el in row_el:
          if not c_el.tag.endswith("}c"):
            continue
          c_type = c_el.attrib.get("t", "")
          c_ref = c_el.attrib.get("r", "")
          col_idx = _col_ref_to_idx(c_ref) if c_ref else len(row_map)

          val = None
          if c_type == "inlineStr":
            texts = [t.text or "" for t in c_el.iter() if t.tag.endswith("}t")]
            val = "".join(texts)
          else:
            v_el = next((ch for ch in c_el if ch.tag.endswith("}v")), None)
            if v_el is not None and v_el.text is not None:
              raw_v = v_el.text.strip()
              if c_type == "s":
                try:
                  s_idx = int(raw_v)
                  val = (
                      shared_strings[s_idx]
                      if 0 <= s_idx < len(shared_strings)
                      else raw_v
                  )
                except ValueError:
                  val = raw_v
              elif c_type == "b":
                val = raw_v == "1"
              else:
                val = raw_v

          if val is not None:
            row_map[col_idx] = val
            if col_idx + 1 > max_col:
              max_col = col_idx + 1

        if row_map:
          parsed_rows.append(row_map)

      if len(parsed_rows) < 2 or max_col == 0:
        continue

      dense_rows = [
          [r.get(i, None) for i in range(max_col)] for r in parsed_rows
      ]

      header_idx = 0
      best_score = -1
      for idx_r, r_vals in enumerate(dense_rows[:15]):
        non_empty = [
            x for x in r_vals if x is not None and str(x).strip() != ""
        ]
        token_hits = sum(1 for x in non_empty if _norm(x) in known_tokens)
        score = token_hits * 200 + len(non_empty)
        if score > best_score and len(non_empty) >= 2:
          best_score = score
          header_idx = idx_r

      raw_headers = dense_rows[header_idx]
      headers = _dedup_columns([
          (
              str(h).strip()
              if h is not None and str(h).strip() != ""
              else f"Col_{i}"
          )
          for i, h in enumerate(raw_headers)
      ])
      data_rows = dense_rows[header_idx + 1 :]
      df = pd.DataFrame(data_rows, columns=headers).dropna(how="all")

      non_empty_cells = int(df.notna().sum().sum())
      if non_empty_cells > best_cells:
        best_cells = non_empty_cells
        best_df = df

    if best_df is None or best_df.empty:
      raise ValueError("Không trích xuất được dữ liệu từ sheet XML")
    return best_df


def _to_bytes(file_source) -> bytes:
  if isinstance(file_source, bytes):
    return file_source
  if isinstance(file_source, str):
    if not os.path.exists(file_source):
      raise FileNotFoundError(f"Không tìm thấy file: {file_source}")
    with open(file_source, "rb") as f:
      return f.read()
  return file_source.getvalue()


@st.cache_data(show_spinner=False)
def read_excel_from_bytes(raw_bytes: bytes) -> pd.DataFrame:
  try:
    df = pd.read_excel(io.BytesIO(raw_bytes), engine="openpyxl")
    if isinstance(df, pd.DataFrame) and not df.dropna(how="all").empty:
      return df
  except Exception:
    pass

  try:
    df = pd.read_excel(io.BytesIO(raw_bytes), engine="calamine")
    if isinstance(df, pd.DataFrame) and not df.dropna(how="all").empty:
      return df
  except Exception:
    pass

  if zipfile.is_zipfile(io.BytesIO(raw_bytes)):
    return _read_xlsx_zip_raw(raw_bytes)

  for eng in ("xlrd", "pyxlsb"):
    try:
      return pd.read_excel(io.BytesIO(raw_bytes), engine=eng)
    except Exception:
      continue

  try:
    tables = pd.read_html(io.BytesIO(raw_bytes))
    if tables:
      return max(tables, key=lambda t: t.shape[0] * t.shape[1])
  except Exception:
    pass

  for enc in ("utf-8-sig", "utf-8", "cp949", "euc-kr", "cp1252", "latin1"):
    for sep in ("\t", ",", ";", "|"):
      try:
        df = pd.read_csv(
            io.BytesIO(raw_bytes), encoding=enc, sep=sep, engine="python"
        )
        if df.shape[1] > 1:
          return df
      except Exception:
        continue

  raise ValueError(
      "Excel file format cannot be determined, you must specify an engine"
      " manually."
  )


def _resolve_stage_cols(df_didw: pd.DataFrame) -> list:
  resolved = []
  cols = list(df_didw.columns)
  cols_norm_map = {_norm(c): c for c in cols}

  for idx, stage in enumerate(STAGES):
    preferred_col = STAGE_COLS_DIDW[idx]
    if (
        preferred_col in df_didw.columns
        and not _parse_dates_series(df_didw[preferred_col]).dropna().empty
    ):
      resolved.append(preferred_col)
      continue

    stage_norm = _norm(stage)
    candidates = [c for c in cols if stage_norm and stage_norm in _norm(c)]
    valid_candidates = [
        c
        for c in candidates
        if not _parse_dates_series(df_didw[c]).dropna().empty
    ]

    if valid_candidates:
      valid_candidates.sort(
          key=lambda c: (
              0
              if _norm(c) == f"{stage_norm}.1"
              else (1 if ".1" in _norm(c) else 2),
              len(str(c)),
          )
      )
      resolved.append(valid_candidates[0])
    elif preferred_col in df_didw.columns:
      resolved.append(preferred_col)
    elif f"{stage_norm}.1" in cols_norm_map:
      resolved.append(cols_norm_map[f"{stage_norm}.1"])
    else:
      resolved.append(None)

  return resolved


def _find_col(df: pd.DataFrame, candidates: list):
  cols_norm = {_norm(c): c for c in df.columns}
  for cand in candidates:
    cn = _norm(cand)
    if cn in cols_norm:
      return cols_norm[cn]
  for cand in candidates:
    cn = _norm(cand)
    for col_n, orig_c in cols_norm.items():
      if cn and cn in col_n:
        return orig_c
  return None


@st.cache_data(show_spinner=False)
def process_data(act_bytes: bytes, didw_bytes: bytes):
  df_act = read_excel_from_bytes(act_bytes)
  df_didw = read_excel_from_bytes(didw_bytes)

  df_act.columns = _dedup_columns(df_act.columns)
  df_didw.columns = _dedup_columns(df_didw.columns)

  act_sector_col = _find_col(df_act, ["Sector", "Div", "Division"])
  if act_sector_col:
    s_col = _as_series(df_act[act_sector_col])
    df_act = df_act[s_col.astype(str).str.upper().str.strip() == "LT"]

  didw_sector_col = _find_col(df_didw, ["Sector", "Div", "Division"])
  if didw_sector_col:
    s_col_d = _as_series(df_didw[didw_sector_col])
    df_didw = df_didw[
        s_col_d.astype(str).str.upper().str.contains("LT", na=False)
    ]

  act_type_col = _find_col(df_act, ["Type", "Activity Type"])
  act_date_col = _find_col(df_act, ["Date", "Activity Date"])

  meeting_types = ["meeting", "meeting(on-line)", "meeting online"]
  meal_types = ["meal"]
  valid_types = meeting_types + meal_types

  type_col = _as_series(df_act[act_type_col])
  df_act_clean = df_act[
      type_col.astype(str).str.lower().str.strip().isin(valid_types)
  ].copy()
  df_act_clean["Date"] = _parse_dates_series(df_act_clean[act_date_col])

  def get_act_category(t):
    t_str = _norm(t)
    if t_str in meal_types:
      return "Meal"
    return "Meeting"

  df_act_clean["Activity_Category"] = _as_series(
      df_act_clean[act_type_col]
  ).apply(get_act_category)

  resolved_stage_cols = _resolve_stage_cols(df_didw)
  for col in resolved_stage_cols:
    if col and col in df_didw.columns:
      df_didw[col] = _parse_dates_series(df_didw[col])

  didw_sales_col = _find_col(df_didw, ["Sales Member", "Sales"])
  didw_pjt_col = _find_col(df_didw, ["Project Name", "Project"])
  didw_cust_col = _find_col(df_didw, ["Customer Name", "Customer"])

  act_sales_col = _find_col(df_act_clean, ["Sales Member", "Sales"])
  act_pjt_col = _find_col(df_act_clean, ["Project Name", "Project"])
  act_cust_col = _find_col(df_act_clean, ["Customer", "Customer Name"])

  didw_pjt_dict = {}
  didw_cust_dict = {}

  for _, didw_row in df_didw.iterrows():
    sales = _norm(didw_row.get(didw_sales_col)) if didw_sales_col else ""
    pjt = _norm(didw_row.get(didw_pjt_col)) if didw_pjt_col else ""
    cust = _norm(didw_row.get(didw_cust_col)) if didw_cust_col else ""

    stages_dates = []
    for s_name, col in zip(STAGES, resolved_stage_cols):
      if not col:
        continue
      d = didw_row.get(col)
      if pd.notna(d):
        stages_dates.append((s_name, pd.to_datetime(d).normalize()))

    if not stages_dates:
      continue

    stages_dates.sort(key=lambda x: x[1])
    dedup_stages = {}
    for s_name, s_date in stages_dates:
      dedup_stages[s_date] = s_name
    ordered_stages = sorted(dedup_stages.items(), key=lambda x: x[0])
    ordered_stages = [(s_name, d) for d, s_name in ordered_stages]

    item = {"stages": ordered_stages}
    if sales and pjt and (sales, pjt) not in didw_pjt_dict:
      didw_pjt_dict[(sales, pjt)] = item
    if sales and cust and (sales, cust) not in didw_cust_dict:
      didw_cust_dict[(sales, cust)] = item

  assigned_stages = []
  for _, act_row in df_act_clean.iterrows():
    sales = _norm(act_row.get(act_sales_col)) if act_sales_col else ""
    pjt = _norm(act_row.get(act_pjt_col)) if act_pjt_col else ""
    cust = _norm(act_row.get(act_cust_col)) if act_cust_col else ""
    act_date = act_row["Date"]

    assigned_stage = "Non-Relevant"

    if pd.notna(act_date):
      matched_item = None
      if sales and pjt:
        matched_item = didw_pjt_dict.get((sales, pjt))
      if not matched_item and sales and cust:
        matched_item = didw_cust_dict.get((sales, cust))

      if matched_item:
        dates = matched_item["stages"]
        for i in range(len(dates)):
          s_name, s_date = dates[i]
          next_date = dates[i + 1][1] if i + 1 < len(dates) else None

          if s_date <= act_date:
            if next_date is None or act_date < next_date:
              assigned_stage = s_name
              break

    assigned_stages.append(assigned_stage)

  df_act_clean["Assigned_Stage"] = assigned_stages
  return df_act_clean, df_didw


st.sidebar.header("📁 Upload Raw Data")
uploaded_act = st.sidebar.file_uploader(
    "Upload Activity Detail (.xlsx)", type=["xlsx"]
)
uploaded_didw = st.sidebar.file_uploader("Upload DIDW (.xlsx)", type=["xlsx"])

default_act = (
    uploaded_act
    if uploaded_act is not None
    else "20261106_Activity Detail(Attendee included).xlsx"
)
default_didw = (
    uploaded_didw if uploaded_didw is not None else "DIDW_12T (41).xlsx"
)

if isinstance(default_act, str) and not os.path.exists(default_act):
  st.info(
      "👆 Vui lòng upload đầy đủ cả 2 file Excel (`Activity Detail` và `DIDW`)"
      " ở thanh bên trái."
  )
  st.stop()

if isinstance(default_didw, str) and not os.path.exists(default_didw):
  st.info(
      "👆 Vui lòng upload đầy đủ cả 2 file Excel (`Activity Detail` và `DIDW`)"
      " ở thanh bên trái."
  )
  st.stop()

try:
  act_bytes = _to_bytes(default_act)
  didw_bytes = _to_bytes(default_didw)
  df_processed, df_didw_raw = process_data(act_bytes, didw_bytes)

  st.sidebar.markdown("---")
  st.sidebar.header("🔍 Filters")

  sales_list = ["All"] + sorted(
      _as_series(df_processed["Sales Member"]).dropna().unique().tolist()
  )
  selected_sales = st.sidebar.selectbox("Sales Member", sales_list)

  df_temp_region = df_processed.copy()
  if selected_sales != "All":
    df_temp_region = df_temp_region[
        _as_series(df_temp_region["Sales Member"]) == selected_sales
    ]
  region_list = ["All"] + sorted(
      _as_series(df_temp_region["Region"]).dropna().unique().tolist()
  )
  selected_region = st.sidebar.selectbox("Region", region_list)

  df_temp_pjt = df_temp_region.copy()
  if selected_region != "All":
    df_temp_pjt = df_temp_pjt[
        _as_series(df_temp_pjt["Region"]) == selected_region
    ]
  pjt_list = ["All"] + sorted(
      _as_series(df_temp_pjt["Project Name"]).dropna().unique().tolist()
  )
  selected_pjt = st.sidebar.selectbox("Project Name", pjt_list)

  valid_dates = _as_series(df_processed["Date"]).dropna()
  if valid_dates.empty:
    st.warning("Không tìm thấy cột ngày hợp lệ trong dữ liệu Activity Detail.")
    st.stop()

  min_date = valid_dates.min().date()
  max_date = valid_dates.max().date()

  st.sidebar.markdown("---")
  st.sidebar.markdown("📅 **Period**")
  start_date = st.sidebar.date_input("Start Date", value=min_date)
  end_date = st.sidebar.date_input("End Date", value=max_date)

  if "submitted" not in st.session_state:
    st.session_state.submitted = False

  if st.sidebar.button("✅ OK - Apply Report", type="primary"):
    st.session_state.submitted = True

  if st.session_state.submitted:
    df_filtered = df_processed.copy()
    if selected_sales != "All":
      df_filtered = df_filtered[
          _as_series(df_filtered["Sales Member"]) == selected_sales
      ]
    if selected_region != "All":
      df_filtered = df_filtered[
          _as_series(df_filtered["Region"]) == selected_region
      ]
    if selected_pjt != "All":
      df_filtered = df_filtered[
          _as_series(df_filtered["Project Name"]) == selected_pjt
      ]

    if start_date and end_date:
      f_dates = _as_series(df_filtered["Date"]).dt.date
      df_filtered = df_filtered[
          (f_dates >= start_date) & (f_dates <= end_date)
      ]

    col1, col2, col3 = st.columns(3)
    col1.metric("Total Filtered Activities (LT)", len(df_filtered))
    col2.metric(
        "Participating Sales",
        _as_series(df_filtered["Sales Member"]).nunique(),
    )
    col3.metric(
        "Total Projects", _as_series(df_filtered["Project Name"]).nunique()
    )

    st.markdown("---")
    categories_order = STAGES + ["Non-Relevant"]

    st.subheader(
        "📈 Global Overview: Meeting & Meal Frequency by Project Stage (LT)"
    )
    df_grouped_global = (
        df_filtered.groupby(["Assigned_Stage", "Activity_Category"])
        .size()
        .unstack(fill_value=0)
    )
    for col_name in ["Meeting", "Meal"]:
      if col_name not in df_grouped_global.columns:
        df_grouped_global[col_name] = 0
    df_grouped_global = df_grouped_global[["Meeting", "Meal"]].reindex(
        categories_order, fill_value=0
    )
    df_global_plot = df_grouped_global.reset_index()

    fig_global = px.bar(
        df_global_plot,
        x="Assigned_Stage",
        y=["Meeting", "Meal"],
        barmode="group",
        text_auto=True,
        labels={
            "Assigned_Stage": "Project Stage",
            "value": "Count",
            "variable": "Activity Type",
        },
        color_discrete_map={"Meeting": "#636EFA", "Meal": "#EF553B"},
    )
    fig_global.update_layout(
        xaxis_title="Project Stage",
        yaxis_title="Count",
        legend_title="Activity Type",
    )
    st.plotly_chart(fig_global, use_container_width=True, key="global_chart")

    st.subheader("🌍 Breakdown by Region (LT)")
    regions = sorted(
        _as_series(df_filtered["Region"]).dropna().unique().tolist()
    )
    region_data_dict = {}
    if regions:
      for reg in regions:
        st.markdown(f"**Region: {reg}**")
        df_reg = df_filtered[_as_series(df_filtered["Region"]) == reg]
        df_reg_grouped = (
            df_reg.groupby(["Assigned_Stage", "Activity_Category"])
            .size()
            .unstack(fill_value=0)
        )
        for col_name in ["Meeting", "Meal"]:
          if col_name not in df_reg_grouped.columns:
            df_reg_grouped[col_name] = 0
        df_reg_grouped = df_reg_grouped[["Meeting", "Meal"]].reindex(
            categories_order, fill_value=0
        )
        df_reg_plot = df_reg_grouped.reset_index()
        region_data_dict[reg] = df_reg_plot

        fig_reg = px.bar(
            df_reg_plot,
            x="Assigned_Stage",
            y=["Meeting", "Meal"],
            barmode="group",
            text_auto=True,
            labels={
                "Assigned_Stage": "Project Stage",
                "value": "Count",
                "variable": "Activity Type",
            },
            color_discrete_map={"Meeting": "#636EFA", "Meal": "#EF553B"},
        )
        fig_reg.update_layout(
            xaxis_title="Project Stage",
            yaxis_title="Count",
            legend_title="Activity Type",
            height=350,
        )
        st.plotly_chart(
            fig_reg, use_container_width=True, key=f"reg_chart_{reg}"
        )
    else:
      st.info("No region data available.")

    st.subheader("👤 Breakdown by Sales Member (LT)")
    sales_members = sorted(
        _as_series(df_filtered["Sales Member"]).dropna().unique().tolist()
    )
    sales_data_dict = {}
    if sales_members:
      for sales_m in sales_members:
        st.markdown(f"**Sales Member: {sales_m}**")
        df_s = df_filtered[_as_series(df_filtered["Sales Member"]) == sales_m]
        df_s_grouped = (
            df_s.groupby(["Assigned_Stage", "Activity_Category"])
            .size()
            .unstack(fill_value=0)
        )
        for col_name in ["Meeting", "Meal"]:
          if col_name not in df_s_grouped.columns:
            df_s_grouped[col_name] = 0
        df_s_grouped = df_s_grouped[["Meeting", "Meal"]].reindex(
            categories_order, fill_value=0
        )
        df_s_plot = df_s_grouped.reset_index()
        sales_data_dict[sales_m] = df_s_plot

        fig_s = px.bar(
            df_s_plot,
            x="Assigned_Stage",
            y=["Meeting", "Meal"],
            barmode="group",
            text_auto=True,
            labels={
                "Assigned_Stage": "Project Stage",
                "value": "Count",
                "variable": "Activity Type",
            },
            color_discrete_map={"Meeting": "#636EFA", "Meal": "#EF553B"},
        )
        fig_s.update_layout(
            xaxis_title="Project Stage",
            yaxis_title="Count",
            legend_title="Activity Type",
            height=320,
        )
        st.plotly_chart(
            fig_s, use_container_width=True, key=f"sales_chart_{sales_m}"
        )
    else:
      st.info("No sales member data available.")

    st.markdown("---")
    st.subheader("📋 Detailed Data Table")
    st.dataframe(df_filtered, use_container_width=True)

    wb = openpyxl.Workbook()

    ws_global = wb.active
    ws_global.title = "Global Summary"
    for r in dataframe_to_rows(df_global_plot, index=False, header=True):
      ws_global.append(r)

    chart_global = BarChart()
    chart_global.type = "col"
    chart_global.style = 10
    chart_global.title = "Global Overview: Meeting & Meal by Stage"
    chart_global.y_axis.title = "Count"
    chart_global.x_axis.title = "Project Stage"
    chart_global.dataLabels = openpyxl.chart.label.DataLabelList()
    chart_global.dataLabels.showVal = True
    chart_global.dataLabels.showCatName = False
    chart_global.dataLabels.showSerName = False

    data_ref_g = Reference(
        ws_global,
        min_col=2,
        min_row=1,
        max_row=len(df_global_plot) + 1,
        max_col=3,
    )
    cats_ref_g = Reference(
        ws_global, min_col=1, min_row=2, max_row=len(df_global_plot) + 1
    )
    chart_global.add_data(data_ref_g, titles_from_data=True)
    chart_global.set_categories(cats_ref_g)
    chart_global.height = 13
    chart_global.width = 24
    ws_global.add_chart(chart_global, "F2")

    if region_data_dict:
      ws_region = wb.create_sheet(title="Region Breakdown")
      curr_row = 1
      for reg, df_r_plot in region_data_dict.items():
        ws_region.cell(row=curr_row, column=1, value=f"Region: {reg}")
        curr_row += 1
        table_start_row = curr_row
        for r in dataframe_to_rows(df_r_plot, index=False, header=True):
          ws_region.append(r)
          curr_row += 1
        table_end_row = curr_row - 1

        chart_r = BarChart()
        chart_r.type = "col"
        chart_r.style = 10
        chart_r.title = f"Region: {reg}"
        chart_r.y_axis.title = "Count"
        chart_r.x_axis.title = "Project Stage"
        chart_r.dataLabels = openpyxl.chart.label.DataLabelList()
        chart_r.dataLabels.showVal = True
        chart_r.dataLabels.showCatName = False
        chart_r.dataLabels.showSerName = False

        data_ref_r = Reference(
            ws_region,
            min_col=2,
            min_row=table_start_row,
            max_row=table_end_row,
            max_col=3,
        )
        cats_ref_r = Reference(
            ws_region,
            min_col=1,
            min_row=table_start_row + 1,
            max_row=table_end_row,
        )
        chart_r.add_data(data_ref_r, titles_from_data=True)
        chart_r.set_categories(cats_ref_r)
        chart_r.height = 11
        chart_r.width = 22
        ws_region.add_chart(chart_r, f"F{table_start_row}")
        curr_row = table_start_row + 22

    if sales_data_dict:
      ws_sales = wb.create_sheet(title="Sales Breakdown")
      curr_row_s = 1
      for sales_m, df_s_plot in sales_data_dict.items():
        ws_sales.cell(row=curr_row_s, column=1, value=f"Sales Member: {sales_m}")
        curr_row_s += 1
        table_start_s = curr_row_s
        for r in dataframe_to_rows(df_s_plot, index=False, header=True):
          ws_sales.append(r)
          curr_row_s += 1
        table_end_s = curr_row_s - 1

        chart_s = BarChart()
        chart_s.type = "col"
        chart_s.style = 10
        chart_s.title = f"Sales: {sales_m}"
        chart_s.y_axis.title = "Count"
        chart_s.x_axis.title = "Project Stage"
        chart_s.dataLabels = openpyxl.chart.label.DataLabelList()
        chart_s.dataLabels.showVal = True
        chart_s.dataLabels.showCatName = False
        chart_s.dataLabels.showSerName = False

        data_ref_s = Reference(
            ws_sales,
            min_col=2,
            min_row=table_start_s,
            max_row=table_end_s,
            max_col=3,
        )
        cats_ref_s = Reference(
            ws_sales,
            min_col=1,
            min_row=table_start_s + 1,
            max_row=table_end_s,
        )
        chart_s.add_data(data_ref_s, titles_from_data=True)
        chart_s.set_categories(cats_ref_s)
        chart_s.height = 11
        chart_s.width = 22
        ws_sales.add_chart(chart_s, f"F{table_start_s}")
        curr_row_s = table_start_s + 22

    ws_details = wb.create_sheet(title="Filtered Details")
    df_details_export = df_filtered.copy()
    if "Date" in df_details_export.columns:
      df_details_export["Date"] = _as_series(df_details_export["Date"]).astype(
          str
      )
    for r in dataframe_to_rows(df_details_export, index=False, header=True):
      ws_details.append(r)

    ws_raw = wb.create_sheet(title="Original Raw Data")
    df_raw_export = read_excel_from_bytes(act_bytes)
    if "Date" in df_raw_export.columns:
      df_raw_export["Date"] = _as_series(df_raw_export["Date"]).astype(str)
    for r in dataframe_to_rows(df_raw_export, index=False, header=True):
      ws_raw.append(r)

    output = io.BytesIO()
    wb.save(output)
    excel_data = output.getvalue()

    st.download_button(
        label="📥 Download Complete Report (.xlsx)",
        data=excel_data,
        file_name="Meeting_Meal_Full_Charts_Report.xlsx",
        mime=(
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        ),
    )
  else:
    st.info(
        "👆 Vui lòng upload file raw data, tùy chỉnh các bộ lọc và bấm nút **✅"
        " OK - Apply Report** để hiển thị toàn bộ báo cáo."
    )

except Exception as e:
  st.warning(
      "⚠️ Vui lòng upload đầy đủ cả 2 file Excel (`Activity Detail` và `DIDW`)"
      f" hoặc kiểm tra lại định dạng file. Lỗi chi tiết: {e}"
  )
