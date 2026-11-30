import io
import os
import xml.etree.ElementTree as ET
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


def _get_bytes_and_name(file_input):
  if isinstance(file_input, str):
    if not os.path.exists(file_input):
      raise FileNotFoundError(f"Không tìm thấy file: {file_input}")
    with open(file_input, "rb") as f:
      return f.read(), file_input
  return file_input.getvalue(), getattr(file_input, "name", "uploaded_file")


def _read_spreadsheet_xml(raw_bytes):
  """Đọc file Excel XML / SpreadsheetML xuất từ hệ thống."""
  root = ET.fromstring(raw_bytes)
  ns = {"ss": "urn:schemas-microsoft-com:office:spreadsheet"}
  rows = []
  for row in root.findall(".//ss:Worksheet[1]//ss:Table/ss:Row", ns):
    vals = []
    for cell in row.findall("ss:Cell", ns):
      data_el = cell.find("ss:Data", ns)
      vals.append(data_el.text if data_el is not None else None)
    if any(v is not None for v in vals):
      rows.append(vals)
  if len(rows) < 2:
    raise ValueError("Không đủ dòng dữ liệu trong XML")
  header = [str(h).strip() if h is not None else "" for h in rows[0]]
  data_rows = rows[1:]
  max_len = len(header)
  normalized = [
      (r + [None] * (max_len - len(r)))[:max_len] for r in data_rows
  ]
  return pd.DataFrame(normalized, columns=header)


@st.cache_data
def read_flexible_from_bytes(raw_bytes: bytes, file_name: str) -> pd.DataFrame:
  # 1. Chuẩn .xlsx (OpenXML)
  try:
    return pd.read_excel(io.BytesIO(raw_bytes), engine="openpyxl")
  except Exception:
    pass

  # 2. Định dạng .xls cũ (Excel 97-2003)
  try:
    return pd.read_excel(io.BytesIO(raw_bytes), engine="xlrd")
  except Exception:
    pass

  # 3. SpreadsheetML (.xml đặt tên .xlsx)
  try:
    return _read_spreadsheet_xml(raw_bytes)
  except Exception:
    pass

  # 4. Bảng HTML xuất từ hệ thống web/ERP
  try:
    tables = pd.read_html(io.BytesIO(raw_bytes))
    if tables:
      return max(tables, key=lambda t: t.shape[0] * t.shape[1])
  except Exception:
    pass

  # 5. CSV / TSV / Text phân tách
  for enc in ("utf-8-sig", "utf-8", "cp1252", "latin1", "utf-16"):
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
      f"Không thể đọc file '{file_name}'. File có thể bị mã hóa bảo mật"
      " (Password/IRM/DRM) hoặc sai cấu trúc."
  )


def load_file(file_input) -> pd.DataFrame:
  raw_bytes, file_name = _get_bytes_and_name(file_input)
  return read_flexible_from_bytes(raw_bytes, file_name)


@st.cache_data
def process_data(act_bytes: bytes, act_name: str, didw_bytes: bytes, didw_name: str):
  df_act_raw = read_flexible_from_bytes(act_bytes, act_name)
  df_didw = read_flexible_from_bytes(didw_bytes, didw_name)

  df_act = df_act_raw.copy()
  df_act.columns = [str(c).strip(".").strip() for c in df_act.columns]
  df_didw.columns = [str(c).strip(".").strip() for c in df_didw.columns]

  if "Sector" in df_act.columns:
    df_act = df_act[df_act["Sector"].astype(str).str.upper() == "LT"]

  if "Sector" in df_didw.columns:
    df_didw = df_didw[df_didw["Sector"].astype(str).str.upper() == "LT"]
  elif "Div" in df_didw.columns:
    df_didw = df_didw[df_didw["Div"].astype(str).str.upper().str.contains("LT")]

  meeting_types = ["meeting", "meeting(on-line)", "meeting online"]
  meal_types = ["meal"]
  valid_types = meeting_types + meal_types

  df_act_clean = df_act[
      df_act["Type"].astype(str).str.lower().str.strip().isin(valid_types)
  ].copy()
  df_act_clean["Date"] = pd.to_datetime(
      df_act_clean["Date"], errors="coerce"
  )

  def get_act_category(t):
    t_str = str(t).lower().strip()
    return "Meal" if t_str in meal_types else "Meeting"

  df_act_clean["Activity_Category"] = df_act_clean["Type"].apply(
      get_act_category
  )

  for col in STAGE_COLS_DIDW:
    if col in df_didw.columns:
      df_didw[col] = pd.to_datetime(df_didw[col], errors="coerce")

  assigned_stages = []
  didw_pjt_dict = {}
  didw_cust_dict = {}

  for _, didw_row in df_didw.iterrows():
    sales = didw_row.get("Sales Member")
    pjt = didw_row.get("Project Name")
    cust = didw_row.get("Customer Name")

    stages_dates = []
    for s_name, col in zip(STAGES, STAGE_COLS_DIDW):
      d = didw_row.get(col)
      if pd.notna(d):
        stages_dates.append((s_name, pd.to_datetime(d)))

    if not stages_dates:
      continue

    item = {"stages": stages_dates}
    if pd.notna(sales) and pd.notna(pjt):
      didw_pjt_dict[(str(sales).strip(), str(pjt).strip())] = item
    if pd.notna(sales) and pd.notna(cust):
      if (str(sales).strip(), str(cust).strip()) not in didw_cust_dict:
        didw_cust_dict[(str(sales).strip(), str(cust).strip())] = item

  for _, act_row in df_act_clean.iterrows():
    sales = str(act_row.get("Sales Member")).strip()
    cust = str(act_row.get("Customer")).strip()
    pjt = str(act_row.get("Project Name")).strip()
    act_date = act_row["Date"]

    assigned_stage = "Non-Relevant"

    if pd.notna(act_date):
      matched_item = didw_pjt_dict.get((sales, pjt))
      if not matched_item:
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
  return df_act_clean, df_didw, df_act_raw


st.sidebar.header("📁 Upload Raw Data")
uploaded_act = st.sidebar.file_uploader(
    "Upload Activity Detail (.xlsx)", type=["xlsx", "xls", "csv", "xml"]
)
uploaded_didw = st.sidebar.file_uploader(
    "Upload DIDW (.xlsx)", type=["xlsx", "xls", "csv", "xml"]
)

show_debug = st.sidebar.checkbox("🔬 Xem header raw của file khi lỗi", value=True)
if show_debug and uploaded_act is not None:
  preview_bytes = uploaded_act.getvalue()[:250]
  st.sidebar.caption("Activity Detail - 250 bytes đầu:")
  st.sidebar.code(str(preview_bytes))
  st.sidebar.code(preview_bytes.decode("utf-8", errors="replace"))

# Chỉ dùng file mặc định nếu tồn tại sẵn trong repo (ví dụ chạy local)
fallback_act = "20261106_Activity Detail(Attendee included).xlsx"
fallback_didw = "DIDW_12T (41).xlsx"

act_input = (
    uploaded_act if uploaded_act is not None else (fallback_act if os.path.exists(fallback_act) else None)
)
didw_input = (
    uploaded_didw if uploaded_didw is not None else (fallback_didw if os.path.exists(fallback_didw) else None)
)

if act_input is None or didw_input is None:
  st.info(
      "👆 Vui lòng upload đầy đủ cả 2 file (`Activity Detail` và `DIDW`) ở thanh"
      " bên trái để bắt đầu."
  )
  st.stop()

try:
  act_bytes, act_name = _get_bytes_and_name(act_input)
  didw_bytes, didw_name = _get_bytes_and_name(didw_input)

  df_processed, df_didw_raw, df_act_original = process_data(
      act_bytes, act_name, didw_bytes, didw_name
  )

  st.sidebar.markdown("---")
  st.sidebar.header("🔍 Filters")

  sales_list = ["All"] + sorted(
      df_processed["Sales Member"].dropna().unique().tolist()
  )
  selected_sales = st.sidebar.selectbox("Sales Member", sales_list)

  df_temp_region = df_processed.copy()
  if selected_sales != "All":
    df_temp_region = df_temp_region[
        df_temp_region["Sales Member"] == selected_sales
    ]
  region_list = ["All"] + sorted(
      df_temp_region["Region"].dropna().unique().tolist()
  )
  selected_region = st.sidebar.selectbox("Region", region_list)

  df_temp_pjt = df_temp_region.copy()
  if selected_region != "All":
    df_temp_pjt = df_temp_pjt[df_temp_pjt["Region"] == selected_region]
  pjt_list = ["All"] + sorted(
      df_temp_pjt["Project Name"].dropna().unique().tolist()
  )
  selected_pjt = st.sidebar.selectbox("Project Name", pjt_list)

  valid_dates = df_processed["Date"].dropna()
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
      df_filtered = df_filtered[df_filtered["Sales Member"] == selected_sales]
    if selected_region != "All":
      df_filtered = df_filtered[df_filtered["Region"] == selected_region]
    if selected_pjt != "All":
      df_filtered = df_filtered[df_filtered["Project Name"] == selected_pjt]

    if start_date and end_date:
      df_filtered = df_filtered[
          (df_filtered["Date"].dt.date >= start_date)
          & (df_filtered["Date"].dt.date <= end_date)
      ]

    col1, col2, col3 = st.columns(3)
    col1.metric("Total Filtered Activities (LT)", len(df_filtered))
    col2.metric("Participating Sales", df_filtered["Sales Member"].nunique())
    col3.metric("Total Projects", df_filtered["Project Name"].nunique())

    st.markdown("---")
    categories_order = STAGES + ["Non-Relevant"]

    # 1. Global Overview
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
        df_global_plot
