import hmac
import calendar
import datetime
import io
from docx import Document
from docx.shared import Inches, Pt, RGBColor
import folium
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st
from streamlit_folium import st_folium
from streamlit_gsheets import GSheetsConnection
conn = st.connection("gsheets", type=GSheetsConnection)

# ==========================================
# PAGE CONFIG
# ==========================================
st.set_page_config(
    page_title="Environmental Monitoring Dashboard",
    page_icon="🌊",
    layout="wide",
    initial_sidebar_state="expanded",
)

# ==========================================
# CUSTOM CSS: CLEAN LIGHT CANVAS + DARK SIDEBAR
# ==========================================
st.markdown(
    """
    <style>
    @import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700&display=swap');

    .stApp {
        background-color: #f4f7fc;
        color: #1e293b;
        font-family: 'Inter', sans-serif;
    }
    
    [data-testid="stSidebar"] {
        background-color: #0d1322;
        border-right: 1px solid rgba(255, 255, 255, 0.05);
        color: #ffffff;
    }
    
    [data-testid="stSidebar"] label {
        color: #e2e8f0 !important;
        font-weight: 500;
        font-family: 'Inter', sans-serif;
    }

    [data-testid="stSidebar"] .stButton button {
        background-color: #0284c7 !important;
        color: #ffffff !important;
        font-weight: 600 !important;
        border: none !important;
        border-radius: 8px !important;
        width: 100% !important;
    }
    [data-testid="stSidebar"] .stButton button:hover {
        background-color: #0369a1 !important;
        color: #ffffff !important;
    }

    h1, h2, h3, h4 {
        color: #0f172a !important;
        font-family: 'Inter', sans-serif;
    }
    
    p, span, label {
        font-family: 'Inter', sans-serif;
    }

    div[data-testid="stMetric"] {
        background: #ffffff;
        border: 1px solid #e2e8f0;
        padding: 16px 20px;
        border-radius: 14px;
        box-shadow: 0 4px 6px -1px rgba(0, 0, 0, 0.02), 0 2px 4px -1px rgba(0, 0, 0, 0.01);
        margin-bottom: 10px;
        word-break: break-word;
    }

    [data-testid="stMetricValue"] {
        font-size: 18px !important;
        font-weight: 700 !important;
        color: #0f172a !important;
        font-family: 'Inter', sans-serif;
    }
    
    [data-testid="stMetricLabel"] {
        font-size: 11px !important;
        color: #64748b !important;
        font-weight: 600 !important;
        font-family: 'Inter', sans-serif;
    }

    .table-container {
        width: 100%;
        overflow-x: auto;
        border-radius: 14px;
        border: 1px solid #e2e8f0;
        background: #ffffff;
        box-shadow: 0 4px 6px -1px rgba(0, 0, 0, 0.02);
    }

    .badge-pass {
        background-color: #d1fae5;
        color: #065f46;
        border: 1px solid #a7f3d0;
        padding: 4px 10px;
        border-radius: 20px;
        font-weight: 600;
        font-size: 11px;
        display: inline-block;
    }
    .badge-alert {
        background-color: #fef3c7;
        color: #92400e;
        border: 1px solid #fde68a;
        padding: 4px 10px;
        border-radius: 20px;
        font-weight: 600;
        font-size: 11px;
        display: inline-block;
    }
    .badge-breach {
        background-color: #fee2e2;
        color: #991b1b;
        border: 1px solid #fecaca;
        padding: 4px 10px;
        border-radius: 20px;
        font-weight: 600;
        font-size: 11px;
        display: inline-block;
    }
    </style>
""",
    unsafe_allow_html=True,
)

CSV_URL = "https://docs.google.com/spreadsheets/d/e/2PACX-1vT6EtvUg9G_4FqGNLdnmMB1yHeid1cW4n3tQu9h8Yjmj3gmU8tcEkc7_ygc_9hhZ-wneiUwHgRLiIxB/pub?gid=0&single=true&output=csv"
CASES_CSV_URL = "https://docs.google.com/spreadsheets/d/e/2PACX-1vT6EtvUg9G_4FqGNLdnmMB1yHeid1cW4n3tQu9h8Yjmj3gmU8tcEkc7_ygc_9hhZ-wneiUwHgRLiIxB/pub?gid=1959925791&single=true&output=csv"
MONTHLY_SAMPLING_CSV_URL = "https://docs.google.com/spreadsheets/d/e/2PACX-1vT6EtvUg9G_4FqGNLdnmMB1yHeid1cW4n3tQu9h8Yjmj3gmU8tcEkc7_ygc_9hhZ-wneiUwHgRLiIxB/pub?gid=1267713168&single=true&output=csv"


# ==========================================
# DATA LOADING DENGAN TTL CACHE (Auto-refresh)
# ==========================================
@st.cache_data(ttl=10)  # Kurangkan masa cache kepada 10 saat sahaja
def load_data():
  # Baca terus menggunakan sambungan GSheets supaya data masuk serta-merta
  df = conn.read(worksheet="Daily log 2026", ttl=10)
  df.columns = df.columns.str.strip()
  df = df.dropna(subset=["Date"]).copy()
  df["Date"] = pd.to_datetime(df["Date"], errors="coerce")
  df = df.dropna(subset=["Date"])
  df["Year"] = df["Date"].dt.year.astype(int)
  df["Month"] = df["Date"].dt.strftime("%B")
  for col in df.columns:
    if any(
        k in col.lower()
        for k in ["ph", "ntu", "limit", "case", "okay", "maintenance"]
    ):
      df[col] = pd.to_numeric(
          df[col].astype(str).str.replace("%", "").str.strip(), errors="coerce"
      )
    elif "perf" in col.lower():
      # Buang simbol % dan tukar kepada nombor biasa
      cleaned_val = df[col].astype(str).str.replace("%", "").str.strip()
      numeric_val = pd.to_numeric(cleaned_val, errors="coerce")
      # Jika nilai disimpan dalam bentuk perpuluhan (cth: 0.75), darab 100. Jika dah 75, kekalkan 75.
      df[col] = numeric_val.apply(
          lambda x: x * 100 if (not pd.isna(x) and x <= 1.0) else x
      )
  return df

@st.cache_data(ttl=10)
def load_cases_data():
  df_cases = conn.read(worksheet="Cases tracker", ttl=10)
  df_cases.columns = df_cases.columns.str.strip()
  date_col = next(
      (
          c
          for c in df_cases.columns
          if "date" in c.lower() or "raised" in c.lower()
      ),
      None,
  )
  if date_col:
    df_cases[date_col] = pd.to_datetime(df_cases[date_col], errors="coerce")
  return df_cases


@st.cache_data(ttl=60)
def load_monthly_sampling_data():
  try:
    df_m = pd.read_csv(MONTHLY_SAMPLING_CSV_URL)
    df_m.columns = df_m.columns.str.strip()
    return df_m
  except Exception:
    return pd.DataFrame()
def parse_mixed_dates(series):
  s = series.astype(str).str.strip()
  s = s.replace({"": pd.NA, "nan": pd.NA, "None": pd.NA, "NaT": pd.NA})
  iso_mask = s.str.match(r"^\d{4}-\d{1,2}-\d{1,2}$", na=False)
  result = pd.Series(pd.NaT, index=series.index, dtype="datetime64[ns]")
  if iso_mask.any():
    result.loc[iso_mask] = pd.to_datetime(
        s.loc[iso_mask], format="%Y-%m-%d", errors="coerce"
    )
  if (~iso_mask).any():
    result.loc[~iso_mask] = pd.to_datetime(
        s.loc[~iso_mask], format="mixed", dayfirst=True, errors="coerce"
    )
  return result

try:
  df_raw = load_data()
  df_cases_raw = load_cases_data()
  df_monthly_raw = load_monthly_sampling_data()
except Exception as e:
  st.error(f"Error loading data: {e}")
  st.stop()

# ==========================================
# GLOBAL VARIABLE DEFINITIONS (FDP)
# ==========================================
f_ph = next(
    (
        c
        for c in df_raw.columns
        if "ph" in c.lower()
        and ("fdp" in c.lower() or "discharge" in c.lower())
    ),
    None,
)
if not f_ph:
  f_ph = [c for c in df_raw.columns if "ph" in c.lower()][-1]

f_ntu = next(
    (
        c
        for c in df_raw.columns
        if ("ntu" in c.lower() or "turb" in c.lower())
        and ("fdp" in c.lower() or "discharge" in c.lower())
    ),
    None,
)
if not f_ntu:
  f_ntu = [c for c in df_raw.columns if "ntu" in c.lower()][-1]


# ==========================================
# FUNCTION: GENERATE COMPREHENSIVE WORD REPORT
# ==========================================
def generate_comprehensive_word_report(
    df_filtered,
    df_cases_full,
    df_monthly_full,
    start_date,
    end_date,
    sel_month,
    sel_year,
    compliance_rate,
    open_cases,
):
  doc = Document()
  for section in doc.sections:
    section.top_margin = Inches(1)
    section.bottom_margin = Inches(1)
    section.left_margin = Inches(1)
    section.right_margin = Inches(1)

  p_title = doc.add_paragraph()
  run_title = p_title.add_run(
      "RBA ENGINEERING SDN BHD (TIN MINING ML087)\nCOMPREHENSIVE EIA"
      " ENVIRONMENTAL MONITORING REPORT"
  )
  run_title.font.name = "Inter"
  run_title.font.size = Pt(14)
  run_title.font.bold = True
  run_title.font.color.rgb = RGBColor(15, 23, 42)

  p_sub = doc.add_paragraph()
  run_sub = p_sub.add_run(
      f"Reporting Period: {start_date.strftime('%d %b %Y')} to"
      f" {end_date.strftime('%d %b %Y')} ({sel_month} {sel_year})"
  )
  run_sub.font.name = "Inter"
  run_sub.font.size = Pt(10)
  run_sub.font.color.rgb = RGBColor(100, 116, 139)

  doc.add_paragraph()

  def add_custom_heading(text):
    h = doc.add_heading(level=1)
    run = h.add_run(text)
    run.font.name = "Inter"
    run.font.size = Pt(12)
    run.font.bold = True
    run.font.color.rgb = RGBColor(2, 132, 199)
    return h

  add_custom_heading("1. Executive Summary & Compliance Overview")
  summary_text = (
      f"Laporan pemantauan alam sekitar bersepadu bagi tapak perlombongan bijih"
      f" timah RBA Engineering (ML087) ini merangkumi analisis penuh merentas"
      f" semua modul pemantauan dari tarikh {start_date.strftime('%d %b %Y')}"
      f" hingga {end_date.strftime('%d %b %Y')}. Secara keseluruhan, kadar"
      f" pematuhan pelepasan akhir (Discharge Compliance) berada pada tahap"
      f" {compliance_rate:.1f}%. Analisis mendapati prestasi kawalan kelodak"
      f" dan keasidan air memerlukan perhatian berterusan bagi memastikan"
      f" pematuhan ketat piawaian JAS."
  )
  doc.add_paragraph(summary_text)

  add_custom_heading("2. Final Discharge (FDP) Compliance Analysis")
  if not df_filtered.empty:
    ph_min = df_filtered[f_ph].min()
    ntu_max = df_filtered[f_ntu].max()
    discharge_analysis = (
        f"Sepanjang tempoh laporan, bacaan minimum pH bagi Final Discharge"
        f" (FDP) dicatatkan pada paras {ph_min:.2f}, manakala bacaan maksimum"
        f" Turbiditi (NTU) mencecah {ntu_max:.1f} NTU. Tren AM dan PM"
        f" menunjukkan variasi harian yang dipengaruhi oleh aktiviti lombong"
        f" serta taburan hujan semasa."
    )
    doc.add_paragraph(discharge_analysis)
  else:
    doc.add_paragraph(
        "Tiada data pelepasan dicatatkan untuk julat tarikh ini."
    )

  add_custom_heading(
      "3. River Water Quality Impact (Sg. Duri Upstream vs Downstream)"
  )
  us_ph_avg = (
      df_filtered[
          [
              c
              for c in df_filtered.columns
              if "us" in c.lower() and "ph" in c.lower()
          ]
      ]
      .mean()
      .mean()
      if not df_filtered.empty
      else 0
  )
  ds_ph_avg = (
      df_filtered[
          [
              c
              for c in df_filtered.columns
              if "ds" in c.lower() and "ph" in c.lower()
          ]
      ]
      .mean()
      .mean()
      if not df_filtered.empty
      else 0
  )
  river_analysis = (
      f"Analisis perbandingan air Sungai Duri menunjukkan purata pH hulu"
      f" (Upstream) adalah sekitar {us_ph_avg:.2f} berbanding hilir"
      f" (Downstream) pada paras {ds_ph_avg:.2f}. Perubahan net-impact ini"
      f" merumuskan keberkesanan struktur perangkap kelodak (BMP) dalam"
      f" menampan limpahan aktiviti perlombongan."
  )
  doc.add_paragraph(river_analysis)

  add_custom_heading("4. Environmental Cases & Incident Management Summary")
  cases_analysis = (
      f"Berdasarkan sistem penjejakan kes (Cases Tracker), terdapat sejumlah"
      f" {open_cases} kes terbuka atau tertunggak yang memerlukan tindakan"
      f" pembaikan segera di lapangan. Pemantauan rapi terhadap perparitan dan"
      f" kolam kawalan sangat diutamakan."
  )
  doc.add_paragraph(cases_analysis)

  add_custom_heading("5. Monthly Sampling & Station Status Summary")
  monthly_summary_text = (
      f"Pemantauan stesen persampelan bulanan (WQ1 hingga WQ8, Final Discharge,"
      f" GW, dan ANV) diselaraskan terus melalui pangkalan data lapangan."
      f" Stesen yang berada dalam status 'Lab Pending' sedang melalui proses"
      f" analisis makmal berwajib."
  )
  doc.add_paragraph(monthly_summary_text)

  add_custom_heading("6. Raw Data Log Sample (Selected Period)")
  if not df_filtered.empty:
    cols_to_show = [
        c
        for c in ["Date", "Month", f_ph, f_ntu, "NTU Limit"]
        if c in df_filtered.columns
    ]
    sub_df = df_filtered[cols_to_show].head(12)

    table = doc.add_table(rows=1, cols=len(cols_to_show))
    table.style = "Table Grid"

    hdr_cells = table.rows[0].cells
    for i, col_name in enumerate(cols_to_show):
      hdr_cells[i].text = str(col_name)

    for _, row in sub_df.iterrows():
      row_cells = table.add_row().cells
      for i, col_name in enumerate(cols_to_show):
        val = row[col_name]
        if pd.isna(val):
          row_cells[i].text = "-"
        elif isinstance(val, pd.Timestamp):
          row_cells[i].text = val.strftime("%Y-%m-%d")
        else:
          row_cells[i].text = str(val)

  file_stream = io.BytesIO()
  doc.save(file_stream)
  file_stream.seek(0)
  return file_stream

def require_eo_login() -> bool:
  if "eo_logged_in" not in st.session_state:
    st.session_state["eo_logged_in"] = False

  if st.session_state["eo_logged_in"]:
    return True

  st.markdown("### 🔐 EO Login Required")
  st.caption("Akses Data Entry hanya untuk Environmental Officer (EO).")

  try:
    expected_user = st.secrets["eo_auth"]["username"]
    expected_pass = st.secrets["eo_auth"]["password"]
  except Exception:
    st.error("Konfigurasi `eo_auth` belum dijumpai dalam `st.secrets`.")
    return False

  with st.form("eo_login_form", clear_on_submit=False):
    user_in = st.text_input("EO Username")
    pass_in = st.text_input("Password", type="password")
    submitted = st.form_submit_button("Login as EO", use_container_width=True)

  if submitted:
    user_ok = hmac.compare_digest(user_in.strip(), str(expected_user))
    pass_ok = hmac.compare_digest(pass_in, str(expected_pass))
    if user_ok and pass_ok:
      st.session_state["eo_logged_in"] = True
      st.rerun()
    else:
      st.error("Username atau password salah.")

  return False
# ==========================================
# SIDEBAR: NAVIGATION & CONTROLS
# ==========================================
with st.sidebar:
  st.markdown(
      "<h2 style='font-size: 22px; font-weight: 700; color: #ffffff;"
      " font-family: Inter, sans-serif;'>🌊 Mboard</h2>",
      unsafe_allow_html=True,
  )
  st.markdown(
      "<p style='font-size: 11px; letter-spacing: 1.2px; color:"
      " #94a3b8; font-family: Inter, sans-serif;'>ENVIRONMENTAL SYSTEM</p>",
      unsafe_allow_html=True,
  )
  st.markdown("---")

  # BUTANG DOWNLOAD REPORT DI ATAS SEKALI
  last_sample_date = (
      df_raw["Date"].max().strftime("%d %b %Y") if not df_raw.empty else "N/A"
  )
  open_cases_count = 0
  if not df_cases_raw.empty:
    raw_status_col = next(
        (c for c in df_cases_raw.columns if "status" in c.lower()), None
    )
    if raw_status_col:
      temp_status = (
          df_cases_raw[raw_status_col]
          .astype(str)
          .str.strip()
          .str.lower()
          .str.replace("no action", "no_action")
      )
      open_cases_count = df_cases_raw[
          temp_status.isin(["no_action", "proposed in meeting", "open"])
      ].shape[0]

  temp_df_eval = df_raw.copy()
  if not temp_df_eval.empty:
    v_recs = temp_df_eval.dropna(subset=[f_ph, f_ntu])
    c_count = (
        v_recs[
            (v_recs[f_ph] >= 6.0)
            & (v_recs[f_ph] <= 9.0)
            & (v_recs[f_ntu] <= 50.0)
        ].shape[0]
        if not v_recs.empty
        else 0
    )
    initial_comp_rate = (
        (c_count / len(v_recs)) * 100.0 if len(v_recs) > 0 else 100.0
    )
  else:
    initial_comp_rate = 0.0

  now_date = datetime.date.today()
  initial_start = datetime.date(now_date.year, now_date.month, 1)
  initial_end = now_date

  full_word_file = generate_comprehensive_word_report(
      temp_df_eval,
      df_cases_raw,
      df_monthly_raw,
      initial_start,
      initial_end,
      now_date.strftime("%B"),
      now_date.year,
      initial_comp_rate,
      open_cases_count,
  )

  st.download_button(
      label="📥 Download Full EIA Report",
      data=full_word_file,
      file_name=(
          f"RBA_ML087_Full_Report_{now_date.strftime('%B')}_{now_date.year}.docx"
      ),
      mime=(
          "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
      ),
      use_container_width=True,
  )

  if st.button("🔄 Refresh Data Terkini", use_container_width=True):
    st.cache_data.clear()
    st.rerun()

  st.markdown("---")
  st.markdown(
      "<p"
      " style='font-size: 12px; font-weight: 700; color: #38bdf8;"
      " letter-spacing: 0.8px; margin-bottom: 5px; font-family: Inter,"
      " sans-serif;'>NAVIGATION</p>",
      unsafe_allow_html=True,
  )
  selected_page = st.radio(
      "Navigation Menu",
      [
          "Overview",
          "Discharge Compliance",
          "River Water Quality",
          "Cases Tracker",
          "Monthly Monitoring Record",
          "📝 Data Entry",  # <--- Tambah baris ini di sini
      ],
      label_visibility="collapsed",
  )

  st.markdown("---")
  st.markdown(
      "<p"
      " style='font-size: 12px; font-weight: 700; color: #38bdf8;"
      " letter-spacing: 0.8px; margin-bottom: 5px; font-family: Inter,"
      " sans-serif;'>DATA FILTERS</p>",
      unsafe_allow_html=True,
  )

df = df_raw.copy()
df_cases = df_cases_raw.copy()

status_col = next((c for c in df_cases.columns if "status" in c.lower()), None)
date_col = next(
    (c for c in df_cases.columns if "date" in c.lower() or "raised" in c.lower()),
    None,
)
issue_col = next((c for c in df_cases.columns if "issue" in c.lower()), None)
loc_col = next((c for c in df_cases.columns if "location" in c.lower()), None)

if status_col:
  df_cases[status_col] = (
      df_cases[status_col].astype(str).str.strip().str.title()
  )

# 1. Filter Year (Auto-detect tahun semasa)
years = sorted(df["Year"].unique(), reverse=True)
current_year_val = datetime.date.today().year
default_year_idx = (
    years.index(current_year_val) + 1
    if current_year_val in years
    else (1 if len(years) > 0 else 0)
)

selected_year = st.sidebar.selectbox(
    "Select Year", options=["All"] + list(years), index=default_year_idx
)
if selected_year != "All":
  df = df[df["Year"] == selected_year]

# 2. Filter Month (Auto-detect bulan semasa)
all_months_options = list(calendar.month_name)[1:]
current_month_name = datetime.date.today().strftime("%B")
default_month_idx = (
    all_months_options.index(current_month_name)
    if current_month_name in all_months_options
    else 9
)

selected_month = st.sidebar.selectbox(
    "Select Month", options=all_months_options, index=default_month_idx
)

if selected_month:
  df = df[df["Month"] == selected_month]

# 3. Date Range Terkawal (Auto-match bulan semasa)
selected_year_int = (
    int(selected_year)
    if selected_year != "All"
    else (df["Year"].max() if not df.empty else datetime.date.today().year)
)
selected_month_num = list(calendar.month_name).index(selected_month)

num_days = calendar.monthrange(selected_year_int, selected_month_num)[1]
month_start_date = datetime.date(selected_year_int, selected_month_num, 1)
today_d = datetime.date.today()
if (
    selected_year_int == today_d.year
    and selected_month_num == today_d.month
    and today_d.day <= num_days
):
  month_end_date = today_d
else:
  month_end_date = datetime.date(selected_year_int, selected_month_num, num_days)

selected_date_range = st.sidebar.date_input(
    "Select Date Range",
    value=(month_start_date, month_end_date),
    min_value=datetime.date(selected_year_int, selected_month_num, 1),
    max_value=datetime.date(selected_year_int, selected_month_num, num_days),
)

if len(selected_date_range) == 2:
  s_date, e_date = selected_date_range
  df = df[(df["Date"].dt.date >= s_date) & (df["Date"].dt.date <= e_date)]


# ==========================================
# PAGE 1: OVERVIEW
# ==========================================
if selected_page == "Overview":
    try:
        st.image("Header_bg.JPG", use_container_width=True)
    except:
        pass

    st.markdown(
        "<h1 style='font-size: 28px; font-weight: 700; color: #0f172a; margin-bottom: 2px;'>Welcome</h1>",
        unsafe_allow_html=True,
    )
    st.markdown(
        "<p style='color: #0284c7; font-size: 13px; font-weight: 600; margin-top: 0; margin-bottom: 20px;'>RBA Engineering Sdn Bhd | Tin Mining ML087</p>",
        unsafe_allow_html=True,
    )

    open_cases_count = 0
    if not df_cases_raw.empty:
        raw_status_col = next(
            (c for c in df_cases_raw.columns if "status" in c.lower()), None
        )
        if raw_status_col:
            temp_status = (
                df_cases_raw[raw_status_col]
                .astype(str)
                .str.strip()
                .str.lower()
                .str.replace("no action", "no_action")
            )
            open_cases_count = df_cases_raw[
                temp_status.isin(["no_action", "proposed in meeting", "open"])
            ].shape[0]

    if not df.empty:
        valid_recs = df.dropna(subset=[f_ph, f_ntu])
        if not valid_recs.empty:
            limit_val = (
                valid_recs["NTU Limit"].dropna().iloc[-1]
                if "NTU Limit" in valid_recs.columns
                and not valid_recs["NTU Limit"].dropna().empty
                else 50.0
            )
            compliant_count = valid_recs[
                (valid_recs[f_ph] >= 6.0)
                & (valid_recs[f_ph] <= 9.0)
                & (valid_recs[f_ntu] <= limit_val)
            ].shape[0]
            compliance_rate = (compliant_count / len(valid_recs)) * 100.0
        else:
            compliance_rate = 100.0
    else:
        compliance_rate = 0.0

    bmp_performance = (
        float(str(df["BMP Perfomance"].dropna().iloc[-1]).replace("%", "").strip())
        if "BMP Perfomance" in df.columns and not df.empty
        else 0.0
    )

    col1, col2, col3, col4 = st.columns(4)
    with col1:
        st.metric(
            label="Discharge Compliance",
            value=f"{compliance_rate:.1f}%",
            delta="Optimal Range",
        )
    with col2:
        st.metric(
            label="Open Cases",
            value=open_cases_count,
            delta="Requires Action / Review",
        )
    with col3:
        st.metric(label="Last Sample Date", value=last_sample_date)
    with col4:
        st.metric(label="BMP Performance (Latest)", value=f"{bmp_performance:.1f}%")

    if not df.empty:
        latest_row = df.sort_values(by="Date").iloc[-1]

        us_ph_avg_col = next(
            (
                c
                for c in df.columns
                if "avg" in c.lower()
                and "ph" in c.lower()
                and ("duri" in c.lower() or "us" in c.lower() or "upstream" in c.lower())
            ),
            df.columns[3] if len(df.columns) > 3 else df.columns[0],
        )
        us_ntu_avg_col = next(
            (
                c
                for c in df.columns
                if "avg" in c.lower()
                and ("ntu" in c.lower() or "turb" in c.lower())
                and ("duri" in c.lower() or "us" in c.lower() or "upstream" in c.lower())
            ),
            df.columns[5] if len(df.columns) > 5 else df.columns[0],
        )
        ds_ph_avg_col = next(
            (
                c
                for c in df.columns
                if "avg" in c.lower()
                and "ph" in c.lower()
                and ("ds" in c.lower() or "downstream" in c.lower())
            ),
            df.columns[7] if len(df.columns) > 7 else df.columns[0],
        )
        ds_ntu_avg_col = next(
            (
                c
                for c in df.columns
                if "avg" in c.lower()
                and ("ntu" in c.lower() or "turb" in c.lower())
                and ("ds" in c.lower() or "downstream" in c.lower())
            ),
            df.columns[9] if len(df.columns) > 9 else df.columns[0],
        )

        def get_status_badge(val, param_type):
            if pd.isna(val):
                return "<span class='badge-alert'>No Data</span>"
            if param_type == "pH":
                if val < 3.0:
                    return "<span class='badge-breach'>❌ Breach (pH < 3)</span>"
                elif 6.0 <= val <= 9.0:
                    return "<span class='badge-pass'>🟢 Within limit</span>"
                else:
                    return "<span class='badge-alert'>▲ Alert</span>"
            elif param_type == "Turbidity":
                if val > 250.0:
                    return "<span class='badge-breach'>❌ Breach (&gt; 250 NTU)</span>"
                else:
                    return "<span class='badge-pass'>🟢 Within limit</span>"
            return "<span>-</span>"

        fdp_ph_val = latest_row.get(f_ph, 0)
        fdp_ntu_val = latest_row.get(f_ntu, 0)
        us_ph_val = latest_row.get(us_ph_avg_col, 0)
        us_ntu_val = latest_row.get(us_ntu_avg_col, 0)
        ds_ph_val = latest_row.get(ds_ph_avg_col, 0)
        ds_ntu_val = latest_row.get(ds_ntu_avg_col, 0)

        matrix_html = f"""
        <div class="table-container">
        <table style="width:100%; border-collapse: collapse; font-family: 'Inter', sans-serif; white-space: nowrap;">
            <tr style="background: #f8fafc; border-bottom: 2px solid #e2e8f0; text-align: left;">
                <th style="padding: 14px 18px; color: #64748b; font-size: 12px; font-weight: 600;">Station</th>
                <th style="padding: 14px 18px; color: #64748b; font-size: 12px; font-weight: 600;">pH (Latest Avg: {latest_row['Date'].strftime('%d %b %Y')})</th>
                <th style="padding: 14px 18px; color: #64748b; font-size: 12px; font-weight: 600;">Turbidity Avg (&lt; 250 NTU)</th>
            </tr>
            <tr style="border-bottom: 1px solid #f1f5f9;">
                <td style="padding: 14px 18px; font-weight: 600; color: #0f172a; font-size: 13px;">Final discharge (FDP)</td>
                <td style="padding: 14px 18px;">{get_status_badge(fdp_ph_val, 'pH')} <span style="font-size: 11px; color: #64748b; margin-left: 6px;">({fdp_ph_val})</span></td>
                <td style="padding: 14px 18px;">{get_status_badge(fdp_ntu_val, 'Turbidity')} <span style="font-size: 11px; color: #64748b; margin-left: 6px;">({fdp_ntu_val} NTU)</span></td>
            </tr>
            <tr style="border-bottom: 1px solid #f1f5f9;">
                <td style="padding: 14px 18px; font-weight: 600; color: #0f172a; font-size: 13px;">River upstream (Sg. Duri US Avg)</td>
                <td style="padding: 14px 18px;">{get_status_badge(us_ph_val, 'pH')} <span style="font-size: 11px; color: #64748b; margin-left: 6px;">({us_ph_val})</span></td>
                <td style="padding: 14px 18px;">{get_status_badge(us_ntu_val, 'Turbidity')} <span style="font-size: 11px; color: #64748b; margin-left: 6px;">({us_ntu_val} NTU)</span></td>
            </tr>
            <tr>
                <td style="padding: 14px 18px; font-weight: 600; color: #0f172a; font-size: 13px;">River downstream (Sg. Duri DS Avg)</td>
                <td style="padding: 14px 18px;">{get_status_badge(ds_ph_val, 'pH')} <span style="font-size: 11px; color: #64748b; margin-left: 6px;">({ds_ph_val})</span></td>
                <td style="padding: 14px 18px;">{get_status_badge(ds_ntu_val, 'Turbidity')} <span style="font-size: 11px; color: #64748b; margin-left: 6px;">({ds_ntu_val} NTU)</span></td>
            </tr>
        </table>
        </div>
        """
        st.markdown(matrix_html, unsafe_allow_html=True)

        st.markdown("<br>", unsafe_allow_html=True)
        st.subheader("📊 Final Discharge Condition Analytics")

        fig = go.Figure()
        fig.add_trace(
            go.Bar(
                x=df["Date"],
                y=df[f_ntu],
                name="Discharge Turbidity (NTU)",
                marker_color="#0284c7",
                yaxis="y1",
            )
        )
        fig.add_trace(
            go.Scatter(
                x=df["Date"],
                y=df[f_ph],
                name="pH Level",
                mode="lines+markers",
                line=dict(color="#0f172a", width=2, shape="spline"),
                marker=dict(size=5, color="#0f172a"),
                fill="tozeroy",
                fillcolor="rgba(15, 23, 42, 0.05)",
                yaxis="y2",
            )
        )
        fig.update_layout(
            plot_bgcolor="#ffffff",
            paper_bgcolor="rgba(0,0,0,0)",
            font=dict(color="#0f172a", family="Inter", size=11),
            xaxis=dict(
                title=dict(text="Date", font=dict(color="#0f172a", size=12)),
                showgrid=False,
                linecolor="#94a3b8",
                tickfont=dict(color="#0f172a", size=11),
                tickformat="%b %d",
                rangeslider=dict(visible=True, thickness=0.08),
            ),
            yaxis=dict(
                title=dict(
                    text="Turbidity (NTU)", font=dict(color="#0f172a", size=11)
                ),
                tickfont=dict(color="#0f172a", size=10),
                side="left",
                showgrid=True,
                gridcolor="rgba(100, 100, 100, 0.06)",
            ),
            yaxis2=dict(
                title=dict(text="pH Level", font=dict(color="#0f172a", size=11)),
                tickfont=dict(color="#0f172a", size=10),
                overlaying="y",
                side="right",
                showgrid=False,
                range=[6.0, 8.5],
            ),
            legend=dict(
                orientation="h",
                yanchor="top",
                y=1.12,
                xanchor="center",
                x=0.5,
                font=dict(size=10, color="#0f172a"),
                bgcolor="rgba(255, 255, 255, 0.8)",
            ),
            margin=dict(l=30, r=30, t=30, b=60),
            hovermode="x unified",
            height=400,
        )
        st.plotly_chart(fig, use_container_width=True, config={"responsive": True})

# ==========================================
# PAGE 2: DISCHARGE COMPLIANCE
# ==========================================
elif selected_page == "Discharge Compliance":
  st.markdown(
      "<h1 style='font-size: 26px; font-weight: 700; color: #0f172a;"
      " margin-bottom: 2px;'>🛡️ Discharge Compliance</h1>",
      unsafe_allow_html=True,
  )

  ph_am_col = next(
      (
          c
          for c in df.columns
          if "ph" in c.lower()
          and ("fdp" in c.lower() or "discharge" in c.lower())
          and ("am" in c.lower() or "pagang" in c.lower())
      ),
      df.columns[1],
  )
  ph_pm_col = next(
      (
          c
          for c in df.columns
          if "ph" in c.lower()
          and ("fdp" in c.lower() or "discharge" in c.lower())
          and ("pm" in c.lower() or "petang" in c.lower())
      ),
      df.columns[2],
  )
  ntu_am_col = next(
      (
          c
          for c in df.columns
          if ("ntu" in c.lower() or "turb" in c.lower())
          and ("fdp" in c.lower() or "discharge" in c.lower())
          and ("am" in c.lower() or "pagang" in c.lower())
      ),
      df.columns[11],
  )
  ntu_pm_col = next(
      (
          c
          for c in df.columns
          if ("ntu" in c.lower() or "turb" in c.lower())
          and ("fdp" in c.lower() or "discharge" in c.lower())
          and ("pm" in c.lower() or "petang" in c.lower())
      ),
      df.columns[12],
  )

  if not df.empty:
    df_ph_stacked = pd.melt(
        df,
        id_vars=["Date"],
        value_vars=[ph_am_col, ph_pm_col],
        value_name="pH",
    ).dropna(subset=["pH"])
    min_ph_val = df_ph_stacked["pH"].min() if not df_ph_stacked.empty else 0.0
    min_ph_date = (
        df_ph_stacked.loc[df_ph_stacked["pH"].idxmin(), "Date"].strftime(
            "%d %b %Y"
        )
        if not df_ph_stacked.empty
        else "N/A"
    )

    if min_ph_val < 6.0:
      ph_delta_label = "⚠️ Warning Alert (Acidic)"
      ph_delta_color = "inverse"
    else:
      ph_delta_label = "Optimal Range"
      ph_delta_color = "normal"

    df_ntu_stacked = pd.melt(
        df,
        id_vars=["Date"],
        value_vars=[ntu_am_col, ntu_pm_col],
        value_name="NTU",
    ).dropna(subset=["NTU"])
    max_ntu_val = df_ntu_stacked["NTU"].max() if not df_ntu_stacked.empty else 0.0
    max_ntu_date = (
        df_ntu_stacked.loc[df_ntu_stacked["NTU"].idxmax(), "Date"].strftime(
            "%d %b %Y"
        )
        if not df_ntu_stacked.empty
        else "N/A"
    )

    start_date_str = df["Date"].min().strftime("%d %b %Y")
    end_date_str = df["Date"].max().strftime("%d %b %Y")

    limit_val = (
        df["NTU Limit"].dropna().iloc[-1]
        if "NTU Limit" in df.columns and not df["NTU Limit"].dropna().empty
        else 50.0
    )
    compliant_mask = (
        (df[f_ph] >= 6.0) & (df[f_ph] <= 9.0) & (df[f_ntu] <= limit_val)
    )
    compliant_count = df[compliant_mask].shape[0]
    breach_count = df.shape[0] - compliant_count

    col_left, col_right = st.columns([1, 1])

    with col_left:
      st.markdown(
          f"#### 📌 Parameter Extremes ({start_date_str} – {end_date_str})"
      )
      st.markdown("<br>", unsafe_allow_html=True)
      st.metric(
          label=f"Lowest pH Recorded (FDP) • {min_ph_date}",
          value=f"{min_ph_val:.2f}",
          delta=ph_delta_label,
          delta_color=ph_delta_color,
      )
      st.markdown("<br>", unsafe_allow_html=True)
      st.metric(
          label=f"Max Turbidity Recorded (FDP) • {max_ntu_date}",
          value=f"{max_ntu_val:.1f} NTU",
          delta="Peak Turbidity",
          delta_color="inverse" if max_ntu_val > 250 else "normal",
      )

    with col_right:
      st.markdown("#### 🥧 Compliance Rate Breakdown")
      pie_df = pd.DataFrame({
          "Status": ["Compliant", "Breach / Non-Compliant"],
          "Count": [compliant_count, breach_count],
      })
      fig_pie = px.pie(
          pie_df,
          values="Count",
          names="Status",
          color="Status",
          color_discrete_map={
              "Compliant": "#10b981",
              "Breach / Non-Compliant": "#ef4444",
          },
          hole=0.4,
      )
      fig_pie.update_layout(
          plot_bgcolor="#ffffff",
          paper_bgcolor="rgba(0,0,0,0)",
          font=dict(color="#0f172a", family="Inter", size=11),
          legend=dict(
              orientation="h",
              yanchor="bottom",
              y=-0.1,
              xanchor="center",
              x=0.5,
              font=dict(size=10, color="#0f172a"),
          ),
          margin=dict(l=20, r=20, t=10, b=30),
          height=260,
      )
      st.plotly_chart(
          fig_pie, use_container_width=True, config={"responsive": True}
      )

    st.markdown("<br><hr><br>", unsafe_allow_html=True)
    st.subheader("pH of Final Discharge (AM vs PM)")

    fig_ph = go.Figure()
    fig_ph.add_trace(
        go.Scatter(
            x=df["Date"],
            y=df[ph_am_col],
            name="AM Reading",
            mode="lines+markers",
            line=dict(color="#0f172a", width=2, shape="spline"),
        )
    )
    fig_ph.add_trace(
        go.Scatter(
            x=df["Date"],
            y=df[ph_pm_col],
            name="PM Reading",
            mode="lines+markers",
            line=dict(color="#d97706", width=2, shape="spline"),
        )
    )
    fig_ph.update_layout(
        plot_bgcolor="#ffffff",
        paper_bgcolor="rgba(0,0,0,0)",
        font=dict(color="#0f172a", family="Inter", size=11),
        xaxis=dict(
            title=dict(text="Date", font=dict(color="#0f172a", size=12)),
            showgrid=False,
            linecolor="#94a3b8",
            tickfont=dict(color="#0f172a", size=11),
            tickformat="%b %d",
            rangeslider=dict(visible=True, thickness=0.08),
        ),
        yaxis=dict(
            title=dict(text="pH Level", font=dict(color="#0f172a", size=11)),
            tickfont=dict(color="#0f172a", size=10),
            showgrid=True,
            gridcolor="rgba(100, 100, 100, 0.06)",
        ),
        margin=dict(l=30, r=30, t=30, b=60),
        height=380,
    )
    st.plotly_chart(
        fig_ph, use_container_width=True, config={"responsive": True}
    )

    st.markdown("<br>", unsafe_allow_html=True)
    st.subheader("Turbidity AM Reading and PM Reading by Day (NTU)")

    fig_ntu = go.Figure()
    fig_ntu.add_trace(
        go.Bar(
            x=df["Date"],
            y=df[ntu_am_col],
            name="AM Reading",
            marker_color="#0f172a",
        )
    )
    fig_ntu.add_trace(
        go.Bar(
            x=df["Date"],
            y=df[ntu_pm_col],
            name="PM Reading",
            marker_color="#d97706",
        )
    )
    fig_ntu.update_layout(
        barmode="group",
        plot_bgcolor="#ffffff",
        paper_bgcolor="rgba(0,0,0,0)",
        font=dict(color="#0f172a", family="Inter", size=11),
        xaxis=dict(
            title=dict(text="Date", font=dict(color="#0f172a", size=12)),
            showgrid=False,
            linecolor="#94a3b8",
            tickfont=dict(color="#0f172a", size=11),
            tickformat="%b %d",
            rangeslider=dict(visible=True, thickness=0.08),
        ),
        yaxis=dict(
            title=dict(
                text="Turbidity (NTU)", font=dict(color="#0f172a", size=11)
            ),
            tickfont=dict(color="#0f172a", size=10),
            showgrid=True,
            gridcolor="rgba(100, 100, 100, 0.06)",
        ),
        margin=dict(l=30, r=30, t=30, b=60),
        height=380,
    )
    st.plotly_chart(
        fig_ntu, use_container_width=True, config={"responsive": True}
    )

# ==========================================
# PAGE 3: RIVER WATER QUALITY
# ==========================================
elif selected_page == "River Water Quality":
  st.markdown(
      "<h1 style='font-size: 26px; font-weight: 700; color: #0f172a;"
      " margin-bottom: 2px;'>💧 River Water Quality (Upstream vs"
      " Downstream)</h1>",
      unsafe_allow_html=True,
  )

  us_ph_avg_col = next(
      (
          c
          for c in df.columns
          if "avg" in c.lower()
          and "ph" in c.lower()
          and ("duri" in c.lower() or "us" in c.lower() or "upstream" in c.lower())
      ),
      df.columns[3],
  )
  ds_ph_avg_col = next(
      (
          c
          for c in df.columns
          if "avg" in c.lower()
          and "ph" in c.lower()
          and ("ds" in c.lower() or "downstream" in c.lower())
      ),
      df.columns[7],
  )
  us_ntu_avg_col = next(
      (
          c
          for c in df.columns
          if "avg" in c.lower()
          and ("ntu" in c.lower() or "turb" in c.lower())
          and ("duri" in c.lower() or "us" in c.lower() or "upstream" in c.lower())
      ),
      df.columns[5],
  )
  ds_ntu_avg_col = next(
      (
          c
          for c in df.columns
          if "avg" in c.lower()
          and ("ntu" in c.lower() or "turb" in c.lower())
          and ("ds" in c.lower() or "downstream" in c.lower())
      ),
      df.columns[9],
  )

  us_ph_am = next(
      (
          c
          for c in df.columns
          if "duri" in c.lower()
          and "us" in c.lower()
          and "ph" in c.lower()
          and "am" in c.lower()
      ),
      df.columns[3],
  )
  us_ph_pm = next(
      (
          c
          for c in df.columns
          if "duri" in c.lower()
          and "us" in c.lower()
          and "ph" in c.lower()
          and "pm" in c.lower()
      ),
      df.columns[4],
  )
  ds_ph_am = next(
      (
          c
          for c in df.columns
          if "duri" in c.lower()
          and "ds" in c.lower()
          and "ph" in c.lower()
          and "am" in c.lower()
      ),
      df.columns[7],
  )
  ds_ph_pm = next(
      (
          c
          for c in df.columns
          if "duri" in c.lower()
          and "ds" in c.lower()
          and "ph" in c.lower()
          and "pm" in c.lower()
      ),
      df.columns[8],
  )

  us_ntu_am = next(
      (
          c
          for c in df.columns
          if "duri" in c.lower()
          and "us" in c.lower()
          and "ntu" in c.lower()
          and "am" in c.lower()
      ),
      df.columns[5],
  )
  us_ntu_pm = next(
      (
          c
          for c in df.columns
          if "duri" in c.lower()
          and "us" in c.lower()
          and "ntu" in c.lower()
          and "pm" in c.lower()
      ),
      df.columns[6],
  )
  ds_ntu_am = next(
      (
          c
          for c in df.columns
          if "duri" in c.lower()
          and "ds" in c.lower()
          and "ntu" in c.lower()
          and "am" in c.lower()
      ),
      df.columns[9],
  )
  ds_ntu_pm = next(
      (
          c
          for c in df.columns
          if "duri" in c.lower()
          and "ds" in c.lower()
          and "ntu" in c.lower()
          and "pm" in c.lower()
      ),
      df.columns[10],
  )

  if not df.empty:
    df_sorted_rw = df.sort_values(by="Date")
    latest_rw = df_sorted_rw.iloc[-1]
    us_ph_latest = latest_rw.get(us_ph_avg_col, 0)
    ds_ph_latest = latest_rw.get(ds_ph_avg_col, 0)
    us_ntu_latest = latest_rw.get(us_ntu_avg_col, 0)
    ds_ntu_latest = latest_rw.get(ds_ntu_avg_col, 0)

    net_ph = ds_ph_latest - us_ph_latest
    net_ntu = ds_ntu_latest - us_ntu_latest

    rw_c1, rw_c2 = st.columns(2)
    with rw_c1:
      st.metric(
          label="pH Level (Latest)",
          value=f"US: {us_ph_latest}  |  DS: {ds_ph_latest}",
      )
      st.metric(
          label="Net Impact (pH)",
          value=f"{net_ph:+.2f}",
          delta="Acidic Shift" if net_ph < 0 else "Alkaline Shift",
          delta_color="inverse" if net_ph < 0 else "normal",
      )
    with rw_c2:
      st.metric(
          label="Turbidity (Latest)",
          value=f"US: {us_ntu_latest} NTU  |  DS: {ds_ntu_latest} NTU",
      )
      st.metric(
          label="Net Impact (Turbidity)",
          value=f"{net_ntu:+.1f} NTU",
          delta="Silt Addition" if net_ntu > 0 else "Clearer",
          delta_color="inverse" if net_ntu > 0 else "normal",
      )

    st.markdown("<br>", unsafe_allow_html=True)
    st.subheader("pH of Sg. Duri")

    ph_session_filter = st.selectbox(
        "Select Session for pH", options=["AM", "PM"], key="ph_session"
    )

    selected_us_ph = us_ph_am if ph_session_filter == "AM" else us_ph_pm
    selected_ds_ph = ds_ph_am if ph_session_filter == "AM" else ds_ph_pm

    fig_river_ph = go.Figure()
    fig_river_ph.add_trace(
        go.Scatter(
            x=df["Date"],
            y=df[selected_us_ph],
            name="Sg. Duri Upstream",
            mode="lines+markers",
            line=dict(color="#0284c7", width=2, shape="spline"),
        )
    )
    fig_river_ph.add_trace(
        go.Scatter(
            x=df["Date"],
            y=df[selected_ds_ph],
            name="Sg. Duri Downstream",
            mode="lines+markers",
            line=dict(color="#0f172a", width=2, shape="spline"),
        )
    )
    fig_river_ph.update_layout(
        plot_bgcolor="#ffffff",
        paper_bgcolor="rgba(0,0,0,0)",
        font=dict(color="#0f172a", family="Inter", size=11),
        xaxis=dict(
            title=dict(text="Date", font=dict(color="#0f172a", size=12)),
            showgrid=False,
            linecolor="#94a3b8",
            tickfont=dict(color="#0f172a", size=11),
            tickformat="%b %d",
            rangeslider=dict(visible=True, thickness=0.08),
        ),
        yaxis=dict(
            title=dict(text="pH Level", font=dict(color="#0f172a", size=11)),
            tickfont=dict(color="#0f172a", size=10),
            showgrid=True,
            gridcolor="rgba(100, 100, 100, 0.06)",
        ),
        margin=dict(l=30, r=30, t=30, b=60),
        height=380,
    )
    st.plotly_chart(
        fig_river_ph, use_container_width=True, config={"responsive": True}
    )

    st.markdown("<br>", unsafe_allow_html=True)
    st.subheader("Turbidity of Sg. Duri")

    ntu_session_filter = st.selectbox(
        "Select Session for Turbidity", options=["AM", "PM"], key="ntu_session"
    )

    selected_us_ntu = us_ntu_am if ntu_session_filter == "AM" else us_ntu_pm
    selected_ds_ntu = ds_ntu_am if ntu_session_filter == "AM" else ds_ntu_pm

    us_colors = [
        "#ef4444" if val > 250 else "#0284c7" for val in df[selected_us_ntu]
    ]
    ds_colors = [
        "#ef4444" if val > 250 else "#0f172a" for val in df[selected_ds_ntu]
    ]

    fig_river_ntu = go.Figure()
    fig_river_ntu.add_trace(
        go.Bar(
            x=df["Date"],
            y=df[selected_us_ntu],
            name="Sg. Duri Upstream",
            marker_color=us_colors,
        )
    )
    fig_river_ntu.add_trace(
        go.Bar(
            x=df["Date"],
            y=df[selected_ds_ntu],
            name="Sg. Duri Downstream",
            marker_color=ds_colors,
        )
    )
    fig_river_ntu.add_hline(
        y=250,
        line_dash="dash",
        line_color="#ef4444",
        annotation_text="Max Limit (250 NTU)",
        annotation_position="top right",
        annotation_font=dict(color="#ef4444", size=10),
    )
    fig_river_ntu.update_layout(
        barmode="group",
        plot_bgcolor="#ffffff",
        paper_bgcolor="rgba(0,0,0,0)",
        font=dict(color="#0f172a", family="Inter", size=11),
        xaxis=dict(
            title=dict(text="Date", font=dict(color="#0f172a", size=12)),
            showgrid=False,
            linecolor="#94a3b8",
            tickfont=dict(color="#0f172a", size=11),
            tickformat="%b %d",
            rangeslider=dict(visible=True, thickness=0.08),
        ),
        yaxis=dict(
            title=dict(
                text="Turbidity (NTU)", font=dict(color="#0f172a", size=11)
            ),
            tickfont=dict(color="#0f172a", size=10),
            showgrid=True,
            gridcolor="rgba(100, 100, 100, 0.06)",
        ),
        margin=dict(l=30, r=30, t=30, b=60),
        height=380,
    )
    st.plotly_chart(
        fig_river_ntu, use_container_width=True, config={"responsive": True}
    )

# ==========================================
# PAGE 4: CASES TRACKER
# ==========================================
elif selected_page == "Cases Tracker":
  st.markdown(
      "<h1 style='font-size: 26px; font-weight: 700; color: #0f172a;"
      " margin-bottom: 2px;'>⚠️ Environmental Cases Tracker</h1>",
      unsafe_allow_html=True,
  )

  if not df_cases.empty and status_col and date_col:
    df_filtered_cases = df_cases.copy()
    if len(selected_date_range) == 2:
      s_date, e_date = selected_date_range
      df_filtered_cases = df_filtered_cases[
          (df_filtered_cases[date_col].dt.date >= s_date)
          & (df_filtered_cases[date_col].dt.date <= e_date)
      ]
      date_range_label = (
          f"Range: {s_date.strftime('%d %b %Y')} –"
          f" {e_date.strftime('%d %b %Y')}"
      )
    else:
      date_range_label = "All Records"

    total_cases = len(df_filtered_cases)
    open_cases_selected = (
        len(
            df_filtered_cases[
                df_filtered_cases[status_col].isin(
                    ["No Action", "Proposed In Meeting", "Open"]
                )
            ]
        )
        if status_col
        else 0
    )
    proposed_cases = (
        len(
            df_filtered_cases[
                df_filtered_cases[status_col]
                .str.lower()
                .str.contains("proposed", na=False)
            ]
        )
        if status_col
        else 0
    )

    closed_col = next(
                (
                    c
                    for c in df_cases.columns
                    if "closed" in c.lower() and "date" in c.lower()
                ),
                None,
            )

    if closed_col and len(selected_date_range) == 2:
                s_date, e_date = selected_date_range
                df_cases[closed_col] = parse_mixed_dates(df_cases[closed_col])
                closed_cases_df = df_cases[
                    df_cases[status_col]
                    .str.lower()
                    .str.contains("closed", na=False)
                    & (df_cases[closed_col].dt.date >= s_date)
                    & (df_cases[closed_col].dt.date <= e_date)
                ]
    else:
                closed_cases_df = df_filtered_cases[
                    df_filtered_cases[status_col]
                    .str.lower()
                    .str.contains("closed", na=False)
                ]

    closed_cases = len(closed_cases_df)

    c1, c2, c3, c4 = st.columns(4)
    with c1:
      st.metric(
          label="Total Cases (Month)",
          value=total_cases,
          delta=date_range_label,
      )
    with c2:
      st.metric(
          label="Open Cases (Month)",
          value=open_cases_selected,
          delta="Requires Action",
      )
    with c3:
      st.metric(
          label="Proposed in Meeting",
          value=proposed_cases,
          delta="Under Review",
          delta_color="off",
      )
    with c4:
      st.metric(
          label="Closed Cases",
          value=closed_cases,
          delta="Action Completed (Incl. Carry Forward)",
          delta_color="normal",
      )

    st.markdown("<br><hr><br>", unsafe_allow_html=True)

    col_t, col_d = st.columns([1.2, 1])

    with col_t:
      st.subheader("📋 Cases Summary Matrix Table (Selected Period)")
      if not df_filtered_cases.empty and loc_col and issue_col and status_col:
        matrix_table = pd.crosstab(
            index=[df_filtered_cases[loc_col], df_filtered_cases[issue_col]],
            columns=df_filtered_cases[status_col],
            margins=True,
            margins_name="Total",
        )
        st.dataframe(matrix_table, use_container_width=True)
      else:
        st.info("No cases found within the selected date filter range.")

    with col_d:
      st.subheader("🍩 Case Status Distribution (Month)")
      if len(selected_date_range) == 2:
        st.caption(
            f"📅 Date Range Evaluated:"
            f" **{selected_date_range[0].strftime('%d %b %Y')} to"
            f" {selected_date_range[1].strftime('%d %b %Y')}**"
        )
      else:
        st.caption("📅 Date Range Evaluated: **All Records**")

      df_chart_cases = pd.concat(
    [df_filtered_cases, closed_cases_df], ignore_index=True
).drop_duplicates()
      if not df_chart_cases.empty and status_col:
        status_counts = (
            df_chart_cases[status_col].value_counts().reset_index()
        )
        status_counts.columns = ["Status", "Count"]

        fig_donut = px.pie(
            status_counts,
            values="Count",
            names="Status",
            hole=0.5,
            color="Status",
            color_discrete_map={
                "No Action": "#ef4444",
                "Proposed In Meeting": "#f59e0b",
                "Closed": "#10b981",
            },
        )
        fig_donut.update_layout(
            plot_bgcolor="#ffffff",
            paper_bgcolor="rgba(0,0,0,0)",
            font=dict(color="#0f172a", family="Inter", size=11),
            legend=dict(
                orientation="h",
                yanchor="bottom",
                y=-0.2,
                xanchor="center",
                x=0.5,
            ),
            margin=dict(l=20, r=20, t=20, b=30),
            height=320,
        )
        st.plotly_chart(
            fig_donut, use_container_width=True, config={"responsive": True}
        )
      else:
        st.warning("No data available for donut chart in this date range.")

    st.subheader("🔄 Carry Forward Cases")
    if len(selected_date_range) == 2 and status_col and date_col:
        s_date, e_date = selected_date_range
        df_cases_cf = df_cases.copy()
        df_cases_cf[date_col] = parse_mixed_dates(df_cases_cf[date_col])
        if closed_col:
            df_cases_cf[closed_col] = parse_mixed_dates(df_cases_cf[closed_col])
        
        not_closed_mask = ~df_cases_cf[status_col].str.lower().str.contains("closed", na=False)
        raised_before_mask = df_cases_cf[date_col].dt.date < s_date
        
        if closed_col:
            closed_in_period_mask = (
            df_cases_cf[status_col].str.lower().str.contains("closed", na=False)
            & (df_cases_cf[closed_col].dt.date >= s_date)
            & (df_cases_cf[closed_col].dt.date <= e_date)
            )
            cf_df = df_cases_cf[raised_before_mask & (not_closed_mask | closed_in_period_mask)]
        else:
            cf_df = df_cases_cf[raised_before_mask & not_closed_mask]
    
        if not cf_df.empty:
            st.dataframe(cf_df, use_container_width=True, hide_index=True)
        else:
            st.info("No carry forward cases found for the selected date range.")
    else:
        st.info("Select a valid start and end date to view carry forward cases.")


# ==========================================
# PAGE 5: MONTHLY MONITORING RECORD (FILTERED BY MONTH)
# ==========================================
elif selected_page == "Monthly Monitoring Record":
  st.markdown(
      "<h1 style='font-size: 26px; font-weight: 700; color: #0f172a;"
      " margin-bottom: 2px;'>🗺️ RBA Mining EIA Master Topography Map</h1>",
      unsafe_allow_html=True,
  )

  master_coords = {
      "WQ1": (5.63544, 101.05941, "River Monitoring"),
      "WQ2": (5.63369, 101.05975, "River Monitoring"),
      "WQ3": (5.63216, 101.07157, "River Monitoring"),
      "WQ4": (5.62686, 101.07851, "River Monitoring"),
      "WQ5": (5.62983, 101.08350, "River Monitoring"),
      "WQ6": (5.62416, 101.07847, "River Monitoring"),
      "WQ7": (5.62293, 101.07244, "River Monitoring"),
      "WQ8": (5.61956, 101.08815, "River Monitoring"),
      "Final Discharge": (5.63367, 101.07182, "Discharge Point"),
      "GW": (5.63561, 101.07193, "Groundwater"),
      "ANV": (5.63692, 101.09836, "Ambient Noise/Air"),
  }

  stations_list = list(master_coords.keys())

  selected_station = st.selectbox(
      "🔍 Pilih Stesen untuk Zoom Lokasi & Semakan Keputusan Makmal:",
      options=stations_list,
  )

  st_lat, st_lon, st_type = master_coords[selected_station]

  station_data = pd.DataFrame()
  raw_status_val = "Non-Active"

  try:
    if not df_monthly_raw.empty:
      stat_id_col = next(
          (c for c in df_monthly_raw.columns if "station" in c.lower()), None
      )
      stat_status_col = next(
          (c for c in df_monthly_raw.columns if "status" in c.lower()), None
      )
      month_col_monthly = next(
          (c for c in df_monthly_raw.columns if "month" in c.lower()), None
      )

      if stat_id_col:
        # Tapis mengikut stesen terpilih
        matched_rows = df_monthly_raw[
            df_monthly_raw[stat_id_col]
            .astype(str)
            .str.strip()
            .str.upper()
            == selected_station.upper()
        ]

        # Tapis pula mengikut bulan yang dipilih di sidebar (jika kolum bulan wujud)
        if month_col_monthly and not matched_rows.empty:
          matched_rows = matched_rows[
              matched_rows[month_col_monthly]
              .astype(str)
              .str.strip()
              .str.title()
              == selected_month.title()
          ]

        if not matched_rows.empty:
          station_data = matched_rows
          if stat_status_col:
            raw_status_val = str(
                matched_rows[stat_status_col].iloc[0]
            ).strip()
  except Exception:
    pass

  m = folium.Map(
      location=[st_lat, st_lon],
      zoom_start=14,
      tiles="https://{s}.tile.opentopomap.org/{z}/{x}/{y}.png",
      attr="OpenTopoMap",
  )

  for st_name, (lat, lon, s_type) in master_coords.items():
    st_status_str = "Non-Active"
    try:
      if not df_monthly_raw.empty:
        stat_id_col = next(
            (c for c in df_monthly_raw.columns if "station" in c.lower()), None
        )
        stat_status_col = next(
            (c for c in df_monthly_raw.columns if "status" in c.lower()), None
        )
        month_col_monthly = next(
            (c for c in df_monthly_raw.columns if "month" in c.lower()), None
        )

        if stat_id_col:
          m_rows = df_monthly_raw[
              df_monthly_raw[stat_id_col]
              .astype(str)
              .str.strip()
              .str.upper()
              == st_name.upper()
          ]
          if month_col_monthly and not m_rows.empty:
            m_rows = m_rows[
                m_rows[month_col_monthly]
                .astype(str)
                .str.strip()
                .str.title()
                == selected_month.title()
            ]

          if not m_rows.empty and stat_status_col:
            st_status_str = str(m_rows[stat_status_col].iloc[0]).strip()
    except:
      pass

    st_is_active = (
        "active" in st_status_str.lower() or "pending" in st_status_str.lower()
    )
    icon_color = "green" if st_is_active else "red"
    popup_txt = (
        f"<b>Stesen: {st_name}</b><br>Kategori: {s_type}<br>Status:"
        f" {st_status_str} ({selected_month})"
    )

    if st_name == selected_station:
      folium.Marker(
          location=[lat, lon],
          popup=popup_txt,
          tooltip=f"🎯 SELECTED: {st_name}",
          icon=folium.Icon(color="blue", icon="star"),
      ).add_to(m)
    else:
      folium.Marker(
          location=[lat, lon],
          popup=popup_txt,
          tooltip=st_name,
          icon=folium.Icon(color=icon_color, icon="info-sign"),
      ).add_to(m)

  st_folium(m, width="100%", height=450)

  st.markdown("<br>", unsafe_allow_html=True)

  if "pending" in raw_status_val.lower():
    status_badge = (
        f"<span class='badge-alert'>🟡 {raw_status_val} (Sampled)</span>"
    )
  elif "active" in raw_status_val.lower():
    status_badge = f"<span class='badge-pass'>🟢 {raw_status_val}</span>"
  else:
    status_badge = f"<span class='badge-breach'>🔴 {raw_status_val}</span>"

  c_m1, c_m2, c_m3, c_m4 = st.columns(4)
  with c_m1:
    st.metric(label="Station ID", value=selected_station)
  with c_m2:
    st.metric(label="Category", value=st_type)
  with c_m3:
    st.markdown(
        f"<div style='background: #ffffff; border: 1px solid #e2e8f0; padding:"
        f" 16px; border-radius: 14px;'><p style='font-size: 11px; color:"
        f" #64748b; font-weight: 600; margin: 0;'>SAMPLING STATUS"
        f" ({selected_month})</p><div"
        f" style='margin-top: 6px;'>{status_badge}</div></div>",
        unsafe_allow_html=True,
    )
  with c_m4:
    st.metric(
        label="GPS Coordinates", value=f"{st_lat:.4f}°N, {st_lon:.4f}°E"
    )

  st.markdown("<br>", unsafe_allow_html=True)
  st.subheader(
      f"📈 Keputusan Analisis Parameter Makmal — Stesen {selected_station}"
      f" ({selected_month})"
  )

  if not station_data.empty:
    st.dataframe(station_data, use_container_width=True)
  else:
    st.info(
        f"📌 Tiada rekod bagi stesen **{selected_station}** untuk bulan"
        f" **{selected_month}**. Status ditanda sebagai **Non-Active** (Tiada"
        " Dummy Data)."
    )
# ==========================================
# PAGE 6: DATA ENTRY (AUTO-SYNC TO GOOGLE SHEETS)
# ==========================================
if selected_page == "📝 Data Entry":
  if not require_eo_login():
    st.stop()

  top_l, top_r = st.columns([5, 1])
  with top_r:
    if st.button("🚪 Logout EO", use_container_width=True):
      st.session_state["eo_logged_in"] = False
      st.rerun()
    st.markdown(
      "<h1 style='font-size: 26px; font-weight: 700; color: #0f172a;"
      " margin-bottom: 2px;'>📝 Field Data Entry & Auto-Sync</h1>",
      unsafe_allow_html=True,
  )
  st.markdown(
      "<p style='color: #64748b; font-size: 13px; margin-bottom: 20px;'>Data"
      " yang dihantar akan dikira secara automatik (Average & BMP"
      " Performance), direkodkan ke Google Sheets, dan terus dikemas kini pada"
      " papan pemuka.</p>",
      unsafe_allow_html=True,
  )

  tab1, tab2, tab3 = st.tabs([
      "🌊 Daily log 2026",
      "⚠️ Cases tracker",
      "🗺️ Monthly Sampling",
  ])

  # ==========================================
  # TAB 1: DAILY LOG 2026
  # ==========================================
  with tab1:
    with st.form("daily_log_form", clear_on_submit=True):
      st.subheader("Rekod Pemantauan Harian")

      c_top1, c_top2 = st.columns(2)
      entry_date = c_top1.date_input(
          "Tarikh (Date)", value=datetime.date.today()
      )
      weather = c_top2.selectbox(
          "Cuaca (Weather)",
          ["Sunny", "Light Rain", "Heavy Rain", "Cloudy"],
          index=None,
          placeholder="Pilih cuaca...",
      )

      st.markdown("---")
      st.markdown("**1. Sg. Duri Upstream (US)**")
      u1, u2, u3, u4 = st.columns(4)
      us_ph_am = u1.number_input("US pH AM", min_value=0.0, max_value=14.0, value=None, step=0.01, placeholder="cth. 6.80")
      us_ph_pm = u2.number_input("US pH PM", min_value=0.0, max_value=14.0, value=None, step=0.01, placeholder="cth. 6.90")
      us_ntu_am = u3.number_input("US NTU AM", min_value=0.0, value=None, step=0.1, placeholder="NTU")
      us_ntu_pm = u4.number_input("US NTU PM", min_value=0.0, value=None, step=0.1, placeholder="NTU")

      st.markdown("**2. Sg. Duri Downstream (DS)**")
      d1, d2, d3, d4 = st.columns(4)
      ds_ph_am = d1.number_input("DS pH AM", min_value=0.0, max_value=14.0, value=None, step=0.01, placeholder="cth. 6.80")
      ds_ph_pm = d2.number_input("DS pH PM", min_value=0.0, max_value=14.0, value=None, step=0.01, placeholder="cth. 6.90")
      ds_ntu_am = d3.number_input("DS NTU AM", min_value=0.0, value=None, step=0.1, placeholder="NTU")
      ds_ntu_pm = d4.number_input("DS NTU PM", min_value=0.0, value=None, step=0.1, placeholder="NTU")

      st.markdown("**3. Final Discharge Point (FDP)**")
      f1, f2, f3, f4 = st.columns(4)
      fdp_ph_am = f1.number_input("FDP pH AM", min_value=0.0, max_value=14.0, value=None, step=0.01, placeholder="cth. 7.00")
      fdp_ph_pm = f2.number_input("FDP pH PM", min_value=0.0, max_value=14.0, value=None, step=0.01, placeholder="cth. 7.00")
      fdp_ntu_am = f3.number_input("FDP NTU AM", min_value=0.0, value=None, step=0.1, placeholder="NTU")
      fdp_ntu_pm = f4.number_input("FDP NTU PM", min_value=0.0, value=None, step=0.1, placeholder="NTU")

      st.markdown("---")
      st.markdown("**4. Rekod Isu Harian & Status BMP**")
      i1, i2, i3, i4 = st.columns(4)
      issue_found = i1.number_input("Issue found", min_value=0, value=None, step=1, placeholder="0")
      ongoing_case = i2.number_input("Ongoing case", min_value=0, value=None, step=1, placeholder="0")
      corrective_action = i3.number_input("Corrective action", min_value=0, value=None, step=1, placeholder="0")
      case_closed = i4.number_input("Case Closed", min_value=0, value=None, step=1, placeholder="0")

      remarks = st.text_input(
          "Remarks (Kosongkan jika tiada)",
          placeholder="Contoh: Slope failure (CH300)",
      )

      b1, b2, b3 = st.columns(3)
      bmp_okay = b1.number_input("BMP Okay", min_value=0, value=None, step=1, placeholder="0")
      bmp_maint = b2.number_input("BMP Need Maintenance", min_value=0, value=None, step=1, placeholder="0")
      ntu_limit = b3.number_input("NTU Limit", min_value=0.0, value=None, step=1.0, placeholder="cth. 250.0")

      submitted_daily = st.form_submit_button(
          "💾 Save ", use_container_width=True
      )

      if submitted_daily:
        # Hanya Weather & bacaan air yang wajib diisi
        required_vals = {
            "Weather": weather,
            "US pH AM": us_ph_am, "US pH PM": us_ph_pm, "US NTU AM": us_ntu_am, "US NTU PM": us_ntu_pm,
            "DS pH AM": ds_ph_am, "DS pH PM": ds_ph_pm, "DS NTU AM": ds_ntu_am, "DS NTU PM": ds_ntu_pm,
            "FDP pH AM": fdp_ph_am, "FDP pH PM": fdp_ph_pm, "FDP NTU AM": fdp_ntu_am, "FDP NTU PM": fdp_ntu_pm,
        }
        missing = [k for k, v in required_vals.items() if v is None]
        if missing:
          st.warning(f"⚠️ Sila isi medan wajib dahulu: {', '.join(missing)}")
          st.stop()

        # Medan optional: kalau biar kosong, auto guna nilai default ini
        issue_found_val = int(issue_found) if issue_found is not None else 0
        ongoing_case_val = int(ongoing_case) if ongoing_case is not None else 0
        corrective_action_val = int(corrective_action) if corrective_action is not None else 0
        case_closed_val = int(case_closed) if case_closed is not None else 0
        bmp_okay_val = int(bmp_okay) if bmp_okay is not None else 0
        bmp_maint_val = int(bmp_maint) if bmp_maint is not None else 0
        ntu_limit_val = float(ntu_limit) if ntu_limit is not None else 250.0

        try:
          existing_df = conn.read(worksheet="Daily log 2026", ttl=0)

          avg_us_ph = round((float(us_ph_am) + float(us_ph_pm)) / 2, 3)
          avg_ds_ph = round((float(ds_ph_am) + float(ds_ph_pm)) / 2, 3)
          avg_fdp_ph = round((float(fdp_ph_am) + float(fdp_ph_pm)) / 2, 3)

          avg_us_ntu = round((float(us_ntu_am) + float(us_ntu_pm)) / 2, 3)
          avg_ds_ntu = round((float(ds_ntu_am) + float(ds_ntu_pm)) / 2, 3)
          avg_fdp_ntu = round((float(fdp_ntu_am) + float(fdp_ntu_pm)) / 2, 3)

          total_bmp = bmp_okay_val + bmp_maint_val
          bmp_perf_val = round((bmp_okay_val / total_bmp) * 100) if total_bmp > 0 else 0
          bmp_perf_str = f"{bmp_perf_val}%"

          new_row = pd.DataFrame([{
              "Date": entry_date.strftime("%Y-%m-%d"),
              "Year": entry_date.year,
              "Weather": weather,
              "Sg.Duri US pH AM": float(us_ph_am),
              "Sg.Duri US pH PM": float(us_ph_pm),
              "Sg.Duri US NTU AM": float(us_ntu_am),
              "Sg.Duri US NTU PM": float(us_ntu_pm),
              "Sg.Duri DS pH AM": float(ds_ph_am),
              "Sg.Duri DS pH PM": float(ds_ph_pm),
              "Sg.Duri DS NTU AM": float(ds_ntu_am),
              "Sg.Duri DS NTU PM": float(ds_ntu_pm),
              "FDP pH AM": float(fdp_ph_am),
              "FDP pH PM": float(fdp_ph_pm),
              "FDP NTU AM": float(fdp_ntu_am),
              "FDP NTU PM": float(fdp_ntu_pm),
              "Issue found": issue_found_val,
              "Remarks": remarks,
              "Ongoing case": ongoing_case_val,
              "Corrective action": corrective_action_val,
              "Case Closed": case_closed_val,
              "Avg pH Sg. Duri US": avg_us_ph,
              "Avg pH Sg. Duri DS": avg_ds_ph,
              "Avg pH FDP": avg_fdp_ph,
              "Avg NTU Sg.Duri US": avg_us_ntu,
              "Avg NTU Sg. Duri DS": avg_ds_ntu,
              "Avg NTU FDP": avg_fdp_ntu,
              "NTU Limit": ntu_limit_val,
              "BMP Okay": bmp_okay_val,
              "BMP Need Maintenance": bmp_maint_val,
              "BMP Perfomance": bmp_perf_str,
          }])

          updated_df = pd.concat([existing_df, new_row], ignore_index=True)
          conn.update(worksheet="Daily log 2026", data=updated_df)

          st.cache_data.clear()
          st.success(
              f"✅ Data berjaya disimpan! (Avg pH FDP: {avg_fdp_ph} | Avg NTU"
              f" FDP: {avg_fdp_ntu} | BMP Performance: {bmp_perf_str})"
          )
          st.rerun()
        except Exception as e:
          st.error(f"Gagal menyimpan ke Daily log 2026: {e}")
  # ==========================================
  # TAB 2: CASES TRACKER
  # ==========================================
  with tab2:
    st.subheader("Daftar Kes / Isu Baru & Kemas Kini Status (Cases tracker)")
    st.markdown(
        "<p style='color: #64748b; font-size: 13px;'>Nota: Status 'No action'"
        " dan 'Proposed in meeting' akan dikira secara automatik sebagai Open"
        " Cases di Dashboard.</p>",
        unsafe_allow_html=True,
    )

    entry_mode = st.radio(
        "Pilih Mod Operasi Kes",
        ["Daftar Kes Baharu", "Kemas Kini Status Kes Sedia Ada"],
        horizontal=True,
    )

    if entry_mode == "Daftar Kes Baharu":
      with st.form("form_cases_tracker_new", clear_on_submit=True):
        col_c1, col_c2 = st.columns(2)
        with col_c1:
          case_date = st.date_input("Date Raised", value=datetime.date.today())
        with col_c2:
          case_status = st.selectbox(
              "Status", ["No action", "Proposed in meeting", "Closed"]
          )

        case_issue = st.text_input(
            "Issue", placeholder="Contoh: Slope Erosion / Clogged Drain"
        )
        case_location = st.text_input(
            "Location", placeholder="Contoh: Bukit Adam (CH300)"
        )

        submit_case = st.form_submit_button(
            "💾 Save ", use_container_width=True
        )

        if submit_case:
          if case_issue and case_location:
            try:
              existing_cases = conn.read(worksheet="Cases tracker", ttl=0)
              new_row_case = pd.DataFrame([{
                  "Date Raised": case_date.strftime("%Y-%m-%d"),
                  "Issue": case_issue,
                  "Location": case_location,
                  "Status": case_status,
              }])
              updated_cases_df = pd.concat(
                  [existing_cases, new_row_case], ignore_index=True
              )
              conn.update(worksheet="Cases tracker", data=updated_cases_df)
              st.cache_data.clear()
              st.success("✅ Kes baharu berjaya direkodkan ke Cases tracker!")
              st.rerun()
            except Exception as e:
              st.error(f"❌ Ralat semasa menyimpan data: {e}")
          else:
            st.warning("⚠️ Sila isi maklumat Issue dan Location.")

    else:
      try:
        current_cases = conn.read(worksheet="Cases tracker", ttl=0)
      except Exception:
        current_cases = df_cases_raw.copy()

      if current_cases.empty:
        st.info("Tiada rekod kes sedia ada dalam pangkalan data untuk dikemas kini.")
      else:
        with st.form("form_cases_tracker_update"):
          issue_col = next(
              (c for c in current_cases.columns if "issue" in c.lower()),
              current_cases.columns[1]
              if len(current_cases.columns) > 1
              else current_cases.columns[0],
          )
          loc_col = next(
              (c for c in current_cases.columns if "loc" in c.lower()), None
          )
          status_col = next(
              (c for c in current_cases.columns if "status" in c.lower()),
              "Status",
          )

          # Papar Issue + Location + Status semasa supaya senang kenal pasti kalau ada isu yang sama
          case_options = {}
          for idx, row in current_cases.iterrows():
            loc_str = f" | {row[loc_col]}" if loc_col and pd.notna(row[loc_col]) else ""
            stat_str = f" [{row[status_col]}]" if status_col in current_cases.columns else ""
            label = f"Row {idx + 1}: {row[issue_col]}{loc_str}{stat_str}"
            case_options[label] = idx

          selected_label = st.selectbox(
              "Pilih Isu / Kes yang Ingin Dikemas Kini",
              list(case_options.keys()),
          )
          new_status = st.selectbox(
              "Status Baharu",
              ["Proposed in meeting", "Closed", "No action"],
          )

          update_case_btn = st.form_submit_button(
              "🔄 Kemas Kini Status Kes", use_container_width=True
          )

          if update_case_btn:
            try:
              target_idx = case_options[selected_label]
              current_cases.at[target_idx, status_col] = new_status
              conn.update(worksheet="Cases tracker", data=current_cases)
              st.cache_data.clear()
              st.success(
                  f"✅ Status kes berjaya dikemas kini kepada '{new_status}'!"
              )
              st.rerun()
            except Exception as e:
              st.error(f"❌ Ralat semasa mengemas kini status: {e}")

  # ==========================================
  # TAB 3: MONTHLY SAMPLING
  # ==========================================
  with tab3:
    st.subheader("Rekod Persampelan Bulanan (Monthly Sampling)")

    m_c1, m_c2, m_c3 = st.columns(3)
    m_year = m_c1.number_input(
        "Year", min_value=2024, max_value=2035, value=datetime.date.today().year, step=1
    )
    all_months = list(calendar.month_name)[1:]
    curr_m_idx = all_months.index(datetime.date.today().strftime("%B"))
    m_month = m_c2.selectbox("Month", all_months, index=curr_m_idx)

    stations_options = [
        "WQ1",
        "WQ2",
        "WQ3",
        "WQ4",
        "WQ5",
        "WQ6",
        "WQ7",
        "WQ8",
        "Final Discharge",
        "GW",
        "ANV",
    ]
    m_station = m_c3.selectbox("Station Id", stations_options)

    m_status = st.selectbox(
        "Status Persampelan",
        ["Not Active", "Lab Pending", "Active"],
        help=(
            "Pilih 'Active' untuk mengisi keputusan parameter makmal. Bagi"
            " 'Not Active' atau 'Lab Pending', terus tekan Simpan."
        ),
    )

    with st.form("monthly_sampling_form", clear_on_submit=True):
      param_data = {}
      if m_status == "Active":
        st.markdown("---")
        st.markdown(
            f"**🧪 Masukkan Keputusan Parameter Makmal bagi Stesen {m_station}**"
        )
        p1, p2, p3 = st.columns(3)
        param_data["pH"] = p1.number_input(
            "pH", min_value=0.0, max_value=14.0, value=7.00, step=0.01
        )
        param_data["Turbidity (NTU)"] = p2.number_input(
            "Turbidity (NTU)", min_value=0.0, value=10.0, step=0.1
        )
        param_data["TSS (mg/L)"] = p3.number_input(
            "TSS (mg/L)", min_value=0.0, value=25.0, step=0.1
        )

        p4, p5, p6 = st.columns(3)
        param_data["DO (mg/L)"] = p4.number_input(
            "DO (mg/L)", min_value=0.0, value=6.5, step=0.1
        )
        param_data["BOD (mg/L)"] = p5.number_input(
            "BOD (mg/L)", min_value=0.0, value=3.0, step=0.1
        )
        param_data["COD (mg/L)"] = p6.number_input(
            "COD (mg/L)", min_value=0.0, value=15.0, step=0.1
        )

        p7, p8 = st.columns(2)
        param_data["Ammoniacal Nitrogen (mg/L)"] = p7.number_input(
            "Ammoniacal Nitrogen (mg/L)", min_value=0.0, value=0.1, step=0.01
        )
        param_data["Oil & Grease (mg/L)"] = p8.number_input(
            "Oil & Grease (mg/L)", min_value=0.0, value=1.0, step=0.1
        )
      else:
        st.info(
            f"ℹ️ Status dipilih ialah **{m_status}**. Tiada input parameter"
            " diperlukan—tekan butang simpan di bawah untuk merekodkan status"
            " stesen."
        )

      submitted_monthly = st.form_submit_button(
          "💾 Save ", use_container_width=True
      )

      if submitted_monthly:
        try:
          existing_monthly = conn.read(worksheet="Monthly Sampling", ttl=0)

          row_dict = {
              "Year": int(m_year),
              "Month": m_month,
              "Station Id": m_station,
              "Status": m_status,
          }
          if m_status == "Active":
            row_dict.update(param_data)

          new_monthly = pd.DataFrame([row_dict])

          if not existing_monthly.empty and all(
              col in existing_monthly.columns
              for col in ["Year", "Month", "Station Id"]
          ):
            mask = (
                (existing_monthly["Year"].astype(str) == str(int(m_year)))
                & (
                    existing_monthly["Month"].astype(str).str.strip().str.title()
                    == m_month.title()
                )
                & (
                    existing_monthly["Station Id"]
                    .astype(str)
                    .str.strip()
                    .str.upper()
                    == m_station.upper()
                )
            )
            if mask.any():
              existing_monthly = existing_monthly[~mask]

          updated_monthly = pd.concat(
              [existing_monthly, new_monthly], ignore_index=True
          )
          conn.update(worksheet="Monthly Sampling", data=updated_monthly)

          st.cache_data.clear()
          st.success(
              f"✅ Rekod stesen **{m_station}** ({m_month} {m_year}) berjaya"
              f" disimpan dengan status **{m_status}**!"
          )
          st.rerun()
        except Exception as e:
          st.error(f"Gagal mengemas kini Monthly Sampling: {e}")
