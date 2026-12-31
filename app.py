import streamlit as st
import pandas as pd
import numpy as np
import plotly.express as px
import plotly.graph_objects as go
from pathlib import Path
import re
import os

# =========================================================
# 1. KONFIGURASI
# =========================================================

st.set_page_config(
    page_title="Fuboru | Business Analytics",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded"
)

# Lokasi file Excel di repository GitHub
BASE_DIR = Path(__file__).parent
EXCEL_FILE = BASE_DIR / "01_Data_Sales_2026_Dummy.xlsx"

SHEETS = [
    "Master_Cabang",
    "Master_Salesman",
    "Master_Customer",
    "Master_Barang",
    "Sales_Plan",
    "Realisasi_Visit",
    "Master_Order",
    "Detail_Order"
]

# =========================================================
# 2. CSS
# =========================================================

st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=DM+Sans:wght@400;500;600;700;800&display=swap');

html, body, [class*="css"] {
    font-family: 'DM Sans', sans-serif;
}

.stApp {
    background: #f3f6fb;
    color: #172033;
}

.block-container {
    max-width: 1500px;
    padding: 2rem 2.5rem 3rem 2.5rem;
}

[data-testid="stSidebar"] {
    background: #101c36;
}

[data-testid="stSidebar"] * {
    color: #f4f7ff !important;
}

[data-testid="stMetric"] {
    background: white;
    border: 1px solid #e4eaf3;
    border-radius: 14px;
    padding: 18px;
    box-shadow: 0 4px 15px rgba(25,42,75,.04);
}

[data-testid="stMetricLabel"] {
    color: #66738a !important;
    font-weight: 600;
}

[data-testid="stMetricValue"] {
    color: #172b52 !important;
    font-weight: 800;
}

div[data-testid="stPlotlyChart"] {
    background: white;
    border: 1px solid #e4eaf3;
    border-radius: 14px;
    padding: 10px;
}

div[data-testid="stDataFrame"] {
    background: white;
    border-radius: 12px;
}

div.stButton > button {
    background: #2457c5;
    color: white;
    border: none;
    border-radius: 9px;
    font-weight: 700;
}

div.stButton > button:hover {
    background: #173f9b;
    color: white;
}

.hero {
    background: linear-gradient(120deg, #101c36, #234b91);
    padding: 30px;
    border-radius: 18px;
    margin-bottom: 22px;
    color: white;
}

.hero h1 {
    color: white !important;
    font-size: 29px;
    font-weight: 800;
    margin: 0;
}

.hero p {
    color: #dbe7ff;
    margin-top: 8px;
}

.note {
    background: #eaf1ff;
    border-left: 4px solid #3769cc;
    padding: 13px 16px;
    border-radius: 8px;
    margin: 12px 0;
    color: #263e69;
}

.warning {
    background: #fff4e5;
    border-left: 4px solid #e69a24;
    padding: 13px 16px;
    border-radius: 8px;
    margin: 12px 0;
    color: #684313;
}

.good {
    background: #e9f7ef;
    border-left: 4px solid #299b61;
    padding: 13px 16px;
    border-radius: 8px;
    margin: 12px 0;
    color: #195c3c;
}

h1, h2, h3 {
    color: #172033 !important;
    font-weight: 800 !important;
}

hr {
    border-color: #e4eaf3;
}
</style>
""", unsafe_allow_html=True)


# =========================================================
# 3. FUNGSI BANTUAN
# =========================================================

def norm(x):
    return re.sub(r"[^a-z0-9]", "", str(x).lower())


def find_col(df, candidates):
    """Mencari nama kolom berdasarkan beberapa kemungkinan."""
    if df is None or df.empty:
        return None

    cols = list(df.columns)
    normalized = {norm(c): c for c in cols}

    for candidate in candidates:
        key = norm(candidate)
        if key in normalized:
            return normalized[key]

    for candidate in candidates:
        key = norm(candidate)
        for c in cols:
            if key in norm(c):
                return c

    return None


def numeric(series):
    """Mengubah nilai menjadi numerik."""
    return pd.to_numeric(
        series.astype(str).str.replace(",", "", regex=False),
        errors="coerce"
    )


def money(value):
    if pd.isna(value):
        return "Rp0"
    return "Rp{:,.0f}".format(value).replace(",", ".")


def pct(value):
    if pd.isna(value):
        return "0,00%"
    return f"{value:.2f}%".replace(".", ",")


def safe_merge(left, right, left_key, right_key=None):
    if left_key is None:
        return left.copy()

    if right_key is None:
        right_key = left_key

    if left_key not in left.columns or right_key not in right.columns:
        return left.copy()

    return left.merge(
        right,
        left_on=left_key,
        right_on=right_key,
        how="left",
        suffixes=("", "_master")
    )

# =========================================================
# 3. LOKASI FILE EXCEL DI GITHUB REPOSITORY
# =========================================================

BASE_DIR = Path(__file__).parent

EXCEL_FILE = BASE_DIR / "01_Data_Sales_2026_Dummy.xlsx"


def get_excel_files():
    if EXCEL_FILE.exists():
        return [EXCEL_FILE]
    return []


# =========================================================
# 4. MEMBACA EXCEL DARI GITHUB REPOSITORY
# =========================================================

@st.cache_data(show_spinner="Membaca data Excel...")
def load_excel(file_path, modified_time):
    data = pd.read_excel(
        file_path,
        sheet_name=None
    )

    return {
        name: df.copy()
        for name, df in data.items()
        if name != "Petunjuk"
    }


files = get_excel_files()

if not files:
    st.error(
        "File Excel tidak ditemukan di repository GitHub. "
        "Pastikan 01_Data_Sales_2026_Dummy.xlsx "
        "berada satu folder dengan app.py."
    )
    st.stop()


selected_file = files[0]

st.sidebar.success(
    f"Dataset: {selected_file.name}"
)


try:
    data = load_excel(
        str(selected_file),
        os.path.getmtime(selected_file)
    )

except Exception as e:
    st.error(f"Gagal membaca Excel: {e}")
    st.stop()


# =========================================================
# 5. VALIDASI SHEET
# =========================================================

missing_sheets = [
    s for s in SHEETS
    if s not in data
]

if missing_sheets:
    st.error(f"Sheet tidak ditemukan: {missing_sheets}")
    st.write("Sheet yang tersedia:", list(data.keys()))
    st.stop()


# =========================================================
# 5. AMBIL TABEL
# =========================================================

branch = data["Master_Cabang"].copy()
salesman = data["Master_Salesman"].copy()
customer = data["Master_Customer"].copy()
product = data["Master_Barang"].copy()
plan = data["Sales_Plan"].copy()
visit = data["Realisasi_Visit"].copy()
orders = data["Master_Order"].copy()
detail = data["Detail_Order"].copy()

# =========================================================
# 6. DETEKSI KOLOM
# =========================================================

CB = find_col(branch, ["Kode Cabang"])
BN = find_col(branch, ["Nama Cabang"])

SC = find_col(salesman, ["Kode Sales", "Kode Salesman"])
SN = find_col(salesman, ["Nama Sales", "Nama Salesman"])
SCB = find_col(salesman, ["Kode Cabang"])

CC = find_col(customer, ["Kode Customer"])
CN = find_col(customer, ["Nama Customer"])
CCB = find_col(customer, ["Kode Cabang"])
LIMIT = find_col(customer, ["Kredit Limit", "Credit Limit"])
BALANCE = find_col(customer, ["Saldo Piutang Awal", "Saldo Piutang"])

VS = find_col(visit, ["Kode Sales", "Kode Salesman"])
VC = find_col(visit, ["Kode Customer"])
VI = find_col(visit, ["Kode Visit"])
VIN = find_col(visit, ["Clock In"])
VOUT = find_col(visit, ["Clock Out"])

PLAN_ID = find_col(plan, ["Kode Plan", "Kode Sales Plan"])
PLAN_SALES = find_col(plan, ["Kode Sales", "Kode Salesman"])

ORDER_ID = find_col(orders, ["Kode Order"])
ORDER_VISIT = find_col(orders, ["Kode Visit"])
ORDER_CUSTOMER = find_col(orders, ["Kode Customer"])
ORDER_DATE = find_col(orders, ["Tanggal Order", "Tanggal"])
ORDER_TOTAL = find_col(
    orders,
    ["Total Order", "Grand Total", "Total Penjualan", "Nilai Order"]
)

DETAIL_ORDER_ID = find_col(detail, ["Kode Order"])
DETAIL_PRODUCT = find_col(detail, ["Kode Barang"])
DETAIL_QTY = find_col(detail, ["Qty", "Quantity", "Jumlah"])
DETAIL_PRICE = find_col(detail, ["Harga", "Harga Satuan"])
DETAIL_DISCOUNT = find_col(detail, ["Diskon", "Discount", "Disc"])

# =========================================================
# 7. PERSIAPAN DATA KUNJUNGAN
# =========================================================

visit_detail = visit.copy()

# Hubungkan salesman untuk memperoleh cabang
if VS and SC:
    sales_mapping = salesman[[SC]].copy()

    if SCB:
        sales_mapping[SCB] = salesman[SCB]

    if SN:
        sales_mapping[SN] = salesman[SN]

    sales_mapping = sales_mapping.drop_duplicates(subset=[SC])

    visit_detail = visit_detail.merge(
        sales_mapping,
        left_on=VS,
        right_on=SC,
        how="left",
        suffixes=("", "_sales")
    )

    if SCB and SCB + "_sales" in visit_detail.columns:
        branch_code_col = SCB + "_sales"
    else:
        branch_code_col = SCB

else:
    branch_code_col = None

# Tambahkan nama cabang
if branch_code_col and CB and BN:
    branch_mapping = branch[[CB, BN]].drop_duplicates()

    visit_detail = visit_detail.merge(
        branch_mapping,
        left_on=branch_code_col,
        right_on=CB,
        how="left",
        suffixes=("", "_branch")
    )

    branch_name_col = BN
else:
    branch_name_col = None

# Tambahkan nama salesman jika belum tersedia
sales_name_col = SN if SN in visit_detail.columns else None

if not sales_name_col and VS and SC and SN:
    visit_detail = visit_detail.merge(
        salesman[[SC, SN]].drop_duplicates(),
        left_on=VS,
        right_on=SC,
        how="left",
        suffixes=("", "_sales")
    )
    sales_name_col = SN

# =========================================================
# 8. HITUNG EFFECTIVE CALL
# =========================================================

if VI and ORDER_VISIT:
    order_visit_ids = set(orders[ORDER_VISIT].dropna())

    visit_detail["Effective"] = (
        visit_detail[VI].isin(order_visit_ids).astype(int)
    )
else:
    visit_detail["Effective"] = 0

# Satu kode visit dihitung satu kali
if VI:
    visit_unique = visit_detail.drop_duplicates(
        subset=[VI]
    ).copy()
else:
    visit_unique = visit_detail.copy()

visit_unique["Effective"] = visit_unique["Effective"].fillna(0)

# =========================================================
# 9. HITUNG DURASI KUNJUNGAN
# =========================================================

def convert_time_to_minutes(series):
    result = []

    for value in series:
        if pd.isna(value):
            result.append(np.nan)
        elif hasattr(value, "hour"):
            result.append(
                value.hour * 60 +
                value.minute +
                value.second / 60
            )
        else:
            try:
                t = pd.to_datetime(str(value), errors="coerce")
                if pd.isna(t):
                    result.append(np.nan)
                else:
                    result.append(
                        t.hour * 60 +
                        t.minute +
                        t.second / 60
                    )
            except:
                result.append(np.nan)

    return pd.Series(result, index=series.index)


if VIN and VOUT:
    clock_in = convert_time_to_minutes(visit_unique[VIN])
    clock_out = convert_time_to_minutes(visit_unique[VOUT])

    visit_unique["Durasi Menit"] = clock_out - clock_in

    visit_unique.loc[
        visit_unique["Durasi Menit"] < 0,
        "Durasi Menit"
    ] += 1440

else:
    visit_unique["Durasi Menit"] = np.nan

# =========================================================
# 10. DATA ORDER
# =========================================================

orders_work = orders.copy()

if ORDER_TOTAL:
    orders_work["Nilai Order Analisis"] = numeric(
        orders_work[ORDER_TOTAL]
    )
else:
    orders_work["Nilai Order Analisis"] = 0

total_sales = orders_work["Nilai Order Analisis"].sum()

# =========================================================
# 11. DATA CUSTOMER DAN RISIKO KREDIT
# =========================================================

credit = customer.copy()

if LIMIT:
    credit["Limit Analisis"] = numeric(credit[LIMIT])
else:
    credit["Limit Analisis"] = np.nan

if BALANCE:
    credit["Saldo Awal Analisis"] = numeric(credit[BALANCE])
else:
    credit["Saldo Awal Analisis"] = np.nan

if ORDER_CUSTOMER and ORDER_TOTAL and CC:
    order_customer = (
        orders_work.groupby(ORDER_CUSTOMER)["Nilai Order Analisis"]
        .sum()
        .reset_index()
    )

    credit = credit.merge(
        order_customer,
        left_on=CC,
        right_on=ORDER_CUSTOMER,
        how="left"
    )

    credit["Nilai Order Analisis"] = (
        credit["Nilai Order Analisis"].fillna(0)
    )
else:
    credit["Nilai Order Analisis"] = 0

credit["Estimasi Saldo Setelah Order"] = (
    credit["Saldo Awal Analisis"] +
    credit["Nilai Order Analisis"]
)

credit["Melebihi Limit"] = (
    credit["Estimasi Saldo Setelah Order"] >
    credit["Limit Analisis"]
)

# =========================================================
# 12. DATA QUALITY CHECK
# =========================================================

def duplicate_count(df, key):
    if key is None:
        return None
    return int(df[key].duplicated().sum())


quality_rows = []

for name, df in data.items():
    quality_rows.append({
        "Tabel": name,
        "Jumlah Baris": len(df),
        "Jumlah Kolom": len(df.columns),
        "Sel Kosong": int(df.isna().sum().sum()),
        "Baris Duplikat": int(df.duplicated().sum())
    })

quality_df = pd.DataFrame(quality_rows)

# Foreign key checks
relationship_rows = []

def check_relation(source_df, source_key, target_df, target_key, label):
    if source_key and target_key:
        source_values = set(source_df[source_key].dropna())
        target_values = set(target_df[target_key].dropna())

        unmatched = source_values - target_values

        relationship_rows.append({
            "Relasi": label,
            "Jumlah Kode Sumber": len(source_values),
            "Kode Tidak Ditemukan": len(unmatched),
            "Status": "Perlu pemeriksaan" if unmatched else "Sesuai"
        })


check_relation(
    salesman, SCB, branch, CB,
    "Salesman → Cabang"
)

check_relation(
    visit, VS, salesman, SC,
    "Visit → Salesman"
)

check_relation(
    visit, VC, customer, CC,
    "Visit → Customer"
)

check_relation(
    orders, ORDER_CUSTOMER, customer, CC,
    "Order → Customer"
)

check_relation(
    orders, ORDER_VISIT, visit, VI,
    "Order → Visit"
)

relationship_df = pd.DataFrame(relationship_rows)

# =========================================================
# 13. HITUNG KEPATUHAN KUNJUNGAN
# =========================================================

# Kepatuhan dihitung berdasarkan jumlah rencana
# yang terealisasi, jika tersedia kode plan pada kedua tabel.

visit_plan_col = find_col(
    visit,
    ["Kode Plan", "Kode Sales Plan"]
)

compliance_available = False
compliance_sales = pd.DataFrame()
compliance_branch = pd.DataFrame()

if PLAN_ID and visit_plan_col and PLAN_SALES and VS:

    planned = plan[[PLAN_ID, PLAN_SALES]].drop_duplicates()

    actual = visit[[visit_plan_col, VS]].dropna().drop_duplicates()

    actual = actual.rename(
        columns={visit_plan_col: PLAN_ID}
    )

    planned["Terealisasi"] = (
        planned[PLAN_ID].isin(set(actual[PLAN_ID])).astype(int)
    )

    compliance_sales = (
        planned.groupby(PLAN_SALES)
        .agg(
            Total_Rencana=(PLAN_ID, "nunique"),
            Rencana_Terealisasi=("Terealisasi", "sum")
        )
        .reset_index()
    )

    compliance_sales["Visit Compliance"] = (
        compliance_sales["Rencana_Terealisasi"] /
        compliance_sales["Total_Rencana"].replace(0, np.nan) * 100
    )

    compliance_sales = compliance_sales.merge(
        salesman[[SC, SN, SCB]].drop_duplicates(),
        left_on=PLAN_SALES,
        right_on=SC,
        how="left"
    )

    if CB and BN:
        compliance_sales = compliance_sales.merge(
            branch[[CB, BN]].drop_duplicates(),
            left_on=SCB,
            right_on=CB,
            how="left"
        )

        compliance_branch = (
            compliance_sales.groupby([CB, BN])
            .agg(
                Total_Rencana=("Total_Rencana", "sum"),
                Rencana_Terealisasi=("Rencana_Terealisasi", "sum")
            )
            .reset_index()
        )

        compliance_branch["Visit Compliance"] = (
            compliance_branch["Rencana_Terealisasi"] /
            compliance_branch["Total_Rencana"].replace(0, np.nan) * 100
        )

    compliance_available = True


# =========================================================
# 14. EFFECTIVE CALL PER SALESMAN DAN CABANG
# =========================================================

effective_sales = pd.DataFrame()
effective_branch = pd.DataFrame()

if VS and sales_name_col:
    effective_sales = (
        visit_unique.groupby([VS, sales_name_col])
        .agg(
            Total_Visit=(VI, "nunique") if VI else ("Effective", "size"),
            Effective_Visit=("Effective", "sum")
        )
        .reset_index()
    )

    effective_sales["Effective Call"] = (
        effective_sales["Effective_Visit"] /
        effective_sales["Total_Visit"].replace(0, np.nan) * 100
    )

    if SCB and branch_code_col:
        mapping = salesman[[SC, SCB]].drop_duplicates()

        effective_sales = effective_sales.merge(
            mapping,
            left_on=VS,
            right_on=SC,
            how="left"
        )

        if CB and BN:
            effective_sales = effective_sales.merge(
                branch[[CB, BN]].drop_duplicates(),
                left_on=SCB,
                right_on=CB,
                how="left"
            )

if branch_name_col:
    effective_branch = (
        visit_unique.groupby(branch_name_col)
        .agg(
            Total_Visit=(VI, "nunique") if VI else ("Effective", "size"),
            Effective_Visit=("Effective", "sum")
        )
        .reset_index()
    )

    effective_branch["Effective Call"] = (
        effective_branch["Effective_Visit"] /
        effective_branch["Total_Visit"].replace(0, np.nan) * 100
    )


# =========================================================
# 15. INDIKASI ANOMALI OPERASIONAL
# =========================================================

# Durasi kunjungan
short_visit = visit_unique[
    visit_unique["Durasi Menit"] < 10
].copy()

missing_clockout = (
    int(visit[VOUT].isna().sum())
    if VOUT else 0
)

# GPS
gps_distance_col = find_col(
    visit,
    ["Jarak GPS Meter", "GPS Distance", "Jarak GPS", "Distance Meter"]
)

if gps_distance_col:
    visit_unique["GPS Analisis"] = numeric(
        visit_unique[gps_distance_col]
    )
    gps_anomaly = visit_unique[
        visit_unique["GPS Analisis"] > 1000
    ]
else:
    gps_anomaly = pd.DataFrame()

# Diskon
discount_anomaly = pd.DataFrame()

if DETAIL_DISCOUNT:
    detail_work = detail.copy()
    detail_work["Diskon Analisis"] = numeric(
        detail_work[DETAIL_DISCOUNT]
    )

    discount_anomaly = detail_work[
        detail_work["Diskon Analisis"] > 0
    ].copy()

# =========================================================
# 16. HEADER DASHBOARD
# =========================================================

st.markdown("""
<div class="hero">
    <h1>FUBORU BUSINESS PERFORMANCE ANALYTICS</h1>
    <p>Sales Performance • Operational Monitoring • Credit Risk Management</p>
</div>
""", unsafe_allow_html=True)

# Ambil waktu akhir kunjungan yang valid
if VOUT and VOUT in visit.columns:
    waktu_valid = visit[VOUT].dropna()

    waktu_akhir = (
        max(waktu_valid.astype(str))
        if not waktu_valid.empty
        else "-"
    )
else:
    waktu_akhir = "-"

st.caption(
    f"File: {selected_file.name} | "
    f"Periode data: {visit[VIN].min() if VIN else '-'} "
    f"sampai {waktu_akhir}"
)

# =========================================================
# 17. SIDEBAR FILTER
# =========================================================

st.sidebar.title("FUBORU ANALYTICS")
st.sidebar.caption("Management Dashboard")

if branch_name_col:
    branch_options = ["Semua Cabang"] + sorted(
        visit_unique[branch_name_col].dropna().astype(str).unique().tolist()
    )

    selected_branch = st.sidebar.selectbox(
        "Filter Cabang",
        branch_options
    )
else:
    selected_branch = "Semua Cabang"

filtered_visit = visit_unique.copy()

if (
    selected_branch != "Semua Cabang"
    and branch_name_col
):
    filtered_visit = filtered_visit[
        filtered_visit[branch_name_col].astype(str) == selected_branch
    ]

filtered_orders = orders_work.copy()

# =========================================================
# 18. KPI UTAMA
# =========================================================

st.subheader("Executive Overview")

col1, col2, col3, col4 = st.columns(4)

col1.metric(
    "Total Kunjungan",
    f"{len(filtered_visit):,}"
)

col2.metric(
    "Effective Visit",
    f"{int(filtered_visit['Effective'].sum()):,}"
)

effective_rate = (
    filtered_visit["Effective"].mean() * 100
    if len(filtered_visit) else 0
)

col3.metric(
    "Effective Call",
    pct(effective_rate)
)

col4.metric(
    "Total Penjualan",
    money(total_sales)
)

st.divider()

# =========================================================
# 19. TAB DASHBOARD
# =========================================================

tabs = st.tabs([
    "Executive Overview",
    "1. Data Quality",
    "2. Visit Performance",
    "3. Cabang & Salesman",
    "4. Fraud & Anomali",
    "5. Credit Risk",
    "6. Rekomendasi"
])


# =========================================================
# TAB 0 - EXECUTIVE OVERVIEW
# =========================================================

with tabs[0]:

    st.subheader("Ringkasan Kinerja Operasional")

    c1, c2 = st.columns(2)

    with c1:
        if not effective_branch.empty:
            fig = px.bar(
                effective_branch.sort_values("Effective Call"),
                x="Effective Call",
                y=branch_name_col,
                orientation="h",
                text="Effective Call",
                title="Effective Call per Cabang",
                color="Effective Call",
                color_continuous_scale="Blues"
            )

            fig.update_traces(
                texttemplate="%{text:.2f}%",
                textposition="outside"
            )

            st.plotly_chart(fig, use_container_width=True, key="overview_effective_branch")
        else:
            st.info("Data cabang belum dapat dihitung.")

    with c2:
        if not compliance_branch.empty:
            fig = px.bar(
                compliance_branch.sort_values("Visit Compliance"),
                x="Visit Compliance",
                y=BN,
                orientation="h",
                text="Visit Compliance",
                title="Visit Compliance per Cabang",
                color="Visit Compliance",
                color_continuous_scale="Teal"
            )

            fig.update_traces(
                texttemplate="%{text:.2f}%",
                textposition="outside"
            )

            st.plotly_chart(fig, use_container_width=True, key="overview_compliance_branch")
        else:
            st.info(
                "Visit compliance tidak dapat dihitung karena "
                "relasi kode rencana dan realisasi tidak ditemukan."
            )

    st.subheader("Indikator Risiko")

    r1, r2, r3, r4 = st.columns(4)

    r1.metric("Clock Out Kosong", f"{missing_clockout:,}")
    r2.metric("Kunjungan < 10 Menit", f"{len(short_visit):,}")
    r3.metric("GPS > 1 KM", f"{len(gps_anomaly):,}")
    r4.metric("Customer Melebihi Limit", f"{int(credit['Melebihi Limit'].sum()):,}")


# =========================================================
# TAB 1 - DATA QUALITY
# =========================================================

with tabs[1]:

    st.subheader("1. Pemeriksaan Kualitas Data dan Relasi")

    st.markdown(
        '<div class="note">Pemeriksaan mencakup kelengkapan data, '
        'duplikasi, konsistensi, dan integritas relasi antar tabel.</div>',
        unsafe_allow_html=True
    )

    st.markdown("### Ringkasan Kualitas Data")
    st.dataframe(
        quality_df,
        use_container_width=True,
        hide_index=True
    )

    st.markdown("### Pemeriksaan Relasi Antar Tabel")

    if not relationship_df.empty:
        st.dataframe(
            relationship_df,
            use_container_width=True,
            hide_index=True
        )
    else:
        st.warning(
            "Kolom kunci relasi belum berhasil diidentifikasi."
        )

    st.markdown("### Kolom Kosong per Tabel")

    missing_data = []

    for name, df in data.items():
        for col in df.columns:
            missing_data.append({
                "Tabel": name,
                "Kolom": col,
                "Jumlah Kosong": int(df[col].isna().sum()),
                "Persentase Kosong": round(
                    df[col].isna().mean() * 100, 2
                )
            })

    missing_df = pd.DataFrame(missing_data)

    missing_df = missing_df[
        missing_df["Jumlah Kosong"] > 0
    ].sort_values(
        "Persentase Kosong",
        ascending=False
    )

    st.dataframe(
        missing_df,
        use_container_width=True,
        hide_index=True
    )

    st.markdown("### Kesimpulan Data Quality")

    st.write(
        f"""
        - Dataset terdiri dari {len(data)} tabel utama.
        - Total data kunjungan sebanyak {len(visit):,} baris.
        - Terdapat {int(visit.duplicated().sum()):,} baris duplikat
          pada tabel kunjungan berdasarkan seluruh kolom.
        - Terdapat {missing_clockout:,} data Clock Out yang kosong.
        - Relasi antar tabel perlu dipastikan menggunakan kode unik
          seperti Kode Sales, Kode Customer, Kode Visit, dan Kode Order.
        - Data kosong dan kode yang tidak memiliki pasangan perlu
          diverifikasi sebelum digunakan sebagai dasar keputusan.
        """
    )


# =========================================================
# TAB 2 - VISIT PERFORMANCE
# =========================================================

with tabs[2]:

    st.subheader("2. Analisis Kepatuhan Kunjungan dan Effective Call")

    st.markdown("### Visit Compliance")

    if compliance_available:

        st.dataframe(
            compliance_branch.sort_values(
                "Visit Compliance"
            ) if not compliance_branch.empty else compliance_sales,
            use_container_width=True,
            hide_index=True
        )

        if not compliance_branch.empty:
            fig = px.bar(
                compliance_branch.sort_values("Visit Compliance"),
                x="Visit Compliance",
                y=BN,
                orientation="h",
                color="Visit Compliance",
                text="Visit Compliance",
                title="Persentase Visit Compliance per Cabang",
                color_continuous_scale="Blues"
            )

            fig.update_traces(
                texttemplate="%{text:.2f}%",
                textposition="outside"
            )

            st.plotly_chart(fig, use_container_width=True, key="tab_visit_compliance")

    else:
        st.warning(
            "Kolom kode rencana kunjungan tidak ditemukan pada "
            "Sales_Plan dan Realisasi_Visit. "
            "Visit compliance belum bisa dihitung secara valid."
        )

    st.markdown("### Effective Call per Cabang")

    if not effective_branch.empty:

        st.dataframe(
            effective_branch.sort_values("Effective Call"),
            use_container_width=True,
            hide_index=True
        )

        fig = px.bar(
            effective_branch.sort_values("Effective Call"),
            x="Effective Call",
            y=branch_name_col,
            orientation="h",
            text="Effective Call",
            title="Effective Call per Cabang",
            color="Effective Call",
            color_continuous_scale="Blues"
        )

        fig.update_traces(
            texttemplate="%{text:.2f}%",
            textposition="outside"
        )

        st.plotly_chart(fig, use_container_width=True, key="tab_effective_branch")

    else:
        st.warning("Effective call per cabang belum dapat dihitung.")

    st.markdown("### Effective Call per Salesman")

    if not effective_sales.empty:

        st.dataframe(
            effective_sales.sort_values("Effective Call"),
            use_container_width=True,
            hide_index=True
        )

        fig = px.bar(
            effective_sales.sort_values("Effective Call"),
            x="Effective Call",
            y=sales_name_col,
            orientation="h",
            title="Effective Call per Salesman",
            color="Effective Call",
            color_continuous_scale="Teal"
        )

        st.plotly_chart(fig, use_container_width=True, key="tab_effective_salesman")

    else:
        st.warning("Data effective call salesman tidak tersedia.")

    st.markdown("### Durasi Kunjungan")

    duration = filtered_visit["Durasi Menit"].dropna()

    d1, d2, d3 = st.columns(3)

    d1.metric(
        "Rata-rata Durasi",
        f"{duration.mean():.2f} menit" if len(duration) else "-"
    )

    d2.metric(
        "Durasi Minimum",
        f"{duration.min():.0f} menit" if len(duration) else "-"
    )

    d3.metric(
        "Durasi Maksimum",
        f"{duration.max():.0f} menit" if len(duration) else "-"
    )

    if len(duration):
        fig = px.histogram(
            duration,
            x=duration,
            nbins=25,
            title="Distribusi Durasi Kunjungan"
        )

        st.plotly_chart(fig, use_container_width=True, key="tab_visit_duration")


# =========================================================
# TAB 3 - CABANG DAN SALESMAN
# =========================================================

with tabs[3]:

    st.subheader("3. Cabang dan Salesman yang Perlu Diperhatikan")

    st.markdown(
        '<div class="note">Prioritas pemeriksaan ditentukan berdasarkan '
        'tingkat kepatuhan kunjungan, effective call, serta konsistensi '
        'pelaksanaan kunjungan.</div>',
        unsafe_allow_html=True
    )

    st.markdown("### Cabang dengan Effective Call Terendah")

    if not effective_branch.empty:

        lowest_branch = effective_branch.sort_values(
            "Effective Call"
        ).head(5)

        st.dataframe(
            lowest_branch,
            use_container_width=True,
            hide_index=True
        )

        worst = lowest_branch.iloc[0]

        st.markdown(
            f"""
            <div class="warning">
            Cabang dengan effective call terendah adalah
            <b>{worst[branch_name_col]}</b>, dengan nilai
            <b>{worst['Effective Call']:.2f}%</b>.
            Artinya, proporsi kunjungan yang menghasilkan order
            masih relatif rendah dan perlu dievaluasi.
            </div>
            """,
            unsafe_allow_html=True
        )

    st.markdown("### Salesman dengan Effective Call Terendah")

    if not effective_sales.empty:

        lowest_sales = effective_sales.sort_values(
            "Effective Call"
        ).head(10)

        st.dataframe(
            lowest_sales,
            use_container_width=True,
            hide_index=True
        )

        st.write(
            "Salesman dengan effective call rendah perlu dievaluasi "
            "dari sisi kualitas kunjungan, pemilihan pelanggan, "
            "kemampuan menawarkan produk, dan tindak lanjut order."
        )

    st.markdown("### Cabang dengan Kepatuhan Kunjungan Terendah")

    if not compliance_branch.empty:

        lowest_compliance = compliance_branch.sort_values(
            "Visit Compliance"
        ).head(5)

        st.dataframe(
            lowest_compliance,
            use_container_width=True,
            hide_index=True
        )

    else:
        st.info(
            "Kepatuhan kunjungan tidak dapat ditampilkan karena "
            "relasi rencana dan realisasi belum tersedia."
        )


# =========================================================
# TAB 4 - FRAUD DAN ANOMALI
# =========================================================

with tabs[4]:

    st.subheader("4. Pemeriksaan Indikasi Kecurangan atau Pelanggaran")

    st.markdown(
        '<div class="warning">Anomali merupakan indikator untuk '
        'pemeriksaan lebih lanjut, bukan bukti final bahwa telah '
        'terjadi kecurangan.</div>',
        unsafe_allow_html=True
    )

    a1, a2, a3 = st.columns(3)

    a1.metric(
        "Clock Out Kosong",
        f"{missing_clockout:,}"
    )

    a2.metric(
        "Kunjungan < 10 Menit",
        f"{len(short_visit):,}"
    )

    a3.metric(
        "GPS > 1 KM",
        f"{len(gps_anomaly):,}"
    )

    st.markdown("### A. Kunjungan dengan Durasi Sangat Singkat")

    if not short_visit.empty:
        cols = [
            c for c in [VI, VS, VC, VIN, VOUT, "Durasi Menit"]
            if c and c in short_visit.columns
        ]

        st.dataframe(
            short_visit[cols],
            use_container_width=True,
            hide_index=True
        )
    else:
        st.info("Tidak ditemukan kunjungan di bawah 10 menit.")

    st.markdown("### B. Kunjungan Tanpa Clock Out")

    if VOUT:
        missing_out = visit[
            visit[VOUT].isna()
        ]

        cols = [
            c for c in [VI, VS, VC, VIN, VOUT]
            if c and c in missing_out.columns
        ]

        st.dataframe(
            missing_out[cols],
            use_container_width=True,
            hide_index=True
        )

    st.markdown("### C. Anomali GPS")

    if not gps_anomaly.empty:
        cols = [
            c for c in [VI, VS, VC, gps_distance_col]
            if c and c in gps_anomaly.columns
        ]

        st.dataframe(
            gps_anomaly[cols],
            use_container_width=True,
            hide_index=True
        )
    else:
        st.info(
            "Kolom jarak GPS tidak ditemukan atau tidak ada "
            "data yang memenuhi kriteria lebih dari 1 km."
        )

    st.markdown("### D. Pemeriksaan Diskon")

    if not discount_anomaly.empty:
        st.write(
            f"Ditemukan {len(discount_anomaly):,} baris detail "
            "order yang memiliki nilai diskon lebih dari nol. "
            "Perlu dibandingkan dengan kebijakan diskon customer."
        )

        st.dataframe(
            discount_anomaly.head(100),
            use_container_width=True,
            hide_index=True
        )
    else:
        st.info(
            "Tidak ditemukan data diskon positif atau kolom diskon "
            "belum teridentifikasi."
        )

    st.markdown("### Kesimpulan Pemeriksaan")

    st.write("""
    Indikasi yang perlu ditindaklanjuti meliputi kunjungan berdurasi
    sangat singkat, Clock Out kosong, perbedaan lokasi GPS, dan
    pemberian diskon yang perlu dibandingkan dengan kebijakan.

    Pemeriksaan lanjutan sebaiknya dilakukan dengan mencocokkan
    catatan GPS, bukti transaksi, waktu kunjungan, serta persetujuan
    diskon dari pihak berwenang.
    """)


# =========================================================
# TAB 5 - CREDIT RISK
# =========================================================

with tabs[5]:

    st.subheader("5. Analisis Risiko Kredit Customer")

    st.markdown(
        '<div class="note">Risiko kredit diperiksa dengan '
        'membandingkan estimasi saldo piutang setelah transaksi '
        'dengan kredit limit masing-masing customer.</div>',
        unsafe_allow_html=True
    )

    risky = credit[
        credit["Melebihi Limit"] == True
    ].copy()

    c1, c2, c3 = st.columns(3)

    c1.metric(
        "Customer Melebihi Limit",
        f"{len(risky):,}"
    )

    c2.metric(
        "Total Customer",
        f"{len(credit):,}"
    )

    c3.metric(
        "Total Order Customer Berisiko",
        money(risky["Nilai Order Analisis"].sum())
    )

    st.markdown("### Daftar Customer Berisiko")

    if not risky.empty:

        display_cols = [
            c for c in [
                CC,
                CN,
                LIMIT,
                BALANCE,
                "Limit Analisis",
                "Saldo Awal Analisis",
                "Nilai Order Analisis",
                "Estimasi Saldo Setelah Order"
            ]
            if c and c in risky.columns
        ]

        st.dataframe(
            risky[display_cols].sort_values(
                "Estimasi Saldo Setelah Order",
                ascending=False
            ),
            use_container_width=True,
            hide_index=True
        )

        st.markdown(
            '<div class="warning">Customer yang telah melebihi '
            'kredit limit perlu diprioritaskan untuk pemeriksaan '
            'piutang dan evaluasi pemberian order berikutnya.</div>',
            unsafe_allow_html=True
        )

    else:
        st.success(
            "Tidak ditemukan customer yang melebihi kredit limit "
            "berdasarkan estimasi saldo yang dihitung."
        )

    st.markdown("### Rekomendasi Pengendalian Kredit")

    st.write("""
    1. Membatasi transaksi baru apabila saldo telah melewati kredit limit.
    2. Melakukan pemantauan umur piutang dan histori pembayaran.
    3. Memerlukan persetujuan manajemen untuk transaksi yang
       melampaui batas kredit.
    """)


# =========================================================
# TAB 6 - REKOMENDASI MANAJEMEN
# =========================================================

with tabs[6]:

    st.subheader("6. Rekomendasi untuk Manajemen")

    st.markdown("### Rekomendasi 1 — Evaluasi Produktivitas Sales")

    st.write("""
    Manajemen perlu mengevaluasi cabang dan salesman dengan
    effective call serta visit compliance yang rendah.

    Evaluasi dapat dilakukan dengan membandingkan target dan
    realisasi kunjungan, kualitas interaksi dengan customer,
    serta jumlah kunjungan yang menghasilkan order.
    """)

    st.markdown("### Rekomendasi 2 — Penguatan Pengawasan Operasional")

    st.write("""
    Terapkan validasi GPS, kewajiban Clock In dan Clock Out,
    serta pemeriksaan kunjungan dengan durasi tidak wajar.

    Data anomali dapat dimasukkan ke laporan monitoring agar
    supervisor dapat melakukan verifikasi secara berkala.
    """)

    st.markdown("### Rekomendasi 3 — Pengendalian Risiko Kredit")

    st.write("""
    Integrasikan informasi kredit limit, saldo piutang, dan
    transaksi customer agar sistem dapat memberikan peringatan
    sebelum transaksi melewati batas kredit.
    """)

    st.divider()

    st.markdown("### Strategi Pengolahan Data hingga 100 Juta Baris")

    scale_data = [
        {
            "Tahapan": "Database",
            "Teknologi": "PostgreSQL / BigQuery",
            "Tujuan": "Menghindari ketergantungan pada file Excel."
        },
        {
            "Tahapan": "ETL / ELT",
            "Teknologi": "Python / Airflow",
            "Tujuan": "Mengotomatisasi proses pengambilan dan pembersihan data."
        },
        {
            "Tahapan": "Data Processing",
            "Teknologi": "SQL / Spark",
            "Tujuan": "Mengolah data besar secara efisien."
        },
        {
            "Tahapan": "Data Warehouse",
            "Teknologi": "BigQuery / Data Warehouse",
            "Tujuan": "Menyimpan data terstruktur untuk analisis."
        },
        {
            "Tahapan": "Dashboard",
            "Teknologi": "Power BI / Streamlit",
            "Tujuan": "Menyajikan KPI dan laporan manajemen."
        }
    ]

    st.dataframe(
        pd.DataFrame(scale_data),
        use_container_width=True,
        hide_index=True
    )

    st.write("""
    Jika volume data mencapai 100 juta baris, saya tidak akan
    memproses seluruh data menggunakan Excel atau memuat semuanya
    ke memori aplikasi.

    Saya akan memindahkan penyimpanan ke database atau data
    warehouse, melakukan transformasi menggunakan SQL atau Spark,
    menerapkan indexing dan partitioning, serta membuat tabel
    agregasi untuk kebutuhan dashboard.

    Dashboard cukup mengambil data yang sudah difilter atau
    diagregasi sesuai kebutuhan sehingga proses analisis lebih cepat
    dan penggunaan memori lebih efisien.
    """)


# =========================================================
# 20. FOOTER
# =========================================================

st.divider()

st.caption(
    "Fuboru Business Performance Analytics | "
    "Data analysis dashboard for management decision support"
)
