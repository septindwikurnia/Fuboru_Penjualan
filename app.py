import streamlit as st
import pandas as pd
import numpy as np
import plotly.express as px
from pathlib import Path
import re

# =========================================================
# 1. CONFIGURATION
# =========================================================

st.set_page_config(
    page_title="Fuboru | Business Performance Analytics",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded"
)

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
# 2. CUSTOM STYLE
# =========================================================

st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=DM+Sans:wght@400;500;600;700;800&display=swap');

html, body, [class*="css"] {
    font-family: 'DM Sans', sans-serif;
}
/* =====================================
   TAB MINIMALIS - TANPA BACKGROUND
===================================== */

/* Semua tab */
div[data-testid="stTabs"] [role="tab"] {
    background: transparent !important;
    border: none !important;
    box-shadow: none !important;
    color: #000000 !important;
    opacity: 1 !important;
    padding: 10px 12px !important;
}

/* Semua teks tab */
div[data-testid="stTabs"] [role="tab"] *,
div[data-testid="stTabs"] [role="tab"] p,
div[data-testid="stTabs"] [role="tab"] span {
    color: #000000 !important;
    -webkit-text-fill-color: #000000 !important;
    opacity: 1 !important;
}

/* Tab aktif */
div[data-testid="stTabs"] [role="tab"][aria-selected="true"] {
    background: transparent !important;
    color: #000000 !important;
    font-weight: 700 !important;
}

/* Teks tab aktif */
div[data-testid="stTabs"] [role="tab"][aria-selected="true"] * {
    color: #000000 !important;
    -webkit-text-fill-color: #000000 !important;
    font-weight: 700 !important;
}

/* Hilangkan background saat hover */
div[data-testid="stTabs"] [role="tab"]:hover {
    background: transparent !important;
}

/* Garis indikator tab aktif */
div[data-testid="stTabs"] [data-baseweb="tab-highlight"] {
    background-color: #D94B5B !important;
}

.stApp {
    background: #f3f6fb;
    color: #172033;
}

.block-container {
    max-width: 1500px;
    padding: 1.8rem 2.2rem 3rem 2.2rem;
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
    border-radius: 13px;
    padding: 17px;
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
    border-radius: 13px;
    padding: 10px;
}

div[data-testid="stDataFrame"] {
    background: white;
    border-radius: 12px;
}

.hero {
    background: linear-gradient(120deg, #101c36, #234b91);
    padding: 30px;
    border-radius: 17px;
    margin-bottom: 20px;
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

.section-note {
    background: #eaf1ff;
    border-left: 4px solid #3769cc;
    padding: 13px 16px;
    border-radius: 8px;
    margin: 12px 0;
    color: #263e69;
}

.warning-note {
    background: #fff4e5;
    border-left: 4px solid #e69a24;
    padding: 13px 16px;
    border-radius: 8px;
    margin: 12px 0;
    color: #684313;
}

.success-note {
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
# 3. HELPER FUNCTIONS
# =========================================================

def norm(value):
    return re.sub(r"[^a-z0-9]", "", str(value).lower())


def find_col(df, candidates):
    if df is None or df.empty:
        return None

    normalized = {
        norm(c): c for c in df.columns
    }

    for candidate in candidates:
        key = norm(candidate)
        if key in normalized:
            return normalized[key]

    for candidate in candidates:
        key = norm(candidate)

        for col in df.columns:
            if key in norm(col):
                return col

    return None


def numeric(series):
    if pd.api.types.is_numeric_dtype(series):
        return pd.to_numeric(series, errors="coerce")

    return pd.to_numeric(
        series.astype(str)
        .str.replace("Rp", "", regex=False)
        .str.replace(".", "", regex=False)
        .str.replace(",", ".", regex=False)
        .str.replace("%", "", regex=False)
        .str.strip(),
        errors="coerce"
    )


def money(value):
    if pd.isna(value):
        value = 0

    return "Rp{:,.0f}".format(value).replace(",", ".")


def pct(value):
    if pd.isna(value):
        return "0,00%"

    return f"{value:.2f}%".replace(".", ",")


def unique_count(df, col):
    if not col or col not in df.columns:
        return 0

    return df[col].nunique()


def display_table(df, height=380):
    if df is None or df.empty:
        st.info("Belum ada data untuk ditampilkan.")
    else:
        st.dataframe(
            df,
            use_container_width=True,
            hide_index=True,
            height=height
        )


def chart_bar(
    df,
    x,
    y,
    title,
    key,
    horizontal=True,
    color=None
):
    if df.empty:
        st.info("Data grafik belum tersedia.")
        return

    fig = px.bar(
        df,
        x=x,
        y=y,
        orientation="h" if horizontal else "v",
        title=title,
        color=color,
        text=x if horizontal else y,
        color_continuous_scale="Blues"
    )

    fig.update_layout(
        template="plotly_white",
        height=max(350, len(df) * 35),
        margin=dict(l=15, r=25, t=65, b=30),
        showlegend=False
    )

    if horizontal:
        fig.update_traces(
            texttemplate="%{text:.2f}",
            textposition="outside"
        )

    st.plotly_chart(
        fig,
        use_container_width=True,
        key=key
    )


# =========================================================
# 4. LOAD EXCEL FROM GITHUB REPOSITORY
# =========================================================

@st.cache_data(show_spinner="Membaca dataset Fuboru...")
def load_excel(path, modified):
    workbook = pd.read_excel(
        path,
        sheet_name=None
    )

    return {
        name: df.copy()
        for name, df in workbook.items()
        if name != "Petunjuk"
    }


if not EXCEL_FILE.exists():
    st.error(
        "Dataset tidak ditemukan. Pastikan file "
        "01_Data_Sales_2026_Dummy.xlsx berada satu folder "
        "dengan app.py di GitHub."
    )
    st.stop()

try:
    data = load_excel(
        str(EXCEL_FILE),
        EXCEL_FILE.stat().st_mtime
    )
except Exception as e:
    st.error(f"Gagal membaca Excel: {e}")
    st.stop()


missing_sheets = [
    sheet for sheet in SHEETS
    if sheet not in data
]

if missing_sheets:
    st.error(f"Sheet tidak ditemukan: {missing_sheets}")
    st.write("Sheet tersedia:", list(data.keys()))
    st.stop()


# =========================================================
# 5. LOAD TABLES
# =========================================================

branch = data["Master_Cabang"].copy()
salesman = data["Master_Salesman"].copy()
customer = data["Master_Customer"].copy()
product = data["Master_Barang"].copy()
plan = data["Sales_Plan"].copy()
visit = data["Realisasi_Visit"].copy()
orders = data["Master_Order"].copy()
detail = data["Detail_Order"].copy()

# Filter berlaku untuk seluruh analisis (kecuali kualitas data)
st.sidebar.title("FUBORU ANALYTICS")
selected_branch = st.sidebar.selectbox("Filter Cabang", ["Semua Cabang"] + sorted(branch["Nama Cabang"]))
pool = salesman if selected_branch == "Semua Cabang" else salesman[salesman["Kode Cabang"].isin(
    branch.loc[branch["Nama Cabang"] == selected_branch, "Kode Cabang"])]
names = dict(zip(pool["Kode Sales"], pool["Kode Sales"] + " " + pool["Nama Sales"]))
picked = st.sidebar.multiselect("Filter Salesman", list(names), format_func=names.get, placeholder="Semua salesman")
ids = picked or list(names)
salesman, customer, plan, visit, orders, detail = [
    t[t["Kode Sales"].isin(ids)].copy() for t in (salesman, customer, plan, visit, orders, detail)]

# Nama salesman ada yang kembar, jadi sertakan kodenya
salesman["Nama Sales"] = salesman["Nama Sales"] + " (" + salesman["Kode Sales"] + ")"

# Jarak check-in ke lokasi toko (haversine, meter)
pos = data["Master_Customer"].set_index("Kode Customer")
lat1, lon1 = [np.radians(visit["Kode Customer"].map(pos[c])) for c in ("Latitude", "Longitude")]
lat2, lon2 = np.radians(visit["GPS Latitude"]), np.radians(visit["GPS Longitude"])
visit["Jarak GPS Meter"] = 12742000 * np.arcsin(np.sqrt(
    np.sin((lat2 - lat1) / 2) ** 2 + np.cos(lat1) * np.cos(lat2) * np.sin((lon2 - lon1) / 2) ** 2))


# =========================================================
# 6. COLUMN DETECTION
# =========================================================

CB = find_col(branch, ["Kode Cabang"])
BN = find_col(branch, ["Nama Cabang"])

SC = find_col(salesman, ["Kode Sales", "Kode Salesman"])
SN = find_col(salesman, ["Nama Sales", "Nama Salesman"])
SCB = find_col(salesman, ["Kode Cabang"])

CC = find_col(customer, ["Kode Customer"])
CN = find_col(customer, ["Nama Customer"])
CCB = find_col(customer, ["Kode Cabang"])

LIMIT = find_col(customer, [
    "Kredit Limit",
    "Credit Limit"
])

BALANCE = find_col(customer, [
    "Saldo Piutang Awal",
    "Saldo Piutang"
])

VS = find_col(visit, ["Kode Sales", "Kode Salesman"])
VC = find_col(visit, ["Kode Customer"])
VI = find_col(visit, ["Kode Visit"])
VIN = find_col(visit, ["Clock In"])
VOUT = find_col(visit, ["Clock Out"])

PLAN_ID = find_col(plan, [
    "Kode Plan",
    "Kode Sales Plan"
])

PLAN_SALES = find_col(plan, [
    "Kode Sales",
    "Kode Salesman"
])

VISIT_PLAN = find_col(visit, [
    "Kode Plan",
    "Kode Sales Plan"
])

ORDER_ID = find_col(orders, ["Kode Order"])
ORDER_VISIT = find_col(orders, ["Kode Visit"])
ORDER_CUSTOMER = find_col(orders, ["Kode Customer"])

ORDER_TOTAL = find_col(orders, [
    "Total Order",
    "Grand Total",
    "Total Penjualan",
    "Nilai Order",
    "Total"
])

DETAIL_ORDER_ID = find_col(detail, ["Kode Order"])
DETAIL_PRODUCT = find_col(detail, ["Kode Barang"])
DETAIL_QTY = find_col(detail, ["Qty", "Quantity", "Jumlah"])
DETAIL_PRICE = find_col(detail, ["Harga Satuan", "Harga"])
DETAIL_DISCOUNT = find_col(detail, ["Diskon", "Discount", "Disc"])

GPS_DISTANCE = find_col(visit, [
    "Jarak GPS Meter",
    "GPS Distance Meter",
    "Jarak GPS",
    "Distance Meter"
])

# =========================================================
# 7. PREPARE ORDER DATA
# =========================================================

orders_work = orders.copy()

if ORDER_TOTAL:
    orders_work["Nilai Order Analisis"] = numeric(
        orders_work[ORDER_TOTAL]
    )
else:
    orders_work["Nilai Order Analisis"] = np.nan

# Fallback: calculate from order detail if total is absent
if (
    orders_work["Nilai Order Analisis"].isna().all()
    and DETAIL_ORDER_ID
    and DETAIL_QTY
    and DETAIL_PRICE
    and ORDER_ID
):
    detail_work = detail.copy()

    detail_work["Qty Analisis"] = numeric(
        detail_work[DETAIL_QTY]
    )

    detail_work["Harga Analisis"] = numeric(
        detail_work[DETAIL_PRICE]
    )

    detail_work["Subtotal Analisis"] = (
        detail_work["Qty Analisis"] *
        detail_work["Harga Analisis"]
    )

    if DETAIL_DISCOUNT:
        detail_work["Diskon Analisis"] = numeric(
            detail_work[DETAIL_DISCOUNT]
        ).fillna(0)

        detail_work["Subtotal Analisis"] -= (
            detail_work["Diskon Analisis"]
        )

    order_totals = (
        detail_work.groupby(DETAIL_ORDER_ID)[
            "Subtotal Analisis"
        ]
        .sum()
        .reset_index()
    )

    orders_work = orders_work.drop(
        columns=["Nilai Order Analisis"]
    ).merge(
        order_totals,
        left_on=ORDER_ID,
        right_on=DETAIL_ORDER_ID,
        how="left"
    )

    orders_work["Nilai Order Analisis"] = (
        orders_work["Subtotal Analisis"].fillna(0)
    )

else:
    orders_work["Nilai Order Analisis"] = (
        orders_work["Nilai Order Analisis"].fillna(0)
    )

total_sales = orders_work["Nilai Order Analisis"].sum()


# =========================================================
# 8. PREPARE VISIT AND MASTER RELATIONSHIPS
# =========================================================

visit_detail = visit.copy()

if VS and SC:
    sales_map = salesman.drop_duplicates(
        subset=[SC]
    ).set_index(SC)

    visit_detail["Nama Sales Analisis"] = (
        visit_detail[VS].map(sales_map[SN])
        if SN else visit_detail[VS]
    )

    if SCB:
        visit_detail["Kode Cabang Analisis"] = (
            visit_detail[VS].map(sales_map[SCB])
        )

        if CB and BN:
            branch_map = branch.drop_duplicates(
                subset=[CB]
            ).set_index(CB)

            visit_detail["Nama Cabang Analisis"] = (
                visit_detail["Kode Cabang Analisis"].map(
                    branch_map[BN]
                )
            )
        else:
            visit_detail["Nama Cabang Analisis"] = "Tidak diketahui"

    else:
        visit_detail["Nama Cabang Analisis"] = "Tidak diketahui"

else:
    visit_detail["Nama Sales Analisis"] = "Tidak diketahui"
    visit_detail["Nama Cabang Analisis"] = "Tidak diketahui"

BRANCH_NAME = "Nama Cabang Analisis"
SALES_NAME = "Nama Sales Analisis"

# One row per unique visit
if VI:
    visit_unique = visit_detail.drop_duplicates(
        subset=[VI]
    ).copy()
else:
    visit_unique = visit_detail.copy()

# =========================================================
# 9. EFFECTIVE CALL
# =========================================================

if VI and ORDER_VISIT:
    order_visit_ids = set(
        orders_work[ORDER_VISIT].dropna()
    )

    visit_unique["Effective"] = (
        visit_unique[VI].isin(order_visit_ids).astype(int)
    )
else:
    visit_unique["Effective"] = 0

visit_unique["Effective"] = (
    visit_unique["Effective"].fillna(0)
)

# Per salesman
effective_sales = (
    visit_unique.groupby(
        [VS, SALES_NAME],
        dropna=False
    )
    .agg(
        Total_Visit=("Effective", "size"),
        Effective_Visit=("Effective", "sum")
    )
    .reset_index()
) if VS else pd.DataFrame()

if not effective_sales.empty:
    effective_sales["Effective Call"] = (
        effective_sales["Effective_Visit"] /
        effective_sales["Total_Visit"].replace(0, np.nan) * 100
    )

# Per branch
effective_branch = (
    visit_unique.groupby(
        BRANCH_NAME,
        dropna=False
    )
    .agg(
        Total_Visit=("Effective", "size"),
        Effective_Visit=("Effective", "sum")
    )
    .reset_index()
)

effective_branch["Effective Call"] = (
    effective_branch["Effective_Visit"] /
    effective_branch["Total_Visit"].replace(0, np.nan) * 100
)


# =========================================================
# 10. VISIT DURATION
# =========================================================

def time_to_minutes(series):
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
                t = pd.to_datetime(
                    str(value),
                    errors="coerce"
                )

                if pd.isna(t):
                    result.append(np.nan)
                else:
                    result.append(
                        t.hour * 60 +
                        t.minute +
                        t.second / 60
                    )
            except Exception:
                result.append(np.nan)

    return pd.Series(
        result,
        index=series.index
    )


if VIN and VOUT:
    visit_unique["Clock In Menit"] = time_to_minutes(
        visit_unique[VIN]
    )

    visit_unique["Clock Out Menit"] = time_to_minutes(
        visit_unique[VOUT]
    )

    visit_unique["Durasi Menit"] = (
        visit_unique["Clock Out Menit"] -
        visit_unique["Clock In Menit"]
    )

    visit_unique.loc[
        visit_unique["Durasi Menit"] < 0,
        "Durasi Menit"
    ] += 1440

else:
    visit_unique["Durasi Menit"] = np.nan


# =========================================================
# 11. VISIT COMPLIANCE
# =========================================================

compliance_available = False

compliance_sales = pd.DataFrame()
compliance_branch = pd.DataFrame()

if (
    PLAN_ID
    and PLAN_SALES
    and VISIT_PLAN
    and VS
):
    planned = plan[
        [PLAN_ID, PLAN_SALES]
    ].dropna().drop_duplicates()

    actual = visit[
        [VISIT_PLAN, VS]
    ].dropna().drop_duplicates()

    actual = actual.rename(
        columns={VISIT_PLAN: PLAN_ID}
    )

    # Match planned visit by plan ID and salesman
    actual_pairs = set(
        zip(actual[PLAN_ID], actual[VS])
    )

    planned["Terealisasi"] = [
        int((row[PLAN_ID], row[PLAN_SALES]) in actual_pairs)
        for _, row in planned.iterrows()
    ]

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

    if SC and SN:
        sales_lookup = salesman[
            [SC, SN] + ([SCB] if SCB else [])
        ].drop_duplicates(subset=[SC])

        compliance_sales = compliance_sales.merge(
            sales_lookup,
            left_on=PLAN_SALES,
            right_on=SC,
            how="left"
        )

    if SCB and CB and BN and SCB in compliance_sales.columns:
        compliance_sales = compliance_sales.merge(
            branch[[CB, BN]].drop_duplicates(),
            left_on=SCB,
            right_on=CB,
            how="left"
        )

        compliance_branch = (
            compliance_sales.groupby(
                [CB, BN],
                dropna=False
            )
            .agg(
                Total_Rencana=("Total_Rencana", "sum"),
                Rencana_Terealisasi=(
                    "Rencana_Terealisasi", "sum"
                )
            )
            .reset_index()
        )

        compliance_branch["Visit Compliance"] = (
            compliance_branch["Rencana_Terealisasi"] /
            compliance_branch["Total_Rencana"].replace(0, np.nan) * 100
        )

    compliance_available = True


# =========================================================
# 12. CREDIT RISK
# =========================================================

credit = customer.copy()

if CC:
    credit = credit.drop_duplicates(
        subset=[CC]
    )

credit["Limit Analisis"] = (
    numeric(credit[LIMIT])
    if LIMIT else np.nan
)

credit["Saldo Awal Analisis"] = (
    numeric(credit[BALANCE])
    if BALANCE else np.nan
)

if ORDER_CUSTOMER and CC:
    order_customer = (
        orders_work.groupby(ORDER_CUSTOMER)[
            "Nilai Order Analisis"
        ]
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

credit["Penagihan"] = credit["Kode Customer"].map(visit.groupby("Kode Customer")["Penagihan"].sum()).fillna(0)

credit["Estimasi Saldo Setelah Order"] = (
    credit["Saldo Awal Analisis"].fillna(0) +
    credit["Nilai Order Analisis"] -
    credit["Penagihan"]
)

credit["Kelebihan Limit"] = (
    credit["Estimasi Saldo Setelah Order"] -
    credit["Limit Analisis"]
).clip(lower=0)

credit["Melebihi Limit"] = (
    (credit["Kelebihan Limit"] > 0) & (credit["Limit Analisis"] > 0)
)

risky = credit[
    credit["Melebihi Limit"]
].copy()

risky = risky.sort_values(
    "Kelebihan Limit",
    ascending=False
)


# =========================================================
# 13. DATA QUALITY
# =========================================================

quality_rows = []

for name, df in data.items():
    quality_rows.append({
        "Tabel": name,
        "Jumlah Baris": len(df),
        "Jumlah Kolom": len(df.columns),
        "Sel Kosong": int(df.isna().sum().sum()),
        "Persentase Kosong": round(
            df.isna().sum().sum() /
            max(df.size, 1) * 100,
            2
        ),
        "Baris Duplikat": int(df.duplicated().sum())
    })

quality_df = pd.DataFrame(quality_rows)

# Primary key checks
key_definitions = [
    ("Master_Cabang", CB),
    ("Master_Salesman", SC),
    ("Master_Customer", CC),
    ("Master_Barang", find_col(product, ["Kode Barang"])),
    ("Realisasi_Visit", VI),
    ("Master_Order", ORDER_ID)
]

primary_rows = []

for table_name, key in key_definitions:
    if key:
        df = data[table_name]

        primary_rows.append({
            "Tabel": table_name,
            "Primary Key": key,
            "Duplikasi Key": int(df[key].duplicated().sum()),
            "Key Kosong": int(df[key].isna().sum()),
            "Status": (
                "Perlu pemeriksaan"
                if df[key].duplicated().sum() > 0
                or df[key].isna().sum() > 0
                else "Sesuai"
            )
        })

primary_df = pd.DataFrame(primary_rows)

# Relationship checks
relationship_rows = []


def check_relation(source, source_key, target, target_key, label):
    if (
        source_key
        and target_key
        and source_key in source.columns
        and target_key in target.columns
    ):
        source_values = set(source[source_key].dropna())
        target_values = set(target[target_key].dropna())

        unmatched = source_values - target_values

        relationship_rows.append({
            "Relasi": label,
            "Jumlah Kode Sumber": len(source_values),
            "Kode Tidak Ditemukan": len(unmatched),
            "Status": (
                "Perlu pemeriksaan"
                if unmatched else "Sesuai"
            )
        })


check_relation(
    data["Master_Salesman"], SCB, data["Master_Cabang"], CB,
    "Salesman → Cabang"
)

check_relation(
    data["Realisasi_Visit"], VS, data["Master_Salesman"], SC,
    "Visit → Salesman"
)

check_relation(
    data["Realisasi_Visit"], VC, data["Master_Customer"], CC,
    "Visit → Customer"
)

check_relation(
    data["Master_Order"], ORDER_CUSTOMER, data["Master_Customer"], CC,
    "Order → Customer"
)

check_relation(
    data["Master_Order"], ORDER_VISIT, data["Realisasi_Visit"], VI,
    "Order → Visit"
)

if DETAIL_ORDER_ID and ORDER_ID:
    check_relation(
        data["Detail_Order"], DETAIL_ORDER_ID, data["Master_Order"], ORDER_ID,
        "Detail Order → Master Order"
    )

relationship_df = pd.DataFrame(relationship_rows)

missing_rows = []

for name, df in data.items():
    for col in df.columns:
        count = int(df[col].isna().sum())

        if count > 0:
            missing_rows.append({
                "Tabel": name,
                "Kolom": col,
                "Jumlah Kosong": count,
                "Persentase Kosong": round(
                    count / max(len(df), 1) * 100,
                    2
                )
            })

missing_df = pd.DataFrame(missing_rows)

if not missing_df.empty:
    missing_df = missing_df.sort_values(
        "Persentase Kosong",
        ascending=False
    )


# =========================================================
# 14. FRAUD AND OPERATIONAL ANOMALIES
# =========================================================

short_visit = visit_unique[
    visit_unique["Durasi Menit"].notna()
    & (visit_unique["Durasi Menit"] < 10)
].copy()

missing_clockout = (
    int(visit[VOUT].isna().sum())
    if VOUT else 0
)

missing_out = (
    visit[visit[VOUT].isna()].copy()
    if VOUT else pd.DataFrame()
)

# GPS anomaly from an existing distance column
gps_anomaly = pd.DataFrame()

if GPS_DISTANCE:
    visit_unique["GPS Analisis"] = numeric(
        visit_unique[GPS_DISTANCE]
    )

    gps_anomaly = visit_unique[
        visit_unique["GPS Analisis"] > 1000
    ].copy()

# Discount review
discount_review = pd.DataFrame()

if DETAIL_DISCOUNT:
    detail_work = detail.copy()

    detail_work["Diskon Analisis"] = numeric(
        detail_work[DETAIL_DISCOUNT]
    )

    discount_review = detail_work[
        detail_work["Diskon Analisis"] > 0
    ].copy()

DISCOUNT_LIMIT = "Disc Standar"
disc = detail.merge(orders[["Kode Order", "Kode Customer"]], on="Kode Order")
disc["Disc Standar"] = disc["Kode Customer"].map(pos["Disc"])
disc["Kelebihan Diskon (Rp)"] = disc["Qty"] * disc["Harga"] * (disc["Disc"] - disc["Disc Standar"])
discount_anomaly = disc[disc["Disc"] - disc["Disc Standar"] > 1e-6].sort_values("Kelebihan Diskon (Rp)", ascending=False)

# Sinyal masalah per salesman
sig = salesman.set_index("Kode Sales")[["Nama Sales"]]
sig["Kepatuhan (%)"] = compliance_sales.set_index(PLAN_SALES)["Visit Compliance"]
sig["Effective Call (%)"] = effective_sales.set_index(VS)["Effective Call"]
sig["Kasus GPS"] = gps_anomaly.groupby(VS).size()
sig["Kunjungan singkat"] = short_visit.groupby(VS).size()
sig["Kelebihan diskon (Rp)"] = discount_anomaly.groupby("Kode Sales")["Kelebihan Diskon (Rp)"].sum()
sig = sig.fillna({"Kasus GPS": 0, "Kunjungan singkat": 0, "Kelebihan diskon (Rp)": 0})
rules = {"Kepatuhan <80%": sig["Kepatuhan (%)"] < 80, "EC <28%": sig["Effective Call (%)"] < 28,
         "GPS 10+ kasus": sig["Kasus GPS"] >= 10, "Singkat 10+ kasus": sig["Kunjungan singkat"] >= 10,
         "Diskon lebih Rp1 jt+": sig["Kelebihan diskon (Rp)"] >= 1e6}
sig["Alasan"] = [", ".join(k for k, m in rules.items() if m[x]) for x in sig.index]


def top_codes(col, n):
    return ", ".join(sig[sig[col] > 0].nlargest(n, col).index) or "-"


# =========================================================
# 15. HEADER AND SIDEBAR
# =========================================================

st.markdown("""
<div class="hero">
    <h1>FUBORU BUSINESS PERFORMANCE ANALYTICS</h1>
    <p>Sales Performance • Operational Monitoring • Credit Risk Management</p>
</div>
""", unsafe_allow_html=True)

st.caption(
    f"Dataset: {EXCEL_FILE.name} | "
    f"Total tabel: {len(data)} | "
    f"Total data kunjungan: {len(visit_unique):,}"
)

st.sidebar.success("Dataset berhasil dimuat")
filtered_visit = visit_unique.copy()

filtered_effective = (
    filtered_visit["Effective"].sum()
)

effective_rate = (
    filtered_effective / len(filtered_visit) * 100
    if len(filtered_visit) else 0
)

# =========================================================
# 16. EXECUTIVE KPI
# =========================================================

st.subheader("Executive Overview")

k1, k2, k3, k4 = st.columns(4)

k1.metric(
    "Total Kunjungan",
    f"{len(filtered_visit):,}"
)

k2.metric(
    "Effective Visit",
    f"{int(filtered_effective):,}"
)

k3.metric(
    "Effective Call",
    pct(effective_rate)
)

k4.metric(
    "Total Penjualan",
    money(total_sales)
)

st.divider()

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
        st.markdown("#### Effective Call per Cabang")

        chart_bar(
            effective_branch.sort_values(
                "Effective Call"
            ),
            "Effective Call",
            BRANCH_NAME,
            "Effective Call per Cabang (%)",
            "overview_effective_branch"
        )

    with c2:
        st.markdown("#### Visit Compliance per Cabang")

        if not compliance_branch.empty:
            chart_bar(
                compliance_branch.sort_values(
                    "Visit Compliance"
                ),
                "Visit Compliance",
                BN,
                "Visit Compliance per Cabang (%)",
                "overview_compliance_branch"
            )
        else:
            st.warning(
                "Visit Compliance belum dapat dihitung. "
                "Pastikan kode plan tersedia di kedua tabel."
            )

    st.markdown("### Indikator Risiko")

    r1, r2, r3, r4 = st.columns(4)

    r1.metric(
        "Clock Out Kosong",
        f"{missing_clockout:,}"
    )

    r2.metric(
        "Kunjungan < 10 Menit",
        f"{len(short_visit):,}"
    )

    r3.metric(
        "GPS > 1 KM",
        f"{len(gps_anomaly):,}"
    )

    r4.metric(
        "Customer Melebihi Limit",
        f"{len(risky):,}"
    )

    st.markdown("### Ringkasan Temuan")

    st.markdown(
        f"""
        <div class="section-note">
        <b>Sales Performance</b><br>
        Terdapat {len(filtered_visit):,} kunjungan dengan
        effective call sebesar {pct(effective_rate)}.
        </div>
        """,
        unsafe_allow_html=True
    )

    st.markdown(
        f"""
        <div class="warning-note">
        <b>Operational Monitoring</b><br>
        Terdapat {missing_clockout:,} kunjungan tanpa Clock Out
        dan {len(short_visit):,} kunjungan berdurasi di bawah 10 menit.
        </div>
        """,
        unsafe_allow_html=True
    )

    st.markdown(
        f"""
        <div class="warning-note">
        <b>Credit Risk</b><br>
        Terdapat {len(risky):,} customer dengan estimasi
        saldo (awal + order - penagihan) melebihi kredit limit.
        </div>
        """,
        unsafe_allow_html=True
    )


# =========================================================
# TAB 1 - DATA QUALITY
# =========================================================

with tabs[1]:

    st.markdown("### Ringkasan Tabel")
    display_table(quality_df)
    st.markdown("### Data Kosong")
    display_table(missing_df, height=150)
    st.caption("Kode Plan kosong = kunjungan di luar rencana. Clock Out kosong = durasi tidak bisa diverifikasi.")
    st.markdown("### Interpretasi Hasil Pemeriksaan")

    if not primary_df.empty:
        pk_issues = primary_df[
            primary_df["Status"] == "Perlu pemeriksaan"
        ]

        if not pk_issues.empty:
            st.warning("Ditemukan masalah pada Primary Key:")
            st.dataframe(pk_issues, use_container_width=True)
        else:
            st.success(
                "Primary Key pada tabel yang diperiksa "
                "tidak memiliki duplikasi atau nilai kosong."
            )

    if not relationship_df.empty:
        st.markdown("#### Temuan Relasi Antar Tabel")

        for _, row in relationship_df.iterrows():
            if row["Kode Tidak Ditemukan"] > 0:
                st.warning(
                    f"{row['Relasi']}: ditemukan "
                    f"{row['Kode Tidak Ditemukan']} kode "
                    "yang tidak memiliki pasangan."
                )
            else:
                st.success(
                    f"{row['Relasi']}: seluruh kode sumber "
                    "memiliki pasangan."
                )

    st.markdown("#### Kesimpulan")

    if not primary_df.empty:
        total_pk_issue = len(
            primary_df[primary_df["Status"] == "Perlu pemeriksaan"]
        )
    else:
        total_pk_issue = 0

    if not relationship_df.empty:
        total_orphan = relationship_df["Kode Tidak Ditemukan"].sum()
    else:
        total_orphan = 0

    if total_pk_issue == 0 and total_orphan == 0:
        st.success(
            "Berdasarkan pemeriksaan, Primary Key pada tabel "
            "yang diuji tidak menunjukkan masalah dan seluruh "
            "relasi yang diperiksa memiliki pasangan data."
        )
    else:
        st.warning(
            f"Ditemukan {total_pk_issue} pemeriksaan Primary Key "
            f"yang perlu ditindaklanjuti dan {total_orphan} kode "
            "yang tidak memiliki pasangan pada relasi tabel. "
            "Data tersebut perlu diverifikasi sebelum digunakan "
            "untuk analisis lebih lanjut."
        )

    st.info(
        "Pemeriksaan ini mencakup kelengkapan, duplikasi, "
        "keunikan Primary Key, dan integritas relasi antar tabel."
    )

# =========================================================
# TAB 2 - VISIT PERFORMANCE
# =========================================================

with tabs[2]:

    st.subheader("2. Visit Compliance dan Effective Call")

    st.markdown(
        '<div class="section-note">Visit Compliance mengukur '
        'realisasi terhadap rencana kunjungan. Effective Call '
        'mengukur proporsi kunjungan yang menghasilkan order.</div>',
        unsafe_allow_html=True
    )

    st.markdown("### A. Visit Compliance per Cabang")

    if not compliance_branch.empty:
        display_table(
            compliance_branch.sort_values(
                "Visit Compliance"
            )
        )

        chart_bar(
            compliance_branch.sort_values(
                "Visit Compliance"
            ),
            "Visit Compliance",
            BN,
            "Visit Compliance per Cabang",
            "visit_compliance_branch"
        )
    else:
        st.warning(
            "Visit Compliance per cabang belum dapat dihitung "
            "karena kode plan tidak ditemukan atau tidak cocok."
        )

    st.markdown("### B. Visit Compliance per Salesman")

    if not compliance_sales.empty:
        display_table(
            compliance_sales.sort_values(
                "Visit Compliance"
            )
        )

        chart_bar(
            compliance_sales.sort_values(
                "Visit Compliance"
            ).head(20),
            "Visit Compliance",
            SN,
            "Visit Compliance per Salesman (20 terendah)",
            "visit_compliance_salesman"
        )
    else:
        st.info("Data Visit Compliance salesman belum tersedia.")

    st.divider()

    st.markdown("### C. Effective Call per Cabang")

    display_table(
        effective_branch.sort_values(
            "Effective Call"
        )
    )

    chart_bar(
        effective_branch.sort_values(
            "Effective Call"
        ),
        "Effective Call",
        BRANCH_NAME,
        "Effective Call per Cabang",
        "effective_branch"
    )

    st.markdown("### D. Effective Call per Salesman")

    if not effective_sales.empty:
        display_table(
            effective_sales.sort_values(
                "Effective Call"
            )
        )

        chart_bar(
            effective_sales.sort_values(
                "Effective Call"
            ).head(20),
            "Effective Call",
            SALES_NAME,
            "Effective Call per Salesman (20 terendah)",
            "effective_salesman"
        )
    else:
        st.info("Data Effective Call salesman belum tersedia.")

    st.divider()

    st.markdown("### E. Durasi Kunjungan")

    duration = filtered_visit[
        "Durasi Menit"
    ].dropna()

    d1, d2, d3 = st.columns(3)

    d1.metric(
        "Rata-rata Durasi",
        f"{duration.mean():.2f} menit" if len(duration) else "-"
    )

    d2.metric(
        "Durasi Minimum",
        f"{duration.min():.2f} menit" if len(duration) else "-"
    )

    d3.metric(
        "Durasi Maksimum",
        f"{duration.max():.2f} menit" if len(duration) else "-"
    )

    if len(duration):
        fig = px.histogram(
            duration,
            x=duration,
            nbins=25,
            title="Distribusi Durasi Kunjungan",
            color_discrete_sequence=["#3769cc"]
        )

        fig.update_layout(
            template="plotly_white",
            height=380
        )

        st.plotly_chart(
            fig,
            use_container_width=True,
            key="visit_duration_distribution"
        )


# =========================================================
# TAB 3 - BRANCH AND SALESMAN
# =========================================================

with tabs[3]:

    st.subheader("3. Cabang dan Salesman yang Perlu Diperhatikan")

    st.markdown(
        '<div class="section-note">Prioritas evaluasi ditentukan '
        'berdasarkan efektivitas kunjungan dan kepatuhan terhadap '
        'rencana kunjungan.</div>',
        unsafe_allow_html=True
    )

    st.markdown("### A. Cabang dengan Effective Call Terendah")

    lowest_branch = effective_branch.sort_values(
        "Effective Call"
    ).head(5)

    display_table(lowest_branch)

    if not lowest_branch.empty:
        worst = lowest_branch.iloc[0]

        st.markdown(
            f"""
            <div class="warning-note">
            <b>Prioritas evaluasi:</b> {worst[BRANCH_NAME]}.
            Effective Call tercatat sebesar
            {worst['Effective Call']:.2f}%,
            berdasarkan {int(worst['Total_Visit']):,} kunjungan.
            Cabang ini perlu diperiksa dari sisi kualitas kunjungan
            dan konversi menjadi order.
            </div>
            """,
            unsafe_allow_html=True
        )

    st.markdown("### B. Salesman dengan Effective Call Terendah")

    if not effective_sales.empty:
        lowest_sales = effective_sales.sort_values(
            "Effective Call"
        ).head(10)

        display_table(lowest_sales)

        st.write(
            "Salesman dengan effective call rendah perlu dievaluasi "
            "dari sisi kualitas interaksi, pemilihan customer, "
            "penawaran produk, dan tindak lanjut order."
        )

    st.markdown("### C. Cabang dengan Visit Compliance Terendah")

    if not compliance_branch.empty:
        lowest_compliance = compliance_branch.sort_values(
            "Visit Compliance"
        ).head(5)

        display_table(lowest_compliance)

    st.markdown("### D. Salesman dengan Visit Compliance Terendah")

    if not compliance_sales.empty:
        display_table(
            compliance_sales.sort_values(
                "Visit Compliance"
            ).head(10)
        )

    st.markdown("### Salesman Prioritas dan Alasannya")
    flagged = sig[sig["Alasan"] != ""]
    display_table(flagged.assign(n=flagged["Alasan"].str.count(",")).sort_values("n", ascending=False)
                  .drop(columns="n").reset_index())

    st.markdown("### E. Interpretasi untuk Manajemen")

    st.write("""
    Cabang dengan Effective Call rendah perlu dievaluasi karena
    banyak kunjungan belum menghasilkan transaksi.

    Cabang dengan Visit Compliance rendah perlu diperiksa karena
    rencana kunjungan belum seluruhnya terealisasi.

    Salesman dengan kedua indikator rendah perlu menjadi prioritas
    coaching dan monitoring oleh supervisor.
    """)


# =========================================================
# TAB 4 - FRAUD AND ANOMALIES
# =========================================================

with tabs[4]:

    st.subheader("4. Indikasi Kecurangan dan Pelanggaran")

    st.markdown(
        '<div class="warning-note">Anomali merupakan indikasi '
        'yang perlu diverifikasi lebih lanjut. Anomali tidak otomatis '
        'membuktikan adanya kecurangan.</div>',
        unsafe_allow_html=True
    )

    a1, a2, a3, a4 = st.columns(4)

    a1.metric(
        "Clock Out Kosong",
        f"{missing_clockout:,}"
    )

    a2.metric(
        "Durasi < 10 Menit",
        f"{len(short_visit):,}"
    )

    a3.metric(
        "GPS > 1 KM",
        f"{len(gps_anomaly):,}"
    )

    a4.metric(
        "Diskon Melebihi Batas",
        f"{len(discount_anomaly):,}"
    )

    st.markdown("### A. Kunjungan dengan Durasi Kurang dari 10 Menit")

    if not short_visit.empty:
        cols = [
            c for c in [
                VI, VS, VC, VIN, VOUT,
                "Durasi Menit",
                BRANCH_NAME,
                SALES_NAME
            ]
            if c and c in short_visit.columns
        ]

        display_table(
            short_visit[cols].sort_values(
                "Durasi Menit"
            )
        )
    else:
        st.info("Tidak ditemukan kunjungan di bawah 10 menit.")

    st.markdown("### B. Kunjungan Tanpa Clock Out")

    if not missing_out.empty:
        cols = [
            c for c in [
                VI, VS, VC, VIN, VOUT
            ]
            if c and c in missing_out.columns
        ]

        display_table(missing_out[cols])
    else:
        st.success("Tidak ditemukan Clock Out kosong.")

    st.markdown("### C. Anomali GPS")

    if GPS_DISTANCE:
        if not gps_anomaly.empty:
            cols = [
                c for c in [
                    VI, VS, VC,
                    GPS_DISTANCE,
                    BRANCH_NAME
                ]
                if c and c in gps_anomaly.columns
            ]

            display_table(
                gps_anomaly[cols].sort_values(
                    GPS_DISTANCE,
                    ascending=False
                )
            )
        else:
            st.info(
                "Tidak ditemukan jarak GPS di atas 1.000 meter."
            )
    else:
        st.warning(
            "Kolom jarak GPS belum teridentifikasi. "
            "Pemeriksaan GPS belum dapat disimpulkan."
        )

    st.markdown("### D. Diskon di Atas Standar Customer")
    st.write(f"{len(discount_anomaly):,} baris, nilai kelebihan "
             f"{money(discount_anomaly['Kelebihan Diskon (Rp)'].sum())}.")
    display_table(discount_anomaly[["Kode Order", "Kode Sales", "Kode Customer", "Nama Barang",
                                    "Disc", "Disc Standar", "Kelebihan Diskon (Rp)"]])

    st.markdown("### E. Salesman dengan Kasus Terbanyak")
    for col in ["Kasus GPS", "Kunjungan singkat", "Kelebihan diskon (Rp)"]:
        chart_bar(sig[sig[col] > 0].nlargest(5, col).reset_index().sort_values(col),
                  col, "Kode Sales", col, "top_" + col)

    st.markdown("### Kesimpulan Anomali")

    st.write("""
    Temuan yang perlu ditindaklanjuti meliputi kunjungan terlalu
    singkat, Clock Out kosong, jarak GPS tidak wajar, serta
    transaksi dengan diskon yang perlu diverifikasi.

    Pemeriksaan lanjutan dapat dilakukan dengan mencocokkan
    bukti kunjungan, lokasi GPS, waktu transaksi, dan persetujuan
    diskon dari pihak berwenang.
    """)


# =========================================================
# TAB 5 - CREDIT RISK
# =========================================================

with tabs[5]:

    st.subheader("5. Analisis Risiko Kredit Customer")

    st.markdown(
        '<div class="section-note">Analisis membandingkan '
        'saldo piutang (saldo awal + order - penagihan) '
        'dengan kredit limit customer.</div>',
        unsafe_allow_html=True
    )

    cr1, cr2, cr3, cr4 = st.columns(4)

    cr1.metric(
        "Customer Berisiko",
        f"{len(risky):,}"
    )

    cr2.metric(
        "Total Customer",
        f"{len(credit):,}"
    )

    cr3.metric(
        "Total Kelebihan Limit",
        money(risky["Kelebihan Limit"].sum())
    )

    cr4.metric(
        "Nilai Order Customer Berisiko",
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
                "Penagihan",
                "Estimasi Saldo Setelah Order",
                "Kelebihan Limit"
            ]
            if c and c in risky.columns
        ]

        display_table(
            risky[display_cols],
            height=500
        )

        st.markdown(
            '<div class="warning-note">Customer dengan '
            'kelebihan limit terbesar perlu diprioritaskan '
            'untuk pemeriksaan piutang dan evaluasi order berikutnya.'
            '</div>',
            unsafe_allow_html=True
        )

        top_risk = risky.head(10)

        if CN:
            fig = px.bar(
                top_risk.sort_values("Kelebihan Limit"),
                x="Kelebihan Limit",
                y=CN,
                orientation="h",
                title="10 Customer dengan Kelebihan Limit Terbesar",
                color="Kelebihan Limit",
                color_continuous_scale="Reds"
            )

            fig.update_layout(
                template="plotly_white",
                height=450
            )

            st.plotly_chart(
                fig,
                use_container_width=True,
                key="credit_top_risk"
            )

    else:
        st.success(
            "Tidak ditemukan customer yang melebihi limit "
            "berdasarkan estimasi yang dihitung."
        )

    st.markdown("### Rekomendasi Pengendalian Kredit")

    st.write("""
    1. Prioritaskan penagihan kepada customer dengan kelebihan
       limit terbesar.
    2. Terapkan notifikasi ketika estimasi saldo mendekati
       atau melewati kredit limit.
    3. Lakukan evaluasi sebelum menyetujui order baru
       untuk customer berisiko.
    """)

    st.caption(
        "Catatan: estimasi saldo setelah order dihitung dari "
        "saldo piutang awal + order - penagihan selama periode "
        "dataset. Angka ini estimasi karena umur faktur "
        "tidak tersedia."
    )


# =========================================================
# TAB 6 - MANAGEMENT RECOMMENDATIONS
# =========================================================

with tabs[6]:

    st.subheader("6. Rekomendasi untuk Manajemen")

    st.markdown(
        '<div class="section-note">Rekomendasi disusun berdasarkan '
        'temuan kinerja penjualan, operasional, dan risiko kredit.</div>',
        unsafe_allow_html=True
    )

    st.markdown("### Rekomendasi 1 — Evaluasi Produktivitas Sales")

    st.write("""
    Melakukan evaluasi rutin terhadap cabang dan salesman
    dengan Visit Compliance dan Effective Call rendah.

    Supervisor dapat menggunakan kedua indikator tersebut
    untuk menentukan prioritas coaching, memperbaiki rencana
    kunjungan, dan meningkatkan konversi kunjungan menjadi order.
    """)

    st.info(f"Prioritas coaching: salesman pada tabel alasan di tab Cabang & Salesman.")

    st.markdown("### Rekomendasi 2 — Penguatan Pengawasan Operasional")

    st.write("""
    Memperkuat validasi aktivitas kunjungan melalui Clock In,
    Clock Out, durasi kunjungan, dan lokasi GPS.

    Setiap anomali perlu masuk ke daftar monitoring supervisor
    agar dapat diverifikasi berdasarkan bukti operasional.
    """)

    st.info(f"Audit dulu GPS: {top_codes('Kasus GPS', 5)}. Durasi: {top_codes('Kunjungan singkat', 5)}. "
            f"Diskon: {top_codes('Kelebihan diskon (Rp)', 3)}.")

    st.markdown("### Rekomendasi 3 — Pengendalian Risiko Kredit")

    st.write("""
    Mengintegrasikan informasi kredit limit, saldo piutang,
    transaksi order, dan pembayaran customer.

    Sistem perlu memberikan peringatan sebelum transaksi
    melewati batas kredit dan memprioritaskan penagihan
    kepada customer dengan eksposur tertinggi.
    """)

    st.info(f"Tagih {len(risky)} customer lewat limit, mulai dari nilai terbesar.")

    st.divider()

    st.markdown("### Strategi Jika Data Mencapai 100 Juta Baris")

    scale_data = pd.DataFrame([
        {
            "Tahapan": "Database",
            "Teknologi": "PostgreSQL / BigQuery",
            "Pendekatan": "Memindahkan penyimpanan dari Excel ke database."
        },
        {
            "Tahapan": "ETL / ELT",
            "Teknologi": "Python / Airflow",
            "Pendekatan": "Mengotomatisasi proses pengambilan dan pembersihan."
        },
        {
            "Tahapan": "Data Processing",
            "Teknologi": "SQL / Spark",
            "Pendekatan": "Melakukan transformasi dan agregasi di sisi database."
        },
        {
            "Tahapan": "Optimization",
            "Teknologi": "Indexing / Partitioning",
            "Pendekatan": "Mempercepat pencarian dan pengambilan data."
        },
        {
            "Tahapan": "Data Warehouse",
            "Teknologi": "BigQuery / Data Warehouse",
            "Pendekatan": "Menyediakan data terstruktur untuk analisis."
        },
        {
            "Tahapan": "Dashboard",
            "Teknologi": "Power BI / Streamlit",
            "Pendekatan": "Menampilkan data agregat sesuai kebutuhan manajemen."
        }
    ])

    display_table(scale_data)

    st.markdown("### Penjelasan Pendekatan")

    st.write("""
    Jika volume data mencapai 100 juta baris, saya tidak akan
    memproses seluruh data melalui Excel atau memuat semua
    data ke memori aplikasi.

    Data akan disimpan di database atau data warehouse.
    Proses pembersihan dan agregasi dilakukan menggunakan SQL
    atau Spark sesuai kebutuhan.

    Indexing dan partitioning digunakan untuk meningkatkan
    efisiensi pencarian data. Dashboard kemudian mengambil
    data yang telah difilter atau diagregasi sehingga
    penggunaan memori lebih efisien dan visualisasi lebih cepat.
    """)

    st.divider()

    st.markdown("### Ringkasan Prioritas Manajemen")

    priorities = pd.DataFrame([
        {
            "Prioritas": "Sales Performance",
            "Fokus": "Visit Compliance dan Effective Call",
            "Tindakan": "Evaluasi dan coaching salesman"
        },
        {
            "Prioritas": "Operational Control",
            "Fokus": "Clock Out, GPS, dan durasi kunjungan",
            "Tindakan": "Verifikasi anomali operasional"
        },
        {
            "Prioritas": "Credit Risk",
            "Fokus": "Kelebihan kredit limit",
            "Tindakan": "Prioritas penagihan dan kontrol order"
        }
    ])

    display_table(priorities)


# =========================================================
# 17. FOOTER
# =========================================================

st.divider()

st.caption(
    "Fuboru Business Performance Analytics | "
    "Sales Performance • Operational Monitoring • Credit Risk"
)
