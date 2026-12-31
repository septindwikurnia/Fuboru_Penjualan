from pathlib import Path
import numpy as np, pandas as pd, plotly.express as px, streamlit as st

st.set_page_config(page_title="Fuboru | Kinerja Sales", page_icon="📊", layout="wide")
FILE = Path(__file__).parent / "01_Data_Sales_2026_Dummy.xlsx"
BLUE, RED = "#2563a8", "#c0392b"

@st.cache_data(show_spinner="Membaca data...")
def load(path):
    d = pd.read_excel(path, sheet_name=None); d.pop("Petunjuk", None)
    c, v, o = d["Master_Customer"], d["Realisasi_Visit"].copy(), d["Master_Order"]
    s = d["Master_Salesman"].merge(d["Master_Cabang"], on="Kode Cabang")
    v = v.merge(c[["Kode Customer", "Nama Customer", "Latitude", "Longitude"]], on="Kode Customer", how="left")
    a, b, x, y = [np.radians(v[k]) for k in ["Latitude", "GPS Latitude", "Longitude", "GPS Longitude"]]
    v["Jarak (km)"] = 12742 * np.arcsin(np.sqrt(np.sin((b-a)/2)**2 + np.cos(a)*np.cos(b)*np.sin((y-x)/2)**2))
    mins = lambda z: pd.to_timedelta(z.astype("string"), errors="coerce").dt.total_seconds() / 60
    v["Durasi (menit)"] = mins(v["Clock Out"]) - mins(v["Clock In"])
    v["Effective"] = v["Kode Visit"].isin(o["Kode Visit"])
    p = d["Sales_Plan"].copy(); p["Realisasi"] = p["Kode Plan"].isin(v["Kode Plan"])
    l = d["Detail_Order"].merge(o[["Kode Order", "Kode Customer"]], on="Kode Order").merge(
        c[["Kode Customer", "Disc"]].rename(columns={"Disc": "Disc Standar"}), on="Kode Customer")
    l["Kelebihan Diskon (Rp)"] = l.Qty * l.Harga * (l.Disc - l["Disc Standar"])
    l = l[l.Disc - l["Disc Standar"] > 1e-6]
    cr = c.copy()
    cr["Order"] = cr["Kode Customer"].map(o.groupby("Kode Customer")["Total Order"].sum()).fillna(0)
    cr["Penagihan"] = cr["Kode Customer"].map(v.groupby("Kode Customer")["Penagihan"].sum()).fillna(0)
    cr["Saldo Akhir"] = cr["Saldo Piutang Awal"] + cr.Order - cr.Penagihan
    cr["Lewat Limit"] = (cr["Saldo Akhir"] - cr["Kredit Limit"]).clip(lower=0)
    cr["Pemakaian Limit (%)"] = cr["Saldo Akhir"] / cr["Kredit Limit"].replace(0, np.nan) * 100
    return d, s, v, p, l, cr

if not FILE.exists():
    st.error(f"Letakkan {FILE.name} satu folder dengan app.py."); st.stop()
d, S, V, P, L, CR = load(str(FILE))

st.sidebar.header("Filter")
cab = st.sidebar.multiselect("Cabang", sorted(S["Nama Cabang"].unique()), placeholder="Semua cabang")
pool = S[S["Nama Cabang"].isin(cab)] if cab else S
names = dict(zip(pool["Kode Sales"], pool["Kode Sales"] + " " + pool["Nama Sales"]))
pick = st.sidebar.multiselect("Salesman", list(names), format_func=names.get, placeholder="Semua salesman")
km = st.sidebar.slider("Batas jarak GPS (km)", 0.2, 5.0, 1.0, 0.1)
dur = st.sidebar.slider("Kunjungan singkat (< menit)", 2, 20, 10)
ids = pick or list(names)
S = S[S["Kode Sales"].isin(ids)]
V, P, L, CR = [t[t["Kode Sales"].isin(ids)] for t in (V, P, L, CR)]
V = V.assign(GPS=V["Jarak (km)"] > km, Singkat=V["Durasi (menit)"] < dur, NoOut=V["Clock Out"].isna())

# Ringkasan per salesman dan cabang
R = S.set_index("Kode Sales")[["Nama Sales", "Nama Cabang", "Target Omzet Bulanan (DPP)"]]
R = R.join(P.groupby("Kode Sales").Realisasi.agg(Rencana="size", Terealisasi="sum"))
R = R.join(V.groupby("Kode Sales").agg(Kunjungan=("Effective", "size"), Effective=("Effective", "sum"),
    GPS_jauh=("GPS", "sum"), Singkat=("Singkat", "sum"), Tanpa_clockout=("NoOut", "sum")))
R["Diskon lebih (Rp)"] = L.groupby("Kode Sales")["Kelebihan Diskon (Rp)"].sum()
R["DPP"] = d["Master_Order"].groupby("Kode Sales").DPP.sum()
R = R.fillna(0)
R["Target periode"] = R.pop("Target Omzet Bulanan (DPP)") * (29/30 + 30/31)

def rates(t):
    t["Kepatuhan (%)"] = t.Terealisasi / t.Rencana * 100
    t["Effective call (%)"] = t.Effective / t.Kunjungan * 100
    t["Capaian target (%)"] = t.DPP / t["Target periode"] * 100
    return t
B = rates(R.groupby("Nama Cabang").sum(numeric_only=True))
R = rates(R)
flags = {"Kepatuhan <80%": R["Kepatuhan (%)"] < 80, "EC <28%": R["Effective call (%)"] < 28,
         "GPS ≥10 kasus": R.GPS_jauh >= 10, "Singkat ≥10 kasus": R.Singkat >= 10,
         "Diskon lebih ≥Rp1 jt": R["Diskon lebih (Rp)"] >= 1e6}
R["Alasan"] = [", ".join(k for k, m in flags.items() if m[i]) for i in R.index]
R["Jumlah sinyal"] = sum(m.astype(int) for m in flags.values())

rp = lambda n: f"Rp{n/1e9:,.2f} M" if abs(n) >= 1e9 else f"Rp{n/1e6:,.1f} jt"
pct = lambda a, b: f"{a/b*100:.1f}%" if b else "-"
fmt = {c: st.column_config.NumberColumn(format="%.1f") for c in ["Kepatuhan (%)", "Effective call (%)", "Capaian target (%)", "Pemakaian Limit (%)", "Durasi (menit)"]}
fmt["Jarak (km)"] = st.column_config.NumberColumn(format="%.2f")

def table(t, name, index=False):
    st.dataframe(t, width="stretch", hide_index=not index, column_config=fmt)
    st.download_button("Unduh CSV", t.to_csv(index=index), f"{name}.csv", key=name)

def bar(t, x, y, title, color=BLUE):
    t = t.sort_values(x)
    f = px.bar(t, x=x, y=y, orientation="h", title=title, text_auto=".3s")
    f.update_traces(marker_color=color)
    f.update_layout(height=max(320, 28*len(t)+100), yaxis_title=None, margin=dict(l=10, r=10, t=50, b=10))
    st.plotly_chart(f, width="stretch")

over = CR[(CR["Kredit Limit"] > 0) & (CR["Lewat Limit"] > 0)].sort_values("Lewat Limit", ascending=False)

st.title("Fuboru: kinerja sales dan risiko")
st.caption("Periode 02-11-2026 s/d 30-12-2026. Data dummy. Filter di kiri berlaku untuk semua tab kecuali kualitas data.")
for col, (label, val) in zip(st.columns(5), [
        ("Kepatuhan kunjungan", pct(P.Realisasi.sum(), len(P))), ("Effective call", pct(V.Effective.sum(), len(V))),
        ("Penjualan (DPP)", rp(R.DPP.sum())), ("Piutang akhir", rp(CR["Saldo Akhir"].sum())), ("Customer lewat limit", len(over))]):
    col.metric(label, val)

t1, t2, t3, t4, t5, t6 = st.tabs(["1. Kualitas data", "2. Kepatuhan & EC", "3. Perlu perhatian", "4. Pelanggaran", "5. Piutang", "6. Rekomendasi & skala"])

with t1:
    keys = dict(Master_Cabang="Kode Cabang", Master_Salesman="Kode Sales", Master_Customer="Kode Customer",
                Master_Barang="Kode Barang", Sales_Plan="Kode Plan", Realisasi_Visit="Kode Visit", Master_Order="Kode Order")
    table(pd.DataFrame([{"Tabel": n, "Baris": len(t), "Sel kosong": int(t.isna().sum().sum()), "Baris duplikat": int(t.duplicated().sum()),
        "Key duplikat": int(t[keys[n]].duplicated().sum()) if n in keys else None} for n, t in d.items()]), "kualitas")
    rel = [("Master_Salesman","Kode Cabang","Master_Cabang"), ("Master_Customer","Kode Sales","Master_Salesman"),
           ("Sales_Plan","Kode Sales","Master_Salesman"), ("Sales_Plan","Kode Customer","Master_Customer"),
           ("Realisasi_Visit","Kode Customer","Master_Customer"), ("Realisasi_Visit","Kode Plan","Sales_Plan"),
           ("Master_Order","Kode Visit","Realisasi_Visit"), ("Detail_Order","Kode Order","Master_Order"), ("Detail_Order","Kode Barang","Master_Barang")]
    table(pd.DataFrame([{"Relasi": f"{a}.{k} → {b}", "Kode tanpa pasangan": int((~d[a][k].dropna().isin(d[b][k])).sum())} for a,k,b in rel]), "relasi")
    st.markdown("""**Temuan (seluruh data)**
- Tidak ada duplikasi key maupun kode yatim pada relasi yang diuji.
- 398 kunjungan tanpa Kode Plan adalah kunjungan di luar rencana (sesuai petunjuk data), bukan error.
- 87 kunjungan tanpa Clock Out. Durasinya tidak bisa diverifikasi.
- Total baris detail cocok dengan DPP, PPN 11% konsisten, dan harga sama dengan master barang.
- Data bersih secara struktur. Masalah utamanya ada pada perilaku transaksi (tab 4).""")

with t2:
    st.info("Kepatuhan = rencana yang dikunjungi / total rencana. Effective call = kunjungan yang menghasilkan order / total kunjungan (termasuk di luar rencana).")
    cols = ["Rencana","Terealisasi","Kepatuhan (%)","Kunjungan","Effective","Effective call (%)","Capaian target (%)"]
    x, y = st.columns(2)
    with x: bar(B.reset_index(), "Kepatuhan (%)", "Nama Cabang", "Kepatuhan per cabang")
    with y: bar(B.reset_index(), "Effective call (%)", "Nama Cabang", "Effective call per cabang")
    st.subheader("Per cabang"); table(B[cols].reset_index(), "cabang")
    st.subheader("Per salesman"); table(R.reset_index()[["Kode Sales","Nama Sales","Nama Cabang"]+cols], "salesman")
    f = px.scatter(R.reset_index(), x="Kepatuhan (%)", y="Effective call (%)", color="Nama Cabang", hover_name="Nama Sales",
                   hover_data=["Kode Sales"], title="Posisi tiap salesman (kiri bawah = prioritas coaching)")
    f.add_vline(x=80, line_dash="dot"); f.add_hline(y=28, line_dash="dot"); st.plotly_chart(f, width="stretch")
    st.caption("Capaian target memakai target prorata untuk 29 hari November dan 30 hari Desember.")

with t3:
    if len(B):
        for label, col in [("Kepatuhan terendah","Kepatuhan (%)"), ("Effective call terendah","Effective call (%)"), ("Capaian target terendah","Capaian target (%)")]:
            st.warning(f"{label}: **{B[col].idxmin()}** ({B[col].min():.1f}%)")
    st.subheader("Salesman dengan sinyal masalah")
    st.caption("Ambang: kepatuhan <80%, EC <28% (sekitar seperempat terbawah), ≥10 kasus GPS atau kunjungan singkat, atau kelebihan diskon ≥Rp1 juta.")
    table(R[R["Jumlah sinyal"] > 0].sort_values(["Jumlah sinyal","Kepatuhan (%)"], ascending=[False,True]).reset_index()[
        ["Kode Sales","Nama Sales","Nama Cabang","Jumlah sinyal","Alasan","Kepatuhan (%)","Effective call (%)"]], "perhatian")

with t4:
    st.warning("Ini bukti data yang mengarah pada pelanggaran. Kepastian kecurangan tetap perlu verifikasi lapangan (foto, konfirmasi toko, surat persetujuan diskon).")
    for col, (label, val) in zip(st.columns(4), [("GPS di luar batas", int(V.GPS.sum())), ("Kunjungan singkat", int(V.Singkat.sum())),
            ("Tanpa Clock Out", int(V.NoOut.sum())), ("Kelebihan diskon", rp(L["Kelebihan Diskon (Rp)"].sum()))]):
        col.metric(label, val)
    base = ["Kode Visit","Tanggal","Kode Sales","Nama Customer","Clock In","Clock Out","Durasi (menit)","Jarak (km)","Effective","Keterangan"]
    st.subheader("A. Check-in jauh dari lokasi toko")
    g = R[R.GPS_jauh > 0].nlargest(10, "GPS_jauh").reset_index()
    if len(g):
        bar(g, "GPS_jauh", "Kode Sales", "10 salesman dengan kasus GPS terbanyak", RED)
        who = st.selectbox("Lihat bukti per salesman", g["Kode Sales"], format_func=names.get)
        e = V[V.GPS & (V["Kode Sales"] == who)].sort_values("Jarak (km)", ascending=False)
        st.write(f"{len(e)} kunjungan lebih dari {km} km dari toko, {int(e.Effective.sum())} di antaranya menghasilkan order.")
        pts = pd.concat([e[["GPS Latitude","GPS Longitude"]].set_axis(["lat","lon"], axis=1).assign(warna=RED),
                         e[["Latitude","Longitude"]].set_axis(["lat","lon"], axis=1).assign(warna=BLUE)])
        if len(pts): st.map(pts, color="warna", size=60); st.caption("Merah: posisi check-in. Biru: lokasi toko.")
        table(e[base], "bukti_gps")
    st.subheader("B. Kunjungan sangat singkat")
    table(V[V.Singkat].sort_values("Durasi (menit)")[base], "singkat")
    st.subheader("C. Diskon di atas standar customer")
    if len(L):
        bar(R[R["Diskon lebih (Rp)"] > 0].nlargest(10, "Diskon lebih (Rp)").reset_index(), "Diskon lebih (Rp)", "Kode Sales", "Nilai kelebihan diskon", RED)
    table(L[["Kode Order","Kode Sales","Kode Customer","Nama Barang","Qty","Harga","Disc","Disc Standar","Kelebihan Diskon (Rp)"]], "diskon")
    st.subheader("D. Tanpa Clock Out")
    table(V[V.NoOut][base], "tanpa_clockout")

with t5:
    st.info("Saldo akhir = saldo awal + total order (termasuk PPN) − penagihan.")
    st.write(f"**{len(over)} customer** melewati kredit limit, total kelebihan **{rp(over['Lewat Limit'].sum())}**. "
             f"Di antaranya {int((over.Penagihan == 0).sum())} tidak ada penagihan sama sekali, dan "
             f"{int((over['Saldo Piutang Awal'] > over['Kredit Limit']).sum())} sudah lewat limit sejak saldo awal.")
    if len(over):
        bar(over.head(15), "Lewat Limit", "Nama Customer", "15 kelebihan limit terbesar", RED)
    table(over[["Kode Customer","Nama Customer","Kode Sales","TOP (Hari)","Kredit Limit","Saldo Piutang Awal","Order","Penagihan","Saldo Akhir","Lewat Limit","Pemakaian Limit (%)"]], "piutang")
    st.caption("Umur piutang tidak dihitung karena data tidak memuat tanggal jatuh tempo per faktur.")

with t6:
    top = lambda c, n: ", ".join(R[R[c] > 0].nlargest(n, c).index) or "-"
    st.subheader("Tiga rekomendasi")
    st.markdown(f"""
**1. Kunci validasi kunjungan di aplikasi sales.** Tolak atau tandai check-in lebih dari {km} km dari toko, wajibkan Clock Out, dan tinjau kunjungan di bawah {dur} menit. Audit lebih dulu GPS: {top('GPS_jauh', 5)}; durasi: {top('Singkat', 5)}. Target: kasus turun minimal 80% dalam 1 bulan.

**2. Wajibkan persetujuan untuk diskon di atas standar dan order di atas limit.** Sistem menahan order sampai disetujui atasan. Periksa {top('Diskon lebih (Rp)', 3)}, lalu tagih {len(over)} customer lewat limit mulai dari nilai terbesar.

**3. Coaching mingguan berbasis kepatuhan dan effective call.** Prioritaskan salesman di tab 3. Susun ulang rute yang rencananya sering terlewat, dan bahas alasan gagal order (harga kompetitor, toko tutup, owner tidak ada, stok kosong).""")
    fail = V[~V.Effective].Keterangan.value_counts().rename_axis("Alasan").reset_index(name="Kunjungan")
    if len(fail): bar(fail, "Kunjungan", "Alasan", "Alasan kunjungan tanpa order")
    st.subheader("Jika data menjadi 100 juta baris")
    st.markdown("""
- **Simpan** di data warehouse (BigQuery atau ClickHouse), bukan Excel. File mentah dalam format Parquet.
- **Partisi** per tanggal, lalu **cluster** per cabang dan salesman agar query hanya membaca data yang perlu.
- **Muat incremental** (data baru saja) dengan Airflow atau dbt, disertai tes otomatis: key unik, relasi, Clock Out, dan rentang GPS.
- **Pra-agregasi** tabel harian per salesman dan customer. Dashboard membaca ringkasan ini, detail diambil hanya saat drill-down dengan paginasi.
- **Hitung jarak GPS dan aturan anomali sekali** saat data masuk, bukan setiap dashboard dibuka.
- **Spark** dipakai hanya bila transformasi tidak lagi efisien di warehouse.""")
