import streamlit as st
import pandas as pd
import sqlite3
import datetime
from io import BytesIO
import plotly.express as px
import plotly.graph_objects as go

# ==========================================
# 1. KONFIGURASI SISTEM & HALAMAN
# ==========================================
st.set_page_config(
    page_title="FinPro Enterprise - Smart Financial Manager",
    page_icon="👑",
    layout="wide",
    initial_sidebar_state="expanded"
)

# Custom CSS untuk mempercantik tampilan kartu metrik
st.markdown("""
<style>
    div[data-testid="metric-container"] {
        background-color: #f0f2f6;
        border: 1px solid #d6d9dc;
        padding: 5% 5% 5% 10%;
        border-radius: 10px;
        color: #1f2937;
    }
</style>
""", unsafe_allow_html=True)

DB_NAME = "finpro_database.db"

# ==========================================
# 2. ARSITEKTUR DATABASE (SQLITE MULTI-TABEL)
# ==========================================
def init_db():
    conn = sqlite3.connect(DB_NAME)
    c = conn.cursor()
    # Tabel 1: Transaksi Keuangan
    c.execute('''
        CREATE TABLE IF NOT EXISTS transaksi (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            tanggal TEXT,
            tipe TEXT,
            kategori TEXT,
            akun TEXT,
            nominal REAL,
            keterangan TEXT
        )
    ''')
    # Tabel 2: Anggaran Bulanan (Budgeting)
    c.execute('''
        CREATE TABLE IF NOT EXISTS anggaran (
            kategori TEXT PRIMARY KEY,
            batas_anggaran REAL
        )
    ''')
    conn.commit()
    conn.close()

# Fungsi CRUD Transaksi
def tambah_transaksi(tanggal, tipe, kategori, akun, nominal, keterangan):
    conn = sqlite3.connect(DB_NAME)
    c = conn.cursor()
    c.execute('''
        INSERT INTO transaksi (tanggal, tipe, kategori, akun, nominal, keterangan)
        VALUES (?, ?, ?, ?, ?, ?)
    ''', (tanggal, tipe, kategori, akun, nominal, keterangan))
    conn.commit()
    conn.close()

def update_transaksi(id_transaksi, tanggal, tipe, kategori, akun, nominal, keterangan):
    conn = sqlite3.connect(DB_NAME)
    c = conn.cursor()
    c.execute('''
        UPDATE transaksi 
        SET tanggal=?, tipe=?, kategori=?, akun=?, nominal=?, keterangan=?
        WHERE id=?
    ''', (tanggal, tipe, kategori, akun, nominal, keterangan, id_transaksi))
    conn.commit()
    conn.close()

def hapus_transaksi(id_transaksi):
    conn = sqlite3.connect(DB_NAME)
    c = conn.cursor()
    c.execute('DELETE FROM transaksi WHERE id = ?', (id_transaksi,))
    conn.commit()
    conn.close()

def get_transaksi():
    conn = sqlite3.connect(DB_NAME)
    df = pd.read_sql_query("SELECT * FROM transaksi ORDER BY tanggal DESC, id DESC", conn)
    conn.close()
    return df

# Fungsi CRUD Anggaran
def set_anggaran(kategori, batas):
    conn = sqlite3.connect(DB_NAME)
    c = conn.cursor()
    c.execute('''
        INSERT INTO anggaran (kategori, batas_anggaran) 
        VALUES (?, ?) 
        ON CONFLICT(kategori) DO UPDATE SET batas_anggaran=excluded.batas_anggaran
    ''', (kategori, batas))
    conn.commit()
    conn.close()

def get_anggaran():
    conn = sqlite3.connect(DB_NAME)
    df = pd.read_sql_query("SELECT * FROM anggaran", conn)
    conn.close()
    return df

init_db()

# ==========================================
# 3. FUNGSI EKSPOR EXCEL MULTI-SHEET
# ==========================================
def export_multi_sheet_excel(df_transaksi, df_anggaran):
    output = BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        # Sheet 1: Data Lengkap
        if not df_transaksi.empty:
            df_export = df_transaksi.drop(columns=['id'])
            df_export.to_excel(writer, index=False, sheet_name='Semua Transaksi')
            
            # Sheet 2: Ringkasan per Kategori
            ringkasan_kategori = df_transaksi.groupby(['tipe', 'kategori'])['nominal'].sum().reset_index()
            ringkasan_kategori.to_excel(writer, index=False, sheet_name='Ringkasan Kategori')
            
            # Sheet 3: Ringkasan per Akun (Dompet/Bank)
            ringkasan_akun = df_transaksi.groupby(['akun', 'tipe'])['nominal'].sum().unstack().fillna(0).reset_index()
            ringkasan_akun.to_excel(writer, index=False, sheet_name='Saldo Per Akun')
        else:
            pd.DataFrame({'Pesan': ['Belum ada data']}).to_excel(writer, index=False, sheet_name='Semua Transaksi')
            
        # Sheet 4: Data Anggaran
        if not df_anggaran.empty:
            df_anggaran.to_excel(writer, index=False, sheet_name='Target Anggaran')
            
    return output.getvalue()

# ==========================================
# 4. NAVIGASI SIDEBAR
# ==========================================
st.sidebar.title("👑 FinPro Enterprise")
st.sidebar.markdown("Sistem Manajemen Keuangan & Analitik Terpadu")
st.sidebar.markdown("---")

menu = st.sidebar.radio(
    "Pilih Modul:",
    [
        "📝 Manajemen Transaksi", 
        "📊 Analitis & Dashboard", 
        "🎯 Pengelolaan Anggaran", 
        "💡 Konsultan AI & Audit", 
        "📁 Ekspor Laporan Excel"
    ]
)

st.sidebar.markdown("---")
st.sidebar.caption("🔒 Data tersimpan aman di database lokal SQLite.")

df_tx = get_transaksi()
df_budget = get_anggaran()

# ==========================================
# 5. MODUL 1: MANAJEMEN TRANSAKSI (CRUD & FILTER)
# ==========================================
if menu == "📝 Manajemen Transaksi":
    st.title("📝 Manajemen Transaksi Keuangan")
    
    tab1, tab2, tab3 = st.tabs(["➕ Tambah Transaksi", "🔍 Cari & Filter Data", "⚙️ Edit & Hapus Data"])
    
    # TAB 1: TAMBAH DATA
    with tab1:
        with st.form("form_tambah_pro", clear_on_submit=True):
            col1, col2, col3 = st.columns(3)
            with col1:
                tanggal = st.date_input("Tanggal Transaksi", datetime.date.today())
                tipe = st.selectbox("Tipe Arus Kas", ["Pemasukan", "Pengeluaran"])
            with col2:
                if tipe == "Pemasukan":
                    kategori_opsi = ["Gaji Utama", "Bisnis & Usaha", "Investasi & Dividen", "Bonus / THR", "Lain-lain"]
                else:
                    kategori_opsi = ["Makanan & Minuman", "Hunian & Tagihan", "Transportasi", "Kesehatan", "Pendidikan", "Hiburan & Liburan", "Belanja Mandiri", "Asuransi", "Lainnya"]
                kategori = st.selectbox("Kategori", kategori_opsi)
                akun = st.selectbox("Akun / Sumber Dana", ["Bank BCA", "Bank Mandiri", "Bank BRI/BNI", "Dompet Tunai", "GoPay / OVO / Dana", "Kartu Kredit"])
            with col3:
                nominal = st.number_input("Nominal (Rp)", min_value=0.0, step=50000.0, format="%.2f")
                keterangan = st.text_input("Keterangan / Catatan")
                
            submit_add = st.form_submit_button("💾 Simpan Transaksi", use_container_width=True)
            if submit_add:
                if nominal > 0:
                    tambah_transaksi(tanggal.strftime("%Y-%m-%d"), tipe, kategori, akun, nominal, keterangan)
                    st.success("✅ Transaksi berhasil dicatat ke database!")
                    st.rerun()
                else:
                    st.error("⚠️ Nominal transaksi harus lebih dari 0!")

    # TAB 2: CARI & FILTER
    with tab2:
        if not df_tx.empty:
            col_f1, col_f2, col_f3 = st.columns(3)
            with col_f1:
                filter_tipe = st.multiselect("Filter Tipe:", options=df_tx['tipe'].unique(), default=df_tx['tipe'].unique())
            with col_f2:
                filter_akun = st.multiselect("Filter Akun:", options=df_tx['akun'].unique(), default=df_tx['akun'].unique())
            with col_f3:
                search_text = st.text_input("🔍 Cari Keterangan/Kategori:")
                
            df_filtered = df_tx[
                (df_tx['tipe'].isin(filter_tipe)) & 
                (df_tx['akun'].isin(filter_akun))
            ]
            
            if search_text:
                df_filtered = df_filtered[
                    df_filtered['keterangan'].str.contains(search_text, case=False, na=False) |
                    df_filtered['kategori'].str.contains(search_text, case=False, na=False)
                ]
                
            st.dataframe(df_filtered.drop(columns=['id']), use_container_width=True, height=350)
            st.caption(f"Menampilkan {len(df_filtered)} dari total {len(df_tx)} transaksi.")
        else:
            st.info("Belum ada riwayat transaksi di dalam database.")

    # TAB 3: EDIT & HAPUS
    with tab3:
        if not df_tx.empty:
            st.write("Pilih ID transaksi dari tabel di bawah untuk mengubah atau menghapusnya:")
            st.dataframe(df_tx, use_container_width=True, height=200)
            
            col_ed1, col_ed2 = st.columns([1, 2])
            with col_ed1:
                id_target = st.selectbox("Pilih ID Transaksi", options=df_tx['id'].tolist())
            
            if id_target:
                data_terpilih = df_tx[df_tx['id'] == id_target].iloc[0]
                
                with st.expander(f"⚙️ Edit Transaksi ID: {id_target}", expanded=True):
                    with st.form("form_edit"):
                        col_e1, col_e2 = st.columns(2)
                        with col_e1:
                            new_tgl = st.date_input("Tanggal", datetime.datetime.strptime(data_terpilih['tanggal'], "%Y-%m-%d").date())
                            new_tipe = st.selectbox("Tipe", ["Pemasukan", "Pengeluaran"], index=0 if data_terpilih['tipe']=="Pemasukan" else 1)
                            new_akun = st.text_input("Akun", value=data_terpilih['akun'])
                        with col_e2:
                            new_kat = st.text_input("Kategori", value=data_terpilih['kategori'])
                            new_nom = st.number_input("Nominal (Rp)", value=float(data_terpilih['nominal']), step=10000.0)
                            new_ket = st.text_input("Keterangan", value=data_terpilih['keterangan'])
                            
                        col_btn1, col_btn2 = st.columns(2)
                        with col_btn1:
                            if st.form_submit_button("🔄 Perbarui Data", use_container_width=True):
                                update_transaksi(id_target, new_tgl.strftime("%Y-%m-%d"), new_tipe, new_kat, new_akun, new_nom, new_ket)
                                st.success("Data berhasil diperbarui!")
                                st.rerun()
                        with col_btn2:
                            if st.form_submit_button("🗑️ Hapus Data Ini", use_container_width=True):
                                hapus_transaksi(id_target)
                                st.warning("Data berhasil dihapus!")
                                st.rerun()
        else:
            st.info("Database masih kosong.")

# ==========================================
# 6. MODUL 2: ANALITIS & DASHBOARD
# ==========================================
elif menu == "📊 Analitis & Dashboard":
    st.title("📊 Eksekutif Dashboard & Analisis Visual")
    
    if df_tx.empty:
        st.warning("⚠️ Data tidak ditemukan. Silakan tambahkan transaksi terlebih dahulu.")
    else:
        # Metrik KPI Utama
        tot_masuk = df_tx[df_tx['tipe'] == 'Pemasukan']['nominal'].sum()
        tot_keluar = df_tx[df_tx['tipe'] == 'Pengeluaran']['nominal'].sum()
        net_cashflow = tot_masuk - tot_keluar
        rasio_tabungan = ((tot_masuk - tot_keluar) / tot_masuk * 100) if tot_masuk > 0 else 0
        
        c1, c2, c3, c4 = st.columns(4)
        c1.metric("Total Pemasukan", f"Rp {tot_masuk:,.0f}", delta="Arus Masuk")
        c2.metric("Total Pengeluaran", f"Rp {tot_keluar:,.0f}", delta="-Arus Keluar", delta_color="inverse")
        c3.metric("Net Cashflow (Saldo)", f"Rp {net_cashflow:,.0f}", delta=f"{rasio_tabungan:.1f}% dari Income")
        c4.metric("Total Transaksi", f"{len(df_tx)} Rekor")
        
        st.markdown("---")
        
        # Visualisasi Plotly: Tren Waktu
        st.subheader("📈 Tren Arus Kas Harian")
        df_trend = df_tx.groupby(['tanggal', 'tipe'])['nominal'].sum().reset_index()
        fig_line = px.line(df_trend, x='tanggal', y='nominal', color='tipe', 
                           color_discrete_map={"Pemasukan": "#10B981", "Pengeluaran": "#EF4444"},
                           markers=True, labels={'nominal': 'Nominal (Rp)', 'tanggal': 'Tanggal'})
        fig_line.update_layout(hovermode="x unified", margin=dict(l=0, r=0, t=30, b=0))
        st.plotly_chart(fig_line, use_container_width=True)
        
        col_g1, col_g2 = st.columns(2)
        
        # Visualisasi Plotly: Komposisi Pengeluaran
        with col_g1:
            st.subheader("🥧 Komposisi Pengeluaran")
            df_out = df_tx[df_tx['tipe'] == 'Pengeluaran']
            if not df_out.empty:
                fig_pie = px.pie(df_out, names='kategori', values='nominal', hole=0.4,
                                 color_discrete_sequence=px.colors.qualitative.Pastel)
                fig_pie.update_traces(textposition='inside', textinfo='percent+label')
                fig_pie.update_layout(margin=dict(l=0, r=0, t=10, b=0), showlegend=False)
                st.plotly_chart(fig_pie, use_container_width=True)
            else:
                st.info("Belum ada pengeluaran.")
                
        # Visualisasi Plotly: Saldo Per Akun
        with col_g2:
            st.subheader("💳 Distribusi Arus Kas per Akun")
            df_acc = df_tx.groupby(['akun', 'tipe'])['nominal'].sum().reset_index()
            fig_bar = px.bar(df_acc, x='nominal', y='akun', color='tipe', orientation='h',
                             color_discrete_map={"Pemasukan": "#3B82F6", "Pengeluaran": "#F97316"},
                             barmode='group')
            fig_bar.update_layout(margin=dict(l=0, r=0, t=10, b=0), xaxis_title="Nominal (Rp)", yaxis_title="")
            st.plotly_chart(fig_bar, use_container_width=True)

# ==========================================
# 7. MODUL 3: PENGELOLAAN ANGGARAN (BUDGETING)
# ==========================================
elif menu == "🎯 Pengelolaan Anggaran":
    st.title("🎯 Manajemen Anggaran & Kontrol Pengeluaran")
    st.write("Tentukan batas maksimal pengeluaran bulanan Anda untuk mencegah pemborosan (Over-budgeting).")
    
    col_b1, col_b2 = st.columns([1, 2])
    
    with col_b1:
        st.subheader("Atur Batas Anggaran")
        with st.form("form_anggaran"):
            kat_budget = st.selectbox("Pilih Kategori Pengeluaran", [
                "Makanan & Minuman", "Hunian & Tagihan", "Transportasi", 
                "Kesehatan", "Pendidikan", "Hiburan & Liburan", "Belanja Mandiri", "Lainnya"
            ])
            batas_nominal = st.number_input("Batas Maksimal (Rp)", min_value=100000.0, step=100000.0, format="%.2f")
            if st.form_submit_button("🎯 Simpan Target Anggaran", use_container_width=True):
                set_anggaran(kat_budget, batas_nominal)
                st.success(f"Anggaran untuk {kat_budget} berhasil disetel!")
                st.rerun()
                
    with col_b2:
        st.subheader("Analisis Realisasi Anggaran")
        if not df_budget.empty:
            df_out = df_tx[df_tx['tipe'] == 'Pengeluaran']
            aktual_spend = df_out.groupby('kategori')['nominal'].sum().reset_index()
            
            # Gabungkan data budget dan aktual
            merged_budget = pd.merge(df_budget, aktual_spend, on='kategori', how='left').fillna(0)
            merged_budget.rename(columns={'nominal': 'pengeluaran_aktual'}, inplace=True)
            merged_budget['persentase'] = (merged_budget['pengeluaran_aktual'] / merged_budget['batas_anggaran']) * 100
            
            for idx, row in merged_budget.iterrows():
                kat = row['kategori']
                aktual = row['pengeluaran_aktual']
                batas = row['batas_anggaran']
                persen = row['persentase']
                
                # Tentukan warna status
                if persen > 100:
                    status_badge = "🚨 OVER BUDGET"
                    bar_color = "red"
                elif persen > 80:
                    status_badge = "⚠️ WASPADA"
                    bar_color = "orange"
                else:
                    status_badge = "✅ AMAN"
                    bar_color = "green"
                    
                st.write(f"**{kat}** — {status_badge} ({persen:.1f}%)")
                st.progress(min(persen / 100, 1.0))
                st.caption(f"Terpakai: Rp {aktual:,.0f} dari batas Rp {batas:,.0f} (Sisa: Rp {max(batas - aktual, 0):,.0f})")
                st.markdown("---")
        else:
            st.info("Belum ada target anggaran yang disetel. Silakan isi form di sebelah kiri.")

# ==========================================
# 8. MODUL 4: KONSULTAN AI & AUDIT KEUANGAN
# ==========================================
elif menu == "💡 Konsultan AI & Audit":
    st.title("💡 Audit Keuangan & Konsultan Algoritmik")
    st.write("Sistem melakukan diagnosis mendalam berdasarkan prinsip akuntansi dan perencanaan keuangan standar internasional.")
    
    if df_tx.empty:
        st.warning("⚠️ Butuh data transaksi untuk menjalankan algoritma audit keuangan.")
    else:
        tot_masuk = df_tx[df_tx['tipe'] == 'Pemasukan']['nominal'].sum()
        tot_keluar = df_tx[df_tx['tipe'] == 'Pengeluaran']['nominal'].sum()
        
        # 1. Analisis Rasio Tabungan (Savings Rate)
        st.subheader("1. Evaluasi Rasio Tabungan (Savings Rate)")
        st.markdown("Rasio tabungan mengukur seberapa efisien Anda menyisihkan pendapatan untuk masa depan. Rumus kalkulasinya adalah:")
        st.latex(r"\text{Savings Rate} = \left( \frac{\text{Total Pemasukan} - \text{Total Pengeluaran}}{\text{Total Pemasukan}} \right) \times 100\%")
        
        if tot_masuk > 0:
            savings_rate = ((tot_masuk - tot_keluar) / tot_masuk) * 100
            st.write(f"**Hasil Kalkulasi Rasio Anda:** `{savings_rate:.2f}%`")
            
            if savings_rate < 0:
                st.error("🚨 **CRITICAL WARNING (DEFISIT ARUS KAS):**\nPengeluaran Anda melampaui pendapatan. Anda sedang membakar uang tabungan atau berhutang untuk membiayai gaya hidup saat ini. Segera lakukan pemotongan ekstrem pada pengeluaran non-esensial.")
            elif savings_rate < 10:
                st.warning("⚠️ **RISIKO TINGGI (RENTAN):**\nRasio tabungan di bawah 10% sangat berbahaya jika terjadi darurat medis atau kehilangan pekerjaan. Targetkan untuk menekan pengeluaran variabel minimal 15% bulan depan.")
            elif savings_rate <= 20:
                st.info("⚖️ **STABIL / STANDAR:**\nAnda berada di batas standar anjuran keuangan global (Prinsip 20% Tabungan). Pertahankan arus kas ini dan mulai pelajari diversifikasi instrumen investasi.")
            else:
                st.success("🌟 **SANGAT SEHAT (FINANCIAL FREEDOM TRACK):**\nRasio tabungan Anda luar biasa. Dengan tingkat akumulasi modal sebesar ini, Anda disarankan untuk memaksimalkan portofolio investasi pada instrumen reksa dana indeks, saham blue-chip, atau obligasi negara untuk mengalahkan inflasi.")
        else:
            st.error("⚠️ Tidak dapat menghitung rasio karena Total Pemasukan adalah Rp 0.")
            
        st.markdown("---")
        
        # 2. Analisis Burn Rate dan Runway
        st.subheader("2. Audit Burn Rate & Ketahanan Dana Darurat (Runway)")
        st.markdown("Dengan asumsi total saldo kas bersih Anda saat ini adalah seluruh sisa uang yang ada di sistem, kita dapat menghitung berapa bulan Anda bisa bertahan tanpa pemasukan baru (*Financial Runway*):")
        st.latex(r"\text{Runway (Bulan)} = \frac{\text{Saldo Bersih Saat Ini}}{\text{Rata-rata Pengeluaran Bulanan (Burn Rate)}}")
        
        saldo_bersih = tot_masuk - tot_keluar
        if tot_keluar > 0 and saldo_bersih > 0:
            # Asumsi pengeluaran yang tercatat adalah representasi 1 bulan (bisa disesuaikan)
            runway = saldo_bersih / tot_keluar
            st.write(f"**Estimasi Ketahanan Finansial Anda:** `{runway:.1f} Bulan`")
            
            if runway < 3:
                st.warning("⚠️ **Dana Darurat Kurang:** Standar perencanaan keuangan mewajibkan dana darurat minimal 3 hingga 6 bulan pengeluaran. Fokus utama Anda saat ini haruslah menumpuk uang tunai likuid sebelum berinvestasi ke tempat yang berisiko.")
            elif runway <= 6:
                st.success("✅ **Dana Darurat Ideal:** Anda memiliki ketahanan kas yang cukup untuk menghadapi krisis jangka pendek.")
            else:
                st.info("💎 **Kelebihan Likuiditas (Over-liquid):** Anda memiliki kas menganggur (*idle cash*) untuk ketahanan lebih dari 6 bulan. Pertimbangkan untuk memindahkan sebagian kas ke instrumen dengan imbal hasil lebih tinggi agar tidak tergerus inflasi.")
        elif saldo_bersih <= 0:
            st.error("⚠️ Anda tidak memiliki masa ketahanan (*Runway* = 0 Bulan) karena saldo bersih Anda defisit atau nol.")

# ==========================================
# 9. MODUL 5: EKSPOR LAPORAN EXCEL MULTI-SHEET
# ==========================================
elif menu == "📁 Ekspor Laporan Excel":
    st.title("📁 Ekspor Laporan Keuangan Enterprise")
    st.write("Sistem akan menghasilkan dokumen **Microsoft Excel (.xlsx) Multi-Sheet** yang memisahkan data transaksi mentah, ringkasan analitik, saldo per akun, dan laporan realisasi anggaran secara otomatis.")
    
    col_ex1, col_ex2 = st.columns([2, 1])
    
    with col_ex1:
        st.info("""
        **Spesifikasi File Excel yang Akan Diunduh:**
        * 📑 **Sheet 1 (Semua Transaksi):** Log data mentah lengkap dengan tanggal, tipe, kategori, akun, nominal, dan catatan.
        * 📑 **Sheet 2 (Ringkasan Kategori):** Rekapitulasi total pengeluaran dan pemasukan dikelompokkan berdasarkan kategori.
        * 📑 **Sheet 3 (Saldo Per Akun):** Matriks silang arus kas masuk dan keluar untuk setiap dompet/rekening bank Anda.
        * 📑 **Sheet 4 (Target Anggaran):** Daftar limit anggaran yang telah Anda tetapkan di sistem.
        """)
        
        excel_data = export_multi_sheet_excel(df_tx, df_budget)
        
        st.download_button(
            label="📥 Download Buku Kerja Excel Lengkap (.xlsx)",
            data=excel_data,
            file_name=f"Laporan_FinPro_Executive_{datetime.date.today()}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True
        )
        
    with col_ex2:
        st.metric("Total Record Transaksi", f"{len(df_tx)} Baris")
        st.metric("Total Kategori Anggaran", f"{len(df_budget)} Kategori")