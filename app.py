import io
from datetime import date
import pandas as pd
import streamlit as st
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
import matplotlib.pyplot as plt
import re
import textwrap

# ==========================================
# KONFIGURASI HALAMAN (MOBILE-FIRST & THEME-SAFE)
# ==========================================
st.set_page_config(
    page_title="Retur GR Tracker",
    page_icon="📦",
    layout="centered",
    initial_sidebar_state="collapsed"
)

# Menggunakan variabel tema bawaan Streamlit agar kontras aman di Dark Mode & Light Mode
st.markdown("""
<style>
    .block-container {
        padding-top: 1.2rem;
        padding-bottom: 3rem;
        padding-left: 1rem;
        padding-right: 1rem;
    }
    div[data-testid="stMetric"] {
        background-color: var(--secondary-background-color);
        border: 1px solid rgba(128, 128, 128, 0.25);
        padding: 12px 14px;
        border-radius: 10px;
    }
    .stButton > button {
        min-height: 46px;
        font-weight: 600;
        border-radius: 10px;
    }
</style>
""", unsafe_allow_html=True)

HARI_ID = {0: "Senin", 1: "Selasa", 2: "Rabu", 3: "Kamis", 4: "Jumat", 5: "Sabtu", 6: "Minggu"}
BULAN_ID = {1: "Jan", 2: "Feb", 3: "Mar", 4: "Apr", 5: "Mei", 6: "Jun", 7: "Jul", 8: "Agu", 9: "Sep", 10: "Okt", 11: "Nov", 12: "Des"}

COLS_REPORT = ["TGL", "RCS", "VENDOR", "VENDOR NAME", "BARCODE", "PROD", "QTY", "Route", "No Polisi", "Nama", "STS"]
COLS_MASTER = COLS_REPORT + ["TGL_PICKUP"]

# ==========================================
# HELPER FUNCTIONS (FAST VECTORIZED PANDAS)
# ==========================================
def format_tanggal_id(dt_obj):
    hari = HARI_ID[dt_obj.weekday()]
    bulan = BULAN_ID[dt_obj.month]
    return hari, f"{dt_obj.day} {bulan} {dt_obj.year}", f"{dt_obj.day} {bulan}"

def generate_dummy_data():
    raw_rows = [
        {"Slip No": "261201-06018-1-0011", "Ven Cd": "023349", "Ven Nm": "NIPPON INDOSARI CORPINDO TBK PT", "Prod cd": "1-011220-000", "Barcode": "8992907780012", "Prod nm": "SARI ROTI KASUR KEJU", "Spec": "", "Uom": 1, "Unit": "EA", "Tax rt": 11, "Ea qty": 4, "Rtn cprc": 12500, "Rtn camt": 50000, "Prod vat": 5500},
        {"Slip No": "261201-06018-1-0012", "Ven Cd": "023349", "Ven Nm": "NIPPON INDOSARI CORPINDO TBK PT", "Prod cd": "1-011221-000", "Barcode": "8992907110017", "Prod nm": "SARI ROTI TAWAR SPECIAL", "Spec": "", "Uom": 1, "Unit": "EA", "Tax rt": 11, "Ea qty": 3, "Rtn cprc": 11000, "Rtn camt": 33000, "Prod vat": 3630},
        {"Slip No": "261128-06018-1-0045", "Ven Cd": "038431", "Ven Nm": "MACROSENTRA NIAGABOGA PT (F2-26)", "Prod cd": "1-044110-000", "Barcode": "8993200663736", "Prod nm": "CIMORY UHT CHOCO 750ML", "Spec": "", "Uom": 12, "Unit": "Box", "Tax rt": 11, "Ea qty": 15, "Rtn cprc": 14500, "Rtn camt": 217500, "Prod vat": 23925},
        {"Slip No": "261128-06018-1-0046", "Ven Cd": "038431", "Ven Nm": "MACROSENTRA NIAGABOGA PT (F2-26)", "Prod cd": "1-044112-000", "Barcode": "8993200667666", "Prod nm": "CIMORY UHT MILK CASHEW 750ML", "Spec": "", "Uom": 12, "Unit": "Box", "Tax rt": 11, "Ea qty": 6, "Rtn cprc": 15000, "Rtn camt": 90000, "Prod vat": 9900},
        {"Slip No": "261130-06018-4-0003", "Ven Cd": "039026", "Ven Nm": "LOTTE INDONESIA, PT (F1-11/25407)", "Prod cd": "1-088120-000", "Barcode": "8990333811218", "Prod nm": "CHOCO PIE MARSHMALLOW 2X28/26GR", "Spec": "", "Uom": 8, "Unit": "Box", "Tax rt": 11, "Ea qty": 24, "Rtn cprc": 22000, "Rtn camt": 528000, "Prod vat": 58080},
        {"Slip No": "261202-06018-1-0088", "Ven Cd": "021733", "Ven Nm": "TEMPO, PT", "Prod cd": "1-055210-000", "Barcode": "8999908888105", "Prod nm": "SOS GENTLE CLEAN WET WIPES 10+10S", "Spec": "", "Uom": 24, "Unit": "Box", "Tax rt": 11, "Ea qty": 10, "Rtn cprc": 9500, "Rtn camt": 95000, "Prod vat": 10450},
    ]
    df_raw = pd.DataFrame(raw_rows)
    df_data = sync_database_to_data(df_raw, pd.DataFrame(columns=COLS_MASTER))
    return df_raw, df_data

def sync_database_to_data(df_raw, df_existing_data):
    """Sinkronisasi ultra-cepat (vectorized) untuk ribuan baris tanpa loop lambat"""
    df_raw = df_raw.copy()
    df_raw.columns = [c.strip() for c in df_raw.columns]

    col_slip = next((c for c in df_raw.columns if "slip" in c.lower()), df_raw.columns[0])
    col_vencd = next((c for c in df_raw.columns if "ven cd" in c.lower()), df_raw.columns[1])
    col_vennm = next((c for c in df_raw.columns if "ven nm" in c.lower()), df_raw.columns[2])
    col_barcode = next((c for c in df_raw.columns if "barcode" in c.lower()), df_raw.columns[4])
    col_prod = next((c for c in df_raw.columns if "prod nm" in c.lower()), df_raw.columns[5])
    col_qty = next((c for c in df_raw.columns if "qty" in c.lower()), df_raw.columns[10])

    df_clean = df_raw[df_raw[col_slip].notna()].copy()
    rcs_series = df_clean[col_slip].astype(str).str.strip()
    df_clean["RCS"] = rcs_series
    df_clean = df_clean.drop_duplicates(subset=["RCS"], keep="first")

    # Ekstrak TGL langsung dari 6 digit awal RCS (YYMMDD) secara vectorized
    tgl_str = "20" + df_clean["RCS"].str.slice(0, 6)
    df_clean["TGL"] = pd.to_datetime(tgl_str, format="%Y%m%d", errors="coerce")

    # Ekstrak Route dari segmen ke-3 RCS secara vectorized
    route_code = df_clean["RCS"].str.split("-").str[2].str.strip()
    df_clean["Route"] = route_code.map({"1": "DD", "4": "X-"}).fillna("")

    df_clean["VENDOR"] = df_clean[col_vencd].astype(str).str.replace(r"\.0$", "", regex=True).str.strip().str.zfill(6)
    df_clean["VENDOR NAME"] = df_clean[col_vennm].astype(str).str.strip()
    df_clean["BARCODE"] = df_clean[col_barcode].astype(str).str.replace(r"\.0$", "", regex=True).str.strip()
    df_clean["PROD"] = df_clean[col_prod].astype(str).str.strip()
    df_clean["QTY"] = pd.to_numeric(df_clean[col_qty], errors="coerce").fillna(0).astype(int)

    df_res = df_clean[["TGL", "RCS", "VENDOR", "VENDOR NAME", "BARCODE", "PROD", "QTY", "Route"]].copy()

    # Merge cepat dengan riwayat sheet DATA jika ada
    if df_existing_data is not None and not df_existing_data.empty and "RCS" in df_existing_data.columns:
        ex = df_existing_data.copy()
        ex["RCS"] = ex["RCS"].astype(str).str.strip()
        ex = ex.drop_duplicates(subset=["RCS"], keep="first")
        for col in ["No Polisi", "Nama", "STS", "TGL_PICKUP"]:
            if col not in ex.columns:
                ex[col] = ""
            ex[col] = ex[col].fillna("").astype(str).str.strip()
        df_res = df_res.merge(ex[["RCS", "No Polisi", "Nama", "STS", "TGL_PICKUP"]], on="RCS", how="left")
        for col in ["No Polisi", "Nama", "STS", "TGL_PICKUP"]:
            df_res[col] = df_res[col].fillna("")
    else:
        for col in ["No Polisi", "Nama", "STS", "TGL_PICKUP"]:
            df_res[col] = ""

    df_res = df_res.sort_values(by=["TGL", "RCS"], ascending=[False, False]).reset_index(drop=True)
    return df_res

# ==========================================
# RENDER GAMBAR TABEL PNG (SIAP KIRIM WA)
# ==========================================
def render_report_image(df_report, tgl_laporan):
    hari, tgl_lengkap, _ = format_tanggal_id(tgl_laporan)
    df_img = df_report[COLS_REPORT].copy()
    df_img["TGL"] = pd.to_datetime(df_img["TGL"]).dt.strftime("%d/%m/%Y")
    df_img["QTY"] = df_img["QTY"].fillna(0).astype(int).astype(str)

    n_rows = len(df_img)
    fig_height = max(2.2, 1.1 + n_rows * 0.36)
    fig, ax = plt.subplots(figsize=(16, fig_height), dpi=200)
    ax.axis("off")

    plt.title(f"Pickup Return {hari}, {tgl_lengkap}", fontsize=15, fontweight="bold", pad=14, loc="center")

    col_widths = [0.065, 0.125, 0.055, 0.175, 0.095, 0.215, 0.04, 0.045, 0.075, 0.06, 0.05]
    table = ax.table(
        cellText=df_img.values,
        colLabels=COLS_REPORT,
        colWidths=col_widths,
        loc="center",
        cellLoc="center"
    )
    table.auto_set_font_size(False)
    table.set_fontsize(8.5)
    table.scale(1, 1.45)

    for (row, col), cell in table.get_celld().items():
        cell.set_edgecolor("#444444")
        cell.set_linewidth(0.6)
        if row == 0:
            cell.set_facecolor("#D9E1F2")
            cell.get_text().set_weight("bold")
        else:
            cell.set_facecolor("#FFFFFF" if row % 2 == 1 else "#F9FAFB")
            if col in [3, 5]:
                cell.get_text().set_horizontalalignment("left")

    buf = io.BytesIO()
    plt.savefig(buf, format="png", bbox_inches="tight", pad_inches=0.25, facecolor="white")
    plt.close(fig)
    buf.seek(0)
    return buf

# ==========================================
# EXPORT EXCEL (HANYA DIJALANKAN SAAT DIMINTA)
# ==========================================
def write_laporan_sheet(ws, df_report, tgl_laporan):
    hari, tgl_lengkap, _ = format_tanggal_id(tgl_laporan)
    ws.merge_cells("D1:F2")
    ws["D1"] = f"Pickup Return {hari}, {tgl_lengkap}"
    ws["D1"].font = Font(name="Calibri", size=18, bold=True)
    ws["D1"].alignment = Alignment(horizontal="center", vertical="center")

    header_fill = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
    thin_side = Side(style="thin", color="000000")
    border_all = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    for col_idx, col_name in enumerate(COLS_REPORT, start=1):
        c = ws.cell(row=4, column=col_idx, value=col_name)
        c.font = Font(name="Calibri", size=11, bold=True)
        c.fill = header_fill
        c.border = border_all
        c.alignment = Alignment(horizontal="center")

    for r_idx, (_, row) in enumerate(df_report.iterrows(), start=5):
        for c_idx, col_name in enumerate(COLS_REPORT, start=1):
            val = pd.to_datetime(row[col_name]).to_pydatetime() if (col_name == "TGL" and pd.notna(row[col_name])) else row[col_name]
            c = ws.cell(row=r_idx, column=c_idx, value=val)
            c.font = Font(name="Calibri", size=11)
            c.border = border_all
            if col_name == "TGL":
                c.number_format = "dd/mm/yyyy"

    col_widths = {"A": 12.5, "B": 21.0, "C": 12.0, "D": 38.0, "E": 17.5, "F": 38.0, "G": 8.5, "H": 9.0, "I": 14.5, "J": 13.0, "K": 9.5}
    for letter, width in col_widths.items():
        ws.column_dimensions[letter].width = width

def build_daily_excel(df_report, tgl_laporan):
    hari, _, tgl_pendek = format_tanggal_id(tgl_laporan)
    sheet_title = f"Retur {hari}, {tgl_pendek}"[:31]
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = sheet_title
    write_laporan_sheet(ws, df_report, tgl_laporan)
    out = io.BytesIO()
    wb.save(out)
    out.seek(0)
    return out, sheet_title

def build_updated_database_excel(original_bytes, df_raw, df_data, df_today_report=None, tgl_laporan=None):
    out = io.BytesIO()
    if original_bytes is not None:
        wb = openpyxl.load_workbook(io.BytesIO(original_bytes))
        if "DATA" in wb.sheetnames:
            del wb["DATA"]
        ws_data = wb.create_sheet(title="DATA", index=0)
    else:
        wb = openpyxl.Workbook()
        ws_data = wb.active
        ws_data.title = "DATA"
        ws_raw = wb.create_sheet(title="DATABASE BARU")
        ws_raw.append(list(df_raw.columns))
        for row in df_raw.itertuples(index=False):
            ws_raw.append(list(row))

    ws_data.append(COLS_MASTER)
    df_export = df_data[COLS_MASTER].copy()
    df_export["TGL"] = pd.to_datetime(df_export["TGL"]).dt.tz_localize(None)
    for row in df_export.itertuples(index=False):
        ws_data.append(list(row))

    for cell in ws_data["A"]:
        if cell.row > 1:
            cell.number_format = "dd/mm/yyyy"

    if df_today_report is not None and not df_today_report.empty and tgl_laporan is not None:
        hari, _, tgl_pendek = format_tanggal_id(tgl_laporan)
        sheet_title = f"Retur {hari}, {tgl_pendek}"[:31]
        if sheet_title in wb.sheetnames:
            del wb[sheet_title]
        ws_rep = wb.create_sheet(title=sheet_title)
        write_laporan_sheet(ws_rep, df_today_report, tgl_laporan)

    wb.save(out)
    out.seek(0)
    return out

def clean_vendor_for_image(name):
    """Menghapus kode dalam kurung seperti (F2-26) dan merapikan spasi"""
    s = re.sub(r"\s*\([^)]*\)", "", str(name)).strip()
    return s

def render_report_image(df_report, tgl_laporan):
    hari, tgl_lengkap, _ = format_tanggal_id(tgl_laporan)
    df_img = df_report[COLS_REPORT].copy()
    df_img["TGL"] = pd.to_datetime(df_img["TGL"]).dt.strftime("%d/%m/%Y")
    df_img["QTY"] = df_img["QTY"].fillna(0).astype(int).astype(str)

    # 1. Bersihkan kode dalam kurung & bungkus teks panjang (wrap) agar turun baris rapi
    df_img["VENDOR NAME"] = df_img["VENDOR NAME"].apply(
        lambda x: textwrap.fill(clean_vendor_for_image(x), width=25)
    )
    df_img["PROD"] = df_img["PROD"].apply(
        lambda x: textwrap.fill(str(x).strip(), width=32)
    )

    # Hitung tinggi tiap baris secara dinamis berdasarkan jumlah baris teks ter-wrap
    row_line_counts = [
        max(str(r["VENDOR NAME"]).count("\n") + 1, str(r["PROD"]).count("\n") + 1)
        for _, r in df_img.iterrows()
    ]
    total_lines = sum(row_line_counts) + 1.5
    fig_height = max(2.4, 0.9 + total_lines * 0.32)

    fig, ax = plt.subplots(figsize=(17, fig_height), dpi=220)
    ax.axis("off")

    plt.title(f"Pickup Return {hari}, {tgl_lengkap}", fontsize=15, fontweight="bold", pad=14, loc="center")

    # Proporsi lebar kolom dioptimalkan agar Vendor Name & Prod lebih lega
    col_widths = [0.062, 0.122, 0.052, 0.185, 0.092, 0.230, 0.038, 0.042, 0.072, 0.060, 0.045]
    table = ax.table(
        cellText=df_img.values,
        colLabels=COLS_REPORT,
        colWidths=col_widths,
        loc="center",
        cellLoc="center"
    )
    table.auto_set_font_size(False)
    table.set_fontsize(8.5)

    # Sesuaikan tinggi sel per baris agar teks 2 baris tidak sempit
    base_unit_height = 1.0 / (total_lines + 0.5)
    for (row, col), cell in table.get_celld().items():
        cell.set_edgecolor("#444444")
        cell.set_linewidth(0.6)
        if row == 0:
            cell.set_facecolor("#D9E1F2")
            cell.get_text().set_weight("bold")
            cell.set_height(base_unit_height * 1.4)
        else:
            lines_in_row = row_line_counts[row - 1]
            cell.set_height(base_unit_height * (1.15 if lines_in_row == 1 else 1.85))
            cell.set_facecolor("#FFFFFF" if row % 2 == 1 else "#F9FAFB")
            if col in [3, 5]:
                cell.get_text().set_horizontalalignment("left")

    buf = io.BytesIO()
    plt.savefig(buf, format="png", bbox_inches="tight", pad_inches=0.25, facecolor="white")
    plt.close(fig)
    buf.seek(0)
    return buf
# ==========================================
# STATE MANAGEMENT
# ==========================================
for key, default in [("df_raw", None), ("df_data", None), ("db_bytes", None), ("prepared_master_bytes", None)]:
    if key not in st.session_state:
        st.session_state[key] = default

# ==========================================
# HEADER & UPLOAD DATA
# ==========================================
st.title("📦 Retur GR Tracker")
st.caption("Mobile Return Pickup & Auto-Report Generator")

is_loaded = st.session_state.df_data is not None
with st.expander("📂 1. Upload File Excel / Tanggal Laporan", expanded=not is_loaded):
    tgl_laporan = st.date_input("Tanggal Pickup Hari Ini", value=date.today())
    uploaded_db = st.file_uploader("Upload File Master (Data Retur BARU.xlsx)", type=["xlsx"])

    if uploaded_db is not None:
        file_bytes = uploaded_db.getvalue()
        if st.session_state.db_bytes != file_bytes:
            with st.spinner("Membaca & menyinkronkan database..."):
                st.session_state.db_bytes = file_bytes
                xls = pd.ExcelFile(io.BytesIO(file_bytes))
                sheet_raw = "DATABASE BARU" if "DATABASE BARU" in xls.sheet_names else xls.sheet_names[0]
                df_raw_loaded = pd.read_excel(io.BytesIO(file_bytes), sheet_name=sheet_raw)
                df_data_loaded = (
                    pd.read_excel(io.BytesIO(file_bytes), sheet_name="DATA")
                    if "DATA" in xls.sheet_names else pd.DataFrame(columns=COLS_MASTER)
                )
                st.session_state.df_raw = df_raw_loaded
                st.session_state.df_data = sync_database_to_data(df_raw_loaded, df_data_loaded)
                st.session_state.prepared_master_bytes = None
            st.rerun()

    if st.button("🧪 Load Dummy Data (Mode Demo)", use_container_width=True):
        df_r, df_d = generate_dummy_data()
        st.session_state.db_bytes = None
        st.session_state.df_raw = df_r
        st.session_state.df_data = df_d
        st.session_state.prepared_master_bytes = None
        st.rerun()

if st.session_state.df_data is None:
    st.info("👆 Buka panel di atas untuk upload **Data Retur BARU.xlsx** atau klik **Load Dummy Data**.")
    st.stop()

df_data = st.session_state.df_data
tgl_laporan_str = tgl_laporan.strftime("%Y-%m-%d")

# Metrik Compact 2 Kolom (Kontras Aman Dark/Light Mode)
belum_count = (df_data["STS"].astype(str).str.lower() != "sudah").sum()
hari_ini_count = (
    (df_data["STS"].astype(str).str.lower() == "sudah") &
    (df_data["TGL_PICKUP"].astype(str).str.strip() == tgl_laporan_str)
).sum()

c1, c2 = st.columns(2)
c1.metric("Sisa Belum Diambil", f"{belum_count:,}")
c2.metric(f"Diambil ({tgl_laporan.strftime('%d/%m')})", f"{hari_ini_count:,}")

# ==========================================
# NAVIGASI TAB MOBILE
# ==========================================
tab_input, tab_laporan = st.tabs([
    "🔍 Input Surat Vendor",
    f"📤 Laporan WA ({hari_ini_count})"
])

# ------------------------------------------
# TAB 1: INPUT SURAT JALAN (RINGAN & CEPAT)
# ------------------------------------------
with tab_input:
    df_pending = df_data[df_data["STS"].astype(str).str.lower() != "sudah"]

    if df_pending.empty:
        st.success("🎉 Semua slip retur sudah berstatus **Sudah**!")
    else:
        vendor_options = (
            df_pending[["VENDOR", "VENDOR NAME"]]
            .drop_duplicates()
            .sort_values("VENDOR")
        )
        vendor_labels = [f"{r['VENDOR']} — {r['VENDOR NAME']}" for _, r in vendor_options.iterrows()]

        selected_vendor = st.selectbox(
            "1. Pilih / Ketik Kode atau Nama Vendor:",
            options=["-- Pilih Vendor --"] + vendor_labels
        )

        # Cegah render 6.000+ widget sebelum vendor dipilih agar HP tidak nge-lag
        if selected_vendor == "-- Pilih Vendor --":
            st.info("👆 Pilih **Vendor** sesuai surat jalan terlebih dahulu untuk menampilkan daftar itemnya.")
        else:
            ven_cd = selected_vendor.split(" — ")[0].strip()
            df_filtered = df_pending[df_pending["VENDOR"] == ven_cd].copy()

            avail_dates = sorted(df_filtered["TGL"].dropna().dt.strftime("%Y-%m-%d").unique(), reverse=True)
            selected_tgl = st.selectbox(
                "2. Tanggal Potongan Retur (sesuai surat):",
                options=["-- Semua Tanggal --"] + list(avail_dates)
            )

            if selected_tgl != "-- Semua Tanggal --":
                df_filtered = df_filtered[df_filtered["TGL"].dt.strftime("%Y-%m-%d") == selected_tgl].copy()

            st.caption(f"Ditemukan **{len(df_filtered)}** item untuk vendor ini:")

            if not df_filtered.empty:
                select_all = st.checkbox("Pilih Semua Item di Atas", value=True)
                selected_rcs_list = []

                for _, row in df_filtered.iterrows():
                    tgl_fmt = row["TGL"].strftime("%d/%m/%Y") if pd.notna(row["TGL"]) else "-"
                    label_item = f"**{row['PROD']}** ({int(row['QTY'])} qty) • `{row['RCS']}` ({tgl_fmt})"
                    if st.checkbox(label_item, value=select_all, key=f"chk_{row['RCS']}"):
                        selected_rcs_list.append(row["RCS"])

                st.markdown("---")
                with st.form("form_mobile_pickup"):
                    input_nopol = st.text_input("No Polisi Kendaraan", placeholder="Contoh: B 9177 TYK")
                    input_sopir = st.text_input("Nama Sopir", placeholder="Contoh: Dony")
                    submitted = st.form_submit_button("✅ Konfirmasi Pengambilan", use_container_width=True, type="primary")

                    if submitted:
                        if not selected_rcs_list:
                            st.warning("Pilih minimal 1 item retur.")
                        elif not input_nopol.strip() or not input_sopir.strip():
                            st.warning("Isi **No Polisi** dan **Nama Sopir** dulu.")
                        else:
                            mask = st.session_state.df_data["RCS"].isin(selected_rcs_list)
                            st.session_state.df_data.loc[mask, "STS"] = "Sudah"
                            st.session_state.df_data.loc[mask, "No Polisi"] = input_nopol.strip().upper()
                            st.session_state.df_data.loc[mask, "Nama"] = input_sopir.strip().title()
                            st.session_state.df_data.loc[mask, "TGL_PICKUP"] = tgl_laporan_str
                            st.session_state.prepared_master_bytes = None  # Reset cache file download

                            st.success(f"✅ {len(selected_rcs_list)} item masuk ke tab Laporan WA!")
                            st.rerun()

# ------------------------------------------
# TAB 2: GAMBAR WA + CAPTION + SYNC FILE
# ------------------------------------------
with tab_laporan:
    df_today_report = st.session_state.df_data[
        (st.session_state.df_data["STS"].astype(str).str.lower() == "sudah") &
        (st.session_state.df_data["TGL_PICKUP"].astype(str).str.strip() == tgl_laporan_str)
    ].copy()

    hari_str, _, tgl_pendek_str = format_tanggal_id(tgl_laporan)
    caption_wa = f"report retur hari {hari_str.lower()}, {tgl_pendek_str.lower()}"

    st.markdown("**1. Caption WhatsApp (Tap ikon copy):**")
    st.code(caption_wa, language="text")

    if df_today_report.empty:
        st.info(f"Belum ada pengambilan tercatat untuk tanggal **{tgl_laporan_str}**.")
    else:
        st.markdown("**2. Gambar Laporan Siap Kirim WA:**")
        st.caption("Tekan & tahan gambar di bawah untuk **Salin / Simpan**, lalu paste ke WhatsApp.")

        img_buf = render_report_image(df_today_report, tgl_laporan)
        st.image(img_buf, use_container_width=True)

        st.download_button(
            label="🖼️ Download Gambar Laporan (.PNG)",
            data=img_buf.getvalue(),
            file_name=f"Laporan_Retur_{hari_str}_{tgl_pendek_str.replace(' ', '_')}.png",
            mime="image/png",
            use_container_width=True,
            type="primary"
        )

        with st.expander("↩️ Koreksi / Batalkan Item Salah Input"):
            rcs_to_undo = st.multiselect("Pilih RCS yang ingin dibatalkan:", options=df_today_report["RCS"].tolist())
            if rcs_to_undo and st.button("Batalkan Status Terpilih", use_container_width=True):
                mask_undo = st.session_state.df_data["RCS"].isin(rcs_to_undo)
                st.session_state.df_data.loc[mask_undo, ["STS", "No Polisi", "Nama", "TGL_PICKUP"]] = ""
                st.session_state.prepared_master_bytes = None
                st.rerun()

    st.markdown("---")
    st.markdown("**3. Simpan File Excel (On-Demand agar Ringan):**")

    if not df_today_report.empty:
        excel_lap_io, sheet_name_created = build_daily_excel(df_today_report, tgl_laporan)
        st.download_button(
            label=f"📊 Download Excel Laporan Harian ({sheet_name_created})",
            data=excel_lap_io,
            file_name=f"Laporan_{sheet_name_created.replace(' ', '_')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True
        )

    # Generate file master 6.000+ baris hanya saat diminta agar tidak membebani tiap interaksi
    if st.session_state.prepared_master_bytes is None:
        if st.button("⚙️ Siapkan File Master Updated (.xlsx)", use_container_width=True):
            with st.spinner("Menyusun file Excel master (6.000+ baris)..."):
                st.session_state.prepared_master_bytes = build_updated_database_excel(
                    st.session_state.db_bytes,
                    st.session_state.df_raw,
                    st.session_state.df_data,
                    df_today_report=df_today_report,
                    tgl_laporan=tgl_laporan
                ).getvalue()
            st.rerun()
    else:
        st.download_button(
            label="💾 Download Master Data Updated (.xlsx)",
            data=st.session_state.prepared_master_bytes,
            file_name="Data_Retur_BARU_Updated.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
            type="primary"
        )
