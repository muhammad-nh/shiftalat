import streamlit as st
import pandas as pd
import numpy as np
import plotly.express as px
from datetime import datetime, timedelta
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from fpdf import FPDF
import io

# 1. Konfigurasi Halaman Web
st.set_page_config(
    page_title="Broadcast IT Asset Mapping",
    page_icon="📺",
    layout="wide",
    initial_sidebar_state="expanded"
)

# Kustomisasi Tema Dashboard via CSS
st.markdown("""
    <style>
    <style>
    .main { background-color: #f8f9fa; }
    .stTabs [data-baseweb="tab"] { font-size: 16px; font-weight: bold; }
    div[data-testid="stMetricValue"] { font-size: 28px; color: #1F497D; }
    </style>
    """, unsafe_allow_html=True) # <--- Diubah menjadi unsafe_allow_html=True

st.title("📺 Broadcast IT Equipment Mapping Web App")
st.caption("MNC Media Broadcast IT Logistics & Scheduling Automation System")

# 2. Sidebar untuk Kontrol & Upload File Excel
st.sidebar.header("📁 Data Ingestion")
uploaded_files = st.sidebar.file_uploader(
    "Unggah File Jadwal (.xlsx / .csv)", 
    accept_multiple_files=True, 
    type=['xlsx', 'csv'],
    help="Anda bisa memilih beberapa file sekaligus (CG, EVS, vMix, Resolume)"
)

# Parser Pintar untuk Pola Matriks Bertumpuk (3 Baris per Alat)
def parse_schedule(file):
    try:
        if file.name.endswith('.xlsx'):
            df = pd.read_excel(file, header=None)
        else:
            df = pd.read_csv(file, header=None)
            
        header_idx = None
        for idx, row in df.iterrows():
            if 'EQUIPMENT' in row.values or 'NO' in row.values:
                header_idx = idx
                break
                
        if header_idx is None: 
            return None
            
        data_rows = df.iloc[header_idx + 4:]
        parsed_data = []
        
        target_year = datetime.now().year
        target_month = datetime.now().month
        
        for i in range(0, len(data_rows) - 2, 3):
            row1 = data_rows.iloc[i].values   
            row2 = data_rows.iloc[i+1].values 
            row3 = data_rows.iloc[i+2].values 
            
            eq_name = str(row1[1]).strip() if pd.notna(row1[1]) else (str(row2[1]).strip() if pd.notna(row2[1]) else "")
            unit_bisnis = str(row1[2]).strip() if pd.notna(row1[2]) else (str(row2[2]).strip() if pd.notna(row2[2]) else "MNC")
            
            if eq_name == "nan" or eq_name == "": 
                continue
                
            for col_idx in range(3, len(row1)):
                if col_idx - 2 > 31: break
                day = col_idx - 2
                
                event = row1[col_idx]
                loc = row2[col_idx]
                stat = row3[col_idx]
                
                if pd.notna(event) or pd.notna(loc) or pd.notna(stat):
                    try:
                        start_date = datetime(target_year, target_month, int(day))
                    except ValueError:
                        continue
                        
                    parsed_data.append({
                        "Tanggal": start_date.strftime("%Y-%m-%d"),
                        "Alat": eq_name,
                        "Unit Bisnis": unit_bisnis,
                        "Program/Event": str(event) if pd.notna(event) else "-",
                        "Lokasi/Studio": str(loc) if pd.notna(loc) else "Studio",
                        "Status": str(stat).strip().upper() if pd.notna(stat) else "READY",
                        "Start": start_date,
                        "Finish": start_date + timedelta(days=1)
                    })
        return pd.DataFrame(parsed_data)
    except Exception as e:
        st.sidebar.error(f"Gagal memproses {file.name}: {e}")
        return None

# Fungsi Generator Master Excel
def generate_excel_report(df):
    output = io.BytesIO()
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Database Master"
    ws.views.sheetView[0].showGridLines = True
    
    navy_fill = PatternFill(start_color="1F497D", end_color="1F497D", fill_type="solid")
    zebra_fill = PatternFill(start_color="F2F2F2", end_color="F2F2F2", fill_type="solid")
    white_font = Font(name="Segoe UI", size=11, bold=True, color="FFFFFF")
    body_font = Font(name="Segoe UI", size=11, color="333333")
    
    border_side = Side(style='thin', color='D9D9D9')
    thin_border = Border(left=border_side, right=border_side, top=border_side, bottom=border_side)
    
    cols_to_export = ["Tanggal", "Alat", "Unit Bisnis", "Program/Event", "Lokasi/Studio", "Status"]
    
    for col_idx, header in enumerate(cols_to_export, 1):
        cell = ws.cell(row=1, column=col_idx, value=header)
        cell.font = white_font
        cell.fill = navy_fill
        cell.alignment = Alignment(horizontal="center", vertical="center")
        
    for row_idx, row_data in enumerate(df[cols_to_export].values, 2):
        for col_idx, val in enumerate(row_data, 1):
            cell = ws.cell(row=row_idx, column=col_idx, value=str(val))
            cell.font = body_font
            cell.border = thin_border
            if row_idx % 2 == 0:
                cell.fill = zebra_fill
                
    for col in ws.columns:
        max_len = max(len(str(cell.value or '')) for cell in col)
        col_letter = get_column_letter(col[0].column)
        ws.column_dimensions[col_letter].width = max(max_len + 3, 12)
        
    wb.save(output)
    return output.getvalue()

# --- FUNGSI BARU: GENERATOR PDF REPORT ---
class PDFReport(FPDF):
    def header(self):
        self.set_font('Helvetica', 'B', 14)
        self.set_text_color(31, 73, 125) # Navy Blue
        self.cell(0, 10, 'MNC MEDIA - BROADCAST IT EQUIPMENT REPORT', ln=True, align='C')
        self.set_font('Helvetica', 'I', 9)
        self.set_text_color(100, 100, 100)
        self.cell(0, 5, f"Generated on: {datetime.now().strftime('%d %B %Y %H:%M')}", ln=True, align='C')
        self.ln(10)
        
    def footer(self):
        self.set_y(-15)
        self.set_font('Helvetica', 'I', 8)
        self.set_text_color(128, 128, 128)
        self.cell(0, 10, f'Halaman {self.page_no()}/{{nb}}', align='C')

def generate_pdf_report(df, selected_date):
    pdf = PDFReport(orientation='L', unit='mm', format='A4') # Landscape agar muat kolom banyak
    pdf.alias_nb_pages()
    pdf.add_page()
    
    # Judul Sub-Header Harian
    pdf.set_font('Helvetica', 'B', 11)
    pdf.set_text_color(51, 51, 51)
    pdf.cell(0, 8, f"LAPORAN JADWAL OPERASIONAL ALAT - TANGGAL: {selected_date}", ln=True)
    pdf.ln(4)
    
    # Header Tabel
    pdf.set_font('Helvetica', 'B', 10)
    pdf.set_fill_color(31, 73, 125) # Background Navy
    pdf.set_text_color(255, 255, 255) # Teks Putih
    
    # Set Lebar Kolom (Total Landscape A4 = 277mm space)
    w_alat = 65
    w_unit = 25
    w_prog = 85
    w_lok = 70
    w_stat = 32
    
    pdf.cell(w_alat, 8, ' Nama Alat', border=1, fill=True)
    pdf.cell(w_unit, 8, ' Unit', border=1, fill=True, align='C')
    pdf.cell(w_prog, 8, ' Program / Event', border=1, fill=True)
    pdf.cell(w_lok, 8, ' Lokasi / Studio', border=1, fill=True)
    pdf.cell(w_stat, 8, ' Status Kerja', border=1, fill=True, align='C')
    pdf.ln()
    
    # Baris Data
    pdf.set_font('Helvetica', '', 9)
    pdf.set_text_color(51, 51, 51)
    
    zebra = False
    for _, row in df.iterrows():
        # Set warna sel selang-seling (zebra effect)
        if zebra:
            pdf.set_fill_color(242, 242, 242)
        else:
            pdf.set_fill_color(255, 255, 255)
            
        # Gunakan cell dengan batasan string agar teks panjang tidak merusak layout table
        pdf.cell(w_alat, 7, f" {str(row['Alat'])[:32]}", border=1, fill=True)
        pdf.cell(w_unit, 7, f" {str(row['Unit Bisnis'])}", border=1, fill=True, align='C')
        pdf.cell(w_prog, 7, f" {str(row['Program/Event'])[:42]}", border=1, fill=True)
        pdf.cell(w_lok, 7, f" {str(row['Lokasi/Studio'])[:35]}", border=1, fill=True)
        pdf.cell(w_stat, 7, f" {str(row['Status'])}", border=1, fill=True, align='C')
        pdf.ln()
        zebra = not zebra
        
    return pdf.output()

# 3. Main Logic Tampilan Web
if uploaded_files:
    all_dfs = [parse_schedule(f) for f in uploaded_files]
    valid_dfs = [d for d in all_dfs if d is not None and not d.empty]
    
    if valid_dfs:
        master_df = pd.concat(valid_dfs, ignore_index=True)
        
        tab1, tab2 = st.tabs(["📊 Dashboard Real-time", "⏳ Gantt Chart Timeline"])
        
        with tab1:
            st.subheader("Filter Penjajakan Operasional")
            c1, c2 = st.columns(2)
            with c1:
                available_dates = sorted(master_df["Tanggal"].unique())
                filter_date = st.selectbox("Pilih Tanggal:", available_dates)
            with c2:
                units = ["Semua"] + list(master_df["Unit Bisnis"].unique())
                filter_unit = st.selectbox("Filter Stasiun TV / Unit:", units)
                
            display_df = master_df[master_df["Tanggal"] == filter_date]
            if filter_unit != "Semua":
                display_df = display_df[display_df["Unit Bisnis"] == filter_unit]
                
            kpi1, kpi2, kpi3 = st.columns(3)
            kpi1.metric("Alat Aktif Hari Ini", len(display_df["Alat"].unique()))
            kpi2.metric("Total Produksi/Event", len(display_df[display_df["Program/Event"] != "-"]))
            kpi3.metric("Hot Studio/Lokasi", display_df["Lokasi/Studio"].mode()[0] if not display_df.empty else "-")
            
            st.markdown("### Tabel Alokasi Detil")
            st.dataframe(display_df[["Alat", "Unit Bisnis", "Program/Event", "Lokasi/Studio", "Status"]], use_container_width=True)
            
        with tab2:
            st.subheader("Visualisasi Alokasi & Mobilisasi Bulanan")
            fig = px.timeline(
                master_df, x_start="Start", x_end="Finish", y="Alat", color="Status",
                hover_data=["Program/Event", "Lokasi/Studio", "Unit Bisnis"],
                color_discrete_map={"LIVE": "#2ecc71", "SU": "#3498db", "GR": "#f1c40f", "OTW": "#e67e22", "LOAD": "#9b59b6", "OFF": "#95a5a6"}
            )
            fig.update_yaxes(autorange="reversed")
            st.plotly_chart(fig, use_container_width=True)
            
        # --- ENGINE DETEKSI KONFLIK ---
        st.sidebar.markdown("---")
        st.sidebar.subheader("⚠️ Engine Deteksi Konflik")
        conflicts = master_df.groupby(["Alat", "Tanggal"]).filter(lambda x: len(x["Program/Event"].unique()) > 1)
        if not conflicts.empty:
            st.sidebar.error(f"Terdeteksi Konflik Jadwal!")
            with st.sidebar.expander("Lihat Detail Bentrokan"):
                st.write(conflicts[["Tanggal", "Alat", "Program/Event", "Lokasi/Studio"]])
        else:
            st.sidebar.success("Jadwal Bersih. Bebas dari Double Booking!")
            
        # --- SIDEBAR DOWNLOAD BUTTONS (EXCEL & PDF) ---
        st.sidebar.markdown("---")
        st.sidebar.subheader("📤 Export Options")
        
        # 1. Download Excel Button
        current_month_str = datetime.now().strftime("%B_%Y").upper()
        excel_binary = generate_excel_report(master_df)
        st.sidebar.download_button(
            label="📥 Unduh Clean Master Excel",
            data=excel_binary,
            file_name=f"MASTER_MAPPING_IT_{current_month_str}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True
        )
        
        # 2. Download PDF Button (Menyesuaikan data harian yang difilter di halaman utama)
        pdf_binary = generate_pdf_report(display_df, filter_date)
        st.sidebar.download_button(
            label=f"📄 Unduh PDF Report ({filter_date})",
            data=bytes(pdf_binary),
            file_name=f"DAILY_REPORT_IT_{filter_date}.pdf",
            mime="application/pdf",
            use_container_width=True,
            help="Mengekspor daftar alat aktif pada tanggal yang Anda pilih ke format PDF siap cetak."
        )
else:
    st.info("👋 **Selamat Datang di Portal Web Mapping Alat IT.** Silakan unggah file Excel/CSV jadwal divisi Anda pada panel kiri.")
