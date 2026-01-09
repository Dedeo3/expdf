import streamlit as st
import pdfplumber
import pandas as pd
import re
import io

st.set_page_config(page_title="Custom PDF Extractor", layout="wide")

st.title("📑 AI PDF Extractor Dinamis")
st.write("Ekstrak data apapun dari PDF ke Excel berdasarkan kolom yang Anda tentukan.")

# --- SIDEBAR: KONFIGURASI ---
st.sidebar.header("Konfigurasi Ekstraksi")

# 1. Input Nama File Output
filename = st.sidebar.text_input("Nama file hasil (Excel)", "rekap_mutasi")

# 2. Input Kolom Dinamis
kolom_input = st.sidebar.text_area(
    "Masukkan nama kolom (pisahkan dengan koma)", 
    "Nama, Nominal, Tanggal"
)
list_kolom = [k.strip().lower() for k in kolom_input.split(",")]

# 3. Opsi Rentang Halaman
st.sidebar.subheader("Rentang Halaman")
mode_halaman = st.sidebar.radio("Pilih Mode:", ["Semua Halaman", "Halaman Tertentu"])
range_halaman = ""
if mode_halaman == "Halaman Tertentu":
    range_halaman = st.sidebar.text_input("Contoh: 1, 3-5", "1")

# --- PROSES UPLOAD ---
uploaded_files = st.file_uploader("Upload PDF Mutasi", type="pdf", accept_multiple_files=True)

def get_pages_to_parse(total_pages, input_range):
    """Fungsi untuk menentukan halaman mana saja yang akan dibaca"""
    pages = []
    if mode_halaman == "Semua Halaman":
        return range(total_pages)
    
    parts = input_range.split(',')
    for part in parts:
        if '-' in part:
            start, end = map(int, part.split('-'))
            pages.extend(range(start-1, end))
        else:
            pages.append(int(part)-1)
    return [p for p in pages if 0 <= p < total_pages]

if uploaded_files:
    all_data = []

    for file in uploaded_files:
        with pdfplumber.open(file) as pdf:
            total_p = len(pdf.pages)
            target_pages = get_pages_to_parse(total_p, range_halaman)
            
            # Gabungkan teks dari halaman terpilih & jadikan lowercase
            full_text = ""
            for p_idx in target_pages:
                full_text += pdf.pages[p_idx].extract_text().lower() + "\n"
            
            # Cari data berdasarkan kolom yang diminta
            row_data = {"Source File": file.name}
            for kolom in list_kolom:
                # Regex dinamis: mencari kata kunci dan mengambil teks setelahnya hingga akhir baris atau simbol tertentu
                # Contoh: jika kolom "nama", akan mencari kata "nama" di pdf
                pattern = rf"{kolom}\s*[:=-]?\s*(.*)"
                match = re.search(pattern, full_text)
                
                if match:
                    row_data[kolom] = match.group(1).strip()
                else:
                    row_data[kolom] = "TIDAK DITEMUKAN" # Validasi jika kolom tidak ada
            
            all_data.append(row_data)

    if all_data:
        df = pd.DataFrame(all_data)
        st.success(f"Berhasil memproses {len(uploaded_files)} file.")
        
        # Highlight kolom yang tidak ditemukan
        st.dataframe(df.style.applymap(lambda x: 'color: red' if x == "TIDAK DITEMUKAN" else ''))

        # Download Button
        output = io.BytesIO()
        with pd.ExcelWriter(output, engine='xlsxwriter') as writer:
            df.to_excel(writer, index=False)
        
        st.download_button(
            label="📥 Download Hasil Excel",
            data=output.getvalue(),
            file_name=f"{filename}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )