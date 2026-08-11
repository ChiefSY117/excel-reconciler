import streamlit as st
import pandas as pd
import io

st.title("Excel Data Reconciler 📊")
st.write("Aplikasi untuk menyinkronkan File B agar sama persis dengan File A.")

# 1. Komponen Upload File
file_a = st.file_uploader("Unggah File A (Data Master / Acuan)", type=["xlsx"])
file_b = st.file_uploader("Unggah File B (Data yang ingin disinkronkan)", type=["xlsx"])

if file_a and file_b:
    df_a = pd.read_excel(file_a)
    df_b = pd.read_excel(file_b)
    
    # Menggunakan kolom pertama sebagai ID penentu
    id_column = df_a.columns[0] 
    st.info(f"Menggunakan kolom **{id_column}** sebagai acuan pencarian perbedaan.")

    # 2. Logika Pencarian Perbedaan
    data_ditambahkan = df_a[~df_a[id_column].isin(df_b[id_column])]
    data_dihapus = df_b[~df_b[id_column].isin(df_a[id_column])]

    # --- FITUR BARU: MENCARI ISI DATA YANG BERUBAH ---
    # Jadikan ID sebagai indeks utama untuk membandingkan baris yang sama
    df_a_idx = df_a.set_index(id_column)
    df_b_idx = df_b.set_index(id_column)
    
    # Cari ID yang ada di kedua file (irisan)
    id_irisan = df_a_idx.index.intersection(df_b_idx.index)
    
    # Bandingkan isinya. Pandas akan mencari kolom mana yang beda.
    data_berubah = df_a_idx.loc[id_irisan].compare(
        df_b_idx.loc[id_irisan], 
        result_names=('Di File A (Benar)', 'Di File B (Salah)')
    )


    # 3. Menampilkan Laporan
    st.subheader("Laporan Perbedaan Data")
    col1, col2 = st.columns(2)
    with col1:
        st.error(f"Data Berlebih di File B ({len(data_dihapus)} baris) - Akan dihapus:")
        st.dataframe(data_dihapus)
        
    with col2:
        st.success(f"Data Kurang di File B ({len(data_ditambahkan)} baris) - Akan ditambahkan:")
        st.dataframe(data_ditambahkan)

    # --- FITUR BARU: MENAMPILKAN LAPORAN PERUBAHAN ---
    st.warning(f"Data Berubah ({len(data_berubah)} baris) - Nilai di File B akan ditimpa dengan File A:")
    if not data_berubah.empty:
        st.dataframe(data_berubah)
    else:
        st.info("Tidak ada data yang nilainya berbeda pada ID yang sama.")


    # 4. Tombol Unduh Hasil (File B yang sudah jadi seperti File A)
    st.subheader("Eksekusi Sinkronisasi")
    
    # --- FITUR: PEMILIH WARNA (Masih Ada) ---
    st.write("Sesuaikan tampilan file hasil akhir:")
    warna_header = st.color_picker("Pilih Warna Background Header Excel", "#9BC2E6") 
    
    st.write("Klik tombol di bawah untuk mengunduh hasil akhirnya.")
    
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine='xlsxwriter') as writer:
        df_a.to_excel(writer, index=False, sheet_name='Synced_Data')
        
        workbook = writer.book
        worksheet = writer.sheets['Synced_Data']
        
        # --- MULAI BAGIAN FIT-TO-SIZE OTOMATIS ---
        
        # 1. Mengulangi setiap kolom dalam DataFrame (df_a)
        #    'idx' adalah indeks kolom (0, 1, 2...), 'col' adalah nama header kolom
        for idx, col in enumerate(df_a.columns):
            # a. Hitung lebar teks terpanjang di data kolom (diubah ke string dulu)
            #    Kami menggunakan 'astype(str)' agar semua tipe data (angka, tgl) bisa dihitung
            if df_a[col].isnull().all():
                # Jika seluruh kolom kosong, kita berikan lebar default minimum
                max_len_data = 0
            else:
                max_len_data = df_a[col].astype(str).str.len().max()
            
            # b. Hitung lebar teks di header kolom
            max_len_header = len(str(col))
            
            # c. Ambil nilai maksimum dari keduanya (header vs data)
            #    Kami menambahkan buffer kecil (misal +2) agar teks tidak mepet ke garis pembatas
            final_width = max(max_len_data, max_len_header) + 2
            
            # d. Batasi lebar kolom agar tidak terlalu ekstrem
            #    (misalnya, jika ada data berisi 200 karakter)
            final_width = min(final_width, 50) 
            
            # e. Atur lebar kolom menggunakan set_column()
            #    Format: worksheet.set_column(first_col, last_col, width)
            worksheet.set_column(idx, idx, final_width)
            
        # --- SELESAI BAGIAN FIT-TO-SIZE OTOMATIS ---
        
        # Format menggunakan variabel 'warna_header' dari UI (Masih Ada)
        header_format = workbook.add_format({
            'bold': True,
            'bg_color': warna_header, 
            'border': 1,           
            'align': 'center',     
            'valign': 'vcenter'    
        })
        
        # 2. Menerapkan format ke header (Loop ini sekarang lebih bersih, set_column sudah dipindah)
        for col_num, value in enumerate(df_a.columns.values):
            worksheet.write(0, col_num, value, header_format)
            # worksheet.set_column(col_num, col_num, 18)  <-- HAPUS baris ini, karena lebarnya sudah diatur di loop atas
    
    st.download_button(
        label="📥 Unduh File Tersinkronisasi",
        data=output.getvalue(),
        file_name="File_Hasil_Sinkronisasi.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )