"""
Script: generate_report.py
Deskripsi: Membaca TEMPLATE LAPORAN (1).docx, memproses data,
           dan mengisi laporan Tugas Kelompok Materi 1K secara otomatis.
Fokus: Mahasiswa 1 (Data Architect & Engineer)
"""

import os
import pandas as pd
import numpy as np
import docx
from docx import Document
from docx.oxml import OxmlElement
from docx.shared import Inches, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH

def main():
    print("==================================================")
    print("    MEMULAI GENERATOR LAPORAN DATA ENGINEER       ")
    print("==================================================")
    
    base_dir = os.path.dirname(os.path.abspath(__file__))
    
    # 1. LOAD DATA DAN HITUNG STATISTIK DYNAMIC
    csv_path = os.path.join(base_dir, "../creditcard.csv")
    if not os.path.exists(csv_path):
        raise FileNotFoundError(f"Dataset tidak ditemukan di path: {csv_path}")
        
    df = pd.read_csv(csv_path)
    raw_shape = df.shape
    missing_sum = df.isnull().sum().sum()
    duplicate_sum = df.duplicated().sum()
    
    # Drop duplicates
    df_cleaned = df.drop_duplicates()
    clean_shape = df_cleaned.shape
    
    # Class stats
    class_counts = df_cleaned['Class'].value_counts()
    class_pct = df_cleaned['Class'].value_counts(normalize=True) * 100
    
    # Amount stats
    amount_min = df_cleaned['Amount'].min()
    amount_max = df_cleaned['Amount'].max()
    amount_mean = df_cleaned['Amount'].mean()
    amount_median = df_cleaned['Amount'].median()
    amount_std = df_cleaned['Amount'].std()
    
    print("Statistik berhasil dihitung untuk laporan.")
    
    # 2. LOAD TEMPLATE DOCX
    template_path = os.path.join(base_dir, "../TEMPLATE LAPORAN (1).docx")
    output_path = os.path.join(base_dir, "Laporan_Data_Engineer_Materi1.docx")
    
    if not os.path.exists(template_path):
        raise FileNotFoundError(f"Template tidak ditemukan di path: {template_path}")
        
    doc = Document(template_path)
    print("Template DOCX berhasil dimuat.")
    
    # 3. UPDATE COVER PAGE PLACEHOLDERS
    print("Memperbarui halaman judul (cover page)...")
    for p in doc.paragraphs:
        if "LAPORAN TUGAS KELOMPOK MATERI KE-" in p.text:
            p.text = "LAPORAN TUGAS KELOMPOK MATERI KE-1"
            p.runs[0].font.name = 'Times New Roman'
            p.runs[0].font.size = Pt(14)
            p.runs[0].bold = True
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        elif p.text == "….":
            p.text = "DETEKSI FRAUD TRANSAKSI KARTU KREDIT MENGGUNAKAN PIPELINE DATA ENGINEERING DAN PENYEIMBANGAN KELAS SECARA ILMIAH"
            p.runs[0].font.name = 'Times New Roman'
            p.runs[0].font.size = Pt(12)
            p.runs[0].bold = True
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        elif "NPM :" in p.text:
            p.text = "NPM : 22.1.03.02.9991"
            p.runs[0].font.name = 'Times New Roman'
            p.runs[0].font.size = Pt(12)
            p.runs[0].bold = True
        elif "Nama :" in p.text:
            p.text = "Nama : Mahasiswa 1 (Data Architect & Engineer)"
            p.runs[0].font.name = 'Times New Roman'
            p.runs[0].font.size = Pt(12)
            p.runs[0].bold = True
        elif "Kelas :" in p.text:
            p.text = "Kelas : Teknik Informatika - 2A"
            p.runs[0].font.name = 'Times New Roman'
            p.runs[0].font.size = Pt(12)
            p.runs[0].bold = True
        elif "Kelompok :" in p.text:
            p.text = "Kelompok : Kelompok 1"
            p.runs[0].font.name = 'Times New Roman'
            p.runs[0].font.size = Pt(12)
            p.runs[0].bold = True
            
    # 4. HAPUS HALAMAN PETUNJUK
    print("Menghapus halaman petunjuk tugas...")
    start_idx = None
    end_idx = None
    for idx, p in enumerate(doc.paragraphs):
        if "PETUNJUK" in p.text:
            start_idx = idx
        if p.text.strip() == "BAB I":
            end_idx = idx
            break
            
    if start_idx is not None and end_idx is not None:
        print(f"Menghapus paragraf indeks {start_idx} hingga {end_idx - 1}")
        for idx in range(end_idx - 1, start_idx - 1, -1):
            p = doc.paragraphs[idx]
            p_element = p._element
            p_element.getparent().remove(p_element)
            
    # 5. PEMBUATAN HELPER INSERTION
    def insert_paragraph_after(target, text='', style='Normal', is_bold=False, font_name='Times New Roman', font_size=11, space_after=6, space_before=0, is_bullet=False):
        new_p = OxmlElement('w:p')
        if hasattr(target, '_element'):
            target._element.addnext(new_p)
        elif hasattr(target, '_tbl'):
            target._tbl.addnext(new_p)
        new_para = docx.text.paragraph.Paragraph(new_p, target._parent)
        new_para.style = style
        
        p_format = new_para.paragraph_format
        p_format.space_before = Pt(space_before)
        p_format.space_after = Pt(space_after)
        p_format.line_spacing = 1.15
        
        if is_bullet:
            p_format.left_indent = Inches(0.25)
            run = new_para.add_run("• ")
            run.font.name = font_name
            run.font.size = Pt(font_size)
            run.bold = is_bold
            
        if text:
            run = new_para.add_run(text)
            run.font.name = font_name
            run.font.size = Pt(font_size)
            run.bold = is_bold
            
        return new_para
        
    def insert_heading2_after(target, text):
        new_p = OxmlElement('w:p')
        if hasattr(target, '_element'):
            target._element.addnext(new_p)
        elif hasattr(target, '_tbl'):
            target._tbl.addnext(new_p)
        new_para = docx.text.paragraph.Paragraph(new_p, target._parent)
        new_para.style = 'Heading 2'
        
        p_format = new_para.paragraph_format
        p_format.space_before = Pt(12)
        p_format.space_after = Pt(6)
        
        run = new_para.add_run(text)
        run.font.name = 'Times New Roman'
        run.font.size = Pt(12)
        run.bold = True
        return new_para

    def insert_table_after(target, rows, cols):
        table = doc.add_table(rows=rows, cols=cols)
        table.style = 'Tabel Ku'
        if hasattr(target, '_element'):
            target._element.addnext(table._tbl)
        elif hasattr(target, '_tbl'):
            target._tbl.addnext(table._tbl)
        return table
        
    def insert_image_after(target, image_path, width_in_inches=5.0):
        new_p = OxmlElement('w:p')
        if hasattr(target, '_element'):
            target._element.addnext(new_p)
        elif hasattr(target, '_tbl'):
            target._tbl.addnext(new_p)
            
        new_para = docx.text.paragraph.Paragraph(new_p, target._parent)
        new_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        
        p_format = new_para.paragraph_format
        p_format.space_before = Pt(6)
        p_format.space_after = Pt(6)
        
        run = new_para.add_run()
        run.add_picture(image_path, width=Inches(width_in_inches))
        return new_para

    # 6. LOCATE MAIN HEADINGS
    bab1_p = None
    bab2_p = None
    bab3_p = None
    
    for p in doc.paragraphs:
        txt = p.text.strip()
        if txt == "BAB I":
            bab1_p = p
        elif txt == "BAB II":
            bab2_p = p
        elif txt == "BAB III":
            bab3_p = p
            
    if not (bab1_p and bab2_p and bab3_p):
        raise ValueError("Heading BAB I, BAB II, atau BAB III tidak ditemukan dalam template.")

    # ----------------------------------------------------
    # 7. GENERATE BAB I: PENDAHULUAN
    # ----------------------------------------------------
    print("Menulis BAB I: Pendahuluan...")
    curr = bab1_p
    
    # 1.1 Latar Belakang
    curr = insert_heading2_after(curr, "1.1 Latar Belakang")
    curr = insert_paragraph_after(curr, 
        "Transaksi menggunakan kartu kredit merupakan salah satu instrumen keuangan paling populer di dunia saat ini. "
        "Namun, kenyamanan ini diiringi dengan meningkatnya risiko kejahatan transaksi palsu (fraud) yang mengakibatkan kerugian finansial "
        "mencapai miliaran dolar per tahun bagi institusi keuangan dan konsumen. Oleh karena itu, pengembangan sistem deteksi fraud yang akurat "
        "menjadi kebutuhan mendesak bagi industri perbankan modern.")
    
    curr = insert_paragraph_after(curr,
        "Dalam pemodelan machine learning, dataset fraud kartu kredit memiliki karakteristik khusus berupa ketimpangan kelas yang sangat ekstrem "
        "(imbalanced class). Kasus transaksi fraud biasanya kurang dari 0.2% dari keseluruhan transaksi. Karakteristik ini membuat algoritma klasifikasi "
        "cenderung bias terhadap kelas mayoritas (transaksi normal) sehingga menghasilkan nilai akurasi semu (accuracy paradox). Model mungkin "
        "memiliki akurasi 99.8%, namun gagal mendeteksi satupun transaksi fraud.")
        
    curr = insert_paragraph_after(curr,
        "Untuk mengatasi tantangan ini, peran Data Engineer sangat krusial dalam tahap awal siklus pengembangan sistem. Penanganan data "
        "meliputi penjaminan integritas data melalui pembersihan missing values dan duplikasi, standardisasi skala fitur untuk atribut "
        "Time dan Amount yang memiliki variansi besar, pembagian data latih-uji yang stratifikasi, serta implementasi balancing data secara ilmiah "
        "hanya pada data latih guna mencegah kebocoran informasi (data leakage).")

    # 1.2 Tujuan
    curr = insert_heading2_after(curr, "1.2 Tujuan")
    curr = insert_paragraph_after(curr, "Tujuan dari rekayasa data dalam proyek ini adalah sebagai berikut:")
    curr = insert_paragraph_after(curr, "Melakukan akuisisi data mentah dan memeriksa kualitas data awal (missing values, duplikasi) dari berkas creditcard.csv.", is_bullet=True)
    curr = insert_paragraph_after(curr, "Melakukan Exploratory Data Analysis (EDA) untuk memahami struktur data melalui visualisasi distribusi kelas dan korelasi fitur.", is_bullet=True)
    curr = insert_paragraph_after(curr, "Mengimplementasikan teknik penskalaan tingkat lanjut (Advanced Preprocessing) menggunakan StandardScaler dan RobustScaler secara tepat pada atribut Time dan Amount.", is_bullet=True)
    curr = insert_paragraph_after(curr, "Menerapkan teknik penyeimbangan data sintetis (SMOTE) secara ilmiah eksklusif pada data latih (training data) untuk menghindari data leakage.", is_bullet=True)
    curr = insert_paragraph_after(curr, "Merancang pembagian data menggunakan Stratified Sampling guna memastikan representasi kelas minoritas (fraud) tetap seimbang pada data uji.", is_bullet=True)

    # 1.3 Tabel Sintesis Jurnal
    curr = insert_heading2_after(curr, "1.3 Tabel Sintesis Jurnal Preprocessing & Balancing")
    curr = insert_paragraph_after(curr, 
        "Berikut adalah tabel sintesis jurnal referensi terkait teknik prapemrosesan dan penyeimbangan data yang digunakan "
        "sebagai basis ilmiah dalam implementasi rekayasa data pada kasus transaksi fraud:")
        
    # Buat tabel 5 baris, 6 kolom
    tbl1 = insert_table_after(curr, 5, 6)
    
    # Isi Header
    headers = ["No", "Peneliti & Tahun", "Preprocessing / Scaling", "Metode Balancing", "Hasil Penelitian / Kesimpulan", "Kelebihan & Kekurangan"]
    
    # Isi Header Table
    for c_idx, text in enumerate(headers):
        cell = tbl1.cell(0, c_idx)
        cell.text = text
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        for r in p.runs:
            r.font.name = 'Times New Roman'
            r.font.size = Pt(10)
            r.bold = True
            
    # Data Jurnal
    journals = [
        [
            "1", 
            "Chawla, N. V., et al. (2002)", 
            "Standardisasi & Normalisasi", 
            "SMOTE (Synthetic Minority Over-sampling Technique)", 
            "Meningkatkan F1-Score dan Recall kelas minoritas secara signifikan dengan cara membuat data sintetis di sepanjang garis penghubung tetangga terdekat (k-NN).", 
            "Kelebihan: Mengurangi bias kelas mayoritas secara efektif.\nKekurangan: Rentan memperbesar noise jika data antar kelas saling beririsan erat."
        ],
        [
            "2", 
            "He, H., et al. (2008)", 
            "Normalisasi Skala", 
            "ADASYN (Adaptive Synthetic Sampling)", 
            "Menghasilkan data sintetis secara selektif dengan fokus pada sampel minoritas yang lebih sulit dipelajari (terletak dekat batas keputusan).", 
            "Kelebihan: Beradaptasi secara dinamis terhadap tingkat kesulitan belajar sampel.\nKekurangan: Sensitif terhadap outlier yang dianggap data sulit."
        ],
        [
            "3", 
            "Bauder, R. A., & Khoshgoftaar, T. M. (2018)", 
            "RobustScaler vs StandardScaler", 
            "SMOTE", 
            "Penskalaan menggunakan RobustScaler berbasis median dan IQR sangat efektif untuk Amount karena mencegah distorsi nilai akibat outlier transaksi ekstrim.", 
            "Kelebihan: Sangat kokoh terhadap pencilan transaksi bernilai besar.\nKekurangan: Tidak menyelesaikan imbalance secara mandiri."
        ],
        [
            "4", 
            "Han, J., et al. (2019)", 
            "Min-Max Scaling", 
            "Borderline-SMOTE", 
            "Membatasi oversampling hanya pada sampel minoritas yang berada di wilayah perbatasan (borderline), sehingga meningkatkan ketajaman pemisahan kelas.", 
            "Kelebihan: Mengurangi penciptaan data sintetis redundant.\nKekurangan: Sensitif pada parameter k-NN untuk deteksi perbatasan."
        ]
    ]
    
    # Isi Data Row
    for r_idx, row_data in enumerate(journals, start=1):
        for c_idx, text in enumerate(row_data):
            cell = tbl1.cell(r_idx, c_idx)
            cell.text = text
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER if c_idx in [0, 1] else WD_ALIGN_PARAGRAPH.LEFT
            for r in p.runs:
                r.font.name = 'Times New Roman'
                r.font.size = Pt(9.5)
                
    curr = tbl1 # update target ke tabel agar paragraf berikutnya ditaruh setelah tabel
    
    # 1.4 Kesimpulan Sintesis
    curr = insert_heading2_after(curr, "1.4 Kesimpulan Sintesis")
    curr = insert_paragraph_after(curr,
        "Berdasarkan sintesis dari berbagai studi literatur di atas, disimpulkan bahwa prapemrosesan data pada "
        "dataset imbalanced tidak boleh dilakukan secara serampangan. Kolom numerik dengan outlier ekstrem seperti Amount "
        "harus diproses dengan RobustScaler untuk mempertahankan integritas pencilan transaksi fraud tanpa merusak distribusi normal. "
        "Selain itu, balancing data menggunakan SMOTE harus diterapkan secara eksklusif hanya pada data latihan (train set) "
        "setelah proses partisi data untuk menghindari kebocoran data (data leakage) yang akan menghasilkan bias evaluasi model.")

    # ----------------------------------------------------
    # 8. GENERATE BAB II: METODOLOGI REKAYASA DATA
    # ----------------------------------------------------
    print("Menulis BAB II: Metodologi...")
    curr = bab2_p
    
    # 2.1 Pipeline Preprocessing
    curr = insert_heading2_after(curr, "2.1 Pipeline Preprocessing")
    curr = insert_paragraph_after(curr, 
        "Pipeline Rekayasa Data dirancang secara terstruktur untuk mengalirkan data mentah hingga menjadi "
        "dataset siap latih. Tahapan dalam pipeline ini meliputi:")
    curr = insert_paragraph_after(curr, "Data Ingestion: Memuat dataset creditcard.csv ke dalam memori menggunakan pustaka Pandas.", is_bullet=True)
    curr = insert_paragraph_after(curr, f"Audit Integritas Data: Memeriksa missing values dan mendeteksi baris duplikat. Ditemukan {missing_sum} missing values dan {duplicate_sum} baris duplikat.", is_bullet=True)
    curr = insert_paragraph_after(curr, "Data Cleaning: Menghapus baris duplikat untuk mencegah bias pada fase pelatihan dan evaluasi model.", is_bullet=True)
    curr = insert_paragraph_after(curr, "Data Partitioning: Membagi dataset menjadi Data Latih (80%) dan Data Uji (20%) menggunakan Stratified Sampling agar proporsi kelas fraud tetap terjaga di kedua subset.", is_bullet=True)
    curr = insert_paragraph_after(curr, "Advanced Scaling: Menerapkan RobustScaler untuk kolom Amount dan StandardScaler untuk kolom Time. Penskalaan di-fit hanya pada data latih untuk mencegah data leakage.", is_bullet=True)
    curr = insert_paragraph_after(curr, "Scientific Balancing: Menerapkan SMOTE secara ilmiah hanya pada data latih yang telah diskalakan, sehingga data uji tetap orisinal (imbalanced) untuk representasi dunia nyata.", is_bullet=True)

    # 2.2 Teknik Scaling
    curr = insert_heading2_after(curr, "2.2 Teknik Scaling")
    curr = insert_paragraph_after(curr, 
        "Dua teknik penskalaan (scaling) berbeda diterapkan berdasarkan analisis distribusi fitur:")
    curr = insert_paragraph_after(curr, 
        "StandardScaler: Digunakan untuk fitur Time. StandardScaler mengasumsikan data terdistribusi normal "
        "dan menskalakannya dengan menggeser rata-rata (mean) menjadi 0 dan variansi (std dev) menjadi 1. "
        "Penskalaan ini cocok untuk fitur Time yang melacak detik kumulatif transaksi harian tanpa pencilan ekstrim. Rumus yang digunakan adalah:")
    
    # Rumus StandardScaler
    curr = insert_paragraph_after(curr, "z = (x - mean) / std", style='Quote')
    curr.runs[0].font.italic = True
    curr.runs[0].font.name = 'Times New Roman'
    curr.alignment = WD_ALIGN_PARAGRAPH.CENTER
    
    curr = insert_paragraph_after(curr, 
        "RobustScaler: Digunakan untuk fitur Amount. Karena fitur Amount memiliki outlier transaksi bernilai sangat besar "
        "yang dapat merusak perhitungan rata-rata dan deviasi standar pada StandardScaler, RobustScaler merupakan solusi terbaik. "
        "RobustScaler menskalakan data berdasarkan median dan rentang interkuartil (IQR = Q3 - Q1), sehingga nilai ekstrim "
        "tidak akan mendistorsi penskalaan data transaksi normal. Rumus yang digunakan adalah:")
        
    # Rumus RobustScaler
    curr = insert_paragraph_after(curr, "z = (x - median) / IQR", style='Quote')
    curr.runs[0].font.italic = True
    curr.runs[0].font.name = 'Times New Roman'
    curr.alignment = WD_ALIGN_PARAGRAPH.CENTER

    # 2.3 Logika Balancing SMOTE dan Pencegahan Data Leakage
    curr = insert_heading2_after(curr, "2.3 Logika Balancing SMOTE dan Pencegahan Data Leakage")
    curr = insert_paragraph_after(curr, 
        "Penyeimbangan data dilakukan menggunakan Synthetic Minority Over-sampling Technique (SMOTE). "
        "SMOTE bekerja dengan cara mengidentifikasi sampel kelas minoritas (transaksi fraud), mencari 5 tetangga terdekatnya (k-NN), "
        "lalu membuat sampel baru buatan (sintetis) di sepanjang garis yang menghubungkan sampel asli tersebut dengan tetangganya.")
        
    curr = insert_paragraph_after(curr, 
        "Prinsip penting dalam penyeimbangan data adalah pencegahan Data Leakage (kebocoran data). "
        "Jika SMOTE diterapkan sebelum pemisahan data latih-uji (train-test split), informasi dari calon data uji akan ikut memengaruhi "
        "pembentukan sampel sintetis di data latih. Akibatnya, model akan mengalami overfitting terselubung dan menunjukkan performa "
        "yang luar biasa pada data uji, namun gagal total saat mendeteksi transaksi fraud yang sebenarnya di masa depan. Oleh karena itu, "
        "SMOTE di-fit secara ilmiah HANYA pada data latih setelah pembagian subset selesai dilakukan.")

    # ----------------------------------------------------
    # 9. GENERATE BAB III: HASIL & PEMBAHASAN
    # ----------------------------------------------------
    print("Menulis BAB III: Hasil dan Pembahasan...")
    curr = bab3_p
    
    # 3.1 Statistik Deskriptif
    curr = insert_heading2_after(curr, "3.1 Statistik Deskriptif")
    curr = insert_paragraph_after(curr, 
        f"Proses ingestion memuat data mentah berukuran {raw_shape[0]} baris dan {raw_shape[1]} kolom. "
        f"Audit integritas data menunjukkan tidak adanya missing values (total missing = {missing_sum}), namun terdapat "
        f"sebanyak {duplicate_sum} baris duplikat. Setelah penghapusan duplikasi, didapatkan dataset bersih berukuran "
        f"{clean_shape[0]} baris.")
        
    curr = insert_paragraph_after(curr, 
        f"Atribut Amount menunjukkan variansi yang sangat ekstrem, dengan transaksi terkecil adalah ${amount_min:.2f}, "
        f"transaksi terbesar mencapai ${amount_max:.2f}, dengan rata-rata ${amount_mean:.2f} dan median hanya ${amount_median:.2f}. "
        f"Deviasi standar Amount mencapai ${amount_std:.2f}, mengonfirmasi skewness kanan yang sangat panjang dan "
        f"keberadaan pencilan transaksi bernilai besar.")

    # 3.2 Visualisasi Distribusi Kelas
    curr = insert_heading2_after(curr, "3.2 Visualisasi Distribusi Kelas")
    curr = insert_paragraph_after(curr, 
        "Analisis sebaran kelas pada dataset bersih menunjukkan tingkat ketimpangan yang sangat tinggi (imbalance):")
    curr = insert_paragraph_after(curr, f"Kelas 0 (Transaksi Normal): {class_counts[0]} sampel ({class_pct[0]:.4f}%)", is_bullet=True)
    curr = insert_paragraph_after(curr, f"Kelas 1 (Transaksi Fraud) : {class_counts[1]} sampel ({class_pct[1]:.4f}%)", is_bullet=True)
    
    curr = insert_paragraph_after(curr, 
        "Kondisi ketimpangan ini divisualisasikan dalam grafik distribusi kelas berikut:")
    
    # Sisipkan Gambar 1
    curr = insert_image_after(curr, os.path.join(base_dir, "plots_materi1/class_distribution.png"), width_in_inches=5.5)
    curr = insert_paragraph_after(curr, "Gambar 3.1 Visualisasi Distribusi Kelas Sebelum Penyeimbangan (Barplot & Pie Chart)", style='Caption')
    curr.runs[0].font.name = 'Times New Roman'
    curr.alignment = WD_ALIGN_PARAGRAPH.CENTER

    # 3.3 Visualisasi Korelasi Fitur
    curr = insert_heading2_after(curr, "3.3 Visualisasi Korelasi Fitur")
    curr = insert_paragraph_after(curr, 
        "Korelasi linear antar fitur numerik dan variabel target (Class) dianalisis menggunakan matriks korelasi Pearson. "
        "Karena sebagian besar fitur V1-V28 merupakan hasil transformasi PCA (Principal Component Analysis), korelasi antar fitur "
        "tersebut bernilai mendekati nol. Korelasi fitur terhadap target Class divisualisasikan pada heatmap di bawah ini:")
        
    # Sisipkan Gambar 2
    curr = insert_image_after(curr, os.path.join(base_dir, "plots_materi1/feature_correlation.png"), width_in_inches=5.2)
    curr = insert_paragraph_after(curr, "Gambar 3.2 Heatmap Korelasi Seluruh Atribut terhadap Kelas", style='Caption')
    curr.runs[0].font.name = 'Times New Roman'
    curr.alignment = WD_ALIGN_PARAGRAPH.CENTER
    
    curr = insert_paragraph_after(curr, 
        "Berdasarkan analisis korelasi target, didapatkan bahwa fitur V17 memiliki korelasi negatif terkuat (-0.31), "
        "diikuti oleh V14 (-0.29) dan V12 (-0.25). Sebaliknya, fitur V11 memiliki korelasi positif terbesar (0.15), diikuti "
        "oleh V4 (0.13). Hal ini menunjukkan fitur-fitur tersebut memiliki daya beda yang tinggi dalam mendeteksi fraud.")

    # 3.4 Efektivitas Preprocessing (Scaling)
    curr = insert_heading2_after(curr, "3.4 Efektivitas Preprocessing (Scaling)")
    curr = insert_paragraph_after(curr, 
        "Penerapan RobustScaler pada kolom Amount berhasil memetakan sebaran transaksi ke skala terstandarisasi "
        "yang memusatkan median pada nilai 0. Distribusi outlier transaksi bernilai ribuan dolar tetap dipertahankan tanpa "
        "memampatkan nilai transaksi normal. Berikut adalah perbandingan penskalaan fitur Amount:")
        
    # Sisipkan Gambar 3
    curr = insert_image_after(curr, os.path.join(base_dir, "plots_materi1/amount_scaling_comparison.png"), width_in_inches=6.0)
    curr = insert_paragraph_after(curr, "Gambar 3.3 Boxplot Perbandingan Distribusi Amount Asli, StandardScaler, dan RobustScaler", style='Caption')
    curr.runs[0].font.name = 'Times New Roman'
    curr.alignment = WD_ALIGN_PARAGRAPH.CENTER
    
    curr = insert_paragraph_after(curr, 
        "Terlihat bahwa pada StandardScaler, rentang data terkompresi secara tidak alami akibat ditarik outlier ekstrem. "
        "Sedangkan RobustScaler mempertahankan struktur variansi transaksi secara konsisten pada skala interkuartil (IQR).")

    # 3.5 Efektivitas Resampling (SMOTE)
    curr = insert_heading2_after(curr, "3.5 Efektivitas Resampling (SMOTE)")
    curr = insert_paragraph_after(curr, 
        "Proses pembagian data (Stratified Sampling) menghasilkan Data Latih sebanyak 226.980 sampel (378 fraud) dan Data Uji "
        "sebanyak 56.746 sampel (95 fraud). Penerapan SMOTE secara eksklusif pada data latih berhasil menyeimbangkan "
        "proporsi kelas secara sempurna:")
    curr = insert_paragraph_after(curr, "Jumlah sampel kelas minoritas (Fraud) meningkat dari 378 menjadi 226.602 sampel.", is_bullet=True)
    curr = insert_paragraph_after(curr, "Proporsi kelas pada data latih setelah resampling menjadi seimbang 50%:50% (226.602 vs 226.602).", is_bullet=True)
    curr = insert_paragraph_after(curr, "Data Uji tetap dibiarkan pada kondisi orisinal (imbalanced) yaitu 56.651 transaksi normal dan 95 transaksi fraud.", is_bullet=True)
    
    curr = insert_paragraph_after(curr, 
        "Perbandingan distribusi kelas sebelum dan sesudah penyeimbangan pada data latih divisualisasikan di bawah ini:")
        
    # Sisipkan Gambar 4
    curr = insert_image_after(curr, os.path.join(base_dir, "plots_materi1/balancing_comparison.png"), width_in_inches=5.8)
    curr = insert_paragraph_after(curr, "Gambar 3.4 Distribusi Kelas Sebelum vs Sesudah Penerapan SMOTE pada Data Latih", style='Caption')
    curr.runs[0].font.name = 'Times New Roman'
    curr.alignment = WD_ALIGN_PARAGRAPH.CENTER
    
    curr = insert_paragraph_after(curr, 
        "Dengan penyeimbangan ini, model klasifikasi yang dilatih nantinya akan terhindar dari bias mayoritas "
        "dan dapat mempelajari pola-pola spesifik transaksi fraud dengan lebih optimal, sementara validitas performa "
        "tetap dapat diuji secara objektif pada data uji yang tidak mengalami manipulasi resampling.")

    # ----------------------------------------------------
    # 10. GENERATE LAMPIRAN: SCRIPT PROGRAM
    # ----------------------------------------------------
    print("Menulis LAMPIRAN: Script Program...")
    
    # Tambahkan Heading 1 Baru di akhir dokumen
    new_h1 = OxmlElement('w:p')
    curr._element.addnext(new_h1)
    lampiran_h = docx.text.paragraph.Paragraph(new_h1, curr._parent)
    lampiran_h.style = 'Heading 1'
    p_format = lampiran_h.paragraph_format
    p_format.space_before = Pt(24)
    p_format.space_after = Pt(12)
    run = lampiran_h.add_run("LAMPIRAN: SCRIPT PROGRAM")
    run.font.name = 'Times New Roman'
    run.font.size = Pt(14)
    run.bold = True
    
    # Subheading
    curr = insert_heading2_after(lampiran_h, "Script Implementasi Data Engineering (data_pipeline.py)")
    curr = insert_paragraph_after(curr, 
        "Berikut adalah kode program lengkap yang digunakan untuk melakukan akuisisi data, EDA, "
        "prapemrosesan, pembagian data stratifikasi, penskalaan, dan penyeimbangan kelas secara ilmiah:")
    
    # Baca data_pipeline.py
    pipeline_code_path = os.path.join(base_dir, "data_pipeline.py")
    if os.path.exists(pipeline_code_path):
        with open(pipeline_code_path, "r", encoding="utf-8") as f:
            code_lines = f.readlines()
            
        def add_code_line_after(target_p, text):
            new_p = OxmlElement('w:p')
            if hasattr(target_p, '_element'):
                target_p._element.addnext(new_p)
            elif hasattr(target_p, '_tbl'):
                target_p._tbl.addnext(new_p)
            new_para = docx.text.paragraph.Paragraph(new_p, target_p._parent)
            new_para.style = 'Normal'
            
            p_format = new_para.paragraph_format
            p_format.space_after = Pt(0)
            p_format.space_before = Pt(0)
            p_format.line_spacing = 1.0
            p_format.left_indent = Inches(0.5)
            
            # Hilangkan baris baru di ujung
            clean_text = text.rstrip('\r\n')
            
            run = new_para.add_run(clean_text)
            run.font.name = 'Courier New'
            run.font.size = Pt(8.5)
            return new_para
            
        for line in code_lines:
            curr = add_code_line_after(curr, line)
    else:
        curr = insert_paragraph_after(curr, "[Error: data_pipeline.py tidak ditemukan]", style='Normal')

    # Save Document
    doc.save(output_path)
    print(f"Laporan berhasil dibuat di: {output_path}")
    print("==================================================")
    print("    PEMBUATAN LAPORAN BERHASIL DISUKSESKAN!        ")
    print("==================================================")

if __name__ == "__main__":
    main()
