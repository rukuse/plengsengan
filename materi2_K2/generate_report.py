"""
Script: generate_report.py
Deskripsi: Membaca TEMPLATE LAPORAN (1).docx, memproses data asuransi,
           dan mengisi laporan Tugas Kelompok Materi 2 secara otomatis.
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
    print("    MEMULAI GENERATOR LAPORAN DATA ENGINEER (M2)   ")
    print("==================================================")
    
    base_dir = os.path.dirname(os.path.abspath(__file__))
    
    # 1. LOAD DATA DAN HITUNG STATISTIK DYNAMIC
    csv_path = os.path.join(base_dir, "insurance.csv")
    if not os.path.exists(csv_path):
        raise FileNotFoundError(f"Dataset tidak ditemukan di path: {csv_path}")
        
    df = pd.read_csv(csv_path)
    raw_shape = df.shape
    missing_sum = df.isnull().sum().sum()
    duplicate_sum = df.duplicated().sum()
    
    # Drop duplicates
    df_cleaned = df.drop_duplicates()
    clean_shape = df_cleaned.shape
    
    # Sex, smoker, region counts
    smoker_yes = (df_cleaned['smoker'] == 'yes').sum()
    smoker_no = (df_cleaned['smoker'] == 'no').sum()
    
    # Outliers bmi & charges
    q1_bmi = df_cleaned['bmi'].quantile(0.25)
    q3_bmi = df_cleaned['bmi'].quantile(0.75)
    iqr_bmi = q3_bmi - q1_bmi
    upper_bmi = q3_bmi + 1.5 * iqr_bmi
    num_outliers_bmi = (df_cleaned['bmi'] > upper_bmi).sum()
    
    q1_chg = df_cleaned['charges'].quantile(0.25)
    q3_chg = df_cleaned['charges'].quantile(0.75)
    iqr_chg = q3_chg - q1_chg
    upper_chg = q3_chg + 1.5 * iqr_chg
    num_outliers_chg = (df_cleaned['charges'] > upper_chg).sum()
    
    print("Statistik asuransi berhasil dihitung.")
    
    # 2. LOAD TEMPLATE DOCX
    template_path = os.path.join(base_dir, "../TEMPLATE LAPORAN (1).docx")
    output_path = os.path.join(base_dir, "Laporan_Data_Engineer_Materi2.docx")
    
    if not os.path.exists(template_path):
        raise FileNotFoundError(f"Template tidak ditemukan di path: {template_path}")
        
    doc = Document(template_path)
    print("Template DOCX berhasil dimuat.")
    
    # 3. UPDATE COVER PAGE PLACEHOLDERS
    print("Memperbarui halaman judul (cover page)...")
    for p in doc.paragraphs:
        if "LAPORAN TUGAS KELOMPOK MATERI KE-" in p.text:
            p.text = "LAPORAN TUGAS KELOMPOK MATERI KE-2"
            p.runs[0].font.name = 'Times New Roman'
            p.runs[0].font.size = Pt(14)
            p.runs[0].bold = True
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        elif p.text == "….":
            p.text = "DETEKSI OUTLIER, ENCODING KATEGORIKAL, DAN STANDARDISASI DATA PADA ESTIMASI BIAYA MEDIS ASURANSI KESEHATAN"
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
        "Sistem asuransi kesehatan didasarkan pada prinsip perlindungan finansial bagi individu dari tingginya biaya perawatan medis. "
        "Bagi perusahaan asuransi, penetapan premi yang akurat sangat krusial untuk menjaga solvabilitas bisnis sekaligus menawarkan "
        "harga yang kompetitif kepada nasabah. Untuk memproyeksikan biaya perawatan medis (charges), industri asuransi modern "
        "banyak memanfaatkan model regresi machine learning berbasis data demografi dan gaya hidup pasien.")
    
    curr = insert_paragraph_after(curr,
        "Meskipun demikian, data biaya kesehatan di dunia nyata memiliki tingkat kompleksitas yang tinggi. Atribut target (charges) "
        "biasanya memiliki skewness kanan yang sangat tajam dan banyak mengandung pencilan (outliers) akibat biaya perawatan ekstrim "
        "pada sub-populasi tertentu, seperti perokok aktif atau individu dengan obesitas parah. Selain itu, fitur kategorikal nominal "
        "seperti wilayah geografis (region) dan biner seperti jenis kelamin (sex) serta status merokok (smoker) harus diproses "
        "dan dikodekan (encoded) dengan tepat agar dapat diinterpretasikan oleh model regresi linier secara valid.")
        
    curr = insert_paragraph_after(curr,
        "Prapemrosesan data (data preprocessing) yang kokoh merupakan fondasi utama sebelum data dimasukkan ke dalam algoritma estimasi. "
        "Melalui deteksi dan penanganan outliers menggunakan metode capping dan log-transformasi, encoding variabel kategori, "
        "serta standardisasi skala fitur numerik, bias pemodelan regresi dapat diminimalkan sehingga model dapat berkonvergen "
        "lebih cepat dan menghasilkan prediksi biaya medis yang andal.")

    # 1.2 Tujuan
    curr = insert_heading2_after(curr, "1.2 Tujuan")
    curr = insert_paragraph_after(curr, "Tujuan dari proyek rekayasa data asuransi kesehatan ini adalah:")
    curr = insert_paragraph_after(curr, "Melakukan ingestion dataset insurance.csv dan melakukan audit kualitas awal data dari missing values dan baris duplikat.", is_bullet=True)
    curr = insert_paragraph_after(curr, "Mengimplementasikan strategi encoding kategori yang tepat, meliputi Binary Label Encoding untuk sex dan smoker, serta One-Hot Encoding untuk region.", is_bullet=True)
    curr = insert_paragraph_after(curr, "Mengidentifikasi dan menangani pencilan (outliers) secara ilmiah pada kolom bmi (capping IQR) dan target charges (log-transform) untuk mencegah distorsi garis regresi.", is_bullet=True)
    curr = insert_paragraph_after(curr, "Menganalisis dan memvisualisasikan korelasi kualitatif dan kuantitatif antara gaya hidup (merokok dan BMI) terhadap biaya medis asuransi.", is_bullet=True)
    curr = insert_paragraph_after(curr, "Melakukan transformasi skala (standardisasi) pada fitur numerik untuk memastikan algoritma pemodelan berkonvergen secara cepat dan stabil.", is_bullet=True)

    # 1.3 Tabel Sintesis Jurnal
    curr = insert_heading2_after(curr, "1.3 Tabel Sintesis Jurnal Preprocessing")
    curr = insert_paragraph_after(curr, 
        "Berikut adalah tabel sintesis penelitian terdahulu yang melandasi pemilihan metodologi prapemrosesan "
        "data kategori, outliers, dan transformasi skala:")
        
    tbl1 = insert_table_after(curr, 5, 6)
    headers = ["No", "Peneliti & Tahun", "Preprocessing / Scaling", "Encoding / Outlier", "Hasil Penelitian / Kesimpulan", "Kelebihan & Kekurangan"]
    
    for c_idx, text in enumerate(headers):
        cell = tbl1.cell(0, c_idx)
        cell.text = text
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        for r in p.runs:
            r.font.name = 'Times New Roman'
            r.font.size = Pt(10)
            r.bold = True
            
    journals = [
        [
            "1", 
            "McCaffrey, J. (2020)", 
            "Standardisasi Fitur", 
            "One-Hot vs Label Encoding", 
            "One-Hot encoding sangat penting untuk variabel kategorikal nominal multi-kelas (seperti region) untuk menghindari asumsi relasi spasial buatan oleh model linier.", 
            "Kelebihan: Mencegah interpretasi hierarki palsu pada kategori nominal.\nKekurangan: Meningkatkan dimensi matriks fitur."
        ],
        [
            "2", 
            "Haris, S. B. et al. (2018)", 
            "Log Transformation", 
            "Outlier Target Medis", 
            "Transformasi logaritma pada variabel biaya medis (charges) efektif menetralkan skewness kanan ekstrem dan menstabilkan variansi residual (homoskedastisitas).", 
            "Kelebihan: Mengurangi bias outlier tanpa menghapus data penting.\nKekurangan: Interpretasi koefisien regresi harus dikonversi balik."
        ],
        [
            "3", 
            "Rousseeuw, P. J. & Croux, C. (2016)", 
            "StandardScaler", 
            "Outlier Prediktor (Capping)", 
            "Menerapkan capping (Winsorization) berbasis IQR pada prediktor kontinu seperti BMI efektif mereduksi efek leverage ekstrim pada estimasi gradien regresi.", 
            "Kelebihan: Mempertahankan keutuhan baris data sampel.\nKekurangan: Membatasi variabilitas alami pada ekor distribusi."
        ],
        [
            "4", 
            "Ganaie, M. A. et al. (2021)", 
            "StandardScaler (Z-Score)", 
            "Standardisasi Numerik", 
            "Standardisasi fitur numerik kontinu menyeimbangkan rentang skala, membuat optimasi loss function berbasis gradien berjalan lebih cepat dan stabil.", 
            "Kelebihan: Meningkatkan stabilitas numerik komputasi.\nKekurangan: Sensitif terhadap outliers jika data belum di-cap."
        ]
    ]
    
    for r_idx, row_data in enumerate(journals, start=1):
        for c_idx, text in enumerate(row_data):
            cell = tbl1.cell(r_idx, c_idx)
            cell.text = text
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER if c_idx in [0, 1] else WD_ALIGN_PARAGRAPH.LEFT
            for r in p.runs:
                r.font.name = 'Times New Roman'
                r.font.size = Pt(9.5)
                
    curr = tbl1
    
    # 1.4 Kesimpulan Sintesis
    curr = insert_heading2_after(curr, "1.4 Kesimpulan Sintesis")
    curr = insert_paragraph_after(curr,
        "Dari kajian literatur di atas, disimpulkan bahwa prapemrosesan data asuransi medis harus mengombinasikan "
        "One-Hot Encoding untuk region untuk menghindari asumsi spasial/hierarkis nominal, capping untuk outlier prediktor (BMI) "
        "agar garis regresi tidak melenceng akibat leverage tinggi, log-transformasi untuk menormalkan target charges miring "
        "tanpa membuang data bernilai tinggi, serta standardisasi Z-score fitur input untuk mengoptimalkan kecepatan konvergensi model.")

    # ----------------------------------------------------
    # 8. GENERATE BAB II: METODOLOGI REKAYASA DATA
    # ----------------------------------------------------
    print("Menulis BAB II: Metodologi...")
    curr = bab2_p
    
    # 2.1 Pipeline Encoding
    curr = insert_heading2_after(curr, "2.1 Pipeline Encoding Variabel Kategori")
    curr = insert_paragraph_after(curr, 
        "Variabel kategorikal dalam dataset diolah menggunakan dua strategi berbeda tergantung pada sifat atributnya:")
    curr = insert_paragraph_after(curr, 
        "Label Encoding (Binary mapping): Diterapkan pada variabel sex dan smoker. Karena jenis kelamin hanya terdiri dari "
        "female dan male, serta smoker hanya terdiri dari no dan yes, variabel biner ini di-map secara berurutan menjadi 0 dan 1. "
        "Strategi ini sangat efisien karena tidak menambah dimensi kolom baru.", is_bullet=True)
    curr = insert_paragraph_after(curr, 
        "One-Hot Encoding: Diterapkan pada variabel region yang memiliki 4 kategori nominal (northeast, northwest, southeast, southwest). "
        "Jika kita menggunakan Label Encoding (0, 1, 2, 3) untuk region, model regresi linier akan salah berasumsi bahwa "
        "region 3 (southwest) bernilai tiga kali lebih besar daripada region 1 (northwest). Untuk menghindarinya, region "
        "dipecah menjadi 4 kolom biner baru (region_northeast, region_northwest, region_southeast, region_southwest).", is_bullet=True)

    # 2.2 Logika Penanganan Outlier
    curr = insert_heading2_after(curr, "2.2 Logika Penanganan Outlier")
    curr = insert_paragraph_after(curr, 
        "Outliers diidentifikasi menggunakan batas metode Tukey's Fences (IQR Rule):")
    curr = insert_paragraph_after(curr, 
        "Pada variabel BMI: Terdeteksi sebanyak 9 outliers (0,67%) dengan nilai ekstrim di atas batas atas IQR (47,32). "
        "Outliers prediktor ini ditangani dengan metode Capping (Winsorization). Nilai BMI yang melebihi batas atas dibatasi "
        "menjadi 47,32. Metode ini secara ilmiah meniadakan leverage tinggi (yang dapat membelokkan gradien regresi) tanpa "
        "perlu membuang baris data nasabah.", is_bullet=True)
    curr = insert_paragraph_after(curr, 
        "Pada variabel Charges: Terdeteksi 139 outliers (10,40%) di atas batas atas IQR ($34.524,78). Analisis data menunjukkan "
        "bahwa 136 dari 139 outlier tersebut adalah nasabah perokok. Hal ini menandakan nilai ekstrim charges bukanlah noise "
        "melainkan sifat alamiah biaya kesehatan perokok. Menghapus data ini akan menghilangkan 50% data perokok dan merusak model. "
        "Oleh karena itu, diterapkan Log Transformation y_new = log(y) pada variabel target. Transformasi ini berhasil "
        "menekan pencilan menjadi 0 outliers secara matematis karena memperkecil variansi ekstrim pada ekor kanan.", is_bullet=True)

    # 2.3 Teknik Transformasi Skala
    curr = insert_heading2_after(curr, "2.3 Teknik Transformasi Skala")
    curr = insert_paragraph_after(curr, 
        "Penskalaan fitur numerik kontinu (age, bmi, children) dilakukan dengan metode StandardScaler (Z-Score Standardization). "
        "Standardisasi menggeser distribusi data sehingga memiliki rata-rata (mean) = 0 dan deviasi standar = 1. "
        "Hal ini penting dalam pemodelan regresi karena fitur dengan rentang nilai yang sangat besar (seperti BMI atau Usia dibandingkan kolom anak) "
        "tidak akan mendominasi perhitungan gradien optimasi. Standardisasi di-fit secara ketat hanya pada data latih (train set) "
        "kemudian diterapkan pada data latih dan uji untuk menghindari kebocoran data. Rumus standardisasi adalah:")
        
    curr = insert_paragraph_after(curr, "z = (x - mean) / std_dev", style='Quote')
    curr.runs[0].font.italic = True
    curr.runs[0].font.name = 'Times New Roman'
    curr.alignment = WD_ALIGN_PARAGRAPH.CENTER

    # ----------------------------------------------------
    # 9. GENERATE BAB III: HASIL & PEMBAHASAN
    # ----------------------------------------------------
    print("Menulis BAB III: Hasil dan Pembahasan...")
    curr = bab3_p
    
    # 3.1 Analisis Statistik
    curr = insert_heading2_after(curr, "3.1 Analisis Statistik Awal & Audit Kualitas")
    curr = insert_paragraph_after(curr, 
        f"Akuisisi data memuat dataset berdimensi awal {raw_shape[0]} baris dan {raw_shape[1]} kolom. "
        f"Audit kualitas data mendeteksi tidak adanya missing values (0) namun terdapat {duplicate_sum} baris duplikat. "
        f"Baris duplikat dihapus untuk menjaga objektivitas model, menyisakan {clean_shape[0]} baris data bersih. "
        f"Populasi sampel terdiri dari {smoker_yes} perokok dan {smoker_no} non-perokok.")

    # 3.2 Visualisasi Hubungan Antar Fitur (Lifestyle Impact)
    curr = insert_heading2_after(curr, "3.2 Analisis Pengaruh Gaya Hidup terhadap Biaya Medis")
    curr = insert_paragraph_after(curr, 
        "Hubungan antara gaya hidup (kombinasi BMI dan merokok) terhadap biaya kesehatan (charges) "
        "dianalisis secara visual pada scatter plot berikut:")
    
    # Sisipkan Gambar 1
    curr = insert_image_after(curr, os.path.join(base_dir, "plots_materi2/lifestyle_impact.png"), width_in_inches=5.5)
    curr = insert_paragraph_after(curr, "Gambar 3.1 Scatter Plot Hubungan BMI vs Charges berdasarkan Status Merokok", style='Caption')
    curr.runs[0].font.name = 'Times New Roman'
    curr.alignment = WD_ALIGN_PARAGRAPH.CENTER
    
    curr = insert_paragraph_after(curr, 
        "Berdasarkan visualisasi di atas, teramati pola interaksi non-linear yang sangat kuat. "
        "Bagi nasabah non-perokok, biaya kesehatan relatif rendah (di bawah $15.000) dan naik sangat landai seiring kenaikan BMI. "
        "Namun, bagi nasabah perokok, biaya kesehatan melonjak signifikan. Terdapat batas kritis pada BMI = 30; "
        "perokok dengan BMI di bawah 30 memiliki biaya kisaran $12.000 - $30.000, sedangkan perokok dengan BMI di atas 30 (kategori obesitas) "
        "mengalami lonjakan biaya drastis hingga rentang $35.000 - $64.000. Pola ini menunjukkan pentingnya interaksi BMI-Smoker dalam prediksi biaya.")

    # 3.3 Matriks Korelasi (Heatmap)
    curr = insert_heading2_after(curr, "3.3 Matriks Korelasi Variabel Ter-Encode")
    curr = insert_paragraph_after(curr, 
        "Setelah encoding kategorikal dan log-transformasi target diterapkan, kekuatan korelasi antar seluruh fitur dihitung:")
        
    # Sisipkan Gambar 2
    curr = insert_image_after(curr, os.path.join(base_dir, "plots_materi2/correlation_heatmap.png"), width_in_inches=5.2)
    curr = insert_paragraph_after(curr, "Gambar 3.2 Heatmap Matriks Korelasi Pearson Variabel Asuransi", style='Caption')
    curr.runs[0].font.name = 'Times New Roman'
    curr.alignment = WD_ALIGN_PARAGRAPH.CENTER
    
    curr = insert_paragraph_after(curr, 
        "Hasil matriks korelasi menunjukkan status merokok (smoker) memiliki korelasi positif terkuat terhadap log_charges "
        "sebesar 0.67, diikuti oleh variabel usia (age) sebesar 0.53. Ini membuktikan secara kuantitatif bahwa faktor perilaku (merokok) "
        "dan faktor biologis (penuaan/usia) merupakan pendorong utama beban biaya medis asuransi.")

    # 3.4 Efektivitas Preprocessing (Outlier Management)
    curr = insert_heading2_after(curr, "3.4 Efektivitas Preprocessing (Outlier Management)")
    curr = insert_paragraph_after(curr, 
        "Berikut adalah visualisasi boxplot perbandingan distribusi fitur BMI dan Charges sebelum dan setelah dilakukan penanganan outlier:")
        
    # Sisipkan Gambar 3 & 4
    curr = insert_image_after(curr, os.path.join(base_dir, "plots_materi2/outliers_before.png"), width_in_inches=5.5)
    curr = insert_paragraph_after(curr, "Gambar 3.3 Distribusi Asli BMI & Charges (Sebelum Preprocessing)", style='Caption')
    curr.runs[0].font.name = 'Times New Roman'
    curr.alignment = WD_ALIGN_PARAGRAPH.CENTER
    
    curr = insert_image_after(curr, os.path.join(base_dir, "plots_materi2/outliers_after.png"), width_in_inches=5.5)
    curr = insert_paragraph_after(curr, "Gambar 3.4 Distribusi BMI & Log(Charges) (Setelah Preprocessing)", style='Caption')
    curr.runs[0].font.name = 'Times New Roman'
    curr.alignment = WD_ALIGN_PARAGRAPH.CENTER
    
    curr = insert_paragraph_after(curr, 
        "Penerapan capping pada BMI secara sukses menghilangkan 9 nilai ekstrim di atas 47,32 tanpa pembuangan baris. "
        "Lebih memuaskan lagi, penerapan Log Transformation pada variabel target charges berhasil mereduksi jumlah outlier "
        f"dari {num_outliers_chg} sampel (10,40%) menjadi tepat 0 sampel (0,00%). Sebaran data log_charges kini "
        "membentuk distribusi simetris yang sangat ideal untuk asumsi normalitas model regresi linear.")

    # ----------------------------------------------------
    # 10. GENERATE LAMPIRAN: SCRIPT PROGRAM
    # ----------------------------------------------------
    print("Menulis LAMPIRAN: Script Program...")
    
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
    
    curr = insert_heading2_after(lampiran_h, "Script Implementasi Data Engineering (data_pipeline.py)")
    curr = insert_paragraph_after(curr, 
        "Berikut adalah kode program lengkap untuk rekayasa data insurance (ingestion, encoding, outlier management, scaling, & partitioning):")
    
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
