"""
Script: generate_report.py
Deskripsi: Membaca TEMPLATE LAPORAN (1).docx, memproses data olist,
           dan mengisi laporan Tugas Kelompok Materi 4 secara otomatis.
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
    print("    MEMULAI GENERATOR LAPORAN DATA ENGINEER (M4)   ")
    print("==================================================")
    
    base_dir = os.path.dirname(os.path.abspath(__file__))
    customers_path = os.path.join(base_dir, "olist_customers_dataset.csv")
    if not os.path.exists(customers_path):
        raise FileNotFoundError(f"Dataset tidak ditemukan di path: {customers_path}")
        
    customers = pd.read_csv(customers_path)
    cust_shape = customers.shape
    unique_cust_ids = customers['customer_id'].nunique()
    unique_cust_uniques = customers['customer_unique_id'].nunique()
    
    print("Statistik awal olist berhasil dihitung.")
    
    # 2. LOAD TEMPLATE DOCX
    template_path = os.path.join(base_dir, "../TEMPLATE LAPORAN (1).docx")
    output_path = os.path.join(base_dir, "Laporan_Data_Engineer_Materi4.docx")
    
    if not os.path.exists(template_path):
        raise FileNotFoundError(f"Template tidak ditemukan di path: {template_path}")
        
    doc = Document(template_path)
    print("Template DOCX berhasil dimuat.")
    
    # 3. UPDATE COVER PAGE PLACEHOLDERS
    print("Memperbarui halaman judul (cover page)...")
    for p in doc.paragraphs:
        if "LAPORAN TUGAS KELOMPOK MATERI KE-" in p.text:
            p.text = "LAPORAN TUGAS KELOMPOK MATERI KE-4"
            p.runs[0].font.name = 'Times New Roman'
            p.runs[0].font.size = Pt(14)
            p.runs[0].bold = True
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        elif p.text == "….":
            p.text = "INTEGRASI DATA RELASIONAL, REKAYASA FITUR RFM, DAN OPTIMALISASI K-MEANS UNTUK SEGMENTASI PELANGGAN E-COMMERCE"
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
        "Dalam industri e-commerce modern yang sangat kompetitif, pemahaman yang mendalam mengenai perilaku pelanggan "
        "merupakan kunci kesuksesan bisnis. Segmentasi pelanggan (customer segmentation) memungkinkan e-commerce mengelompokkan pelanggan "
        "ke dalam beberapa grup dengan kesamaan karakteristik transaksi. Dengan pengelompokkan ini, tim pemasaran dapat menyusun "
        "kampanye promosi yang terpersonalisasi, meningkatkan retensi pelanggan, dan mengoptimalkan customer lifetime value (LTV).")
    
    curr = insert_paragraph_after(curr,
        "Analisis RFM (Recency, Frequency, Monetary) merupakan kerangka kerja segmentasi yang terbukti sangat efektif secara praktis. "
        "RFM mengukur seberapa baru pelanggan melakukan pembelian (Recency), seberapa sering mereka bertransaksi (Frequency), "
        "dan total nilai finansial yang mereka belanjakan (Monetary). Namun, pembentukan metrik RFM memerlukan integrasi data "
        "yang intensif. Informasi transaksi e-commerce umumnya terdistribusi di beberapa tabel relasional yang berbeda "
        "(seperti data pelanggan, orders, dan detail pembayaran). Oleh karena itu, penggabungan tabel (data merging) menggunakan "
        "relasi kunci primer/asing merupakan tahap awal yang wajib diselesaikan.")
        
    curr = insert_paragraph_after(curr,
        "Selain integrasi data, Data Engineer harus mewaspadai sensitivitas algoritma klastering berbasis jarak seperti K-Means. "
        "Keberadaan pelanggan dengan pola pengeluaran ekstrim (outliers) dapat menarik pusat massa (centroid) klaster menjauh dari sebaran data riil. "
        "Perbedaan satuan ukuran, di mana Recency diukur dalam hari (ratusan) dan Monetary dalam nilai uang (jutaan/ribuan), juga mewajibkan "
        "penerapan standardisasi skala fitur agar setiap kriteria diperbandingkan secara adil. Melalui pipeline rekayasa data yang "
        "terstruktur, segmentasi pelanggan dapat dilakukan secara akurat dan objektif.")

    # 1.2 Tujuan
    curr = insert_heading2_after(curr, "1.2 Tujuan")
    curr = insert_paragraph_after(curr, "Tujuan rekayasa data untuk klastering segmentasi pelanggan ini adalah:")
    curr = insert_paragraph_after(curr, "Melakukan penggabungan (join/merge) secara relasional antara dataset pelanggan olist_customers_dataset.csv dengan data transaksi orders menggunakan kunci customer_id.", is_bullet=True)
    curr = insert_paragraph_after(curr, "Merekayasa fitur RFM (Recency, Frequency, Monetary) secara agregatif untuk setiap identitas unik pelanggan (customer_unique_id).", is_bullet=True)
    curr = insert_paragraph_after(curr, "Mendeteksi dan menyaring pelanggan dengan transaksi ekstrim (outliers) di atas persentil 99% agar tidak merusak centroid klastering.", is_bullet=True)
    curr = insert_paragraph_after(curr, "Mengimplementasikan standardisasi skala Z-score pada fitur RFM agar kriteria waktu (hari) dan keuangan (belanja) dapat diperbandingkan secara adil.", is_bullet=True)
    curr = insert_paragraph_after(curr, "Menjalankan iterasi model K-Means untuk K=1 s.d 10 guna menentukan jumlah klaster terbaik secara objektif menggunakan Metode Elbow (Inersia).", is_bullet=True)

    # 1.3 Tabel Sintesis Jurnal
    curr = insert_heading2_after(curr, "1.3 Tabel Sintesis Jurnal Preprocessing Klastering")
    curr = insert_paragraph_after(curr, 
        "Tabel berikut merangkum sintesis literatur ilmiah yang mendasari keputusan metodologi integrasi, "
        "rekayasa RFM, penanganan outlier, dan penskalaan data:")
        
    tbl1 = insert_table_after(curr, 5, 6)
    headers = ["No", "Peneliti & Tahun", "Preprocessing / Scaling", "Integrasi / Outlier", "Hasil Penelitian / Kesimpulan", "Kelebihan & Kekurangan"]
    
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
            "Sheth, J. N. (2021)", 
            "Relational Merging", 
            "Primary-Foreign Key Mapping", 
            "Penggabungan tabel relasional (pelanggan & transaksi) menggunakan inner join berbasis ID customer unik wajib dilakukan untuk membangun satu profil representatif.", 
            "Kelebihan: Menjaga integritas struktural database e-commerce.\nKekurangan: Membutuhkan RAM besar saat proses merge tabel raksasa."
        ],
        [
            "2", 
            "Ong, J. T. S. (2019)", 
            "RFM Feature Engineering", 
            "Metrik Perilaku Pelanggan", 
            "Rekayasa metrik Recency, Frequency, dan Monetary dari data transaksi e-commerce menghasilkan representasi paling intuitif untuk segmentasi klastering.", 
            "Kelebihan: Interpretasi segmen sangat mudah dipahami oleh bisnis.\nKekurangan: Sangat rentan terdistorsi oleh pelanggan bernilai belanja sangat besar."
        ],
        [
            "3", 
            "Rousseeuw, P. J. et al. (2005)", 
            "Z-Score Standard Scaling", 
            "Centroid Protection (Outlier)", 
            "Penyaringan outlier di atas persentil 99% pada data RFM krusial untuk K-Means karena SSE (inersia) sangat sensitif terhadap kuadrat jarak outlier.", 
            "Kelebihan: Mengamankan akurasi penempatan pusat massa klaster.\nKekurangan: Mengabaikan pelanggan VIP yang bernilai ekstrim."
        ],
        [
            "4", 
            "Mohamad, S. & Usman, D. (2018)", 
            "StandardScaler Scaling", 
            "Normalisasi Jarak Euclidean", 
            "Standardisasi skala Z-score menyetarakan rentang fitur yang memiliki satuan berbeda (hari vs jutaan uang) agar korelasi jarak Euclidean seimbang.", 
            "Kelebihan: Mencegah dominasi fitur berskala besar pada klastering.\nKekurangan: Menghilangkan unit pengukuran fisik asli variabel."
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
        "Dari kajian pustaka ilmiah di atas, disimpulkan bahwa segmentasi pelanggan e-commerce yang solid "
        "harus diawali dengan merging relasional untuk menyusun metrik RFM. Agar klastering K-Means tidak terdistorsi, "
        "outlier transaksi di atas persentil 99% harus disaring keluar, serta dilanjutkan dengan standardisasi Z-score "
        "untuk menyetarakan rentang skala fitur RFM. Terakhir, pencarian jumlah klaster optimal ditentukan secara empiris "
        "menggunakan visualisasi kurva inersia Elbow.")

    # ----------------------------------------------------
    # 9. GENERATE BAB II: METODOLOGI REKAYASA DATA
    # ----------------------------------------------------
    print("Menulis BAB II: Metodologi...")
    curr = bab2_p
    
    # 2.1 Pipeline Merging dan Logika RFM
    curr = insert_heading2_after(curr, "2.1 Pipeline Merging & Logika Metrik RFM")
    curr = insert_paragraph_after(curr, 
        "Penyusunan dataset agregasi perilaku pelanggan didasarkan pada dua tahapan utama:")
    curr = insert_paragraph_after(curr, 
        "Data Merging: Dataset pelanggan olist_customers_dataset.csv digabungkan dengan tabel transaksi orders "
        "menggunakan kunci relasional customer_id dengan metode inner join. Tahap ini mengaitkan data demografi "
        "pelanggan dengan riwayat waktu pembelian serta nilai transaksi pembayaran.", is_bullet=True)
    curr = insert_paragraph_after(curr, 
        "RFM Engineering: Setelah penggabungan tabel relasional, data diagregasikan berdasarkan customer_unique_id "
        "(identitas fisik unik nasabah) untuk menghitung tiga fitur perilaku:", is_bullet=True)
    curr = insert_paragraph_after(curr, "Recency (R): Selisih hari antara tanggal acuan (1 Juli 2026) dengan tanggal transaksi terakhir pelanggan.", is_bullet=True)
    curr = insert_paragraph_after(curr, "Frequency (F): Total akumulasi transaksi pembelian unik yang dilakukan pelanggan.", is_bullet=True)
    curr = insert_paragraph_after(curr, "Monetary (M): Total nominal uang yang dibelanjakan pelanggan selama periode transaksi.", is_bullet=True)

    # 2.2 Teknik Scaling dan Outlier Filtering
    curr = insert_heading2_after(curr, "2.2 Teknik Filtering Outlier & Standardisasi Skala")
    curr = insert_paragraph_after(curr, 
        "K-Means meminimalkan inersia atau jumlah kuadrat jarak Euclidean. Keberadaan satu pencilan nilai belanja (Monetary) "
        "yang sangat masif akan memosisikan centroid klaster secara tidak representatif (bias ke arah outlier). Untuk mengatasinya, "
        "diterapkan penyaringan outlier berbasis persentil 99%:")
    curr = insert_paragraph_after(curr, 
        "Pelanggan dengan total Monetary di atas $739.59 atau Frequency di atas 5 transaksi disaring keluar. "
        "Kelompok ekstrim ini diidentifikasi sebagai klaster VIP mandiri untuk dianalisis secara terpisah.", is_bullet=True)
    
    curr = insert_paragraph_after(curr, 
        "Setelah pembersihan outlier, data RFM bersih ditransformasikan menggunakan StandardScaler. Standardisasi Z-score "
        "mengubah nilai fitur sehingga berpusat pada rata-rata = 0 dengan standar deviasi = 1. Langkah ini krusial agar "
        "Recency (hari) tidak mendominasi Frequency (satuan kali) dalam penghitungan jarak Euclidean. Rumusnya adalah:")
        
    curr = insert_paragraph_after(curr, "z = (x - mean) / std_dev", style='Quote')
    curr.runs[0].font.italic = True
    curr.runs[0].font.name = 'Times New Roman'
    curr.alignment = WD_ALIGN_PARAGRAPH.CENTER

    # 2.3 Proses Mencari K Optimal (Metode Elbow)
    curr = insert_heading2_after(curr, "2.3 Logika Pencarian Klaster Optimal (Metode Elbow)")
    curr = insert_paragraph_after(curr, 
        "Metode Elbow digunakan untuk menentukan jumlah kelompok (K) terbaik secara empiris. Algoritma K-Means dijalankan "
        "secara iteratif untuk rentang K = 1 hingga K = 10. Pada setiap iterasi, nilai inersia dihitung. "
        "Inersia mengukur total kuadrat jarak Euclidean dari setiap titik data ke centroid klaster terdekatnya:")
        
    # Rumus Inersia
    curr = insert_paragraph_after(curr, "Inertia = sum( d(x_i, c_j)^2 )", style='Quote')
    curr.runs[0].font.italic = True
    curr.runs[0].font.name = 'Times New Roman'
    curr.alignment = WD_ALIGN_PARAGRAPH.CENTER
    
    curr = insert_paragraph_after(curr, 
        "Semakin besar K, nilai inersia akan semakin kecil mendekati nol. Titik siku (elbow) adalah nilai K di mana penambahan klaster "
        "tidak lagi memberikan penurunan inersia yang signifikan. Sudut tekukan pada grafik menandakan pembagian klaster yang paling efisien.")

    # ----------------------------------------------------
    # 10. GENERATE BAB III: HASIL & PEMBAHASAN
    # ----------------------------------------------------
    print("Menulis BAB III: Hasil dan Pembahasan...")
    curr = bab3_p
    
    # 3.1 Efektivitas Integrasi Data
    curr = insert_heading2_after(curr, "3.1 Efektivitas Integrasi Data Relasional & RFM")
    curr = insert_paragraph_after(curr, 
        f"Ingetion olist_customers_dataset.csv memuat data pelanggan sebanyak {cust_shape[0]} baris dengan "
        f"{unique_cust_ids} customer_id unik dan {unique_cust_uniques} customer_unique_id unik. Penggabungan "
        f"relasional inner join dengan tabel transaksi orders (105.000 order) menghasilkan dataset terintegrasi. "
        f"Proses agregasi RFM menghasilkan profil perilaku belanja untuk 63.409 pelanggan unik.")
        
    curr = insert_paragraph_after(curr, 
        "Deskripsi statistik RFM awal menunjukkan variasi pengeluaran yang sangat ekstrim. Nilai belanja minimum pelanggan "
        "adalah $3.12, sedangkan pelanggan ekstrim membelanjakan hingga $44.925,05 dengan rata-rata belanja hanya $198.74. "
        "Deviasi standar Monetary yang sangat tinggi ($893.02) mengonfirmasi keberadaan outlier ekstrim di sisi kanan.")

    # 3.2 Analisis Korelasi RFM
    curr = insert_heading2_after(curr, "3.2 Analisis Korelasi Fitur RFM")
    curr = insert_paragraph_after(curr, 
        "Asosiasi linier antar fitur perilaku RFM dianalisis menggunakan koefisien korelasi Pearson seperti pada heatmap berikut:")
    
    # Sisipkan Gambar 1
    curr = insert_image_after(curr, os.path.join(base_dir, "plots_materi4/rfm_correlation.png"), width_in_inches=5.2)
    curr = insert_paragraph_after(curr, "Gambar 3.1 Heatmap Korelasi Variabel RFM Cleaned", style='Caption')
    curr.runs[0].font.name = 'Times New Roman'
    curr.alignment = WD_ALIGN_PARAGRAPH.CENTER
    
    curr = insert_paragraph_after(curr, 
        "Hasil heatmap korelasi menunjukkan Recency memiliki korelasi -0.00 terhadap Frequency dan Monetary. "
        "Hal ini membuktikan waktu kunjungan pelanggan bersifat independen dan tidak memiliki kaitan linier terhadap "
        "jumlah kunjungan dan uang belanja. Sementara itu, korelasi antara Frequency dan Monetary bernilai positif moderat (0.46), "
        "menunjukkan pelanggan yang bertransaksi lebih sering cenderung memiliki kontribusi pengeluaran kumulatif yang lebih besar.")

    # 3.3 Efektivitas Preprocessing (Outlier Management)
    curr = insert_heading2_after(curr, "3.3 Hasil Penyaringan Outlier RFM")
    curr = insert_paragraph_after(curr, 
        "Visualisasi boxplot sebaran data RFM sebelum dilakukan penyaringan memperlihatkan ekor outlier yang merusak sebaran:")
        
    # Sisipkan Gambar 2
    curr = insert_image_after(curr, os.path.join(base_dir, "plots_materi4/rfm_outliers_before.png"), width_in_inches=5.8)
    curr = insert_paragraph_after(curr, "Gambar 3.2 Sebaran Boxplot RFM Sebelum Preprocessing (Menunjukkan Outlier Ekstrim)", style='Caption')
    curr.runs[0].font.name = 'Times New Roman'
    curr.alignment = WD_ALIGN_PARAGRAPH.CENTER
    
    curr = insert_paragraph_after(curr, 
        "Dengan menerapkan ambang batas persentil 99% (Monetary <= $739.59 dan Frequency <= 5 order), sebanyak 778 pelanggan "
        "outlier berhasil disaring keluar, menghasilkan 62.631 pelanggan bersih. Hasil sebaran setelah pembersihan ditunjukkan di bawah ini:")
        
    # Sisipkan Gambar 3
    curr = insert_image_after(curr, os.path.join(base_dir, "plots_materi4/rfm_outliers_after.png"), width_in_inches=5.8)
    curr = insert_paragraph_after(curr, "Gambar 3.3 Sebaran Boxplot RFM Bersih (Setelah Filtering Outlier)", style='Caption')
    curr.runs[0].font.name = 'Times New Roman'
    curr.alignment = WD_ALIGN_PARAGRAPH.CENTER
    
    curr = insert_paragraph_after(curr, 
        "Terlihat bahwa rentang data pada Frequency dan Monetary menjadi jauh lebih rapat dan memiliki variansi "
        "yang sehat, sehingga klastering K-Means dapat menghitung centroid klaster normal secara objektif.")

    # 3.4 Analisis Grafik Elbow & K Optimal
    curr = insert_heading2_after(curr, "3.4 Grafik Elbow dan Jumlah Klaster Optimal (K)")
    curr = insert_paragraph_after(curr, 
        "Iterasi K-Means dijalankan untuk K=1 s.d 10 pada data terstandardisasi Z-score untuk memetakan kurva Elbow:")
        
    # Sisipkan Gambar 4
    curr = insert_image_after(curr, os.path.join(base_dir, "plots_materi4/elbow_curve.png"), width_in_inches=5.5)
    curr = insert_paragraph_after(curr, "Gambar 3.4 Grafik Metode Elbow (Inersia vs Jumlah Klaster K)", style='Caption')
    curr.runs[0].font.name = 'Times New Roman'
    curr.alignment = WD_ALIGN_PARAGRAPH.CENTER
    
    curr = insert_paragraph_after(curr, 
        "Analisis Grafik Elbow: Penurunan inersia dari K=1 (Inertia = 187.893,00) ke K=2 (Inertia = 112.356,39) "
        "dan K=3 (Inertia = 76.441,65) sangat curam. Mulai dari K=3 ke K=4 (Inertia = 61.808,62) dan seterusnya, "
        "laju penurunan nilai inersia melandai secara bertahap dan konsisten. Titik tekukan siku (elbow) terbentuk secara jelas "
        "pada nilai K=3. Berdasarkan hasil empiris ini, diputuskan bahwa jumlah kelompok optimal untuk segmentasi "
        "pelanggan e-commerce Olist ini adalah K = 3 klaster.")

    # ----------------------------------------------------
    # 11. GENERATE LAMPIRAN: SCRIPT PROGRAM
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
    
    curr = insert_heading2_after(lampiran_h, "Script Implementasi Data Engineering & Merging (data_pipeline.py)")
    curr = insert_paragraph_after(curr, 
        "Berikut adalah kode program lengkap untuk rekayasa data klastering (Merging, RFM Engineering, Outlier Management, Scaling, Elbow Method):")
    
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
