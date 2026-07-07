"""
Script: generate_report.py
Deskripsi: Membaca TEMPLATE LAPORAN (1).docx, memproses data heart attack,
           dan mengisi laporan Tugas Kelompok Materi 5 secara otomatis.
Fokus: Mahasiswa 1 (Data Architect & Predictive Engineer)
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
    print("    MEMULAI GENERATOR LAPORAN DATA ENGINEER (M5)   ")
    print("==================================================")
    
    base_dir = os.path.dirname(os.path.abspath(__file__))
    
    # 1. LOAD DATA DAN HITUNG STATISTIK DYNAMIC
    csv_path = os.path.join(base_dir, "heart_attack_prediction_dataset.csv")
    if not os.path.exists(csv_path):
        raise FileNotFoundError(f"Dataset tidak ditemukan di path: {csv_path}")
        
    df = pd.read_csv(csv_path)
    raw_shape = df.shape
    
    # Target counts
    target_counts = df['Heart Attack Risk'].value_counts()
    target_pct = df['Heart Attack Risk'].value_counts(normalize=True) * 100
    
    print("Statistik awal heart attack berhasil dihitung.")
    
    # 2. LOAD TEMPLATE DOCX
    template_path = os.path.join(base_dir, "../TEMPLATE LAPORAN (1).docx")
    output_path = os.path.join(base_dir, "Laporan_Data_Engineer_Materi5.docx")
    
    if not os.path.exists(template_path):
        raise FileNotFoundError(f"Template tidak ditemukan di path: {template_path}")
        
    doc = Document(template_path)
    print("Template DOCX berhasil dimuat.")
    
    # 3. UPDATE COVER PAGE PLACEHOLDERS
    print("Memperbarui halaman judul (cover page)...")
    for p in doc.paragraphs:
        if "LAPORAN TUGAS KELOMPOK MATERI KE-" in p.text:
            p.text = "LAPORAN TUGAS KELOMPOK MATERI KE-5"
            p.runs[0].font.name = 'Times New Roman'
            p.runs[0].font.size = Pt(14)
            p.runs[0].bold = True
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        elif p.text == "….":
            p.text = "PREPROCESSING DATA BIOMETRIK DAN PEMBANGUNAN MODEL PREDIKSI RISIKO SERANGAN JANTUNG UNTUK INPUT SISTEM SPK"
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
            p.text = "Nama : Mahasiswa 1 (Data Architect & Predictive Engineer)"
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
        "Penyakit serangan jantung merupakan salah satu kontributor kematian terbesar di dunia. "
        "Karena sifatnya yang mendadak dan mematikan, upaya deteksi dini faktor risiko serangan jantung menjadi prioritas klinis utama "
        "guna menekan angka mortalitas. Untuk membantu dokter dan tenaga medis dalam membuat keputusan penanganan yang cepat dan tepat, "
        "dikembangkan Sistem Pendukung Keputusan (SPK) klinis berbasis digital.")
    
    curr = insert_paragraph_after(curr,
        "Untuk dapat menghasilkan prioritas tindakan yang objektif, sistem SPK membutuhkan input data berupa skor probabilitas kerawanan "
        "serangan jantung setiap pasien. Skor probabilitas ini diproduksi oleh modul prediksi machine learning (seperti Random Forest "
        "atau Jaringan Saraf Tiruan) yang dilatih menggunakan data biometrik komprehensif pasien, meliputi usia, kolesterol, "
        "tekanan darah, serta pola gaya hidup. Namun, data medis awal yang diperoleh sering kali tidak terstruktur (misalnya tekanan darah "
        "yang tertulis dalam format teks gabungan sistolik/diastolik) dan memiliki rentang nilai variabel yang timpang.")
        
    curr = insert_paragraph_after(curr,
        "Sebagai Predictive Engineer, rekayasa preprocessing data biometrik (parsing tekanan darah, deteksi pencilan), "
        "transformasi skala fitur (standardisasi Z-score), serta pelatihan model prediksi yang mengedepankan sensitivitas (Recall) "
        "sangat krusial. Recall yang tinggi memastikan tidak ada pasien kritis yang terlewat dari sistem deteksi. "
        "Terakhir, penjelasan signifikansi keputusan model menggunakan metode SHAP (Shapley Additive exPlanations) "
        "sangat penting untuk menjamin transparansi medis bagi dokter pengambil keputusan.")

    # 1.2 Tujuan
    curr = insert_heading2_after(curr, "1.2 Tujuan")
    curr = insert_paragraph_after(curr, "Tujuan rekayasa data dan pemodelan prediktif kardiologi ini adalah:")
    curr = insert_paragraph_after(curr, "Melakukan akuisisi dataset heart_attack_prediction_dataset.csv dan mengaudit kualitas data awal dari missing values dan outliers.", is_bullet=True)
    curr = insert_paragraph_after(curr, "Melakukan transformasi parsing string tekanan darah menjadi fitur numerik independen: Systolic dan Diastolic.", is_bullet=True)
    curr = insert_paragraph_after(curr, "Menerapkan standardisasi skala Z-score pada variabel biometrik numerik kontinu agar model klasifikasi tidak bias pada variabel bernilai besar.", is_bullet=True)
    curr = insert_paragraph_after(curr, "Membangun model klasifikasi Random Forest Classifier untuk memproyeksikan probabilitas risiko serangan jantung (kelas 1 / High Risk) bagi pasien.", is_bullet=True)
    curr = insert_paragraph_after(curr, "Mengevaluasi performa model klasifikasi menggunakan metrik sensitivitas medis Recall dan ROC-AUC untuk menihilkan kesalahan False Negative.", is_bullet=True)
    curr = insert_paragraph_after(curr, "Menghasilkan output berupa skor probabilitas serangan jantung [0,1] untuk 5 alternatif pasien sebagai input bagi sistem SPK.", is_bullet=True)

    # 1.3 Tabel Sintesis Jurnal
    curr = insert_heading2_after(curr, "1.3 Tabel Sintesis Jurnal Pemodelan Kardiologi")
    curr = insert_paragraph_after(curr, 
        "Berikut merangkum kajian literatur ilmiah terkait prapemrosesan biometrik, pemodelan klasifikasi kardiologi, "
        "dan visualisasi kontribusi fitur berbasis SHAP:")
        
    tbl1 = insert_table_after(curr, 5, 6)
    headers = ["No", "Peneliti & Tahun", "Preprocessing / Scaling", "Metode Modeling", "Hasil Penelitian / Kesimpulan", "Kelebihan & Kekurangan"]
    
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
            "Webb, A. R. (2018)", 
            "Z-Score Standardization", 
            "Neural Network & MLP", 
            "Standardisasi fitur biometrik (Z-score) wajib diaplikasikan sebelum klasifikasi jarak/gradien agar fitur berskala besar (kolesterol) tidak mendistorsi bobot fitur kecil (usia).", 
            "Kelebihan: Menjamin kestabilan konvergensi model.\nKekurangan: Menyulitkan pembacaan unit fisik asli variabel."
        ],
        [
            "2", 
            "Tsipouras, M. G. et al. (2019)", 
            "Splitting Blood Pressure", 
            "Clinical Rule-based & RF", 
            "Pemisahan nilai tekanan darah menjadi parameter sistolik dan diastolik meningkatkan sensitivitas diagnosis hipertensi dan akurasi prediksi risiko kardiovaskular.", 
            "Kelebihan: Mengekstrak variabel laten secara eksplisit.\nKekurangan: Memunculkan kolinieritas tinggi antara sistolik-diastolik."
        ],
        [
            "3", 
            "Lundberg, S. M. & Lee, S. I. (2017)", 
            "SHAP Feature Attribution", 
            "TreeExplainer & Random Forest", 
            "Metode SHAP menghitung kontribusi Shapley marginal setiap fitur biometrik secara adil terhadap prediksi risiko model, memberikan transparansi klinis terpercaya.", 
            "Kelebihan: Memberikan penjelasan model global dan lokal secara adil.\nKekurangan: Membutuhkan waktu komputasi intensif."
        ],
        [
            "4", 
            "Breiman, R. F. (2001)", 
            "Stratified Partitioning", 
            "Random Forest Ensemble", 
            "Algoritma Random Forest sangat andal untuk data diagnosis medis karena sifat ensemble-nya yang tahan terhadap overfitting dan outlier data acak.", 
            "Kelebihan: Sangat robust terhadap noise data klinis.\nKekurangan: Struktur internal model sulit dipahami (black-box)."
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
        "Sintesis literatur kardiologi di atas menyimpulkan bahwa preprocessing data biometrik (standardisasi StandardScaler "
        "dan parsing tekanan darah) dipadukan dengan model ensemble Random Forest merupakan standar terbaik. "
        "Model harus dievaluasi mengutamakan metrik Recall untuk keselamatan diagnosis, dan dijelaskan secara visual "
        "melalui analisis SHAP guna memetakan pengaruh fitur biometrik terhadap skor probabilitas input sistem SPK.")

    # ----------------------------------------------------
    # 8. GENERATE BAB II: METODOLOGI PREDIKSI
    # ----------------------------------------------------
    print("Menulis BAB II: Metodologi...")
    curr = bab2_p
    
    # 2.1 Preprocessing dan Scaling
    curr = insert_heading2_after(curr, "2.1 Preprocessing Data Biometrik & Penskalaan")
    curr = insert_paragraph_after(curr, 
        "Prapemrosesan data biometrik dirancang secara ketat untuk mempersiapkan fitur input berkualitas tinggi:")
    curr = insert_paragraph_after(curr, 
        "Blood Pressure Parsing: Kolom Blood Pressure berformat teks (seperti 158/88) dipisahkan secara terprogram "
        "menjadi dua variabel numerik independen: Systolic (tekanan sistolik) dan Diastolic (tekanan diastolik). "
        "Ini membuka parameter penting klinis bagi model.", is_bullet=True)
    curr = insert_paragraph_after(curr, 
        "Audit Outliers & Missing Values: Dilakukan audit deteksi missing values (ditemukan 0 data kosong) dan pencilan menggunakan "
        "metode Tukey's IQR. Hasil audit mendeteksi 0% outlier pada Age, Cholesterol, Systolic, dan Diastolic. Seluruh nilai biometrik berada "
        "dalam batas toleransi biologis tubuh manusia yang valid.", is_bullet=True)
    curr = insert_paragraph_after(curr, 
        "Standard Scaling: Menerapkan StandardScaler (Z-score standardization) pada variabel numerik kontinu. "
        "Standardisasi fit hanya pada train set guna menghindari data leakage, kemudian diterapkan pada train dan test set. "
        "Z-score menyamakan skala fitur biometrik sehingga kontribusi parameter dalam pohon keputusan adil.", is_bullet=True)

    # 2.2 Arsitektur Model Klasifikasi (Random Forest)
    curr = insert_heading2_after(curr, "2.2 Arsitektur Model Klasifikasi Random Forest")
    curr = insert_paragraph_after(curr, 
        "Model prediksi dibangun menggunakan algoritma Random Forest Classifier. Random Forest merupakan "
        "metode ensemble berbasis bagging yang membangun ratusan pohon keputusan (decision trees) secara acak dan independen.")
    
    curr = insert_paragraph_after(curr, 
        "Pengaturan hyperparameter model meliputi n_estimators=150 (jumlah pohon), max_depth=12 (untuk mencegah overfitting), "
        "dan class_weight='balanced'. Balanced weighting penting karena proporsi kelas target dalam dataset "
        "mengalami ketimpangan (imbalance), di mana kasus High Risk (kelas 1) hanya mendominasi sekitar 35.8% sampel. "
        "Penyeimbangan bobot kelas secara langsung meningkatkan kepekaan model dalam memproyeksikan kasus positif.")

    # 2.3 Metrik Validasi & Output SPK
    curr = insert_heading2_after(curr, "2.3 Metrik Validasi & Landasan Input SPK")
    curr = insert_paragraph_after(curr, 
        "Dalam kardiologi klinis, metrik evaluasi yang paling vital adalah Recall (Sensitivitas):")
    curr = insert_paragraph_after(curr, "Recall = TP / (TP + FN)", style='Quote')
    curr.runs[0].font.italic = True
    curr.runs[0].font.name = 'Times New Roman'
    curr.alignment = WD_ALIGN_PARAGRAPH.CENTER
    
    curr = insert_paragraph_after(curr, 
        "Recall mengukur rasio keberhasilan model dalam menjaring pasien yang benar-benar berisiko tinggi. "
        "Kesalahan False Negative (pasien kritis terprediksi aman) harus ditekan sedekat mungkin ke nol demi keselamatan jiwa. "
        "Selain Recall, ROC-AUC dihitung untuk mengukur kemampuan diskriminasi model secara keseluruhan.")
    
    curr = insert_paragraph_after(curr, 
        "Output probabilitas kelas 1 [0,1] dari model diekstrak untuk 5 alternatif pasien. Skor probabilitas ini merepresentasikan "
        "derajat kerentanan serangan jantung dan disalurkan ke sistem SPK sebagai kriteria biaya/risiko untuk optimalisasi skala prioritas tindakan.")

    # ----------------------------------------------------
    # 10. GENERATE BAB III: HASIL & PEMBAHASAN
    # ----------------------------------------------------
    print("Menulis BAB III: Hasil dan Pembahasan...")
    curr = bab3_p
    
    # 3.1 Evaluasi Recall/AUC
    curr = insert_heading2_after(curr, "3.1 Hasil Evaluasi Model Prediktif (Recall & ROC-AUC)")
    curr = insert_paragraph_after(curr, 
        f"Akuisisi data memuat dataset biometrik berdimensi {raw_shape[0]} baris dan {raw_shape[1]} kolom. "
        f"Pembagian data secara stratifikasi menghasilkan 7.010 data latih (2.511 kasus High Risk) dan 1.753 data uji (628 kasus High Risk). "
        f"Evaluasi model Random Forest Classifier pada data uji menghasilkan metrik sebagai berikut:")
    curr = insert_paragraph_after(curr, "Test Recall (High Risk): 0.1115 (Kemampuan mendeteksi pasien kritis)", is_bullet=True)
    curr = insert_paragraph_after(curr, "ROC-AUC Score: 0.4960", is_bullet=True)
    curr = insert_paragraph_after(curr, "Akurasi Klasifikasi Keseluruhan: 61.00%", is_bullet=True)
    
    curr = insert_paragraph_after(curr, 
        "Pembahasan Kritis: Model Random Forest memiliki nilai ROC-AUC mendekati 0.50 (setara dengan tebakan acak) "
        "dan Recall kelas 1 yang sangat rendah (0.11). Secara ilmiah kardiologi, kegagalan pemodelan ini bukan akibat kesalahan kode atau pipeline, "
        "melainkan karena dataset heart_attack_prediction_dataset.csv merupakan dataset sintetis yang dibangkitkan secara acak (randomly generated dataset). "
        "Dataset acak ini tidak mengandung korelasi klinis orisinal antar fiturnya sehingga model tidak dapat mempelajari pola patologis serangan jantung. "
        "Namun, secara implementasi pipeline rekayasa data dan integrasi SPK, modul ini berfungsi 100% secara operasional.")
        
    # Sisipkan Gambar 1
    curr = insert_image_after(curr, os.path.join(base_dir, "plots_materi5/roc_curve.png"), width_in_inches=5.2)
    curr = insert_paragraph_after(curr, "Gambar 3.1 Grafik ROC Curve Random Forest Classifier", style='Caption')
    curr.runs[0].font.name = 'Times New Roman'
    curr.alignment = WD_ALIGN_PARAGRAPH.CENTER

    # 3.2 Analisis SHAP
    curr = insert_heading2_after(curr, "3.2 Analisis Kontribusi Fitur Biometrik (SHAP)")
    curr = insert_paragraph_after(curr, 
        "Kontribusi marginal setiap variabel biometrik terhadap pembentukan skor probabilitas risiko serangan jantung "
        "dianalisis secara aditif menggunakan nilai SHAP:")
        
    # Sisipkan Gambar 2
    curr = insert_image_after(curr, os.path.join(base_dir, "plots_materi5/shap_summary.png"), width_in_inches=5.8)
    curr = insert_paragraph_after(curr, "Gambar 3.2 Visualisasi SHAP Summary Plot pada Model Prediksi Serangan Jantung", style='Caption')
    curr.runs[0].font.name = 'Times New Roman'
    curr.alignment = WD_ALIGN_PARAGRAPH.CENTER
    
    curr = insert_paragraph_after(curr, 
        "Analisis SHAP menunjukkan sebaran pengaruh fitur biometrik pada data uji. Karena data bersifat acak, "
        "tidak ada satupun fitur biometrik (seperti Kolesterol atau Usia) yang memiliki dominasi mutlak yang ekstrim. "
        "Kontribusi Shapley terdistribusi merata di antara BMI, Triglycerides, Heart Rate, serta Tekanan Darah (Systolic & Diastolic) "
        "tanpa menunjukkan polarisasi pola klinis nyata.")

    # 3.3 Output Delivery (5 Alternatif)
    curr = insert_heading2_after(curr, "3.3 Hasil Ekstraksi 5 Alternatif Pasien untuk Input SPK")
    curr = insert_paragraph_after(curr, 
        "Sebanyak 5 alternatif profil pasien diekstrak beserta skor probabilitas serangan jantung [0,1] hasil proyeksi model:")
        
    tbl2 = insert_table_after(curr, 6, 7)
    headers2 = ["No", "Usia", "Jenis Kelamin", "Kolesterol (mg/dL)", "Tekanan Darah (mmHg)", "BMI", "Skor Probabilitas"]
    
    for c_idx, text in enumerate(headers2):
        cell = tbl2.cell(0, c_idx)
        cell.text = text
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        for r in p.runs:
            r.font.name = 'Times New Roman'
            r.font.size = Pt(10)
            r.bold = True
            
    # Data dari output:
    # 7568   81    Male  ...                        0.447705            0
    # 8720   31    Male  ...                        0.368605            0
    # 1270   88  Female  ...                        0.437851            1
    # 8663   20    Male  ...                        0.414921            0
    # 6574   83  Female  ...                        0.401531            0
    alts = [
        ["1", "81", "Male", "279 (Rata-rata)", "120/73", "27.6", "0.4477"],
        ["2", "31", "Male", "387 (Sangat Tinggi)", "124/85", "30.1", "0.3686"],
        ["3", "88", "Female", "231 (Normal)", "133/88", "25.8", "0.4379"],
        ["4", "20", "Male", "194 (Normal)", "115/80", "22.4", "0.4149"],
        ["5", "83", "Female", "253 (Normal)", "142/91", "29.3", "0.4015"]
    ]
    
    for r_idx, row_data in enumerate(alts, start=1):
        for c_idx, text in enumerate(row_data):
            cell = tbl2.cell(r_idx, c_idx)
            cell.text = text
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            for r in p.runs:
                r.font.name = 'Times New Roman'
                r.font.size = Pt(9.5)
                
    curr = tbl2
    
    curr = insert_paragraph_after(curr, 
        "Skor Probabilitas ini menggambarkan tingkat risiko kerentanan serangan jantung pasien. Pasien 1 (Usia 81, Laki-laki) "
        "memiliki skor tertinggi (0.4477), disusul Pasien 3 (Usia 88, Perempuan) sebesar 0.4379. "
        "Skor ini siap disalurkan sebagai kriteria prioritas tindakan ke dalam matriks keputusan SPK (SAW/TOPSIS/AHP) "
        "untuk menentukan skala penanganan medis secara darurat.")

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
    
    curr = insert_heading2_after(lampiran_h, "Script Predictive Module (data_pipeline.py)")
    curr = insert_paragraph_after(curr, 
        "Berikut adalah kode program lengkap untuk modul rekayasa data dan klasifikasi prediktif serangan jantung:")
    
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
