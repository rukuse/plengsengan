# Repositori Rekayasa Data & Pemodelan Prediktif (Plengsengan)

Repositori ini berisi seluruh tugas dan modul rekayasa data (*data engineering*) serta pemodelan prediktif untuk 5 Materi utama:
1. **Materi 1 (Credit Card Fraud Detection)**: Klasifikasi deteksi fraud kartu kredit dengan penskalaan `RobustScaler` dan penyeimbangan ilmiah `SMOTE` pada data latih.
2. **Materi 2 (Insurance Cost Estimation)**: Estimasi biaya medis menggunakan encoding kategorikal (Label & One-Hot), penanganan pencilan (capping BMI & log-transform target `charges`), serta standardisasi skala.
3. **Materi 3 (Beijing Air Quality Time Series)**: Prediksi runtun waktu indeks PM2.5 menggunakan dekonstruksi index DateTime, imputasi linier sensor terputus, audit stasioneritas Augmented Dickey-Fuller (ADF), dan rekayasa *lag features*.
4. **Materi 4 (E-Commerce Customer Clustering)**: Segmentasi pelanggan berbasis relasi gabung (*inner join*) database e-commerce, rekayasa metrik RFM (Recency, Frequency, Monetary), pembersihan pencilan centroid, standardisasi, dan optimasi klastering menggunakan metode Elbow.
5. **Materi 5 (Heart Attack Risk Prediction SPK)**: Pembangunan modul prediksi kardiologi berbasis biometrik pasien untuk disalurkan ke Sistem Pendukung Keputusan (SPK) medis, lengkap dengan visualisasi performa dan analisis atribusi fitur SHAP.

---

## Struktur Direktori Repositori

```text
plengsengan/
│
├── .gitignore                      # Mengabaikan dataset raksasa (creditcard.csv) & temporary lock files
├── TEMPLATE LAPORAN (1).docx       # Template master laporan akademik (.docx)
├── creditcard.csv                  # Dataset Fraud Kartu Kredit (Materi 1 - Diabaikan dari push)
│
├── materi1_K1/                     # Materi 1: Klasifikasi Imbalanced Data
│   ├── data_pipeline.py            # Pipeline ingestion, scaling (Robust), train-only SMOTE, & partitioning
│   ├── generate_report.py          # Generator otomatis Laporan_Data_Engineer_Materi1.docx
│   ├── Laporan_Data_Engineer_Materi1.docx  # Laporan akhir terisi lengkap untuk Materi 1
│   └── plots_materi1/              # Folder keluaran plot analisis Materi 1
│
├── materi2_K2/                     # Materi 2: Regresi Linear Asuransi Kesehatan
│   ├── insurance.csv               # Dataset asuransi kesehatan
│   ├── data_pipeline.py            # Pipeline encoding, capping outlier BMI, log-transform charges, & scaling
│   ├── generate_report.py          # Generator otomatis Laporan_Data_Engineer_Materi2.docx
│   ├── Laporan_Data_Engineer_Materi2.docx  # Laporan akhir terisi lengkap untuk Materi 2
│   └── plots_materi2/              # Folder keluaran plot analisis Materi 2
│
├── materi3_k4/                     # Materi 3: Estimasi Runtun Waktu Kualitas Udara
│   ├── air_quality_historical.csv  # Dataset kualitas udara Beijing
│   ├── city_info.csv               # Informasi koordinat & populasi kota
│   ├── data_dictionary.csv         # Kamus kolom data
│   ├── README.md                   # Deskripsi dataset kualitas udara Beijing
│   ├── data_pipeline.py            # Pipeline DateTime indexing, imputasi linear, ADF test, & lag features
│   ├── generate_report.py          # Generator otomatis Laporan_Data_Engineer_Materi3.docx
│   ├── Laporan_Data_Engineer_Materi3.docx  # Laporan akhir terisi lengkap untuk Materi 3
│   └── plots_materi3/              # Folder keluaran plot analisis Materi 3
│
├── materi4_K1/                     # Materi 4: Segmentasi Pelanggan E-Commerce (K-Means)
│   ├── olist_customers_dataset.csv # Dataset identitas pelanggan Olist
│   ├── data_pipeline.py            # Pipeline merging relasional, RFM engineering, filtering outlier, & Elbow K-Means
│   ├── generate_report.py          # Generator otomatis Laporan_Data_Engineer_Materi4.docx
│   ├── Laporan_Data_Engineer_Materi4.docx  # Laporan akhir terisi lengkap untuk Materi 4
│   └── plots_materi4/              # Folder keluaran plot analisis Materi 4
│
└── materi5_k5/                     # Materi 5: Sistem Pendukung Keputusan (SPK) Kardiologi
    ├── heart_attack_prediction_dataset.csv  # Dataset risiko serangan jantung
    ├── spk_alternatives.csv        # Ekspor skor probabilitas 5 pasien terpilih untuk input SPK
    ├── data_pipeline.py            # Pipeline BP parsing, scaling, RF training, Recall/AUC, SHAP, & alternatives
    ├── generate_report.py          # Generator otomatis Laporan_Data_Engineer_Materi5.docx
    ├── Laporan_Data_Engineer_Materi5.docx  # Laporan akhir terisi lengkap untuk Materi 5
    └── plots_materi5/              # Folder keluaran plot analisis Materi 5
```

---

## Aturan Utama Rekayasa Data (Rules)

Setiap script rekayasa data dalam repositori ini wajib menaati aturan pemrosesan ilmiah berikut:

1. **Pencegahan Data Leakage (Kebocoran Data)**:
   - Proses pencocokan penskalaan (`fit`) pada `StandardScaler`, `RobustScaler`, atau `MinMaxScaler` **hanya diperbolehkan pada training set (data latih)**. Proses `transform` kemudian diterapkan pada training set dan test set secara terpisah.
   - Penskalaan atau penyeimbangan data sintetis (SMOTE / ADASYN) **hanya dilakukan pada data latih**. Data uji harus dibiarkan orisinal untuk menjamin evaluasi performa model yang jujur dan valid di dunia nyata.

2. **Penanganan Outlier Berbasis Variabel**:
   - Jika outlier terdapat pada variabel prediktor (fitur input seperti BMI), penanganan dilakukan menggunakan **Capping/Winsorization** (batas IQR 1.5) guna melindungi model dari titik leverage tinggi tanpa membuang baris data.
   - Jika outlier terdapat pada variabel target kontinu (seperti `charges`) yang mewakili sub-populasi nyata (misal: perokok), penanganan dilakukan menggunakan **Log Transformation** guna mereduksi skewness dan menormalkan sebaran residual tanpa merusak data penting.

3. **Penyeimbangan Deret Waktu (Time Series)**:
   - Data runtun waktu harus diset dengan indeks `DateTime` yang terurut.
   - Missing values pada sensor deret waktu ditangani menggunakan **Linear Interpolation** lokal yang dipadu dengan parameter `limit_direction='both'` untuk menjamin pengisian di celah awal dataset.
   - Uji stasioneritas **Augmented Dickey-Fuller (ADF)** wajib dijalankan untuk membuktikan stasioneritas data target sebelum pembentukan fitur lag agar terhindar dari regresi palsu (*spurious regression*).

4. **Klastering & Jarak**:
   - Penskalaan fitur numerik wajib diaplikasikan sebelum algoritma berbasis jarak (K-Means) untuk menyetarakan kontribusi tiap variabel.
   - Pembersihan pencilan ekstrim di atas persentil 99% harus dilakukan untuk melindungi koordinat pusat massa (*centroid*) klaster dari pengaruh skewness ekstrim.

---

## Panduan Menjalankan Script

Untuk setiap folder materi (`materi1_K1` s.d `materi5_k5`), Anda dapat mengeksekusi pipeline rekayasa data dan generator laporan dengan langkah berikut di terminal Anda:

1. **Jalankan Pipeline Data**:
   ```bash
   cd materiX_XX
   python data_pipeline.py
   ```
   *Langkah ini akan memproses dataset lokal, mencetak analisis statistik di terminal, dan menyimpan gambar plot visualisasi ke folder plots masing-masing.*

2. **Jalankan Pembuat Laporan (.docx)**:
   ```bash
   python generate_report.py
   ```
   *Langkah ini akan memuat template, mengompilasi analisis statistik secara dinamis, menyematkan gambar plot, menyisipkan tabel sintesis jurnal, menyisipkan kode program di lampiran, dan menyimpan laporan akhir berformat Microsoft Word.*
