"""
Script: data_pipeline.py
Deskripsi: Pipeline Rekayasa Data (Ingestion, Encoding, Outlier Handling, & Scaling)
Fokus: Mahasiswa 1 (Data Architect & Engineer)
Dataset: insurance.csv (Medical Cost Personal Datasets)
"""

import os
import pandas as pd
import numpy as np
import matplotlib.pyplot as plt
import seaborn as sns
from sklearn.model_selection import train_test_split
from sklearn.preprocessing import StandardScaler

# Mengatur random seed untuk reproducibility
RANDOM_STATE = 42

def run_pipeline():
    print("==================================================")
    # 1. DATA INGESTION & QUALITY CHECK
    print("      STEP 1: DATA INGESTION & QUALITY CHECK     ")
    print("==================================================")
    
    base_dir = os.path.dirname(os.path.abspath(__file__))
    csv_path = os.path.join(base_dir, "insurance.csv")
    if not os.path.exists(csv_path):
        raise FileNotFoundError(f"Dataset tidak ditemukan di path: {csv_path}")
        
    df = pd.read_csv(csv_path)
    print(f"Dataset berhasil dimuat. Dimensi data mentah: {df.shape}")
    
    # Cek Missing Values
    missing_vals = df.isnull().sum()
    total_missing = missing_vals.sum()
    print(f"Total missing values: {total_missing}")
    if total_missing > 0:
        print("Detail missing values per kolom:")
        print(missing_vals[missing_vals > 0])
    else:
        print("Kualitas Data: Tidak ditemukan missing values (Data Lengkap).")
        
    # Cek Duplikasi Data
    duplicates = df.duplicated()
    num_duplicates = duplicates.sum()
    print(f"Jumlah baris terduplikasi ditemukan: {num_duplicates}")
    
    # Penanganan Duplikasi: Menghapus duplikat
    df_cleaned = df.drop_duplicates()
    print(f"Dimensi data setelah penghapusan duplikasi: {df_cleaned.shape}")
    
    # 2. FEATURE ENCODING
    print("\n==================================================")
    print("           STEP 2: FEATURE ENCODING               ")
    print("==================================================")
    
    df_encoded = df_cleaned.copy()
    
    # Binary Label Encoding (untuk sex dan smoker)
    # female = 0, male = 1
    # no = 0, yes = 1
    df_encoded['sex'] = df_encoded['sex'].map({'female': 0, 'male': 1})
    df_encoded['smoker'] = df_encoded['smoker'].map({'no': 0, 'yes': 1})
    
    # One-Hot Encoding (untuk region)
    df_encoded = pd.get_dummies(df_encoded, columns=['region'], dtype=int)
    
    print("Hasil encoding variabel kategori:")
    print(f" - Atribut biner 'sex': [female=0, male=1]")
    print(f" - Atribut biner 'smoker': [no=0, yes=1]")
    print(f" - Atribut nominal 'region' ter-One-Hot menjadi: {list(df_encoded.columns[-4:])}")
    print(df_encoded.head(3))
    
    # 3. OUTLIER MANAGEMENT
    print("\n==================================================")
    print("          STEP 3: OUTLIER MANAGEMENT              ")
    print("==================================================")
    
    plots_dir = os.path.join(base_dir, "plots_materi2")
    os.makedirs(plots_dir, exist_ok=True)
    
    # Visualisasi Sebelum Penanganan Outlier
    fig, ax = plt.subplots(1, 2, figsize=(12, 5))
    sns.boxplot(data=df_cleaned, y='bmi', ax=ax[0], color='#31688e')
    ax[0].set_title('Distribusi BMI Sebelum Penanganan', fontsize=11, fontweight='bold')
    ax[0].set_ylabel('BMI')
    
    sns.boxplot(data=df_cleaned, y='charges', ax=ax[1], color='#440154')
    ax[1].set_title('Distribusi Charges Sebelum Penanganan', fontsize=11, fontweight='bold')
    ax[1].set_ylabel('Biaya Kesehatan ($)')
    plt.tight_layout()
    plt.savefig(os.path.join(plots_dir, 'outliers_before.png'), dpi=300)
    plt.close()
    print(f"Visualisasi outliers sebelum penanganan disimpan di: {plots_dir}/outliers_before.png")
    
    # A. Capping BMI menggunakan IQR
    q1_bmi = df_encoded['bmi'].quantile(0.25)
    q3_bmi = df_encoded['bmi'].quantile(0.75)
    iqr_bmi = q3_bmi - q1_bmi
    upper_bmi = q3_bmi + 1.5 * iqr_bmi
    lower_bmi = q1_bmi - 1.5 * iqr_bmi
    
    num_outliers_bmi = ((df_encoded['bmi'] < lower_bmi) | (df_encoded['bmi'] > upper_bmi)).sum()
    print(f"Deteksi Outlier BMI (Batas: [{lower_bmi:.2f}, {upper_bmi:.2f}]):")
    print(f" - Jumlah outlier BMI: {num_outliers_bmi} sampel ({num_outliers_bmi/len(df_encoded)*100:.2f}%)")
    
    df_processed = df_encoded.copy()
    # Terapkan capping (pembatasan nilai ekstrim)
    df_processed['bmi'] = np.clip(df_processed['bmi'], lower_bmi, upper_bmi)
    print("Capping selesai diterapkan pada variabel 'bmi'.")
    
    # B. Log Transformation untuk Target Charges
    # Deteksi outlier charges sebelum transformasi
    q1_chg = df_encoded['charges'].quantile(0.25)
    q3_chg = df_encoded['charges'].quantile(0.75)
    iqr_chg = q3_chg - q1_chg
    upper_chg = q3_chg + 1.5 * iqr_chg
    num_outliers_chg = (df_encoded['charges'] > upper_chg).sum()
    
    print(f"Deteksi Outlier Charges sebelum Log-Transform (Batas atas: {upper_chg:.2f}):")
    print(f" - Jumlah outlier Charges: {num_outliers_chg} sampel ({num_outliers_chg/len(df_encoded)*100:.2f}%)")
    
    # Menyimpan nilai raw charges untuk analisis korelasi
    df_processed['charges_raw'] = df_processed['charges']
    # Log Transformation
    df_processed['charges'] = np.log(df_processed['charges'])
    
    # Deteksi outlier charges SETELAH transformasi
    q1_log = df_processed['charges'].quantile(0.25)
    q3_log = df_processed['charges'].quantile(0.75)
    iqr_log = q3_log - q1_log
    lower_log = q1_log - 1.5 * iqr_log
    upper_log = q3_log + 1.5 * iqr_log
    num_outliers_log = ((df_processed['charges'] < lower_log) | (df_processed['charges'] > upper_log)).sum()
    
    print(f"Deteksi Outlier Charges setelah Log-Transform (Batas: [{lower_log:.2f}, {upper_log:.2f}]):")
    print(f" - Jumlah outlier Log(Charges): {num_outliers_log} sampel ({num_outliers_log/len(df_processed)*100:.2f}%)")
    
    # Visualisasi Setelah Penanganan Outlier
    fig, ax = plt.subplots(1, 2, figsize=(12, 5))
    sns.boxplot(data=df_processed, y='bmi', ax=ax[0], color='#21918c')
    ax[0].set_title('Distribusi BMI Setelah Capping Outlier', fontsize=11, fontweight='bold')
    ax[0].set_ylabel('BMI (Capped)')
    
    sns.boxplot(data=df_processed, y='charges', ax=ax[1], color='#fde725')
    ax[1].set_title('Distribusi Log(Charges) Setelah Transformasi', fontsize=11, fontweight='bold')
    ax[1].set_ylabel('Log(Biaya Kesehatan)')
    plt.tight_layout()
    plt.savefig(os.path.join(plots_dir, 'outliers_after.png'), dpi=300)
    plt.close()
    print(f"Visualisasi outliers setelah penanganan disimpan di: {plots_dir}/outliers_after.png")
    
    # 4. CORRELATION ANALYSIS
    print("\n==================================================")
    print("          STEP 4: CORRELATION ANALYSIS            ")
    print("==================================================")
    
    # Visualisasi Hubungan Gaya Hidup (BMI & Merokok) terhadap Biaya Kesehatan
    plt.figure(figsize=(10, 6))
    sns.scatterplot(data=df_cleaned, x='bmi', y='charges', hue='smoker', palette='viridis', alpha=0.8)
    plt.title('Hubungan BMI dan Biaya Kesehatan berdasarkan Status Merokok', fontsize=13, fontweight='bold')
    plt.xlabel('BMI', fontsize=11)
    plt.ylabel('Biaya Kesehatan ($)', fontsize=11)
    plt.legend(title='Merokok (Smoker)')
    plt.tight_layout()
    plt.savefig(os.path.join(plots_dir, 'lifestyle_impact.png'), dpi=300)
    plt.close()
    print(f"Visualisasi pengaruh gaya hidup disimpan di: {plots_dir}/lifestyle_impact.png")
    
    # Matriks Korelasi (Heatmap)
    plt.figure(figsize=(11, 9))
    corr_matrix = df_processed.drop(columns=['charges_raw']).corr()
    sns.heatmap(corr_matrix, annot=True, cmap='coolwarm', fmt=".2f", linewidths=0.5)
    plt.title('Matriks Korelasi Variabel (Setelah Prapemrosesan & Encoding)', fontsize=13, fontweight='bold')
    plt.tight_layout()
    plt.savefig(os.path.join(plots_dir, 'correlation_heatmap.png'), dpi=300)
    plt.close()
    print(f"Visualisasi heatmap korelasi disimpan di: {plots_dir}/correlation_heatmap.png")
    
    # Tampilkan korelasi terkuat dengan Charges
    print("\nKorelasi Variabel dengan Nilai Log(Charges):")
    print(corr_matrix['charges'].sort_values(ascending=False))

    # 5. DATA PARTITIONING & TRANSFORMATION (SCALING)
    print("\n==================================================")
    print("   STEP 5: DATA PARTITIONING & TRANSFORMATION     ")
    print("==================================================")
    
    # Memisahkan fitur dan target (charges_raw dibuang)
    X = df_processed.drop(columns=['charges', 'charges_raw'])
    y = df_processed['charges']
    
    # Pembagian 80-20, Stratified berdasarkan status smoker
    X_train, X_test, y_train, y_test = train_test_split(
        X, y, test_size=0.2, random_state=RANDOM_STATE, stratify=X['smoker']
    )
    
    print(f"Dimensi Data Latih (Train Set): X_train: {X_train.shape}, y_train: {y_train.shape}")
    print(f"Dimensi Data Uji (Test Set)   : X_test: {X_test.shape}, y_test: {y_test.shape}")
    
    # Standard Scaling pada fitur numerik: age, bmi, children
    scaler = StandardScaler()
    X_train_scaled = X_train.copy()
    X_test_scaled = X_test.copy()
    
    num_cols = ['age', 'bmi', 'children']
    X_train_scaled[num_cols] = scaler.fit_transform(X_train[num_cols])
    X_test_scaled[num_cols] = scaler.transform(X_test[num_cols])
    
    print("\nStatistik Fitur Numerik Terstandarisasi (Data Latih):")
    print(X_train_scaled[num_cols].describe())
    
    print("\n--- Pipeline rekayasa data selesai dan sukses! ---")

if __name__ == "__main__":
    run_pipeline()
