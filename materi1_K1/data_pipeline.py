"""
Script: data_pipeline.py
Deskripsi: Pipeline Rekayasa Data (Ingestion, EDA, Preprocessing, Scaling, & Balancing)
Fokus: Mahasiswa 1 (Data Architect & Engineer)
Dataset: creditcard.csv (Kaggle Fraud Detection Dataset)
"""

import os
import pandas as pd
import numpy as np
import matplotlib.pyplot as plt
import seaborn as sns
from sklearn.model_selection import train_test_split
from sklearn.preprocessing import StandardScaler, RobustScaler
from imblearn.over_sampling import SMOTE

# Mengatur random seed untuk reproducibility
RANDOM_STATE = 42

def run_pipeline():
    # 1. DATA INGESTION & QUALITY CHECK
    print("==================================================")
    print("      STEP 1: DATA INGESTION & QUALITY CHECK     ")
    print("==================================================")
    
    base_dir = os.path.dirname(os.path.abspath(__file__))
    csv_path = os.path.join(base_dir, "../creditcard.csv")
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
        print("Kualitas Data: Tidak ditemukan missing values (Data Bersih).")
        
    # Cek Duplikasi Data
    duplicates = df.duplicated()
    num_duplicates = duplicates.sum()
    print(f"Jumlah baris terduplikasi ditemukan: {num_duplicates}")
    
    # Penanganan Duplikasi: Menghapus duplikat untuk mencegah bias saat evaluasi model
    df_cleaned = df.drop_duplicates()
    print(f"Dimensi data setelah penghapusan duplikasi: {df_cleaned.shape}")
    
    # 2. EXPLORATORY DATA ANALYSIS (EDA)
    print("\n==================================================")
    print("      STEP 2: EXPLORATORY DATA ANALYSIS (EDA)     ")
    print("==================================================")
    
    plots_dir = os.path.join(base_dir, "plots_materi1")
    os.makedirs(plots_dir, exist_ok=True)
    
    class_counts = df_cleaned['Class'].value_counts()
    class_percentages = df_cleaned['Class'].value_counts(normalize=True) * 100
    
    print("Distribusi Kelas (Kategori Fraud vs Non-Fraud):")
    print(f" - Non-Fraud (Class 0): {class_counts[0]} ({class_percentages[0]:.4f}%)")
    print(f" - Fraud (Class 1)    : {class_counts[1]} ({class_percentages[1]:.4f}%)")
    
    # Visualisasi Distribusi Kelas
    fig, ax = plt.subplots(1, 2, figsize=(14, 6))
    
    # Barplot
    sns.countplot(data=df_cleaned, x='Class', ax=ax[0], palette='viridis')
    ax[0].set_title('Jumlah Sampel per Kelas (Setelah Pembersihan)', fontsize=13, fontweight='bold')
    ax[0].set_xlabel('Kelas (0: Non-Fraud, 1: Fraud)', fontsize=11)
    ax[0].set_ylabel('Jumlah Sampel', fontsize=11)
    # Tambahkan angka di atas bar
    for p in ax[0].patches:
        ax[0].annotate(f'{int(p.get_height())}', (p.get_x() + p.get_width()/2., p.get_height()),
                    ha='center', va='center', xytext=(0, 10), textcoords='offset points', fontsize=10, fontweight='bold')
                    
    # Pie chart
    ax[1].pie(class_counts, labels=['Non-Fraud (Class 0)', 'Fraud (Class 1)'], autopct='%1.4f%%',
            startangle=90, colors=['#440154', '#fde725'], explode=[0, 0.2], 
            textprops={'fontsize': 11, 'weight': 'bold'})
    ax[1].set_title('Persentase Distribusi Kelas', fontsize=13, fontweight='bold')
    
    plt.tight_layout()
    plt.savefig(os.path.join(plots_dir, 'class_distribution.png'), dpi=300)
    plt.close()
    print(f"Visualisasi distribusi kelas berhasil disimpan di: {plots_dir}/class_distribution.png")
    
    # Heatmap Korelasi
    plt.figure(figsize=(14, 12))
    corr_matrix = df_cleaned.corr()
    sns.heatmap(corr_matrix, cmap='coolwarm', annot=False, fmt=".2f", linewidths=0.1)
    plt.title('Heatmap Korelasi Seluruh Atribut Dataset', fontsize=15, fontweight='bold')
    plt.tight_layout()
    plt.savefig(os.path.join(plots_dir, 'feature_correlation.png'), dpi=300)
    plt.close()
    print(f"Visualisasi korelasi fitur berhasil disimpan di: {plots_dir}/feature_correlation.png")
    
    # Korelasi spesifik dengan target 'Class'
    print("\nKorelasi Terkuat Fitur dengan Variabel Target (Class):")
    class_corr = corr_matrix['Class'].sort_values()
    print("10 Fitur dengan Korelasi Negatif Terkuat:")
    print(class_corr.head(10))
    print("\n10 Fitur dengan Korelasi Positif Terkuat (selain Class):")
    print(class_corr.tail(11).head(10))
    
    # 3. DATA PARTITIONING (STRATIFIED SAMPLING)
    print("\n==================================================")
    print("      STEP 3: DATA PARTITIONING (STRATIFIED)      ")
    print("==================================================")
    
    X = df_cleaned.drop(columns=['Class'])
    y = df_cleaned['Class']
    
    # Memisahkan data 80% train, 20% test menggunakan Stratified Sampling
    X_train, X_test, y_train, y_test = train_test_split(
        X, y, test_size=0.2, random_state=RANDOM_STATE, stratify=y
    )
    
    print(f"Dimensi Data Latih (Train Set): X_train: {X_train.shape}, y_train: {y_train.shape}")
    print(f"Dimensi Data Uji (Test Set)   : X_test: {X_test.shape}, y_test: {y_test.shape}")
    
    # Verifikasi representasi kelas pada train dan test set
    train_counts = y_train.value_counts()
    train_pct = y_train.value_counts(normalize=True) * 100
    test_counts = y_test.value_counts()
    test_pct = y_test.value_counts(normalize=True) * 100
    
    print("\nVerifikasi Stratifikasi:")
    print(f"Data Latih - Kelas 0: {train_counts[0]} ({train_pct[0]:.4f}%), Kelas 1: {train_counts[1]} ({train_pct[1]:.4f}%)")
    print(f"Data Uji   - Kelas 0: {test_counts[0]} ({test_pct[0]:.4f}%), Kelas 1: {test_counts[1]} ({test_pct[1]:.4f}%)")
    print("Rasio kelas terjaga dengan presisi tinggi di kedua subset data.")
    
    # 4. ADVANCED PREPROCESSING (SCALING)
    print("\n==================================================")
    print("      STEP 4: ADVANCED PREPROCESSING (SCALING)    ")
    print("==================================================")
    
    # Visualisasi perbandingan penskalaan pada kolom Amount (Original vs StandardScaler vs RobustScaler)
    amount_train = X_train[['Amount']].copy()
    robust_scaler = RobustScaler()
    standard_scaler = StandardScaler()
    
    amount_robust = robust_scaler.fit_transform(amount_train)
    amount_standard = standard_scaler.fit_transform(amount_train)
    
    fig, ax = plt.subplots(1, 3, figsize=(18, 5))
    
    # Asli
    sns.boxplot(data=amount_train, y='Amount', ax=ax[0], color='#440154')
    ax[0].set_title('Distribusi Amount Asli (Skala Log)', fontsize=12, fontweight='bold')
    ax[0].set_yscale('log')
    ax[0].set_ylabel('Nilai Transaksi ($)')
    
    # StandardScaler
    sns.boxplot(y=amount_standard.flatten(), ax=ax[1], color='#31688e')
    ax[1].set_title('Setelah StandardScaler (Skala Symlog)', fontsize=12, fontweight='bold')
    ax[1].set_yscale('symlog')
    ax[1].set_ylabel('Skala Standar')
    
    # RobustScaler
    sns.boxplot(y=amount_robust.flatten(), ax=ax[2], color='#fde725')
    ax[2].set_title('Setelah RobustScaler (Skala Symlog)', fontsize=12, fontweight='bold')
    ax[2].set_yscale('symlog')
    ax[2].set_ylabel('Skala Robust')
    
    plt.tight_layout()
    plt.savefig(os.path.join(plots_dir, 'amount_scaling_comparison.png'), dpi=300)
    plt.close()
    print(f"Visualisasi perbandingan scaling Amount disimpan di: {plots_dir}/amount_scaling_comparison.png")
    
    # Penerapan Skala secara Nyata (Fit hanya di Train, Transform di Train dan Test)
    # StandardScaler digunakan untuk 'Time', RobustScaler digunakan untuk 'Amount'
    scaler_time = StandardScaler()
    scaler_amount = RobustScaler()
    
    X_train_scaled = X_train.copy()
    X_test_scaled = X_test.copy()
    
    X_train_scaled['Time'] = scaler_time.fit_transform(X_train[['Time']])
    X_train_scaled['Amount'] = scaler_amount.fit_transform(X_train[['Amount']])
    
    X_test_scaled['Time'] = scaler_time.transform(X_test[['Time']])
    X_test_scaled['Amount'] = scaler_amount.transform(X_test[['Amount']])
    
    print("Penskalaan Atribut Selesai:")
    print(f" - Rata-rata fitur 'Time' data latih setelah scaling: {X_train_scaled['Time'].mean():.4f} (Harus dekat 0)")
    print(f" - Standar deviasi 'Time' data latih setelah scaling: {X_train_scaled['Time'].std():.4f} (Harus dekat 1)")
    print(f" - Median fitur 'Amount' data latih setelah scaling   : {np.median(X_train_scaled['Amount']):.4f} (Harus dekat 0)")
    
    # 5. SCIENTIFIC BALANCING (SMOTE)
    print("\n==================================================")
    print("      STEP 5: SCIENTIFIC BALANCING (SMOTE)        ")
    print("==================================================")
    
    print(f"Distribusi kelas sebelum balancing (Train):")
    print(f" - Kelas 0: {y_train.value_counts()[0]}")
    print(f" - Kelas 1: {y_train.value_counts()[1]}")
    
    # SMOTE diaplikasikan HANYA pada X_train dan y_train
    smote = SMOTE(random_state=RANDOM_STATE)
    X_train_resampled, y_train_resampled = smote.fit_resample(X_train_scaled, y_train)
    
    print(f"\nDistribusi kelas setelah balancing (Train Resampled):")
    print(f" - Kelas 0: {y_train_resampled.value_counts()[0]}")
    print(f" - Kelas 1: {y_train_resampled.value_counts()[1]}")
    print(f"Ukuran X_train setelah SMOTE: {X_train_resampled.shape}")
    
    # Verifikasi data uji tidak disentuh oleh SMOTE (Mencegah Data Leakage)
    print(f"\nVerifikasi Data Uji (Test Set) Tetap Asli & Imbalanced:")
    print(f" - Kelas 0: {y_test.value_counts()[0]}")
    print(f" - Kelas 1: {y_test.value_counts()[1]}")
    
    # Visualisasi Sebelum vs Sesudah SMOTE
    fig, ax = plt.subplots(1, 2, figsize=(14, 6))
    
    sns.countplot(x=y_train, ax=ax[0], palette='viridis')
    ax[0].set_title('Distribusi Kelas Sebelum SMOTE (Data Latih)', fontsize=13, fontweight='bold')
    ax[0].set_xlabel('Kelas', fontsize=11)
    ax[0].set_ylabel('Jumlah Sampel', fontsize=11)
    for p in ax[0].patches:
        ax[0].annotate(f'{int(p.get_height())}', (p.get_x() + p.get_width()/2., p.get_height()),
                    ha='center', va='center', xytext=(0, 10), textcoords='offset points', fontsize=10, fontweight='bold')
                    
    sns.countplot(x=y_train_resampled, ax=ax[1], palette='viridis')
    ax[1].set_title('Distribusi Kelas Setelah SMOTE (Data Latih)', fontsize=13, fontweight='bold')
    ax[1].set_xlabel('Kelas', fontsize=11)
    ax[1].set_ylabel('Jumlah Sampel', fontsize=11)
    for p in ax[1].patches:
        ax[1].annotate(f'{int(p.get_height())}', (p.get_x() + p.get_width()/2., p.get_height()),
                    ha='center', va='center', xytext=(0, 10), textcoords='offset points', fontsize=10, fontweight='bold')
                    
    plt.tight_layout()
    plt.savefig(os.path.join(plots_dir, 'balancing_comparison.png'), dpi=300)
    plt.close()
    print(f"Visualisasi balancing disimpan di: {plots_dir}/balancing_comparison.png")
    
    print("\n--- Pipeline rekayasa data selesai dan sukses! ---")

if __name__ == "__main__":
    run_pipeline()
