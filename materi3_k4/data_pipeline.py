"""
Script: data_pipeline.py
Deskripsi: Pipeline Rekayasa Data Deret Waktu (Time Construction, Imputasi, ADF Test, Lag Features)
Fokus: Mahasiswa 1 (Data Architect & Engineer)
Dataset: air_quality_historical.csv (Beijing Air Quality Time Series)
"""

import os
import pandas as pd
import numpy as np
import matplotlib.pyplot as plt
import seaborn as sns
from statsmodels.tsa.stattools import adfuller
from statsmodels.graphics.tsaplots import plot_acf, plot_pacf

def run_pipeline():
    print("==================================================")
    # 1. TIME CONSTRUCTION
    print("      STEP 1: TIME CONSTRUCTION & INDEXING        ")
    print("==================================================")
    
    base_dir = os.path.dirname(os.path.abspath(__file__))
    csv_path = os.path.join(base_dir, "air_quality_historical.csv")
    if not os.path.exists(csv_path):
        raise FileNotFoundError(f"Dataset tidak ditemukan di path: {csv_path}")
        
    df = pd.read_csv(csv_path)
    print(f"Dataset berhasil dimuat. Dimensi data mentah: {df.shape}")
    print("Kolom asli:", list(df.columns))
    
    # Konversi parsing date untuk ekstraksi
    df['date_parsed'] = pd.to_datetime(df['date'])
    
    # Dekonstruksi kolom
    df['year'] = df['date_parsed'].dt.year
    df['month'] = df['date_parsed'].dt.month
    df['day'] = df['date_parsed'].dt.day
    df['hour'] = 0  # data harian diasumsikan jam 00:00
    print("Berhasil mendekomposisi date menjadi kolom: year, month, day, dan hour.")
    
    # Kombinasikan kembali untuk membentuk DateTime index yang valid
    df['DateTime'] = pd.to_datetime(df[['year', 'month', 'day', 'hour']])
    df.set_index('DateTime', inplace=True)
    df.drop(columns=['date', 'date_parsed', 'year', 'month', 'day', 'hour'], inplace=True)
    print("DateTime Index berhasil dibangun dan diset sebagai index utama.")
    print(df.head(2))
    
    # 2. MISSING VALUE MANAGEMENT
    print("\n==================================================")
    print("        STEP 2: MISSING VALUE MANAGEMENT          ")
    print("==================================================")
    
    # Deteksi missing value awal
    print("Jumlah missing values per kolom sebelum imputasi:")
    print(df.isnull().sum())
    
    # Implementasi Imputasi Linier dengan limit_direction='both'
    # 'both' memastikan baris awal terimputasi secara backward dari observasi pertama yang valid
    df_imputed = df.copy()
    cols_to_impute = list(df.columns)
    df_imputed[cols_to_impute] = df_imputed[cols_to_impute].interpolate(method='linear', limit_direction='both')
    
    print("\nJumlah missing values per kolom setelah imputasi:")
    print(df_imputed.isnull().sum())
    
    # Plotting efek imputasi
    plots_dir = os.path.join(base_dir, "plots_materi3")
    os.makedirs(plots_dir, exist_ok=True)
    
    plt.figure(figsize=(12, 5))
    plt.plot(df.index[:40], df['pm2_5'][:40], label='Data Asli (Ada Sensor Terputus)', marker='o', linestyle='', color='red', markersize=8)
    plt.plot(df_imputed.index[:40], df_imputed['pm2_5'][:40], label='Setelah Imputasi (Linear Interpolation)', linestyle='-', color='blue', alpha=0.6)
    plt.title('Perbandingan Imputasi Linier Sensor Terputus (Awal Dataset)', fontsize=12, fontweight='bold')
    plt.xlabel('DateTime')
    plt.ylabel('PM2.5 (µg/m³)')
    plt.legend()
    plt.grid(True, linestyle='--', alpha=0.5)
    plt.tight_layout()
    plt.savefig(os.path.join(plots_dir, 'imputation_effect.png'), dpi=300)
    plt.close()
    print(f"Visualisasi efektivitas imputasi disimpan di: {plots_dir}/imputation_effect.png")

    # 3. STATIONARITY AUDIT (ADF TEST)
    print("\n==================================================")
    print("           STEP 3: STATIONARITY AUDIT             ")
    print("==================================================")
    
    # Uji ADF pada PM2.5
    target_series = df_imputed['pm2_5']
    adf_result = adfuller(target_series)
    
    print("Hasil Uji Augmented Dickey-Fuller (ADF) pada PM2.5:")
    print(f" - ADF Statistic : {adf_result[0]:.4f}")
    print(f" - p-value       : {adf_result[1]:.6f}")
    print(" - Critical Values:")
    for key, value in adf_result[4].items():
        print(f"     {key}: {value:.4f}")
        
    is_stationary = adf_result[1] < 0.05
    print(f" - Kesimpulan    : Seri data bersifat {'STASIONER' if is_stationary else 'TIDAK STASIONER'} (pada alpha = 0.05)")

    # 4. FEATURE ENGINEERING
    print("\n==================================================")
    print("           STEP 4: FEATURE ENGINEERING            ")
    print("==================================================")
    
    # Membuat Lag Features untuk PM2.5
    for lag in [1, 2, 3, 7]:
        df_imputed[f'pm2_5_lag_{lag}'] = df_imputed['pm2_5'].shift(lag)
        
    # Menyiapkan Exogenous (uv_index) dan Lag-nya
    for lag in [1, 2]:
        df_imputed[f'uv_index_lag_{lag}'] = df_imputed['uv_index'].shift(lag)
        
    print("Fitur Lag baru berhasil diciptakan:")
    lag_cols = [c for c in df_imputed.columns if 'lag' in c]
    print(lag_cols)
    print(df_imputed[['pm2_5', 'pm2_5_lag_1', 'uv_index', 'uv_index_lag_1']].head(8))

    # 5. AUTOCORRELATION ANALYSIS
    print("\n==================================================")
    print("         STEP 5: AUTOCORRELATION ANALYSIS         ")
    print("==================================================")
    
    # Plotting ACF & PACF
    fig, ax = plt.subplots(1, 2, figsize=(16, 6))
    plot_acf(target_series, lags=30, ax=ax[0], color='#440154')
    ax[0].set_title('Autocorrelation Function (ACF) - PM2.5', fontsize=12, fontweight='bold')
    ax[0].set_xlabel('Lags')
    ax[0].set_ylabel('Korelasi')
    
    plot_pacf(target_series, lags=30, ax=ax[1], color='#21918c')
    ax[1].set_title('Partial Autocorrelation Function (PACF) - PM2.5', fontsize=12, fontweight='bold')
    ax[1].set_xlabel('Lags')
    ax[1].set_ylabel('Korelasi Parsial')
    
    plt.tight_layout()
    plt.savefig(os.path.join(plots_dir, 'acf_pacf.png'), dpi=300)
    plt.close()
    print(f"Visualisasi grafis ACF & PACF disimpan di: {plots_dir}/acf_pacf.png")
    
    # Plotting Tren Target
    plt.figure(figsize=(14, 6))
    plt.plot(df_imputed.index, df_imputed['pm2_5'], color='#31688e', linewidth=1.5)
    plt.title('Tren Konsentrasi PM2.5 di Beijing (Agustus 2022 - Februari 2026)', fontsize=14, fontweight='bold')
    plt.xlabel('DateTime')
    plt.ylabel('PM2.5 (µg/m³)')
    plt.grid(True, linestyle='--', alpha=0.5)
    plt.tight_layout()
    plt.savefig(os.path.join(plots_dir, 'pm2_5_trend.png'), dpi=300)
    plt.close()
    print(f"Visualisasi tren polusi disimpan di: {plots_dir}/pm2_5_trend.png")
    
    # Heatmap Korelasi Fitur Lag
    plt.figure(figsize=(10, 8))
    corr_cols = ['pm2_5', 'pm10', 'uv_index', 'pm2_5_lag_1', 'pm2_5_lag_2', 'pm2_5_lag_3', 'uv_index_lag_1']
    corr_matrix = df_imputed[corr_cols].corr()
    sns.heatmap(corr_matrix, annot=True, cmap='coolwarm', fmt=".2f", linewidths=0.5)
    plt.title('Matriks Korelasi Fitur Lag dan Variabel Exogenous', fontsize=13, fontweight='bold')
    plt.tight_layout()
    plt.savefig(os.path.join(plots_dir, 'feature_correlation.png'), dpi=300)
    plt.close()
    print(f"Visualisasi heatmap korelasi disimpan di: {plots_dir}/feature_correlation.png")
    
    print("\n--- Pipeline rekayasa data deret waktu selesai dan sukses! ---")

if __name__ == "__main__":
    run_pipeline()
