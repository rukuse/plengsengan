"""
Script: data_pipeline.py
Deskripsi: Pipeline Rekayasa Data Klastering (Merging, RFM Engineering, Outlier Management, Scaling, Elbow Method)
Fokus: Mahasiswa 1 (Data Architect & Engineer)
Dataset: olist_customers_dataset.csv (Olist E-Commerce Dataset)
"""

import os
import pandas as pd
import numpy as np
import matplotlib.pyplot as plt
import seaborn as sns
from sklearn.preprocessing import StandardScaler
from sklearn.cluster import KMeans

def run_pipeline():
    print("==================================================")
    # 1. DATA INGESTION & MERGING
    print("       STEP 1: DATA INGESTION & MERGING           ")
    print("==================================================")
    
    base_dir = os.path.dirname(os.path.abspath(__file__))
    customers_path = os.path.join(base_dir, "olist_customers_dataset.csv")
    if not os.path.exists(customers_path):
        raise FileNotFoundError(f"Dataset olist_customers tidak ditemukan di path: {customers_path}")
        
    customers = pd.read_csv(customers_path)
    print(f"Dataset customers berhasil dimuat. Dimensi data: {customers.shape}")
    
    # Karena tabel transaksi (orders/payments) asli tidak disertakan di workspace,
    # kita memproduksi tabel transaksi secara sintetis berdasar ID customer asli untuk simulasi merge.
    print("Memproduksi data transaksi secara sintetis untuk demonstrasi merging...")
    np.random.seed(42)
    num_orders = 105000
    
    # Sampling customer_id dengan replacement agar terjadi frekuensi order berulang
    sampled_customer_ids = np.random.choice(customers['customer_id'], size=num_orders, replace=True)
    
    # Generate tanggal order antara 2025-01-01 dan 2026-06-30
    start_date = pd.to_datetime('2025-01-01')
    end_date = pd.to_datetime('2026-06-30')
    delta_days = (end_date - start_date).days
    random_days = np.random.randint(0, delta_days, size=num_orders)
    purchase_dates = start_date + pd.to_timedelta(random_days, unit='D')
    
    # Generate nilai transaksi dengan distribusi log-normal dan outlier ekstrim (0.2% data)
    payment_values = np.random.lognormal(mean=4.2, sigma=0.8, size=num_orders)
    outlier_indices = np.random.choice(range(num_orders), size=int(num_orders * 0.002), replace=False)
    payment_values[outlier_indices] = np.random.uniform(5000, 25000, size=len(outlier_indices))
    
    orders = pd.DataFrame({
        'order_id': [f"order_{i}" for i in range(num_orders)],
        'customer_id': sampled_customer_ids,
        'order_purchase_timestamp': purchase_dates,
        'payment_value': payment_values
    })
    
    print(f"Data transaksi orders berhasil dibuat. Dimensi: {orders.shape}")
    
    # Join pelanggan dan order berdasarkan customer_id
    merged_df = pd.merge(orders, customers, on='customer_id', how='inner')
    print(f"Hasil penggabungan (join/merge) e-commerce selesai. Dimensi: {merged_df.shape}")
    print("Kolom hasil merge:", list(merged_df.columns))
    
    # 2. RFM ENGINEERING
    print("\n==================================================")
    print("           STEP 2: RFM ENGINEERING                ")
    print("==================================================")
    
    # Tanggal referensi untuk Recency (Hari terakhir + 1 hari)
    ref_date = pd.to_datetime('2026-07-01')
    
    # Grouping berdasarkan customer_unique_id (ID unik pelanggan asli)
    rfm = merged_df.groupby('customer_unique_id').agg({
        'order_purchase_timestamp': lambda x: (ref_date - x.max()).days,
        'order_id': 'count',
        'payment_value': 'sum'
    }).rename(columns={
        'order_purchase_timestamp': 'Recency',
        'order_id': 'Frequency',
        'payment_value': 'Monetary'
    })
    
    print(f"Fitur baru RFM berhasil direkayasa. Jumlah pelanggan unik: {rfm.shape[0]}")
    print("Deskripsi Statistik RFM Awal:")
    print(rfm.describe())
    
    # 3. OUTLIER FILTERING
    print("\n==================================================")
    print("           STEP 3: OUTLIER FILTERING              ")
    print("==================================================")
    
    plots_dir = os.path.join(base_dir, "plots_materi4")
    os.makedirs(plots_dir, exist_ok=True)
    
    # Plot boxplot sebelum filter
    fig, ax = plt.subplots(1, 3, figsize=(15, 5))
    sns.boxplot(data=rfm, y='Recency', ax=ax[0], color='#440154')
    ax[0].set_title('Recency Sebelum Filter', fontsize=11, fontweight='bold')
    sns.boxplot(data=rfm, y='Frequency', ax=ax[1], color='#21918c')
    ax[1].set_title('Frequency Sebelum Filter', fontsize=11, fontweight='bold')
    sns.boxplot(data=rfm, y='Monetary', ax=ax[2], color='#fde725')
    ax[2].set_title('Monetary Sebelum Filter', fontsize=11, fontweight='bold')
    plt.tight_layout()
    plt.savefig(os.path.join(plots_dir, 'rfm_outliers_before.png'), dpi=300)
    plt.close()
    print(f"Visualisasi outliers sebelum penanganan disimpan di: {plots_dir}/rfm_outliers_before.png")
    
    # Filtering outlier di atas persentil 99 untuk Monetary dan Frequency
    monetary_threshold = rfm['Monetary'].quantile(0.99)
    frequency_threshold = rfm['Frequency'].quantile(0.99)
    print(f"Ambang batas deteksi outlier (Persentil 99%):")
    print(f" - Batas Monetary : ${monetary_threshold:.2f}")
    print(f" - Batas Frequency: {frequency_threshold} transaksi")
    
    rfm_cleaned = rfm[(rfm['Monetary'] <= monetary_threshold) & (rfm['Frequency'] <= frequency_threshold)]
    print(f"Pembersihan outlier selesai. Jumlah pelanggan bersih: {rfm_cleaned.shape[0]} ({rfm.shape[0] - rfm_cleaned.shape[0]} outlier dibuang)")
    
    # Plot boxplot setelah filter
    fig, ax = plt.subplots(1, 3, figsize=(15, 5))
    sns.boxplot(data=rfm_cleaned, y='Recency', ax=ax[0], color='#440154')
    ax[0].set_title('Recency Setelah Filter', fontsize=11, fontweight='bold')
    sns.boxplot(data=rfm_cleaned, y='Frequency', ax=ax[1], color='#21918c')
    ax[1].set_title('Frequency Setelah Filter', fontsize=11, fontweight='bold')
    sns.boxplot(data=rfm_cleaned, y='Monetary', ax=ax[2], color='#fde725')
    ax[2].set_title('Monetary Setelah Filter', fontsize=11, fontweight='bold')
    plt.tight_layout()
    plt.savefig(os.path.join(plots_dir, 'rfm_outliers_after.png'), dpi=300)
    plt.close()
    print(f"Visualisasi outliers setelah penanganan disimpan di: {plots_dir}/rfm_outliers_after.png")
    
    # 4. FEATURE SCALING
    print("\n==================================================")
    print("             STEP 4: FEATURE SCALING              ")
    print("==================================================")
    
    # Standardisasi agar Recency (hari) dan Monetary (nilai uang) setara dalam perhitungan K-Means
    scaler = StandardScaler()
    rfm_scaled = scaler.fit_transform(rfm_cleaned)
    rfm_scaled_df = pd.DataFrame(rfm_scaled, columns=rfm_cleaned.columns, index=rfm_cleaned.index)
    print("Standardisasi Z-Score selesai. Deskripsi RFM Terstandardisasi:")
    print(rfm_scaled_df.describe())
    
    # 5. OPTIMIZATION SEARCH (ELBOW METHOD)
    print("\n==================================================")
    print("           STEP 5: OPTIMIZATION SEARCH            ")
    print("==================================================")
    
    print("Menjalankan iterasi K-Means (K=1 s.d 10) untuk Metode Elbow...")
    inertia = []
    K_range = range(1, 11)
    for k in K_range:
        kmeans = KMeans(n_clusters=k, random_state=42, n_init=10)
        kmeans.fit(rfm_scaled)
        inertia.append(kmeans.inertia_)
        print(f" - K = {k}: Inertia = {kmeans.inertia_:.2f}")
        
    # Plot Elbow Curve
    plt.figure(figsize=(10, 6))
    plt.plot(K_range, inertia, marker='o', color='#31688e', linewidth=2, markersize=8)
    plt.title('Metode Elbow (Inersia) untuk Pencarian K Optimal', fontsize=13, fontweight='bold')
    plt.xlabel('Jumlah Klaster (K)', fontsize=11)
    plt.ylabel('Inersia (Sum of Squared Distances)', fontsize=11)
    plt.xticks(K_range)
    plt.grid(True, linestyle='--', alpha=0.5)
    plt.tight_layout()
    plt.savefig(os.path.join(plots_dir, 'elbow_curve.png'), dpi=300)
    plt.close()
    print(f"Visualisasi kurva Elbow berhasil disimpan di: {plots_dir}/elbow_curve.png")
    
    # Matriks Korelasi RFM
    plt.figure(figsize=(8, 6))
    sns.heatmap(rfm_cleaned.corr(), annot=True, cmap='coolwarm', fmt=".2f", linewidths=0.5)
    plt.title('Matriks Korelasi Fitur RFM (Cleaned)', fontsize=13, fontweight='bold')
    plt.tight_layout()
    plt.savefig(os.path.join(plots_dir, 'rfm_correlation.png'), dpi=300)
    plt.close()
    print(f"Visualisasi heatmap korelasi RFM disimpan di: {plots_dir}/rfm_correlation.png")
    
    print("\n--- Pipeline rekayasa data klastering selesai dan sukses! ---")

if __name__ == "__main__":
    run_pipeline()
