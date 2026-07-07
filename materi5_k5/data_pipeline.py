"""
Script: data_pipeline.py
Deskripsi: Pipeline Rekayasa Data SPK (Ingestion, BP Parsing, Scaling, RF Classifier, SHAP Analysis, 5 Alternatives)
Fokus: Mahasiswa 1 (Data Architect & Predictive Engineer)
Dataset: heart_attack_prediction_dataset.csv (Kaggle Heart Attack Dataset)
"""

import os
import pandas as pd
import numpy as np
import matplotlib.pyplot as plt
import seaborn as sns
from sklearn.model_selection import train_test_split
from sklearn.preprocessing import StandardScaler
from sklearn.ensemble import RandomForestClassifier
from sklearn.metrics import recall_score, roc_auc_score, classification_report, roc_curve
import shap

def run_pipeline():
    print("==================================================")
    # 1. DATA INGESTION & BP PARSING
    print("      STEP 1: DATA INGESTION & QUALITY CHECK     ")
    print("==================================================")
    
    base_dir = os.path.dirname(os.path.abspath(__file__))
    csv_path = os.path.join(base_dir, "heart_attack_prediction_dataset.csv")
    if not os.path.exists(csv_path):
        raise FileNotFoundError(f"Dataset tidak ditemukan di path: {csv_path}")
        
    df = pd.read_csv(csv_path)
    print(f"Dataset berhasil dimuat. Dimensi data mentah: {df.shape}")
    print("Jumlah missing values per kolom:")
    print(df.isnull().sum()[df.isnull().sum() > 0])
    
    # Parsing Blood Pressure menjadi Systolic dan Diastolic
    df[['Systolic', 'Diastolic']] = df['Blood Pressure'].str.split('/', expand=True).astype(int)
    print("Fitur 'Blood Pressure' berhasil dipisah menjadi 'Systolic' dan 'Diastolic'.")
    
    # Deteksi outlier dengan IQR untuk fitur biometrik utama
    print("\nDeteksi Outlier menggunakan Tukey's IQR Fences:")
    for col in ['Systolic', 'Diastolic', 'Cholesterol', 'Age']:
        q1 = df[col].quantile(0.25)
        q3 = df[col].quantile(0.75)
        iqr = q3 - q1
        lower = q1 - 1.5 * iqr
        upper = q3 + 1.5 * iqr
        outliers = df[(df[col] < lower) | (df[col] > upper)]
        print(f" - {col:11}: {len(outliers)} outlier ({len(outliers)/len(df)*100:.2f}%) bounds: [{lower:.2f}, {upper:.2f}]")

    # 2. FEATURE ENCODING & PARTITIONING
    print("\n==================================================")
    print("     STEP 2: FEATURE TRANSFORMATION & SPLIT      ")
    print("==================================================")
    
    # Memilih fitur medis relevan untuk pemodelan
    feature_cols = [
        'Age', 'Sex', 'Cholesterol', 'Systolic', 'Diastolic', 'Heart Rate', 
        'Diabetes', 'Family History', 'Smoking', 'Obesity', 'Alcohol Consumption', 
        'Exercise Hours Per Week', 'Diet', 'Previous Heart Problems', 'Medication Use', 
        'Stress Level', 'Sedentary Hours Per Day', 'BMI', 'Triglycerides', 
        'Physical Activity Days Per Week', 'Sleep Hours Per Day'
    ]
    
    X = df[feature_cols].copy()
    y = df['Heart Attack Risk']
    
    # Encoding variabel kategorikal
    X['Sex'] = X['Sex'].map({'Female': 0, 'Male': 1})
    X['Diet'] = X['Diet'].map({'Unhealthy': 0, 'Average': 1, 'Healthy': 2})
    print("Encoding variabel kategorikal 'Sex' dan 'Diet' selesai.")
    
    # Partisi data menggunakan Stratified Sampling (80% train, 20% test)
    X_train, X_test, y_train, y_test = train_test_split(
        X, y, test_size=0.2, random_state=42, stratify=y
    )
    print(f"Rasio kelas target pada Data Latih: {y_train.value_counts(normalize=True).to_dict()}")
    print(f"Rasio kelas target pada Data Uji  : {y_test.value_counts(normalize=True).to_dict()}")
    
    # Standardisasi variabel numerik kontinu
    num_cols = ['Age', 'Cholesterol', 'Systolic', 'Diastolic', 'Heart Rate', 
                'Exercise Hours Per Week', 'Sedentary Hours Per Day', 'BMI', 
                'Triglycerides', 'Physical Activity Days Per Week', 'Sleep Hours Per Day']
                
    scaler = StandardScaler()
    X_train_scaled = X_train.copy()
    X_test_scaled = X_test.copy()
    
    X_train_scaled[num_cols] = scaler.fit_transform(X_train[num_cols])
    X_test_scaled[num_cols] = scaler.transform(X_test[num_cols])
    print("Standardisasi Z-Score untuk kolom numerik selesai diterapkan (fit hanya pada train set).")

    # 3. PREDICTIVE MODELING (RANDOM FOREST)
    print("\n==================================================")
    print("      STEP 3: PREDICTIVE MODELING TRAINING       ")
    print("==================================================")
    
    # Menggunakan Random Forest dengan bobot kelas seimbang karena data imbalance
    model = RandomForestClassifier(n_estimators=150, max_depth=12, random_state=42, class_weight='balanced')
    model.fit(X_train_scaled, y_train)
    print("Model Random Forest Classifier berhasil dilatih.")

    # 4. VALIDATION
    print("\n==================================================")
    print("            STEP 4: MODEL VALIDATION              ")
    print("==================================================")
    
    y_pred = model.predict(X_test_scaled)
    y_prob = model.predict_proba(X_test_scaled)[:, 1]
    
    recall = recall_score(y_test, y_pred)
    auc = roc_auc_score(y_test, y_prob)
    
    print(f"Metrik Evaluasi Model:")
    print(f" - Recall (High Risk) : {recall:.4f} (Kemampuan mendeteksi pasien kritis)")
    print(f" - ROC-AUC Score      : {auc:.4f}")
    print("\nClassification Report Lengkap:")
    print(classification_report(y_test, y_pred))
    
    # Simpan plot ROC Curve
    plots_dir = os.path.join(base_dir, "plots_materi5")
    os.makedirs(plots_dir, exist_ok=True)
    
    fpr, tpr, _ = roc_curve(y_test, y_prob)
    plt.figure(figsize=(8, 6))
    plt.plot(fpr, tpr, label=f'Random Forest Classifier (AUC = {auc:.4f})', color='#31688e', linewidth=2)
    plt.plot([0, 1], [0, 1], 'k--', alpha=0.7)
    plt.xlim([0.0, 1.0])
    plt.ylim([0.0, 1.05])
    plt.xlabel('False Positive Rate (1 - Specificity)', fontsize=11)
    plt.ylabel('True Positive Rate (Sensitivity / Recall)', fontsize=11)
    plt.title('Receiver Operating Characteristic (ROC) Curve', fontsize=13, fontweight='bold')
    plt.legend(loc="lower right")
    plt.grid(True, linestyle='--', alpha=0.5)
    plt.tight_layout()
    plt.savefig(os.path.join(plots_dir, 'roc_curve.png'), dpi=300)
    plt.close()
    print(f"Grafik ROC Curve disimpan di: {plots_dir}/roc_curve.png")

    # 5. SHAP ANALYSIS
    print("\n==================================================")
    print("             STEP 5: SHAP ANALYSIS                ")
    print("==================================================")
    
    explainer = shap.TreeExplainer(model)
    shap_values = explainer.shap_values(X_test_scaled)
    
    # Penanganan output SHAP jika berupa list (versi shap biner)
    if isinstance(shap_values, list):
        shap_vals_class1 = shap_values[1]
    else:
        if len(shap_values.shape) == 3:
            shap_vals_class1 = shap_values[:, :, 1]
        else:
            shap_vals_class1 = shap_values
            
    plt.figure(figsize=(10, 8))
    shap.summary_plot(shap_vals_class1, X_test_scaled, show=False)
    plt.title('Analisis Kontribusi Fitur SHAP terhadap Risiko Serangan Jantung', fontsize=12, fontweight='bold', pad=20)
    plt.tight_layout()
    plt.savefig(os.path.join(plots_dir, 'shap_summary.png'), dpi=300)
    plt.close()
    print(f"Visualisasi SHAP summary plot disimpan di: {plots_dir}/shap_summary.png")

    # 6. OUTPUT DELIVERY (5 ALTERNATIVES)
    print("\n==================================================")
    print("           STEP 6: OUTPUT DELIVERY (SPK)          ")
    print("==================================================")
    
    # Memilih 5 alternatif pasien secara representatif dari test set
    np.random.seed(101)
    sample_indices = np.random.choice(range(len(X_test)), size=5, replace=False)
    
    X_test_orig = X_test.iloc[sample_indices].copy()
    y_test_orig = y_test.iloc[sample_indices].values
    probs_sample = y_prob[sample_indices]
    
    alternatives_df = X_test_orig.copy()
    alternatives_df['Sex'] = alternatives_df['Sex'].map({0: 'Female', 1: 'Male'})
    alternatives_df['Diet'] = alternatives_df['Diet'].map({0: 'Unhealthy', 1: 'Average', 2: 'Healthy'})
    alternatives_df['Actual Risk'] = y_test_orig
    alternatives_df['Heart Attack Probability Score'] = probs_sample
    
    print("\n5 Profil Alternatif Pasien sebagai input SPK:")
    print(alternatives_df[['Age', 'Sex', 'Cholesterol', 'Systolic', 'Diastolic', 'BMI', 'Smoking', 'Diet', 'Heart Attack Probability Score', 'Actual Risk']])
    
    # Ekspor alternatif pasien ke CSV
    alternatives_df.to_csv(os.path.join(base_dir, "spk_alternatives.csv"))
    print("Berkas spk_alternatives.csv berhasil diekspor.")
    print("\n--- Pipeline prediksi serangan jantung selesai dan sukses! ---")

if __name__ == "__main__":
    run_pipeline()
