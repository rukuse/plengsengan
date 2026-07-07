# Project Rules and Guidelines (plengsengan)

As an AI coding assistant, you must adhere strictly to the following rules when working on this repository:

## 1. Directory Structure Integrity
- Do NOT create source code or report files in the root folder, unless it is a general documentation file like `README.md` or configuration like `.gitignore`.
- All specific materials must be kept within their respective folders:
  - Materi 1 -> `materi1_K1/`
  - Materi 2 -> `materi2_K2/`
  - Materi 3 -> `materi3_k4/`
  - Materi 4 -> `materi4_K1/`
  - Materi 5 -> `materi5_k5/`
- All visual outputs (plots, charts) must be saved inside a `plots_materiX/` subdirectory inside each material folder.

## 2. No Hardcoded Absolute Paths
- Do NOT use absolute file paths like `c:/Users/natsu/Downloads/materi_1K/...` in python scripts.
- Always use relative paths based on the script location to allow the code to execute seamlessly on any system:
  ```python
  import os
  base_dir = os.path.dirname(os.path.abspath(__file__))
  csv_path = os.path.join(base_dir, "dataset.csv")
  ```

## 3. Preprocessing & Modeling Standards
- **Data Leakage Avoidance**: Always fit standardizers/scalers (`StandardScaler`, `RobustScaler`, etc.) ONLY on the training set, then transform the training and test sets.
- **Scientific Resampling**: Apply oversampling (like SMOTE) ONLY on the training set. Leave the test set completely untouched (original and imbalanced).
- **Outlier Handling**: Use Winsorization/Capping (IQR bounds) for predictor outliers to prevent regression leverage issues. Use Log-Transformation for target outliers representing real sub-populations (such as medical charges).
- **Stationarity Verification**: In time series tasks, always run the Augmented Dickey-Fuller (ADF) statistical test on target variables before generating lag features to prevent spurious regressions.

## 4. Report Generation (.docx)
- When generating reports, read the `TEMPLATE LAPORAN (1).docx` template.
- Programmatically replace cover page placeholders with the appropriate student details.
- Always delete the instruction page paragraphs (between "PETUNJUK" and "BAB I").
- Insert headings, detailed Indonesian texts, formatted tables using the custom style `Tabel Ku`, and center-aligned plots.
- Insert the pipeline python source code in the appendix with mono-spaced formatting.
- Save the output in the same subdirectory as `Laporan_Data_Engineer_MateriX.docx`.
