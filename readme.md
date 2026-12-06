
## Overview
This repository contains the R script, arranged datasets, regression tables, and convergence plots for Group 2's empirical replication of N. Gregory Mankiw, David Romer, and David N. Weil (1992), *"A Contribution to the Empirics of Economic Growth"* (*The Quarterly Journal of Economics*, 107(2), 407–437).
 
The project replicates all benchmark regressions (Tables I–VI) and convergence scatterplots (Figure I) across the three cross-country samples (Non-oil, Intermediate, and OECD) for two timeframes:
1. **Original Period (1960–1985):** Using the dataset from the Appendix of Mankiw, Romer, and Weil (1992).
2. **Extended Period (1980–2019):** Using updated national accounts and demographic data compiled from Penn World Table 10.01 and the World Bank World Development Indicators (WDI).

## Repository Files
* **`RStudio Code MRW_replication_clean.R`**: Complete R script that merges the raw PWT 10.01 and WDI files, replicates Tables I–VI and Figure I for both periods, and computes F-tests and delta-method standard errors.
* **`MRW_dataset_1980_2020.xlsx`**: Final arranged workbook containing four sheets: `README` (variable documentation), `CrossSection_1980_2019` (121-country cross-section used in the 1980–2019 regressions), `Panel_1980_2020` (4,961-row merged country-year panel), and `Appendix_1960_1985` (original MRW Appendix dataset).
* **`mrw1992_dataset.csv`**: Cleaned CSV file of the original 1960–1985 dataset from Mankiw, Romer, and Weil (1992).
* **`MRW_regression_tables.xlsx`**: Side-by-side regression outputs for Tables I–VI across both periods along with the 78-statistic verification check against the published paper.
* **`Figure_I_1960_1985.png`**: Three-panel convergence scatterplot for the Intermediate sample (75 countries), 1960–1985.
* **`Figure_I_1980_2019.png`**: Three-panel convergence scatterplot for the Intermediate sample (75 countries), 1980–2019.

## How to Run the Code
1. Download `RStudio Code MRW_replication_clean.R` along with raw PWT 10.01 (`pwt1001.xlsx`) and World Bank WDI (`P_Data_Extract_From_World_Development_Indicators.xlsx`) files into a local folder.
2. Update `DATA_DIR` at the top of `RStudio Code MRW_replication_clean.R` to match your folder path (or leave the default `Downloads` path).
3. Run the script in RStudio (`Source`). Required R packages (`readxl`, `openxlsx`) are installed automatically if not already present.
