# Cu-Alloy-ML

Leakage-controlled machine learning, grouped validation, uncertainty quantification, and physics-informed local screening for predicting ultimate tensile strength and electrical conductivity in copper alloys.

This repository contains the source code and original dataset used in the associated Cu-alloy machine-learning study. The revised workflow focuses on cautious within-domain prediction and experimental-priority screening rather than unrestricted global optimization.

## Study Overview

Developing high-performance copper alloys requires balancing two competing properties:

- **Ultimate tensile strength (UTS)**
- **Electrical conductivity (EC)**

The current database contains **249 composition–processing–property records** from three principal alloy families:

- Cu–Cr–Zr
- Cu–Ni–Si
- Cu–Ti

The workflow integrates:

- Data cleaning and alloy-family labeling
- Materials-specific feature engineering
- Benchmarking of multiple regression algorithms
- Training-only out-of-fold model selection
- Repeated random-split validation
- Leave-one-alloy-family-out validation
- Provenance-cohort-held-out sensitivity analysis
- SHAP-based statistical interpretation
- Cross-conformal prediction intervals
- Target-specific applicability-domain analysis
- Same-family nearest-neighbor support
- Physics-informed local Cu–Cr–Zr screening
- Local composition–processing perturbation analysis

Active-learning simulation, global NSGA-II optimization, and unrestricted Co-rich candidate recommendation are **not part of the revised main workflow**.

## Final Model Configuration

The final target-specific models are:

| Target | Final model | Feature set | Random-holdout R² | Random-holdout RMSE |
|---|---|---|---:|---:|
| UTS | Extra Trees | F1 composition only | 0.8397 | 82.09 MPa |
| EC | CatBoost | F7 full-aging features | 0.9427 | 6.32 %IACS |

The fixed random holdout is interpreted as a **within-domain interpolation benchmark**, not as evidence of transferability to unseen alloy families.

Under pooled leave-one-alloy-family-out validation, performance decreased to:

- UTS: R² = −0.2768, RMSE = 239.31 MPa
- EC: R² = −0.5401, RMSE = 30.89 %IACS

These results show that the fitted models should not be directly transferred to an unrepresented Cu-alloy family without additional family-specific data, retraining, uncertainty recalibration, and renewed applicability-domain assessment.

## Core Functional Modules

### 1. Data Processing and Integrity Audit

The workflow reads the Cu-alloy dataset, verifies the required fields, standardizes composition and processing variables, and prepares the two prediction targets:

- `UTS_MPa`
- `EC_IACS`

The audit stage checks:

- Missing target or processing values
- Negative elemental contents
- Composition closure
- Duplicate composition–processing records
- Conflicting target values
- Target leakage
- Identifier leakage
- Training/holdout overlap
- Consistency of the UTS and EC sample partitions

The principal alloy-family labels are:

- `Cu_Cr_Zr`
- `Cu_Ni_Si`
- `Cu_Ti`

### 2. Materials-Specific Feature Engineering

Seven feature sets are supported:

- **F1:** direct non-Cu compositional features
- **F2:** F1 plus compositional statistics
- **F3:** F2 plus the integrated processing parameter
- **F4:** composition statistics plus original processing variables
- **F5:** composition, elemental descriptors, and original processing variables
- **F6:** F5 plus derived processing features and interaction terms
- **F7:** F6 plus the equivalent-aging parameter

The equivalent-aging parameter is selected from candidate activation energies using training-only cross-validation. Random-holdout samples are not used for feature selection or calibration.

### 3. Target-Specific Property Prediction

The code evaluates multiple regression algorithms, including:

- Linear regression
- Ridge regression
- Elastic net
- Partial least-squares regression
- Support-vector regression
- Random forest
- Extra Trees
- Gradient-boosting regression trees
- XGBoost
- LightGBM
- CatBoost

UTS and EC are modeled separately because the two targets require different feature representations.

The final frozen configurations are:

- **UTS:** Extra Trees with F1
- **EC:** CatBoost with F7

### 4. Validation Strategy

Model performance is evaluated using complementary strategies:

1. **Fixed random holdout** for within-domain interpolation
2. **Repeated random splits** for partition sensitivity
3. **Leave-one-alloy-family-out validation** for cross-family transfer
4. **Provenance-cohort-held-out validation** for source-batch sensitivity

The provenance cohorts are ID-defined data-collection batches. They are not equivalent to independent paper-level external datasets.

Evaluation metrics include:

- R²
- RMSE
- MAE
- MAPE

### 5. Model Interpretation

The workflow calculates SHAP values for:

- Extra Trees/F1 UTS predictions
- CatBoost/F7 EC predictions

SHAP values are interpreted as **model-attributed statistical associations**, not as direct experimental evidence of strengthening, precipitation, or electron-scattering mechanisms.

The UTS workflow also includes fixed-composition counterfactual analysis. Because the final F1 model does not contain processing variables, its predictions remain numerically invariant to changes in aging temperature, aging time, rolling passes, and rolling reduction.

### 6. Uncertainty Quantification and Applicability Domain

Prediction uncertainty is quantified using training-OOF-calibrated cross-conformal prediction intervals at nominal coverage levels of:

- 80%
- 90%
- 95%

Target-specific applicability domains are built separately in:

- F1 space for UTS
- F7 space for EC

The applicability-domain module combines:

- k-nearest-neighbor distance
- Mahalanobis distance with shrinkage covariance
- Isolation Forest
- Same-family nearest-neighbor support

Prediction intervals are model-based uncertainty estimates. They are not confidence intervals, experimental error bars, or guarantees of material performance.

### 7. Physics-Informed Local Cu–Cr–Zr Screening

The revised screening stage is restricted to a locally represented Cu–Cr–Zr domain.

The local search grid contains **2,970 composition–processing candidates** generated from:

- Cr: 0.80–1.00 wt.%
- Zr: 0.08–0.12 wt.%
- Cu: balance by mass conservation
- Aging temperature: 440, 450, or 460 °C
- Aging time: 0.5, 1.0, or 1.5 h
- Rolling passes: 1 or 2
- Rolling reduction: 86%, 90%, or 92%

Candidate assessment combines:

- Mass-balance and chemistry constraints
- Exact-duplicate checking
- Mean UTS and EC predictions
- 90% lower prediction bounds
- UTS and EC applicability-domain classifications
- Same-family neighbor support
- Local Monte Carlo perturbation robustness

No candidate satisfied all strict mean-property, lower-bound, domain-support, and robustness criteria.

The highest-ranked **provisional experimental-priority candidate** was:

- Composition: Cu–0.90Cr–0.11Zr
- Database-input condition: 460 °C, 1.5 h, 2 rolling passes, 92% reduction
- Predicted UTS: 557.41 MPa
- Predicted EC: 81.24 %IACS

This candidate is not an experimentally validated optimum and requires alloy fabrication, chemical analysis, tensile testing, conductivity measurement, and microstructural characterization.

## Repository Structure

```text
Cu-Alloy-ML/
├─ code/
│  └─ cu_alloy.py
├─ data/
│  └─ Cu_alloy_dataset.xlsx
└─ README.md
