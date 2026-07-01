# Cu-Alloy-ML
Data, feature definitions, machine-learning models, uncertainty analysis, active-learning simulations, and NSGA-II screening for strength and electrical conductivity prediction in copper alloys.

This repository contains the source code and original dataset for the study:
"Machine Learning-Driven Prediction and Multi-Objective Optimization of Strength and Electrical Conductivity in Cu Alloys."

Developing high-performance copper alloys requires balancing two often competing properties: high mechanical strength and high electrical conductivity. Conventional alloy design is limited by a large composition-processing search space, expensive experimental iteration, and the nonlinear coupling between alloying elements, heat treatment, deformation history, and final properties. This project provides a compact, data-driven workflow for predicting ultimate tensile strength (UTS) and electrical conductivity (EC), interpreting key feature effects, and screening candidate Cu alloy compositions through multi-objective optimization.

The framework integrates data cleaning, materials-specific feature engineering, model benchmarking, uncertainty quantification, SHAP/permutation interpretation, active-learning-style simulation, applicability-domain analysis, and NSGA-II candidate search in one reproducible Python script.

## Core Functional Modules

### 1. Cu Alloy Data Processing

The workflow reads the original dataset from:

```text
data/Cu_alloy_dataset.xlsx
```

The data-processing module performs dataset loading and quality control for Cu alloy composition-processing-property records. It supports alloy family assignment, processing-parameter handling, and target preparation for two key properties:

- Ultimate tensile strength, `UTS_MPa`
- Electrical conductivity, `EC_IACS`

Generated models, figures, tables, checkpoints, logs, cache files, and backup folders are intentionally not included in this repository.

### 2. Materials-Specific Feature Engineering

The script constructs descriptors that connect alloy chemistry and processing conditions to final properties. The feature system includes:

- Direct compositional descriptors for alloying-element contents
- Atomic-fraction-based descriptors converted from mass fractions
- Weighted physicochemical descriptors such as atomic radius, electronegativity, valence electron concentration, melting point, density, and related elemental properties
- Processing descriptors including aging temperature, aging time, rolling information, and a derived process parameter
- Optional aging activation-style features selected through cross-validation

These descriptors are designed to provide a physically meaningful input space for machine learning models while keeping the pipeline reproducible.

### 3. Strength and Conductivity Prediction

The framework builds independent global regression models for the two target properties:

- UTS prediction for mechanical strength evaluation
- EC prediction for electrical conductivity evaluation

The code supports multiple regression algorithms, including linear models, kernel methods, tree ensembles, gradient boosting models, and boosted decision-tree frameworks when the corresponding packages are available.

### 4. Model Benchmarking and Hyperparameter Optimization

The workflow compares candidate feature sets and machine learning algorithms under a consistent train/test strategy:

- Ordinary random 80/20 train/test split
- Shuffled K-fold cross-validation for internal model selection
- Optional Optuna-based hyperparameter optimization
- Repeated random split evaluation for robustness checks
- Test-set prediction and metric reporting

Evaluation metrics include R-squared, RMSE, MAE, median absolute error, and related regression diagnostics.

### 5. Interpretability and Feature Contribution Analysis

To improve the transparency of the machine learning models, the project includes model interpretation modules:

- SHAP analysis when SHAP is available
- Permutation importance as a fallback interpretation method
- Feature ablation analysis for evaluating the contribution of selected descriptors
- Saved feature dictionaries and interpretation-ready tables

These tools help connect data-driven predictions with metallurgical intuition.

### 6. Uncertainty Quantification and Applicability Domain

The pipeline includes uncertainty-aware screening tools so that candidate recommendations are not based only on point predictions. The uncertainty module includes:

- Conformal calibration for prediction intervals
- Bootstrap-based prediction uncertainty ranking
- Applicability-domain estimation using the training feature space
- Candidate robustness analysis around selected compositions

This is intended to distinguish high-performing candidates from candidates that may be outside the reliable modeling region.

### 7. Multi-Objective Cu Alloy Optimization

The project uses NSGA-II to search for Cu alloy candidates that balance strength and electrical conductivity. The global search space focuses on selected alloying elements:

```text
Cr, Zr, Nb, Co, Mg, Zn, Y, La, Sc, Ni, Si
```

The optimization module includes candidate repair, constraint handling, Pareto ranking, lower-confidence-bound screening, and robustness checks. The generated candidates are computational recommendations only and require experimental validation.

## Repository Structure

```text
Cu-Alloy-ML/
  code/
    cu_alloy.py
  data/
    Cu_alloy_dataset.xlsx
  requirements.txt
  README.md
```

Only the original program and dataset required to reproduce the workflow are included.

## Installation

Create and activate a Python environment, then install the required packages:

```bash
pip install -r requirements.txt
```

The main dependencies include NumPy, pandas, scikit-learn, SciPy, Matplotlib, OpenPyXL, Optuna, SHAP, pymoo, joblib, XGBoost, LightGBM, and CatBoost.

## Usage

Run commands from the repository root.

Audit the dataset and workflow configuration:

```bash
python code/cu_alloy.py --mode audit
```

Run a quick test workflow:

```bash
python code/cu_alloy.py --mode quick
```

Train final models:

```bash
python code/cu_alloy.py --mode final
```

Run NSGA-II candidate screening:

```bash
python code/cu_alloy.py --mode nsga
```

Generate figures from saved outputs:

```bash
python code/cu_alloy.py --mode figures
```

Generate reports:

```bash
python code/cu_alloy.py --mode report
```

Run all stages:

```bash
python code/cu_alloy.py --mode all
```

Additional options include:

```bash
python code/cu_alloy.py --mode quick --quick-pop-size 40 --quick-generations 5 --quick-seeds 11,23
python code/cu_alloy.py --mode final --force-retrain
python code/cu_alloy.py --mode nsga --resume
```

## Output

When executed, the script creates a local `results/` directory containing generated tables, figures, trained models, checkpoints, reports, and logs. These files are produced by the workflow and are not stored in this repository.

## License

Licensed under the Apache License, Version 2.0.

## Note

Please keep `data/Cu_alloy_dataset.xlsx` in the `data/` directory relative to the project root. The candidate alloys generated by this workflow are machine-learning predictions and multi-objective computational screening results; experimental synthesis and validation are required before practical application.
