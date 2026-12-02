# Scalable zero-shot information extraction from French clinical text using LLMs:  From expert specifications to automated prompts

*Code for the paper (currently under review).*

This repository provides the implementation of a practical methodology that automatically converts expert-defined variable specifications into prompts for zero-shot extraction from French real-world clinical reports.

It was developed at **[Imagine Institute](https://www.institutimagine.org/en)** within the **[CDE.AI](https://francecohortes.org/cohortes/annuaire-des-cohortes/CDEai)** project , which aims to automatically pre-fill two structured clinical data collections from French patient records: the Rare Diseases Common Data Elements (RD-CDE) supporting the BNDMR registry and aligned with European Reference Network (ERN) standards; and the Glucocorticoid Common Data Elements (GC-CDE), developed to characterize glucocorticoid exposure and associated complications in patients with rare diseases.

---

# Overview of our methodology

![Method overview](Methodology_overview.png)


Experts describe each variable in a spreadsheet (definition, possible values, applicability conditions, single/multi-valued). The code automatically generates one prompt per variable, runs zero-shot structured extraction with a locally deployed open-weight LLM, and evaluates the results against reference annotations. The key steps are:

1. **Automatic prompt generation** from variable specifications, with a template per typology (categorical, free-text, multi-valued).
2. **Dependency-aware extraction**: conditional variables are grouped by parent variables and processed sequentially, with variable-dependent context injection.
3. **Verbalized confidence**: the model reports one of four ordinal levels alongside each extracted value.
4. **Evaluation** under two scoring modes (strict and simulated-interactive) with bootstrap 95% confidence intervals.

---

## Data and privacy
The used corpus comprises 100 annotated French consultation and hospitalization reports (20 for development, 80 for testing) from patients followed in three French rare disease expert networks — FILNEMUS, FAI2R, and FIRENDO — across three centers (Paris, Marseille, and Lyon). Reports are de-identified and hosted on the France Cohortes secure infrastructure and **cannot be shared**. The 48 target variables cover both the RD-CDE and GC-CDE collections. Reference annotations were produced by two experts in endocrinology and rare diseases, with each document independently annotated by a single annotator.
The specification spreadsheets and the generated prompts contain no patient data.

---

## Project Structure

```
cdeai-extractor-llm/
├── prompt_generation/
│   ├── README.md                         # Details on the prompt generation process
│   ├── LICENSE                           # CC BY-SA 4.0 (RD-CDE and GC-CDE specifications)
│   ├── create_prompt_bndmr.py            # Generate prompts for RD-CDE variables
│   ├── create_prompt_gluco.py            # Generate prompts for GC-CDE variables
│   ├── merge_json_files.py               # Combine the generated variables JSON files
│   ├── bndmr_variables/                  # Input spreadsheets (CSV) for RD-CDE
│   ├── gluco_variables/                  # Input spreadsheets (CSV) for GC-CDE
├── main.py                               # Main script : runs the extraction on all reports
├── config.yml                            # Pipeline configuration
├── src/
│   ├── extractor.py                      # LLM extraction logic (Ollama / OpenAI-compatible)
│   ├── schemas.py                        # Pydantic schema generation
│   ├── utils.py                          # Helpers: config, prompts, export
├── extraction_results/                   # Excel extraction outputs
│   ├── test_set_GC-CDE/                  # Contains an illustrative example of GC-CDE output extractions
│   └── test_set_RD-CDE/                  # Contains an illustrative example of RD-CDE output extractions
├── evaluation/
│   ├── evaluate_results.py               # Evaluate the extraction results: metrics, bootstrap CIs, confidence analyses
│   ├── merge_bndmr_gluco_files.py        # Merge GC-CDE and RD-CDE excel files
│   ├── run_merge_output_results.sh       # Run the merge script for GC-CDE and RD-CDE output extractions
│   ├── run_evaluation_script_overall.sh  # Run the evaluation script for all model outputs
│   ├── gold_files/                       # Contains illustrative examples of gold expert annotations
├── LICENSE                               # MIT License (source code)
├── Methodology_overview.png
├── pyproject.toml                        # Dependencies (uv)
├── uv.lock                               # Locked dependencies
└── .python-version                       # Pinned Python version
```

---

## Installation

Requirements: uv and an Ollama server (or any OpenAI-compatible endpoint) serving the models you want to use.

```bash
pip install uv
git clone https://github.com/NesrineBannour/cdeai-extractor-llm.git
cd cdeai-extractor-llm
uv sync                     # installs Python 3.11 and the locked dependencies
```

---

## Usage

### 1. Prompt generation

```bash
cd prompt_generation
```

See the `prompt_generation/README.md` for full details to run the generation scripts.

### 2. Create a data folder

Create a `data` folder and place the .txt clinical reports inside it.

### 3. Configuration

Edit `config.yml`:

```yaml
llm:
  model_name: "qwen2.5...."                  # LLM name
  api_key: "empty"
  api_base: "http://127.0.0.1:11434/v1"
  temperature: 0.0
  top_p: 1.0
  max_tokens: 2000

pipeline:
  data_dir: "data/"                        # folder with .txt clinical reports
  prompts_dir: "prompt_generation/generated_prompts_.../"
  json_variables_file: "prompt_generation/Variables_...json"
  extraction_output: "extraction_results/"
  include_possible_values_list: true       # To add the possible values list as drop-down list in the outputed excel files

prompts:
  system_message: "Vous êtes un assistant médical..."
  include_confidence: True                 # prompt the model to choose a confidence value for his answer
  prompt_all_variables: True               # True : extract even if condition not met, False : the model is not prompted for all variables

induced_variables:                        # Derived variables like Exposition_aux_glucorticoides (not prompted)
                                          # induced from cushing_endogène and cushing_exogène variables
                                          # Comment its values if no induced variables
```

An induced variable (for example glucocorticoid exposure, derived from the variables `endogenous cushing` and `corticosteroids presence`) by a rule and is not sent to the model.

### 3. Zero-shot LLM extraction

```bash
uv run python main.py
```
Results are saved in `extraction_results/`:

CSV columns: `report_name`, `Variables`, `Value`, `Confidence`

The Excel file includes dropdown lists if exists for each variable's possible values for expert review.

---

## Evaluation

From `evaluation/`:

### 1. Merge the GC-CDE and RD-CDE ground truth files


```bash
uv run python merge_bndmr_gluco_files.py gold_files/GC-CDE_gold_example.xlsx gold_files/RD-CDE_gold_example.xlsx -o gold_files/GC-CDE_RD-CDE_gold_example.xlsx
```

### 2. Merge the GC-CDE and RD-CDE extraction results files

```bash
bash run_merge_output_results.sh ../extraction_results/test_set_GC-CDE/ ../extraction_results/test_set_RD-CDE/ ../extraction_results/test_set_GC-CDE_RD-CDE/
```

### 3. Evaluate

Compares ground truth and prediction Excel files for each model and computes performance metrics under two evaluation modes (see below).

```bash
bash run_evaluation_script_overall.sh ../prompt_generation/Variables_gluco_bndmr.json gold_files/GC-CDE_RD-CDE_gold_example.xlsx ../extraction_results/test_set_GC-CDE_RD-CDE/ evaluation_output_files/strict/ strict
```

Replace `strict` with `simulated-interactive` for the second evaluation mode.

#### Evaluation modes

| Mode | Description |
|---|---|
| `strict` | Evaluates fully autonomous extraction. Conditions are applied to the model's own predicted values. A variable is counted as correct only if it matches the reference and all its parent variables were also correctly extracted. A parent error cascades to all variables conditioned on it.|
| `simulated-interactive` | Simulates a clinician who corrects parent variable errors before examining conditioned variables. Which conditioned variables are scored is determined by the reference alone|

#### Metrics

- **Macro accuracy** (`Mixed_macro`): mean over variables of binary accuracy (single-valued) or Jaccard index (multi-valued), each variable weighted equally.
- **Precision, recall, F1**: computed per variable over all reports, then averaged over variables (macro). Micro-averaged versions (`*_micro`, pooled over variables) are in `Global_Metrics`.
- **Matching**: exact for categorical values. For free text, fuzzy matching (token similarity, threshold 85).
- **95% confidence intervals**: document-level bootstrap over 1,000 replicates drawn with replacement. All metrics are recomputed on each replicate, and the 2.5th and 97.5th percentiles are reported in the `*_CI95` columns.
- **Confidence analyses**: accuracy by model-reported confidence (self-assessment), and by annotator-assigned confidence (sensitivity to case difficulty).

# Citation
This paper is currently under review.

# License
- **Source code**: licensed under MIT — see [`LICENSE`](LICENSE).
- **Specification spreadsheets** (`prompt_generation/`): distributed under [![CC BY-SA 4.0](https://licensebuttons.net/l/by-sa/4.0/88x31.png)](https://creativecommons.org/licenses/by-sa/4.0/) Creative Commons Attribution – ShareAlike 4.0 International — see [`prompt_generation/LICENSE`](prompt_generation/LICENSE).
