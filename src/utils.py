import yaml
import logging
from pathlib import Path
from datetime import datetime
import pandas as pd
import sys
from openpyxl import load_workbook
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.styles import PatternFill


def eval_condition(tree, resolved):
    if tree is None:
        return True
    if "var" in tree:
        val = resolved.get(tree["var"])
        target = tree["value"]
        if target in ['oui', 'OUI']:
            target = 'Oui'
        if isinstance(val, list):
            return target in val
        return str(val) == str(target)
    if tree.get("type") == "AND":
        return all(eval_condition(r, resolved) for r in tree["rules"])
    if tree.get("type") == "OR":
        return any(eval_condition(r, resolved) for r in tree["rules"])
    return True


def compute_induced_variable(res, dependencies):
    values = [res.get(dep) for dep in dependencies]
    if "Oui" in values:
        return "Oui"
    elif all(v == "Non" for v in values):
        return "Non"
    else:
        return "Non déterminé"


def load_config(path="config.yml"):
    with open(path, "r") as f:
        return yaml.safe_load(f)


def load_prompts(prompt_dir, include_confidence=False):
    prompts = {}
    for prompt_file in prompt_dir.glob("*.txt"):
        with open(prompt_file, "r") as f:
            prompt_text = f.read()
            if include_confidence == True:
                prompts[prompt_file.stem] = f"""
{prompt_text}
-----------------------------
Si le format de sortie inclut un champ "confidence", évaluez votre extraction selon ces critères :
  - très haute 
  - haute
  - basse
  - très basse
  
Retournez uniquement une valeur exacte parmi la liste des valeurs possibles ci-dessus. Si aucune valeur ne correspond, retournez 'None'.
""".strip()
            else:
                prompts[prompt_file.stem] = f"""
{prompt_text}""".strip()

    return prompts


def setup_logging(output_folder_logs, model_name, use_confidence, data_dir, prompt_all):
    """
    Configure the logging file.
    output_folder_logs: the output folder of logs
    model_name: the LLM model we are using in the experiment
    use_confidence: boolean (True/False)
    data_dir: our input data folder
    prompt_all: boolean (whether to prompt or not all variables)
    """

    log_dir = Path(output_folder_logs)
    log_dir.mkdir(parents=True, exist_ok=True)

    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    data_folder_name = data_dir.rstrip('/').split('/')[-1]

    conf_suffix = "withConf" if use_confidence else "noConf"
    prompt_all = "prompt_all" if prompt_all else "no_prompt_all"

    log_filename = f"extraction_{data_folder_name}_{model_name}_{conf_suffix}_{prompt_all}_{timestamp}.log"
    log_path = log_dir / log_filename

    logging.basicConfig(
        level=logging.INFO,
        format='%(asctime)s | %(levelname)s | %(message)s',
        handlers=[
            logging.FileHandler(log_path, encoding='utf-8'),
            logging.StreamHandler(sys.stdout)
        ]
    )
    logging.info(
        f"LOG INITIALIZED: Data={data_folder_name} | Model={model_name} | File={log_filename} | Confidence={use_confidence} | promptAll={prompt_all}")
    return log_path


def format_history_for_log(history):
    """Convert the LangChain message list into readable text for the log."""
    if not history:
        return "Empty history (First call of the cluster)"

    log_lines = []
    for i, msg in enumerate(history):
        role = "HUMAIN" if msg.type == "human" else "ASSISTANT"
        log_lines.append(f"   [{i}] {role}: {msg.content}")

    return "\n" + "\n".join(log_lines)

def sanitize_value(val):
    if val is None:
        return ""

    if isinstance(val, list):
        return ", ".join(str(x) for x in val)

    return str(val).strip()


def get_parent_vars(tree):
    if tree is None:
        return set()

    if "var" in tree:
        return {tree["var"]}

    parents = set()
    for r in tree.get("rules", []):
        parents |= get_parent_vars(r)

    return parents


def cluster_variables_by_shared_parents(variables_json):
    """
    Group the variables by 'dependency family'.
    Return a dictionary : {frozenset(parents): [liste_de_variables]}
    """
    clusters = {}

    for var_name, meta in variables_json.items():
        # Retirve all parent variables for this variable
        parents = get_parent_vars(meta.get("condition_ast"))

        # 2. We use a frozenset (hashable) as the dictionary key
        # If the variable has no parents (root), the key will be an empty frozenset
        parent_key = frozenset(parents)

        if parent_key not in clusters:
            clusters[parent_key] = []

        clusters[parent_key].append(var_name)

    return clusters


def normalize_outputs(val):
    if val is None:
        return ""

    if isinstance(val, list):
        print('val', val)
        if len(val) == 0:
            return ""

        return [str(v.value if hasattr(v, 'value') else v) for v in val]

    val_str = str(val.value if hasattr(val, 'value') else val)
    return "" if val_str.lower() in ["none", "null", "[]"] else val_str


def convert_to_excel(csv_path, excel_path, variables_json, include_dropdowns=True, num_filled_reports=None):
    df = pd.read_csv(csv_path, sep=';', encoding='utf-8-sig',
                     keep_default_na=False)

    unique_reports = df['report_name'].unique()

    # If num_filled_reports is None, we save all reports
    if num_filled_reports is None:
        reports_to_fill = unique_reports
    else:
        reports_to_fill = unique_reports[:num_filled_reports]

    formatted_rows = []
    # sort=False to keep the same order of files in the csv
    for report_name, group in df.groupby('report_name', sort=False):
        should_fill = (report_name in reports_to_fill)
        first_in_block = True
        for _, row in group.iterrows():
            new_row = row.to_dict()

            if not should_fill:
                new_row['Value'] = ""
                new_row['Confidence'] = ""

            if not first_in_block:
                new_row['report_name'] = ""
            formatted_rows.append(new_row)
            first_in_block = False

        formatted_rows.append({col: "" for col in df.columns})

    final_df = pd.DataFrame(formatted_rows)
    final_df.to_excel(excel_path, index=False)

    # Open with openpyxl to style and the menus
    wb = load_workbook(excel_path)
    ws = wb.active

    # Styles
    yellow_fill = PatternFill(start_color="FFFF00",
                              end_color="FFFF00", fill_type="solid")

    # Config confidence
    conf_raw = ["très basse", "basse", "haute", "très haute"]
    conf_numbered = [f"{i+1}) {v}" for i, v in enumerate(conf_raw)]
    conf_mapping = dict(zip(conf_raw, conf_numbered))

    if include_dropdowns:
        dv_conf = DataValidation(
            type="list", formula1=f'"{",".join(conf_numbered)}"', allow_blank=True)
        ws.add_data_validation(dv_conf)

    for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
        report_cell, var_cell, val_cell, conf_cell = row[0], row[1], row[2], row[3]

        if not var_cell.value:
            continue

        if report_cell.value:
            report_cell.fill = yellow_fill

        raw_conf = str(conf_cell.value).strip()
        if raw_conf in conf_mapping:
            conf_cell.value = conf_mapping[raw_conf]
        if dv_conf:
            dv_conf.add(conf_cell)

        var_name = str(var_cell.value)
        if var_name in variables_json:
            options = variables_json[var_name].get("possible_values", [])
            if options:

                numbered_options = [
                    f"{i+1}) {v}" for i, v in enumerate(options)]

                current_val = str(val_cell.value).strip()
                for opt in numbered_options:
                    if current_val == opt.split(") ", 1)[-1]:
                        val_cell.value = opt
                        break

                if include_dropdowns:
                    options_str = f'"{",".join(numbered_options)}"'
                    if len(options_str) <= 255:  # Limite technique d'Excel
                        dv_val = DataValidation(
                            type="list", formula1=options_str, allow_blank=True)
                        ws.add_data_validation(dv_val)
                        dv_val.add(val_cell)

    ws.column_dimensions['A'].width = 30
    ws.column_dimensions['B'].width = 50
    ws.column_dimensions['C'].width = 40
    ws.column_dimensions['D'].width = 15
    ws.column_dimensions['E'].width = 40

    wb.save(excel_path)
    print(f"✅ Excel generated : {excel_path}")
