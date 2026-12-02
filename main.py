import json
import csv
import logging
from pathlib import Path
from src.extractor import Extractor, APIError, ParsingError, ValidationError
from src.schemas import create_simple_pydantic
from src.utils import compute_induced_variable, eval_condition, load_config, load_prompts, setup_logging, format_history_for_log, sanitize_value, convert_to_excel, normalize_outputs, cluster_variables_by_shared_parents, sanitize_raw, save_raw_log_full
from langchain_core.messages import HumanMessage, AIMessage


def run_extraction(clinical_text, variables_json, prompts, extractor, induced_variables, include_confidence, prompt_all):
    resolved = {}
    raw_log = {}
    processed_vars = set()
    total_vars = len(variables_json)
    clusters = cluster_variables_by_shared_parents(variables_json)

    while len(processed_vars) < total_vars:
        progress = False

        for parent_set, children in clusters.items():
            if not all(p in resolved for p in parent_set):
                continue

            cluster_todo = [c for c in children if c not in processed_vars]
            if not cluster_todo:
                continue

            # --- SESSION START: RESET HISTORY ---
            is_root_cluster = (len(parent_set) == 0)
            cluster_history = []

            if not is_root_cluster:
                context_lines = []
                for p in parent_set:
                    # If prompt_all is True and we are processing a cluster whose condition is FALSE,
                    # we do not provide the parent's answer to avoid biasing the LLM.
                    # else The parent is added to the history ONLY if the condition
                    # for this cluster is met.

                    # Find a child variable to test the cluster's overall condition.
                    sample_child = children[0]
                    condition_met = eval_condition(
                        variables_json[sample_child]["condition_ast"], resolved)

                    if condition_met:
                        context_lines.append(f"{p}={resolved[p]}")

                if context_lines:
                    p_context = "CONTEXTE : " + ", ".join(context_lines)
                    cluster_history.append(AIMessage(content=p_context))

            for var in cluster_todo:
                # 1. Induced variable
                if induced_variables and var in induced_variables:
                    val = compute_induced_variable(
                        resolved, induced_variables[var])
                    resolved[var] = val
                    processed_vars.add(var)
                    if not is_root_cluster:
                        cluster_history.append(
                            AIMessage(content=f"Variable {var} établie à {val}"))
                    progress = True
                    continue

                # 2. Condition check (AST)
                condition_met = eval_condition(
                    variables_json[var]["condition_ast"], resolved)
                if not condition_met and not prompt_all:
                    resolved[var] = "_"
                    if include_confidence:
                        resolved[f"{var}_confidence"] = "_"
                    processed_vars.add(var)
                    progress = True
                    continue

                # 3. LLM EXTRACTION
                if var in prompts:
                    # 1. HISTORY LOG (before LLM call)
                    hist_str = format_history_for_log(cluster_history)
                    logging.info(
                        f"--- HISTORY SENT TO MODEL FOR '{var}' ---\n{hist_str}")
                    logging.info(
                        f"--- CURRENT INSTRUCTION FOR '{var}' ---\n{prompts[var]}")

                    meta = variables_json[var]
                    schema = create_simple_pydantic(
                        var, meta, include_confidence)

                    output = None
                    val_clean = "ERREUR"

                    try:
                        print(f"DEBUG: Sending {var} to the LLM...")
                        output = extractor.extract(
                            text=clinical_text,
                            prompt_template=prompts[var],
                            history=cluster_history,
                            schema=schema
                        )
                        logging.info(f"DEBUG: output {output}")
                        val_clean = normalize_outputs(output.value)
                        resolved[var] = val_clean
                        log_msg = f"LOG [Result]  | Variable: {var} | Value: {val_clean}"
                        was_partial = getattr(
                            output, "_was_partial_repair", False)

                        if include_confidence:
                            if was_partial:
                                resolved[f"{var}_confidence"] = "ERREUR_JSON"
                                raw_log[var] = {"status": "OK_REPAIRED", "raw_text": None,
                                                "error_type": None, "error_msg": None}
                                log_msg = f"LOG [Repared result] | Variable: {var} | Value: {val_clean} | Confidence: ERREUR_JSON"
                            else:
                                conf_val = getattr(output, "confidence", None)
                                if hasattr(conf_val, 'value'):
                                    conf_val = conf_val.value
                                resolved[f"{var}_confidence"] = conf_val
                                raw_log[var] = {"status": "OK", "raw_text": None,
                                                "error_type": None, "error_msg": None}
                                log_msg = f"LOG [Result]  | Variable: {var} | Value: {val_clean} | Confidence: {conf_val}"
                        else:
                            raw_log[var] = {
                                "status": "OK_REPAIRED" if was_partial else "OK",
                                "raw_text": None, "error_type": None, "error_msg": None
                            }
                            log_msg = f"LOG [Result]  | Variable: {var} | Value: {val_clean}"

                        logging.info(log_msg)
                    except APIError as e:
                        val_clean = "ERREUR_API"
                        resolved[var] = val_clean
                        if include_confidence:
                            resolved[f"{var}_confidence"] = val_clean
                        raw_log[var] = {"status": "ERROR", "raw_text": e.raw_text,
                                        "error_type": "API", "error_msg": str(e)}
                        logging.error(
                            f"LOG [API Error] | Variable: {var} | Msg: {e}")
                    except ParsingError as e:
                        val_clean = "ERREUR_JSON"
                        resolved[var] = val_clean
                        if include_confidence:
                            resolved[f"{var}_confidence"] = val_clean
                        raw_log[var] = {"status": "ERROR", "raw_text": e.raw_text,
                                        "error_type": "JSON", "error_msg": str(e)}
                        logging.error(
                            f"LOG [JSON error] | Variable: {var} | Msg: {e}")
                    except ValidationError as e:
                        val_clean = "ERREUR_VALIDATION"
                        resolved[var] = val_clean
                        if include_confidence:
                            resolved[f"{var}_confidence"] = val_clean
                        raw_log[var] = {"status": "ERROR", "raw_text": e.raw_text,
                                        "error_type": "VALIDATION", "error_msg": str(e)}
                        logging.error(
                            f"LOG [Validation error] | Variable: {var} | Msg: {e}")
                    except Exception as e:
                        val_clean = "ERREUR_INCONNUE"
                        resolved[var] = val_clean
                        if include_confidence:
                            resolved[f"{var}_confidence"] = val_clean
                        raw_log[var] = {"status": "ERROR", "raw_text": None,
                                        "error_type": "UNKNOWN", "error_msg": str(e)}
                        logging.error(
                            f"LOG [Unknown error] | Variable: {var} | Msg: {e}")

                    # --- MISE À JOUR DE L'HISTORIQUE ---
                    if not is_root_cluster:
                        instruct = prompts[var].split("-----")[0].strip()
                        cluster_history.append(
                            HumanMessage(content=f"{instruct}"))
                        if isinstance(val_clean, str) and val_clean.startswith("ERREUR"):
                            cluster_history.append(
                                AIMessage(content="Réponse: information non disponible pour cette variable."))
                        else:
                            cluster_history.append(
                                AIMessage(content=f"Réponse: {val_clean}"))

                    processed_vars.add(var)
                    progress = True
        if not progress:
            unresolved = set(variables_json.keys()) - processed_vars
            logging.error(
                f"Deadlock detected — unresolved variables : {unresolved}")
            break
    return resolved, raw_log


def main():
    config = load_config()
    extractor = Extractor(config)
    data_dir = Path(config['pipeline']['data_dir'])
    include_confidence = config['prompts']['include_confidence']
    prompts = load_prompts(
        Path(config['pipeline']['prompts_dir']), include_confidence)
    json_variables_file = json.load(
        open(config['pipeline']['json_variables_file'], encoding="UTF-8"))

    if 'induced_variables' in config:
        induced_variables = config['induced_variables']
    extraction_output = config['pipeline']['extraction_output']
    extraction_logs = config['pipeline']['extraction_logs']
    prompt_all = config['prompts'].get('prompt_all_variables', False)
    model_name = config['llm']['model_name']
    include_list = config['pipeline'].get('include_possible_values_list', True)

    setup_logging(extraction_logs, model_name, include_confidence,
                  config['pipeline']['data_dir'], prompt_all)

    # Column configuration as the Gold file
    fieldnames = ["report_name", "Variables", "Value",
                  "Confidence", "Comment", "Status", "Raw_output"]

    data_tag = Path(config['pipeline']['data_dir']).name

    output_dir = Path(extraction_output.strip())
    output_dir.mkdir(parents=True, exist_ok=True)
    output_csv = output_dir / \
        f"final_results_{model_name}_{data_tag}_Conf{include_confidence}_allPrompts{prompt_all}.csv"
    output_excel = output_dir / \
        f"final_results_{model_name}_{data_tag}_Conf{include_confidence}_allPrompts{prompt_all}.xlsx"

    BATCH_SIZE = 10
    buffer_rows = []
    raw_dir = Path(extraction_logs) / "raw_logs"

    with open(output_csv, mode='w', newline='', encoding='utf-8-sig') as csvfile:
        writer = csv.DictWriter(csvfile, fieldnames=fieldnames, delimiter=';')
        writer.writeheader()

        for file_path in data_dir.glob("*.txt"):
            logging.info(f">>> Starting file processing : {file_path.name}")
            with open(file_path, "r", encoding="utf-8") as f:
                clinical_text = f.read()

            results, raw_log = run_extraction(
                clinical_text, json_variables_file, prompts, extractor,
                induced_variables, include_confidence, prompt_all=prompt_all
            )

            saved_path = save_raw_log_full(
                raw_log, file_path, raw_dir, model_name)
            if saved_path:
                logging.info(
                    f"Problems detected, raw_log saved : {saved_path}")

            is_first_var = True
            for var_name in json_variables_file.keys():
                log_entry = raw_log.get(var_name, {})
                buffer_rows.append({
                    "report_name": file_path.name if is_first_var else "",
                    "Variables": var_name,
                    "Value": sanitize_value(results.get(var_name, "_")),
                    "Confidence": results.get(f"{var_name}_confidence", "_"),
                    "Comment": "",
                    "Status": log_entry.get("status", ""),
                    "Raw_output": sanitize_raw(log_entry.get("raw_text")),
                })
                is_first_var = False

            if len(buffer_rows) >= BATCH_SIZE:
                writer.writerows(buffer_rows)
                buffer_rows.clear()

        if buffer_rows:
            writer.writerows(buffer_rows)

    print(f"Extraction completed. Results saved to {output_csv}")
    if Path(output_csv).exists():
        logging.info(f"Excel conversion (Dropdown lists: {include_list})")
        convert_to_excel(
            csv_path=output_csv,
            excel_path=output_excel,
            variables_json=json_variables_file,
            include_dropdowns=include_list,
            # num_filled_reports=5
        )

    print("Done !")


if __name__ == "__main__":
    main()
