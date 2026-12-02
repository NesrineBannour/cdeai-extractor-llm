import pandas as pd
import re
import json
import argparse
from unidecode import unidecode
from pathlib import Path


def normalize_var_name(name):
    return unidecode(str(name)).lower().strip()


# NORMALIZE BOOLEAN OPERATORS SAFELY
def normalize_boolean_operators(cond_text):
    """
    Replace only standalone ET / OU (case-insensitive)
    without touching values like 'Oui' or variable names.
    """
    cond_text = str(cond_text)
    cond_text = re.sub(r"\bET\b", "AND", cond_text, flags=re.IGNORECASE)
    cond_text = re.sub(r"\bOU\b", "OR", cond_text, flags=re.IGNORECASE)
    return cond_text


def tokenize(cond_text):
    cond_text = normalize_boolean_operators(cond_text)
    pattern = r"\(|\)|\bAND\b|\bOR\b|[^()= ]+=[^()]+?(?=\s+AND\b|\s+OR\b|\s*\)|$)"

    tokens = re.findall(pattern, cond_text)
    return [t.strip() for t in tokens]


# RECURSIVE DESCENT PARSER (WITH PRECEDENCE)
def parse_tokens(tokens, norm_map=None):
    """
    Recursive descent parser.
    AND > OR precedence, parentheses supported.
    """

    precedence_map = {"OR": 1, "AND": 2}

    def parse_expression(index, min_prec=0):
        # parse first term
        if tokens[index] == "(":
            lhs, index = parse_expression(index + 1)
            if tokens[index] != ")":
                raise ValueError("Mismatched parentheses")
            index += 1
        else:
            if "=" not in tokens[index]:
                raise ValueError(f"Invalid token: {tokens[index]}")
            var, val = tokens[index].split("=", 1)
            var_name = var.strip()

            # If we have a mapping, we replace by the name in the csv
            if norm_map:
                var_norm = unidecode(var_name).lower()
                var_name = norm_map.get(var_norm, var_name)

            lhs = {"var": var_name, "value": val.strip()}
            index += 1

        # parse operators with precedence
        while index < len(tokens):
            op = tokens[index]
            if op not in precedence_map:
                break
            prec = precedence_map[op]
            if prec < min_prec:
                break

            index += 1  # skip operator
            rhs, index = parse_expression(index, prec + 1)
            lhs = {"type": op, "rules": [lhs, rhs]}

        return lhs, index

    tree, _ = parse_expression(0)
    return tree


def parse_condition(cond_text, norm_map=None):
    if not cond_text or pd.isna(cond_text) or cond_text.strip() == "":
        return None
    tokens = tokenize(cond_text)
    tree = parse_tokens(tokens, norm_map)
    return tree


def csv_to_variables_json(df, json_name_file):
    variables = {}
    norm_map = {unidecode(str(v)).lower().strip(): str(v).strip()
                for v in df["Variables"]}
    for _, row in df.iterrows():
        var = str(row["Variables"]).strip()
        definition = str(row["Définition"]).strip()

        # --- Parse possible values as id,label | id,label ---
        values_raw = str(row.get("Expected value", ""))
        values = []
        for v in values_raw.split("|"):
            if v in ['numeric', 'text']:
                break
            v = v.strip()
            if not v:
                continue
            if "," in v:
                vid, label = v.split(",", 1)
                values.append(label.strip())
            else:
                values.append(v.strip())

        condition = row.get("Condition", "")
        variables[var] = {
            "possible_values": values,
            "multi_value": str(row.get("Multi_value", "")),
            "condition_ast": parse_condition(condition, norm_map) if condition != "Aucune" else None,
        }
        if not pd.isna(definition) and str(definition) != "" and str(definition) != "nan":
            variables[var]['definition'] = definition
        elif not pd.isna(row['Précisions']) and 'definition' not in variables[var]:
            variables[var]['definition'] = str(row['Précisions']).strip()
    # Save JSON
    with open(json_name_file, "w", encoding="utf-8") as f:
        json.dump(variables, f, indent=2, ensure_ascii=False)

    print(f"✅ variables.json generated: variables.json")
    print(f"Total variables: {len(variables)}")


def extract_from_expected_value(expected_values):
    if pd.isna(expected_values) or not isinstance(expected_values, str) or '|' not in expected_values:
        return []

    parts = [p.strip() for p in expected_values.split('|')]
    labels = []
    for p in parts:
        if ',' in p:
            i, label = p.split(',', 1)
            labels.append({'id': i.strip(), "label": label.strip()})
    return labels


def extract_possible_definition_from_values_descriptions(text, expected_values):
    labels = extract_from_expected_value(expected_values)
    possible_values = [elem['label'] for elem in labels]
    if pd.isna(text) or not isinstance(text, str) or text.strip() == "":
        return "\n".join([f"- {v}" for v in possible_values])

    parts = [p.strip() for p in text.split("\n")]
    values_and_descriptions = []
    for v in possible_values:
        found = False
        for p in parts:
            if ":" in p:
                if unidecode(v) == unidecode(p.split(":")[0].strip()):
                    values_and_descriptions.append(f"""- {p.strip()}""")
                    found = True
                    break

        if not found:
            values_and_descriptions.append(f"""- {v}""")
    return "\n".join(values_and_descriptions)


# Build prompt files
def build_prompt(variable_prompt, values_and_descriptions, definition, multi_val):
    task_instruction = ""
    if isinstance(variable_prompt, float) or variable_prompt.endswith("?"):
        if not pd.isna(variable_prompt):
            task_instruction = f"{task_instruction}\n{variable_prompt}".strip()
        if not pd.isna(definition):
            if task_instruction != "":
                task_instruction = "\n".join([task_instruction, definition])
            else:
                task_instruction = f"{task_instruction}\n{definition}".strip()
    else:
        task_instruction = "".join(
            [task_instruction, f"""Votre tâche est d'identifier, dans le texte clinique ci-dessous, la ou les valeurs correspondante à la variable *{variable_prompt}*."""])
        if not isinstance(definition, float):
            task_instruction = "\n".join([task_instruction, definition])

    if not pd.isna(multi_val) and str(multi_val).strip().upper() in ["YES", "TRUE", "OUI", "1"]:
        if str(values_and_descriptions) != '':
            output_format = f"""Retournez une ou plusieurs valeurs parmi la liste des valeurs possibles ci-dessus. Si aucune valeur ne correspond, retournez une liste vide."""
        else:
            output_format = f"""Retournez une ou plusieurs valeurs. Si aucune valeur n'est trouvée, retournez une liste vide."""
    elif str(values_and_descriptions) != '':
        output_format = f"""Retournez uniquement une valeur exacte parmi la liste des valeurs possibles ci-dessus. Si aucune valeur ne correspond, retournez 'None'."""
    else:
        output_format = f"""Retournez uniquement une valeur exacte. Si aucune valeur n'est trouvée, retournez 'None'."""

    if str(values_and_descriptions) != '':
        prompt = "\n".join([task_instruction, f"""
-----------------------------
Liste des valeurs possibles :
{values_and_descriptions}
-----------------------------"""])
    else:
        prompt = "\n".join([task_instruction, f"""
-----------------------------"""])
    return "\n".join([prompt, f"""
Format de sortie : 
{output_format}
"""])


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--variable-file", required=True,
                        help="Path to the CSV file containing all gluco variables")

    parser.add_argument("--output-dir", required=True,
                        help="Path of the generated gluco prompt files")

    parser.add_argument("--variables-json", required=True,
                        help="Name of the generated JSON file")

    args = parser.parse_args()

    output_folder = Path(args.output_dir)
    output_folder.mkdir(parents=True, exist_ok=True)

    df = pd.read_csv(args.variable_file, sep=',')

    df = df[['Variables', 'Définition', 'Expected value', 'Précisions',
             'Value_description', 'Condition', 'Multi_value']]

    df.dropna(how='all', inplace=True)

    csv_to_variables_json(df, args.variables_json)

    for _, row in df.iterrows():
        values_and_descriptions = extract_possible_definition_from_values_descriptions(
            row['Value_description'], row['Expected value'])
        if isinstance(row["Définition"], float) and isinstance(row["Précisions"], float):
            continue

        prompt_text = build_prompt(row['Définition'],
                                   values_and_descriptions, row['Précisions'],
                                   row['Multi_value'])

        filename = output_folder / f"{row['Variables']}.txt"
        with open(filename, "w") as f:
            f.write(prompt_text)

    print("All prompts are generated !")
