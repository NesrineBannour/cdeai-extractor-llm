import argparse
import pandas as pd
import json
import re
import logging
from pathlib import Path

logging.basicConfig(level=logging.INFO, format="%(message)s")
logger = logging.getLogger(__name__)


DEFAULT_KEEP_COLUMNS = ["Age au diagnostic clinique [Mois]", "Age aux 1ers signes [Mois]", "Contexte de l'activité",
                        "Date d'activité", "Date de naissance", "Nom principal Maladie rare", "Sexe du patient", "Statut"]


def parse_args():
    parser = argparse.ArgumentParser(
        description="Generate prompts and variables JSON from BNDMR spreadsheets")
    parser.add_argument("--variable-file", required=True,
                        help="Path to variables CSV")
    parser.add_argument("--values-file", required=True,
                        help="Path to values CSV")
    parser.add_argument("--output-dir", default="generated_prompts_bndmr/",
                        help="Output directory for prompts")
    parser.add_argument("--merged-output", default="merged_bndmr_file.csv",
                        help="Optional path to save merged CSV")
    parser.add_argument("--variables-json", default="Variables_bndmr.json",
                        help="Output path for variables JSON")
    parser.add_argument("--keep-columns", nargs="*",
                        default=DEFAULT_KEEP_COLUMNS,
                        help="Columns to keep (defaults to predefined list). Pass --keep-columns with no args to disable filtering.")
    return parser.parse_args()


# =========================
# Load input files
# =========================

VAR_RENAMES = {
    "VS_statut_diag": "Statut",
    "VS_Contexte": "Contexte de l'activité",
}


def load_and_rename(path: str) -> pd.DataFrame:
    df = pd.read_csv(path, encoding="utf-8", sep=";")
    for old, new in VAR_RENAMES.items():
        df["variable"] = df["variable"].str.replace(old, new, regex=False)
    return df


# =========================
# Condition parsing
# =========================

def normalize_boolean_operators(cond_text: str) -> str:
    cond_text = re.sub(r"\bET\b", "AND", cond_text, flags=re.IGNORECASE)
    cond_text = re.sub(r"\bOU\b", "OR", cond_text, flags=re.IGNORECASE)
    return cond_text


def tokenize(cond_text: str) -> list:
    cond_text = normalize_boolean_operators(cond_text)
    return re.findall(r"\(|\)|AND|OR|[\w\.\-]+=[\w\.\-]+", cond_text)


def parse_tokens(tokens: list) -> dict:
    precedence_map = {"OR": 1, "AND": 2}

    def parse_expression(index, min_prec=0):
        if tokens[index] == "(":
            lhs, index = parse_expression(index + 1)
            if tokens[index] != ")":
                raise ValueError("Mismatched parentheses")
            index += 1
        else:
            if "=" not in tokens[index]:
                raise ValueError(f"Invalid token: {tokens[index]}")
            var, val = tokens[index].split("=", 1)
            lhs = {"var": var.strip(), "value": val.strip()}
            index += 1

        while index < len(tokens):
            op = tokens[index]
            if op not in precedence_map or precedence_map[op] < min_prec:
                break
            index += 1
            rhs, index = parse_expression(index, precedence_map[op] + 1)
            lhs = {"type": op, "rules": [lhs, rhs]}

        return lhs, index

    tree, _ = parse_expression(0)
    return tree


def parse_condition(cond_text):
    if not cond_text or pd.isna(cond_text) or str(cond_text).strip() in ("", "Aucune"):
        return None
    return parse_tokens(tokenize(str(cond_text)))


# =========================
# JSON Variables
# =========================

def build_variables_json(df: pd.DataFrame, output_path: str) -> dict:
    variables = {}
    for var in df["variable"].unique():
        if pd.isna(var):
            continue
        subdf = df[df["variable"] == var]
        row = subdf.iloc[0]

        values_raw = subdf["fr_concept"].dropna().astype(
            str).str.strip().unique().tolist()
        values_raw = [v for v in values_raw if v.lower() != "nan"]

        values = []
        for v in values_raw:
            if "|" in v:
                for part in v.split("|"):
                    part = part.strip()
                    if part in ("numeric", "text") or not part:
                        continue
                    label = part.split(",", 1)[
                        1].strip() if "," in part else part
                    values.append(label)
            else:
                values.append(v)

        condition_raw = row.get("Condition", "")
        variables[var] = {
            "possible_values": values,
            "multi_value": str(row.get("Multi_value", "")),
            "condition_ast": parse_condition(condition_raw) if condition_raw != "Aucune" else None,
        }

    with open(output_path, "w", encoding="utf-8") as f:
        json.dump(variables, f, indent=2, ensure_ascii=False)

    logger.info(
        f"✅ variables.json → {output_path} ({len(variables)} variables)")
    return variables


# =========================
# Prompt creation
# =========================

def format_value_block(row) -> str:
    value = row["fr_concept"]
    if isinstance(value, float):
        return ""
    definition = row.get("fr_definition", "")
    synonym = row.get("synonym", "")
    if isinstance(definition, str) and definition.strip() not in ("", "-"):
        return f"- {value.strip()} : {definition.strip()}"
    if isinstance(synonym, str) and synonym.strip() not in ("", "-"):
        return f"- {value.strip()} : {synonym.strip()}"
    return f"- {value.strip()}"


def build_prompt(variable: str, values: pd.DataFrame, condition, multi_val: bool) -> str:
    value_text = "\n".join(
        block for _, row in values.iterrows()
        if (block := format_value_block(row))
    )
    has_values = bool(value_text)

    lines = [
        f"Votre tâche est d'identifier, dans le texte clinique ci-dessous, la ou les valeurs correspondant à la variable *{variable}*."]

    if not pd.isna(condition):
        lines.append(f"\nRépondez uniquement si {condition}")

    lines.append("\n-------------------------------------------------")

    if has_values:
        lines.append(
            f"\nListe des valeurs possibles et leurs définitions :\n\n{value_text}\n")

        lines.append("-------------------------------------------------")

    if multi_val:
        format_sortie = "Retournez une ou plusieurs valeurs dans une liste avec l'une des valeurs possibles ci-dessus. Si aucune valeur ne correspond, retournez une liste vide."
    elif has_values:
        format_sortie = "Retournez uniquement une valeur exacte parmi la liste des valeurs possibles ci-dessus. Si aucune valeur ne correspond, retournez 'None'."
    else:
        format_sortie = "Retournez uniquement une valeur exacte. Si aucune valeur n'est trouvée, retournez 'None'."

    lines.append(f"\nFormat de sortie :\n\n{format_sortie}\n")
    return "\n".join(lines)


# =========================
# Main
# =========================

def main():
    args = parse_args()
    output_dir = Path(args.output_dir)
    output_dir.mkdir(parents=True, exist_ok=True)

    # Load
    df_vars = load_and_rename(args.variable_file)
    df_vals = load_and_rename(args.values_file)
    df_vals.rename(columns={"fr_defintion": "fr_definition"}, inplace=True)

    # Fix VS_Genre_admin
    merged = pd.merge(df_vars, df_vals, on="variable", how="left")
    merged["variable"] = merged.apply(
        lambda row: row["Description"] if row["variable"] == "VS_Genre_admin" else row["variable"],
        axis=1,
    )

    # Optional column filter
    if args.keep_columns:
        merged = merged[merged["variable"].isin(args.keep_columns)]

    merged = merged.dropna(how="all")

    # Save merged CSV
    if args.merged_output:
        merged.to_csv(args.merged_output, sep=";",
                      encoding="utf-8", index=False)
        logger.info(f"✅ Merged CSV → {args.merged_output}")

    # Generate variables JSON
    build_variables_json(merged, args.variables_json)

    # Generate prompts
    for variable in merged["variable"].unique():
        if pd.isna(variable):
            continue
        subdf = merged[merged["variable"] == variable]
        row = subdf.iloc[0]
        prompt_text = build_prompt(
            variable=str(row["Description"]),
            values=subdf[["fr_concept", "fr_definition", "synonym"]],
            condition=row.get("condition"),
            multi_val=bool(row.get("multi_val")),
        )
        (output_dir / f"{variable}.txt").write_text(prompt_text,
                                                    encoding="utf-8")

    logger.info(f"✅ {merged['variable'].nunique()} prompts → {output_dir}")


if __name__ == "__main__":
    main()
