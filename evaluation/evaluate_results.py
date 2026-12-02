import sys
import re
import os
import argparse
import warnings
import unicodedata
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from rapidfuzz import fuzz
from openpyxl import load_workbook
import pandas as pd
from collections import defaultdict
import calendar
import math
import logging
from typing import Callable, Optional, Pattern
from text_to_num import text2num
import numpy as np
import io
import contextlib
import json
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Font, Alignment
from openpyxl.utils import get_column_letter

logger = logging.getLogger(__name__)


try:
    from src.utils import eval_condition
except ImportError:
    sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
    from src.utils import eval_condition


warnings.filterwarnings("ignore")


_EXACT_ORDER = ["tres basse", "basse", "haute", "tres haute"]
_BINARY_ORDER = ["LOW", "HIGH"]

CONF_BINARY_MAP = {
    "tres basse": "LOW",
    "basse":      "LOW",
    "haute":      "HIGH",
    "tres haute": "HIGH",
}
NULL_MARKER = "_"
NON_DETERMINE_TOKEN = "non determine"


def binarize_conf(val: str | None) -> str | None:
    if val is None:
        return None
    return CONF_BINARY_MAP.get(normalize(val), val)


def print_section(title: str):
    print(f"\n{'='*62}\n  {title}\n{'='*62}")


def _strip_accents(s: str) -> str:
    return "".join(
        c for c in unicodedata.normalize("NFD", s)
        if unicodedata.category(c) != "Mn"
    )


def _roman_to_int(s: str) -> int | None:
    roman_vals = {'i': 1, 'v': 5, 'x': 10}
    if not s or not re.fullmatch(r'[ivx]+', s):
        return None
    total, prev = 0, 0
    for c in reversed(s):
        v = roman_vals[c]
        total += -v if v < prev else v
        prev = max(prev, v)
    return total


def _normalize_roman_numerals(s: str) -> str:
    def repl(m):
        val = _roman_to_int(m.group(0))
        return str(val) if val is not None else m.group(0)
    return re.sub(r'\b[ivx]+\b', repl, s)


def _normalize_written_numbers(s: str) -> str:

    def try_convert(token: str) -> str:
        candidate = token.replace('_', '-')
        try:
            return str(text2num(candidate, lang='fr'))
        except (ValueError, TypeError):
            return token

    tokens = s.split(' ')
    return ' '.join(try_convert(t) for t in tokens)


def normalize(val):
    if val is None or (not isinstance(val, (datetime, pd.Timestamp)) and pd.isna(val)):
        return None

    if isinstance(val, list):
        out = [normalize(v) for v in val]
        out = [v for v in out if v is not None]
        return sorted(out, key=str) if out else None

    s = str(val).strip()
    if not s:
        return None

    s = _strip_accents(s.lower())
    s = _normalize_roman_numerals(s)
    s = _normalize_written_numbers(s)

    s = s.replace("\u2026", "...")
    if s in {"na", "nd", "n/a"}:
        return None

    s = re.sub(r"^\d+[\)\.]\s*", "", s)
    s = re.sub(r",\s*\d+[\)\.]\s*", ", ", s)
    s = " ".join(s.split())

    return s if s else None


def split_values(val):
    if val is None:
        return []
    return [v.strip() for v in str(val).split(",") if v.strip()]


def _extract_numbers(s: str) -> list[float]:
    nums = re.findall(r'\d+(?:[.,]\d+)?', str(s))
    return sorted([float(n.replace(',', '.')) for n in nums])


def detect_non_determine_vars(variables_json: dict) -> set:
    """
    Detect variables with "Non déterminé" as valid choice in the 'possible_values'
    field in the JSON file.
    """
    if not variables_json:
        return set()

    vars_with_nd = set()
    for var, meta in variables_json.items():
        possible_values = meta.get("possible_values", [])
        normalized_choices = {normalize(v) for v in possible_values if v}
        if NON_DETERMINE_TOKEN in normalized_choices:
            vars_with_nd.add(normalize(var))

    return vars_with_nd


@dataclass(frozen=True)
class FuzzyDate:
    day:   int | None
    month: int | None
    year:  int | None

    MONTHS_FR = {
        "jan": 1, "janv": 1, "janvier": 1, "feb": 2, "fev": 2, "fevrier": 2,
        "mar": 3, "mars": 3, "apr": 4, "avr": 4, "avril": 4, "may": 5, "mai": 5,
        "jun": 6, "juin": 6, "jul": 7, "juil": 7, "juillet": 7, "aug": 8, "aou": 8,
        "aout": 8, "sep": 9, "sept": 9, "septembre": 9, "oct": 10, "octobre": 10,
        "nov": 11, "novembre": 11, "dec": 12, "decembre": 12,
    }

    def matches(self, other: "FuzzyDate") -> bool:
        for self_val, other_val in [(self.day, other.day), (self.month, other.month), (self.year, other.year)]:
            if self_val is not None and other_val is not None:
                if self_val != other_val:
                    return False
        return True

    def __repr__(self):
        parts = []
        if self.day is not None:
            parts.append(f"day={self.day}")
        if self.month is not None:
            parts.append(f"month={self.month}")
        if self.year is not None:
            parts.append(f"year={self.year}")
        return f"FuzzyDate({', '.join(parts)})"

    def __eq__(self, other):
        if not isinstance(other, FuzzyDate):
            return False
        return self.matches(other)

    def __hash__(self):
        return hash(self.year)


def _yy_to_year(yy: int) -> int:
    """
    2-digit year into 4-digit year.
      yy <= current year → 2000s
      yy >  current year → 1900s
    """
    current_yy = datetime.now().year % 100
    if yy <= current_yy:
        return 2000 + yy   # 21 → 2021, 24 → 2024
    else:
        return 1900 + yy   # 98 → 1998, 75 → 1975


def _valid_day(day: int, month: Optional[int], year: Optional[int]) -> bool:
    if not (1 <= day <= 31):
        return False
    if month is not None and 1 <= month <= 12:
        ref_year = year if year is not None else 2000
        _, last_day = calendar.monthrange(ref_year, month)
        return day <= last_day
    return True


def _handle_iso(m: re.Match) -> Optional["FuzzyDate"]:
    year, month, day = int(m.group("y")), int(m.group("mo")), int(m.group("d"))
    if 1 <= month <= 12 and _valid_day(day, month, year):
        return FuzzyDate(day, month, year)
    return None


def _handle_dmy(m: re.Match) -> Optional["FuzzyDate"]:
    day, month, year = int(m.group("d")), int(m.group("mo")), int(m.group("y"))
    if year < 100:
        year = _yy_to_year(year)
    if 1 <= month <= 12 and _valid_day(day, month, year):
        return FuzzyDate(day, month, year)
    return None


def _handle_my(m: re.Match) -> Optional["FuzzyDate"]:
    month, year = int(m.group("mo")), int(m.group("y"))
    if 1 <= month <= 12:
        return FuzzyDate(None, month, year)
    return None


def _handle_ambiguous_2digit(m: re.Match) -> Optional["FuzzyDate"]:
    """Ambiguous 'dd/mm' vs 'mm/yy' (ex: '12/21', '21/12', '12/07')."""
    part1, part2 = int(m.group("p1")), int(m.group("p2"))
    part1_valid_month = 1 <= part1 <= 12
    part2_valid_month = 1 <= part2 <= 12
    part1_valid_day = 1 <= part1 <= 31

    if not part1_valid_month and part2_valid_month and part1_valid_day:
        # "21/12" -> 21 not a month -> day -> dd/mm
        return FuzzyDate(part1, part2, None)
    elif part1_valid_month and not part2_valid_month:
        # "12/21" -> 21 not a month -> year -> mm/yy
        return FuzzyDate(None, part1, _yy_to_year(part2))
    elif part1_valid_month and part2_valid_month:
        # ambigu -> convention dd/mm per default
        return FuzzyDate(part1, part2, None)
    return None


def _handle_year_only(m: re.Match) -> "FuzzyDate":
    return FuzzyDate(None, None, int(m.group("y")))


def _make_month_name_year(months: dict) -> Callable[[re.Match], Optional["FuzzyDate"]]:
    def handler(m: re.Match) -> Optional["FuzzyDate"]:
        month_str = m.group("mo")
        if month_str in months:
            return FuzzyDate(None, months[month_str], int(m.group("y")))
        return None
    return handler


def _make_month_yy(months: dict) -> Callable[[re.Match], Optional["FuzzyDate"]]:
    def handler(m: re.Match) -> Optional["FuzzyDate"]:
        month_str = m.group("mo")
        if month_str in months:
            return FuzzyDate(None, months[month_str], _yy_to_year(int(m.group("y"))))
        return None
    return handler


def _make_month_only(months: dict) -> Callable[[re.Match], Optional["FuzzyDate"]]:
    def handler(m: re.Match) -> Optional["FuzzyDate"]:
        month_str = m.group("mo")
        if month_str in months:
            return FuzzyDate(None, months[month_str], None)
        return None
    return handler


def _make_day_month_year(months: dict) -> Callable[[re.Match], Optional["FuzzyDate"]]:
    def handler(m: re.Match) -> Optional["FuzzyDate"]:
        day, month_str, year = int(m.group("d")), m.group(
            "mo"), int(m.group("y"))
        if month_str in months and _valid_day(day, months[month_str], year):
            return FuzzyDate(day, months[month_str], year)
        return None
    return handler


def _make_day_month(months: dict) -> Callable[[re.Match], Optional["FuzzyDate"]]:
    def handler(m: re.Match) -> Optional["FuzzyDate"]:
        day, month_str = int(m.group("d")), m.group("mo")
        if month_str in months and _valid_day(day, months[month_str], None):
            return FuzzyDate(day, months[month_str], None)
        return None
    return handler


def _handle_dm(m: re.Match) -> Optional["FuzzyDate"]:
    day, month = int(m.group("d")), int(m.group("mo"))
    if 1 <= month <= 12 and _valid_day(day, month, None):
        return FuzzyDate(day, month, None)
    return None


def _build_patterns(months: dict) -> list[tuple[Pattern, Callable]]:
    return [
        # yyyy-mm-dd [hh:mm[:ss]]
        (re.compile(
            r"(?P<y>\d{4})(?P<sep>[/\-.])(?P<mo>\d{1,2})(?P=sep)(?P<d>\d{1,2})"
            r"(?:[ T]\d{2}:\d{2}(?::\d{2})?)?"),
         _handle_iso),

        # dd-mm-yyyy / dd-mm-yy
        (re.compile(
            r"(?P<d>\d{1,2})(?P<sep>[/\-.])(?P<mo>\d{1,2})(?P=sep)(?P<y>\d{2,4})"),
         _handle_dmy),

        # mm/yyyy
        (re.compile(r"(?P<mo>\d{1,2})[/\-.](?P<y>\d{4})"), _handle_my),

        # mm/yy or dd/mm
        (re.compile(
            r"(?P<p1>\d{1,2})[/\-.](?P<p2>\d{2})(?!\d)"), _handle_ambiguous_2digit),

        # yyyy
        (re.compile(r"(?P<y>\d{4})"), _handle_year_only),

        # "sept 2021"
        (re.compile(
            r"(?P<mo>[a-z]+)\.?\s+(?P<y>\d{4})"), _make_month_name_year(months)),

        # "sept/2021"
        (re.compile(
            r"(?P<mo>[a-z]+)\.?/(?P<y>\d{4})"), _make_month_name_year(months)),

        # "jan21"
        (re.compile(r"(?P<mo>[a-z]+)(?P<y>\d{2})"), _make_month_yy(months)),

        # "dec." seul
        (re.compile(r"(?P<mo>[a-z]+)\.?"), _make_month_only(months)),

        # "7 décembre 2021"
        (re.compile(r"(?P<d>\d{1,2})\s+(?P<mo>[a-z]+)\.?\s+(?P<y>\d{4})"),
         _make_day_month_year(months)),

        # "7 décembre"
        (re.compile(
            r"(?P<d>\d{1,2})\s+(?P<mo>[a-z]+)\.?"), _make_day_month(months)),

        # dd/mm
        (re.compile(r"(?P<d>\d{1,2})[/\-.](?P<mo>\d{1,2})"), _handle_dm),
    ]


_PATTERNS: list[tuple[Pattern, Callable]] = []


def _get_patterns() -> list[tuple[Pattern, Callable]]:
    global _PATTERNS
    if not _PATTERNS:
        _PATTERNS = _build_patterns(FuzzyDate.MONTHS_FR)
    return _PATTERNS


def parse_fuzzy_date(val: str) -> "FuzzyDate | None":
    if val is None:
        return None
    if isinstance(val, str) and val.strip().lower() in {"na", "nd", "n/a"}:
        return None
    if isinstance(val, float) and math.isnan(val):
        return None
    s = str(val).strip().lower()
    s = unicodedata.normalize("NFD", s)
    s = "".join(c for c in s if unicodedata.category(c) != "Mn")

    for pattern, handler in _get_patterns():
        m = pattern.fullmatch(s)
        if m:
            result = handler(m)
            if result is not None:
                return result

    logger.debug("Date not recognized: %r", val)
    return None


def to_fuzzy_date_or_str(val: str):
    parsed = parse_fuzzy_date(val)
    return parsed if parsed is not None else val


def is_date_variable(var_name: str) -> bool:
    """True if the name of the variable contains 'date'."""
    return "date" in normalize(var_name)


# ══════════════════════════════════════════════════════════════════════════════
# FILE LOADING
# ══════════════════════════════════════════════════════════════════════════════
def load_file(filepath, has_confidence=False):
    df = pd.read_excel(filepath, dtype=str)
    df.columns = [c.strip() for c in df.columns]
    print(f"  → Colonnes brutes : {list(df.columns)}")

    rename_map = {}
    for col in df.columns:
        cl = col.lower().strip()
        if "report_name" not in rename_map.values() and any(k in cl for k in ("report", "fichier", "filename", "file", "nom")):
            rename_map[col] = "report_name"
        elif "variable" not in rename_map.values() and any(k in cl for k in ("variable", "var", "champ", "field", "label", "variables")):
            rename_map[col] = "variable"
        elif "value" not in rename_map.values() and any(k in cl for k in ("value", "valeur", "val")):
            rename_map[col] = "value"
        elif has_confidence and "confidence" not in rename_map.values() and any(k in cl for k in ("confiance", "confidence", "conf", "score")):
            rename_map[col] = "confidence"

    df = df.rename(columns=rename_map)
    df["report_name"] = df["report_name"].replace(
        r"^\s*$", pd.NA, regex=True).ffill()

    keep_cols = ["report_name", "variable", "value"]
    if has_confidence and "confidence" in df.columns:
        keep_cols.append("confidence")

    df = df[keep_cols].copy()

    df["report_name"] = df["report_name"].apply(normalize)
    df["variable"] = df["variable"].apply(normalize)
    df["value"] = df["value"].apply(normalize)

    if "confidence" in df.columns:
        df["confidence"] = df["confidence"].apply(normalize)
        df["confidence"] = df["confidence"].apply(
            lambda x: re.sub(r"^confiance\s+", "",
                             x).strip() if isinstance(x, str) else x
        )

    df["report_name"] = df["report_name"].apply(
        lambda x: x if x is None else (
            x.strip() if x.strip().endswith(".txt") else x.strip() + ".txt")
    )

    df = df.dropna(subset=["report_name", "variable"]).reset_index(drop=True)
    return df


_NON_CHOICE_TOKENS = {"", "nan", "none", "null", "numeric", "text", "texte",

                      "libre", "free text"}


def _has_real_choices(meta: dict) -> bool:
    """True if the specification lists at least one real possible value.

    Placeholder tokens ('nan', 'numeric', 'text'...) do not count."""

    for c in (meta.get("possible_values") or []):

        n = normalize(c)

        if n is not None and n not in _NON_CHOICE_TOKENS:

            return True

    return False


def detect_freetext_variables(df: pd.DataFrame,
                              variables_json: dict = None) -> tuple[set, set, set]:

    if variables_json:
        categorical_vars, freetext_vars_all, json_multi = set(), set(), set()
        for var, meta in variables_json.items():
            v = normalize(var)
            (categorical_vars if _has_real_choices(
                meta) else freetext_vars_all).add(v)
            if str(meta.get("multi_value", "")).strip().lower() in {"true", "yes", "oui", "1"}:
                json_multi.add(v)
        # Multi categorical : dropdown Excel + multi_value=True
        categorical_multi_vars = json_multi & categorical_vars

        # Multi free text : no dropdown + multi_value=True
        freetext_multi_vars = json_multi & freetext_vars_all

        # Single categorical : dropdown but no multi
        categorical_single_vars = categorical_vars - categorical_multi_vars

        # Single free text : no dropdown and not multi
        freetext_single_vars = freetext_vars_all - freetext_multi_vars

    else:
        categorical_single_vars = categorical_vars
        categorical_multi_vars = set()
        max_per_var = (
            df[df["variable"].isin(freetext_vars_all)]
            .groupby(["report_name", "variable"])["value"]
            .apply(lambda x: sum(len(split_values(v)) for v in x if v))
            .groupby("variable")
            .max()
        )
        freetext_single_vars = {v for v in freetext_vars_all
                                if max_per_var.get(v, 1) <= 1}
        freetext_multi_vars = freetext_vars_all - freetext_single_vars

    print(
        f"  Categorical Single : {sorted(categorical_single_vars), len(categorical_single_vars)}")
    print(
        f"  Categorical Multi  : {sorted(categorical_multi_vars), len(categorical_multi_vars)}")
    print(
        f"  FreeText Single    : {sorted(freetext_single_vars), len(freetext_single_vars)}")
    print(
        f"  FreeText Multi     : {sorted(freetext_multi_vars), len(freetext_multi_vars)}")

    return (
        freetext_single_vars,
        freetext_multi_vars,
        categorical_single_vars,
        categorical_multi_vars,
    )


def match_report_names(reports_gt: set, reports_pred: set, threshold: int = 90) -> tuple[dict, set]:
    mapping, unmatched = {}, set()
    for p in reports_pred:
        best_s, best_g = 0, None
        for g in reports_gt:
            s = fuzz.ratio(str(p), str(g))
            if s > best_s:
                best_s, best_g = s, g
        if best_s >= threshold and best_g:
            mapping[p] = best_g
        else:
            unmatched.add(p)
    return mapping, unmatched


def align_report_names(df_pred: pd.DataFrame, mapping: dict) -> pd.DataFrame:
    df_pred = df_pred.copy()
    df_pred["report_name"] = df_pred["report_name"].apply(
        lambda x: mapping.get(x, x))
    return df_pred


def build_sets(df_gt: pd.DataFrame, df_pred: pd.DataFrame) -> tuple:
    gt_set, pred_set, orig_gt, orig_pred = set(), set(), {}, {}
    for _, row in df_gt.iterrows():
        for val in split_values(row["value"]):
            if val == NULL_MARKER:
                continue
            f_val = to_fuzzy_date_or_str(
                val) if is_date_variable(row["variable"]) else val
            key = (row["report_name"], row["variable"], f_val)
            gt_set.add(key)
            orig_gt[key] = val
    for _, row in df_pred.iterrows():
        for val in split_values(row["value"]):
            if val == NULL_MARKER:
                continue
            f_val = to_fuzzy_date_or_str(
                val) if is_date_variable(row["variable"]) else val
            key = (row["report_name"], row["variable"], f_val)
            pred_set.add(key)
            orig_pred[key] = val
    return gt_set, pred_set, orig_gt, orig_pred


def compute_metrics(tp: int, fp: int, fn: int) -> tuple:
    precision = tp / (tp + fp) if (tp + fp) > 0 else 0.0
    recall = tp / (tp + fn) if (tp + fn) > 0 else 0.0
    f1 = (2 * precision * recall / (precision + recall)
          if (precision + recall) > 0 else 0.0)
    jaccard = tp / (tp + fp + fn) if (tp + fp + fn) > 0 else 0.0
    return round(precision, 4), round(recall, 4), round(f1, 4), round(jaccard, 4)


def _fuzz_ratio(a: str, b: str) -> float:
    a, b = str(a), str(b)
    len_ratio = min(len(a), len(b)) / max(len(a), len(b)
                                          ) if max(len(a), len(b)) > 0 else 1.0
    if len_ratio < 0.75:
        return max(fuzz.ratio(a, b), fuzz.partial_ratio(a, b))
    return fuzz.ratio(a, b)


def _values_score(a, b, is_free_text: bool = False, threshold: int = 85) -> tuple[bool, float]:
    if isinstance(a, FuzzyDate) and isinstance(b, FuzzyDate):
        return a.matches(b), 100.0 if a.matches(b) else 0.0

    if is_free_text:
        nums_a = _extract_numbers(a)
        nums_b = _extract_numbers(b)

        if nums_a or nums_b:
            if nums_a != nums_b:
                return False, 0.0

        score = _fuzz_ratio(str(a), str(b))
        return score >= threshold, float(score)

    return a == b, 100.0 if a == b else 0.0


def fuzzy_match(gt_set: set, pred_set: set, freetext_vars: set = None):
    freetext_vars = freetext_vars or set()
    gt_list, pred_list = list(gt_set), list(pred_set)
    used_gt, used_pred, tp_pairs = set(), set(), []

    gt_index = defaultdict(list)
    for j, (r, v, val) in enumerate(gt_list):
        gt_index[(r, v)].append((j, val))

    for i, (r_p, v_p, val_p) in enumerate(pred_list):
        is_free_text = v_p in freetext_vars
        for j, val_g in gt_index[(r_p, v_p)]:
            if j in used_gt:
                continue
            matched, _ = _values_score(val_p, val_g, is_free_text=is_free_text)
            if matched:
                tp_pairs.append((pred_list[i], gt_list[j]))
                used_gt.add(j)
                used_pred.add(i)
                break
    return tp_pairs, gt_set - {g for _, g in tp_pairs}, pred_set - {p for p, _ in tp_pairs}


def metrics_from_fuzzy(gt_set: set, pred_set: set, match_fn=None) -> tuple:
    fn = match_fn if match_fn is not None else fuzzy_match
    tp_pairs, fn_set, fp_set = fn(gt_set, pred_set)
    p, r, f, acc = compute_metrics(len(tp_pairs), len(fp_set), len(fn_set))
    m = {"TP": len(tp_pairs), "FP": len(fp_set), "FN": len(
        fn_set), "Precision": p, "Recall": r, "F1": f, "Jaccard": acc}
    return m, fn_set, fp_set, tp_pairs


def compute_nd_void_pairs(df_gt_v: pd.DataFrame, df_pred_v: pd.DataFrame,
                          vars_with_non_determine: set) -> set:
    """
    Detect solely paris (report, variable), in which Gold/pred
    is empty/empty, empty/ND(undetermined) or ND/empty
    - for variables with ND as a valid choice

    EXCLUDE explicitly ND/ND, which is a true positive,
    not an excluded pair in evaluation.
    """
    def _get_map(df):
        return dict(zip(zip(df["report_name"], df["variable"]), df["value"]))

    gt_map = _get_map(df_gt_v)
    pred_map = _get_map(df_pred_v)

    all_keys = set(gt_map) | set(pred_map)
    result = set()

    for r, v in all_keys:
        gt_raw = gt_map.get((r, v), NULL_MARKER)
        pred_raw = pred_map.get((r, v), NULL_MARKER)
        is_nd_var = v in vars_with_non_determine

        gt_is_void = (gt_raw == NULL_MARKER)
        pred_is_void = (pred_raw == NULL_MARKER)
        gt_is_nd = is_nd_var and gt_raw == NON_DETERMINE_TOKEN
        pred_is_nd = is_nd_var and pred_raw == NON_DETERMINE_TOKEN

        # ── Excluded cases : empty/empty, empty/ND, ND/empty ───────────
        if gt_is_void and pred_is_void:
            result.add((r, v))
        elif gt_is_void and pred_is_nd:
            result.add((r, v))
        elif gt_is_nd and pred_is_void:
            result.add((r, v))

    return result


def build_gt_empty_pairs(df_gt_full: pd.DataFrame) -> set:
    return set(zip(
        df_gt_full[df_gt_full["value"] == NULL_MARKER]["report_name"],
        df_gt_full[df_gt_full["value"] == NULL_MARKER]["variable"]
    ))


# MONO-VALUE
def classify_single_value_pairs(df_gt_v: pd.DataFrame, df_pred_v: pd.DataFrame,
                                single_value_vars: set, freetext_vars: set,
                                vars_with_non_determine: set,
                                threshold: int = 85) -> pd.DataFrame:
    """
    Classify each single-valued (report, variable) pair as VP / VN / FP_pur / FN_pur / Mismatch.

    "Non déterminé" (ND) rules, only for variables where ND is a valid choice (reference / prediction):
    ND / ND        -> VP   (the model reproduces the annotator's decision)
    empty / empty  -> VN
    empty / ND     -> VN
    ND / empty     -> VN
    ND / value     -> Mismatch
    value / ND     -> Mismatch
    value / value  -> VP or Mismatch, depending on (fuzzy) matching
    """
    def _build_map(df, label):
        sub = df[df["variable"].isin(single_value_vars)]
        dupes = sub.duplicated(subset=["report_name", "variable"], keep=False)
        if dupes.any():
            n = sub[dupes].groupby(["report_name", "variable"]).ngroups
            print(f"  ⚠  {label} : {n} duplicated single-valued pairs "
                  f"— last one kept")
        return dict(zip(zip(sub["report_name"], sub["variable"]), sub["value"]))

    gt_map = _build_map(df_gt_v, "GT")
    pred_map = _build_map(df_pred_v, "Pred")
    all_keys = set(gt_map) | set(pred_map)
    rows = []

    for r, v in all_keys:
        gt_raw = gt_map.get((r, v), NULL_MARKER)
        pred_raw = pred_map.get((r, v), NULL_MARKER)
        is_free_text = v in freetext_vars
        is_date = is_date_variable(v)
        is_nd_var = v in vars_with_non_determine

        gt_is_empty_token = (gt_raw == NULL_MARKER)
        pred_is_empty_token = (pred_raw == NULL_MARKER)

        gt_nd = is_nd_var and gt_raw == NON_DETERMINE_TOKEN
        pred_nd = is_nd_var and pred_raw == NON_DETERMINE_TOKEN

        gt_val = to_fuzzy_date_or_str(gt_raw) if (
            is_date and not gt_is_empty_token) else gt_raw
        pred_val = to_fuzzy_date_or_str(pred_raw) if (
            is_date and not pred_is_empty_token) else pred_raw

        if gt_nd and pred_nd:
            category = "VP"
        elif gt_is_empty_token and (pred_is_empty_token or pred_nd):
            category = "VN"
        elif gt_nd and pred_is_empty_token:
            category = "VN"
        elif gt_is_empty_token and not pred_is_empty_token:
            category = "FP_pur"
        elif not gt_is_empty_token and pred_is_empty_token:
            category = "FN_pur"
        elif gt_nd or pred_nd:
            category = "Mismatch"
        else:
            matched, _ = _values_score(pred_val, gt_val,
                                       is_free_text=is_free_text,
                                       threshold=threshold)
            category = "VP" if matched else "Mismatch"

        rows.append({"Report": r, "Variable": v, "GT_Value": gt_raw,
                     "Pred_Value": pred_raw, "Category": category})

    return pd.DataFrame(rows, columns=["Report", "Variable", "GT_Value", "Pred_Value", "Category"])


def aggregate_confusion_from_single(df_single: pd.DataFrame,
                                    var_filter: set = None) -> dict:

    df = df_single if var_filter is None else df_single[df_single["Variable"].isin(
        var_filter)]

    if df.empty:
        return {"TP": 0, "FP": 0, "FN": 0,
                "Precision": None, "Recall": None, "F1": None, "Accuracy_bin": None}

    counts = df["Category"].value_counts()
    n_vp = int(counts.get("VP", 0))
    n_mismatch = int(counts.get("Mismatch", 0))
    n_fn_pur = int(counts.get("FN_pur", 0))
    n_fp_pur = int(counts.get("FP_pur", 0))

    tp = n_vp
    fn = n_mismatch + n_fn_pur
    fp = n_mismatch + n_fp_pur
    n_evaluated = n_vp + n_mismatch + n_fn_pur + n_fp_pur

    if n_evaluated == 0:
        return {"TP": 0, "FP": 0, "FN": 0,
                "Precision": None, "Recall": None, "F1": None, "Accuracy_bin": None}

    precision = round(tp / (tp + fp), 4) if (tp + fp) > 0 else 0.0
    recall = round(tp / (tp + fn), 4) if (tp + fn) > 0 else 0.0
    f1 = (round(2 * precision * recall / (precision + recall), 4)
          if (precision + recall) > 0 else 0.0)
    accuracy_bin = round(tp / n_evaluated, 4)

    return {"TP": tp, "FP": fp, "FN": fn,
            "Precision": precision, "Recall": recall, "F1": f1, "Accuracy_bin": accuracy_bin}


def compute_mono_variable_metrics(df_single: pd.DataFrame) -> pd.DataFrame:
    """
    Per-variable table for single-valued variables: VP, FP_pur, FN_pur, Mismatch and Accuracy_bin
    (= VP / N_evaluated). Jaccard is left empty: it applies to multi-valued variables
    (see compute_multi_variable_metrics) and to pooled totals.
    """
    if df_single.empty:
        return pd.DataFrame(columns=[
            "Variable", "VP", "FP_pur", "FN_pur", "Mismatch", "N_Evaluated",
            "Precision", "Recall", "F1", "Accuracy_bin", "Jaccard"
        ])

    rows = []
    for var, grp in df_single.groupby("Variable"):
        counts = grp["Category"].value_counts()
        n_vp = int(counts.get("VP", 0))
        n_mismatch = int(counts.get("Mismatch", 0))
        n_fn_pur = int(counts.get("FN_pur", 0))
        n_fp_pur = int(counts.get("FP_pur", 0))

        tp = n_vp
        fn = n_mismatch + n_fn_pur
        fp = n_mismatch + n_fp_pur
        n_evaluated = n_vp + n_mismatch + n_fn_pur + n_fp_pur

        if n_evaluated == 0:
            precision = recall = f1 = accuracy_bin = None
        else:
            precision = round(tp / (tp + fp), 4) if (tp + fp) > 0 else 0.0
            recall = round(tp / (tp + fn), 4) if (tp + fn) > 0 else 0.0
            f1 = (round(2 * precision * recall / (precision + recall), 4)
                  if (precision + recall) > 0 else 0.0)
            accuracy_bin = round(tp / n_evaluated, 4)

        rows.append({
            "Variable":           var,
            "VP":                 n_vp if n_evaluated > 0 else None,
            "FP_pur":             n_fp_pur if n_evaluated > 0 else None,
            "FN_pur":             n_fn_pur if n_evaluated > 0 else None,
            "Mismatch":           n_mismatch if n_evaluated > 0 else None,
            "N_Evaluated":        n_evaluated if n_evaluated > 0 else None,
            "Precision":          precision,
            "Recall":             recall,
            "F1":                 f1,
            "Accuracy_bin": accuracy_bin,
            "Jaccard":      None,
        })

    return pd.DataFrame(rows, columns=[
        "Variable", "VP", "FP_pur", "FN_pur", "Mismatch", "N_Evaluated",
        "Precision", "Recall", "F1", "Accuracy_bin", "Jaccard"
    ])

# MULTI-VALUE


def compute_multi_variable_metrics(tp_pairs: list, fp_set: set, fn_set: set,
                                   multi_vars: set) -> pd.DataFrame:
    """
    TP/FP/FN, precision, recall, F1 and Jaccard per multi-valued variable (set matching from
    fuzzy_match). Accuracy_bin is left empty.
    """
    rows = []
    for var in sorted(multi_vars):
        tp = len([(p, g) for p, g in tp_pairs if g[1] == var])
        fp = len({t for t in fp_set if t[1] == var})
        fn = len({t for t in fn_set if t[1] == var})

        has_data = (tp + fp + fn) > 0
        if not has_data:
            precision = recall = f1 = jaccard = None
        else:
            precision, recall, f1, jaccard = compute_metrics(tp, fp, fn)

        rows.append({
            "Variable":           var,
            "TP":                 tp if has_data else None,
            "FP":                 fp if has_data else None,
            "FN":                 fn if has_data else None,
            "Precision":          precision,
            "Recall":             recall,
            "F1":                 f1,
            "Accuracy_bin": None,
            "Jaccard":            jaccard,
        })

    return pd.DataFrame(rows, columns=[
        "Variable", "TP", "FP", "FN",
        "Precision", "Recall", "F1", "Accuracy_bin", "Jaccard"
    ])


def compute_report_metrics(df_single: pd.DataFrame,
                           tp_pairs: list, fp_set: set, fn_set: set,
                           multi_vars: set,
                           common_reports: set,
                           null_pairs: set = None,
                           tn_pairs: set = None) -> pd.DataFrame:
    """
    Per-report metrics, in two complementary versions:
    - Jaccard_micro: single- and multi-valued TP/FP/FN are summed, then one Jaccard is computed.
    Every item counts individually (a multi-valued variable with N values weighs N times more
    than a single-valued one). Accuracy_bin is never used at this level.
    - Mixed_macro: mean of the per-variable scores evaluated in the report: Accuracy_bin (0/1) for
    single-valued variables, Jaccard for multi-valued ones (computed on this report only).
    Every variable weighs the same, whatever its type.
    """
    null_pairs = null_pairs or set()
    tn_pairs = tn_pairs or set()
    rows = []

    for rep in sorted(common_reports):
        # ── MICRO — single-valued part ─────────────────────────────────
        grp_mono = df_single[df_single["Report"] == rep]
        counts = grp_mono["Category"].value_counts()
        n_vp = int(counts.get("VP", 0))
        n_mismatch = int(counts.get("Mismatch", 0))
        n_fn_pur = int(counts.get("FN_pur", 0))
        n_fp_pur = int(counts.get("FP_pur", 0))

        tp_mono = n_vp
        fn_mono = n_mismatch + n_fn_pur
        fp_mono = n_mismatch + n_fp_pur

        # ── MICRO — multi-valued part ────────────────────────────────
        vars_multi_in_report = {
            v for (r, v, _) in
            ({t for t in fp_set if t[0] == rep} |
             {t for t in fn_set if t[0] == rep} |
             {g for _, g in tp_pairs if g[0] == rep})
            if v in multi_vars
        }

        tp_multi_total = fp_multi_total = fn_multi_total = 0
        multi_var_scores = []

        for v in vars_multi_in_report:
            tp_v = len([(p, g)
                       for p, g in tp_pairs if g[0] == rep and g[1] == v])
            fp_v = len({t for t in fp_set if t[0] == rep and t[1] == v})
            fn_v = len({t for t in fn_set if t[0] == rep and t[1] == v})

            tp_multi_total += tp_v
            fp_multi_total += fp_v
            fn_multi_total += fn_v

            denom_v = tp_v + fp_v + fn_v
            if denom_v > 0:
                multi_var_scores.append(tp_v / denom_v)

        tp = tp_mono + tp_multi_total
        fp = fp_mono + fp_multi_total
        fn = fn_mono + fn_multi_total
        n_evaluated = tp + fp + fn

        n_tn = len({x for x in tn_pairs if x[0] == rep})
        n_non_evalue = len({x for x in null_pairs if x[0] == rep})

        if n_evaluated > 0:
            precision, recall, f1, jaccard_micro = compute_metrics(tp, fp, fn)
        else:
            precision = recall = f1 = jaccard_micro = None

        # ── MACRO — one score per variable ──────────────
        mono_var_scores = [
            1.0 if cat == "VP" else 0.0
            for cat in grp_mono["Category"]
            if cat in ("VP", "Mismatch", "FN_pur", "FP_pur")
        ]

        all_var_scores = mono_var_scores + multi_var_scores
        n_vars = len(all_var_scores)
        mixed_macro = round(sum(all_var_scores) / n_vars,
                            4) if n_vars > 0 else None

        rows.append({
            "Report":          rep,
            "TP":              tp,
            "FP":              fp,
            "FN":              fn,
            "N_Evaluated":     n_evaluated if n_evaluated > 0 else None,
            "TN":              n_tn,
            "NON_EVALUE":      n_non_evalue,
            "Precision_micro": precision,
            "Recall_micro":    recall,
            "F1_micro":        f1,
            "Jaccard_micro":   jaccard_micro,
            "N_Variables":     n_vars if n_vars > 0 else None,
            "Mixed_macro":     mixed_macro,
        })

    return pd.DataFrame(rows, columns=[
        "Report", "TP", "FP", "FN", "N_Evaluated", "TN", "NON_EVALUE",
        "Precision_micro", "Recall_micro", "F1_micro", "Jaccard_micro",
        "N_Variables", "Mixed_macro"
    ])


def aggregate_macro(df_metrics: pd.DataFrame, label: str) -> dict:
    """Macro average of the metrics over variables; variables without data are ignored."""
    metric_cols = ["Precision", "Recall", "F1",
                   "Accuracy_bin", "Jaccard", "Mixed_macro",]

    row = {"Variable": label}
    for col in metric_cols:
        if col in df_metrics.columns:
            valid = df_metrics[col].dropna()
            row[col] = round(valid.mean(), 4) if len(valid) > 0 else None
        else:
            row[col] = None

    count_col = next(
        (col for col in metric_cols if col in df_metrics.columns),
        None
    )

    if count_col is not None:
        row["N_Variables"] = int(df_metrics[count_col].notna().sum())
    else:
        row["N_Variables"] = None

    return row


def aggregate_macro_mixed(df_mono: pd.DataFrame, df_multi: pd.DataFrame, label: str) -> dict:
    """
    'Mixed' macro average: Accuracy_bin(single-valued) and Jaccard(multi-valued) in one mean, one
    score per variable, equal weights whatever the type. Named Mixed_macro so it is never confused
    with a pure Jaccard.
    """

    scores = list(df_mono["Accuracy_bin"].dropna()) + \
        list(df_multi["Jaccard"].dropna())
    n = len(scores)
    return {
        "Variable":    label,
        "Mixed_macro": round(sum(scores) / n, 4) if n > 0 else None,
        "N_Variables": n if n > 0 else None,
    }


def bootstrap_ci(
    df_gt_v: pd.DataFrame,
    df_pred_v: pd.DataFrame,
    multi_vars: set,
    single_value_vars: set,
    freetext_vars: set,
    vars_with_non_determine: set,
    categorical_single_vars,
    freetext_single_vars,
    categorical_multi_vars,
    freetext_multi_vars,
    tp_pairs: list,
    fp_set: set,
    fn_set: set,
    n_boot: int = 1000,
    seed: int = 42,
) -> tuple[dict, dict]:
    """
    Bootstrap CIs by resampling documents with replacement.
    Reproduces exactly aggregate_macro_mixed, aggregate_macro(F1/P/R).
    Returns dict : {metric: (mean, lower, upper)}
    """
    rng = np.random.default_rng(seed)
    reports = sorted(set(df_gt_v["report_name"].dropna()))
    n_rep = len(reports)
    print(f"  Bootstrap: {n_boot} replicates of {n_rep} reports")

    boot_mixed, boot_f1, boot_p, boot_r = [], [], [], []
    boot_macro_mono_f1,  boot_macro_mono_acc = [], []
    boot_macro_multi_f1, boot_macro_multi_jacc = [], []
    boot_micro_f1,       boot_micro_jacc = [], []
    per_var_mixed: dict[str, list] = {}
    per_var_f1:    dict[str, list] = {}
    boot_cat_single_p, boot_cat_single_r = [], []
    boot_cat_single_f1, boot_cat_single_acc = [], []
    boot_ft_single_p,  boot_ft_single_r = [], []
    boot_ft_single_f1, boot_ft_single_acc = [], []
    boot_cat_multi_p,  boot_cat_multi_r = [], []
    boot_cat_multi_f1, boot_cat_multi_jacc = [], []
    boot_ft_multi_p,   boot_ft_multi_r = [], []
    boot_ft_multi_f1,  boot_ft_multi_jacc = [], []

    for _ in range(n_boot):
        sampled = rng.choice(reports, size=n_rep, replace=True)

        gt_frames, pred_frames = [], []
        tp_b, fp_b, fn_b = [], set(), set()

        for i, r in enumerate(sampled):
            suffix = f"__{i}"

            # GT
            gt_r = df_gt_v[df_gt_v["report_name"] == r].copy()
            gt_r["report_name"] = r + suffix
            gt_frames.append(gt_r)

            # Pred
            pred_r = df_pred_v[df_pred_v["report_name"] == r].copy()
            pred_r["report_name"] = r + suffix
            pred_frames.append(pred_r)

            # tp_pairs
            tp_b += [((p[0] + suffix, p[1], p[2]),
                      (g[0] + suffix, g[1], g[2]))
                     for p, g in tp_pairs if g[0] == r]

            # fp_set
            fp_b |= {(t[0] + suffix, t[1], t[2])
                     for t in fp_set if t[0] == r}

            # fn_set
            fn_b |= {(t[0] + suffix, t[1], t[2])
                     for t in fn_set if t[0] == r}

        gt_b = pd.concat(gt_frames,   ignore_index=True)
        pred_b = pd.concat(pred_frames, ignore_index=True)

        with contextlib.redirect_stdout(io.StringIO()):
            df_single_b = classify_single_value_pairs(
                gt_b, pred_b,
                single_value_vars, freetext_vars,
                vars_with_non_determine, threshold=85
            )

        df_mono_b = compute_mono_variable_metrics(df_single_b)
        df_multi_b = compute_multi_variable_metrics(
            tp_b, fp_b, fn_b, multi_vars)

        agg_mixed = aggregate_macro_mixed(df_mono_b, df_multi_b, "boot")
        boot_mixed.append(agg_mixed["Mixed_macro"])

        df_prf_b = pd.concat([
            df_mono_b[["Precision", "Recall", "F1"]],
            df_multi_b[["Precision", "Recall", "F1"]],
        ], ignore_index=True)
        agg_prf = aggregate_macro(df_prf_b, "boot")
        boot_f1.append(agg_prf["F1"])
        boot_p.append(agg_prf["Precision"])
        boot_r.append(agg_prf["Recall"])

        # ── Per-type scores ───────────────────────────────────────────────
        # Macro mono
        agg_mono = aggregate_macro(df_mono_b, "boot")
        boot_macro_mono_f1.append(agg_mono["F1"])
        boot_macro_mono_acc.append(agg_mono["Accuracy_bin"])

        # Macro multi
        agg_multi = aggregate_macro(df_multi_b, "boot")
        boot_macro_multi_f1.append(agg_multi["F1"])
        boot_macro_multi_jacc.append(agg_multi["Jaccard"])

        # Global micro
        micro = compute_global_micro(df_mono_b, df_multi_b)
        boot_micro_f1.append(micro["F1"])
        boot_micro_jacc.append(micro["Jaccard"])

        # ── Per-variable scores ───────────────────────────────────────────
        # Merge mono and multi variable scores
        all_vars_b = pd.concat([
            df_mono_b[["Variable", "F1", "Accuracy_bin"]],
            df_multi_b[["Variable", "F1", "Jaccard"]],
        ], ignore_index=True)

        for _, row in all_vars_b.iterrows():
            var = row["Variable"]
            score = row["Accuracy_bin"] if pd.notna(
                row.get("Accuracy_bin")) else row.get("Jaccard")
            f1 = row["F1"]
            if var not in per_var_mixed:
                per_var_mixed[var] = []
                per_var_f1[var] = []
            per_var_mixed[var].append(score)
            per_var_f1[var].append(f1)
        # ── Per-typology scores ───────────────────────────────────────────
        agg_cat_single = aggregate_macro(
            df_mono_b[df_mono_b["Variable"].isin(categorical_single_vars)], "boot")
        agg_ft_single = aggregate_macro(
            df_mono_b[df_mono_b["Variable"].isin(freetext_single_vars)], "boot")
        agg_cat_multi = aggregate_macro(
            df_multi_b[df_multi_b["Variable"].isin(categorical_multi_vars)], "boot")
        agg_ft_multi = aggregate_macro(
            df_multi_b[df_multi_b["Variable"].isin(freetext_multi_vars)], "boot")

        boot_cat_single_p.append(agg_cat_single["Precision"])
        boot_cat_single_r.append(agg_cat_single["Recall"])
        boot_cat_single_f1.append(agg_cat_single["F1"])
        boot_cat_single_acc.append(agg_cat_single["Accuracy_bin"])

        boot_ft_single_p.append(agg_ft_single["Precision"])
        boot_ft_single_r.append(agg_ft_single["Recall"])
        boot_ft_single_f1.append(agg_ft_single["F1"])
        boot_ft_single_acc.append(agg_ft_single["Accuracy_bin"])

        boot_cat_multi_p.append(agg_cat_multi["Precision"])
        boot_cat_multi_r.append(agg_cat_multi["Recall"])
        boot_cat_multi_f1.append(agg_cat_multi["F1"])
        boot_cat_multi_jacc.append(agg_cat_multi["Jaccard"])

        boot_ft_multi_p.append(agg_ft_multi["Precision"])
        boot_ft_multi_r.append(agg_ft_multi["Recall"])
        boot_ft_multi_f1.append(agg_ft_multi["F1"])
        boot_ft_multi_jacc.append(agg_ft_multi["Jaccard"])

    def ci(arr):
        arr = np.array([x for x in arr if x is not None and not np.isnan(x)])
        return (round(float(np.mean(arr)), 4),
                round(float(np.percentile(arr, 2.5)), 4),
                round(float(np.percentile(arr, 97.5)), 4))

    results = {
        "Mixed_macro":      ci(boot_mixed),
        "F1":               ci(boot_f1),
        "Precision":        ci(boot_p),
        "Recall":           ci(boot_r),
        "Macro_mono_F1":    ci(boot_macro_mono_f1),
        "Macro_mono_Acc":   ci(boot_macro_mono_acc),
        "Macro_multi_F1":   ci(boot_macro_multi_f1),
        "Macro_multi_Jacc": ci(boot_macro_multi_jacc),
        "Micro_F1":         ci(boot_micro_f1),
        "Micro_Jaccard":    ci(boot_micro_jacc),
    }

    # Per-variable CIs
    per_var_results = {}
    for var in per_var_mixed:
        per_var_results[var] = {
            "Mixed_macro": ci(per_var_mixed[var]),
            "F1":          ci(per_var_f1[var]),
        }

    results.update({
        "CatSingle_P":    ci(boot_cat_single_p),
        "CatSingle_R":    ci(boot_cat_single_r),
        "CatSingle_F1":   ci(boot_cat_single_f1),
        "CatSingle_Acc":  ci(boot_cat_single_acc),
        "FTSingle_P":     ci(boot_ft_single_p),
        "FTSingle_R":     ci(boot_ft_single_r),
        "FTSingle_F1":    ci(boot_ft_single_f1),
        "FTSingle_Acc":   ci(boot_ft_single_acc),
        "CatMulti_P":     ci(boot_cat_multi_p),
        "CatMulti_R":     ci(boot_cat_multi_r),
        "CatMulti_F1":    ci(boot_cat_multi_f1),
        "CatMulti_Jacc":  ci(boot_cat_multi_jacc),
        "FTMulti_P":      ci(boot_ft_multi_p),
        "FTMulti_R":      ci(boot_ft_multi_r),
        "FTMulti_F1":     ci(boot_ft_multi_f1),
        "FTMulti_Jacc":   ci(boot_ft_multi_jacc),
    })

    return results, per_var_results


def compute_global_micro(df_mono: pd.DataFrame, df_multi: pd.DataFrame) -> dict:
    """
    'Global micro' row: TP/FP/FN pooled over all variables, then a single Jaccard.
    Accuracy_bin is never used here.
    """
    mono_tp = df_mono["VP"].fillna(0).sum()
    mono_fn = (df_mono["Mismatch"].fillna(0) +
               df_mono["FN_pur"].fillna(0)).sum()
    mono_fp = (df_mono["Mismatch"].fillna(0) +
               df_mono["FP_pur"].fillna(0)).sum()

    multi_tp = df_multi["TP"].fillna(0).sum()
    multi_fp = df_multi["FP"].fillna(0).sum()
    multi_fn = df_multi["FN"].fillna(0).sum()

    tp_total = int(mono_tp + multi_tp)
    fp_total = int(mono_fp + multi_fp)
    fn_total = int(mono_fn + multi_fn)

    precision, recall, f1, jaccard = compute_metrics(
        tp_total, fp_total, fn_total)

    return {
        "Variable":  "Global micro (toutes variables)",
        "TP":        tp_total,
        "FP":        fp_total,
        "FN":        fn_total,
        "Precision": precision,
        "Recall":    recall,
        "F1":        f1,
        "Accuracy_bin": None,
        "Jaccard":   jaccard,
    }


def assert_global_micro_consistency(global_row: dict,
                                    df_mono: pd.DataFrame,
                                    df_multi: pd.DataFrame):
    mono_tp = df_mono["VP"].fillna(0).sum()
    mono_fn = (df_mono["Mismatch"].fillna(0) +
               df_mono["FN_pur"].fillna(0)).sum()
    mono_fp = (df_mono["Mismatch"].fillna(0) +
               df_mono["FP_pur"].fillna(0)).sum()

    multi_tp = df_multi["TP"].fillna(0).sum()
    multi_fp = df_multi["FP"].fillna(0).sum()
    multi_fn = df_multi["FN"].fillna(0).sum()

    expected_tp = int(mono_tp + multi_tp)
    expected_fp = int(mono_fp + multi_fp)
    expected_fn = int(mono_fn + multi_fn)

    assert global_row["TP"] == expected_tp, \
        f"Global TP mismatch: {global_row['TP']} != {expected_tp}"
    assert global_row["FP"] == expected_fp, \
        f"Global FP mismatch: {global_row['FP']} != {expected_fp}"
    assert global_row["FN"] == expected_fn, \
        f"Global FN mismatch: {global_row['FN']} != {expected_fn}"

    print("  ✅  Global micro consistency check passed")


def build_variable_table(df_single: pd.DataFrame,
                         multi_vars: set,
                         tp_pairs: list,
                         fp_set: set,
                         fn_set: set) -> tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    """
    Returns (df_display, df_mono, df_multi).
    """
    df_mono = compute_mono_variable_metrics(df_single)
    df_multi = compute_multi_variable_metrics(
        tp_pairs, fp_set, fn_set, multi_vars)

    df_mono.insert(1, "Type", "Mono")
    df_multi.insert(1, "Type", "Multi")

    r_macro_mono = aggregate_macro(df_mono,  "Variables mono (macro-mono)")
    r_macro_multi = aggregate_macro(df_multi, "Variables multi (macro-multi)")

    df_macro_global = pd.concat([
        df_mono[["Precision", "Recall", "F1"]],
        df_multi[["Precision", "Recall", "F1"]],
    ], ignore_index=True)
    r_macro_global = aggregate_macro(
        df_macro_global, "Global macro (toutes variables)"
    )
    r_macro_mixed = aggregate_macro_mixed(
        df_mono, df_multi, "Global macro-variables (Mixed)"
    )

    r_mixed_global = aggregate_macro_mixed(
        df_mono, df_multi, "Global macro (toutes variables)")

    r_macro_mono["Type"] = "Mono (global)"
    r_macro_multi["Type"] = "Multi (global)"
    r_macro_mixed["Type"] = "Mono+Multi"

    r_macro_global["Mixed_macro"] = r_mixed_global["Mixed_macro"]
    r_macro_global["N_Variables"] = r_mixed_global["N_Variables"]
    r_macro_global["Accuracy_bin"] = None
    r_macro_global["Jaccard"] = None
    r_macro_global["Type"] = "Mono+Multi"

    r_global_micro = compute_global_micro(df_mono, df_multi)
    r_global_micro["Type"] = "Mono+Multi"

    assert_global_micro_consistency(r_global_micro, df_mono, df_multi)

    display_cols = ["Variable", "Type",
                    "VP", "FP_pur", "FN_pur", "Mismatch",
                    "TP", "FP", "FN",
                    "Precision", "Recall", "F1", "Accuracy_bin", "Jaccard", "Mixed_macro", "N_Variables"]

    for row in (r_macro_mono, r_macro_multi, r_macro_global, r_macro_mixed, r_global_micro):
        for col in display_cols:
            row.setdefault(col, None)

    for df in (df_mono, df_multi):
        for col in display_cols:
            if col not in df.columns:
                df[col] = None

    final_rows = (
        df_mono[display_cols].to_dict("records")
        + df_multi[display_cols].to_dict("records")
        + [{k: r_macro_mono.get(k) for k in display_cols}]
        + [{k: r_macro_multi.get(k) for k in display_cols}]
        + [{k: r_macro_global.get(k) for k in display_cols}]
        + [{k: r_macro_mixed.get(k) for k in display_cols}]
        + [{k: r_global_micro.get(k) for k in display_cols}]
    )

    df_display = pd.DataFrame(final_rows, columns=display_cols)
    return df_display, df_mono, df_multi


def build_detail_df(tp_pairs: list, fp_set: set, fn_set: set,
                    df_gt: pd.DataFrame, df_pred: pd.DataFrame,
                    orig_gt: dict, orig_pred: dict,
                    null_pairs: set = None,
                    tn_pairs: set = None,
                    df_gt_full: pd.DataFrame = None,
                    df_pred_full: pd.DataFrame = None,
                    vars_ordered=None) -> pd.DataFrame:
    rows = []
    for p, g in tp_pairs:
        rows.append({"Type": "TP", "Report": g[0], "Variable": g[1], "Pred_Value": orig_pred.get(
            p, str(p[2])), "GT_Value": orig_gt.get(g, str(g[2]))})

    for r, v, val in sorted(fp_set, key=str):
        gts = df_gt[(df_gt["report_name"] == r) & (
            df_gt["variable"] == v)]["value"].tolist()
        rows.append({"Type": "FP", "Report": r, "Variable": v, "Pred_Value": orig_pred.get((r, v, val), str(
            val)), "GT_Value": gts[0] if len(gts) == 1 else ", ".join(map(str, gts)) if gts else None})

    for r, v, val in sorted(fn_set, key=str):
        preds = df_pred[(df_pred["report_name"] == r) & (
            df_pred["variable"] == v)]["value"].tolist()
        pred_raw = preds[0] if len(preds) == 1 else ", ".join(
            map(str, preds)) if preds else None
        rows.append({"Type": "FN", "Report": r, "Variable": v,
                     "GT_Value":   orig_gt.get((r, v, val), str(val)),
                     "Pred_Value": pred_raw})

    src_gt = df_gt_full.copy() if df_gt_full is not None else df_gt.copy()
    src_pred = df_pred_full.copy() if df_pred_full is not None else df_pred.copy()

    df_gt_full["value"] = df_gt_full["value"].fillna(NULL_MARKER)
    df_pred_full["value"] = df_pred_full["value"].fillna(NULL_MARKER)

    def _lookup_row(r, v, type_label):
        gts = src_gt[(src_gt["report_name"] == r) & (
            src_gt["variable"] == v)]["value"].tolist()
        preds = src_pred[(src_pred["report_name"] == r) & (
            src_pred["variable"] == v)]["value"].tolist()
        return {
            "Type":       type_label,
            "Report":     r,
            "Variable":   v,
            "Pred_Value": (preds[0] if len(preds) == 1
                           else ", ".join(map(str, preds)) if preds else None),
            "GT_Value":   (gts[0] if len(gts) == 1
                           else ", ".join(map(str, gts)) if gts else None),
        }

    if null_pairs:
        for r, v in sorted(null_pairs, key=str):
            rows.append(_lookup_row(r, v, "NON_EVALUE"))

    if tn_pairs:
        for r, v in sorted(tn_pairs, key=str):
            rows.append(_lookup_row(r, v, "TN"))

    if not rows:
        return pd.DataFrame()

    df = pd.DataFrame(
        rows, columns=["Type", "Report", "Variable", "Pred_Value", "GT_Value"])

    if vars_ordered:
        variable_order = {v: i for i, v in enumerate(vars_ordered)}
        df["_variable_idx"] = df["Variable"].map(variable_order).fillna(999)
        df = (df.sort_values(["Report", "_variable_idx", "Type"])
                .drop(columns=["_variable_idx"])
                .reset_index(drop=True))
    else:
        df = df.sort_values(["Report", "Variable", "Type"]
                            ).reset_index(drop=True)
    return df


def build_legend_df() -> pd.DataFrame:
    return pd.DataFrame([
        {"Column":      "Accuracy_bin",
         "Formula":     "TP / N_evaluated",
         "Applies to":  "Mono-valued variables (categorical, free-text single) only",
         "Note":        "Each evaluated (report, variable) pair counts once, as a single correct/incorrect vote."},
        {"Column":      "Jaccard",
         "Formula":     "TP / (TP + FP + FN)",
         "Applies to":  "Multi-valued variables (native set matching), and any Mono+Multi combined total (e.g. Global micro, Overall)",
         "Note":        "Set-theoretic intersection-over-union. A Mismatch on a mono variable, once folded into a combined total, counts twice (as both FP and FN), so this differs from Accuracy_bin when mismatches are present."},
        {"Column":      "Jaccard_micro (Per_Report)",
         "Formula":     "TP / (TP + FP + FN), with TP/FP/FN summed across every variable in the report",
         "Applies to":  "All variable types combined, weighted by item/token count",
         "Note":        "A multi-valued variable with N tokens contributes N× more weight to the score than a mono variable."},
        {"Column":      "Mixed_macro (Per_Report / Variable_Table)",
         "Formula":     "Mean of per-variable scores (Accuracy_bin for mono variables, Jaccard for multi variables)",
         "Applies to":  "All variable types combined, weighted equally per variable",
         "Note":        "Each variable counts as exactly 1 point in the average, regardless of its type or number of values."},
    ])


def save_excel(output_path, df_glob, df_var, df_rep, df_detail,
               df_calib_exact=None, df_calib_binary=None,
               df_gt_strat_exact=None, df_gt_strat_binary=None):

    sheets = {
        "Legend": build_legend_df(),
        "Global_Metrics": df_glob,
        "Variable_Table": df_var,
        "Per_Report": df_rep,
        "Details": df_detail,
        "Conf_Calibration_Exact": df_calib_exact,
        "Conf_Calibration_Binary": df_calib_binary,
        "Conf_By_GT_Difficulty_Exact": df_gt_strat_exact,
        "Conf_By_GT_Difficulty_Binary": df_gt_strat_binary,
    }
    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        for name, df in sheets.items():
            if df is not None and not df.empty:
                df.to_excel(writer, sheet_name=name, index=False)

    wb = load_workbook(output_path)

    COLORS = {"header": "1F4E79",
              "alt": "D9E1F2",
              "TP": "92D050",
              "FP": "FFC000",
              "FN": "FF4444",
              "NON_EVALUE": "D3D3D3",
              "TN":   "BDD7EE",
              "MATCH": "92D050",
              "MISMATCH": "FF9933",
              "MISSING_PRED": "D3D3D3",
              "EXTRA_PRED": "D3D3D3"}

    for ws in wb.worksheets:
        for cell in ws[1]:
            cell.fill = PatternFill("solid", fgColor=COLORS["header"])
            cell.font = Font(bold=True, color="FFFFFF")
            cell.alignment = Alignment(horizontal="center", vertical="center")

        for col in ws.columns:
            ws.column_dimensions[get_column_letter(col[0].column)].width = min(
                max((len(str(c.value or "")) for c in col), default=10) + 4, 50)

        if ws.title == "Details":
            headers = {str(c.value): c.column - 1 for c in ws[1]}
            TYPE_COLS = {"Type", "Report",
                         "Variable", "Pred_Value", "GT_Value"}
            CONF_EXACT_COLS = {"Conf_Type_Exact", "GT_Conf", "Pred_Conf"}
            CONF_BINARY_COLS = {"Conf_Type_Binary"}

            for row in ws.iter_rows(min_row=2):
                type_val = str(row[headers["Type"]].value) \
                    if "Type" in headers else ""
                exact_val = str(row[headers["Conf_Type_Exact"]].value) \
                    if "Conf_Type_Exact" in headers else ""
                binary_val = str(row[headers["Conf_Type_Binary"]].value) \
                    if "Conf_Type_Binary" in headers else ""

                v_color = COLORS.get(type_val,   "FFFFFF")
                c_exact = COLORS.get(exact_val,  "FFFFFF")
                c_bin = COLORS.get(binary_val, "FFFFFF")

                for col_name, idx in headers.items():
                    cell = row[idx]
                    if col_name in TYPE_COLS:
                        cell.fill = PatternFill("solid", fgColor=v_color)
                    elif col_name in CONF_EXACT_COLS:
                        cell.fill = PatternFill("solid", fgColor=c_exact)
                    elif col_name in CONF_BINARY_COLS:
                        cell.fill = PatternFill("solid", fgColor=c_bin)
                    else:
                        cell.fill = PatternFill(
                            "solid", fgColor=COLORS["alt"] if cell.row % 2 == 0 else "FFFFFF")
        else:
            for i, row in enumerate(ws.iter_rows(min_row=2), start=2):
                if i % 2 == 0:
                    for cell in row:
                        cell.fill = PatternFill("solid", fgColor=COLORS["alt"])

        header_vals = [str(c.value) for c in ws[1]]
        for col_name in header_vals:
            if col_name and any(k in str(col_name) for k in
                                ("F1", "Precision", "Recall", "Jaccard", "Accuracy_bin", "Mixed", "Score")):
                col_idx = header_vals.index(col_name) + 1
                for r in ws.iter_rows(min_row=2, min_col=col_idx, max_col=col_idx):
                    r[0].font = Font(bold=True)
    wb.save(output_path)


def build_confidence_analysis_df_gt_only(df_gt: pd.DataFrame,
                                         df_pred: pd.DataFrame,
                                         single_value_vars: set,
                                         freetext_vars: set,
                                         multi_vars: set,
                                         vars_with_non_determine: set,
                                         null_pairs: set,
                                         gt_empty_pairs: set) -> pd.DataFrame:
    """
    Population dedicated to Conf_By_GT_Difficulty: exclusion based ONLY on null_pairs (condition
    logic) and gt_empty_pairs (empty reference), never on the prediction, so the number of instances
    per GT_Conf stratum is identical for all models.
    """
    excluded = null_pairs | gt_empty_pairs

    df_gt_gtonly = df_gt[~df_gt.apply(
        lambda r: (r["report_name"], r["variable"]) in excluded, axis=1)].copy()
    df_pred_gtonly = df_pred[~df_pred.apply(
        lambda r: (r["report_name"], r["variable"]) in excluded, axis=1)].copy()

    df_single_gtonly = classify_single_value_pairs(
        df_gt_gtonly, df_pred_gtonly, single_value_vars, freetext_vars,
        vars_with_non_determine, threshold=85
    )

    gt_set_g, pred_set_g, _, _ = build_sets(
        df_gt_gtonly.copy(), df_pred_gtonly.copy())

    def match_fn(g, p): return fuzzy_match(g, p, freetext_vars)
    _, fn_set_g, fp_set_g, tp_pairs_g = metrics_from_fuzzy(
        gt_set_g, pred_set_g, match_fn)

    rows = []
    for _, row in df_single_gtonly.iterrows():
        key = (row["Report"], row["Variable"])
        if row["Category"] == "Mismatch":
            rows.append({"Report": key[0], "Variable": key[1], "Result": "FP"})
            rows.append({"Report": key[0], "Variable": key[1], "Result": "FN"})
        elif row["Category"] == "VP":
            rows.append({"Report": key[0], "Variable": key[1], "Result": "TP"})
        elif row["Category"] == "FN_pur":
            rows.append({"Report": key[0], "Variable": key[1], "Result": "FN"})
        elif row["Category"] == "FP_pur":
            rows.append({"Report": key[0], "Variable": key[1], "Result": "FP"})

    tp_keys_g = {(g[0], g[1]) for _, g in tp_pairs_g if g[1] in multi_vars}
    fp_keys_g = {(r, v) for r, v, _ in fp_set_g if v in multi_vars}
    fn_keys_g = {(r, v) for r, v, _ in fn_set_g if v in multi_vars}
    for r, v in tp_keys_g:
        rows.append({"Report": r, "Variable": v, "Result": "TP"})
    for r, v in fp_keys_g:
        rows.append({"Report": r, "Variable": v, "Result": "FP"})
    for r, v in fn_keys_g:
        rows.append({"Report": r, "Variable": v, "Result": "FN"})

    df = pd.DataFrame(rows, columns=["Report", "Variable", "Result"])
    if df.empty:
        return df

    gt_conf = (df_gt[["report_name", "variable", "confidence"]]
               .drop_duplicates(subset=["report_name", "variable"])
               .rename(columns={"report_name": "Report", "variable": "Variable", "confidence": "GT_Conf"}))
    df = df.merge(gt_conf, on=["Report", "Variable"], how="left")
    df["GT_Conf"] = df["GT_Conf"].apply(
        lambda x: None if pd.isna(x) or x == NULL_MARKER else x)

    return df


def build_confidence_analysis_df(df_single: pd.DataFrame,
                                 tp_pairs: list, fp_set: set, fn_set: set,
                                 multi_vars: set,
                                 df_gt: pd.DataFrame, df_pred: pd.DataFrame,
                                 excluded_pairs: set) -> pd.DataFrame:
    rows = []

    # ── Single-valued: Result derived from Category ──
    for _, row in df_single.iterrows():
        key = (row["Report"], row["Variable"])
        if key in excluded_pairs:
            continue
        if row["Category"] == "Mismatch":
            rows.append({"Report": key[0], "Variable": key[1], "Result": "FP"})
            rows.append({"Report": key[0], "Variable": key[1], "Result": "FN"})
        elif row["Category"] == "VP":
            rows.append({"Report": key[0], "Variable": key[1], "Result": "TP"})
        elif row["Category"] == "FN_pur":
            rows.append({"Report": key[0], "Variable": key[1], "Result": "FN"})
        elif row["Category"] == "FP_pur":
            rows.append({"Report": key[0], "Variable": key[1], "Result": "FP"})

    # ── Multi ──────────────────────────
    tp_keys = {(g[0], g[1]) for _, g in tp_pairs if g[1] in multi_vars}
    fp_keys = {(r, v) for r, v, _ in fp_set if v in multi_vars}
    fn_keys = {(r, v) for r, v, _ in fn_set if v in multi_vars}
    for r, v in (tp_keys - excluded_pairs):
        rows.append({"Report": r, "Variable": v, "Result": "TP"})
    for r, v in (fp_keys - excluded_pairs):
        rows.append({"Report": r, "Variable": v, "Result": "FP"})
    for r, v in (fn_keys - excluded_pairs):
        rows.append({"Report": r, "Variable": v, "Result": "FN"})

    df = pd.DataFrame(rows, columns=["Report", "Variable", "Result"])
    if df.empty:
        return df

    gt_conf = (df_gt[["report_name", "variable", "confidence"]]
               .drop_duplicates(subset=["report_name", "variable"])
               .rename(columns={"report_name": "Report", "variable": "Variable", "confidence": "GT_Conf"}))
    pred_conf = (df_pred[["report_name", "variable", "confidence"]]
                 .drop_duplicates(subset=["report_name", "variable"])
                 .rename(columns={"report_name": "Report", "variable": "Variable", "confidence": "Pred_Conf"}))

    df = df.merge(gt_conf, on=["Report", "Variable"], how="left")
    df = df.merge(pred_conf, on=["Report", "Variable"], how="left")

    for col in ["GT_Conf", "Pred_Conf"]:
        df[col] = df[col].apply(
            lambda x: None if pd.isna(x) or x == NULL_MARKER else x)

    return df


def _prf_by_confidence(conf_df: pd.DataFrame, conf_col: str, binary: bool = False) -> pd.DataFrame:
    df = conf_df.dropna(subset=[conf_col]).copy()
    if df.empty:
        return pd.DataFrame(columns=["Confidence", "TP", "FP", "FN",
                                     "Precision", "Recall", "F1", "Jaccard",
                                     "N_Variables", "Mixed_macro"])

    if binary:
        df["Conf_Level"] = df[conf_col].apply(binarize_conf)
        order = _BINARY_ORDER
    else:
        df["Conf_Level"] = df[conf_col]
        order = _EXACT_ORDER

    rows = []
    for level, sub in df.groupby("Conf_Level"):
        tp = (sub["Result"] == "TP").sum()
        fp = (sub["Result"] == "FP").sum()
        fn = (sub["Result"] == "FN").sum()
        p, r, f, jaccard = compute_metrics(tp, fp, fn)

        var_scores = []
        for (rep, var), grp in sub.groupby(["Report", "Variable"]):
            tp_v = (grp["Result"] == "TP").sum()
            fp_v = (grp["Result"] == "FP").sum()
            fn_v = (grp["Result"] == "FN").sum()
            denom_v = tp_v + fp_v + fn_v
            if denom_v > 0:
                var_scores.append(tp_v / denom_v)
                # Note: for a single-valued variable with one Result this is already 1.0 or 0.0 (= Accuracy_bin).
                # A single-valued Mismatch yields 2 Results (FP + FN): 0 / (0 + 1 + 1) = 0.0, consistent with Accuracy_bin = 0.

        n_vars = len(var_scores)
        mixed_macro = round(sum(var_scores) / n_vars,
                            4) if n_vars > 0 else None

        rows.append({"Confidence": level, "TP": tp, "FP": fp, "FN": fn,
                     "Precision": p, "Recall": r, "F1": f, "Jaccard": jaccard,
                     "N_Variables": n_vars, "Mixed_macro": mixed_macro})

    result = pd.DataFrame(rows)
    result["_order"] = result["Confidence"].apply(
        lambda x: order.index(x) if x in order else len(order))
    result = result.sort_values("_order").drop(
        columns="_order").reset_index(drop=True)
    result = result.rename(
        columns={"Confidence": conf_col.replace("_Conf", "") + "_Confidence"})
    return result


def compute_confidence_calibration(conf_df: pd.DataFrame, binary: bool = False) -> pd.DataFrame:
    return _prf_by_confidence(conf_df, "Pred_Conf", binary=binary)


def compute_accuracy_by_gt_confidence(conf_df: pd.DataFrame, binary: bool = False) -> pd.DataFrame:
    return _prf_by_confidence(conf_df, "GT_Conf", binary=binary)


def _normalize_condition(condition: dict) -> dict:
    if condition is None:
        return None
    if "var" in condition:
        return {
            "var":   normalize(condition["var"]),
            "value": condition["value"],
        }
    if condition.get("type") in ("AND", "OR"):
        return {
            "type":  condition["type"],
            "rules": [_normalize_condition(r) for r in condition["rules"]],
        }
    return condition


def build_null_pairs_strict(df_gt: pd.DataFrame,
                            df_pred: pd.DataFrame,
                            variables_json: dict) -> set:
    null_pairs = set()
    children_vars = {
        normalize(var): meta
        for var, meta in variables_json.items()
        if meta.get("condition_ast") is not None
    }
    reports = set(df_gt["report_name"].dropna())

    for r in reports:
        resolved_gt = {}
        for _, row in df_gt[df_gt["report_name"] == r].iterrows():
            if row["value"] and row["value"] != NULL_MARKER:
                if isinstance(row["value"], str):
                    resolved_gt[row["variable"]] = row["value"].capitalize()
                else:
                    resolved_gt[row["variable"]] = row["value"]

        resolved_pred = {}
        for _, row in df_pred[df_pred["report_name"] == r].iterrows():
            if row["value"] and row["value"] != NULL_MARKER:
                if isinstance(row["value"], str):
                    resolved_pred[row["variable"]] = row["value"].capitalize()
                else:
                    resolved_pred[row["variable"]] = row["value"]

        for var, meta in children_vars.items():
            condition = meta["condition_ast"]
            condition_normalized = _normalize_condition(condition)

            and_gt = eval_condition(condition_normalized, resolved_gt)
            and_pred = eval_condition(condition_normalized, resolved_pred)

            if not and_gt and not and_pred:
                null_pairs.add((r, var))

    return null_pairs


def build_null_pairs_gold_driven(df_gt: pd.DataFrame,
                                 variables_json: dict) -> set:
    null_pairs = set()
    children_vars = {
        normalize(var): meta
        for var, meta in variables_json.items()
        if meta.get("condition_ast") is not None
    }
    reports = set(df_gt["report_name"].dropna())

    for r in reports:
        resolved_gt = {}
        for _, row in df_gt[df_gt["report_name"] == r].iterrows():
            if row["value"] and row["value"] != NULL_MARKER:
                resolved_gt[row["variable"]] = (
                    row["value"].capitalize()
                    if isinstance(row["value"], str)
                    else row["value"]
                )
        for var, meta in children_vars.items():
            condition_norm = _normalize_condition(meta["condition_ast"])
            if not eval_condition(condition_norm, resolved_gt):
                null_pairs.add((r, var))

    return null_pairs


def _condition_vars(node) -> set:
    """Variables referenced in a condition AST."""
    if not node:
        return set()
    if "var" in node:
        return {normalize(node["var"])}
    out = set()
    for rule in node.get("rules", []):
        out |= _condition_vars(rule)
    return out


def build_ancestors(variables_json: dict) -> dict:
    """variable -> all its ancestors (parents, parents of parents, ...)."""
    parents = {normalize(v): _condition_vars(m.get("condition_ast"))
               for v, m in variables_json.items()}

    def collect(v, seen):
        out = set()
        for p in parents.get(v, set()):
            if p in seen:            # cycle guard
                continue
            out.add(p)
            out |= collect(p, seen | {v})
        return out

    return {v: collect(v, frozenset()) for v in parents}


def blank_closed_branches(df_pred: pd.DataFrame, variables_json: dict):
    ancestors = build_ancestors(variables_json)
    order = sorted(ancestors, key=lambda v: len(ancestors[v]))
    conds = {normalize(v): _normalize_condition(m.get("condition_ast"))
             for v, m in variables_json.items() if m.get("condition_ast")}

    df = df_pred.copy()
    closed_pairs = set()
    for rep, grp in df.groupby("report_name"):
        resolved = {v: val.capitalize()
                    for v, val in zip(grp["variable"], grp["value"])
                    if isinstance(val, str) and val and val != NULL_MARKER}
        for v in order:
            c = conds.get(v)
            if c is None or eval_condition(c, resolved):
                continue
            resolved.pop(v, None)
            mask = (df["report_name"] == rep) & (df["variable"] == v)
            vals = df.loc[mask, "value"]
            if (vals.notna() & (vals != NULL_MARKER)).any():
                closed_pairs.add((rep, v))
                df.loc[mask, "value"] = None
                if "confidence" in df.columns:
                    # leaves the Figure 4 strata
                    df.loc[mask, "confidence"] = None
    return df, closed_pairs

# ══════════════════════════════════════════════════════════════════════════════
# MAIN EVALUATE
# ══════════════════════════════════════════════════════════════════════════════


def evaluate(file1: str, file2: str, output: str = "evaluation_results.xlsx",
             eval_conf: bool = True,
             mode_eval: str = "strict",
             variables_json: dict = None):
    print_section("LOADING FILES")
    print(f"\n  Mode evaluation : {mode_eval.upper()}")

    df_gt = load_file(file1, has_confidence=True)
    df_pred = load_file(file2, has_confidence=True)

    if "confidence" not in df_gt.columns or "confidence" not in df_pred.columns:
        eval_conf = False

    reports_gt, reports_pred = set(df_gt["report_name"].dropna()), set(
        df_pred["report_name"].dropna())
    common = reports_gt & reports_pred

    if len(common) < min(len(reports_gt), len(reports_pred)):
        mapping, _ = match_report_names(reports_gt, reports_pred)
        df_pred = align_report_names(df_pred, mapping)
        common = reports_gt & set(df_pred["report_name"].dropna())

    df_gt = df_gt[df_gt["report_name"].isin(common)].copy()
    df_pred = df_pred[df_pred["report_name"].isin(common)].copy()

    vars_ordered = list(dict.fromkeys(
        df_gt["variable"].dropna().tolist()
    ))

    df_pred_raw = df_pred.copy()          # the model's actual answers, for Details
    closed_pairs = set()
    if mode_eval == "strict" and variables_json:
        df_pred, closed_pairs = blank_closed_branches(df_pred, variables_json)
        print(
            f"  Strict: {len(closed_pairs)} answers scored as missed (branch closed by the model)")
        null_pairs = build_null_pairs_strict(df_gt, df_pred, variables_json)
        df_gt_v = df_gt.copy()
        df_pred_v = df_pred.copy()
        evaluated_vars = set(df_gt["variable"].dropna())

    elif mode_eval == "simulated-interactive":
        if variables_json:
            null_pairs = build_null_pairs_gold_driven(df_gt, variables_json)
        else:
            null_pairs = set(zip(
                df_gt[df_gt["value"] == NULL_MARKER]["report_name"],
                df_gt[df_gt["value"] == NULL_MARKER]["variable"]
            ))
            print("  ⚠  No variables JSON — using GT='_' fallback")

        df_gt_v = df_gt.copy()
        df_pred_v = df_pred.copy()
        evaluated_vars = set(df_gt["variable"].dropna())

    if null_pairs:
        null_idx_gt = df_gt_v.apply(lambda row: (
            row["report_name"], row["variable"]) in null_pairs, axis=1)
        null_idx_pred = df_pred_v.apply(lambda row: (
            row["report_name"], row["variable"]) in null_pairs, axis=1)
        df_gt_v = df_gt_v[~null_idx_gt]
        df_pred_v = df_pred_v[~null_idx_pred]

    ignored_vars = set(df_gt["variable"].dropna()) - evaluated_vars
    if ignored_vars:
        print(f"\n  ⚠  Variables ignored   : {sorted(ignored_vars)}")
    print(f"  Variables evaluated    : {sorted(evaluated_vars)}")
    print(f"  Null pairs (NON_EVALUE): {len(null_pairs)}")
    print(f"\n  GT   rows              : {len(df_gt_v):>6}")
    print(f"  Pred rows with value   : {df_pred_v['value'].notna().sum():>6}")
    print(f"  Pred rows empty (FN)   : {df_pred_v['value'].isna().sum():>6}")

    def _is_empty(series: pd.Series) -> pd.Series:
        return series.isna() | (series == NULL_MARKER)

    gt_empty = set(zip(
        df_gt_v[_is_empty(df_gt_v["value"])]["report_name"],
        df_gt_v[_is_empty(df_gt_v["value"])]["variable"]
    ))
    pred_empty = set(zip(
        df_pred_v[_is_empty(df_pred_v["value"])]["report_name"],
        df_pred_v[_is_empty(df_pred_v["value"])]["variable"]
    ))

    empty_pairs = (gt_empty & pred_empty) - null_pairs
    if empty_pairs:
        empty_idx_gt = df_gt_v.apply(lambda row: (
            row["report_name"], row["variable"]) in empty_pairs, axis=1)
        empty_idx_pred = df_pred_v.apply(lambda row: (
            row["report_name"], row["variable"]) in empty_pairs, axis=1)
        df_gt_v = df_gt_v[~empty_idx_gt]
        df_pred_v = df_pred_v[~empty_idx_pred]

    print(f"  Null pairs (NON_EVALUE) : {len(null_pairs)}")
    print(f"  Both empty pairs        : {len(empty_pairs)}")

    df_gt["value"] = df_gt["value"].fillna(NULL_MARKER)
    df_pred["value"] = df_pred["value"].fillna(NULL_MARKER)

    df_gt_v["value"] = df_gt_v["value"].fillna(NULL_MARKER)
    df_pred_v["value"] = df_pred_v["value"].fillna(NULL_MARKER)

    vars_with_non_determine = detect_non_determine_vars(variables_json)
    nd_void_pairs = compute_nd_void_pairs(
        df_gt_v, df_pred_v, vars_with_non_determine)
    nd_void_pairs -= null_pairs   # éviter double-exclusion avec null_pairs déjà géré

    if nd_void_pairs:
        nd_idx_gt = df_gt_v.apply(lambda row: (
            row["report_name"], row["variable"]) in nd_void_pairs, axis=1)
        nd_idx_pred = df_pred_v.apply(lambda row: (
            row["report_name"], row["variable"]) in nd_void_pairs, axis=1)
        df_gt_v = df_gt_v[~nd_idx_gt]
        df_pred_v = df_pred_v[~nd_idx_pred]

    tn_pairs = empty_pairs | nd_void_pairs

    print(f"  ND/vide pairs (excluded): {len(nd_void_pairs)}")

    print_section("DETECTING FREE TEXT VARIABLES")
    (
        freetext_single_vars,
        freetext_multi_vars,
        categorical_single_vars,
        categorical_multi_vars,
    ) = detect_freetext_variables(
        df_gt_v, variables_json)

    # Variables à matcher en fuzzy
    freetext_vars = freetext_single_vars | freetext_multi_vars

    # Keep only the variables present in the reference, then derive the combined sets
    categorical_single_vars = categorical_single_vars & evaluated_vars
    categorical_multi_vars = categorical_multi_vars & evaluated_vars
    freetext_single_vars = freetext_single_vars & evaluated_vars
    freetext_multi_vars = freetext_multi_vars & evaluated_vars

    multi_vars = categorical_multi_vars | freetext_multi_vars
    single_value_vars = categorical_single_vars | freetext_single_vars
    categorical_vars = categorical_single_vars | categorical_multi_vars

    all_vars = [v for v in vars_ordered if v in evaluated_vars]
    all_vars += [v for v in evaluated_vars if v not in all_vars]

    gt_set, pred_set, orig_gt, orig_pred = build_sets(
        df_gt_v.copy(),
        df_pred_v.copy()
    )

    def match_fn(g, p):
        return fuzzy_match(g, p, freetext_vars)

    _, fn_set, fp_set, tp_pairs = metrics_from_fuzzy(
        gt_set, pred_set, match_fn)

    df_single = classify_single_value_pairs(
        df_gt_v, df_pred_v,
        single_value_vars,
        freetext_vars,
        vars_with_non_determine,
        threshold=85
    )

    m_cat_single = aggregate_confusion_from_single(
        df_single, categorical_single_vars)
    m_ft_single = aggregate_confusion_from_single(
        df_single, freetext_single_vars)

    def _sub_multi(var_filter: set) -> dict:
        tp = len([(p, g) for p, g in tp_pairs if g[1] in var_filter])
        fp = len({t for t in fp_set if t[1] in var_filter})
        fn = len({t for t in fn_set if t[1] in var_filter})
        p, r, f, jaccard = compute_metrics(tp, fp, fn)
        return {"TP": tp, "FP": fp, "FN": fn,
                "Precision": p, "Recall": r, "F1": f, "Jaccard": jaccard}

    m_cat_multi = _sub_multi(categorical_multi_vars)
    m_ft_multi = _sub_multi(freetext_multi_vars)

    tp_overall = (
        m_cat_single["TP"]
        + m_ft_single["TP"]
        + m_cat_multi["TP"]
        + m_ft_multi["TP"]
    )

    fp_overall = (
        m_cat_single["FP"]
        + m_ft_single["FP"]
        + m_cat_multi["FP"]
        + m_ft_multi["FP"]
    )

    fn_overall = (
        m_cat_single["FN"]
        + m_ft_single["FN"]
        + m_cat_multi["FN"]
        + m_ft_multi["FN"]
    )
    p_o, r_o, f_o, jaccard_o = compute_metrics(
        tp_overall, fp_overall, fn_overall)
    m = {"TP": tp_overall, "FP": fp_overall, "FN": fn_overall,
         "Precision": p_o, "Recall": r_o, "F1": f_o, "Jaccard": jaccard_o}

    print("  ✅  Overall recomputed from corrected Mono + native Multi")

    df_var, df_mono, df_multi = build_variable_table(
        df_single=df_single,
        multi_vars=multi_vars,
        tp_pairs=tp_pairs,
        fp_set=fp_set,
        fn_set=fn_set,
    )
    # macro for Global_Metrics ────────────────
    macro_cat_single = aggregate_macro(
        df_mono[df_mono["Variable"].isin(categorical_single_vars)],
        "Categorical Single"
    )

    macro_ft_single = aggregate_macro(
        df_mono[df_mono["Variable"].isin(freetext_single_vars)],
        "FreeText Single"
    )
    macro_cat_multi = aggregate_macro(
        df_multi[df_multi["Variable"].isin(categorical_multi_vars)],
        "Categorical Multi"
    )

    macro_ft_multi = aggregate_macro(
        df_multi[df_multi["Variable"].isin(freetext_multi_vars)],
        "FreeText Multi"
    )

    # ── GLOBAL MACRO ─────────────────────────────────────────────
    df_macro_global = pd.concat([
        df_mono[["Precision", "Recall", "F1"]],
        df_multi[["Precision", "Recall", "F1"]],
    ], ignore_index=True)

    macro_overall_prf = aggregate_macro(
        df_macro_global,
        "Overall"
    )

    # mono  → Accuracy_bin
    # multi → Jaccard
    macro_overall_mixed = aggregate_macro_mixed(
        df_mono,
        df_multi,
        "Overall"
    )

    macro_overall = {
        "Variable": "Overall",
        "Precision": macro_overall_prf["Precision"],
        "Recall": macro_overall_prf["Recall"],
        "F1": macro_overall_prf["F1"],
        "Mixed_macro": macro_overall_mixed["Mixed_macro"],
        "N_Variables": macro_overall_mixed["N_Variables"],
        "Accuracy_bin": None,
        "Jaccard": None,
    }

    def _display_row(evaluation: str, micro_metrics: dict, macro_metrics: dict) -> dict:

        score_key_micro = "Accuracy_bin" if "Accuracy_bin" in micro_metrics else "Jaccard"
        return {
            "Evaluation":        evaluation,
            "Precision_micro":   micro_metrics["Precision"],
            "Recall_micro":      micro_metrics["Recall"],
            "F1_micro":          micro_metrics["F1"],
            "Score_micro":       micro_metrics.get(score_key_micro),
            "Score_micro_type":  score_key_micro,
            "Precision_macro": macro_metrics.get("Precision"),
            "Recall_macro": macro_metrics.get("Recall"),
            "F1_macro": macro_metrics.get("F1"),
            "Mixed_macro": macro_metrics.get("Mixed_macro"),
            "N_Variables_macro": macro_metrics.get("N_Variables"),
        }

    df_glob = pd.DataFrame([
        _display_row("Overall",             m,             macro_overall),
        _display_row("Categorical Single",  m_cat_single,  macro_cat_single),
        _display_row("Categorical Multi",   m_cat_multi,   macro_cat_multi),
        _display_row("FreeText Single",     m_ft_single,   macro_ft_single),
        _display_row("FreeText Multi",      m_ft_multi,    macro_ft_multi),
    ])

    def fmt(v) -> str:
        return f"{v:.4f}" if v is not None else "N/A"

    for label, met in [
        ("Overall          ", m),
        ("Categorical Single", m_cat_single),
        ("Categorical Multi ", m_cat_multi),
        ("FT Single         ", m_ft_single),
        ("FT Multi          ", m_ft_multi),
    ]:

        score_key = "Accuracy_bin" if "Accuracy_bin" in met else "Jaccard"
        print(f"  {label} → "
              f"P:{fmt(met['Precision'])} R:{fmt(met['Recall'])} "
              f"F1:{fmt(met['F1'])} {score_key}:{fmt(met.get(score_key))}")

    print_section("GLOBAL METRICS - ALL — VALUES")

    cols = ["Evaluation",

            "Precision_micro", "Recall_micro", "F1_micro", "Score_micro", "Score_micro_type",

            "Precision_macro", "Recall_macro", "F1_macro", "Mixed_macro", "N_Variables_macro"]

    print(df_glob[cols].to_string(index=False))

    print_section("METRICS PER VARIABLE")
    print(df_var.to_string(index=False))

    df_rep = compute_report_metrics(
        df_single=df_single,
        tp_pairs=tp_pairs,
        fp_set=fp_set,
        fn_set=fn_set,
        multi_vars=multi_vars,
        common_reports=common,
        null_pairs=null_pairs,
        tn_pairs=tn_pairs,
    )
    df_detail = build_detail_df(
        tp_pairs, fp_set, fn_set,
        df_gt_v,
        df_pred_raw,
        orig_gt, orig_pred,
        null_pairs=null_pairs, tn_pairs=tn_pairs,
        df_gt_full=df_gt,
        df_pred_full=df_pred_raw,
        vars_ordered=vars_ordered,
    )
    df_detail["Branch_closed_by_model"] = [
        "yes" if (r, v) in closed_pairs else ""
        for r, v in zip(df_detail["Report"], df_detail["Variable"])
    ]

    df_calib_exact = df_calib_binary = None
    df_gt_strat_exact = df_gt_strat_binary = None

    if eval_conf:
        conf_excluded_pairs = null_pairs | empty_pairs

        # ── Pred_Conf analysis (model self-assessment)
        conf_analysis_df = build_confidence_analysis_df(
            df_single, tp_pairs, fp_set, fn_set, multi_vars,
            df_gt, df_pred, conf_excluded_pairs
        )

        df_calib_exact = compute_confidence_calibration(
            conf_analysis_df, binary=False)
        df_calib_binary = compute_confidence_calibration(
            conf_analysis_df, binary=True)

        # ── GT_Conf analysis (case difficulty): GT-only population
        gt_empty_pairs = build_gt_empty_pairs(df_gt)
        conf_analysis_df_gt = build_confidence_analysis_df_gt_only(
            df_gt, df_pred, single_value_vars, freetext_vars, freetext_multi_vars,
            vars_with_non_determine, null_pairs, gt_empty_pairs
        )
        df_gt_strat_exact = compute_accuracy_by_gt_confidence(
            conf_analysis_df_gt, binary=False)
        df_gt_strat_binary = compute_accuracy_by_gt_confidence(
            conf_analysis_df_gt, binary=True)

        print_section("Model self-assessment")
        print(df_calib_exact.to_string(index=False))
        print()
        print(df_calib_binary.to_string(index=False))

        print_section("MODEL ACCURACY BY GT CONFIDENCE (case difficulty)")
        print(df_gt_strat_exact.to_string(index=False))
        print()
        print(df_gt_strat_binary.to_string(index=False))

    # ── BOOTSTRAP CI ──────────────────────────────────────────────────────────
    print_section("BOOTSTRAP CONFIDENCE INTERVALS (1000 resamples)")
    boot_results, boot_per_var = bootstrap_ci(
        df_gt_v=df_gt_v, df_pred_v=df_pred_v,
        multi_vars=multi_vars,
        single_value_vars=single_value_vars,
        freetext_vars=freetext_vars,
        vars_with_non_determine=vars_with_non_determine,
        categorical_single_vars=categorical_single_vars,
        freetext_single_vars=freetext_single_vars,
        categorical_multi_vars=categorical_multi_vars,
        freetext_multi_vars=freetext_multi_vars,
        tp_pairs=tp_pairs, fp_set=fp_set, fn_set=fn_set,
        n_boot=1000, seed=42
    )

    # Print summary
    for metric, (mean, lo, hi) in boot_results.items():
        print(f"  {metric:20s} : {mean:.4f} [{lo:.4f}, {hi:.4f}]")

    # Add CI to df_glob Overall row
    for metric, (mean, lo, hi) in boot_results.items():
        col = f"{metric}_CI95"
        df_glob[col] = None
        df_glob.loc[df_glob["Evaluation"] ==
                    "Overall", col] = f"[{lo:.4f}, {hi:.4f}]"
    # Add per-variable CIs to df_var
    for metric_name, col_suffix in [("Mixed_macro", "Mixed_CI95"), ("F1", "F1_CI95")]:
        df_var[col_suffix] = df_var["Variable"].map(
            lambda v: f"[{boot_per_var[v][metric_name][1]:.4f}, "
                      f"{boot_per_var[v][metric_name][2]:.4f}]"
            if v in boot_per_var else None
        )
    # ── Add aggregated row CIs to df_var ──────────────────────────────
    agg_ci_map = {
        "Variables mono (macro-mono)": {
            "F1_CI95":     f"[{boot_results['Macro_mono_F1'][1]:.4f}, {boot_results['Macro_mono_F1'][2]:.4f}]",
            "Mixed_CI95":  f"[{boot_results['Macro_mono_Acc'][1]:.4f}, {boot_results['Macro_mono_Acc'][2]:.4f}]",
        },
        "Variables multi (macro-multi)": {
            "F1_CI95":     f"[{boot_results['Macro_multi_F1'][1]:.4f}, {boot_results['Macro_multi_F1'][2]:.4f}]",
            "Mixed_CI95":  f"[{boot_results['Macro_multi_Jacc'][1]:.4f}, {boot_results['Macro_multi_Jacc'][2]:.4f}]",
        },
        "Global micro (toutes variables)": {
            "F1_CI95":     f"[{boot_results['Micro_F1'][1]:.4f}, {boot_results['Micro_F1'][2]:.4f}]",
            "Mixed_CI95":  f"[{boot_results['Micro_Jaccard'][1]:.4f}, {boot_results['Micro_Jaccard'][2]:.4f}]",
        },
        "Global macro-variables (Mixed)": {
            "F1_CI95":    None,
            "Mixed_CI95": f"[{boot_results['Mixed_macro'][1]:.4f}, {boot_results['Mixed_macro'][2]:.4f}]",
        },
        "Global macro (toutes variables)": {
            "F1_CI95":    f"[{boot_results['F1'][1]:.4f}, {boot_results['F1'][2]:.4f}]",
            "Mixed_CI95": f"[{boot_results['Mixed_macro'][1]:.4f}, {boot_results['Mixed_macro'][2]:.4f}]",
        },
    }

    for row_label, ci_vals in agg_ci_map.items():
        mask = df_var["Variable"] == row_label
        for col, val in ci_vals.items():
            if col in df_var.columns:
                df_var.loc[mask, col] = val

    typology_ci_map = {
        "Categorical Single": {
            "Precision_CI95": f"[{boot_results['CatSingle_P'][1]:.4f}, {boot_results['CatSingle_P'][2]:.4f}]",
            "Recall_CI95":    f"[{boot_results['CatSingle_R'][1]:.4f}, {boot_results['CatSingle_R'][2]:.4f}]",
            "F1_CI95":        f"[{boot_results['CatSingle_F1'][1]:.4f}, {boot_results['CatSingle_F1'][2]:.4f}]",
            "Mixed_CI95":     f"[{boot_results['CatSingle_Acc'][1]:.4f}, {boot_results['CatSingle_Acc'][2]:.4f}]",
        },
        "FreeText Single": {
            "Precision_CI95": f"[{boot_results['FTSingle_P'][1]:.4f}, {boot_results['FTSingle_P'][2]:.4f}]",
            "Recall_CI95":    f"[{boot_results['FTSingle_R'][1]:.4f}, {boot_results['FTSingle_R'][2]:.4f}]",
            "F1_CI95":        f"[{boot_results['FTSingle_F1'][1]:.4f}, {boot_results['FTSingle_F1'][2]:.4f}]",
            "Mixed_CI95":     f"[{boot_results['FTSingle_Acc'][1]:.4f}, {boot_results['FTSingle_Acc'][2]:.4f}]",
        },
        "Categorical Multi": {
            "Precision_CI95": f"[{boot_results['CatMulti_P'][1]:.4f}, {boot_results['CatMulti_P'][2]:.4f}]",
            "Recall_CI95":    f"[{boot_results['CatMulti_R'][1]:.4f}, {boot_results['CatMulti_R'][2]:.4f}]",
            "F1_CI95":        f"[{boot_results['CatMulti_F1'][1]:.4f}, {boot_results['CatMulti_F1'][2]:.4f}]",
            "Mixed_CI95":     f"[{boot_results['CatMulti_Jacc'][1]:.4f}, {boot_results['CatMulti_Jacc'][2]:.4f}]",
        },
        "FreeText Multi": {
            "Precision_CI95": f"[{boot_results['FTMulti_P'][1]:.4f}, {boot_results['FTMulti_P'][2]:.4f}]",
            "Recall_CI95":    f"[{boot_results['FTMulti_R'][1]:.4f}, {boot_results['FTMulti_R'][2]:.4f}]",
            "F1_CI95":        f"[{boot_results['FTMulti_F1'][1]:.4f}, {boot_results['FTMulti_F1'][2]:.4f}]",
            "Mixed_CI95":     f"[{boot_results['FTMulti_Jacc'][1]:.4f}, {boot_results['FTMulti_Jacc'][2]:.4f}]",
        },
        "Overall": {
            "Precision_CI95": f"[{boot_results['Precision'][1]:.4f}, {boot_results['Precision'][2]:.4f}]",
            "Recall_CI95":    f"[{boot_results['Recall'][1]:.4f}, {boot_results['Recall'][2]:.4f}]",
            "F1_CI95":        f"[{boot_results['F1'][1]:.4f}, {boot_results['F1'][2]:.4f}]",
            "Mixed_CI95":     f"[{boot_results['Mixed_macro'][1]:.4f}, {boot_results['Mixed_macro'][2]:.4f}]",
        },
    }

    # Initialize CI columns
    for col in ["Precision_CI95", "Recall_CI95", "F1_CI95", "Mixed_CI95"]:
        df_glob[col] = None

    for eval_label, ci_vals in typology_ci_map.items():
        mask = df_glob["Evaluation"] == eval_label
        for col, val in ci_vals.items():
            df_glob.loc[mask, col] = val
    save_excel(output, df_glob, df_var, df_rep, df_detail, df_calib_exact, df_calib_binary,
               df_gt_strat_exact, df_gt_strat_binary)
    print(f"\n  ✅  Results exported → {output}\n")


# ══════════════════════════════════════════════════════════════════════════════
# CLI ENTRY POINT
# ══════════════════════════════════════════════════════════════════════════════
def main():
    parser = argparse.ArgumentParser(
        description="Precision / Recall / F1 / Jaccard evaluation across two Excel files",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
Examples:
  uv run python evaluate_results.py ground_truth.xlsx predictions.xlsx -o output-dir --variables-json variables_json.json
  uv run python evaluate_results.py ground_truth.xlsx predictions.xlsx --eval-mode simulated-interactive
  uv run python evaluate_results.py ground_truth.xlsx predictions.xlsx -o output-dir/
  uv run python evaluate_results.py ground_truth.xlsx predictions.xlsx --no-conf
        """,
    )
    parser.add_argument(
        "groundtruth", help="Ground truth (report_name | Variables | Value | Confidence)")
    parser.add_argument(
        "predictions", help="Predictions  (filename | Variables | Value | Confidence)")
    parser.add_argument(
        "--variables-json", required=True,
        help="Path to variables JSON file"
    )
    parser.add_argument("-o", "--output-dir", default="evaluation")
    parser.add_argument(
        "--eval-mode",
        choices=["strict", "simulated-interactive"],
        default="strict",
        help="Evaluation mode : strict (fully autonomous) | simulated-interactive (conditioned variables scored according to the reference)"
    )
    parser.add_argument("--no-conf", action="store_true",
                        help="Disable confidence evaluation")

    args = parser.parse_args()

    with open(args.variables_json, "r", encoding="utf-8") as f:
        variables_json = json.load(f)
    print(f"  Variables JSON loaded : {len(variables_json)} variables")

    os.makedirs(args.output_dir, exist_ok=True)
    output_file = os.path.join(
        args.output_dir, "evaluation_" + f"{args.eval_mode}_" + os.path.basename(args.predictions))

    for f in (args.groundtruth, args.predictions):
        if not Path(f).exists():
            print(f"❌ File not found: {f}")
            sys.exit(1)

    evaluate(args.groundtruth, args.predictions, output_file,
             not args.no_conf, mode_eval=args.eval_mode, variables_json=variables_json)


if __name__ == "__main__":
    main()
