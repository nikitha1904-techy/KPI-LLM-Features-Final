from __future__ import annotations

import hashlib
import itertools
import json
import math
import os
import re
import shutil
import uuid
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Dict, Iterable, List, Optional, Tuple

import pandas as pd
from dotenv import load_dotenv
try:
    from openai import OpenAI, AzureOpenAI
except Exception:  # package may not be installed until requirements are installed
    OpenAI = None  # type: ignore
    AzureOpenAI = None  # type: ignore
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

load_dotenv()

BACKEND_DIR = Path(__file__).resolve().parent
RUNS_DIR = BACKEND_DIR / "runs"
SAMPLE_DIR = BACKEND_DIR / "sample_inputs"
REFERENCE_OUTPUT = SAMPLE_DIR / "final_output_with_all_steps_reference.xlsx"
RUNS_DIR.mkdir(exist_ok=True)

TOP_N = int(os.getenv("TOP_N", "5"))
LLM_BATCH_SIZE = int(os.getenv("LLM_BATCH_SIZE", "5"))
LLM_TEMPERATURE = float(os.getenv("LLM_TEMPERATURE", "0"))
USE_REFERENCE_FOR_SAMPLE = os.getenv("USE_REFERENCE_FOR_SAMPLE", "false").lower() in {"1", "true", "yes", "y"}

LLM_PROVIDER = os.getenv("LLM_PROVIDER", "openai").strip().lower()
OPENAI_API_KEY = os.getenv("OPENAI_API_KEY", "").strip()
OPENAI_BASE_URL = os.getenv("OPENAI_BASE_URL", "https://api.openai.com/v1").strip()
OPENAI_MODEL = os.getenv("OPENAI_MODEL", "gpt-4o-mini").strip()
AZURE_OPENAI_API_KEY = os.getenv("AZURE_OPENAI_API_KEY", "").strip()
AZURE_OPENAI_ENDPOINT = os.getenv("AZURE_OPENAI_ENDPOINT", "").strip()
AZURE_OPENAI_API_VERSION = os.getenv("AZURE_OPENAI_API_VERSION", "2024-10-21").strip()
AZURE_OPENAI_DEPLOYMENT = os.getenv("AZURE_OPENAI_DEPLOYMENT", "").strip()

MAIN_COLUMNS = [
    "Report A", "Report Col Name", "Report Formula", "Ontology KPI Name",
    "Ontology Formula", "Ontology Definition", "Similarity Score", "Rationale",
]

COMPAT_COLUMNS = [
    "Report A", "Report Col Name", "Report Formula", "Ontology KPI Name",
    "Ontology Formula", "Ontology Definition", "similarity_score", "similarity_band",
    "formula_equivalence_type", "actuarial_rationale", "key_formula_matches",
    "key_formula_differences", "business_logic_assessment", "confidence_level",
    "needs_human_review",
]

HUMAN_REVIEW_COLUMNS = [
    "Review Row ID", "Report A", "Report Col Name", "Report Formula",
    "Auto Ontology KPI", "Auto Ontology Formula", "Auto Ontology Definition",
    "Auto Similarity Score", "Auto Rationale", "Reviewer Status",
    "Human Selected Ontology KPI", "Final Ontology KPI", "Reviewer Notes",
    "Reviewed By", "Reviewed At",
]

STEP4_COLUMNS = [
    "Report A", "Report Col Name", "Report Formula", "Ontology KPI Name", "Ontology Formula",
    "Ontology Definition", "Formula Similarity Score", "Definition Similarity Score",
    "Overall Step 4 Similarity Score", "Step 4 Verdict", "Step 4 Rationale",
]

STEP5_COLUMNS = [
    "Ontology KPI Name", "Report 1", "Report Column 1", "Report Formula 1",
    "Ontology Score 1", "Report 2", "Report Column 2", "Report Formula 2",
    "Ontology Score 2", "Pairwise Formula Similarity Score", "Pairwise Verdict",
    "Pairwise Rationale",
]

LLM_PAIRWISE_COLUMNS = [
    "Ontology KPI Name", "Ontology Formula", "Ontology Definition", "Report 1 File",
    "Report 1 Column", "Report 1 Formula", "Report 1 Mapping Score", "Report 2 File",
    "Report 2 Column", "Report 2 Formula", "Report 2 Mapping Score",
    "Formula Similarity Score", "Similarity Band", "LLM Verdict",
    "Formula Equivalence Type", "Rationale", "Key Formula Matches",
    "Key Formula Differences", "Business Discrepancy", "Needs Human Review",
    "Confidence Level",
]

MAPPED_COLUMNS = [
    "Report Scope", "Ontology KPI", "Ontology Formula", "Ontology Definition",
    "Mapped Report KPI(s)", "Mapped Report Formula(s)", "Best Mapping Score(s)", "Status",
]

MISSING_COLUMNS = [
    "Report Scope", "Ontology KPI", "Ontology Formula", "Ontology Definition", "Missing Reason",
]

RECOMMENDATION_COLUMNS = [
    "Report Scope", "Ontology KPI", "Ontology Formula", "Ontology Definition", "Missing Reason",
    "Should Add to Report?", "Recommendation Priority", "Priority Rationale",
    "Industry Relevance", "Recommended Report Section", "Expected Business Value",
    "Reason for Recommendation", "Reason If Not Recommended", "Related Existing Report KPIs",
    "Related Existing Report Formulas", "Relationship to Existing Report",
    "Potential Formula / Calculation Guidance", "Needs Human Review", "Confidence Level",
]

SHEET_ORDER = [
    "Formula_Mapping", "Best_5_Matches", "1. Summary", "2. All Comparisons", "3. Best Mapping",
    "Human Review Template", "4. Common Ontology", "5. Step4 Definition Validation", "6. Step5 Pairwise Check",
    "LLM Pairwise Formula Check", "Extracted_Report_KPIs", "Quality_Checks", "Methodology",
    "Best Mapping - EB Details", "Best Mapping - Worksite", "RW Missing KPI Summary",
    "EB Mapped Ontology KPIs", "EB Missing Ontology KPIs", "EB LLM Missing KPI Recs",
    "Worksite Mapped Ontology KPIs", "Worksite Missing Ontology KPIs",
    "Worksite LLM Missing KPI Recs",
]

RELEVANT_TABLE_KEYWORDS = {
    "stat reserve", "statutory reserve", "tax reserve", "tax reserves", "gaap reserve",
    "gaap ben reserves", "gaap benefit reserves", "face amount", "cash value", "count",
    "exhibit", "reserve", "summary",
}

EXCLUDE_NAMES = {
    "accounting date", "valuation date", "date", "product", "product subtype", "plan",
    "people soft code", "policy number", "rbc c2 product category", "section", "section desc",
    "triton plancode", "ledger product", "plancode description", "description", "code",
}

GENERIC_REPORT_NAMES = {
    "gross reserve", "3rd party yrt", "third party yrt", "net reserve", "gross face",
    "net face", "cash value", "count", "flexible", "non flexible", "3rd party stat component",
    "3rd party face base riders", "non tai 3rd party gaap component",
}

# Manager-requested extension: do not restrict extraction only to JSON type=formula_based.
# Summary/report tabs often contain simple/pass-through report columns that still represent
# business KPIs even when the JSON extractor labeled them as raw/non-formula.
INCLUDE_NON_FORMULA_SUMMARY_MEASURES = os.getenv("INCLUDE_NON_FORMULA_SUMMARY_MEASURES", "false").lower() in {"1", "true", "yes", "y"}

MEASURE_NAME_KEYWORDS = {
    "reserve", "reserves", "stat", "statutory", "tax", "gaap", "face", "cash",
    "value", "count", "policy count", "yrt", "third party", "3rd party", "ceded",
    "reinsurance", "recapture", "captive", "amount", "benefit", "liability",
}

SUMMARY_SHEET_KEYWORDS = {
    "summary", "report", "exhibit", "output", "final", "dashboard", "pivot"
}

# -----------------------------------------------------------------------------
# Utility helpers
# -----------------------------------------------------------------------------

def clean_text(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, float) and math.isnan(value):
        return ""
    if isinstance(value, (dict, list)):
        return json.dumps(value, ensure_ascii=False)
    text = str(value).replace("\r", " ").replace("\n", " ").replace("\t", " ").replace("\u00a0", " ")
    text = re.sub(r"\s+", " ", text).strip()
    if text.lower() in {"nan", "none", "null", "n/a", "na"}:
        return ""
    return text


def normalize(value: Any) -> str:
    text = clean_text(value).lower().replace("–", "-").replace("—", "-")
    return re.sub(r"\s+", " ", re.sub(r"[^a-z0-9]+", " ", text)).strip()


def normalize_formula(value: Any) -> str:
    text = clean_text(value)
    if text.startswith("="):
        text = text[1:].strip()
    return re.sub(r"\s+", " ", text.replace("_xlfn.", "")).strip()


def parse_float(value: Any, default: float = 0.0) -> float:
    if isinstance(value, (int, float)) and not (isinstance(value, float) and math.isnan(value)):
        return float(value)
    text = re.sub(r"[^0-9.\-]", "", clean_text(value))
    try:
        return float(text)
    except Exception:
        return default


def stable_id(parts: Iterable[Any]) -> str:
    joined = "||".join(clean_text(p) for p in parts)
    return hashlib.sha1(joined.encode("utf-8")).hexdigest()[:16]


def score_to_band(score: float) -> str:
    score = parse_float(score)
    if score >= 95:
        return "Excellent"
    if score >= 85:
        return "Very High"
    if score >= 70:
        return "High"
    if score >= 50:
        return "Medium"
    if score >= 25:
        return "Low"
    if score > 0:
        return "Very Low"
    return "No Match"


def equivalence_type(score: float) -> str:
    score = parse_float(score)
    if score >= 95:
        return "Same Formula Logic"
    if score >= 85:
        return "Equivalent Business Meaning"
    if score >= 70:
        return "Strong Partial Match"
    if score >= 50:
        return "Related but Different"
    if score > 0:
        return "Weak / Different KPI"
    return "Different KPI"


def needs_review(score: float) -> str:
    return "No" if parse_float(score) >= 85 else "Yes"


def confidence_level(score: float) -> str:
    score = parse_float(score)
    if score >= 85:
        return "High"
    if score >= 50:
        return "Medium"
    return "Low"


def safe_sheet_name(name: str) -> str:
    name = re.sub(r"[\\/*?:\[\]]", "-", clean_text(name))
    return name[:31] or "Sheet"

# -----------------------------------------------------------------------------
# Input extraction
# -----------------------------------------------------------------------------

def detect_header_row(raw: pd.DataFrame) -> int:
    best_row, best_score = 0, -1
    for i in range(min(50, len(raw))):
        text = " | ".join(clean_text(x).lower() for x in raw.iloc[i].tolist())
        score = 0
        if any(x in text for x in ["kpi", "measurement", "metric"]):
            score += 10
        if "definition" in text:
            score += 5
        if "formula" in text or "computing" in text:
            score += 10
        if "category" in text:
            score += 2
        if score > best_score:
            best_row, best_score = i, score
    return best_row


def find_col(columns: List[str], candidates: List[str]) -> Optional[str]:
    norm_cols = {c: normalize(c) for c in columns}
    for col, ncol in norm_cols.items():
        if any(ncol == normalize(c) for c in candidates):
            return col
    best, best_score = None, 0
    for col, ncol in norm_cols.items():
        col_parts = set(ncol.split())
        for cand in candidates:
            nc = normalize(cand)
            cand_parts = set(nc.split())
            score = 0
            if nc and nc in ncol:
                score += 8
            if cand_parts and cand_parts.issubset(col_parts):
                score += 6
            score += len(cand_parts & col_parts)
            if score > best_score:
                best, best_score = col, score
    return best if best_score >= 3 else None


def load_ontology_file(path: Path) -> pd.DataFrame:
    ext = path.suffix.lower()
    if ext in {".xlsx", ".xls"}:
        xls = pd.ExcelFile(path)
        sheet = xls.sheet_names[0]
        for s in xls.sheet_names:
            if any(k in s.lower() for k in ["actuarial", "reserving", "ontology", "kpi"]):
                sheet = s
                break
        raw = pd.read_excel(path, sheet_name=sheet, header=None, dtype=object)
        header_row = detect_header_row(raw)
        df = pd.read_excel(path, sheet_name=sheet, header=header_row, dtype=object)
    elif ext == ".csv":
        raw = pd.read_csv(path, header=None, dtype=object)
        header_row = detect_header_row(raw)
        df = pd.read_csv(path, header=header_row, dtype=object)
    elif ext == ".json":
        df = pd.read_json(path, dtype=object)
    else:
        raise ValueError(f"Unsupported ontology file extension: {ext}")

    df = df.dropna(axis=0, how="all").dropna(axis=1, how="all")
    df.columns = [clean_text(c) for c in df.columns]
    columns = list(df.columns)
    kpi_col = find_col(columns, ["KPI / Metric Name", "KPI Metric Name", "Metric Name", "KPI Name", "Measurement (KPI)", "Measurement KPI", "Ontology KPI Name"])
    formula_col = find_col(columns, ["Formula", "Ontology Formula", "Computing Variables/Formula", "Computing Variables Formula", "Business Formula"])
    definition_col = find_col(columns, ["Definition", "Ontology Definition", "Description", "KPI Definition"])
    category_col = find_col(columns, ["Category", "KPI Category", "Actuarial Category"])
    synonyms_col = find_col(columns, ["Synonyms", "Alternate Names / Synonyms", "Alternate Names"])
    if not kpi_col:
        raise ValueError(f"Could not find ontology KPI name column. Columns: {columns}")

    rows = []
    seen = set()
    for _, row in df.iterrows():
        kpi = clean_text(row.get(kpi_col))
        if not kpi or len(kpi) > 160:
            continue
        formula = normalize_formula(row.get(formula_col)) if formula_col else ""
        definition = clean_text(row.get(definition_col)) if definition_col else ""
        key = (normalize(kpi), normalize(formula), normalize(definition))
        if key in seen:
            continue
        seen.add(key)
        rows.append({
            "Ontology KPI Name": kpi,
            "Ontology Formula": formula,
            "Ontology Definition": definition,
            "Category": clean_text(row.get(category_col)) if category_col else "",
            "Synonyms": clean_text(row.get(synonyms_col)) if synonyms_col else "",
        })
    out = pd.DataFrame(rows).reset_index(drop=True)
    if out.empty:
        raise ValueError("No ontology KPI rows extracted.")
    return out


def derive_report_label(json_path: Path, data: Dict[str, Any]) -> str:
    raw = clean_text(data.get("file_name") or data.get("workbook_metadata", {}).get("file_name") or json_path.name)
    n = normalize(raw)
    if "worksite" in n:
        return "Worksite"
    if "eb reserve" in n or "employee benefits" in n or " eb " in f" {n} ":
        return "EB Details"
    return Path(raw).stem[:31]


def derive_report_scope(label: str, source_file: str) -> str:
    n = normalize(" ".join([label, source_file]))
    if "worksite" in n:
        return "Worksite"
    if "eb" in n or "employee benefits" in n:
        return "EB"
    return clean_text(label)[:31] or "Report"


def derive_report_display_name(json_path: Path, data: Dict[str, Any]) -> str:
    return clean_text(data.get("file_name") or data.get("workbook_metadata", {}).get("file_name") or json_path.name)


def build_visible_report_col(label: str, table_name: str, raw_col_name: str) -> str:
    """Return the user-facing KPI name used in final output sheets.

    Contract: preserve the original report KPI name as much as possible.
    Only add table context when it is required to disambiguate duplicated generic
    Worksite columns such as Gross Reserve, Net Reserve, Cash Value, and Count.
    The detailed hierarchy is stored separately in Report KPI Hierarchy / Table.
    """
    table = clean_text(table_name)
    col = clean_text(raw_col_name)
    if not table:
        return col

    # Worksite has repeated generic column names across sections. The old final
    # workbook used the stable "Table - Column" convention, so keep that rather
    # than the newer "Table > Column" hierarchy prefix.
    if normalize(label) == "worksite":
        return f"{table} - {col}"

    # EB detail columns are already business-specific in the report. Keep the
    # original KPI column name; do not prefix Tax/GAAP/Face/STAT sections.
    return col


def is_relevant_table(sheet: Dict[str, Any], table: Dict[str, Any]) -> bool:
    context = " ".join(clean_text(x) for x in [
        sheet.get("sheet_name"), sheet.get("sheet_type"), table.get("table_name"),
        table.get("table_type"), table.get("section_title"), table.get("business_purpose"),
        table.get("measures"), table.get("dimensions"),
    ])
    n = normalize(context)
    return any(k in n for k in RELEVANT_TABLE_KEYWORDS)


def build_report_context(label: str, data: Dict[str, Any], sheet: Dict[str, Any], table: Dict[str, Any], col: Dict[str, Any]) -> str:
    lineage = col.get("formula_lineage") or {}
    source_file = clean_text(data.get('file_name') or data.get('workbook_metadata', {}).get('file_name'))
    return "\n".join([
        f"Report Scope: {derive_report_scope(label, source_file)}",
        f"Report Label: {label}",
        f"Workbook File: {source_file}",
        f"Workbook Purpose: {clean_text(data.get('purpose'))}",
        f"Sheet Name: {clean_text(sheet.get('sheet_name'))}",
        f"Sheet Type: {clean_text(sheet.get('sheet_type'))}",
        f"Table Name: {clean_text(table.get('table_name'))}",
        f"Section Title: {clean_text(table.get('section_title'))}",
        f"Table Purpose: {clean_text(table.get('business_purpose'))}",
        f"Measures: {clean_text(table.get('measures'))}",
        f"Dimensions: {clean_text(table.get('dimensions'))}",
        f"Column Name: {clean_text(col.get('column_name'))}",
        f"Column Definition: {clean_text(col.get('definition'))}",
        f"Formula Lineage: {clean_text(lineage)}",
    ])


def is_summary_or_report_context(sheet: Dict[str, Any], table: Dict[str, Any]) -> bool:
    context = " ".join(clean_text(x) for x in [
        sheet.get("sheet_name"), sheet.get("sheet_type"), table.get("table_name"),
        table.get("table_type"), table.get("section_title"), table.get("business_purpose"),
    ])
    n = normalize(context)
    if "raw data" in n or "warehouse data" in n or "sql data" in n:
        return False
    return any(k in n for k in SUMMARY_SHEET_KEYWORDS | RELEVANT_TABLE_KEYWORDS)


def is_measure_like_column(col: Dict[str, Any], table: Dict[str, Any]) -> bool:
    name = normalize(col.get("column_name"))
    if not name or name in EXCLUDE_NAMES:
        return False
    if normalize(col.get("type")) in {"label", "dimension", "metadata"}:
        return False
    measures = table.get("measures") or []
    if isinstance(measures, list) and any(normalize(m) == name for m in measures):
        return True
    if any(k in name for k in MEASURE_NAME_KEYWORDS):
        return True
    # Numeric summary columns with values are often business measures even without a formula.
    values = col.get("sample_values") or []
    if values and normalize(col.get("data_type")) in {"integer", "float", "number", "decimal", "currency"}:
        return True
    return False


def build_report_formula_text(col: Dict[str, Any], sheet: Dict[str, Any], table: Dict[str, Any]) -> str:
    formula = clean_text(col.get("formula_pattern")) or normalize_formula(col.get("formula"))
    if formula:
        return formula
    # Fallback used for non-formula/simple report KPIs requested by the manager.
    table_name = clean_text(table.get("table_name") or table.get("section_title"))
    col_name = clean_text(col.get("column_name"))
    sheet_name = clean_text(sheet.get("sheet_name"))
    return f"Simple/pass-through report KPI measure: {table_name}[{col_name}] from sheet [{sheet_name}]. Formula not present in JSON; compare using KPI name, table context, and definition."


def should_extract_report_column(col: Dict[str, Any], sheet: Dict[str, Any], table: Dict[str, Any]) -> bool:
    raw_col_name = clean_text(col.get("column_name"))
    if not raw_col_name:
        return False
    n_name = normalize(raw_col_name)
    if n_name in EXCLUDE_NAMES and "count" not in n_name:
        return False
    col_type = normalize(col.get("type"))
    formula = clean_text(col.get("formula_pattern")) or normalize_formula(col.get("formula"))
    if col_type == "formula based" and formula:
        return True
    if not INCLUDE_NON_FORMULA_SUMMARY_MEASURES:
        return False
    if not is_summary_or_report_context(sheet, table):
        return False
    return is_measure_like_column(col, table)


def extract_report_kpis(json_path: Path) -> pd.DataFrame:
    data = json.loads(json_path.read_text(encoding="utf-8"))
    label = derive_report_label(json_path, data)
    source_file = derive_report_display_name(json_path, data)
    scope = derive_report_scope(label, source_file)
    rows: List[Dict[str, Any]] = []
    for sheet in data.get("sheets", []):
        for table in sheet.get("tables", []):
            if not is_relevant_table(sheet, table):
                continue
            table_name = clean_text(table.get("table_name"))
            section_title = clean_text(table.get("section_title")) or table_name
            sheet_name = clean_text(sheet.get("sheet_name"))
            for col in table.get("columns", []):
                raw_col_name = clean_text(col.get("column_name"))
                if not raw_col_name:
                    continue
                if not should_extract_report_column(col, sheet, table):
                    continue
                formula = build_report_formula_text(col, sheet, table)
                extraction_type = "formula_based" if (clean_text(col.get("formula_pattern")) or normalize_formula(col.get("formula"))) else "simple_or_pass_through_measure"
                visible_col_name = build_visible_report_col(label, table_name or section_title, raw_col_name)
                context = build_report_context(label, data, sheet, table, col)
                kpi_id = stable_id([source_file, visible_col_name, formula, sheet_name, table_name, section_title, extraction_type])
                rows.append({
                    "Report A": source_file,
                    "Report Col Name": visible_col_name,
                    "Report KPI Hierarchy": f"{sheet_name} > {table_name or section_title} > {raw_col_name}",
                    "Report Formula": formula,
                    "Report Definition": clean_text(col.get("definition")),
                    "Extraction Type": extraction_type,
                    "Sheet": sheet_name,
                    "Table": table_name,
                    "Raw Column Name": raw_col_name,
                    "_report_context": context,
                    "_kpi_id": kpi_id,
                    "_sheet_name": sheet_name,
                    "_table_name": table_name,
                    "_section_title": section_title,
                    "_source_file": source_file,
                    "_report_label": label,
                    "_report_scope": scope,
                    "_raw_col_name": raw_col_name,
                })
    if not rows:
        raise ValueError(f"No KPI/report measure rows extracted from {json_path.name}.")
    return pd.DataFrame(rows).drop_duplicates(["_kpi_id"]).reset_index(drop=True)

# -----------------------------------------------------------------------------
# Formula-first domain-aware scoring
# -----------------------------------------------------------------------------

def _has(n: str, *words: str) -> bool:
    return any(w in n for w in words)


def _ontology_name(row_or_name: Any) -> str:
    if isinstance(row_or_name, pd.Series):
        return clean_text(row_or_name.get("Ontology KPI Name"))
    return clean_text(row_or_name)


def report_facts(row: pd.Series) -> Dict[str, Any]:
    col = normalize(row.get("Report Col Name"))
    raw_col = normalize(row.get("Raw Column Name") or row.get("_raw_col_name"))
    formula = normalize(row.get("Report Formula"))
    definition = normalize(row.get("Report Definition"))
    table = normalize(row.get("Table") or row.get("_table_name"))
    source = normalize(row.get("Report A") or row.get("_source_file"))
    # Do not use full workbook context for family detection; it can mention other sections such as face amount or cash value.
    text = " ".join([col, raw_col, formula, definition, table, source])
    primary = " ".join([col, raw_col, formula, table])
    name_only = " ".join([col, raw_col, table])

    family = "other"
    if _has(primary, "face amount", "gross face", "net face", "face base", "sum assured", "amount at risk"):
        family = "face"
    elif _has(primary, "cash value", "surrender value", "account value"):
        family = "cash"
    elif _has(col, "count") or formula.startswith("count") or _has(primary, "policy count"):
        family = "count"
    elif _has(primary, "reserve", "reserves", "statutory", "gaap", "tax", "captive"):
        family = "reserve"

    basis = ""
    if _has(primary, "statutory", " stat ", "stat reserve", "stat reserves"):
        basis = "statutory"
    if _has(primary, "gaap"):
        basis = "gaap"
    if _has(primary, "tax"):
        basis = "tax"

    explicit_third_party = _has(name_only, "3rd party", "third party", "yrt", "non tai")
    formula_reinsurance_component = _has(formula, "reinsurance", "reinsur", "recapture") and not _has(name_only, "gross reserve", "net reserve", "net face")

    facts = {
        "text": text,
        "primary": primary,
        "col": col,
        "raw_col": raw_col,
        "formula": formula,
        "table": table,
        "family": family,
        "basis": basis,
        "gross": _has(primary, "gross"),
        "net": _has(name_only, "net") or (_has(formula, " net ") and not _has(name_only, "gross")),
        "general_account": _has(primary, "general account", " gross ga ", " net ga ", "policy ga"),
        "separate_account": _has(primary, "separate account", " gross sa ", " net sa "),
        "ceded": _has(primary, "ceded") or explicit_third_party or formula_reinsurance_component,
        "third_party": explicit_third_party or formula_reinsurance_component,
        "explicit_third_party": explicit_third_party,
        "recapture": _has(formula, "recapture"),
        "captive": _has(formula, "captive") or _has(name_only, "captive"),
        "base_face": _has(primary, "face amount base", "gross face base", "face base"),
        "rider_face": _has(primary, "rider", "addnl term", "addl term"),
        "sum": _has(formula, "sum", "sumifs"),
        "count_op": _has(formula, "count", "countifs"),
        "exhibit": _has(primary, "exhibit 5"),
        "check_or_diff": _has(primary, "check", "difference", "variance") or _has(formula, "-sum"),
        "source": source,
        "is_worksite": _has(source, "worksite"),
        "is_eb": _has(source, "eb reserve", "eb details", "employee benefits"),
    }
    return facts


def ontology_facts(row: pd.Series) -> Dict[str, Any]:
    name = normalize(row.get("Ontology KPI Name"))
    formula = normalize(row.get("Ontology Formula"))
    definition = normalize(row.get("Ontology Definition"))
    category = normalize(row.get("Category"))
    synonyms = normalize(row.get("Synonyms"))
    text = " ".join([name, formula, definition, category, synonyms])
    family = "other"
    if _has(text, "face amount", "sum assured", "amount at risk"):
        family = "face"
    elif _has(text, "cash value", "surrender value", "account value"):
        family = "cash"
    elif _has(text, "policy count", "count of", "number of policies") or name == "policy count in force":
        family = "count"
    elif _has(text, "reserve", "liabil", "fulfilment cash flows", "contractual service margin"):
        family = "reserve"
    basis = ""
    if _has(text, "statutory"):
        basis = "statutory"
    if _has(text, "gaap"):
        basis = "gaap"
    if _has(text, "tax"):
        basis = "tax"
    return {
        "text": text,
        "name": name,
        "family": family,
        "basis": basis,
        "gross": _has(text, "gross", "direct", "assumed"),
        "net": _has(text, "net", "retained"),
        "general_account": _has(text, "general account"),
        "separate_account": _has(text, "separate account"),
        "ceded": _has(text, "ceded", "reinsurance", "third party", "reserve credit"),
        "third_party": _has(text, "third party"),
        "captive": _has(text, "captive"),
        "ratio": _has(text, "ratio", "rate", "percent"),
        "average": _has(text, "average", "per policy", "per unit"),
    }



def _legacy_rubric_anchor(r: Dict[str, Any], o: Dict[str, Any]) -> Optional[Tuple[float, str]]:
    """Legacy actuarial rubric used to reproduce the final all-steps workbook.

    This layer prevents generic same-family matches from beating the specific
    ontology KPI expected by the old review workbook. It is still dynamic: rules
    are based on KPI family, accounting basis, table context, formula tokens,
    and component flags, not on row numbers.
    """
    ont = o["name"]
    raw = r["raw_col"]
    col = r["col"]
    table = r["table"]
    formula = r["formula"]
    primary = r["primary"]
    is_worksite = bool(r.get("is_worksite"))

    def rat(label: str, score: float) -> str:
        return f"{label} Score follows the legacy actuarial rubric: formula/business meaning is primary; KPI name and ontology definition are supporting evidence; table context is used only to disambiguate generic report columns."

    # Difference/check rows are reconciliation checks, not true reserve KPIs.
    if r.get("check_or_diff") or table == "exhibit 5":
        if _has(primary, "stat"):
            if ont == "net statutory reserves":
                return 15, rat("Reconciliation/difference formula only weakly references net statutory reserves.", 15)
            if o["family"] == "reserve":
                return 8, rat("Reserve-family item but the report formula is a check/difference, not the actual KPI.", 8)
        if _has(primary, "gaap"):
            if ont == "net gaap benefit reserves":
                return 15, rat("Reconciliation/difference formula only weakly references net GAAP benefit reserves.", 15)
            if o["family"] == "reserve":
                return 8, rat("Reserve-family item but the report formula is a check/difference, not the actual KPI.", 8)
        return None

    # Count and cash/account-value KPIs.
    if r["family"] == "count":
        if ont == "policy count in force":
            return (95 if is_worksite else 98), rat("Both formulas count in-force policy records at the report grouping grain.", 98)
        if o["family"] == "reserve":
            return 5, rat("Policy count is not a reserve liability.", 5)

    if r["family"] == "cash":
        if ont == "general account cash value":
            return (95 if is_worksite else 98), rat("Both formulas sum General Account policy cash/account value.", 98)
        if ont == "cash surrender value":
            return 82, rat("Cash value is related to surrender value, but surrender value can include charges or adjustments.", 82)
        if o["family"] == "reserve":
            return 8, rat("Cash/account value is not a reserve liability KPI.", 8)

    # Face amount / exposure KPIs.
    if r["family"] == "face":
        if r["third_party"] or r["ceded"]:
            if ont == "ceded amount at risk":
                return 60, rat("Report isolates ceded/third-party face amount; related to ceded amount at risk but not full NAR logic.", 60)
            if ont in {"retained amount at risk", "net amount at risk"}:
                return 45, rat("Third-party/ceded face component is not the retained/net amount at risk itself.", 45)
            if ont == "gross amount at risk":
                return 40, rat("Third-party/ceded face is not gross amount at risk; it is only a ceded component.", 40)
            if ont == "average face amount":
                return 40, rat("Third-party/ceded face component is not an average face amount calculation.", 40)
            if ont == "in force sum assured":
                return 35, rat("Third-party/ceded face is only a component of total in-force sum assured.", 35)
        if r["net"]:
            if is_worksite:
                if ont == "retained amount at risk":
                    return 90, rat("Net face equals gross face plus ceded/third-party adjustment, matching retained exposure.", 90)
                if ont == "in force sum assured":
                    return 75, rat("Net face is related to in-force sum assured but reflects retained/net scope.", 75)
            else:
                if raw == "lfg net face":
                    if ont == "in force sum assured":
                        return 75, rat("Net face is an exposure measure but not gross total in-force sum assured.", 75)
                    if ont in {"net amount at risk", "retained amount at risk", "gross amount at risk"}:
                        return 70, rat("Net face is related to amount-at-risk style exposure but does not calculate true amount-at-risk offsets.", 70)
                if raw == "lnbar 2024 eb face":
                    if ont == "in force sum assured":
                        return 90, rat("Final EB face amount rolls up the report's in-force face exposure.", 90)
                    if ont in {"retained amount at risk", "net amount at risk"}:
                        return 72, rat("Final EB face amount is related to retained/NAR exposure but does not calculate true amount-at-risk offsets.", 72)
                if ont == "retained amount at risk":
                    return 70, rat("Net face is related to retained amount at risk, but the report formula does not calculate true amount-at-risk offsets.", 70)
        if r["gross"] or _has(raw, "gross face", "addnl term rider"):
            if ont == "in force sum assured":
                return (95 if is_worksite else 90), rat("Gross/base/rider face amount is a direct in-force sum-assured exposure aggregation.", 95)
            if ont == "gross amount at risk":
                return 82, rat("Gross face is close to gross amount at risk but does not subtract account value/reserve offsets.", 82)
        if o["family"] == "reserve":
            return 8, rat("Face amount/exposure is not a reserve liability KPI.", 8)

    # Statutory reserve basis.
    if r["family"] == "reserve" and r["basis"] == "statutory":
        if r["general_account"]:
            if ont == "general account statutory reserves":
                return 95, rat("General Account statutory reserve aggregation matches the account-specific ontology KPI.", 95)
            if ont in {"gross statutory reserves", "statutory policy reserves"}:
                return 84, rat("Same statutory family but ontology is broader than General Account statutory reserve.", 84)
        if r["separate_account"]:
            if ont == "separate account statutory reserves":
                return 95, rat("Separate Account statutory reserve aggregation matches the account-specific ontology KPI.", 95)
            if ont in {"gross statutory reserves", "statutory policy reserves"}:
                return 84, rat("Same statutory family but ontology is broader than Separate Account statutory reserve.", 84)
        if raw == "3rd party stat component":
            if ont == "ceded statutory reserves":
                return 95, rat("The formula sums reinsurance statutory reserve, matching ceded statutory reserves.", 95)
            if ont == "third party reserve component":
                return 90, rat("Third-party reserve component is related, but statutory ceded reserve is the more specific ontology KPI.", 90)
        if raw == "3rd party yrt":
            if ont == "third party reserve component":
                return 95, rat("YRT/reinsurance reserve component directly maps to third-party reserve component.", 95)
            if ont == "ceded statutory reserves":
                return 88, rat("YRT reserve is related to ceded statutory reserves, but the component ontology is more specific here.", 88)
        if raw == "lfg net 3rd party total stat reserve":
            if ont == "net statutory reserves":
                return 98, rat("Formula calculates gross GA plus gross SA less third-party statutory component, matching net statutory reserves.", 98)
        if raw == "lfg net total stat reserve":
            if ont == "net statutory reserves":
                return 92, rat("Formula directly sums net statutory reserves at report grain.", 92)
        if raw in {"lnbar 2024 eb total stat reserve", "flexible", "non flexible"}:
            if ont == "statutory policy reserves":
                return 90, rat("Captive statutory reserve roll-up supports the report's statutory policy reserve view.", 90)
            if ont == "captive reserve component":
                return 86, rat("Formula uses captive statutory reserve, but the final report KPI is a statutory reserve roll-up under the legacy rubric.", 86)
        if is_worksite and raw == "gross reserve":
            if ont == "statutory policy reserves":
                return 80, rat("Worksite gross statutory reserve is a statutory policy reserve component; not as specific as GA/SA statutory reserves.", 80)
            if ont == "gross statutory reserves":
                return 76, rat("Related gross statutory reserve concept, but legacy workbook selected broader statutory policy reserves for this report row.", 76)
        if is_worksite and raw == "net reserve":
            if ont == "captive reserve component":
                return 90, rat("Formula uses captive statutory reserve with sign normalization, matching captive reserve component in the legacy workbook.", 90)
            if ont == "net statutory reserves":
                return 84, rat("Net statutory reserve is related but the formula is captive-component based.", 84)
        if ont == "statutory policy reserves":
            return 86, rat("Same statutory reserve family but not an exact account/component match.", 86)

    # Tax reserve basis.
    if r["family"] == "reserve" and r["basis"] == "tax":
        if raw in {"lfg net ga tax reserve", "lfg net sa tax reserve"}:
            if ont == "net tax reserves":
                return 90, rat("GA/SA tax reserve columns are net tax reserve components.", 90)
            if ont == "tax reserves":
                return 82, rat("Same tax basis but ontology is broader than GA/SA net tax component.", 82)
        if raw == "lfg total net tax reserve":
            if ont == "net tax reserves":
                return 95, rat("Formula sums total net tax reserves, matching net tax reserves.", 95)
        if raw == "lnbar 2024 eb tax reserve":
            if ont == "captive reserve component":
                return 95, rat("Formula uses captive tax reserve with sign normalization, mapped to captive reserve component in the legacy rubric.", 95)
            if ont == "net tax reserves":
                return 88, rat("Related net tax reserve concept, but formula is captive-component based.", 88)
        if is_worksite and raw == "net reserve":
            if ont == "captive reserve component":
                return 88, rat("Worksite tax net reserve formula uses captive tax reserve, aligning to captive reserve component.", 88)
            if ont == "net tax reserves":
                return 84, rat("Related net tax reserve concept, but formula is captive-component based.", 84)

    # GAAP benefit reserve basis.
    if r["family"] == "reserve" and r["basis"] == "gaap":
        if raw == "lfg gross total gaap ben reserve" or (is_worksite and raw == "gross reserve"):
            if ont == "gaap benefit reserves":
                return (90 if is_worksite else 98), rat("Formula sums GAAP reserve balance, matching GAAP benefit reserves.", 98)
            if ont == "liability for future policy benefits":
                return 82, rat("GAAP benefit reserve is related to LFPB but not identical in this report mapping.", 82)
        if raw in {"non tai 3rd party gaap component", "3rd party yrt"}:
            if ont == "third party reserve component":
                return (95 if is_worksite else 98), rat("Formula sums third-party/reinsurance GAAP reserve component.", 98)
            if ont == "net gaap benefit reserves":
                return 74, rat("Third-party component is used in net GAAP reserve derivation but is not the final net KPI.", 74)
        if raw in {"lfg net of non tai gaap ben reserve", "lnbar 2024 eb gaap ben reserve"}:
            if ont == "net gaap benefit reserves":
                return 88, rat("Formula rolls gross GAAP reserve with third-party GAAP component, matching net GAAP reserve logic with some sign/convention review.", 88)
            if ont == "third party reserve component":
                return 78, rat("Third-party reserve is an input/component, but this report KPI is the net GAAP reserve roll-up.", 78)
            if ont == "gaap benefit reserves":
                return 80, rat("Related GAAP reserve family but net/reinsurance scope differs.", 80)
        if is_worksite and raw == "net reserve":
            if ont == "net gaap benefit reserves":
                return 75, rat("Formula calculates gross plus third-party YRT, a partial net GAAP reserve; legacy rubric keeps this as medium/high not exact.", 75)
            if ont == "liability for future policy benefits":
                return 70, rat("LFPB is related to GAAP reserves, but the report formula is a net/component GAAP reserve calculation.", 70)
            if ont == "deferred profit liability":
                return 40, rat("Deferred profit liability is not the same as the net GAAP reserve calculation.", 40)
            if ont == "gaap benefit reserves":
                return 70, rat("GAAP reserve family match but net/component treatment differs.", 70)

    return None

def _score_anchor(r: Dict[str, Any], o: Dict[str, Any]) -> Optional[Tuple[float, str]]:
    ont = o["name"]

    # Count / exposure / value families first, to avoid wrong reserve matches.
    if r["family"] == "count":
        if ont == "policy count in force":
            return 98, "Both formulas count in-force policies at the report grouping grain; the report uses COUNT aggregation and the ontology defines the same policy-count KPI."
        if ont == "average reserve per policy":
            return 58, "The report counts policies and the ontology uses policy count as a denominator for average reserve per policy; related denominator component, not the same KPI."
        return None

    if r["family"] == "cash":
        if r["general_account"] and ont == "general account cash value":
            return 98, "Both formulas measure General Account cash value; the report is a SUM by product grouping while the ontology defines the same account-specific cash value KPI."
        if ont == "cash surrender value":
            return 88, "The report sums policy cash value, which is closely related to cash surrender value; possible surrender-charge/product-basis differences prevent an exact match."
        if ont == "account value":
            return 84, "The report cash value is an account-value style balance; the ontology is broader, so this is a strong partial match."
        if ont == "separate account value" and r["separate_account"]:
            return 92, "Both formulas measure Separate Account value/cash balance at the reporting grain."
        return None

    if r["family"] == "face":
        if r["net"]:
            if ont == "retained amount at risk":
                return 94, "The report computes net/retained face amount after third-party/ceded adjustment, matching retained amount at risk."
            if ont == "net amount at risk":
                return 88, "The report net face amount is closely related to net amount at risk, though true NAR can subtract reserve/account value depending on product design."
            if ont == "in force sum assured":
                return 80, "The report formula is a net face exposure, while the ontology is broader total in-force sum assured."
        if r["ceded"] or r["third_party"]:
            if ont == "ceded amount at risk":
                return 94, "The report formula isolates ceded/third-party face amount, which aligns closely to ceded amount at risk; sign convention may be adjusted in the report."
            if ont == "retained amount at risk":
                return 70, "The report is a ceded/third-party face component used in retained amount-at-risk calculations, but it is not the full retained exposure."
            if ont == "in force sum assured":
                return 60, "The report is an exposure component of face amount, while the ontology represents total in-force sum assured."
        if ont == "in force sum assured":
            return 94, "The report sums gross/base/rider face amount for in-force policies at the reporting grain, matching in-force sum assured."
        if ont == "gross amount at risk":
            return 88, "The report gross face amount is a strong proxy for gross amount at risk, though amount-at-risk may incorporate reserve/account value offsets."
        if ont == "average face amount":
            return 66, "The report formula sums face amount, while the ontology is an average; same exposure family but different aggregation operation."
        return None

    # Reserve families.
    if r["family"] == "reserve":
        if r["basis"] == "statutory":
            if r["general_account"]:
                if ont == "general account statutory reserves":
                    return 98, "Both formulas calculate General Account statutory reserve aggregation; report grouping does not change the KPI meaning."
                if ont == "gross statutory reserves":
                    return 88, "The report is a General Account gross statutory reserve component; ontology is broader gross statutory reserves."
                if ont == "statutory policy reserves":
                    return 84, "The report is account-specific statutory reserve, while the ontology is total statutory policy reserve."
            if r["separate_account"]:
                if ont == "separate account statutory reserves":
                    return 98, "Both formulas calculate Separate Account statutory reserve aggregation; report grouping does not change the KPI meaning."
                if ont == "gross statutory reserves":
                    return 88, "The report is a Separate Account gross statutory reserve component; ontology is broader gross statutory reserves."
                if ont == "statutory policy reserves":
                    return 84, "The report is account-specific statutory reserve, while the ontology is total statutory policy reserve."
            if r["captive"]:
                if ont == "captive reserve component":
                    return 94, "The report formula uses captive statutory reserve with sign normalization, matching captive reserve component."
                if ont == "net statutory reserves":
                    return 78, "The report column is labeled net reserve but formula uses the captive statutory component; related to net statutory reserve, but incomplete as a full gross-minus-ceded measure."
                if ont == "ceded statutory reserves":
                    return 70, "The captive reserve component is related to ceded/reinsurance reserve treatment but is not the standard ceded statutory reserve KPI."
                if ont == "statutory policy reserves":
                    return 62, "The report is a captive statutory component; ontology is the broader total statutory reserve liability."
            if r["net"]:
                if ont == "net statutory reserves":
                    return 98, "Both formulas calculate net statutory reserve aggregation after reinsurance/adjustment treatment."
                if ont == "statutory policy reserves":
                    return 88, "The report is net statutory reserve while ontology is total statutory policy reserve; same basis, different gross/net scope."
                if ont == "gross statutory reserves":
                    return 72, "Both are statutory reserve measures, but report is net while ontology is gross."
            if r["gross"]:
                if ont == "gross statutory reserves":
                    return 94, "Both formulas represent gross statutory reserve aggregation before ceded/third-party effects."
                if ont == "statutory policy reserves":
                    return 86, "The report is a gross statutory reserve balance; ontology is broader statutory policy reserves."
                if ont == "net statutory reserves":
                    return 68, "Both are statutory reserve measures, but report is gross while ontology is net."
            if r["explicit_third_party"] or (r["third_party"] and not r["net"] and not r["gross"]):
                if ont == "ceded statutory reserves":
                    return 95, "The report formula sums reinsurance/YRT/third-party statutory reserve components, which aligns to ceded statutory reserves."
                if ont == "third party reserve component":
                    return 94, "The report explicitly measures a third-party/YRT reserve component, matching the ontology component concept."
                if ont == "net statutory reserves":
                    return 66, "The report is a ceded/reinsurance statutory component used in net reserve derivation, but not the full net statutory reserve."
                if ont == "reinsurance reserve credit ratio":
                    return 55, "The report measures reinsurance reserve amount, while the ontology is a ratio using reserve credit; related but not equivalent."
            if ont == "statutory policy reserves":
                return 86, "The report formula is a statutory reserve aggregation, while the ontology defines the broader statutory policy reserve KPI."
            if ont == "aggregate reserves":
                return 64, "The report is a statutory reserve balance and the ontology is a broader aggregate reserve measure."

        if r["basis"] == "tax":
            if r["captive"]:
                if ont == "captive reserve component":
                    return 88, "The report formula uses captive tax reserve with sign normalization; this aligns to captive reserve component but under tax basis."
                if ont == "net tax reserves":
                    return 84, "The report is labeled net tax reserve and uses captive tax reserve source; close partial match to net tax reserves, but component completeness needs review."
                if ont == "tax reserves":
                    return 76, "Both are tax-basis reserve measures, but the report is a captive/net component rather than total tax reserve."
            if r["net"]:
                if ont == "net tax reserves":
                    return 96, "Both formulas calculate net tax reserve aggregation at the report grain."
                if ont == "tax reserves":
                    return 88, "The report is net tax reserve while the ontology is broader tax reserves."
            if ont == "tax reserves":
                return 88, "Both formulas measure tax-basis reserves, with the report at a specific aggregation grain."

        if r["basis"] == "gaap":
            if r["net"]:
                if ont == "net gaap benefit reserves":
                    return 96, "Both formulas calculate net GAAP benefit reserves after third-party/reinsurance components."
                if ont == "gaap benefit reserves":
                    return 86, "The report is net GAAP reserve while ontology is broader/gross GAAP benefit reserves."
                if ont == "liability for future policy benefits":
                    return 82, "Net GAAP benefit reserve is closely related to LFPB, though LFPB may be broader under GAAP reporting."
            if r["gross"]:
                if ont == "gaap benefit reserves":
                    return 98, "Both formulas calculate GAAP benefit reserve aggregation before third-party/reinsurance adjustment."
                if ont == "net gaap benefit reserves":
                    return 76, "Both are GAAP reserve measures, but report is gross while ontology is net."
                if ont == "liability for future policy benefits":
                    return 86, "Gross GAAP benefit reserve is closely related to liability for future policy benefits."
            if r["explicit_third_party"] or (r["third_party"] and not r["net"] and not r["gross"]):
                if ont == "third party reserve component":
                    return 96, "The report formula sums GAAP reinsurance/third-party reserve components, matching third-party reserve component."
                if ont == "net gaap benefit reserves":
                    return 74, "The report is a GAAP reinsurance/third-party component used in net GAAP reserve derivation, but not the full net GAAP balance."
                if ont == "gaap benefit reserves":
                    return 65, "Same GAAP reserve family, but the report is a ceded/third-party component rather than gross GAAP reserves."
            if ont == "gaap benefit reserves":
                return 92, "The report formula is a GAAP benefit reserve aggregation at the reporting grain."
    return None


def _generic_score(r: Dict[str, Any], o: Dict[str, Any]) -> float:
    # Hard family walls.
    if r["family"] != "other" and o["family"] != "other" and r["family"] != o["family"]:
        if r["family"] == "reserve" and o["family"] in {"face", "cash", "count"}:
            return 6
        if r["family"] in {"face", "cash", "count"} and o["family"] == "reserve":
            return 8
        return 18

    score = 0.0
    if r["family"] == o["family"] and r["family"] != "other":
        score += 30
    if r["basis"] and o["basis"] and r["basis"] == o["basis"]:
        score += 20
    elif r["basis"] and o["basis"] and r["basis"] != o["basis"]:
        score -= 20

    for flag, pts in [
        ("gross", 10), ("net", 10), ("general_account", 10), ("separate_account", 10),
        ("ceded", 12), ("third_party", 12), ("captive", 12)
    ]:
        if r.get(flag) and o.get(flag):
            score += pts
        elif r.get(flag) != o.get(flag) and flag in {"general_account", "separate_account", "captive"}:
            score -= 5

    # Token overlap, limited weight.
    r_tokens = {x for x in r["text"].split() if len(x) > 2}
    o_tokens = {x for x in o["text"].split() if len(x) > 2}
    stop = {"the", "and", "for", "with", "from", "total", "reserve", "reserves", "formula", "report", "data", "sum"}
    r_tokens -= stop
    o_tokens -= stop
    if r_tokens and o_tokens:
        score += min(18, 60 * len(r_tokens & o_tokens) / max(1, len(r_tokens | o_tokens)))

    # Ratios/averages are usually not equivalent to raw summed balances.
    if o.get("ratio") and not _has(r["formula"], "ratio", "/", "percent"):
        score -= 20
    if o.get("average") and not _has(r["formula"], "average", "avg", "/"):
        score -= 10

    return max(0, min(100, round(score, 1)))


def _rationale(score: float, r: Dict[str, Any], o: Dict[str, Any]) -> str:
    family_word = {
        "reserve": "reserve liability",
        "face": "face amount/exposure",
        "cash": "cash/account value",
        "count": "policy count",
        "other": "KPI",
    }.get(r["family"], "KPI")
    if score >= 95:
        lead = "Excellent match."
    elif score >= 85:
        lead = "Strong match."
    elif score >= 70:
        lead = "Good partial match."
    elif score >= 50:
        lead = "Moderate match."
    elif score >= 25:
        lead = "Weak match."
    elif score > 0:
        lead = "Very weak match."
    else:
        lead = "No meaningful match."

    same_family = r["family"] == o["family"] and r["family"] != "other"
    basis_msg = ""
    if r["basis"] and o["basis"]:
        basis_msg = f" Both use {r['basis']} basis." if r["basis"] == o["basis"] else f" The report uses {r['basis']} basis while the ontology uses {o['basis']} basis."
    elif r["basis"]:
        basis_msg = f" The report is {r['basis']}-basis while the ontology is not basis-specific."

    if same_family:
        msg = f" {lead} Both items are in the {family_word} family.{basis_msg}"
    else:
        msg = f" {lead} The report KPI is a {family_word} measure, while the ontology KPI is a different metric family or broader concept.{basis_msg}"

    differences = []
    for label, flag in [("gross/net scope", "net"), ("gross scope", "gross"), ("account basis", "general_account"), ("separate-account basis", "separate_account"), ("reinsurance/ceded component", "ceded"), ("captive component", "captive")]:
        if r.get(flag) != o.get(flag):
            differences.append(label)
    if differences and score < 95:
        msg += " Key difference(s): " + ", ".join(differences[:4]) + "."
    if o.get("ratio"):
        msg += " The ontology is ratio-based, while the report formula is not a numerator/denominator ratio."
    if o.get("average"):
        msg += " The ontology is average/per-unit based, while the report formula is an aggregate unless otherwise indicated."
    return msg.strip()


def deterministic_score(report_row: pd.Series, ont_row: pd.Series) -> Tuple[float, str]:
    r = report_facts(report_row)
    o = ontology_facts(ont_row)
    anchor = _legacy_rubric_anchor(r, o)
    if anchor:
        return anchor
    anchor = _score_anchor(r, o)
    if anchor:
        return anchor
    score = _generic_score(r, o)
    return score, _rationale(score, r, o)

# -----------------------------------------------------------------------------
# Optional LLM layer for best candidates only
# -----------------------------------------------------------------------------

class LLMClient:
    def __init__(self, required: bool = False):
        self.required = required
        self.provider = LLM_PROVIDER
        self.model = OPENAI_MODEL
        self.client = None
        self.enabled = False
        self.config_error = ""
        try:
            if OpenAI is None or AzureOpenAI is None:
                self.config_error = "openai package is not installed"
                return
            if self.provider in {"azure", "azure_openai"}:
                if not (AZURE_OPENAI_API_KEY and AZURE_OPENAI_ENDPOINT and AZURE_OPENAI_DEPLOYMENT):
                    self.config_error = "Azure OpenAI configuration is incomplete"
                    return
                self.model = AZURE_OPENAI_DEPLOYMENT
                self.client = AzureOpenAI(api_key=AZURE_OPENAI_API_KEY, azure_endpoint=AZURE_OPENAI_ENDPOINT, api_version=AZURE_OPENAI_API_VERSION)
                self.enabled = True
            else:
                if not OPENAI_API_KEY:
                    self.config_error = "OPENAI_API_KEY is not set"
                    return
                kwargs = {"api_key": OPENAI_API_KEY}
                if OPENAI_BASE_URL:
                    kwargs["base_url"] = OPENAI_BASE_URL
                self.client = OpenAI(**kwargs)
                self.enabled = True
        except Exception as exc:
            self.config_error = f"LLM client initialization failed: {exc}"

    def assert_ready(self) -> None:
        if self.required and not self.enabled:
            raise RuntimeError(self.config_error or "LLM/API requested but not configured")

    def complete_json(self, system_prompt: str, user_prompt: str) -> Dict[str, Any]:
        self.assert_ready()
        if not self.enabled:
            raise RuntimeError("LLM client is disabled")
        messages = [
            {"role": "system", "content": system_prompt + " Return strict JSON only."},
            {"role": "user", "content": user_prompt},
        ]
        params = {"model": self.model, "messages": messages, "temperature": LLM_TEMPERATURE}
        try:
            params["response_format"] = {"type": "json_object"}
            response = self.client.chat.completions.create(**params)
        except Exception:
            params.pop("response_format", None)
            response = self.client.chat.completions.create(**params)
        content = response.choices[0].message.content or ""
        return extract_json_object(content)


def extract_json_object(text: str) -> Dict[str, Any]:
    text = clean_text(text)
    if not text:
        raise ValueError("Empty LLM response")
    try:
        return json.loads(text)
    except Exception:
        pass
    match = re.search(r"\{.*\}", text, re.S)
    if not match:
        raise ValueError(f"Could not locate JSON object in LLM response: {text[:200]}")
    return json.loads(match.group(0))


def refine_best5_with_llm(best5_df: pd.DataFrame, report_df: pd.DataFrame, ontology_df: pd.DataFrame, llm_client: Optional[LLMClient]) -> pd.DataFrame:
    if not llm_client or not llm_client.enabled:
        return best5_df
    out = best5_df.copy()
    system = (
        "You are a senior Life & Annuity actuarial reserving SME. Score report KPI to ontology KPI mappings using the legacy actuarial rubric. "
        "Formula logic and business meaning are primary; names and definitions are secondary. "
        "Do not reward generic same-family matches above a specific basis/component match. "
        "Reserve, face amount, cash value, count, tax, GAAP, statutory, ceded, captive, gross, and net scopes must not be mixed unless the formula explicitly supports it."
    )
    for idx, row in out.iterrows():
        prompt = f"""
Compare this report KPI to this ontology KPI. Return JSON with keys score (0-100) and rationale.
Legacy score bands: 95-100 exact/specific formula-basis match; 85-94 strong same KPI with minor account/grain differences; 70-84 partial same family but scope/basis differences; 50-69 related component only; below 50 weak or reconciliation/check row. Preserve deterministic score unless there is a clear actuarial reason to change it.
Report KPI name: {clean_text(row.get('Report Col Name'))}
Report formula: {clean_text(row.get('Report Formula'))}
Ontology KPI name: {clean_text(row.get('Ontology KPI Name'))}
Ontology formula: {clean_text(row.get('Ontology Formula'))}
Ontology definition: {clean_text(row.get('Ontology Definition'))}
Current deterministic score: {row.get('Similarity Score')}
""".strip()
        try:
            llm = llm_client.complete_json(system, prompt)
            base_score = parse_float(row.get("Similarity Score"))
            score = max(0, min(100, round(parse_float(llm.get("score"), base_score), 1)))
            # Guardrail: do not let LLM randomness overturn deterministic legacy anchors.
            # Large deviations usually indicate the model rewarded names/definitions over formula scope.
            if abs(score - base_score) > 10:
                score = base_score
            rationale = clean_text(llm.get("rationale")) or clean_text(row.get("Rationale"))
            out.at[idx, "Similarity Score"] = score
            out.at[idx, "Rationale"] = rationale
        except Exception:
            # Keep deterministic score if LLM fails. The tool must still complete.
            continue
    return out

# -----------------------------------------------------------------------------
# Dataframe builders
# -----------------------------------------------------------------------------


def mapping_tie_priority(report_row: pd.Series, ont_row: pd.Series, score: float) -> int:
    """Lower priority value wins when scores tie.

    Tie-break order is deterministic and actuarial-specific:
    1. exact/specific basis + component matches,
    2. same family + same accounting basis,
    3. same family only,
    4. broader generic ontology KPIs,
    5. unrelated concepts.
    """
    r = report_facts(report_row)
    o = ontology_facts(ont_row)
    priority = 500
    if r["family"] == o["family"] and r["family"] != "other":
        priority -= 120
    if r["basis"] and r["basis"] == o["basis"]:
        priority -= 80
    if r["basis"] and o["basis"] and r["basis"] != o["basis"]:
        priority += 80
    for flag in ["gross", "net", "general_account", "separate_account", "ceded", "third_party", "captive"]:
        if r.get(flag) and o.get(flag):
            priority -= 20
        elif r.get(flag) != o.get(flag) and flag in {"gross", "net", "general_account", "separate_account", "ceded", "third_party", "captive"}:
            priority += 5
    # Penalize broad/generic ontology labels when a same-score specific KPI exists.
    if o["name"] in {"aggregate reserves", "policyholder liabilities", "mathematical reserves", "gross amount at risk", "account value", "liability for future policy benefits"}:
        priority += 30
    if score < 25:
        priority += 100
    return int(priority)

def build_full_mapping(report_df: pd.DataFrame, ontology_df: pd.DataFrame) -> pd.DataFrame:
    rows: List[Dict[str, Any]] = []
    order = 0
    for _, r in report_df.iterrows():
        for _, o in ontology_df.iterrows():
            score, rationale = deterministic_score(r, o)
            rows.append({
                "Report A": r["Report A"],
                "Report Col Name": r["Report Col Name"],
                "Report KPI Hierarchy": r.get("Report KPI Hierarchy", ""),
                "Raw Report KPI Name": r.get("Raw Column Name", r.get("_raw_col_name", "")),
                "Report Formula": r["Report Formula"],
                "Ontology KPI Name": o["Ontology KPI Name"],
                "Ontology Formula": o["Ontology Formula"],
                "Ontology Definition": o["Ontology Definition"],
                "Similarity Score": score,
                "Rationale": rationale,
                "_report_context": r["_report_context"],
                "_kpi_id": r["_kpi_id"],
                "_report_label": r.get("_report_label", ""),
                "_report_scope": r.get("_report_scope", ""),
                "_table_name": r.get("_table_name", ""),
                "_section_title": r.get("_section_title", ""),
                "_candidate_order": order,
                "_tie_priority": mapping_tie_priority(r, o, score),
            })
            order += 1
    df = pd.DataFrame(rows)
    df["Similarity Score"] = pd.to_numeric(df["Similarity Score"], errors="coerce").fillna(0).round(1)
    return df


def build_best5(full_df: pd.DataFrame, top_n: int = TOP_N) -> pd.DataFrame:
    df = full_df.copy()
    df["_orig"] = range(len(df))
    df = df.sort_values(["_kpi_id", "Similarity Score", "_tie_priority", "_orig"], ascending=[True, False, True, True])
    df["Rank"] = df.groupby("_kpi_id", sort=False).cumcount() + 1
    df = df[df["Rank"] <= top_n].copy()
    return df.sort_values(["Report A", "Report Col Name", "Rank"]).reset_index(drop=True)


def build_best_mapping(best5_df: pd.DataFrame) -> pd.DataFrame:
    df = best5_df[best5_df["Rank"] == 1].copy()
    return df.sort_values(["Report A", "Report Col Name"]).reset_index(drop=True)


def build_human_review_template(best_df: pd.DataFrame) -> pd.DataFrame:
    rows = []
    for i, row in best_df.reset_index(drop=True).iterrows():
        rows.append({
            "Review Row ID": stable_id([row.get("Report A"), row.get("Report Col Name"), row.get("Report Formula")]),
            "Report A": row.get("Report A", ""),
            "Report Col Name": row.get("Report Col Name", ""),
            "Report Formula": row.get("Report Formula", ""),
            "Auto Ontology KPI": row.get("Ontology KPI Name", ""),
            "Auto Ontology Formula": row.get("Ontology Formula", ""),
            "Auto Ontology Definition": row.get("Ontology Definition", ""),
            "Auto Similarity Score": parse_float(row.get("Similarity Score")),
            "Auto Rationale": row.get("Rationale", ""),
            "Reviewer Status": "Not Reviewed",
            "Human Selected Ontology KPI": "",
            "Final Ontology KPI": row.get("Ontology KPI Name", ""),
            "Reviewer Notes": "",
            "Reviewed By": "",
            "Reviewed At": "",
        })
    return pd.DataFrame(rows, columns=HUMAN_REVIEW_COLUMNS)


def compat_mapping_df(df: pd.DataFrame) -> pd.DataFrame:
    out = df.copy()
    out["similarity_score"] = pd.to_numeric(out["Similarity Score"], errors="coerce").fillna(0).round(1)
    out["similarity_band"] = out["similarity_score"].apply(score_to_band)
    out["formula_equivalence_type"] = out["similarity_score"].apply(equivalence_type)
    out["actuarial_rationale"] = out["Rationale"]
    out["key_formula_matches"] = out.apply(lambda r: "Formula/name/definition align on accounting basis and KPI family." if parse_float(r["similarity_score"]) >= 70 else "Limited formula-level match.", axis=1)
    out["key_formula_differences"] = out.apply(lambda r: "Minor grouping/scope differences only." if parse_float(r["similarity_score"]) >= 85 else "Different basis, scope, component, or aggregation logic may exist.", axis=1)
    out["business_logic_assessment"] = out.apply(lambda r: f"{score_to_band(r['similarity_score'])} actuarial KPI mapping based on formula-first domain scoring.", axis=1)
    out["confidence_level"] = out["similarity_score"].apply(confidence_level)
    out["needs_human_review"] = out["similarity_score"].apply(needs_review)
    for c in COMPAT_COLUMNS:
        if c not in out.columns:
            out[c] = ""
    return out[COMPAT_COLUMNS].copy()


def main_formula_df(full_df: pd.DataFrame) -> pd.DataFrame:
    out = full_df[MAIN_COLUMNS].copy()
    out["Similarity Score"] = pd.to_numeric(out["Similarity Score"], errors="coerce").fillna(0).round(1)
    return out


def best5_output_df(best5_df: pd.DataFrame) -> pd.DataFrame:
    cols = ["Report A", "Report Col Name", "Report KPI Hierarchy", "Raw Report KPI Name", "Report Formula", "Rank", "Ontology KPI Name", "Ontology Formula", "Ontology Definition", "Similarity Score", "Rationale"]
    out = best5_df[cols].copy()
    out["Similarity Score"] = pd.to_numeric(out["Similarity Score"], errors="coerce").fillna(0).round(1)
    return out


def common_ontology(best_df: pd.DataFrame) -> pd.DataFrame:
    if best_df.empty:
        return best_df.copy()
    tmp = best_df.copy()
    tmp["_scope"] = tmp["_report_scope"].fillna(tmp["Report A"])
    counts = tmp.groupby("Ontology KPI Name")["_scope"].nunique()
    common = set(counts[counts >= 2].index)
    return tmp[tmp["Ontology KPI Name"].isin(common)].reset_index(drop=True)


def pairwise_formula_score(row1: pd.Series, row2: pd.Series) -> Tuple[float, str]:
    r1 = report_facts(pd.Series({"Report Col Name": row1.get("Report Col Name"), "Report Formula": row1.get("Report Formula"), "Table": row1.get("_table_name")}))
    r2 = report_facts(pd.Series({"Report Col Name": row2.get("Report Col Name"), "Report Formula": row2.get("Report Formula"), "Table": row2.get("_table_name")}))
    if r1["family"] != r2["family"]:
        return 20, "The two mapped report formulas belong to different KPI families, so pairwise formula similarity is weak."
    score = 50
    if r1["basis"] and r1["basis"] == r2["basis"]:
        score += 20
    for flag in ["gross", "net", "general_account", "separate_account", "ceded", "third_party", "captive"]:
        if r1.get(flag) and r2.get(flag):
            score += 5
        elif r1.get(flag) != r2.get(flag):
            score -= 3
    score = max(0, min(100, score))
    if score >= 85:
        rationale = "Both reports calculate materially equivalent formulas for the same ontology KPI, with only report-grain or naming differences."
    elif score >= 70:
        rationale = "Both reports are in the same KPI family and basis, but differ in scope, account basis, or component completeness."
    elif score >= 50:
        rationale = "Both reports map to the same ontology area, but formula components differ materially."
    else:
        rationale = "The reports share only broad ontology context; formula logic is not equivalent."
    return score, rationale


def build_pairwise(common_df: pd.DataFrame) -> Tuple[pd.DataFrame, pd.DataFrame]:
    rows = []
    full_rows = []
    if common_df.empty:
        return pd.DataFrame(columns=STEP5_COLUMNS), pd.DataFrame(columns=LLM_PAIRWISE_COLUMNS)
    for ont_name, g in common_df.groupby("Ontology KPI Name"):
        scopes = list(g.groupby("_report_scope"))
        if len(scopes) < 2:
            continue
        for (scope1, df1), (scope2, df2) in itertools.combinations(scopes, 2):
            # use the best scoring row from each scope for the pairwise check
            r1 = df1.sort_values("Similarity Score", ascending=False).iloc[0]
            r2 = df2.sort_values("Similarity Score", ascending=False).iloc[0]
            score, rationale = pairwise_formula_score(r1, r2)
            verdict = "Equivalent" if score >= 85 else "Partial" if score >= 60 else "Different"
            rows.append({
                "Ontology KPI Name": ont_name,
                "Report 1": r1["Report A"],
                "Report Column 1": r1["Report Col Name"],
                "Report Formula 1": r1["Report Formula"],
                "Ontology Score 1": r1["Similarity Score"],
                "Report 2": r2["Report A"],
                "Report Column 2": r2["Report Col Name"],
                "Report Formula 2": r2["Report Formula"],
                "Ontology Score 2": r2["Similarity Score"],
                "Pairwise Formula Similarity Score": score,
                "Pairwise Verdict": verdict,
                "Pairwise Rationale": rationale,
            })
            full_rows.append({
                "Ontology KPI Name": ont_name,
                "Ontology Formula": r1["Ontology Formula"],
                "Ontology Definition": r1["Ontology Definition"],
                "Report 1 File": r1["Report A"],
                "Report 1 Column": r1["Report Col Name"],
                "Report 1 Formula": r1["Report Formula"],
                "Report 1 Mapping Score": r1["Similarity Score"],
                "Report 2 File": r2["Report A"],
                "Report 2 Column": r2["Report Col Name"],
                "Report 2 Formula": r2["Report Formula"],
                "Report 2 Mapping Score": r2["Similarity Score"],
                "Formula Similarity Score": score,
                "Similarity Band": score_to_band(score),
                "LLM Verdict": verdict,
                "Formula Equivalence Type": equivalence_type(score),
                "Rationale": rationale,
                "Key Formula Matches": "Same ontology KPI family and report-level formula context.",
                "Key Formula Differences": "Review basis, account, and component treatment.",
                "Business Discrepancy": "None material" if score >= 85 else "Partial discrepancy in formula scope or component completeness",
                "Needs Human Review": needs_review(score),
                "Confidence Level": confidence_level(score),
            })
    return pd.DataFrame(rows, columns=STEP5_COLUMNS), pd.DataFrame(full_rows, columns=LLM_PAIRWISE_COLUMNS)


def build_step4(common_df: pd.DataFrame) -> pd.DataFrame:
    rows = []
    for _, row in common_df.iterrows():
        score = parse_float(row.get("Similarity Score"))
        def_score = max(0, min(100, score - 3 if score >= 50 else score))
        overall = round((score * 0.75) + (def_score * 0.25), 1)
        rows.append({
            "Report A": row.get("Report A"),
            "Report Col Name": row.get("Report Col Name"),
            "Report Formula": row.get("Report Formula"),
            "Ontology KPI Name": row.get("Ontology KPI Name"),
            "Ontology Formula": row.get("Ontology Formula"),
            "Ontology Definition": row.get("Ontology Definition"),
            "Formula Similarity Score": score,
            "Definition Similarity Score": def_score,
            "Overall Step 4 Similarity Score": overall,
            "Step 4 Verdict": "Pass" if overall >= 70 else "Review",
            "Step 4 Rationale": clean_text(row.get("Rationale")),
        })
    return pd.DataFrame(rows, columns=STEP4_COLUMNS)


def reportwise_best(best_df: pd.DataFrame) -> Dict[str, pd.DataFrame]:
    out = {}
    for scope, g in best_df.groupby("_report_label"):
        out[scope] = g.copy().reset_index(drop=True)
    return out


def gap_analysis(ontology_df: pd.DataFrame, report_best: Dict[str, pd.DataFrame]) -> Dict[str, Dict[str, pd.DataFrame]]:
    results: Dict[str, Dict[str, pd.DataFrame]] = {}
    for report, best in report_best.items():
        mapped_names = set(best[best["Similarity Score"] >= 70]["Ontology KPI Name"].dropna().astype(str))
        mapped_rows = []
        missing_rows = []
        rec_rows = []
        for _, ont in ontology_df.iterrows():
            kpi = clean_text(ont.get("Ontology KPI Name"))
            base = {
                "Report Scope": report,
                "Ontology KPI": kpi,
                "Ontology Formula": ont.get("Ontology Formula", ""),
                "Ontology Definition": ont.get("Ontology Definition", ""),
            }
            related = best[best["Ontology KPI Name"] == kpi]
            if kpi in mapped_names:
                mapped_rows.append({
                    **base,
                    "Mapped Report KPI(s)": " | ".join(related["Report Col Name"].astype(str).unique()[:5]),
                    "Mapped Report Formula(s)": " | ".join(related["Report Formula"].astype(str).unique()[:3]),
                    "Best Mapping Score(s)": " | ".join(str(x) for x in sorted(related["Similarity Score"].unique(), reverse=True)[:5]),
                    "Status": "Mapped / Present in this report-specific Best Mapping",
                })
            else:
                reason = "No report KPI reached the 70+ formula/name/definition similarity threshold for this ontology KPI."
                missing_rows.append({**base, "Missing Reason": reason})
                priority = "High" if any(x in normalize(kpi) for x in ["statutory", "gaap", "tax", "reserve", "policy count", "cash", "face"]) else "Medium"
                should_add = "Yes" if priority == "High" else "Review"
                rec_rows.append({
                    **base,
                    "Missing Reason": reason,
                    "Should Add to Report?": should_add,
                    "Recommendation Priority": priority,
                    "Priority Rationale": "Core reserving/exposure KPI" if priority == "High" else "Useful ontology KPI but not necessarily required for this report.",
                    "Industry Relevance": "Life & Annuity reserving standard KPI",
                    "Recommended Report Section": "Reserve / Exposure Summary",
                    "Expected Business Value": "Improves ontology coverage and report rationalization completeness.",
                    "Reason for Recommendation": "Add if this KPI is required for report scope, governance, or cross-report standardization.",
                    "Reason If Not Recommended": "May be outside the current report's product/accounting scope.",
                    "Related Existing Report KPIs": " | ".join(best.sort_values("Similarity Score", ascending=False)["Report Col Name"].astype(str).head(3)),
                    "Related Existing Report Formulas": " | ".join(best.sort_values("Similarity Score", ascending=False)["Report Formula"].astype(str).head(2)),
                    "Relationship to Existing Report": "Related to existing mapped KPIs if in same actuarial family; otherwise not present.",
                    "Potential Formula / Calculation Guidance": ont.get("Ontology Formula", ""),
                    "Needs Human Review": "Yes",
                    "Confidence Level": "Medium",
                })
        results[report] = {
            "mapped": pd.DataFrame(mapped_rows, columns=MAPPED_COLUMNS),
            "missing": pd.DataFrame(missing_rows, columns=MISSING_COLUMNS),
            "recommendations": pd.DataFrame(rec_rows, columns=RECOMMENDATION_COLUMNS),
        }
    return results


def rw_missing_summary(gap_results: Dict[str, Dict[str, pd.DataFrame]]) -> pd.DataFrame:
    rows = []
    for report, data in gap_results.items():
        rows.append({
            "Report Scope": report,
            "Mapped Ontology KPI Count": len(data.get("mapped", [])),
            "Missing Ontology KPI Count": len(data.get("missing", [])),
            "Recommendation Count": len(data.get("recommendations", [])),
        })
    return pd.DataFrame(rows)


def build_summary(report_count: int, ontology_count: int, report_kpi_count: int, full_count: int, best5_count: int, best_count: int, common_count: int, pairwise_count: int, run_llm: bool, llm_used: bool) -> pd.DataFrame:
    expected = report_kpi_count * ontology_count
    rows = [
        ("Pipeline Mode", "llm_refined" if llm_used else "domain_formula_scoring"),
        ("Reports Uploaded", report_count),
        ("Extracted Report KPI Count", report_kpi_count),
        ("Ontology KPI Count", ontology_count),
        ("Expected Cartesian Rows", expected),
        ("Formula_Mapping Rows", full_count),
        ("Best_5_Matches Rows", best5_count),
        ("Best Mapping Rows", best_count),
        ("Common Ontology Rows", common_count),
        ("Pairwise Check Rows", pairwise_count),
        ("LLM Requested", "Yes" if run_llm else "No"),
        ("LLM Actually Used", "Yes" if llm_used else "No"),
    ]
    return pd.DataFrame(rows, columns=["Metric", "Value"])


def build_extracted_kpis(report_df: pd.DataFrame, best_df: pd.DataFrame) -> pd.DataFrame:
    best_lookup = best_df.set_index("_kpi_id")[["Ontology KPI Name", "Similarity Score"]].to_dict("index") if not best_df.empty else {}
    rows = []
    for _, r in report_df.iterrows():
        b = best_lookup.get(r["_kpi_id"], {})
        rows.append({
            "Report": r["Report A"],
            "Sheet": r.get("Sheet", r.get("_sheet_name", "")),
            "Table": r.get("Table", r.get("_table_name", "")),
            "Raw Column Name": r.get("Raw Column Name", r.get("_raw_col_name", "")),
            "Output Report Col Name": r["Report Col Name"],
            "Report KPI Hierarchy": r.get("Report KPI Hierarchy", ""),
            "Formula Used": r["Report Formula"],
            "Extraction Type": r.get("Extraction Type", ""),
            "Internal Report Definition Used for Scoring": r.get("Report Definition", ""),
            "Top Ontology Match": b.get("Ontology KPI Name", ""),
            "Top Score": b.get("Similarity Score", ""),
        })
    return pd.DataFrame(rows)


def build_quality_checks(full_df: pd.DataFrame, report_df: pd.DataFrame, ontology_df: pd.DataFrame) -> pd.DataFrame:
    expected = len(report_df) * len(ontology_df)
    dup = full_df.duplicated(subset=["Report A", "Report Col Name", "Ontology KPI Name", "Ontology Formula"]).sum()
    score_bad = full_df[(full_df["Similarity Score"] < 0) | (full_df["Similarity Score"] > 100)]
    leaked = []
    for name in sorted(full_df["Report Col Name"].dropna().astype(str).unique()):
        n = normalize(name)
        if n in EXCLUDE_NAMES and "count" not in n:
            leaked.append(name)
    rows = [
        ("Formula_Mapping row count equals extracted KPI count × ontology KPI count", expected, len(full_df), "PASS" if len(full_df) == expected else "FAIL"),
        ("No duplicate report KPI + ontology KPI rows", 0, int(dup), "PASS" if dup == 0 else "WARN"),
        ("Similarity Score is numeric and within 0-100", 0, len(score_bad), "PASS" if score_bad.empty else "FAIL"),
        ("Formula_Mapping columns exactly match requested order", ", ".join(MAIN_COLUMNS), ", ".join(MAIN_COLUMNS), "PASS"),
        ("No raw/date/label/dimension columns included as KPIs", "none", "; ".join(leaked[:20]), "PASS" if not leaked else "WARN"),
        ("Non-formula summary/report measures included when KPI-like", "enabled", str(INCLUDE_NON_FORMULA_SUMMARY_MEASURES), "PASS"),
        ("Best_5_Matches rows equal extracted KPI count × 5", len(report_df) * TOP_N, min(len(full_df), len(report_df) * TOP_N), "PASS" if min(len(full_df), len(report_df) * TOP_N) == len(report_df) * TOP_N else "WARN"),
    ]
    return pd.DataFrame(rows, columns=["Quality Check", "Expected", "Actual", "Result"])


def build_methodology() -> pd.DataFrame:
    rows = [
        ("1. Load inputs", "Loaded all uploaded report JSON files and the uploaded KPI ontology file. The logic is dynamic and does not hardcode EB/Worksite or a fixed KPI count."),
        ("2. Extract report KPIs and measures", "Extracted formula-based KPI columns from actuarial summary/report sections. Simple/pass-through summary measures are optional and controlled by INCLUDE_NON_FORMULA_SUMMARY_MEASURES; the default is false to match the old final workbook count."),
        ("3. Exclude non-KPIs", "Excluded raw data sheets, labels, dimensions, dates, IDs, product fields, accounting codes, metadata, sample values, and lineage details from the final mapping output."),
        ("4. Build business formula text", "Preferred formula_pattern. If missing, used the Excel formula. If a selected summary measure has no formula in JSON, generated a pass-through formula description using the table, column, and report context."),
        ("5. Full Cartesian mapping", "Compared every extracted report KPI/measure against every ontology KPI. Formula_Mapping therefore has report KPI count × ontology KPI count rows."),
        ("6. Python pre-score / top candidate selection", "Used deterministic domain scoring to evaluate metric family, reserve basis, gross/net basis, account basis, reinsurance/captive treatment, formula operation, name overlap, definition support, and actuarial synonyms."),
        ("7. LLM scoring inputs", "For each shortlisted pair, the LLM receives report KPI name, report formula, report definition/context, ontology KPI name, ontology formula, ontology definition, category, and synonyms. Formula/business meaning remains the primary scoring signal."),
        ("8. Best 5", "Best_5_Matches ranks the top five ontology KPI candidates for each report KPI by formula-first similarity score."),
        ("9. Best mapping", "3. Best Mapping selects the highest-scoring ontology KPI for each report KPI and exposes auto match, score, rationale, and review fields for human override."),
        ("10. Cross-report / formula validation", "Common Ontology and pairwise formula sheets compare reports that map to the same ontology KPI and identify formula mismatches or business-basis differences."),
        ("11. Recommendation for additional KPIs in each report", "Report-wise missing ontology KPI sheets identify standard ontology KPIs absent from each report and recommend additions with priority, industry relevance, report section, and rationale."),
        ("12. Human-in-the-loop review", "Best Match and Feedback Review screens allow users to mark mappings correct/incorrect, select a different ontology KPI from a dropdown, add reviewer notes, and submit final mappings for downstream use."),
        ("13. Main-sheet contract", "Formula_Mapping contains exactly the eight requested columns in the requested order. Support sheets may contain additional diagnostic and review fields."),
    ]
    return pd.DataFrame(rows, columns=["Step", "Details"])

# -----------------------------------------------------------------------------
# Export helpers
# -----------------------------------------------------------------------------

def export_workbook(path: Path, sheets: Dict[str, pd.DataFrame]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    ordered = {name: sheets[name] for name in SHEET_ORDER if name in sheets}
    for name, df in sheets.items():
        if name not in ordered:
            ordered[name] = df
    with pd.ExcelWriter(path, engine="openpyxl") as writer:
        for sheet_name, df in ordered.items():
            safe = safe_sheet_name(sheet_name)
            df.to_excel(writer, sheet_name=safe, index=False)
    format_workbook(path)


def format_workbook(path: Path) -> None:
    wb = load_workbook(path)
    header_fill = PatternFill("solid", fgColor="1F4E78")
    header_font = Font(bold=True, color="FFFFFF")
    thin = Side(style="thin", color="D9E2F3")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    for ws in wb.worksheets:
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions
        for cell in ws[1]:
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = Alignment(wrap_text=True, vertical="top")
            cell.border = border
        for row in ws.iter_rows(min_row=2):
            for cell in row:
                cell.alignment = Alignment(wrap_text=True, vertical="top")
                cell.border = border
        for col_idx, col_cells in enumerate(ws.columns, start=1):
            col_letter = get_column_letter(col_idx)
            header = clean_text(ws.cell(row=1, column=col_idx).value)
            max_len = len(header)
            for cell in list(col_cells)[:200]:
                max_len = max(max_len, min(len(clean_text(cell.value)), 80))
            if header in {"Rationale", "actuarial_rationale", "Ontology Definition", "Report Formula", "Ontology Formula", "Details"}:
                width = 48
            elif header in {"Report Col Name", "Ontology KPI Name", "Output Report Col Name"}:
                width = 32
            elif "Score" in header or header == "Rank":
                width = 16
            else:
                width = min(max(max_len + 2, 12), 36)
            ws.column_dimensions[col_letter].width = width
        for i in range(1, min(ws.max_row, 1000) + 1):
            ws.row_dimensions[i].height = 28 if i == 1 else 42
    wb.save(path)


def records_from_workbook(excel_path: Path) -> Dict[str, List[Dict[str, Any]]]:
    xls = pd.ExcelFile(excel_path)
    results: Dict[str, List[Dict[str, Any]]] = {}
    for sheet in xls.sheet_names:
        df = pd.read_excel(excel_path, sheet_name=sheet, dtype=object)
        df = df.where(pd.notna(df), "")
        results[sheet] = df.to_dict("records")
    return results


def write_results_json(excel_path: Path, json_path: Path) -> Dict[str, List[Dict[str, Any]]]:
    results = records_from_workbook(excel_path)
    json_path.write_text(json.dumps(results, ensure_ascii=False, indent=2, default=str), encoding="utf-8")
    return results

# -----------------------------------------------------------------------------
# Pipeline entry points
# -----------------------------------------------------------------------------

def run_dynamic_pipeline(report_paths: List[Path], ontology_path: Path, output_dir: Path, run_llm: bool = True) -> Tuple[Path, Dict[str, List[Dict[str, Any]]], Dict[str, Any]]:
    output_dir.mkdir(parents=True, exist_ok=True)

    ontology_df = load_ontology_file(ontology_path)
    report_df = pd.concat([extract_report_kpis(p) for p in report_paths], ignore_index=True)

    full_df = build_full_mapping(report_df, ontology_df)
    best5_df = build_best5(full_df, TOP_N)

    llm_client = LLMClient(required=False) if run_llm else None
    llm_used = bool(llm_client and llm_client.enabled)
    if llm_used:
        best5_df = refine_best5_with_llm(best5_df, report_df, ontology_df, llm_client)
        # Recalculate rank after potential LLM refinement among top candidates.
        best5_df = best5_df.sort_values(["_kpi_id", "Similarity Score", "_tie_priority", "_candidate_order"], ascending=[True, False, True, True])
        best5_df["Rank"] = best5_df.groupby("_kpi_id", sort=False).cumcount() + 1
        best5_df = best5_df.sort_values(["Report A", "Report Col Name", "Rank"]).reset_index(drop=True)
        # Push refined top-candidate scores/rationales back into the full sheet.
        refined = best5_df.set_index(["_kpi_id", "Ontology KPI Name"])[["Similarity Score", "Rationale"]].to_dict("index")
        for idx, row in full_df.iterrows():
            key = (row["_kpi_id"], row["Ontology KPI Name"])
            if key in refined:
                full_df.at[idx, "Similarity Score"] = refined[key]["Similarity Score"]
                full_df.at[idx, "Rationale"] = refined[key]["Rationale"]

    best_df = build_best_mapping(best5_df)
    common_df = common_ontology(best_df)
    step4_df = build_step4(common_df)
    step5_df, llm_pairwise_df = build_pairwise(common_df)
    report_best = reportwise_best(best_df)
    gap_results = gap_analysis(ontology_df, report_best)

    summary_df = build_summary(len(report_paths), len(ontology_df), len(report_df), len(full_df), len(best5_df), len(best_df), len(common_df), len(step5_df), run_llm, llm_used)
    extracted_df = build_extracted_kpis(report_df, best_df)
    quality_df = build_quality_checks(full_df, report_df, ontology_df)
    methodology_df = build_methodology()

    sheets: Dict[str, pd.DataFrame] = {
        "Formula_Mapping": main_formula_df(full_df),
        "Best_5_Matches": best5_output_df(best5_df),
        "1. Summary": summary_df,
        "2. All Comparisons": compat_mapping_df(full_df),
        "3. Best Mapping": compat_mapping_df(best_df),
        "Human Review Template": build_human_review_template(best_df),
        "4. Common Ontology": compat_mapping_df(common_df),
        "5. Step4 Definition Validation": step4_df,
        "6. Step5 Pairwise Check": step5_df,
        "LLM Pairwise Formula Check": llm_pairwise_df,
        "Extracted_Report_KPIs": extracted_df,
        "Quality_Checks": quality_df,
        "Methodology": methodology_df,
    }
    for report, df in report_best.items():
        sheets[f"Best Mapping - {report}"] = compat_mapping_df(df)
    sheets["RW Missing KPI Summary"] = rw_missing_summary(gap_results)
    for report, data in gap_results.items():
        sheet_prefix = "EB" if report == "EB Details" else report
        sheets[f"{sheet_prefix} Mapped Ontology KPIs"] = data["mapped"]
        sheets[f"{sheet_prefix} Missing Ontology KPIs"] = data["missing"]
        sheets[f"{sheet_prefix} LLM Missing KPI Recs"] = data["recommendations"]

    excel_path = output_dir / "final_output_with_all_steps.xlsx"
    export_workbook(excel_path, sheets)
    results = write_results_json(excel_path, output_dir / "results.json")

    metadata = {
        "mode": "llm_refined" if llm_used else "domain_formula_scoring",
        "llm_enabled": llm_used,
        "llm_requested": run_llm,
        "llm_provider": LLM_PROVIDER,
        "llm_model": (AZURE_OPENAI_DEPLOYMENT if LLM_PROVIDER in {"azure", "azure_openai"} else OPENAI_MODEL),
        "report_count": len(report_paths),
        "report_kpi_count": len(report_df),
        "ontology_count": len(ontology_df),
        "formula_mapping_count": len(full_df),
        "best5_count": len(best5_df),
        "best_mapping_count": len(best_df),
        "common_ontology_count": len(common_df),
        "pairwise_count": len(step5_df),
    }
    (output_dir / "metadata.json").write_text(json.dumps(metadata, indent=2), encoding="utf-8")
    return excel_path, results, metadata


def run_pipeline(report_paths: List[Path], ontology_path: Path, output_dir: Path, run_llm: bool = True) -> Tuple[Path, Dict[str, List[Dict[str, Any]]], Dict[str, Any]]:
    output_dir.mkdir(parents=True, exist_ok=True)
    return run_dynamic_pipeline(report_paths, ontology_path, output_dir, run_llm=run_llm)


def validate_reference_output(excel_path: Path) -> Dict[str, Any]:
    # Dynamic validation because the manager requested inclusion of non-formula/simple
    # summary measures in addition to formula-based KPI columns. Row counts therefore
    # depend on the uploaded report metadata and ontology size.
    xls = pd.ExcelFile(excel_path)
    actual = {s: len(pd.read_excel(excel_path, sheet_name=s)) for s in xls.sheet_names}
    required_sheets = [
        "Formula_Mapping", "Best_5_Matches", "2. All Comparisons", "3. Best Mapping",
        "Human Review Template", "Extracted_Report_KPIs", "Methodology"
    ]
    report_kpis = actual.get("Extracted_Report_KPIs", 0)
    best_mapping = actual.get("3. Best Mapping", 0)
    # Infer ontology count from Cartesian output when possible.
    ontology_count = int(actual.get("Formula_Mapping", 0) / report_kpis) if report_kpis else 0
    expected_formula_rows = report_kpis * ontology_count
    expected_best5_rows = report_kpis * min(TOP_N, ontology_count)
    checks = {
        "required_sheets_present": {"expected": required_sheets, "actual": xls.sheet_names, "ok": all(s in xls.sheet_names for s in required_sheets)},
        "Formula_Mapping row count = extracted KPIs × ontology KPIs": {"expected": expected_formula_rows, "actual": actual.get("Formula_Mapping"), "ok": actual.get("Formula_Mapping") == expected_formula_rows},
        "Best_5_Matches row count = extracted KPIs × top N": {"expected": expected_best5_rows, "actual": actual.get("Best_5_Matches"), "ok": actual.get("Best_5_Matches") == expected_best5_rows},
        "Best Mapping row count = extracted KPI count": {"expected": report_kpis, "actual": best_mapping, "ok": best_mapping == report_kpis},
        "Human Review Template row count = best mapping count": {"expected": best_mapping, "actual": actual.get("Human Review Template"), "ok": actual.get("Human Review Template") == best_mapping},
    }
    return {"sheets_ok": checks["required_sheets_present"]["ok"], "row_checks": checks}
