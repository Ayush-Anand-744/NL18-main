import argparse
import copy
import csv
import glob
import io
import json
import logging
import os
import re
import zipfile
from collections import defaultdict
from datetime import datetime
from pathlib import Path

import openpyxl
import pdfplumber

try:
    import yaml
except Exception:
    yaml = None

from dateutil import parser as dtparser
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

# ── defaults ──────────────────────────────────────────────────────────────────
PDF_INPUT_FOLDER        = r"C:\Users\ayush\Downloads\NL_Disclosure_AI_Agent\outputs\_NL_SORTED_ALL\NL-18\2025-2026_Q3"
AUTO_SAVE_OUTPUT_FOLDER = r"C:\Users\ayush\Downloads\NL_Disclosure_AI_Agent\outputs"

NL_CODE = "NL18"

# ── company registry (shared across all NL formatters) ────────────────────────
COMPANY_MAP = {
    "bajaj":            ("BGIL",             "00-BGIL",             "Private Sector Insurers", "BGIL",               "GI Company"),
    "bgil":             ("BGIL",             "00-BGIL",             "Private Sector Insurers", "BGIL",               "GI Company"),
    "icici":            ("ICICILombard",      "01-ICICILombard",     "Private Sector Insurers", "Top 5 Private Players", "GI Company"),
    "lombard":          ("ICICILombard",      "01-ICICILombard",     "Private Sector Insurers", "Top 5 Private Players", "GI Company"),
    "icicilombard":     ("ICICILombard",      "01-ICICILombard",     "Private Sector Insurers", "Top 5 Private Players", "GI Company"),
    "tata":             ("TATAAIG",           "02-TATAAIG",          "Private Sector Insurers", "Top 5 Private Players", "GI Company"),
    "tataaig":          ("TATAAIG",           "02-TATAAIG",          "Private Sector Insurers", "Top 5 Private Players", "GI Company"),
    "hdfc":             ("HDFCERGO",          "03-HDFCERGO",         "Private Sector Insurers", "Top 5 Private Players", "GI Company"),
    "hdfcergo":         ("HDFCERGO",          "03-HDFCERGO",         "Private Sector Insurers", "Top 5 Private Players", "GI Company"),
    "digit":            ("GODIGIT",           "04-GODIGIT",          "Private Sector Insurers", "Top 5 Private Players", "GI Company"),
    "godigit":          ("GODIGIT",           "04-GODIGIT",          "Private Sector Insurers", "Top 5 Private Players", "GI Company"),
    "sbi":              ("SBI",               "05-SBI",              "Private Sector Insurers", "Top 5 Private Players", "GI Company"),
    "sbigeneral":       ("SBI",               "05-SBI",              "Private Sector Insurers", "Top 5 Private Players", "GI Company"),
    "star":             ("STAR",              "06-STAR",             "SAHI",                    "Others",             "Others"),
    "starhealth":       ("STAR",              "06-STAR",             "SAHI",                    "Others",             "Others"),
    "generali":         ("GeneraliCentral",   "07-GenraliCentral",   "Private Sector Insurers", "Others",             "GI Company"),
    "newindia":         ("NEWINDIA",          "08-NEWINDIA",         "Public Sector Insurers",  "Others",             "GI Company"),
    "new india":        ("NEWINDIA",          "08-NEWINDIA",         "Public Sector Insurers",  "Others",             "GI Company"),
    "oriental":         ("ORIENTAL",          "09-ORIENTAL",         "Public Sector Insurers",  "Others",             "GI Company"),
    "indusind":         ("INDUSIND",          "10-INDUSIND",         "Private Sector Insurers", "Others",             "GI Company"),
    "nic":              ("NIC",               "11-NIC",              "Public Sector Insurers",  "Others",             "GI Company"),
    "national":         ("NIC",               "11-NIC",              "Public Sector Insurers",  "Others",             "GI Company"),
    "unitedindia":      ("UNITEDINDIA",       "12-UNITEDINDIA",      "Public Sector Insurers",  "Others",             "GI Company"),
    "united india":     ("UNITEDINDIA",       "12-UNITEDINDIA",      "Public Sector Insurers",  "Others",             "GI Company"),
    "care":             ("CARE_HEALTH",       "13-CARE_HEALTH",      "SAHI",                    "Others",             "Others"),
    "carehealth":       ("CARE_HEALTH",       "13-CARE_HEALTH",      "SAHI",                    "Others",             "Others"),
    "chola":            ("CHOLA_MS",          "14-CHOLA_MS",         "Private Sector Insurers", "Others",             "GI Company"),
    "cholams":          ("CHOLA_MS",          "14-CHOLA_MS",         "Private Sector Insurers", "Others",             "GI Company"),
    "nivabupa":         ("NIVABUPA",          "15-NIVABUPA",         "SAHI",                    "Others",             "Others"),
    "niva bupa":        ("NIVABUPA",          "15-NIVABUPA",         "SAHI",                    "Others",             "Others"),
    "iffco":            ("IFFCOTokio",        "16-IFFCOTokio",       "Private Sector Insurers", "Others",             "GI Company"),
    "iffcotokio":       ("IFFCOTokio",        "16-IFFCOTokio",       "Private Sector Insurers", "Others",             "GI Company"),
    "aditya":           ("ADITYA_BIRLA",      "17-ADITYA_BIRLA",     "SAHI",                    "Others",             "Others"),
    "adityabirla":      ("ADITYA_BIRLA",      "17-ADITYA_BIRLA",     "SAHI",                    "Others",             "Others"),
    "universal":        ("UNIVERSAL_SOMPO",   "18-UNIVERSAL_SOMPO",  "Private Sector Insurers", "Others",             "GI Company"),
    "royal":            ("ROYAL_SUNDARAM",    "19-ROYAL_SUNDARAM",   "Private Sector Insurers", "Others",             "GI Company"),
    "royalsundaram":    ("ROYAL_SUNDARAM",    "19-ROYAL_SUNDARAM",   "Private Sector Insurers", "Others",             "GI Company"),
    "magma":            ("MAGMA_HDI",         "20-MAGMA_HDI",        "Private Sector Insurers", "Others",             "GI Company"),
    "liberty":          ("LIBERTY",           "21-LIBERTY",          "Private Sector Insurers", "Others",             "GI Company"),
    "manipal":          ("MANIPAL_CIGNA",     "22-MANIPAL_CIGNA",    "SAHI",                    "Others",             "Others"),
    "manipalcigna":     ("MANIPAL_CIGNA",     "22-MANIPAL_CIGNA",    "SAHI",                    "Others",             "Others"),
    "kotak":            ("KOTAK",             "23-KOTAK",            "Private Sector Insurers", "Others",             "GI Company"),
    "zuno":             ("ZUNO",              "24-ZUNO",             "Private Sector Insurers", "Others",             "GI Company"),
    "raheja":           ("RAHEJA_QBE",        "25-RAHEJA_QBE",       "Private Sector Insurers", "Others",             "GI Company"),
    "aic":              ("AICOF",             "26-AICOF",            "Specialized Insurers",    "Others",             "Others"),
    "aicof":            ("AICOF",             "26-AICOF",            "Specialized Insurers",    "Others",             "Others"),
    "kshema":           ("KSHEMA",            "27-KSHEMA",           "Private Sector Insurers", "Others",             "GI Company"),
    "shriram":          ("SHRIRAM",           "28-SHRIRAM",          "Private Sector Insurers", "Others",             "GI Company"),
    "acko":             ("ACKO",              "29-ACKO",             "Private Sector Insurers", "Others",             "GI Company"),
    "ecgc":             ("ECGC",              "30-ECGC",             "Specialized Insurers",    "Others",             "Others"),
    "future":           ("FUTURE_GENERALI",   "31-FUTURE_GENERALI",  "Private Sector Insurers", "Others",             "GI Company"),
    "futuregenerali":   ("FUTURE_GENERALI",   "31-FUTURE_GENERALI",  "Private Sector Insurers", "Others",             "GI Company"),
    "reliance":         ("RELIANCE",          "32-RELIANCE",         "Private Sector Insurers", "Others",             "GI Company"),
    "galaxy":           ("GALAXY_HEALTH",     "32-GALAXY_HEALTH",    "SAHI",                    "Others",             "Others"),
    "galaxyhealth":     ("GALAXY_HEALTH",     "32-GALAXY_HEALTH",    "SAHI",                    "Others",             "Others"),
    "galaxy health":    ("GALAXY_HEALTH",     "32-GALAXY_HEALTH",    "SAHI",                    "Others",             "Others"),
    "navi":             ("NAVI",              "31-NAVI",             "Private Sector Insurers", "Others",             "GI Company"),
    "narayana":         ("NARAYANA HEALTH",   "33-NARAYANA HEALTH",  "SAHI",                    "Others",             "Others"),
    "narayanahealth":   ("NARAYANA HEALTH",   "33-NARAYANA HEALTH",  "SAHI",                    "Others",             "Others"),
    "narayana health":  ("NARAYANA HEALTH",   "33-NARAYANA HEALTH",  "SAHI",                    "Others",             "Others"),
}

PDF_TEXT_KEYWORDS = {
    "bajaj allianz":              "bajaj",
    "bajaj":                      "bajaj",
    "bgil":                       "bgil",
    "icici lombard":              "icici",
    "tata aig":                   "tata",
    "hdfc ergo":                  "hdfc",
    "go digit":                   "digit",
    "godigit":                    "digit",
    "sbi general":                "sbi",
    "star health":                "star",
    "future generali":            "future",
    "generali":                   "generali",
    "new india":                  "newindia",
    "oriental":                   "oriental",
    "indusind":                   "indusind",
    "national insurance":         "nic",
    "united india":               "unitedindia",
    "care health":                "care",
    "cholamandalam":              "chola",
    "chola ms":                   "chola",
    "niva bupa":                  "nivabupa",
    "iffco tokio":                "iffco",
    "aditya birla":               "aditya",
    "universal sompo":            "universal",
    "royal sundaram":             "royal",
    "magma hdi":                  "magma",
    "liberty":                    "liberty",
    "manipal cigna":              "manipal",
    "kotak":                      "kotak",
    "zuno":                       "zuno",
    "raheja qbe":                 "raheja",
    "kshema":                     "kshema",
    "shriram":                    "shriram",
    "acko":                       "acko",
    "ecgc":                       "ecgc",
    "reliance":                   "reliance",
    "galaxy health":              "galaxy",
    "galaxyhealth":               "galaxy",
    "agricultural insurance company": "aicof",
    "aicof":                      "aicof",
    "navi":                       "navi",
    "narayana health":            "narayana",
    "narayanahealth":             "narayana",
}

_COMPANY_KEY_ALIASES = {
    "new india":     "newindia",
    "united india":  "unitedindia",
    "niva bupa":     "nivabupa",
    "iffco tokio":   "iffco",
    "star health":   "star",
    "tata aig":      "tata",
    "hdfc ergo":     "hdfc",
    "go digit":      "digit",
    "raheja qbe":    "raheja",
    "royal sundaram":"royal",
    "care health":   "care",
    "chola ms":      "chola",
    "manipal cigna": "manipal",
    "sbi general":   "sbi",
    "galaxy health": "galaxy",
    "narayana health":"narayana",
}


def _canonical_company_key(key):
    if not key:
        return None
    k = str(key).strip().lower()
    if not k:
        return None
    k = _COMPANY_KEY_ALIASES.get(k, k)
    return k


def detect_company_from_filename(filename):
    name_clean = re.sub(r"[^a-z0-9 ]", " ", str(filename).lower())
    flat = re.sub(r"[^a-z0-9]", "", name_clean)
    for key in sorted(COMPANY_MAP.keys(), key=len, reverse=True):
        clean_key = re.sub(r"[^a-z0-9]", "", key)
        if clean_key in flat:
            return _canonical_company_key(key)
    return None


def detect_company_from_pdf_text(pdf_bytes):
    try:
        with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
            text_blob = " ".join(
                (page.extract_text() or "").lower() for page in pdf.pages[:3]
            )
    except Exception:
        return None
    for kw in sorted(PDF_TEXT_KEYWORDS.keys(), key=len, reverse=True):
        if kw in text_blob:
            return _canonical_company_key(PDF_TEXT_KEYWORDS[kw])
    return None


def detect_company_from_path_text(path_text):
    if not path_text:
        return None
    txt = re.sub(r"[^a-z0-9 ]", " ", str(path_text).lower())
    flat = re.sub(r"[^a-z0-9]", "", txt)
    for key in sorted(COMPANY_MAP.keys(), key=len, reverse=True):
        ck = re.sub(r"[^a-z0-9]", "", key)
        if ck in flat:
            return _canonical_company_key(key)
    return None


def detect_company(filename, pdf_bytes, file_path=""):
    return (
        detect_company_from_filename(filename)
        or detect_company_from_path_text(file_path)
        or detect_company_from_pdf_text(pdf_bytes)
    )


def get_company_meta(key):
    ck = _canonical_company_key(key)
    return COMPANY_MAP.get(ck, ("", "", "Private Sector Insurers", "Others", "GI Company"))


# ── schema constants ──────────────────────────────────────────────────────────
META_HEADERS = [
    "Company_Name", "Company", "NL", "Quarter", "Quarter_info",
    "Year", "Year_Info", "Sector", "Industry Competitors", "GI Company",
]

# NL-18 Column layout (1-based Excel column numbers):
#  Cols 1-10  = META  (A–J)
#  Col  11  K = Reserve for Unearned Premium Reserve or Unexpired Risk
#  Col  12  L = Reserve for Premium Deficiency
#  Col  13  M = Provision For Taxation (less Advance tax paid and TDS)
#  Col  14  N = Provision For Employee Benefits  [TOTAL of sub-items]
#  Col  15  O = Others                           [TOTAL – pool sum – COMPUTED]
#  Col  16  P = TOTAL                            [COMPUTED = K+L+M+N+O]

COL_DEFS = [
    # (col_number, python_key, section_label, row1_header, row2_sub_header)
    (11, "reserve_unearned_premium",      "PROVISIONS", "Reserve for Unearned Premium Reserve or Unexpired Risk",                       None),
    (12, "reserve_premium_deficiency",    "PROVISIONS", "Reserve for Premium Deficiency",                                               None),
    (13, "provision_taxation",            "PROVISIONS", "Provision For Taxation (less Advance tax paid and Taxes deducted at source)",   None),
    (14, "provision_employee_benefits",   "PROVISIONS", "Provision For Employee Benefits",                                              "TOTAL"),
    (15, "others_total",                  "PROVISIONS", "Others",                                                                       "TOTAL"),
    (16, "grand_total",                   "GRAND TOTAL","TOTAL",                                                                        None),
]

COLUMN_BY_KEY = {key: col for col, key, _, _, _ in COL_DEFS}
INDEX_BY_KEY  = {key: idx for idx, (_, key, _, _, _) in enumerate(COL_DEFS)}
NUM_DATA_COLS = len(COL_DEFS)

# Keys that sum into grand_total (col P):
GRAND_TOTAL_KEYS = [
    "reserve_unearned_premium",
    "reserve_premium_deficiency",
    "provision_taxation",
    "provision_employee_benefits",
    "others_total",
]

# Keys that are computed (not directly extracted); shown with highlight in Excel
_COMPUTED_KEYS = {
    "others_total",   # O = pool sum of all Others sub-items
    "grand_total",    # P = K+L+M+N+O
}

_NON_DATA_LABELS = {
    "particulars", "particular", "provisions", "schedule", "nl18", "nl-18",
    "form nl-18", "form nl18",
}

# ── Global Others force-routing (NL-18 specific) ──────────────────────────────
# Labels that are ALWAYS routed to the Others pool regardless of position,
# unless a company-specific rule overrides them first.
NL18_FORCE_OTHERS_TITLES = {
    # Generic unmatched provision sub-items
    "other provisions",
    "other liabilities",
    "miscellaneous provisions",
    "provision for doubtful debts",
    "provision for bad debts",
    "provision for bad and doubtful debts",
    "provision for doubtful recoveries",
    "provision for contingencies",
    "provision for diminution in value",
    "provision for impairment",
    "interest accrued on investments",
    "interest accrued but not due",
    "accrued expenses",
    "provision for audit fees",
    "provision for legal expenses",
    "provision for litigation",
    "general provisions",
    "provision for unexpired risks",          # alternate phrasing (usually col K, but may appear as sub)
    "provision for investments",
    "standard asset provision",
    "provision for standard assets",
    "provision for substandard assets",
    "provision for loss assets",
    "provision for npa",
    "provision for non performing assets",
    "provision for stressed assets",
    "provision for restructured assets",
    "provision for re-insurance",
    "excess provision",
    "provision written back",
    "provision for motor pool",
    "premium deficiency",                      # short alias caught only if not matched as col L
    "provision for gratuity",                  # sub-item of employee benefits → if appears standalone
    "provision for leave encashment",
    "provision for performance bonus",
    "provision for compensated absences",
    "other employee benefit provisions",
    "staff benefit provisions",
    "welfare fund",
    "provision for wealth tax",
    "provision for fringe benefit tax",
    "service tax provisions",
    "provision for penalties",
    "provision for interest on it",
    "provision for interest on income tax",
    "dividend payable",                        # Generic; AICOF override handled separately
    "interim dividend",
    "unclaimed dividend",
    "provision for csr",                        # generic CSR (not the specific unspent CSR col P)
}

# Company-specific extra Others labels are defined below (after _label_set is available).

# ── Label-matching helpers (NL-18 specific) ───────────────────────────────────
# Ordered priority: first match wins.

def _match_reserve_unearned_premium(ln):
    """Column K – Reserve for Unearned Premium / Unexpired Risk."""
    return bool(
        re.search(r"unearned premium", ln)
        or re.search(r"unexpired risk", ln)
        or re.search(r"reserve for unexpired", ln)
        or re.search(r"unearned premium reserve", ln)
        or (re.search(r"reserve", ln) and re.search(r"premium", ln) and "deficiency" not in ln)
    )


def _match_reserve_premium_deficiency(ln):
    """Column L – Reserve for Premium Deficiency."""
    return bool(
        re.search(r"premium deficiency", ln)
        or re.search(r"deficiency reserve", ln)
        or re.search(r"reserve for deficiency", ln)
        or re.search(r"provision for premium deficiency", ln)
        or (re.search(r"deficiency", ln) and re.search(r"reserve", ln))
    )


def _match_provision_taxation(ln):
    """Column M – Provision For Taxation."""
    return bool(
        re.search(r"provision for taxation", ln)
        or re.search(r"provision for tax\b", ln)
        or re.search(r"taxation provision", ln)
        or re.search(r"provision for income tax", ln)
        or re.search(r"taxes deducted at source", ln)
        or re.search(r"\btds\b", ln)
        or (re.search(r"provision", ln) and re.search(r"\btax\b", ln) and "deferred" not in ln)
    )


def _match_provision_employee_benefits(ln):
    """Column N – Provision For Employee Benefits (TOTAL label or sub-item total)."""
    return bool(
        re.search(r"provision for employee benefit", ln)
        or re.search(r"employee benefit", ln)
        or re.search(r"staff benefit", ln)
        or re.search(r"leave encash", ln)
        or re.search(r"gratuity", ln)
        or re.search(r"compensated absences", ln)
        or re.search(r"employee benefit provision", ln)
    )


def _is_emp_benefits_heading(ln):
    """
    Return True if the label is the PARENT heading for the Employee Benefits section
    (not a sub-item).  Used to avoid double-counting when both the heading row
    (which shows the aggregate total) and the individual sub-items are present.
    """
    return bool(
        re.fullmatch(r"provision for employee benefits?", ln)
        or re.fullmatch(r"provision for employee benefit", ln)
        or re.fullmatch(r"employee benefits?", ln)
        or re.fullmatch(r"staff benefits?", ln)
        or re.fullmatch(r"employee benefit provisions?", ln)
        or re.fullmatch(r"provision for staff benefits?", ln)
        or re.search(r"employee benefits?\s*total", ln)
        or re.search(r"employee benefits?\s*\(.*\)", ln)
        or re.search(r"staff benefits?\s*\(.*\)", ln)
        or (re.search(r"employee benefits?", ln) and re.search(r"provision", ln)
            and len(ln) <= 50)
    )


def _match_unspent_csr(ln):
    """Unspent CSR Expenses label match."""
    return bool(
        re.search(r"unspent csr", ln)
        or re.search(r"csr expense", ln)
        or re.search(r"corporate social responsibility", ln)
        or re.search(r"unspent corporate social", ln)
        or re.search(r"unspent amount.*corporate social responsibility", ln)
        or re.search(r"unspent amount.*csr activities", ln)
        or re.search(r"csr.*ongoing project", ln)
        or re.search(r"unspent.*ongoing project", ln)
        or (re.search(r"\bcsr\b", ln) and re.search(r"ongoing", ln))
        or re.search(r"unspent amount.*csr", ln)
        or re.search(r"csr.*unspent", ln)
    )


def _match_deferred_tax(ln):
    """Deferred Tax label match."""
    return bool(
        re.search(r"deferred tax", ln)
        or re.search(r"deferred taxation", ln)
        or re.search(r"deffered tax", ln)
        or re.search(r"deferred tax liability", ln)
        or re.search(r"deferred tax asset", ln)
    )


def _match_proposed_dividends(ln):
    """Proposed Dividends label match."""
    return bool(
        re.search(r"proposed dividend", ln)
        or re.search(r"proposed dividends", ln)
        or re.search(r"dividend proposed", ln)
        or re.search(r"for proposed dividend", ln)
        or re.search(r"provision for dividend", ln)
        or re.search(r"dividend.*proposed", ln)
        or re.search(r"final dividend", ln)
        or re.search(r"interim dividend", ln)
    )


def _match_others_total(ln):
    return bool(
        re.fullmatch(r"others", ln)
        or re.fullmatch(r"others total", ln)
        or re.search(r"\bothers\b", ln) and re.search(r"\btotal\b", ln)
    )


def _match_grand_total(ln):
    """Column P – Grand Total."""
    return bool(
        re.fullmatch(r"grand total", ln)
        or re.search(r"\btotal\s*\(\s*a\s*\+\s*b\s*\)", ln)
        or re.search(r"\btotal of provisions\b", ln)
        or re.search(r"\btotal provisions\b", ln)
    )


def _count_core_metric_label_hits(ln):
    """
    Count how many NL-18 core metric labels are present in a single label cell.

    pdfplumber can occasionally collapse many PDF rows into one table row, e.g.
    ``Reserve for Unexpired Risk Reserve for Premium Deficiency ... For Employee Benefits Others``.
    Such rows are structurally unreliable because the numeric cells no longer line up
    with the label being mapped. When multiple metric labels are detected, the table
    row is skipped and the text-line parser is allowed to extract each row separately.
    """
    ln = _normalise(ln)
    if not ln:
        return 0
    checks = [
        _match_reserve_unearned_premium(ln),
        _match_reserve_premium_deficiency(ln),
        _match_provision_taxation(ln),
        _match_provision_employee_benefits(ln) or "employees retirement benefits" in ln,
        _match_others_total(ln) or re.search(r"\bothers?\b", ln) is not None,
    ]
    return sum(1 for ok in checks if ok)




# ── number & string utilities ─────────────────────────────────────────────────
def clean_number(val):
    """Convert any cell value to float. Returns None if not numeric."""
    if val is None:
        return None
    if isinstance(val, (int, float)):
        return float(val)
    s = str(val).strip().replace("\u2013", "-").replace("\u2014", "-")
    if not s:
        return None
    if s.upper() in ("N/A", "NA", "NIL", "NULL", "N.A."):
        return None
    # Remove currency symbols, commas, spaces
    s = re.sub(r"[₹$£€,\s]", "", s)
    # Remove trailing % if present
    s = s.rstrip("%")
    # Parentheses → negative
    neg = False
    if s.startswith("(") and s.endswith(")"):
        s = s[1:-1]
        neg = True
    if s.startswith("-"):
        neg = True
        s = s[1:]
    s = s.lstrip("+")
    # Remove stray leading/trailing junk around numeric core.
    s = re.sub(r"^[^\d.\-]+", "", s)
    s = re.sub(r"[^\d.\-]+$", "", s)
    try:
        result = float(s)
        return -result if neg else result
    except ValueError:
        s2 = re.sub(r"[^\d.\-]", "", s)
        if s2 in ("", "-", ".", "-."):
            return None
        try:
            result = float(s2)
            return -result if neg else result
        except Exception:
            return None


_to_calc_number = clean_number


def _normalise(text):
    """Lowercase, strip, collapse whitespace, remove non-printable characters."""
    if text is None:
        return ""
    t = str(text)
    t = re.sub(r"[^\x20-\x7E\n]", " ", t)   # remove non-printable
    t = t.lower().strip()
    t = re.sub(r"\s+", " ", t)
    return t


def _is_blank_cell(cell):
    if cell is None:
        return True
    return str(cell).strip() == ""


def _sum_non_none(values):
    non_none = [v for v in values if _to_calc_number(v) is not None]
    if not non_none:
        return None
    return sum(_to_calc_number(v) for v in non_none)


def _is_single_digit_token(cell):
    if cell is None:
        return False
    raw = str(cell).strip()
    return bool(re.fullmatch(r"\(?[0-9]\)?", raw))


def _clean_period_cell(cell):
    num = clean_number(cell)
    if num is None:
        return None
    if _is_single_digit_token(cell):
        return None
    return num


def _set_if_none(row, key, value):
    """Set row[idx] only if currently None."""
    idx = INDEX_BY_KEY.get(key)
    if idx is None:
        return
    if _to_calc_number(row[idx]) is None:
        row[idx] = value


def _set_prefer_non_none(row, key, value):
    """Set row[idx]; prefer non-zero/non-blank values over existing placeholders."""
    idx = INDEX_BY_KEY.get(key)
    if idx is None:
        return
    old = _to_calc_number(row[idx])
    new = _to_calc_number(value)
    if new is None:
        return
    if old is None:
        row[idx] = new
        return
    if abs(old) < 1e-9 and abs(new) > 1e-9:
        row[idx] = new
        return
    if abs(new) > abs(old) * 1.25:
        row[idx] = new


def _extract_tail_numbers(items, count):
    """
    Extract the last N numeric tokens from a row-like sequence.

    Important: do NOT convert spaces between numbers into decimal points.
    Some PDFs contain values like ``100,159 90,858``; an earlier normalisation
    converted the middle ``159 90`` into ``159.90`` and corrupted ACKO values.
    The regex below treats each comma-formatted amount as a separate token.
    """
    text = " ".join(str(x or "") for x in items)
    toks = re.findall(r"\(\s*[\d,]+(?:\.\d+)?\s*\)|-?[\d,]+(?:\.\d+)?", text)
    vals = []
    for t in toks:
        if _is_single_digit_token(t):
            continue
        v = clean_number(t)
        if v is not None:
            vals.append(v)
    if len(vals) < count:
        return []
    return vals[-count:]


def _extract_period_values_from_row(row, period_map, label_col, num_periods):
    """Get period numbers using mapped period columns, with robust tail fallback."""
    out = {i: None for i in range(num_periods)}
    for col_idx, fr in period_map.items():
        if col_idx < len(row) and fr < num_periods:
            out[fr] = _clean_period_cell(row[col_idx])

    if num_periods == 2:
        missing = [fr for fr in (0, 1) if out[fr] is None]
        if missing:
            tail_items = [c for i, c in enumerate(row) if i != label_col]
            tvals = _extract_tail_numbers(tail_items, 2)
            if len(tvals) == 2:
                if tvals[0] is not None and out[0] is None:
                    out[0] = tvals[0]
                if tvals[1] is not None and out[1] is None:
                    out[1] = tvals[1]
    elif not period_map:
        return out

    return out


def _match_any(t, phrases):
    return any(p in t for p in phrases)

def _label_set(*labels):
    return {_normalise(lbl) for lbl in labels if _normalise(lbl)}

def _label_matches_any(ln, phrases):
    if not phrases:
        return False
    return ln in phrases or _match_any(ln, phrases) or any(ln in phrase for phrase in phrases)
# Company-specific extra labels (beyond the global set)
COMPANY_NL18_OTHERS_EXTRA = {
    "nic": _label_set(
        "For doubtful debts (other than those shown under Schedule 12)",
        "For Non-performing Investments",
        "For Non-performing Loans",
        "For Standard Assets - Investments",
        "For Standard Assets - Loans",
    ),
    "sbi": _label_set(
        "Provision of Expenses",
    ),
    "icici": _label_set(
        "For future recoverable under reinsurance contracts",
    ),
    "icicilombard": _label_set(
        "For future recoverable under reinsurance contracts",
    ),
    "narayana": _label_set(
        "Provision for Gratuity",
        "Provision for Leave encashment",
    ),
    "narayanahealth": _label_set(
        "Provision for Gratuity",
        "Provision for Leave encashment",
    ),
    "indusind": _label_set(
        "For Risk Reserves",
        "For Dividend distribution tax",
        "For Final Dividend",
    ),
    "navi": _label_set(
        "For doubtful receivables",
    ),
    "newindia": _label_set(
        "Reserve for bad and doubtful debts.",
        "Provision for diminution in value of thinly traded/unlisted shares",
    ),
    "shriram": _label_set(
        "Others (to be specified)",
        "Unspent CSR Expenses related to ongoing project",
    ),
    "carehealth": _label_set(
        "(a ) Lease equalisation reserve",
    ),
    "care": _label_set(
        "(a ) Lease equalisation reserve",
    ),
    "manipal": _label_set(
        "Freelook Reserve",
        "Reserve for Premium Deficiency",
    ),
    "manipalcigna": _label_set(
        "Freelook Reserve",
        "Reserve for Premium Deficiency",
    ),
    "magma": _label_set(
        "(i) Provision for Doubtful Debts",
    ),
    "generali": _label_set(
        "a. Provision - Bonus & Employees benefits",
        "b. Employee Stock Ownership Plan",
        "Deferred Tax",
        "For Proposed Dividends",
    ),
    "ecgc": _label_set(
        "For Thinly Traded Shares",
        "For Doubtful Assets - Investment",
    ),
    "aic": _label_set(
        "Dividend Payable (Net of TDS)",
    ),
    "aicof": _label_set(
        "Dividend Payable (Net of TDS)",
    ),
    "aditya": _label_set(
        "(a) Free look Reserve",
    ),
    "adityabirla": _label_set(
        "(a) Free look Reserve",
    ),
    "digit": _label_set(
        "(a) Gratuity",
        "(b) Leave encashment",
        "(c) Rent equalisation reserve",
    ),
    "godigit": _label_set(
        "(a) Gratuity",
        "(b) Leave encashment",
        "(c) Rent equalisation reserve",
    ),
    "raheja": _label_set(
        "(a) For Proposed Dividend",
        "(b) For Dividend distributions tax",
    ),
    "royal": _label_set(
        "(i) Employee benefits - Gratuity",
        "(ii) Leave compensated absence",
    ),
    "royalsundaram": _label_set(
        "(i) Employee benefits - Gratuity",
        "(ii) Leave compensated absence",
    ),
    "oriental": _label_set(
        "(a) Provision for Wage revision",
        "(b) Provision for Bad & Doubtful Debts",
        "(c) Provision for Standard Assets",
        "(d) Provision for Diminution in Value of Shares",
        "(e) Interest Suspense",
    ),
    "unitedindia": _label_set(
        "Provision for diminution in value of other than actively traded Equities",
        "Provision for Group Mediclaim Policy",
        "For Leave Encashment",
        "Provision for Sick Leave",
        "For Loans, Investments and Other Assets",
        "For Wage Arrears",
    ),
    "universal": _label_set(
        "Leave Encashment",
        "Gratuity",
        "Cash Linked Stock Appreciation Rights Liability (CSAR)",
    ),
    "zuno": _label_set(
        "Provision for diminution in Investments",
    ),
    "kshema": _label_set(
        "CSR Provision",
    ),
    # NOTE: LIBERTY items ("For Gratuity", "Leaves Accrual", "Bonus and Long term Performance Pay")
    # are Employee Benefits ONLY — they must NOT appear here.
}

COMPANY_NL18_EMP_BENEFITS_EXTRA = {
    "sbi": _label_set(
        "i) For Gratuity",
        "ii) For Leave Entitlement",
        "iii) For Long Term Performance pay",
    ),
    "icici": _label_set(
        "Gratuity",
        "Long term performance pay",
        "Employee rewards",
        "Accrued leave",
    ),
    "icicilombard": _label_set(
        "Gratuity",
        "Long term performance pay",
        "Employee rewards",
        "Accrued leave",
    ),
    "indusind": _label_set(
        "For Gratuity",
        "For Leave Encashment",
        "For Phantom Share Liability",
    ),
    "navi": _label_set(
        "Gratuity",
        "Compensated Absences",
        "Claim equalisation Reserve",
        "ESOP Funding",
    ),
    "newindia": _label_set(
        "(a) Provision for Wage Arrears",
        "(b) Provision for Leave Encashment",
    ),
    "manipal": _label_set(
        "Provision for Gratuity (Net of Contribution towards Employee Gratuity Fund Trust)",
        "Provision for Leave Encashment",
    ),
    "manipalcigna": _label_set(
        "Provision for Gratuity (Net of Contribution towards Employee Gratuity Fund Trust)",
        "Provision for Leave Encashment",
    ),
    "ecgc": _label_set(
        "Leave Encashment & Long Service",
        "Gratuity",
        "Pension",
    ),
    "aic": _label_set(
        "(a) Provision for Doubtful Debts",
        "(b) Provision for Loyalty Discount",
        "(c) Provision for Outstanding Expenses",
        "(d) Provision for Non-Performing Investments",
        "(e) Provision for Corporate Social Responsibility",
        "(f) Provision on Standard Assets",
    ),
    "aicof": _label_set(
        "(a) Provision for Doubtful Debts",
        "(b) Provision for Loyalty Discount",
        "(c) Provision for Outstanding Expenses",
        "(d) Provision for Non-Performing Investments",
        "(e) Provision for Corporate Social Responsibility",
        "(f) Provision on Standard Assets",
    ),
    "aditya": _label_set(
        "(a) For Gratuity",
        "(b) For Compensated absence",
        "(c) For Long Term Incentive Plan",
    ),
    "adityabirla": _label_set(
        "(a) For Gratuity",
        "(b) For Compensated absence",
        "(c) For Long Term Incentive Plan",
    ),
    "bajaj": _label_set(
        "(i) Gratuity",
        "(ii) Compensated absences",
        "(iii) Long term incentive plan",
    ),
    # "bgil" is the alternate company_key for BGIL files; keep in sync with "bajaj"
    "bgil": _label_set(
        "(i) Gratuity",
        "(ii) Compensated absences",
        "(iii) Long term incentive plan",
    ),
    "liberty": _label_set(
        "For Gratuity",
        "Leaves Accrual",
        "Bonus and Long term Performance Pay",
    ),
    "oriental": _label_set(
        "Provision for Leave Encashment/ LTS/Sick Leave",
    ),
    "zuno": _label_set(
        "Gratuity",
        "Accrued Leave",
        "Long Term Incentive Plan",
        "CTC Reimbursement",
    ),
    "kshema": _label_set(
        "(i) Gratuity",
        "(ii) Accrued leaves",
    ),
}


# ── date helpers ──────────────────────────────────────────────────────────────
_MONTH_MAP = {
    "jan": 1, "feb": 2, "mar": 3, "apr": 4, "may": 5, "jun": 6,
    "jul": 7, "aug": 8, "sep": 9, "oct": 10, "nov": 11, "dec": 12,
}

_QUARTER_END_META = {
    "Q1": ("June",     30),
    "Q2": ("September",30),
    "Q3": ("December", 31),
    "Q4": ("March",    31),
}


def _parse_date_tokens(text):
    if not text:
        return None, None, None
    t = str(text).lower()
    year_m = re.search(r"\b(20\d{2})\b", t)
    year = int(year_m.group(1)) if year_m else None
    month = None
    for abbr, num in _MONTH_MAP.items():
        if abbr in t:
            month = num
            break
    if month is None:
        m2 = re.search(r"\b(0?[1-9]|1[0-2])\b", t)
        if m2:
            month = int(m2.group(1))
    return year, month, None


def infer_period_from_input_folder(folder_path):
    txt = (folder_path or "").replace("\\", "/")
    m = re.search(r"(20\d{2})\s*[-_]\s*(20\d{2}).*?(Q[1-4])", txt, flags=re.IGNORECASE)
    if not m:
        m = re.search(r"(Q[1-4]).*?(20\d{2})\s*[-_]\s*(20\d{2})", txt, flags=re.IGNORECASE)
        if not m:
            return None
        q  = m.group(1).upper()
        y0 = int(m.group(2))
    else:
        y0 = int(m.group(1))
        q  = m.group(3).upper()
    year_info = "Previous Year" if q == "Q4" else "Current Year"
    return q, y0, year_info


def _normalise_quarter(value):
    q = str(value or "").strip().upper()
    return q if q in {"Q1", "Q2", "Q3", "Q4"} else None


def _safe_int_year(value):
    try:
        y = int(value)
        return y if y > 0 else None
    except Exception:
        return None


def _resolve_period_values(quarter, year, year_info, input_folder, meta=None):
    inferred = infer_period_from_input_folder(input_folder) or (None, None, None)
    inf_q, inf_y, inf_yi = inferred
    meta = meta or {}

    q  = (_normalise_quarter(quarter)
          or _normalise_quarter(inf_q)
          or _normalise_quarter(meta.get("quarter"))
          or "Q3")
    y  = _safe_int_year(year)
    if y is None: y = _safe_int_year(inf_y)
    if y is None: y = _safe_int_year(meta.get("year"))
    if y is None: y = datetime.now().year

    yi = (year_info or "").strip() or (inf_yi or "").strip() or (meta.get("year_info") or "").strip()
    if not yi:
        yi = "Previous Year" if q == "Q4" else "Current Year"

    return q, y, yi


def _build_current_prev_dates(quarter, year_base):
    q = _normalise_quarter(quarter) or "Q3"
    y = _safe_int_year(year_base) or datetime.now().year
    month_name, day = _QUARTER_END_META.get(q, ("December", 31))
    current_year = y + 1 if q == "Q4" else y
    prev_year    = y     if q == "Q4" else y - 1
    current_date = f"{day} {month_name} {current_year}"
    prev_date    = f"{day} {month_name} {prev_year}"
    return current_date, prev_date


_EXTRA_MARCH_ROW_COMPANIES = {"icici", "icicilombard", "zuno"}


def _needs_extra_march_row(company_key, quarter):
    ck = (company_key or "").lower()
    q = _normalise_quarter(quarter)
    return ck in _EXTRA_MARCH_ROW_COMPANIES and q != "Q4"


def _build_periods_for_company(quarter, year_base, company_key, current_date, prev_date):
    periods = [{"label": "Current Year", "date": current_date}]
    if _needs_extra_march_row(company_key, quarter):
        extra_date = f"31 March {year_base}"
        periods.append({"label": "As at March 31", "date": extra_date})
    periods.append({"label": "Previous Year", "date": prev_date})
    return periods


def _resolve_periods_for_result(result):
    periods = result.get("periods") or []
    if periods:
        return periods
    return _build_periods_for_company(
        result.get("quarter"),
        result.get("year"),
        result.get("company_key"),
        result.get("current_date"),
        result.get("prev_date"),
    )


# ── data container ────────────────────────────────────────────────────────────
def _empty_nl18_data(num_periods=2):
    return {
        "meta": {},
        "rows": [[None] * NUM_DATA_COLS for _ in range(num_periods)],
        "raw_rows": None,
        "extras": {
            "unmatched_lines":    [],
            "others_pool":        [0.0] * num_periods,   # accumulates → others_total (O)
            "emp_benefits_pool":  [0.0] * num_periods,   # accumulates sub-items of employee benefits (N)
            "verification_lines": [],
        },
    }


def _merge_data(base, new):
    """
    Merge two nl18 data containers; prefer non-None values from base.

    IMPORTANT – pool merging rule
    ─────────────────────────────
    Both the table parser and the text-line fallback parser read the SAME PDF
    content.  When the table parser already collected sub-items into a pool,
    the text-line parser will collect the IDENTICAL sub-items again.  Adding the
    two pools together (+=) therefore produces a 2× result.

    Fix: a pool from `new` is only merged into `base` when `base`'s own pool is
    still zero — meaning the table parser found nothing and the text fallback is
    genuinely supplying the values for the first time.  When the table parser
    already populated the pool, the text-fallback duplicate is discarded.
    """
    num_periods = min(len(base.get("rows", [])), len(new.get("rows", [])))
    for fr in range(num_periods):
        for i in range(NUM_DATA_COLS):
            if (_to_calc_number(base["rows"][fr][i]) is None
                    and _to_calc_number(new["rows"][fr][i]) is not None):
                base["rows"][fr][i] = new["rows"][fr][i]
            base_raw = (base.get("raw_rows") or [None] * num_periods)[fr]
            new_raw  = (new.get("raw_rows")  or [None] * num_periods)[fr]
            if base_raw is not None and new_raw is not None:
                if (_to_calc_number(base_raw[i]) is None
                        and _to_calc_number(new_raw[i]) is not None):
                    base_raw[i] = new_raw[i]

        # ── Others pool: only adopt text-fallback values when table found nothing ──
        if fr < len(base["extras"]["others_pool"]) and fr < len(new["extras"]["others_pool"]):
            if abs(base["extras"]["others_pool"][fr]) < 1e-9:
                base["extras"]["others_pool"][fr] = new["extras"]["others_pool"][fr]
        # ── Emp-benefits pool: same rule ──────────────────────────────────────────
        if fr < len(base["extras"]["emp_benefits_pool"]) and fr < len(new["extras"]["emp_benefits_pool"]):
            if abs(base["extras"]["emp_benefits_pool"][fr]) < 1e-9:
                base["extras"]["emp_benefits_pool"][fr] = new["extras"]["emp_benefits_pool"][fr]

    base["extras"]["unmatched_lines"].extend(new["extras"]["unmatched_lines"])
    base["extras"]["verification_lines"].extend(new["extras"].get("verification_lines", []))
    return base


# ── PDF extraction ────────────────────────────────────────────────────────────
def _collect_tables(pdf_bytes):
    """Extract tables from PDF using multiple strategies; filter to NL-18-relevant tables."""
    settings_list = [
        {"vertical_strategy": "lines",  "horizontal_strategy": "lines",
         "snap_tolerance": 4, "join_tolerance": 4, "min_words_vertical": 1},
        {"vertical_strategy": "lines",  "horizontal_strategy": "text",
         "snap_tolerance": 3, "join_tolerance": 3, "min_words_vertical": 1,
         "min_words_horizontal": 1},
        None,   # pdfplumber default
    ]
    # NL-18 anchor keywords
    NL18_KEYWORDS = (
        "unearned premium", "unexpired risk", "premium deficiency",
        "provision for taxation", "provision for tax", "employee benefit",
        "deferred tax", "proposed dividend", "provisions",
        "unspent csr", "corporate social responsibility",
    )
    all_tables = []
    try:
        with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
            for page_num, page in enumerate(pdf.pages, start=1):
                best = []
                for settings in settings_list:
                    try:
                        tbls = (page.extract_tables(table_settings=settings)
                                if settings else page.extract_tables())
                    except Exception:
                        tbls = []
                    good = [t for t in tbls
                            if t and len(t) >= 2 and max(len(r) for r in t) >= 2]
                    if len(good) >= len(best):
                        best = good

                relevant = []
                for tbl in best:
                    tbl_text = _joined_table_text(tbl, limit_rows=min(len(tbl), 30))
                    if any(kw in tbl_text for kw in NL18_KEYWORDS):
                        relevant.append(tbl)
                for tbl in (relevant or best):
                    all_tables.append({"page": page_num, "table": tbl})
    except Exception:
        return []
    return all_tables


def _extract_text_lines(pdf_bytes):
    pages = []
    try:
        with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
            for page_num, page in enumerate(pdf.pages, start=1):
                text  = page.extract_text() or ""
                lines = [ln.rstrip() for ln in text.splitlines()]
                pages.append({"page": page_num, "lines": lines, "text": text})
    except Exception:
        return []
    return pages


def _joined_table_text(table, limit_rows=12):
    return " ".join(
        _normalise(cell)
        for row in table[:limit_rows]
        for cell in row
        if not _is_blank_cell(cell)
    )


def _scan_extraction_signals(pages, tables=None):
    lines = []
    for pg in pages:
        for ln in pg.get("lines", []):
            n = _normalise(ln)
            if n:
                lines.append(n)
    if tables:
        for item in tables:
            t = item.get("table") if isinstance(item, dict) else item
            if t:
                lines.append(_joined_table_text(t, limit_rows=min(len(t), 40)))
    blob = " \n ".join(lines)
    return {
        "has_provisions_section":          ("provision" in blob or "unearned premium" in blob),
        "has_unearned_premium":            ("unearned premium" in blob or "unexpired risk" in blob),
        "has_premium_deficiency":          ("premium deficiency" in blob or "deficiency reserve" in blob),
        "has_employee_benefits":           ("employee benefit" in blob or "staff benefit" in blob),
        "has_deferred_tax":                ("deferred tax" in blob),
        "has_proposed_dividends":          ("proposed dividend" in blob),
        "has_unspent_csr":                 ("unspent csr" in blob or "csr expense" in blob
                                           or "corporate social responsibility" in blob),
        "has_others":                      ("others" in blob),
    }


# ── header / period detection ─────────────────────────────────────────────────
def _find_header_row(table):
    best_i, best_score = 0, -1
    for i, row in enumerate(table[:12]):
        score = 0
        for c in row:
            cn = _normalise(c)
            if re.search(r"20\d{2}", cn):
                score += 2
            if any(kw in cn for kw in (
                "particular", "provision", "unearned", "reserve", "deferred", "total"
            )):
                score += 3
            if any(kw in cn for kw in ("amount", "current", "previous")):
                score += 1
        if score > best_score:
            best_i, best_score = i, score
    return best_i


def _build_filled_header_grid(table, header_row_idx):
    ncols = max(len(r) for r in table)
    grid  = [[""] * ncols for _ in range(header_row_idx + 1)]
    for i in range(header_row_idx + 1):
        row  = list(table[i]) + [""] * (ncols - len(table[i]))
        prev = ""
        for j, cell in enumerate(row):
            txt = "" if _is_blank_cell(cell) else str(cell).strip()
            if txt:
                prev = txt
            else:
                txt = prev
            grid[i][j] = txt
    return grid


def _find_label_col(table, header_row_idx):
    row = list(table[header_row_idx])
    for j, c in enumerate(row):
        if not _is_blank_cell(c) and "particular" in _normalise(c):
            return j
    votes  = defaultdict(int)
    ncols  = max(len(r) for r in table)
    kwords = [
        "unearned premium", "unexpired risk", "premium deficiency",
        "provision for taxation", "employee benefit", "deferred tax",
        "proposed dividend", "provisions", "others",
    ]
    for row in table[header_row_idx + 1: min(len(table), header_row_idx + 20)]:
        row = list(row) + [""] * (ncols - len(row))
        for j, cell in enumerate(row[:4]):
            txt = _normalise(cell)
            if not txt:
                continue
            if any(k in txt for k in kwords):
                votes[j] += 3
            if clean_number(cell) is None:
                votes[j] += 1
    return max(votes, key=votes.get) if votes else 0


def _detect_period_from_header(header_text, period_dates):
    hy, hm, _ = _parse_date_tokens(header_text)
    if hy is None:
        return None
    for idx, dt in enumerate(period_dates):
        dy, dm, _ = _parse_date_tokens(dt)
        if dy == hy and dm == hm:
            return idx
    return None


def _build_period_col_map(table, period_dates, label_col):
    header_row_idx = _find_header_row(table)
    grid   = _build_filled_header_grid(table, header_row_idx)
    ncols  = max(len(r) for r in table)
    col_map = {}

    for j in range(ncols):
        header_text = " | ".join(grid[i][j] for i in range(header_row_idx + 1) if grid[i][j])
        period = _detect_period_from_header(header_text, period_dates)
        if period is not None:
            col_map[j] = period

    if len(set(col_map.values())) >= 2:
        return col_map, header_row_idx

    # Fallback: numeric density voting
    numeric_votes = defaultdict(int)
    for row in table[header_row_idx + 1:]:
        row = list(row) + [""] * (ncols - len(row))
        for j in range(label_col + 1, ncols):
            if clean_number(row[j]) is not None:
                numeric_votes[j] += 1

    if numeric_votes:
        max_vote   = max(numeric_votes.values())
        dense_cols = sorted([
            c for c, v in numeric_votes.items()
            if c > label_col and v >= max(2, int(max_vote * 0.6))
        ])
        target_count = min(len(period_dates), 2)
        if len(dense_cols) >= target_count:
            return {dense_cols[i]: i for i in range(target_count)}, header_row_idx
        top = sorted(numeric_votes.items(), key=lambda kv: (-kv[1], kv[0]))
        numeric_cols = sorted([c for c, _ in top[:target_count]])
        if len(numeric_cols) == target_count:
            return {numeric_cols[i]: i for i in range(target_count)}, header_row_idx

    return {}, header_row_idx


# ── section & path context ────────────────────────────────────────────────────
def _is_section_header(text):
    """Detect if a label row is a top-level NL-18 section header. Returns 'prov' or None."""
    ln = _normalise(text)
    if not ln:
        return None
    if (
        re.fullmatch(r"provisions", ln)
        or re.fullmatch(r"provisions and other liabilities", ln)
        or re.fullmatch(r"schedule 15", ln)
        or re.fullmatch(r"form nl-?18", ln)
        or re.fullmatch(r"nl ?18", ln)
        or ("provision" in ln and len(ln) <= 40 and re.search(r"schedule|form|nl", ln))
    ):
        return "prov"
    return None


def _infer_section_from_label(text):
    """Infer current section from a data row label when explicit header is absent."""
    ln = _normalise(text)
    if not ln:
        return None
    if any(k in ln for k in (
        "unearned premium", "unexpired risk", "premium deficiency",
        "provision for taxation", "provision for tax",
        "employee benefit", "deferred tax", "proposed dividend",
        "unspent csr", "others",
    )):
        return "prov"
    return None


# "Others" sub-item path context flags
_OTHERS_START_PHRASES = {"others", "other provisions", "other liabilities", "miscellaneous"}
_OTHERS_END_PHRASES   = {
    "total", "grand total", "net total",
    "reserve for unearned premium", "unearned premium", "unexpired risk",
    "reserve for premium deficiency", "premium deficiency",
    "provision for taxation", "provision for tax",
    "provision for employee benefit", "employee benefit",
}


def _is_others_header(ln):
    """Return True if this label opens the Others sub-section."""
    return (
        re.fullmatch(r"others?", ln) is not None
        or re.match(r"^others?\b", ln) is not None
        or ln in _OTHERS_START_PHRASES
    )


def _is_others_end(ln):
    """Return True if this label closes the Others sub-section."""
    return any(p in ln for p in _OTHERS_END_PHRASES)


def _is_total_label(ln):
    """Return True if label looks like a grand-total row."""
    return bool(
        re.fullmatch(r"total", ln)
        or re.fullmatch(r"grand total", ln)
        or (re.search(r"\btotal\b", ln) and len(ln) <= 20)
    )


# ── main extraction function ──────────────────────────────────────────────────
def _label_to_key(ln, company_key, in_others_section):
    """
    Map a normalised label string to a COL_DEF python_key.
    Returns (key, route_to_others) where route_to_others=True means add to Others pool.

    Priority order:
    1. Company-specific Employee Benefits / Others overrides
    2. Named columns (K, L, M, N)
      3. "Others" header itself  → switch in_others_section flag, return None
      4. NL18_FORCE_OTHERS_TITLES global set
      5. If currently in_others_section → Others pool
      6. No match → None (will be tracked as unmatched)
    """
    ck = (company_key or "").lower()

    # 1. Company-specific overrides into Employee Benefits / Others
    company_emp = COMPANY_NL18_EMP_BENEFITS_EXTRA.get(ck, set())
    if _label_matches_any(ln, company_emp):
        return "provision_employee_benefits", False

    company_others = COMPANY_NL18_OTHERS_EXTRA.get(ck, set())
    if _label_matches_any(ln, company_others):
        return None, True   # → Others pool

    # Ignore known non-data labels early.
    if not ln or ln in _NON_DATA_LABELS:
        return None, False

    # 2. Named column matching (exact priority: longest patterns first)
    if _match_reserve_unearned_premium(ln):
        return "reserve_unearned_premium", False
    if _match_reserve_premium_deficiency(ln):
        return "reserve_premium_deficiency", False
    if _match_provision_taxation(ln):
        return "provision_taxation", False
    if _match_provision_employee_benefits(ln):
        return "provision_employee_benefits", False
    if _match_unspent_csr(ln) or _match_deferred_tax(ln) or _match_proposed_dividends(ln):
        return None, True
    if _match_others_total(ln):
        return "others_total", False
    if _match_grand_total(ln):
        return "grand_total", False
    if _is_total_label(ln):
        return "grand_total", False

    # 3. "Others" header itself → signals start of Others block
    if _is_others_header(ln):
        return "__others_header__", False

    # 4. Global force-Others set
    if ln in NL18_FORCE_OTHERS_TITLES or _match_any(ln, NL18_FORCE_OTHERS_TITLES):
        return None, True

    # 5. Inside Others section → pool it
    if in_others_section:
        return None, True

    # 6. No match
    return None, False


def extract_nl18_meta(pdf_bytes, filename="", company_key=""):
    """Extract light metadata (period, signals) from the PDF."""
    pages  = _extract_text_lines(pdf_bytes)
    tables = _collect_tables(pdf_bytes)
    signals = _scan_extraction_signals(pages, tables)
    meta = {"signals": signals, "filename": filename, "company_key": company_key}

    # Try to infer quarter/year from text
    blob = " ".join(ln for pg in pages for ln in pg.get("lines", []))
    year_m = re.search(r"\b(20\d{2})\s*[-–]\s*(20\d{2})\b", blob)
    if year_m:
        meta["year"] = int(year_m.group(1))
    qm = re.search(r"\b(Q[1-4])\b", blob, flags=re.IGNORECASE)
    if qm:
        meta["quarter"] = qm.group(1).upper()

    return meta


def extract_nl18_from_pdf(pdf_bytes, period_dates, company_key="", filename=""):
    """
    Core extraction: parse all tables in the PDF and map rows to NL-18 schema.
    Returns an nl18_data dict.
    """
    num_periods = len(period_dates)
    data   = _empty_nl18_data(num_periods=num_periods)
    tables = _collect_tables(pdf_bytes)
    pages  = _extract_text_lines(pdf_bytes)
    data["meta"]["signals"] = _scan_extraction_signals(pages, tables)

    ck = (company_key or "").lower()

    for tbl_item in tables:
        tbl = tbl_item["table"]
        if not tbl or len(tbl) < 2:
            continue

        label_col    = _find_label_col(tbl, _find_header_row(tbl))
        period_map, hdr_row = _build_period_col_map(tbl, period_dates, label_col)

        if not period_map:
            # Cannot determine CY/PY columns – skip table
            continue

        in_others_section   = False
        in_emp_section      = False   # inside employee-benefits sub-items
        emp_pool_values     = [0.0] * num_periods
        emp_pool_has_total  = [False] * num_periods
        others_explicit_total = [None] * num_periods
        emp_explicit_total = [None] * num_periods

        for row_idx, row in enumerate(tbl):
            if row_idx <= hdr_row:
                continue
            if not row or all(_is_blank_cell(c) for c in row):
                continue

            ncols = max(len(r) for r in tbl)
            row   = list(row) + [""] * (ncols - len(row))

            raw_label = row[label_col] if label_col < len(row) else ""
            ln        = _normalise(raw_label)
            if not ln:
                continue

            # Guard against collapsed table rows where several PDF labels are merged
            # into one cell. Their numeric columns become misaligned, so using them
            # causes wrong placements (seen in ECGC Column N and ACKO Column K).
            # The text-line fallback extracts the same labels row-by-row dynamically.
            if _count_core_metric_label_hits(ln) >= 2 and not _match_grand_total(ln):
                data["extras"]["unmatched_lines"].append({
                    "label": ln,
                    "fr": None,
                    "value": None,
                    "source": "table_collapsed_row_skipped",
                })
                continue

            # Track section context
            if _is_section_header(raw_label):
                in_others_section = False
                in_emp_section    = False
                continue

            # Employee-benefits sub-item tracking:
            # If we're inside the employee-benefits group and hit a non-eb label → close
            if in_emp_section:
                if not (_match_provision_employee_benefits(ln)
                        or any(sub in ln for sub in (
                            "gratuity", "leave encashment", "compensated absence",
                            "performance bonus", "staff welfare", "pf ", "esic",
                        ))):
                    # Close emp_benefits group
                    in_emp_section = False

            # Resolve label → key
            key, route_others = _label_to_key(ln, company_key, in_others_section)

            # Handle "Others" section header
            if key == "__others_header__":
                in_others_section = True
                in_emp_section    = False
                continue

            # If "others_total" key but ALL period values are None → this is a pure header row
            # (the "Others" label with no value); open the section so sub-items are captured.
            if key == "others_total":
                all_none = all(period_vals.get(fr) is None for fr in (0, 1))
                if all_none:
                    in_others_section = True
                    in_emp_section    = False
                    continue

            # When we encounter a named column after Others section → close Others
            if in_others_section and key is not None and not route_others:
                in_others_section = False

            # Others block termination by label text.
            if in_others_section and _is_others_end(ln) and not _is_others_header(ln):
                in_others_section = False

            # Extract numeric values for each period
            period_vals = _extract_period_values_from_row(row, period_map, label_col, num_periods)
            for fr in range(num_periods):
                num = period_vals.get(fr)
                if num is None:
                    continue

                vline = {
                    "row_idx": row_idx,
                    "label": ln,
                    "key": key,
                    "fr": fr,
                    "value": num,
                    "route_others": route_others,
                }
                data["extras"]["verification_lines"].append(vline)

                if route_others:
                    # Skip totals in the pool to avoid double counting.
                    if _is_total_label(ln) or "total" in ln:
                        if others_explicit_total[fr] is None:
                            others_explicit_total[fr] = num
                    else:
                        data["extras"]["others_pool"][fr] += num

                elif key == "grand_total":
                    # Store only if not already set (first occurrence wins)
                    _set_prefer_non_none(data["rows"][fr], "grand_total", num)

                elif key == "others_total":
                    _set_prefer_non_none(data["rows"][fr], "others_total", num)
                    others_explicit_total[fr] = num
                elif key == "provision_employee_benefits":
                    # Determine if this row is the TOTAL/HEADING (aggregate) or a sub-item.
                    # The heading "Provision For Employee Benefits" carries the aggregate value
                    # and must NOT be accumulated into the pool alongside its own sub-items.
                    is_total_row = (
                        _is_total_label(ln)
                        or "total" in ln
                        or _is_emp_benefits_heading(ln)
                    )
                    if is_total_row:
                        # Direct total → set column N
                        _set_prefer_non_none(data["rows"][fr], "provision_employee_benefits", num)
                        emp_pool_has_total[fr] = True
                        emp_explicit_total[fr] = num
                    else:
                        # Sub-item of employee benefits group
                        emp_pool_values[fr] += num
                        data["extras"]["emp_benefits_pool"][fr] += num
                        in_emp_section = True

                elif key is not None:
                    if ck == "acko" and key == "reserve_unearned_premium":
                        _set_if_none(data["rows"][fr], key, num)
                    else:
                        _set_prefer_non_none(data["rows"][fr], key, num)

                elif not route_others:
                    data["extras"]["unmatched_lines"].append({
                        "label": ln,
                        "fr": fr,
                        "value": num,
                        "source": "table",
                    })

        # After table: flush employee-benefits pool if no total was seen
        for fr in range(num_periods):
            if not emp_pool_has_total[fr] and emp_pool_values[fr] != 0.0:
                if _to_calc_number(data["rows"][fr][INDEX_BY_KEY["provision_employee_benefits"]]) is None:
                    data["rows"][fr][INDEX_BY_KEY["provision_employee_benefits"]] = emp_pool_values[fr]
            elif emp_explicit_total[fr] is not None and emp_pool_values[fr] != 0.0:
                # Keep explicit now; final precedence is handled in derived computations.
                _set_prefer_non_none(data["rows"][fr], "provision_employee_benefits", emp_explicit_total[fr])
            if others_explicit_total[fr] is not None:
                if _to_calc_number(data["rows"][fr][INDEX_BY_KEY["others_total"]]) is None:
                    data["rows"][fr][INDEX_BY_KEY["others_total"]] = others_explicit_total[fr]
            emp_pool_values[fr]    = 0.0
            emp_pool_has_total[fr] = False

    # Text-line fallback for PDFs where table extraction is weak.
    text_data = _parse_nl18_from_text_lines(pages, company_key=company_key, num_periods=num_periods)
    data = _merge_data(data, text_data)

    # Accumulate per-company Others pool into the data extras (done per-table above already)
    return data


def _parse_nl18_from_text_lines(pages, company_key="", num_periods=2):
    """Fallback parser that maps line labels and tail values when tables are sparse or broken."""
    data = _empty_nl18_data(num_periods=num_periods)
    in_others_section = False
    in_emp_section = False

    flat_lines = []
    for pg in pages:
        for ln in pg.get("lines", []) or []:
            t = str(ln or "").strip()
            if t:
                flat_lines.append(t)

    for i, line in enumerate(flat_lines):
        ln = _normalise(line)
        if not ln or ln in _NON_DATA_LABELS:
            continue

        if _is_section_header(line):
            in_others_section = False
            in_emp_section = False
            continue

        key, route_others = _label_to_key(ln, company_key, in_others_section)
        if key == "__others_header__":
            in_others_section = True
            in_emp_section = False
            continue

        if in_others_section and key is not None and not route_others:
            in_others_section = False

        # Strict extraction: parse values only from the current line to avoid
        # accidental carry-over from the next label line (e.g., L taking M values).
        tail_vals = _extract_tail_numbers([line], num_periods if num_periods <= 3 else 3)
        if not tail_vals:
            continue

        start_idx = max(0, num_periods - len(tail_vals))
        for offset, val in enumerate(tail_vals):
            fr = start_idx + offset
            if val is None:
                continue

            data["extras"]["verification_lines"].append({
                "row_idx": i,
                "label": ln,
                "key": key,
                "fr": fr,
                "value": val,
                "route_others": route_others,
                "source": "text",
            })

            if route_others:
                if not (_is_total_label(ln) or "total" in ln):
                    data["extras"]["others_pool"][fr] += val
                continue

            if key == "provision_employee_benefits":
                is_total_row = (
                    _is_total_label(ln)
                    or "total" in ln
                    or _is_emp_benefits_heading(ln)
                )
                if is_total_row:
                    _set_prefer_non_none(data["rows"][fr], key, val)
                else:
                    data["extras"]["emp_benefits_pool"][fr] += val
                    in_emp_section = True
                continue

            if key is None:
                data["extras"]["unmatched_lines"].append({
                    "label": ln,
                    "fr": fr,
                    "value": val,
                    "source": "text",
                })
                continue

            if (company_key or "").lower() == "acko" and key == "reserve_unearned_premium":
                _set_if_none(data["rows"][fr], key, val)
            else:
                _set_prefer_non_none(data["rows"][fr], key, val)

    return data


# ── post-fix & derived computations ──────────────────────────────────────────
def _apply_derived_computations(data):
    """
        Compute derived columns after extraction:
            O (others_total)  = sum of others_pool
            P (grand_total)   = K + L + M + N + O
    """
    for fr in range(len(data.get("rows", []))):
        row = data["rows"][fr]

        # ── Column N: Provision for Employee Benefits ──────────────────────────
        # Resolution priority (highest to lowest):
        #   1. emp_benefits_pool (sum of explicitly matched sub-items) when non-zero
        #      → this is the most accurate: individual sub-items were collected and summed.
        #   2. Explicit N row value (set from the parent heading or a "Total" row)
        #      → used when no sub-items were separately extracted (only the aggregate row).
        #   3. None (blank) when neither exists.
        emp_pool_val = data["extras"]["emp_benefits_pool"][fr]
        explicit_emp = _to_calc_number(row[INDEX_BY_KEY["provision_employee_benefits"]])

        if abs(emp_pool_val) > 1e-9:
            # Sub-items were collected: use their sum as the authoritative Column N.
            row[INDEX_BY_KEY["provision_employee_benefits"]] = emp_pool_val
        elif explicit_emp is not None:
            # No sub-items found; keep the aggregate heading/total row value.
            row[INDEX_BY_KEY["provision_employee_benefits"]] = explicit_emp
        else:
            row[INDEX_BY_KEY["provision_employee_benefits"]] = None

        # ── Column O: Others Total ─────────────────────────────────────────────
        # Resolution priority (highest to lowest):
        #   1. others_pool (sum of explicitly routed Others sub-items) when non-zero
        #      → individual sub-items collected via company/global routing: most accurate.
        #   2. Explicit O row value (set from the "Others" parent row with a total)
        #      → used when no sub-items were separately captured (only aggregate row).
        #   3. None (blank) when neither exists.
        pool_val = data["extras"]["others_pool"][fr]
        explicit_others = _to_calc_number(row[INDEX_BY_KEY["others_total"]])

        if abs(pool_val) > 1e-9:
            # Sub-items were routed to pool: use their sum as the authoritative Column O.
            row[INDEX_BY_KEY["others_total"]] = pool_val
        elif explicit_others is not None:
            # No sub-items captured; keep the aggregate row value.
            row[INDEX_BY_KEY["others_total"]] = explicit_others
        else:
            row[INDEX_BY_KEY["others_total"]] = None

        # ── Column P (Grand Total) = K + L + M + N + O ────────────────────────
        # Always recompute from the corrected N and O values determined above.
        # The extracted P from the PDF is kept only when the component sum is unavailable.
        computed_gt  = _sum_non_none([row[INDEX_BY_KEY[k]] for k in GRAND_TOTAL_KEYS])
        extracted_gt = _to_calc_number(row[INDEX_BY_KEY["grand_total"]])
        if computed_gt is not None:
            row[INDEX_BY_KEY["grand_total"]] = computed_gt
        elif extracted_gt is not None:
            row[INDEX_BY_KEY["grand_total"]] = extracted_gt


def _post_fix_ecgc(data):
    """
    ECGC specific routing is handled dynamically during extraction:
      • Leave Encashment & Long Service + Gratuity + Pension → Employee Benefits (N)
      • Thinly Traded Shares + Doubtful Assets - Investment → Others (O)

    Do not overwrite Column N with a collapsed/raw table value. The authoritative
    ECGC Employee Benefits value is the sum of the matched sub-title rows.
    """
    for fr in range(len(data.get("rows", []))):
        computed_gt = _sum_non_none([data["rows"][fr][INDEX_BY_KEY[k]] for k in GRAND_TOTAL_KEYS])
        if computed_gt is not None:
            data["rows"][fr][INDEX_BY_KEY["grand_total"]] = computed_gt


def _post_fix_aicof(data):
    """AICOF: 'Dividend Payable (Net of TDS)' → Others."""
    # Pre-routed during extraction. Post-fix is a no-op.
    pass


def _apply_company_post_fixes(data, company_key):
    """Apply derived computations and company-specific post-fixes."""
    # Always: compute O and P
    _apply_derived_computations(data)

    ck = (company_key or "").lower()
    fixers = {
        "ecgc":  _post_fix_ecgc,
        "aicof": _post_fix_aicof,
        "aic":   _post_fix_aicof,
    }
    fixer = fixers.get(ck)
    if fixer:
        fixer(data)
    return data


# ── consolidation ─────────────────────────────────────────────────────────────
def _coalesce_results_by_company(results):
    """Merge per-file results for the same company into a single record."""
    grouped = defaultdict(list)
    for r in results:
        grouped[r["company_key"]].append(r)

    ordered = []
    for key, grp in grouped.items():
        if len(grp) == 1:
            ordered.append(grp[0])
        else:
            base = copy.deepcopy(grp[0])
            for r in grp[1:]:
                base["nl18_data"] = _merge_data(base["nl18_data"], r["nl18_data"])
            ordered.append(base)

    def _company_num(r):
        fallback_code = r.get("company_code") or ""
        m = re.match(r"\s*(\d+)\s*[-_]", str(fallback_code))
        if m:
            return int(m.group(1))
        return 9999

    for rec in ordered:
        rec["nl18_data"] = _apply_company_post_fixes(
            rec["nl18_data"], rec.get("company_key") or ""
        )

    return sorted(
        ordered,
        key=lambda r: (
            _company_num(r),
            str(r.get("company_name") or ""),
            str(r.get("filename") or ""),
        ),
    )


# ── validation ────────────────────────────────────────────────────────────────
def _numbers_close(a, b, tol=0.05):
    na = _to_calc_number(a)
    nb = _to_calc_number(b)
    if na is None or nb is None:
        return True
    return abs(na - nb) <= tol


def _append_issue(issues, filename, company_name, company_key,
                  severity, check_name, row_idx, expected, actual, message):
    issues.append({
        "filename":     filename or "",
        "company_name": company_name or "",
        "company_key":  company_key or "",
        "severity":     severity,
        "check_name":   check_name,
        "row_index":    row_idx,
        "expected":     expected,
        "actual":       actual,
        "message":      message,
    })


def run_nl18_validations(results):
    """Run all cross-checks and return list of validation issues."""
    issues = []
    for r in results:
        data  = r["nl18_data"]
        fname = r.get("filename", "")
        cname = r.get("company_name", "")
        ckey  = r.get("company_key", "")
        sigs  = (data.get("meta", {}) or {}).get("signals", {}) or {}

        for fr in range(len(data.get("rows", []))):
            row     = data["rows"][fr]
            raw_row = (data.get("raw_rows") or data["rows"])[fr]

            # 1. Grand total present
            gt = _to_calc_number(row[INDEX_BY_KEY["grand_total"]])
            if sigs.get("has_provisions_section") and gt is None:
                _append_issue(issues, fname, cname, ckey, "FAIL",
                              "grand_total_missing", fr, "non-blank", None,
                              "Grand Total (P) is blank but Provisions section found in PDF")

            # 2. Computed grand total vs extracted
            computed_gt = _sum_non_none([row[INDEX_BY_KEY[k]] for k in GRAND_TOTAL_KEYS])
            if computed_gt is not None and gt is not None and not _numbers_close(computed_gt, gt):
                _append_issue(issues, fname, cname, ckey, "FAIL",
                              "grand_total_mismatch", fr, computed_gt, gt,
                              "Grand Total (P) ≠ K+L+M+N+O")

            # 3. Others total must align with pooled Others sub-items.
            pool_val = data["extras"]["others_pool"][fr]
            others_v = _to_calc_number(row[INDEX_BY_KEY["others_total"]])
            raw_others = _to_calc_number(raw_row[INDEX_BY_KEY["others_total"]])
            if pool_val != 0.0 and others_v is None and raw_others is None:
                _append_issue(issues, fname, cname, ckey, "FAIL",
                              "others_total_blank", fr, pool_val, None,
                              "others_pool has values but Others Total (O) is still blank")
            elif raw_others is None and pool_val != 0.0 and others_v is not None and not _numbers_close(pool_val, others_v, tol=0.01):
                _append_issue(issues, fname, cname, ckey, "FAIL",
                              "others_total_mismatch", fr, pool_val, others_v,
                              "Others Total (O) does not match sum of routed Others sub-items")
            elif raw_others is not None and others_v is not None and not _numbers_close(raw_others, others_v, tol=0.01):
                _append_issue(issues, fname, cname, ckey, "FAIL",
                              "others_total_raw_mismatch", fr, raw_others, others_v,
                              "Others Total (O) final value differs from explicitly extracted Others total")

            # 4. All rows blank
            if all(v is None for v in row):
                _append_issue(issues, fname, cname, ckey, "FAIL",
                              "empty_row", fr, "at least one value", None,
                              "All extracted metric slots are blank")

            # 5. Core extraction completeness.
            # Do not expect every core field to be populated: many insurers disclose
            # Premium Deficiency / Taxation / Others as '-' (nil). A low count is
            # only a failure when the provisions section exists but no core value at
            # all was extracted.
            core_keys = [k for k in GRAND_TOTAL_KEYS if k not in {"others_total"}]
            non_blank_core = sum(1 for k in core_keys if _to_calc_number(row[INDEX_BY_KEY[k]]) is not None)
            if sigs.get("has_provisions_section") and non_blank_core == 0:
                _append_issue(issues, fname, cname, ckey, "FAIL",
                              "low_core_coverage", fr, ">=1 populated core field", non_blank_core,
                              "No core provision fields were populated; extraction mapping likely weak")

            # 5a. Column-L extraction consistency.
            # A Premium Deficiency label may exist with '-' values. Treat missing L
            # as an issue only if a numeric premium-deficiency value was actually
            # observed in the verification trace for that same period.
            has_numeric_deficiency = any(
                vl.get("fr") == fr
                and vl.get("key") == "reserve_premium_deficiency"
                and _to_calc_number(vl.get("value")) is not None
                for vl in data.get("extras", {}).get("verification_lines", [])
            )
            if has_numeric_deficiency and _to_calc_number(row[INDEX_BY_KEY["reserve_premium_deficiency"]]) is None:
                _append_issue(issues, fname, cname, ckey, "FAIL",
                              "premium_deficiency_missing", fr, "non-blank", None,
                              "Premium deficiency numeric value found but Column L is blank")

            # 5a.1 Column-L should not mirror Column-M when labels differ (placement contamination check).
            l_v = _to_calc_number(row[INDEX_BY_KEY["reserve_premium_deficiency"]])
            m_v = _to_calc_number(row[INDEX_BY_KEY["provision_taxation"]])
            if l_v is not None and m_v is not None and _numbers_close(l_v, m_v, tol=0.0001):
                raw_l = _to_calc_number(raw_row[INDEX_BY_KEY["reserve_premium_deficiency"]])
                raw_m = _to_calc_number(raw_row[INDEX_BY_KEY["provision_taxation"]])
                if raw_l is None and raw_m is not None:
                    _append_issue(issues, fname, cname, ckey, "FAIL",
                                  "possible_l_from_m_misplacement", fr, "L from deficiency row", l_v,
                                  "Column L equals Column M while raw L is blank and raw M is present; likely misplacement")

            # 5b. Column-N must match employee-benefits pool when pool exists.
            emp_pool = _to_calc_number(data["extras"]["emp_benefits_pool"][fr])
            n_val = _to_calc_number(row[INDEX_BY_KEY["provision_employee_benefits"]])
            raw_n = _to_calc_number(raw_row[INDEX_BY_KEY["provision_employee_benefits"]])
            if raw_n is not None and n_val is not None and not _numbers_close(raw_n, n_val, tol=0.01):
                _append_issue(issues, fname, cname, ckey, "FAIL",
                              "employee_benefits_raw_mismatch", fr, raw_n, n_val,
                              "Column N final value differs from explicitly extracted employee-benefits total")
            elif raw_n is None and emp_pool is not None and abs(emp_pool) > 1e-9:
                if n_val is None:
                    _append_issue(issues, fname, cname, ckey, "FAIL",
                                  "employee_benefits_total_blank", fr, emp_pool, None,
                                  "Employee-benefits pool exists but Column N is blank")
                elif not _numbers_close(emp_pool, n_val, tol=0.01):
                    _append_issue(issues, fname, cname, ckey, "FAIL",
                                  "employee_benefits_total_mismatch", fr, emp_pool, n_val,
                                  "Column N does not match sum of employee-benefits sub-items")

            # 6. Verification: raw vs final
            for _, key_name, _, _, _ in COL_DEFS:
                if key_name in _COMPUTED_KEYS:
                    continue
                idx   = INDEX_BY_KEY[key_name]
                raw_v = _to_calc_number(raw_row[idx])
                fin_v = _to_calc_number(row[idx])
                if raw_v is None:
                    continue
                if fin_v is None:
                    _append_issue(issues, fname, cname, ckey, "FAIL",
                                  "verification_final_blank", fr, raw_v, fin_v,
                                  f"Raw value present but final value blank for '{key_name}'")
                elif not _numbers_close(raw_v, fin_v, tol=0.01):
                    _append_issue(issues, fname, cname, ckey, "FAIL",
                                  "verification_mismatch", fr, raw_v, fin_v,
                                  f"Raw ≠ final for '{key_name}'")

        # File-level signal consistency checks.
        if sigs.get("has_employee_benefits"):
            for fr in range(len(data.get("rows", []))):
                if _to_calc_number(data["rows"][fr][INDEX_BY_KEY["provision_employee_benefits"]]) is None:
                    _append_issue(issues, fname, cname, ckey, "FAIL",
                                  "employee_benefits_missing", fr, "non-blank", None,
                                  "Employee benefits signal found in PDF but column N is blank")
        # Strict file-level mapping checks for core columns from raw extraction.
        for fr in range(len(data.get("rows", []))):
            row = data["rows"][fr]
            raw_row = (data.get("raw_rows") or data["rows"])[fr]
            for key_name, check_name, friendly in [
                ("reserve_premium_deficiency", "premium_deficiency_raw_mismatch", "Column L (Premium Deficiency)"),
            ]:
                rv = _to_calc_number(raw_row[INDEX_BY_KEY[key_name]])
                fv = _to_calc_number(row[INDEX_BY_KEY[key_name]])
                if rv is not None and fv is not None and not _numbers_close(rv, fv, tol=0.01):
                    _append_issue(issues, fname, cname, ckey, "FAIL",
                                  check_name, fr, rv, fv,
                                  f"{friendly} final value differs from extracted raw value")

    return issues


def write_nl18_validation_report_csv(issues, report_csv_path):
    Path(report_csv_path).parent.mkdir(parents=True, exist_ok=True)
    fieldnames = ["filename", "company_name", "company_key", "severity",
                  "check_name", "row_index", "expected", "actual", "message"]
    with open(report_csv_path, "w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=fieldnames)
        writer.writeheader()
        writer.writerows(issues)


# ── Excel output ──────────────────────────────────────────────────────────────
_THIN      = Side(style="thin",   color="000000")
_BORDER    = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)
_HDR_FILL  = PatternFill("solid", fgColor="BDD7EE")
_SUB_FILL  = PatternFill("solid", fgColor="DDEBF7")
_META_FILL = PatternFill("solid", fgColor="E2EFDA")
_DATA_FILL = PatternFill("solid", fgColor="FFFFFF")
_ALT_FILL  = PatternFill("solid", fgColor="EEF4FB")
_WARN_FILL = PatternFill("solid", fgColor="FFF3CD")
_FAIL_FILL = PatternFill("solid", fgColor="F8D7DA")
_COMP_FILL = PatternFill("solid", fgColor="D9E2F3")
_F_HDR     = Font(bold=True,  name="Aptos Narrow", size=11)
_F_SUB     = Font(bold=False, name="Aptos Narrow", size=11)
_F_DATA    = Font(bold=False, name="Aptos Narrow", size=10)
_AL_C      = Alignment(horizontal="center", vertical="center", wrap_text=True)
_AL_L      = Alignment(horizontal="left",   vertical="center", wrap_text=True)
_AL_R      = Alignment(horizontal="right",  vertical="center", wrap_text=False)


def _col_letter(col_1based):
    col_0, letters = col_1based - 1, ""
    while col_0 >= 0:
        letters = chr(col_0 % 26 + ord("A")) + letters
        col_0   = col_0 // 26 - 1
    return letters


def _wc(ws, row, col, value, font, align, fill, num_fmt=None):
    c            = ws.cell(row=row, column=col)
    c.value      = value
    c.font       = font
    c.alignment  = align
    c.fill       = fill
    c.border     = _BORDER
    if num_fmt:
        c.number_format = num_fmt


def _write_nl18_header_rows(ws):
    """
    Write the 3-row merged-cell column header block (rows 1–3).

    Layout:
      Rows 1–3, cols 1–10  : META headers (merged vertically)
      Row 1–2, col 11 (K)  : Reserve for Unearned Premium Reserve or Unexpired Risk
      Row 1–2, col 12 (L)  : Reserve for Premium Deficiency
      Row 1–2, col 13 (M)  : Provision For Taxation
      Row 1,   col 14 (N)  : "Provision For Employee Benefits"  ← spans row 1
      Row 2–3, col 14      : "TOTAL"
      Row 1,   col 15 (O)  : "Others"
      Row 2–3, col 15      : "TOTAL (pool sum)" [COMPUTED]
            Row 1–3, col 16 (P)  : TOTAL [COMPUTED]
    """
    # Meta columns A–J
    for ci, lbl in enumerate(META_HEADERS, 1):
        ws.merge_cells(start_row=1, start_column=ci, end_row=3, end_column=ci)
        _wc(ws, 1, ci, lbl, _F_HDR, _AL_C, _HDR_FILL)

    # K (11): Reserve for Unearned Premium
    ws.merge_cells(start_row=1, start_column=11, end_row=3, end_column=11)
    _wc(ws, 1, 11,
        "Reserve for Unearned Premium Reserve or Unexpired Risk",
        _F_HDR, _AL_C, _HDR_FILL)

    # L (12): Reserve for Premium Deficiency
    ws.merge_cells(start_row=1, start_column=12, end_row=3, end_column=12)
    _wc(ws, 1, 12,
        "Reserve for Premium Deficiency",
        _F_HDR, _AL_C, _HDR_FILL)

    # M (13): Provision For Taxation
    ws.merge_cells(start_row=1, start_column=13, end_row=3, end_column=13)
    _wc(ws, 1, 13,
        "Provision For Taxation\n(less Advance tax paid and Taxes deducted at source)",
        _F_HDR, _AL_C, _HDR_FILL)

    # N (14): Provision For Employee Benefits – header row 1, sub-header rows 2–3
    ws.merge_cells(start_row=1, start_column=14, end_row=1, end_column=14)
    _wc(ws, 1, 14, "Provision For Employee Benefits", _F_HDR, _AL_C, _HDR_FILL)
    ws.merge_cells(start_row=2, start_column=14, end_row=3, end_column=14)
    _wc(ws, 2, 14, "TOTAL", _F_SUB, _AL_C, _HDR_FILL)

    # O (15): Others – computed
    ws.merge_cells(start_row=1, start_column=15, end_row=1, end_column=15)
    _wc(ws, 1, 15, "Others", _F_HDR, _AL_C, _HDR_FILL)
    ws.merge_cells(start_row=2, start_column=15, end_row=3, end_column=15)
    _wc(ws, 2, 15, "TOTAL\n(pool sum)", _F_SUB, _AL_C, _COMP_FILL)

    # P (16): TOTAL – computed
    ws.merge_cells(start_row=1, start_column=16, end_row=3, end_column=16)
    _wc(ws, 1, 16, "TOTAL\n(Computed = K+L+M+N+O)",
        _F_HDR, _AL_C, _COMP_FILL)

    # Column widths
    col_widths = {
        1: 22, 2: 14, 3: 8, 4: 8, 5: 22, 6: 8, 7: 14, 8: 24, 9: 22, 10: 14,
        11: 22, 12: 20, 13: 24, 14: 20, 15: 18, 16: 18,
    }
    for col, width in col_widths.items():
        ws.column_dimensions[_col_letter(col)].width = width

    # Row heights
    ws.row_dimensions[1].height = 40
    ws.row_dimensions[2].height = 28
    ws.row_dimensions[3].height = 20


def _write_nl18_company_rows(
    ws, data, company_name, company_code, quarter, periods,
    year, year_info, sector, industry_competitors, gi_type, start_row, fill,
):
    """Write per-period data rows for one company."""
    for fr, period in enumerate(periods):
        period_date = period.get("date")
        out_row = start_row + fr
        row     = data["rows"][fr]

        meta_vals = [
            company_name, company_code, NL_CODE, quarter,
            f"As at {period_date}" if period_date else "",
            year, year_info, sector, industry_competitors, gi_type,
        ]
        for ci, val in enumerate(meta_vals, 1):
            _wc(ws, out_row, ci, val, _F_DATA, _AL_L, _META_FILL)

        for col_num, key, _, _, _ in COL_DEFS:
            v         = row[INDEX_BY_KEY[key]]
            num       = _to_calc_number(v)
            cell_fill = _COMP_FILL if key in _COMPUTED_KEYS else fill
            _wc(ws, out_row, col_num, num, _F_DATA, _AL_R, cell_fill,
                num_fmt="#,##0.00" if isinstance(num, float) else None)


def _safe_unique_sheet_name(wb, base_name):
    base = re.sub(r"[\\/*?:\[\]]", "_", str(base_name or "Sheet"))
    base = (base[:31] or "Sheet").strip()
    name = base
    i    = 1
    while name in wb.sheetnames:
        suffix = f"_{i}"
        name   = (base[: 31 - len(suffix)] + suffix).strip()
        i     += 1
    return name


def _write_nl18_verification_sheet(wb, result):
    """Write a per-company verification tab showing raw extracted values."""
    sheet_base = (
        f"{result.get('company_name', 'COMP')}_"
        f"{result.get('quarter', 'Q')}_"
        f"{result.get('year', 'Y')}"
    )
    ws = wb.create_sheet(_safe_unique_sheet_name(wb, sheet_base))

    company_name = result.get("company_name", "")
    quarter      = result.get("quarter", "")
    year         = result.get("year", "")

    ws.merge_cells("A1:D1")
    _wc(ws, 1, 1, f"NL-18 Verification – {company_name}", _F_HDR, _AL_C, _HDR_FILL)
    _wc(ws, 2, 1, "Company",  _F_HDR, _AL_L, _HDR_FILL)
    _wc(ws, 2, 2, company_name, _F_DATA, _AL_L, _DATA_FILL)
    _wc(ws, 3, 1, "Quarter",  _F_HDR, _AL_L, _HDR_FILL)
    _wc(ws, 3, 2, quarter,    _F_DATA, _AL_L, _DATA_FILL)
    _wc(ws, 4, 1, "Year",     _F_HDR, _AL_L, _HDR_FILL)
    _wc(ws, 4, 2, year,       _F_DATA, _AL_L, _DATA_FILL)

    periods = _resolve_periods_for_result(result)
    num_periods = len(periods) if periods else 2

    # Header row
    hdrs = ["Field Key", "Column"]
    hdrs += [f"P{idx} (Final)" for idx in range(num_periods)]
    hdrs += [f"P{idx} (Raw)" for idx in range(num_periods)]
    hdrs += [f"P{idx} Status" for idx in range(num_periods)]
    for ci, h in enumerate(hdrs, 1):
        _wc(ws, 6, ci, h, _F_HDR, _AL_C, _HDR_FILL)

    data    = result["nl18_data"]
    raw_rows = data.get("raw_rows") or data["rows"]

    for ri, (col_num, key, _, row1_hdr, _) in enumerate(COL_DEFS, 7):
        idx   = INDEX_BY_KEY[key]
        final_vals = [
            _to_calc_number(data["rows"][p][idx])
            for p in range(num_periods)
        ]
        raw_vals = [
            _to_calc_number(raw_rows[p][idx])
            for p in range(num_periods)
        ]
        fill  = _COMP_FILL if key in _COMPUTED_KEYS else _DATA_FILL
        _wc(ws, ri, 1, key,                 _F_DATA, _AL_L, fill)
        _wc(ws, ri, 2, f"{_col_letter(col_num)}: {row1_hdr}", _F_DATA, _AL_L, fill)
        base_col = 3
        for p_idx, val in enumerate(final_vals):
            _wc(ws, ri, base_col + p_idx, val, _F_DATA, _AL_R, fill,
                "#,##0.00" if val is not None else None)
        raw_base = base_col + num_periods
        for p_idx, val in enumerate(raw_vals):
            _wc(ws, ri, raw_base + p_idx, val, _F_DATA, _AL_R, _ALT_FILL,
                "#,##0.00" if val is not None else None)

        status_base = raw_base + num_periods
        for p_idx in range(num_periods):
            if key in _COMPUTED_KEYS:
                status = "COMPUTED"
                s_fill = _COMP_FILL
            else:
                f_val = final_vals[p_idx]
                r_val = raw_vals[p_idx]
                ok = (r_val is None and f_val is None) or _numbers_close(r_val, f_val, tol=0.01)
                status = "PASS" if ok else "FAIL"
                s_fill = _DATA_FILL if ok else _FAIL_FILL
            _wc(ws, ri, status_base + p_idx, status, _F_DATA, _AL_C, s_fill)

    # Formula check rows
    ri += 2
    _wc(ws, ri, 1, "Formula Check", _F_HDR, _AL_L, _HDR_FILL)
    ri += 1
    _wc(ws, ri, 1, "O = explicit extracted O (preferred) else Others pool", _F_SUB, _AL_L, _ALT_FILL)
    cy_o = _to_calc_number(data["rows"][0][INDEX_BY_KEY["others_total"]])
    py_o = _to_calc_number(data["rows"][1][INDEX_BY_KEY["others_total"]])
    cy_pool = _to_calc_number(data["extras"]["others_pool"][0])
    py_pool = _to_calc_number(data["extras"]["others_pool"][1])
    _wc(ws, ri, 3, cy_o, _F_DATA, _AL_R, _DATA_FILL, "#,##0.00" if cy_o is not None else None)
    _wc(ws, ri, 4, py_o, _F_DATA, _AL_R, _DATA_FILL, "#,##0.00" if py_o is not None else None)
    _wc(ws, ri, 5, cy_pool, _F_DATA, _AL_R, _ALT_FILL, "#,##0.00" if cy_pool is not None else None)
    _wc(ws, ri, 6, py_pool, _F_DATA, _AL_R, _ALT_FILL, "#,##0.00" if py_pool is not None else None)
    cy_raw_o = _to_calc_number(raw_rows[0][INDEX_BY_KEY["others_total"]])
    py_raw_o = _to_calc_number(raw_rows[1][INDEX_BY_KEY["others_total"]])
    cy_expect_o = cy_raw_o if cy_raw_o is not None else cy_pool
    py_expect_o = py_raw_o if py_raw_o is not None else py_pool
    _wc(ws, ri, 7, "PASS" if _numbers_close(cy_o, cy_expect_o) else "FAIL", _F_DATA, _AL_C,
        _DATA_FILL if _numbers_close(cy_o, cy_expect_o) else _FAIL_FILL)
    _wc(ws, ri, 8, "PASS" if _numbers_close(py_o, py_expect_o) else "FAIL", _F_DATA, _AL_C,
        _DATA_FILL if _numbers_close(py_o, py_expect_o) else _FAIL_FILL)

    ri += 1
    _wc(ws, ri, 1, "P = K+L+M+N+O", _F_SUB, _AL_L, _ALT_FILL)
    cy_s = _to_calc_number(data["rows"][0][INDEX_BY_KEY["grand_total"]])
    py_s = _to_calc_number(data["rows"][1][INDEX_BY_KEY["grand_total"]])
    cy_sum = _sum_non_none([data["rows"][0][INDEX_BY_KEY[k]] for k in GRAND_TOTAL_KEYS])
    py_sum = _sum_non_none([data["rows"][1][INDEX_BY_KEY[k]] for k in GRAND_TOTAL_KEYS])
    _wc(ws, ri, 3, cy_s, _F_DATA, _AL_R, _DATA_FILL, "#,##0.00" if cy_s is not None else None)
    _wc(ws, ri, 4, py_s, _F_DATA, _AL_R, _DATA_FILL, "#,##0.00" if py_s is not None else None)
    _wc(ws, ri, 5, cy_sum, _F_DATA, _AL_R, _ALT_FILL, "#,##0.00" if cy_sum is not None else None)
    _wc(ws, ri, 6, py_sum, _F_DATA, _AL_R, _ALT_FILL, "#,##0.00" if py_sum is not None else None)
    _wc(ws, ri, 7, "PASS" if _numbers_close(cy_s, cy_sum) else "FAIL", _F_DATA, _AL_C,
        _DATA_FILL if _numbers_close(cy_s, cy_sum) else _FAIL_FILL)
    _wc(ws, ri, 8, "PASS" if _numbers_close(py_s, py_sum) else "FAIL", _F_DATA, _AL_C,
        _DATA_FILL if _numbers_close(py_s, py_sum) else _FAIL_FILL)

    # L vs M contamination check
    ri += 2
    _wc(ws, ri, 1, "L vs M contamination check", _F_SUB, _AL_L, _ALT_FILL)
    cy_l = _to_calc_number(data["rows"][0][INDEX_BY_KEY["reserve_premium_deficiency"]])
    py_l = _to_calc_number(data["rows"][1][INDEX_BY_KEY["reserve_premium_deficiency"]])
    cy_m = _to_calc_number(data["rows"][0][INDEX_BY_KEY["provision_taxation"]])
    py_m = _to_calc_number(data["rows"][1][INDEX_BY_KEY["provision_taxation"]])
    _wc(ws, ri, 3, cy_l, _F_DATA, _AL_R, _DATA_FILL, "#,##0.00" if cy_l is not None else None)
    _wc(ws, ri, 4, py_l, _F_DATA, _AL_R, _DATA_FILL, "#,##0.00" if py_l is not None else None)
    _wc(ws, ri, 5, cy_m, _F_DATA, _AL_R, _ALT_FILL, "#,##0.00" if cy_m is not None else None)
    _wc(ws, ri, 6, py_m, _F_DATA, _AL_R, _ALT_FILL, "#,##0.00" if py_m is not None else None)
    cy_lm_ok = not (_numbers_close(cy_l, cy_m, tol=0.0001) and cy_l is not None and cy_m is not None)
    py_lm_ok = not (_numbers_close(py_l, py_m, tol=0.0001) and py_l is not None and py_m is not None)
    _wc(ws, ri, 7, "PASS" if cy_lm_ok else "FAIL", _F_DATA, _AL_C, _DATA_FILL if cy_lm_ok else _FAIL_FILL)
    _wc(ws, ri, 8, "PASS" if py_lm_ok else "FAIL", _F_DATA, _AL_C, _DATA_FILL if py_lm_ok else _FAIL_FILL)

    # Others pool detail
    ws.cell(row=ri + 2, column=1).value = "Others Pool (CY)"
    ws.cell(row=ri + 2, column=2).value = data["extras"]["others_pool"][0]
    ws.cell(row=ri + 3, column=1).value = "Others Pool (PY)"
    ws.cell(row=ri + 3, column=2).value = data["extras"]["others_pool"][1]

    # Verification lines
    vlines = data["extras"].get("verification_lines", [])
    if vlines:
        hrow = ri + 5
        for ci, h in enumerate(["Row#", "Label", "Key", "FR", "Value", "→Others?", "Source"], 1):
            _wc(ws, hrow, ci, h, _F_HDR, _AL_C, _HDR_FILL)
        for vi, vl in enumerate(vlines, hrow + 1):
            ws.cell(row=vi, column=1).value = vl.get("row_idx")
            ws.cell(row=vi, column=2).value = vl.get("label")
            ws.cell(row=vi, column=3).value = vl.get("key")
            ws.cell(row=vi, column=4).value = f"P{vl.get('fr')}"
            ws.cell(row=vi, column=5).value = vl.get("value")
            ws.cell(row=vi, column=6).value = str(vl.get("route_others", False))
            ws.cell(row=vi, column=7).value = vl.get("source", "table")


def _write_nl18_verification_sheet_strict(wb, result):
    """Write a per-company verification tab mirroring the NL-18 PDF layout."""
    sheet_base = (
        f"{result.get('company_name', 'COMP')}_"
        f"{result.get('quarter', 'Q')}_"
        f"{result.get('year', 'Y')}"
    )
    ws = wb.create_sheet(_safe_unique_sheet_name(wb, sheet_base))

    company_name = result.get("company_name", "")
    company_code = result.get("company_code", "")
    quarter = result.get("quarter", "")
    periods = result.get("periods") or []
    year = result.get("year", "")
    year_info = result.get("year_info", "")
    sector = result.get("sector", "")
    industry_competitors = result.get("industry_competitors", "")
    gi_type = result.get("gi_companies_type", "")

    _write_nl18_header_rows(ws)
    _write_nl18_company_rows(
        ws,
        data=result["nl18_data"],
        company_name=company_name,
        company_code=company_code,
        quarter=quarter,
        periods=periods,
        year=year,
        year_info=year_info,
        sector=sector,
        industry_competitors=industry_competitors,
        gi_type=gi_type,
        start_row=4,
        fill=_DATA_FILL,
    )

    ws.freeze_panes = "A4"
    ws.sheet_view.showGridLines = False


def _append_nl18_validation_sheets(workbook_path, issues, stats=None):
    """Append three validation sheets to an existing workbook."""
    wb = openpyxl.load_workbook(workbook_path)

    for name in ("Validation_Summary", "Validation_Issues", "Validation_Details"):
        if name in wb.sheetnames:
            del wb[name]

    # Summary sheet
    ws_sum = wb.create_sheet(_safe_unique_sheet_name(wb, "Validation_Summary"))
    ws_sum.append(["NL-18 Validation Summary"])
    if stats:
        ws_sum.append(["Files processed:", stats.get("files_processed", "")])
        ws_sum.append(["Files succeeded:", stats.get("files_succeeded", "")])
        ws_sum.append(["Files failed:",    stats.get("files_failed", "")])
    ws_sum.append(["Total issues:", len(issues)])
    ws_sum.append(["FAIL count:", sum(1 for i in issues if i.get("severity") == "FAIL")])
    ws_sum.append(["WARN count:", sum(1 for i in issues if i.get("severity") == "WARN")])

    by_check = defaultdict(int)
    for iss in issues:
        by_check[iss.get("check_name") or "unknown"] += 1
    ws_sum.append([])
    ws_sum.append(["Check Name", "Count"])
    if by_check:
        for chk, cnt in sorted(by_check.items()):
            ws_sum.append([chk, cnt])
    else:
        ws_sum.append(["no_issues", 0])

    for r in ws_sum.iter_rows():
        for c in r:
            c.border = _BORDER
            c.alignment = _AL_L
            if c.row in (1, 8):
                c.font = _F_HDR
                c.fill = _HDR_FILL

    # Issues sheet
    ws_iss = wb.create_sheet(_safe_unique_sheet_name(wb, "Validation_Issues"))
    ws_iss.append(["Company", "Company_Key", "Severity", "Check", "Row", "Expected", "Actual", "Message", "Filename"])
    for issue in issues:
        fill = _FAIL_FILL if issue.get("severity") == "FAIL" else _WARN_FILL
        ws_iss.append([
            issue.get("company_name", ""),
            issue.get("company_key", ""),
            issue.get("severity", ""),
            issue.get("check_name", ""),
            f"P{issue.get('row_index')}" if isinstance(issue.get("row_index"), int) else issue.get("row_index", ""),
            issue.get("expected", ""),
            issue.get("actual", ""),
            issue.get("message", ""),
            issue.get("filename", ""),
        ])
        for c in ws_iss[ws_iss.max_row]:
            c.fill = fill
            c.border = _BORDER
            c.font = _F_DATA
    for c in ws_iss[1]:
        c.font = _F_HDR
        c.fill = _HDR_FILL
        c.border = _BORDER
        c.alignment = _AL_C

    # Details sheet: strict one-to-one issue rows
    ws_det = wb.create_sheet(_safe_unique_sheet_name(wb, "Validation_Details"))
    ws_det.append(["filename", "company_name", "company_key", "severity", "check_name", "row_index", "expected", "actual", "message"])
    if issues:
        for issue in issues:
            ws_det.append([
                issue.get("filename", ""),
                issue.get("company_name", ""),
                issue.get("company_key", ""),
                issue.get("severity", ""),
                issue.get("check_name", ""),
                issue.get("row_index", ""),
                issue.get("expected", ""),
                issue.get("actual", ""),
                issue.get("message", ""),
            ])
            fill = _FAIL_FILL if issue.get("severity") == "FAIL" else _WARN_FILL
            for c in ws_det[ws_det.max_row]:
                c.fill = fill
                c.border = _BORDER
                c.font = _F_DATA
    else:
        ws_det.append(["", "", "", "INFO", "no_issues", "", "", "", "No validation issues found"])
    for c in ws_det[1]:
        c.font = _F_HDR
        c.fill = _HDR_FILL
        c.border = _BORDER
        c.alignment = _AL_C

    wb.save(workbook_path)


# ── workbook builders ─────────────────────────────────────────────────────────
def build_consolidated_nl18_excel(results):
    """Build a consolidated multi-company workbook from a list of result dicts."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "NL18_Consolidated"

    _write_nl18_header_rows(ws)
    ws.freeze_panes = "A4"  # freeze header (3 rows)

    data_start = 4
    row_cursor = data_start

    for ri, result in enumerate(results):
        fill = _DATA_FILL if ri % 2 == 0 else _ALT_FILL
        _write_nl18_company_rows(
            ws,
            data          = result["nl18_data"],
            company_name  = result["company_name"],
            company_code  = result["company_code"],
            quarter       = result["quarter"],
            periods       = _resolve_periods_for_result(result),
            year          = result["year"],
            year_info     = result["year_info"],
            sector        = result["sector"],
            industry_competitors = result["industry_competitors"],
            gi_type       = result["gi_companies_type"],
            start_row     = row_cursor,
            fill          = fill,
        )
        row_cursor += len(_resolve_periods_for_result(result))

    # Verification sheets (one per company)
    for result in results:
        _write_nl18_verification_sheet_strict(wb, result)

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf


def build_single_nl18_excel(result):
    """Build a single-company workbook."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = f"NL18_{result.get('company_name', 'Company')}"

    _write_nl18_header_rows(ws)
    ws.freeze_panes = "A4"

    _write_nl18_company_rows(
        ws,
        data          = result["nl18_data"],
        company_name  = result["company_name"],
        company_code  = result["company_code"],
        quarter       = result["quarter"],
        periods       = _resolve_periods_for_result(result),
        year          = result["year"],
        year_info     = result["year_info"],
        sector        = result["sector"],
        industry_competitors = result["industry_competitors"],
        gi_type       = result["gi_companies_type"],
        start_row     = 4,
        fill          = _DATA_FILL,
    )
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf


def generate_nl18_manifest(input_folder, manifest_csv):
    """Phase-1 scan: write a CSV listing all PDFs and detected company keys."""
    pdf_files = sorted(
        glob.glob(os.path.join(input_folder, "**", "*.pdf"), recursive=True)
    )
    rows = []
    for fpath in pdf_files:
        fname = os.path.basename(fpath)
        try:
            with open(fpath, "rb") as f:
                pdf_bytes = f.read()
            ck = detect_company(fname, pdf_bytes, fpath)
        except Exception as e:
            ck = f"ERROR: {e}"
        rows.append({"filename": fname, "path": fpath, "company_key": ck})

    Path(manifest_csv).parent.mkdir(parents=True, exist_ok=True)
    with open(manifest_csv, "w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=["filename", "path", "company_key"])
        writer.writeheader()
        writer.writerows(rows)
    return len(rows)


def auto_save_file(buf, filename, output_folder):
    Path(output_folder).mkdir(parents=True, exist_ok=True)
    out_path = os.path.join(output_folder, filename)
    with open(out_path, "wb") as f:
        f.write(buf.read())
    return out_path


# ── full terminal end-to-end ──────────────────────────────────────────────────
def run_nl18_terminal_e2e(
    input_folder=None,
    output_folder=None,
    quarter=None,
    year=None,
    year_info=None,
    show_progress=True,
):
    input_folder  = input_folder  or PDF_INPUT_FOLDER
    output_folder = output_folder or AUTO_SAVE_OUTPUT_FOLDER
    Path(output_folder).mkdir(parents=True, exist_ok=True)

    pdf_files = sorted(
        glob.glob(os.path.join(input_folder, "**", "*.pdf"), recursive=True)
    )
    if show_progress:
        print(f"[NL18] Found {len(pdf_files)} PDFs in {input_folder}")

    run_quarter, run_year, run_year_info = _resolve_period_values(
        quarter=quarter, year=year, year_info=year_info,
        input_folder=input_folder, meta=None,
    )

    results, errors = [], []

    for fpath in pdf_files:
        fname = os.path.basename(fpath)
        try:
            with open(fpath, "rb") as f:
                pdf_bytes = f.read()

            company_key = detect_company(fname, pdf_bytes, fpath)
            meta = extract_nl18_meta(pdf_bytes, filename=fname, company_key=company_key)

            eff_quarter, eff_year, eff_year_info = _resolve_period_values(
                quarter  = quarter   if quarter   is not None else run_quarter,
                year     = year      if year      is not None else run_year,
                year_info= year_info if year_info is not None else run_year_info,
                input_folder = fpath,
                meta     = meta,
            )

            current_date, prev_date = _build_current_prev_dates(eff_quarter, eff_year)
            periods = _build_periods_for_company(
                eff_quarter, eff_year, company_key, current_date, prev_date
            )

            data = extract_nl18_from_pdf(
                pdf_bytes, [p["date"] for p in periods],
                company_key=company_key, filename=fname,
            )

            # Keep raw_rows snapshot before post-fixes
            data["raw_rows"] = [list(r) for r in data["rows"]]

            cname, ccode, sector, ind_comp, gi_type = get_company_meta(company_key)
            results.append({
                "filename":           fname,
                "company_key":        company_key,
                "company_name":       cname,
                "company_code":       ccode,
                "quarter":            eff_quarter,
                "year":               eff_year,
                "year_info":          eff_year_info,
                "current_date":       current_date,
                "prev_date":          prev_date,
                "periods":            periods,
                "sector":             sector,
                "industry_competitors": ind_comp,
                "gi_companies_type":  gi_type,
                "nl18_data":          data,
            })
            if show_progress:
                print(f"[NL18] Extracted: {fname} → {cname}")
        except Exception as e:
            errors.append(f"{fname} - {e}")
            if show_progress:
                print(f"[NL18] ERROR: {fname} - {e}")

    results = _coalesce_results_by_company(results)
    if show_progress:
        print(f"[NL18] Consolidated records: {len(results)}")

    # Build consolidated workbook
    consolidated_buf  = build_consolidated_nl18_excel(results)
    consolidated_name = f"NL18_Consolidated_{run_quarter}_{run_year}.xlsx"
    saved_path = auto_save_file(
        io.BytesIO(consolidated_buf.getvalue()), consolidated_name, output_folder
    )
    if show_progress:
        print(f"[NL18] Saved consolidated workbook: {saved_path}")

    # Validation
    issues = run_nl18_validations(results)
    report_csv = str(Path(saved_path).with_name("NL18_validation_report.csv"))
    write_nl18_validation_report_csv(issues, report_csv)
    _append_nl18_validation_sheets(saved_path, issues, stats={
        "files_processed": len(results),
        "files_succeeded": len(results),
        "files_failed":    len(errors),
    })
    if show_progress:
        print(f"[NL18] Validation issues: {len(issues)}, report: {report_csv}")

    # Individual ZIP
    zip_buf = io.BytesIO()
    with zipfile.ZipFile(zip_buf, "w", zipfile.ZIP_DEFLATED) as zf:
        for r in results:
            one = build_single_nl18_excel(r)
            zf.writestr(
                f"NL18_{r['company_name']}_{r['quarter']}_{r['year']}.xlsx",
                one.getvalue(),
            )
    zip_name  = f"NL18_Individual_{run_quarter}_{run_year}.zip"
    saved_zip = auto_save_file(io.BytesIO(zip_buf.getvalue()), zip_name, output_folder)
    if show_progress:
        print(f"[NL18] Saved individual workbook zip: {saved_zip}")
        print("[NL18] End-to-end run completed")

    return {
        "status":                  "OK",
        "input_folder":            input_folder,
        "output_folder":           output_folder,
        "quarter":                 run_quarter,
        "year":                    run_year,
        "files_scanned":           len(pdf_files),
        "companies_consolidated":  len(results),
        "validation_issue_count":  len(issues),
        "consolidated_workbook":   saved_path,
        "validation_report":       report_csv,
        "individual_zip":          saved_zip,
        "errors":                  errors,
    }


# ── CLI ────────────────────────────────────────────────────────────────────────
def cli_main():
    parser = argparse.ArgumentParser(description="NL-18 (Provisions) extractor.")
    sub    = parser.add_subparsers(dest="command")

    p_scan = sub.add_parser("scan", help="Phase 1: scan PDFs → manifest CSV")
    p_scan.add_argument("--input",    "-i", required=True)
    p_scan.add_argument("--manifest", "-m", required=True)

    p_run = sub.add_parser("run", help="Full end-to-end batch (scan + extract + save + zip)")
    p_run.add_argument("--input-folder",  default=PDF_INPUT_FOLDER)
    p_run.add_argument("--output-folder", default=AUTO_SAVE_OUTPUT_FOLDER)
    p_run.add_argument("--quarter")
    p_run.add_argument("--year", type=int)
    p_run.add_argument("--year-info")

    args = parser.parse_args()

    if args.command == "scan":
        count = generate_nl18_manifest(args.input, args.manifest)
        print(json.dumps({"status": "OK", "manifest": args.manifest, "files": count}, indent=2))
        return

    if args.command == "run":
        result = run_nl18_terminal_e2e(
            input_folder  = args.input_folder,
            output_folder = args.output_folder,
            quarter       = args.quarter,
            year          = args.year,
            year_info     = args.year_info,
            show_progress = True,
        )
        print(json.dumps(result, indent=2))
        return

    parser.print_help()


def main():
    print(json.dumps(run_nl18_terminal_e2e(show_progress=True), indent=2))


if __name__ == "__main__":
    import sys
    if len(sys.argv) > 1 and sys.argv[1] in {"scan", "run"}:
        cli_main()
    else:
        main()
