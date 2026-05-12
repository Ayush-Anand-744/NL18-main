"""
pipeline.py — Config-driven NL-18 Provisions extraction pipeline.

Usage:
  python3 pipeline.py                          # incremental (default)
  python3 pipeline.py --force                  # re-extract everything
  python3 pipeline.py --force-company bgil sbi
  python3 pipeline.py --quarter Q1 Q3          # override config quarters
  python3 pipeline.py --dry-run                # show what would run, don't extract
  python3 pipeline.py --skip-consolidated      # ignore consolidated PDFs this run
"""

import argparse
import hashlib
import io
import json
import logging
import os
import sys
import zipfile
import yaml
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import nl18_extractor as _nl18

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s | %(levelname)-5s | %(message)s",
    datefmt="%Y-%m-%d %H:%M:%S",
)
logger = logging.getLogger(__name__)

CONFIG_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), "extraction_config.yaml")


# ---------------------------------------------------------------------------
# Scan result dataclass
# ---------------------------------------------------------------------------

@dataclass
class ScanResult:
    pdf_path:    str
    fname:       str
    company_key: str
    quarter:     str
    fiscal_year: str
    year:        int
    source_type: str   # "direct" or "consolidated"
    file_hash:   str


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

def _file_hash(path: str) -> str:
    h = hashlib.md5()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


def _resolve_quarters(quarters_config) -> List[str]:
    if quarters_config in ("all", ["all"]):
        return ["Q1", "Q2", "Q3", "Q4"]
    if isinstance(quarters_config, list):
        return [str(q).strip().upper() for q in quarters_config]
    return ["Q1", "Q2", "Q3", "Q4"]


def _extract_year(fy_str: str) -> int:
    """Best-effort: extract a 4-digit base year from the fiscal year string."""
    import re
    m = re.search(r"(20\d{2})", str(fy_str))
    return int(m.group(1)) if m else datetime.now().year


# ---------------------------------------------------------------------------
# Config
# ---------------------------------------------------------------------------

def load_config(config_path: str) -> dict:
    if not os.path.exists(config_path):
        raise FileNotFoundError(
            f"Config file not found: {config_path}\n"
            f"Expected at: {config_path}"
        )
    with open(config_path, "r", encoding="utf-8") as f:
        return yaml.safe_load(f) or {}


def validate_config(config: dict) -> None:
    if not str(config.get("base_path", "")).strip():
        raise ValueError(
            "base_path is not set in extraction_config.yaml\n"
            "Set it to the folder containing your FY* subfolders."
        )
    if not str(config.get("master_sheet_path", "")).strip():
        raise ValueError(
            "master_sheet_path is not set in extraction_config.yaml\n"
            "Set it to the full path of the output Excel file."
        )
    if not str(config.get("processed_log_path", "")).strip():
        raise ValueError(
            "processed_log_path is not set in extraction_config.yaml\n"
            "Set it to the full path of the processed log JSON file."
        )


# ---------------------------------------------------------------------------
# Processed-log (incremental extraction)
# ---------------------------------------------------------------------------

def _load_processed_log(log_path: str) -> dict:
    if not os.path.exists(log_path):
        return {}
    try:
        with open(log_path, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return {}


def _save_processed_log(log_path: str, log: dict) -> None:
    Path(log_path).parent.mkdir(parents=True, exist_ok=True)
    with open(log_path, "w", encoding="utf-8") as f:
        json.dump(log, f, indent=2)


# ---------------------------------------------------------------------------
# Folder scan
# ---------------------------------------------------------------------------

def scan(config: Dict[str, Any]) -> Tuple[List[ScanResult], List[str], List[str]]:
    base_path    = str(config.get("base_path", "")).strip()
    fiscal_years = config.get("fiscal_years", [])
    quarters     = _resolve_quarters(config.get("quarters", "all"))

    if not base_path:
        raise ValueError("base_path is not set in extraction_config.yaml")
    if not os.path.exists(base_path):
        raise FileNotFoundError(f"base_path does not exist: {base_path}")

    results:     List[ScanResult] = []
    unrecognized: List[str]       = []
    redundant:    List[str]       = []

    for fy in fiscal_years:
        fy_path = os.path.join(base_path, str(fy))
        if not os.path.isdir(fy_path):
            logger.warning(f"Fiscal year folder not found, skipping: {fy_path}")
            continue

        year = _extract_year(str(fy))

        for quarter in quarters:
            q_path = os.path.join(fy_path, quarter)
            if not os.path.isdir(q_path):
                continue

            direct_companies: set = set()

            # ── NL-18 / NL18 individual subfolder ──────────────────────────
            for direct_name in ("NL-18", "NL18"):
                direct_path = os.path.join(q_path, direct_name)
                if not os.path.isdir(direct_path):
                    continue
                for fname in sorted(os.listdir(direct_path)):
                    if not fname.lower().endswith(".pdf"):
                        continue
                    company_key = _nl18.detect_company_from_filename(fname)
                    if company_key:
                        pdf_path = os.path.abspath(os.path.join(direct_path, fname))
                        results.append(ScanResult(
                            pdf_path=pdf_path,
                            fname=fname,
                            company_key=company_key,
                            quarter=quarter,
                            fiscal_year=str(fy),
                            year=year,
                            source_type="direct",
                            file_hash=_file_hash(pdf_path),
                        ))
                        direct_companies.add(company_key)
                    else:
                        unrecognized.append(
                            os.path.abspath(os.path.join(direct_path, fname))
                        )

            # ── Consolidated subfolder ──────────────────────────────────────
            if config.get("consolidated_mode", "dynamic") != "skip":
                for cons_name in ("NL-18_Consolidated", "NL18_Consolidated"):
                    cons_path = os.path.join(q_path, cons_name)
                    if not os.path.isdir(cons_path):
                        continue
                    for fname in sorted(os.listdir(cons_path)):
                        if not fname.lower().endswith(".pdf"):
                            continue
                        company_key = _nl18.detect_company_from_filename(fname)
                        if company_key is None:
                            unrecognized.append(
                                os.path.abspath(os.path.join(cons_path, fname))
                            )
                            continue
                        if company_key in direct_companies:
                            redundant.append(
                                os.path.abspath(os.path.join(cons_path, fname))
                            )
                            continue
                        pdf_path = os.path.abspath(os.path.join(cons_path, fname))
                        results.append(ScanResult(
                            pdf_path=pdf_path,
                            fname=fname,
                            company_key=company_key,
                            quarter=quarter,
                            fiscal_year=str(fy),
                            year=year,
                            source_type="consolidated",
                            file_hash=_file_hash(pdf_path),
                        ))

    logger.info(
        f"Scan complete: {len(results)} detected, "
        f"{len(unrecognized)} unrecognized, {len(redundant)} redundant"
    )
    return results, unrecognized, redundant


# ---------------------------------------------------------------------------
# Filter to-process list
# ---------------------------------------------------------------------------

def filter_unprocessed(
    scan_results: List[ScanResult],
    log: dict,
    force: bool = False,
    force_company: Optional[List[str]] = None,
) -> List[ScanResult]:
    if force:
        return list(scan_results)

    out = []
    for r in scan_results:
        if force_company:
            if r.company_key in force_company:
                out.append(r)
            continue
        entry = log.get(r.company_key)
        already_done = (
            entry
            and entry.get("status") in ("success", "partial")
            and entry.get("quarter") == r.quarter
            and entry.get("year") == r.year
        )
        if not already_done:
            out.append(r)

    return out


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------

def main():
    parser = argparse.ArgumentParser(description="NL-18 Config-Driven Extraction Pipeline")
    parser.add_argument("--force", action="store_true",
                        help="Re-extract all files regardless of processed log")
    parser.add_argument("--force-company", nargs="+", default=None,
                        help="Re-extract only these company keys across all quarters")
    parser.add_argument("--quarter", nargs="+", default=None,
                        help="Override config quarters e.g. --quarter Q1 Q3")
    parser.add_argument("--dry-run", action="store_true",
                        help="Show what would be extracted without running")
    parser.add_argument("--skip-consolidated", action="store_true",
                        help="Ignore consolidated PDFs this run")
    parser.add_argument("--config", type=str, default=CONFIG_PATH,
                        help="Path to config file (default: extraction_config.yaml)")
    args = parser.parse_args()

    # --- Load and validate config ---
    try:
        config = load_config(args.config)
        logger.info(f"Using config from {args.config}")
        logger.info(f"base_path = {config.get('base_path')}")
        validate_config(config)
    except (FileNotFoundError, ValueError) as e:
        logger.error(str(e))
        sys.exit(1)

    # Apply CLI overrides
    if args.quarter:
        config["quarters"] = args.quarter
    if args.skip_consolidated:
        config["consolidated_mode"] = "skip"

    force_company = None
    if args.force_company:
        force_company = [
            _nl18._canonical_company_key(k)
            for k in args.force_company
            if _nl18._canonical_company_key(k)
        ]

    # --- Scan for PDFs ---
    logger.info("Scanning folder structure...")
    try:
        scan_results, unrecognized, redundant = scan(config)
    except (FileNotFoundError, ValueError) as e:
        logger.error(str(e))
        sys.exit(1)

    if not scan_results:
        logger.info("No PDFs found matching the config. Check base_path and fiscal_years.")
        sys.exit(0)

    # --- Filter to unprocessed ---
    log_path = config["processed_log_path"]
    log = _load_processed_log(log_path)
    to_process = filter_unprocessed(
        scan_results, log,
        force=args.force,
        force_company=force_company,
    )

    if not to_process:
        logger.info("All files are up-to-date. Nothing to extract.")
        logger.info("Use --force to re-extract everything.")
        sys.exit(0)

    # --- Dry run ---
    if args.dry_run:
        ind = [r for r in to_process if r.source_type == "direct"]
        con = [r for r in to_process if r.source_type == "consolidated"]

        print("\n" + "=" * 60)
        print("DRY RUN — Summary of files to be processed:")
        print("=" * 60)

        print(f"\nINDIVIDUAL ({len(ind)} files):")
        for r in sorted(ind, key=lambda x: x.company_key):
            name, *_ = _nl18.get_company_meta(r.company_key)
            print(f"  - {(name or r.company_key):30s}  [{r.quarter}]  {r.fiscal_year}")

        print(f"\nCONSOLIDATED ({len(con)} files):")
        for r in sorted(con, key=lambda x: x.company_key):
            name, *_ = _nl18.get_company_meta(r.company_key)
            print(f"  - {(name or r.company_key):30s}  [{r.quarter}]  {r.fiscal_year}")

        if unrecognized:
            print(f"\nUNDETECTED FILES ({len(unrecognized)}):")
            for path in sorted(unrecognized):
                print(f"  [!] {os.path.basename(path)}  ({path})")

        if redundant:
            print(f"\nREDUNDANT CONSOLIDATED FILES (SKIPPED) ({len(redundant)}):")
            for path in sorted(redundant):
                print(f"  [-] {os.path.basename(path)}  (Direct file already exists)")

        print(f"\nTotal files to process: {len(to_process)}")
        print("=" * 60)
        sys.exit(0)

    # --- Extract ---
    master_path = config["master_sheet_path"]
    succeeded = 0
    failed = 0
    failed_files = []
    new_results = []

    for result in to_process:
        logger.info(
            f"Extracting [{result.source_type}] {result.company_key} "
            f"{result.fiscal_year} {result.quarter}"
        )
        try:
            with open(result.pdf_path, "rb") as f:
                pdf_bytes = f.read()

            meta = _nl18.extract_nl18_meta(
                pdf_bytes, filename=result.fname, company_key=result.company_key
            )

            eff_quarter  = result.quarter
            eff_year     = result.year
            eff_year_info = "Current Year"

            current_date, prev_date = _nl18._build_current_prev_dates(eff_quarter, eff_year)
            periods = _nl18._build_periods_for_company(
                eff_quarter, eff_year, result.company_key, current_date, prev_date
            )

            data = _nl18.extract_nl18_from_pdf(
                pdf_bytes,
                [p["date"] for p in periods],
                company_key=result.company_key,
                filename=result.fname,
            )
            data["raw_rows"] = [list(r) for r in data.get("rows", [])]

            cname, ccode, sector, ind_comp, gi_type = _nl18.get_company_meta(result.company_key)

            record = {
                "filename":             result.fname,
                "company_key":          result.company_key,
                "company_name":         cname,
                "company_code":         ccode,
                "quarter":              eff_quarter,
                "year":                 eff_year,
                "year_info":            eff_year_info,
                "current_date":         current_date,
                "prev_date":            prev_date,
                "periods":              periods,
                "sector":               sector,
                "industry_competitors": ind_comp,
                "gi_companies_type":    gi_type,
                "nl18_data":            data,
            }
            new_results.append(record)

            filled = sum(
                1 for row in data.get("rows", [])
                if any(v is not None for v in row[1:])
            )
            status = "success" if filled >= 3 else "partial" if filled > 0 else "failed"

            log[result.company_key] = {
                "filename":     result.fname,
                "status":       status,
                "extracted_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                "quarter":      eff_quarter,
                "year":         eff_year,
                "company_name": cname,
                "company_code": ccode,
            }
            _save_processed_log(log_path, log)

            succeeded += 1
            logger.info(f"  Done: {result.company_key} ({filled} rows filled, {status})")

        except Exception as e:
            logger.error(f"  Failed: {result.company_key} — {e}", exc_info=True)
            failed += 1
            failed_files.append((result.pdf_path, str(e)))

    # --- Coalesce + Write output ---
    if new_results:
        new_results = _nl18._coalesce_results_by_company(new_results)

        Path(master_path).parent.mkdir(parents=True, exist_ok=True)

        logger.info(f"Writing master workbook to {master_path}")
        consolidated_buf = _nl18.build_consolidated_nl18_excel(new_results)
        with open(master_path, "wb") as f:
            f.write(consolidated_buf.getvalue())
        logger.info(f"Saved: {master_path}")

        # Validation
        issues = _nl18.run_nl18_validations(new_results)
        report_path = str(Path(master_path).with_name("NL18_validation_report.csv"))
        _nl18.write_nl18_validation_report_csv(issues, report_path)
        _nl18._append_nl18_validation_sheets(master_path, issues, stats={
            "files_processed": succeeded + failed,
            "files_succeeded": succeeded,
            "files_failed":    failed,
        })
        logger.info(f"Validation issues: {len(issues)}")

        # Individual workbooks ZIP
        zip_path = str(Path(master_path).with_name("NL18_Individual.zip"))
        with zipfile.ZipFile(zip_path, "w", zipfile.ZIP_DEFLATED) as zf:
            for r in new_results:
                one = _nl18.build_single_nl18_excel(r)
                zf.writestr(
                    f"NL18_{r['company_name']}_{r['quarter']}_{r['year']}.xlsx",
                    one.getvalue(),
                )
        logger.info(f"Individual workbooks zip: {zip_path}")

    # --- Summary ---
    logger.info("=" * 60)
    logger.info("Pipeline complete.")
    logger.info(f"  Succeeded: {succeeded}")
    logger.info(f"  Failed:    {failed}")
    if failed_files:
        logger.info("  Failed files:")
        for path, reason in failed_files:
            logger.info(f"    {path} — {reason}")


if __name__ == "__main__":
    main()
