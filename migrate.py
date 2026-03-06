#!/usr/bin/env python3
"""
migrate.py — Migrate AI project ideas from Excel to JIRA Epics.

Usage:
    python migrate.py [--dry-run] [--limit N]
"""

import argparse
import csv
import logging
import os
import re
import sys
import time
from datetime import datetime
from pathlib import Path

import requests
from dotenv import load_dotenv
import openpyxl

import config

# ---------------------------------------------------------------------------
# Logging setup
# ---------------------------------------------------------------------------
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s  %(levelname)-8s  %(message)s",
    handlers=[
        logging.StreamHandler(sys.stdout),
        logging.FileHandler("migration.log", encoding="utf-8"),
    ],
)
log = logging.getLogger(__name__)


# ---------------------------------------------------------------------------
# CLI
# ---------------------------------------------------------------------------
def parse_args():
    parser = argparse.ArgumentParser(
        description="Migrate Excel rows to JIRA Epics."
    )
    parser.add_argument(
        "--dry-run",
        action="store_true",
        help="Print payloads without calling JIRA.",
    )
    parser.add_argument(
        "--limit",
        type=int,
        default=None,
        metavar="N",
        help="Stop after processing N eligible rows.",
    )
    return parser.parse_args()


# ---------------------------------------------------------------------------
# Environment / credentials
# ---------------------------------------------------------------------------
def load_env():
    load_dotenv()
    required = ["JIRA_URL", "JIRA_PROJECT", "JIRA_EMAIL", "JIRA_API_TOKEN"]
    env = {}
    missing = []
    for key in required:
        val = os.getenv(key, "").strip()
        if not val:
            missing.append(key)
        env[key] = val
    if missing:
        log.error("Missing required environment variables: %s", ", ".join(missing))
        log.error("Copy .env.example → .env and fill in real values.")
        sys.exit(1)
    env["JIRA_URL"] = env["JIRA_URL"].rstrip("/")
    return env


# ---------------------------------------------------------------------------
# Progress log (CSV resume file)
# ---------------------------------------------------------------------------
PROGRESS_FIELDNAMES = ["row_index", "jira_key", "status", "timestamp", "title"]


def load_progress_log(path: str) -> set:
    """Return set of row indices already successfully migrated."""
    done = set()
    p = Path(path)
    if not p.exists():
        return done
    with p.open(newline="", encoding="utf-8") as f:
        reader = csv.DictReader(f)
        for row in reader:
            if row.get("status") == "created":
                try:
                    done.add(int(row["row_index"]))
                except (ValueError, KeyError):
                    pass
    return done


def append_progress_log(path: str, row_index: int, jira_key: str, status: str, title: str):
    p = Path(path)
    write_header = not p.exists()
    with p.open("a", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=PROGRESS_FIELDNAMES)
        if write_header:
            writer.writeheader()
        writer.writerow({
            "row_index": row_index,
            "jira_key": jira_key,
            "status": status,
            "timestamp": datetime.utcnow().isoformat(),
            "title": title,
        })


# ---------------------------------------------------------------------------
# Excel reading
# ---------------------------------------------------------------------------
def col_letter_to_index(letter: str) -> int:
    """Convert column letter(s) like 'A' or 'AB' to 0-based index."""
    letter = letter.upper().strip()
    result = 0
    for ch in letter:
        result = result * 26 + (ord(ch) - ord("A") + 1)
    return result - 1


def read_excel(file: str, sheet: str):
    """
    Open the workbook and return (headers, rows).
    headers: list of strings (from HEADER_ROW)
    rows:    list of dicts, each with column headers as keys plus '__row_index__'
             (1-based Excel row number).
    """
    wb = openpyxl.load_workbook(file, data_only=True, read_only=True)
    if sheet not in wb.sheetnames:
        log.error("Sheet '%s' not found. Available: %s", sheet, wb.sheetnames)
        sys.exit(1)
    ws = wb[sheet]

    header_row_idx = config.HEADER_ROW  # 1-based
    data_start_idx = config.DATA_START_ROW  # 1-based

    headers = []
    rows = []

    for excel_row_num, row in enumerate(ws.iter_rows(values_only=True), start=1):
        if excel_row_num == header_row_idx:
            headers = [str(c).strip() if c is not None else f"__col{i}__"
                       for i, c in enumerate(row)]
            continue
        if excel_row_num < data_start_idx:
            continue
        row_dict = {"__row_index__": excel_row_num}
        for i, val in enumerate(row):
            if i < len(headers):
                row_dict[headers[i]] = val
        rows.append(row_dict)

    wb.close()
    return headers, rows


# ---------------------------------------------------------------------------
# Cell value helpers
# ---------------------------------------------------------------------------
def cell_to_str(value) -> str:
    """Safely convert any cell value to a clean string."""
    if value is None:
        return ""
    if isinstance(value, bool):
        return str(value)
    if isinstance(value, (int, float)):
        # Avoid '1.0' for whole numbers
        if isinstance(value, float) and value.is_integer():
            return str(int(value))
        return str(value)
    # datetime / date
    if hasattr(value, "isoformat"):
        return value.isoformat()
    return str(value).strip()


def split_labels(raw: str) -> list:
    """Split a comma/semicolon-separated string into a list of label strings.
    Spaces are replaced with underscores since JIRA labels cannot contain spaces."""
    parts = re.split(r"[,;]+", raw)
    return [p.strip().replace(" ", "_") for p in parts if p.strip()]


# ---------------------------------------------------------------------------
# ADF (Atlassian Document Format) builder
# ---------------------------------------------------------------------------
def adf_paragraph(text: str, bold: bool = False) -> dict:
    mark_list = [{"type": "strong"}] if bold else []
    content = [{"type": "text", "text": text}]
    if mark_list:
        content[0]["marks"] = mark_list
    return {"type": "paragraph", "content": content}


def build_adf_document(sections: list) -> dict:
    """
    Build an ADF document from a list of (heading, body) string pairs.
    Empty sections are omitted.
    """
    content = []
    for heading, body in sections:
        if not body.strip():
            continue
        content.append(adf_paragraph(heading, bold=True))
        content.append(adf_paragraph(body))
    if not content:
        content.append(adf_paragraph(""))
    return {"version": 1, "type": "doc", "content": content}


# ---------------------------------------------------------------------------
# JIRA payload builder
# ---------------------------------------------------------------------------
def build_jira_payload(row: dict, env: dict) -> dict:
    fields = {
        "project": {"key": env["JIRA_PROJECT"]},
        "issuetype": {"name": config.ISSUE_TYPE},
    }

    # --- Summary (required) -------------------------------------------------
    parts = [cell_to_str(row.get(col, "")) for col in config.SUMMARY_COLUMNS]
    summary = " - ".join(p for p in parts if p) or f"Row {row['__row_index__']} (no title)"
    summary = " ".join(summary.splitlines())  # collapse newlines
    summary = summary[:255]
    fields["summary"] = summary

    # Epic Name is mandatory for Epic issue type in JIRA Cloud
    fields["customfield_10011"] = summary

    # --- Description (ADF) --------------------------------------------------
    desc_sections = []
    for col, label in config.DESCRIPTION_SECTIONS:
        body = cell_to_str(row.get(col, ""))
        desc_sections.append((label, body))
    fields["description"] = build_adf_document(desc_sections)

    # --- Other mapped fields ------------------------------------------------
    for col, field_id in config.FIELD_MAP.items():
        if field_id is None:
            continue  # skip
        raw = cell_to_str(row.get(col, ""))
        if not raw:
            continue
        # Normalise Shortlist values
        if field_id == "customfield_10822":   # Shortlist
            mapped = config.map_shortlist_value(raw)
            fields.setdefault(field_id, []).append(mapped)
            continue  # skip the generic label/select/plain path

        if field_id in config.LABEL_FIELD_IDS:
            fields.setdefault(field_id, []).extend(split_labels(raw))
        elif field_id in config.SELECT_FIELD_IDS:
            value = config.map_cluster_value(raw) if field_id == "customfield_10405" else raw.strip()
            fields[field_id] = {"value": value}
        else:
            fields[field_id] = raw

    return {"fields": fields}


# ---------------------------------------------------------------------------
# JIRA API call
# ---------------------------------------------------------------------------
def create_jira_issue(payload: dict, env: dict) -> str:
    """POST to JIRA REST API v3 and return the created issue key."""
    url = f"{env['JIRA_URL']}/rest/api/3/issue"
    auth = (env["JIRA_EMAIL"], env["JIRA_API_TOKEN"])
    headers = {"Content-Type": "application/json", "Accept": "application/json"}

    resp = requests.post(url, json=payload, auth=auth, headers=headers, timeout=30)

    if resp.status_code in (200, 201):
        return resp.json()["key"]

    log.error(
        "JIRA API error %s: %s",
        resp.status_code,
        resp.text[:500],
    )
    raise RuntimeError(f"JIRA returned HTTP {resp.status_code}")


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------
def main():
    args = parse_args()
    env = load_env()

    log.info("=" * 60)
    log.info("Excel → JIRA Epic Migration")
    log.info("Dry-run: %s | Limit: %s", args.dry_run, args.limit or "none")
    log.info("=" * 60)

    # Load resume log
    done_indices = load_progress_log(config.PROGRESS_LOG)
    log.info("Rows already in progress log (created): %d", len(done_indices))

    # Read Excel
    headers, rows = read_excel(config.EXCEL_FILE, config.SHEET_NAME)
    log.info("Excel rows read: %d", len(rows))

    # Determine JIRA Key column index for skip check
    jira_key_col_idx = col_letter_to_index(config.JIRA_KEY_COLUMN)
    # Also resolve column header name for the JIRA key column if present
    jira_key_col_name = headers[jira_key_col_idx] if jira_key_col_idx < len(headers) else None

    count_skipped_excel = 0
    count_skipped_log = 0
    count_skipped_shortlist = 0
    count_created = 0
    count_failed = 0
    processed = 0

    for row in rows:
        row_idx = row["__row_index__"]

        # --- Skip layer 1: non-empty JIRA Key cell in Excel -----------------
        jira_key_cell = ""
        if jira_key_col_name and jira_key_col_name in row:
            jira_key_cell = cell_to_str(row[jira_key_col_name])
        elif jira_key_col_idx < len(headers):
            # fallback: access by positional key if header name differs
            jira_key_cell = cell_to_str(row.get(headers[jira_key_col_idx], ""))

        if jira_key_cell:
            count_skipped_excel += 1
            continue

        # --- Skip layer 2: already in progress log --------------------------
        if row_idx in done_indices:
            count_skipped_log += 1
            continue

        # --- Skip layer 3: Shortlist == "Remove" ----------------------------
        shortlist_val = cell_to_str(row.get(config.SHORTLIST_COLUMN, ""))
        if shortlist_val.strip() == config.SHORTLIST_SKIP_VALUE:
            count_skipped_shortlist += 1
            continue

        # --- Check limit ----------------------------------------------------
        if args.limit is not None and processed >= args.limit:
            break

        # --- Build payload --------------------------------------------------
        payload = build_jira_payload(row, env)
        title = payload["fields"].get("summary", "")

        if args.dry_run:
            import json
            log.info(
                "[DRY-RUN] Row %d | %s\n%s",
                row_idx,
                title,
                json.dumps(payload, indent=2, ensure_ascii=False),
            )
            count_created += 1  # count as "would create"
            processed += 1
            continue

        # --- Live call ------------------------------------------------------
        try:
            jira_key = create_jira_issue(payload, env)
            log.info("Row %d → %s | %s", row_idx, jira_key, title)
            append_progress_log(config.PROGRESS_LOG, row_idx, jira_key, "created", title)
            count_created += 1
        except Exception as exc:
            log.error("Row %d FAILED: %s | %s", row_idx, exc, title)
            append_progress_log(config.PROGRESS_LOG, row_idx, "", "failed", title)
            count_failed += 1

        processed += 1
        time.sleep(config.SECONDS_BETWEEN_CALLS)

    # --- Summary ------------------------------------------------------------
    mode = "DRY-RUN" if args.dry_run else "LIVE"
    log.info("=" * 60)
    log.info(
        "[%s] Done — created: %d | failed: %d | skipped(excel): %d | skipped(log): %d | skipped(shortlist): %d",
        mode,
        count_created,
        count_failed,
        count_skipped_excel,
        count_skipped_log,
        count_skipped_shortlist,
    )
    log.info("=" * 60)


if __name__ == "__main__":
    main()
