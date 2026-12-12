#!/usr/bin/env python3


import os
import re
import sys
import csv
import io
import json
import math
import shutil
import argparse
import threading
import subprocess
import traceback
from pathlib import Path
from datetime import datetime

import pandas as pd
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.comments import Comment
from openpyxl.utils import get_column_letter

try:
    from tkinterdnd2 import DND_FILES, TkinterDnD
    DND_AVAILABLE = True
except Exception:
    DND_AVAILABLE = False
    TkinterDnD = None


# ============================================================
# DEFAULT CONFIGURATION & CONSTANTS
# ============================================================

APP_NAME = "Daily Synopsis"
APP_SUBTITLE = "Automated SOC CSV Aggregation, Validation & Excel Reporting"
WORKSPACE_FOLDER_NAME = "Daily_Synopsis_Data"

DEFAULT_CONFIG = {
    "primary_log_sources": [],
    "archive_csv": False,
    "retention_days": 0,
    "open_statuses": [
        "active", "open", "new", "pending", "in progress"
    ],
    "closed_statuses": [
        "closed", "resolved", "done"
    ],
    "allow_dynamic_sources": True
}

REQUIRED_COLUMNS = [
    "ID", "Name", "Status", "Closure Comments", "Log Source"
]

OUTPUT_COLUMNS = [
    "Incident Name",
    "Alert Count",
    "Open",
    "Close",
    "ACTIVE SOAR ID",
    "CLOSED SOAR ID",
    "CLOSURE COMMENTS"
]

SUMMARY_COLUMNS = [
    "Log Source",
    "Worksheet Tab",
    "Source Type",
    "Unique Incident Types",
    "Total Alerts",
    "Open",
    "Closed",
    "Unknown Status"
]

CSV_PREFIX = "Daily_Synopsis_Input"
EXCEL_PREFIX = "Daily_Synopsis_Report"

CSV_DIR_NAME = "CSVs"
EXCEL_DIR_NAME = "Excels"
HISTORY_FILE = "run_history.csv"
CONFIG_FILE = "config.json"

TIME_FORMAT = "%Y-%m-%d_%H-%M-%S"
FORMULA_PREFIXES = ("=", "+", "-", "@", "\t", "\r")


# ============================================================
# REUSABLE OPENPYXL STYLES (INSTANTIATED ONCE FOR PERFORMANCE)
# ============================================================

FONT_HEADER = Font(name="Calibri", size=11, bold=True, color="1B365D")
FONT_DATA = Font(name="Calibri", size=10, bold=False, color="111827")
FONT_TOTAL = Font(name="Calibri", size=10, bold=True, color="1B365D")

FILL_HEADER = PatternFill("solid", fgColor="D9E1F2")
FILL_ISSUE = PatternFill("solid", fgColor="FCE4D6")
FILL_TOTAL = PatternFill("solid", fgColor="F2F4F8")

THIN_SIDE = Side(style="thin", color="BFBFBF")
DOUBLE_BOTTOM = Side(style="double", color="1B365D")
TOP_THIN = Side(style="thin", color="1B365D")

BORDER_DATA = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)
BORDER_HEADER = Border(left=THIN_SIDE, right=THIN_SIDE, top=TOP_THIN, bottom=TOP_THIN)
BORDER_TOTAL = Border(left=THIN_SIDE, right=THIN_SIDE, top=TOP_THIN, bottom=DOUBLE_BOTTOM)

ALIGN_HEADER = Alignment(horizontal="center", vertical="center", wrap_text=True)
ALIGN_CENTER = Alignment(horizontal="center", vertical="top", wrap_text=True)
ALIGN_LEFT = Alignment(horizontal="left", vertical="top", wrap_text=True)
ALIGN_TOTAL_LABEL = Alignment(horizontal="left", vertical="center")
ALIGN_TOTAL_NUM = Alignment(horizontal="center", vertical="center")

COLUMN_WIDTHS = [48, 14, 11, 11, 42, 42, 70]
SUMMARY_WIDTHS = [38, 32, 16, 22, 15, 12, 12, 16]


# ============================================================
# WORKSPACE & CONFIG MANAGEMENT
# ============================================================

WORKSPACE = None

def application_directory():
    p = Path(sys.executable if getattr(sys, 'frozen', False) else __file__).resolve()
    if sys.platform == 'darwin' and getattr(sys, 'frozen', False):
        for parent in p.parents:
            if parent.suffix == '.app':
                return parent.parent
    return p.parent

def guarded(path, root=None):
    root = Path(root if root is not None else WORKSPACE)
    p = Path(os.path.abspath(path))
    if not p.is_relative_to(root):
        raise PermissionError('Path outside authorized workspace')
    for part in (p, *p.parents):
        if part.is_symlink() or (hasattr(part, 'is_junction') and part.is_junction()):
            raise PermissionError('Linked paths are not allowed')
        if part == root: break
    if not p.resolve().is_relative_to(root):
        raise PermissionError('Path outside authorized workspace')
    if p.is_file() and p.stat().st_nlink > 1:
        raise PermissionError('Hard-linked files are not allowed')
    return p

def authorize_workspace(path):
    global WORKSPACE
    p = Path(path).expanduser().absolute()
    if str(p).startswith(('\\\\', '//')):
        raise PermissionError('Network share paths are not allowed')
    if p.resolve() != p or p.is_symlink():
        raise PermissionError('Select a direct, non-linked workspace path')
    if any(any(x in part.casefold() for x in ('onedrive','dropbox','icloud','google drive','cloudstorage')) for part in p.parts):
        raise PermissionError('Known cloud-sync folder names are not allowed')
    if p == Path(p.anchor) or p == Path.home():
        raise PermissionError('Select a dedicated workspace folder')
    p.mkdir(parents=True, exist_ok=True)
    WORKSPACE = p
    return p

def get_workspace_dir():
    if WORKSPACE is None:
        raise PermissionError('Workspace authorization required')
    return guarded(WORKSPACE)

def workspace_files(folder, pattern):
    return [guarded(p) for p in guarded(folder).glob(pattern) if not p.is_symlink() and p.is_file() and p.stat().st_nlink == 1 and p.resolve().is_relative_to(WORKSPACE)]

def purge_expired(paths):
    days = paths['config']['retention_days']
    if not days: return 0
    import time
    cutoff = time.time() - days * 86400
    count = 0
    for folder, pattern in ((paths['csv_dir'], CSV_PREFIX+'*.csv'), (paths['excel_dir'], EXCEL_PREFIX+'*.xlsx')):
        for p in workspace_files(folder, pattern):
            if p.stat().st_mtime < cutoff:
                guarded(p).unlink(); count += 1
    return count

def load_or_create_config(config_path: Path) -> dict:
    """Load editable settings from config.json, creating defaults if missing/corrupt."""
    config = json.loads(json.dumps(DEFAULT_CONFIG))

    if config_path.exists():
        try:
            with config_path.open("r", encoding="utf-8") as f:
                user_cfg = json.load(f)
            if isinstance(user_cfg.get("primary_log_sources"), list):
                config["primary_log_sources"] = [
                    str(x).strip() for x in user_cfg["primary_log_sources"] if str(x).strip()
                ]
            if isinstance(user_cfg.get("open_statuses"), list):
                config["open_statuses"] = [
                    str(x).strip().casefold() for x in user_cfg["open_statuses"] if str(x).strip()
                ]
            if isinstance(user_cfg.get("closed_statuses"), list):
                config["closed_statuses"] = [
                    str(x).strip().casefold() for x in user_cfg["closed_statuses"] if str(x).strip()
                ]
            if isinstance(user_cfg.get("allow_dynamic_sources"), bool):
                config["allow_dynamic_sources"] = user_cfg["allow_dynamic_sources"]
            for key in ("archive_csv", "retention_days"):
                value = user_cfg.get(key, config[key])
                if type(value) is type(config[key]) and (key != "retention_days" or 0 <= value <= 3650): config[key] = value
            if set(config["open_statuses"]) & set(config["closed_statuses"]): raise ValueError("Overlapping status mappings")
            return config
        except Exception:
            raise ValueError("Invalid configuration; repair config.json before continuing") from None

    try:
        with config_path.open("w", encoding="utf-8") as f:
            json.dump(config, f, indent=4)
    except Exception:
        pass

    return config


def ensure_workspace_structure() -> dict:
    """Create all required folders, config.json, and run_history.csv if missing."""
    root = get_workspace_dir()
    csv_dir = root / CSV_DIR_NAME
    excel_dir = root / EXCEL_DIR_NAME
    history_file = root / HISTORY_FILE
    config_file = root / CONFIG_FILE

    for p in (csv_dir, excel_dir, history_file, config_file, root/"preferences.json", root/"logs", root/"config_backups", root/"logs"/"application.log"):
        guarded(p)
    csv_dir.mkdir(parents=True, exist_ok=True)
    excel_dir.mkdir(parents=True, exist_ok=True)

    config = load_or_create_config(config_file)

    if not history_file.exists():
        try:
            with history_file.open("w", newline="", encoding="utf-8-sig") as f:
                writer = csv.writer(f)
                writer.writerow([
                    "Timestamp",
                    "Original CSV",
                    "Archived CSV",
                    "Excel Report",
                    "Total Records",
                    "Processed Records",
                    "Reconciled",
                    "Notes"
                ])
        except Exception:
            pass

    return {
        "root": root,
        "csv_dir": csv_dir,
        "excel_dir": excel_dir,
        "history_file": history_file,
        "config_file": config_file,
        "config": config
    }


def unique_path(folder: Path, stem: str, extension: str) -> Path:
    path = folder / f"{stem}{extension}"
    counter = 1
    while path.exists():
        path = folder / f"{stem}_{counter}{extension}"
        counter += 1
    return guarded(path)


def sanitize_sheet_name(raw_name: str, existing_names: set) -> str:
    """Enforce Excel's 31-character limit and forbidden characters."""
    cleaned = re.sub(r'[\\/*?:\[\]]', "_", raw_name).strip() or "Unmapped_Source"
    base = cleaned[:31]
    candidate = base
    counter = 1

    while candidate.casefold() in {n.casefold() for n in existing_names}:
        suffix = f"_{counter}"
        candidate = f"{base[:31 - len(suffix)]}{suffix}"
        counter += 1

    return candidate


def clean_text(value) -> str:
    if pd.isna(value):
        return ""
    return str(value).strip()


def safe_excel_text(value: str) -> str:
    """Prevent CSV/Excel formula injection on untrusted text fields."""
    if value and (value.startswith(FORMULA_PREFIXES) or value.lstrip().startswith(FORMULA_PREFIXES)):
        return f"'{value}"
    return value


def classify_status(value, open_set: set, closed_set: set) -> str:
    status = clean_text(value).casefold()
    if status in open_set:
        return "open"
    if status in closed_set:
        return "closed"
    return "unknown"


# ============================================================
# CSV VALIDATION & READING
# ============================================================

def read_csv_file(path: Path, open_set: set, closed_set: set) -> pd.DataFrame:
    if not path.exists() or path.stat().st_size == 0:
        raise ValueError("The selected CSV file is empty (0 bytes).")

    # Guard against binary files (e.g., an .xlsx file renamed to .csv)
    with path.open("rb") as f:
        sample = f.read(4096)
        if b"\x00" in sample:
            raise ValueError(
                "Invalid CSV format: binary bytes detected.\n"
                "Ensure the file is a true comma-separated text file (.csv) and not a renamed Excel workbook."
            )

    df = None
    last_error = None

    for enc in ("utf-8-sig", "utf-8", "cp1252", "latin-1"):
        try:
            df = pd.read_csv(path, dtype=str, keep_default_na=False, encoding=enc)
            break
        except UnicodeDecodeError as exc:
            last_error = exc
        except pd.errors.EmptyDataError:
            raise ValueError("The CSV file contains no readable rows or headers.")

    if df is None:
        raise ValueError(f"Unable to decode CSV encoding: {last_error}")

    df.columns = [str(c).strip() for c in df.columns]

    missing = [col for col in REQUIRED_COLUMNS if col not in df.columns]
    if missing:
        raise ValueError("Missing required columns:\n- " + "\n- ".join(missing))

    if df.empty:
        raise ValueError("The CSV has valid headers, but 0 incident records.")

    df = df[REQUIRED_COLUMNS].copy()
    df["_id"] = df["ID"].map(clean_text)
    df["_source"] = df["Log Source"].map(clean_text)
    df["_name"] = df["Name"].map(clean_text)
    df["_class"] = df["Status"].map(lambda v: classify_status(v, open_set, closed_set))

    return df


# ============================================================
# EXCEL REPORT GENERATION
# ============================================================

def apply_header_style(ws, widths: list):
    for cell in ws[1]:
        cell.font = FONT_HEADER
        cell.fill = FILL_HEADER
        cell.border = BORDER_HEADER
        cell.alignment = ALIGN_HEADER
    ws.row_dimensions[1].height = 32

    for col_idx, width in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(col_idx)].width = width


def generate_excel(df: pd.DataFrame, output_path: Path, config: dict, progress=lambda *a: None, cancel=None):
    primary_sources = config["primary_log_sources"]
    allow_dynamic = config["allow_dynamic_sources"]

    present_sources = set(df["_source"].unique())
    unmapped = sorted(s for s in present_sources if s not in primary_sources)

    if unmapped and not allow_dynamic:
        details = [
            f"{source or '(blank Log Source)'}: {(df['_source'] == source).sum()} records"
            for source in unmapped
        ]
        raise ValueError("Unmapped Log Sources detected:\n\n" + "\n".join(details))

    target_sources = list(primary_sources) + unmapped

    wb = Workbook()
    summary_ws = wb.active
    summary_ws.title = "Executive_Summary"
    summary_ws.append(SUMMARY_COLUMNS)

    wb.properties.title = "Daily Synopsis Report"
    wb.properties.creator = "Daily Synopsis"

    metrics = {}
    sheet_map = {}
    used_sheet_names = {"Executive_Summary"}
    all_duplicate_ids = set()
    all_conflicting_ids = set()

    for idx, source in enumerate(target_sources, start=1):
        if cancel and cancel.is_set(): raise OperationCancelled("Cancelled")
        progress(35 + int(45 * (idx-1)/max(1,len(target_sources))), f"Writing {source}")
        sub = df[df["_source"] == source].copy()

        # Scoped duplicate ID check within this specific log source
        non_empty_ids = sub.loc[sub["_id"].ne(""), "_id"]
        dup_ids_in_source = set(non_empty_ids[non_empty_ids.duplicated(keep=False)])
        all_duplicate_ids.update(dup_ids_in_source)

        raw_tab_label = source if source else "BLANK_LOG_SOURCE"
        sheet_name = sanitize_sheet_name(raw_tab_label, used_sheet_names)
        used_sheet_names.add(sheet_name)
        sheet_map[source] = sheet_name

        ws = wb.create_sheet(sheet_name)
        ws.append(OUTPUT_COLUMNS)

        grouped = []

        for name, group in sub.groupby("_name", sort=True, dropna=False):
            if cancel and cancel.is_set(): raise OperationCancelled("Cancelled")
            # Deduplicate IDs while preserving order
            active_ids = list(dict.fromkeys(
                x for x in group.loc[group["_class"] == "open", "_id"] if x
            ))
            closed_ids = list(dict.fromkeys(
                x for x in group.loc[group["_class"] == "closed", "_id"] if x
            ))

            conflicting_ids = sorted(set(active_ids) & set(closed_ids))
            all_conflicting_ids.update(conflicting_ids)

            comments = grouped_closure_comments(group)

            unknown_rows = group[group["_class"] == "unknown"]
            display_name = name if name else "(BLANK INCIDENT NAME - REVIEW)"

            grouped.append({
                "name": safe_excel_text(display_name),
                "raw_name": display_name,
                "count": len(group),
                "open": int((group["_class"] == "open").sum()),
                "close": int((group["_class"] == "closed").sum()),
                "active_ids": safe_excel_text(", ".join(active_ids)),
                "closed_ids": safe_excel_text(", ".join(closed_ids)),
                "comments": safe_excel_text("\n\n".join(comments)),
                "unknown": unknown_rows,
                "conflicting_ids": conflicting_ids
            })

        for item in grouped:
            ws.append([
                item["name"],
                item["count"],
                item["open"],
                item["close"],
                item["active_ids"],
                item["closed_ids"],
                item["comments"]
            ])

            row = ws.max_row
            is_unmapped = source not in primary_sources
            has_issue = (
                not item["unknown"].empty
                or item["raw_name"].startswith("(BLANK")
                or bool(item["conflicting_ids"])
                or is_unmapped
            )

            for cell in ws[row]:
                cell.font = FONT_DATA
                cell.border = BORDER_DATA
                cell.alignment = ALIGN_CENTER if cell.column in (2, 3, 4) else ALIGN_LEFT
                if has_issue:
                    cell.fill = FILL_ISSUE

            if not item["unknown"].empty:
                details = ["UNRECOGNIZED STATUS - REVIEW REQUIRED:"]
                for _, record in item["unknown"].iterrows():
                    details.append(f"ID={record['_id']}; Status={clean_text(record['Status'])}")
                ws.cell(row, 2).comment = Comment("\n".join(details), "Daily Synopsis")

            row_ids = (
                [x for x in item["active_ids"].lstrip("'").split(", ") if x]
                + [x for x in item["closed_ids"].lstrip("'").split(", ") if x]
            )
            dups_here = sorted(set(row_ids) & dup_ids_in_source)
            comment_notes = []
            if dups_here:
                comment_notes.append("Duplicate IDs in source: " + ", ".join(dups_here))
            if item["conflicting_ids"]:
                comment_notes.append("Conflicting Open+Closed status for IDs: " + ", ".join(item["conflicting_ids"]))
            if comment_notes:
                ws.cell(row, 5).comment = Comment("\n".join(comment_notes), "Daily Synopsis")

        data_end_row = ws.max_row

        # Add Totals Row at the bottom of each source worksheet
        total_records = len(sub)
        total_open = int((sub["_class"] == "open").sum())
        total_closed = int((sub["_class"] == "closed").sum())

        ws.append(["TOTAL", total_records, total_open, total_closed, "", "", ""])
        total_row = ws.max_row
        ws.row_dimensions[total_row].height = 24

        for cell in ws[total_row]:
            cell.font = FONT_TOTAL
            cell.fill = FILL_TOTAL
            cell.border = BORDER_TOTAL
            cell.alignment = ALIGN_TOTAL_NUM if cell.column in (2, 3, 4) else ALIGN_TOTAL_LABEL

        apply_header_style(ws, COLUMN_WIDTHS)

        # Dynamic row heights for data rows
        for row in range(2, data_end_row + 1):
            max_lines = 1
            for col, width in enumerate(COLUMN_WIDTHS, start=1):
                value = str(ws.cell(row, col).value or "")
                lines = sum(
                    max(1, math.ceil(len(part) / max(width * 0.9, 1)))
                    for part in value.split("\n")
                )
                max_lines = max(max_lines, lines)
            ws.row_dimensions[row].height = min(max(22, max_lines * 15), 180)

        ws.freeze_panes = "A2"
        ws.sheet_view.showGridLines = False

        if data_end_row >= 2:
            ws.auto_filter.ref = f"A1:G{data_end_row}"
            table = Table(displayName=f"IncidentTable{idx}", ref=f"A1:G{data_end_row}")
            table.tableStyleInfo = TableStyleInfo(
                name="TableStyleMedium2",
                showFirstColumn=False,
                showLastColumn=False,
                showRowStripes=True,
                showColumnStripes=False
            )
            ws.add_table(table)

        unknown_count = int((sub["_class"] == "unknown").sum())
        is_unmapped = source not in primary_sources

        metrics[source] = {
            "sheet_name": sheet_name,
            "is_unmapped": is_unmapped,
            "records": total_records,
            "unique": len(grouped),
            "open": total_open,
            "closed": total_closed,
            "unknown": unknown_count,
            "missing_ids": int(sub["_id"].eq("").sum()),
            "blank_names": int(sub["_name"].eq("").sum())
        }

        # Populate Executive Summary row
        summary_ws.append([
            safe_excel_text(source or "(BLANK LOG SOURCE)"),
            sheet_name,
            "Unmapped / New" if is_unmapped else "Configured",
            len(grouped),
            total_records,
            total_open,
            total_closed,
            unknown_count
        ])
        s_row = summary_ws.max_row
        summary_ws.row_dimensions[s_row].height = 22
        for cell in summary_ws[s_row]:
            cell.font = FONT_DATA
            cell.border = BORDER_DATA
            cell.alignment = ALIGN_CENTER if cell.column >= 3 else ALIGN_LEFT
            if is_unmapped or unknown_count > 0:
                cell.fill = FILL_ISSUE

    # Executive Summary Grand Total Row
    summary_ws.append([
        "GRAND TOTAL",
        f"{len(target_sources)} Tabs",
        "",
        sum(m["unique"] for m in metrics.values()),
        sum(m["records"] for m in metrics.values()),
        sum(m["open"] for m in metrics.values()),
        sum(m["closed"] for m in metrics.values()),
        sum(m["unknown"] for m in metrics.values())
    ])
    g_row = summary_ws.max_row
    summary_ws.row_dimensions[g_row].height = 25
    for cell in summary_ws[g_row]:
        cell.font = FONT_TOTAL
        cell.fill = FILL_TOTAL
        cell.border = BORDER_TOTAL
        cell.alignment = ALIGN_TOTAL_NUM if cell.column >= 3 else ALIGN_TOTAL_LABEL

    apply_header_style(summary_ws, SUMMARY_WIDTHS)
    summary_ws.freeze_panes = "A2"
    summary_ws.sheet_view.showGridLines = False

    progress(85, "Saving workbook")
    for sheet in wb.worksheets:
        for row in sheet.iter_rows():
            for cell in row:
                if isinstance(cell.value, str):
                    cell.value = safe_excel_text(cell.value)
                    cell.data_type = "s"
    wb.save(guarded(output_path))

    # Post-save integrity check
    check = load_workbook(output_path, read_only=True)
    expected_sheets = ["Executive_Summary"] + [sheet_map[s] for s in target_sources]
    if check.sheetnames != expected_sheets:
        check.close()
        raise RuntimeError("Workbook worksheet validation failed.")
    for source, m in metrics.items():
        if m['records'] != m['open'] + m['closed'] + m['unknown']:
            check.close(); raise RuntimeError('Status reconciliation failed')
        rows = list(check[m['sheet_name']].values)
        if tuple(rows[-1][:4]) != ('TOTAL', m['records'], m['open'], m['closed']):
            check.close(); raise RuntimeError('Worksheet totals mismatch')
        if any(sum(r[i] for r in rows[1:-1]) != rows[-1][i] for i in (1,2,3)):
            check.close(); raise RuntimeError('Worksheet detail reconciliation failed')
    check.close()

    processed = sum(item["records"] for item in metrics.values())
    if processed != len(df):
        raise RuntimeError(f"Record reconciliation failed: processed {processed} of {len(df)}.")

    return metrics, all_duplicate_ids, all_conflicting_ids, unmapped


# ============================================================
# RESILIENT RUN HISTORY & CORE PIPELINE
# ============================================================

def update_history(
    history_path: Path,
    timestamp: str,
    original: Path,
    archived: Path,
    excel: Path,
    total: int,
    processed: int,
    notes: str
) -> str:
    row = [
        timestamp,
        original.name,
        str(archived) if archived else "",
        str(excel),
        total,
        processed,
        "YES" if total == processed else "NO",
        notes
    ]

    try:
        new_file = not history_path.exists()
        with history_path.open("a", newline="", encoding="utf-8-sig") as f:
            writer = csv.writer(f)
            if new_file:
                writer.writerow([
                    "Timestamp", "Original CSV", "Archived CSV", "Excel Report",
                    "Total Records", "Processed Records", "Reconciled", "Notes"
                ])
            writer.writerow([safe_excel_text(v) if isinstance(v,str) else v for v in row])
        return str(history_path)

    except PermissionError:
        fallback = history_path.parent / f"run_history_fallback_{timestamp}.csv"
        with guarded(fallback).open("w", newline="", encoding="utf-8-sig") as f:
            writer = csv.writer(f)
            writer.writerow([
                "Timestamp", "Original CSV", "Archived CSV", "Excel Report",
                "Total Records", "Processed Records", "Reconciled", "Notes"
            ])
            writer.writerow([safe_excel_text(v) if isinstance(v,str) else v for v in row])
        return f"{fallback} (main history file locked)"


def run_pipeline(source_csv: Path, progress=lambda *a: None, cancel=None, expected_hash=None) -> dict:
    """
    Headless-compatible core execution pipeline used by both GUI and CLI.
    """
    paths = ensure_workspace_structure()
    config = paths["config"]
    timestamp = datetime.now().strftime(TIME_FORMAT)

    if not source_csv.exists() or not source_csv.is_file():
        raise FileNotFoundError(f"Source CSV file not found:\n{source_csv}")

    archived_csv = unique_path(paths["csv_dir"], f"{CSV_PREFIX}_{timestamp}", ".csv")
    excel_path = unique_path(paths["excel_dir"], f"{EXCEL_PREFIX}_{timestamp}", ".xlsx")

    try:
        progress(10, "Reading authorized input")
        digest = sha256_file(source_csv)
        if config["archive_csv"]:
            shutil.copyfile(source_csv, archived_csv)
            if sha256_file(archived_csv) != digest: raise ValueError("Input changed during archival")
        if expected_hash and digest != expected_hash: raise ValueError("CSV changed since preview; analyze again")
        if cancel and cancel.is_set(): raise OperationCancelled("Cancelled")

        open_set = set(config["open_statuses"])
        closed_set = set(config["closed_statuses"])

        progress(20, "Reading and validating CSV")
        df = read_csv_file(archived_csv if config["archive_csv"] else source_csv, open_set, closed_set)
        if sha256_file(source_csv) != digest: raise ValueError("Input changed during processing")
        metrics, duplicate_ids, conflicting_ids, unmapped = generate_excel(df, excel_path, config, progress, cancel)

        total = len(df)
        processed = sum(m["records"] for m in metrics.values())
        unknown = sum(m["unknown"] for m in metrics.values())
        missing_ids = sum(m["missing_ids"] for m in metrics.values())
        blank_names = sum(m["blank_names"] for m in metrics.values())

        notes = []
        if unmapped:
            notes.append(f"New sources ({len(unmapped)}): {', '.join(s or 'BLANK' for s in unmapped)}")
        if duplicate_ids:
            notes.append(f"Duplicate IDs: {len(duplicate_ids)}")
        if conflicting_ids:
            notes.append(f"Conflicting Open+Closed IDs: {len(conflicting_ids)}")
        if unknown:
            notes.append(f"Unknown statuses: {unknown}")
        if missing_ids:
            notes.append(f"Missing IDs: {missing_ids}")
        if blank_names:
            notes.append(f"Blank names: {blank_names}")

        if cancel and cancel.is_set(): raise OperationCancelled("Cancelled")
        progress(95, "Recording audit history")
        notes.append(f"SHA256: {digest}; Version: {APP_VERSION}")
        history_target = update_history(
            paths["history_file"],
            timestamp,
            source_csv,
            archived_csv if config["archive_csv"] else None,
            excel_path,
            total,
            processed,
            "; ".join(notes) or "No discrepancies"
        )

        progress(100, "Completed")
        return {
            "original_csv": source_csv,
            "archived_csv": archived_csv if config["archive_csv"] else None,
            "excel_path": excel_path,
            "history_target": history_target,
            "metrics": metrics,
            "total": total,
            "processed": processed,
            "unmapped": unmapped,
            "duplicate_ids": duplicate_ids,
            "conflicting_ids": conflicting_ids,
            "unknown": unknown,
            "missing_ids": missing_ids,
            "blank_names": blank_names,
            "notes": notes
        }

    except Exception:
        if config["archive_csv"] and archived_csv.exists():
            guarded(archived_csv).unlink(missing_ok=True)
        if excel_path.exists():
            guarded(excel_path).unlink(missing_ok=True)
        raise


def format_summary_text(result: dict) -> str:
    lines = [
        "=" * 82,
        "REPORT GENERATED SUCCESSFULLY",
        "=" * 82,
        f"Original CSV : {result['original_csv']}",
        f"Archived CSV : {result['archived_csv']}",
        f"Excel Report : {result['excel_path']}",
        "",
        f"{'LOG SOURCE':42} {'RECORDS':>8} {'UNIQUE':>7} {'OPEN':>6} {'CLOSED':>7}",
        "-" * 82
    ]

    for source, m in result["metrics"].items():
        tag = " [NEW]" if m["is_unmapped"] else ""
        label = (source or "(BLANK SOURCE)") + tag
        lines.append(
            f"{label[:42]:42} "
            f"{m['records']:8} "
            f"{m['unique']:7} "
            f"{m['open']:6} "
            f"{m['closed']:7}"
        )

    lines += [
        "-" * 82,
        f"TOTAL RECORDS          : {result['total']}",
        f"PROCESSED RECORDS      : {result['processed']}",
        f"RECONCILIATION         : {'PASS' if result['total'] == result['processed'] else 'MISMATCH'}",
        f"UNMAPPED SOURCES       : {len(result['unmapped'])}",
        f"DUPLICATE IDS          : {len(result['duplicate_ids'])}",
        f"CONFLICTING STATUS IDS : {len(result['conflicting_ids'])}",
        f"MISSING IDS            : {result['missing_ids']}",
        f"UNKNOWN STATUSES       : {result['unknown']}",
        f"BLANK INCIDENT NAMES   : {result['blank_names']}",
        f"RUN HISTORY            : {result['history_target']}",
        "NOTES                  : " + ("; ".join(result["notes"]) if result["notes"] else "None detected.")
    ]
    return "\n".join(lines)


# ============================================================
# CROSS-PLATFORM OPENER
# ============================================================

def open_path(path: Path):
    try:
        path = guarded(path)
        if not path.exists() or (not path.is_dir() and path.suffix.lower() not in (".xlsx", ".csv", ".log", ".json")):
            raise PermissionError("Unsupported local path")
        if sys.platform.startswith("win"):
            os.startfile(str(path))
        elif sys.platform == "darwin":
            subprocess.Popen(["open", str(path)])
        else:
            subprocess.Popen(["xdg-open", str(path)])
    except Exception as exc:
        messagebox.showerror("Open Failed", "Could not open authorized local item.")


# ============================================================
# MODERN DESKTOP GUI (NON-BLOCKING & CARD-BASED)
# ============================================================

# V2 application layer. Original workbook layout retained.
import hashlib
import queue
import logging
import platform
from dataclasses import dataclass
from logging.handlers import RotatingFileHandler

APP_VERSION = '2.3.0'
def grouped_closure_comments(group):
    mapping = {}
    for incident_id, raw in group.loc[group['_class'].eq('closed'), ['_id', 'Closure Comments']].itertuples(index=False, name=None):
        comment = clean_text(raw)
        if not comment:
            continue
        incident_id = clean_text(incident_id)
        label = '#' + incident_id.lstrip('#') if incident_id else '[MISSING ID]'
        mapping.setdefault(comment, {})[label] = None
    return [f"{' , '.join(ids)} - {comment}" for comment, ids in mapping.items()]


def read_copy_tables(path):
    """Read actual saved report values, not a separately calculated preview."""
    wb = load_workbook(guarded(path), read_only=True, data_only=True)
    try:
        sources = {}
        if 'Executive_Summary' in wb.sheetnames:
            for row in wb['Executive_Summary'].iter_rows(min_row=2, values_only=True):
                if row[1] in wb.sheetnames and row[1] != 'Executive_Summary':
                    sources[row[1]] = str(row[0])
        tables = {}
        for ws in wb.worksheets:
            if ws.title == 'Executive_Summary':
                continue
            rows = list(ws.iter_rows(min_col=1, max_col=7, values_only=True))
            if rows and list(rows[0][1:]) == list(OUTPUT_COLUMNS[1:]):
                tables[ws.title] = (sources.get(ws.title, ws.title), rows)
        return tables
    finally:
        wb.close()


def table_clipboard_text(rows, headers=True, totals=False):
    rows = list(rows)
    if not totals and len(rows) > 1 and rows[-1][0] == 'TOTAL':
        rows.pop()
    if not headers:
        rows = rows[1:]
    stream = io.StringIO(newline='')
    csv.writer(stream, delimiter='\t', lineterminator='\r\n').writerows([[safe_excel_text(v) if isinstance(v,str) else v for v in row] for row in rows])
    return stream.getvalue()


class OperationCancelled(Exception): pass

def sha256_file(path):
    h = hashlib.sha256()
    with open(path, 'rb') as f:
        for block in iter(lambda: f.read(1024*1024), b''): h.update(block)
    return h.hexdigest()

@dataclass
class Preview:
    path: Path
    digest: str
    config: dict
    metrics: list
    issues: list
    groups: list
    total: int

def analyze_csv(path, config):
    digest = sha256_file(path)
    df = read_csv_file(path, set(config['open_statuses']), set(config['closed_statuses']))
    if sha256_file(path) != digest: raise ValueError('Input changed during analysis')
    metrics, issues, groups = [], [], []
    for source, sub in df.groupby('_source', sort=True):
        counts = sub['_class'].value_counts()
        metrics.append((source, len(sub), int(counts.get('open',0)), int(counts.get('closed',0)), int(counts.get('unknown',0))))
        dup = sub['_id'].ne('') & sub['_id'].duplicated(False)
        for name, g in sub.groupby('_name'):
            c = g['_class'].value_counts()
            groups.append((source,name,len(g),int(c.get('open',0)),int(c.get('closed',0)),int(c.get('unknown',0))))
            conflict = set(g.loc[g['_class']=='open','_id']) & set(g.loc[g['_class']=='closed','_id']) - {''}
            for i,r in g.iterrows():
                flags = []
                if dup.loc[i]: flags.append('Duplicate ID')
                if r['_id'] in conflict: flags.append('Conflicting status')
                if not r['_id']: flags.append('Missing ID')
                if not name: flags.append('Blank name')
                if r['_class']=='unknown': flags.append('Unknown status')
                if config['primary_log_sources'] and source not in config['primary_log_sources']: flags.append('Unmapped source')
                if flags: issues.append((i+1,source,name,r['_id'],r['Status'],', '.join(flags)))
    return Preview(path,digest,config,metrics,issues,groups,len(df))

class DailySynopsisApp:
    def __init__(self, root):
        self.root=root; self.paths=ensure_workspace_structure(); self.preview=None; self.files=[]; self.busy=False; self.cancel=threading.Event(); self.events=queue.Queue(); self.generated=None
        self.prefs_path=self.paths['root']/'preferences.json'
        try: self.prefs=json.loads(self.prefs_path.read_text())
        except Exception: self.prefs={}
        self.logger=logging.getLogger('daily_synopsis'); self.logger.setLevel(logging.INFO)
        logdir=guarded(self.paths['root']/'logs'); logdir.mkdir(exist_ok=True)
        for n in range(1,4): guarded(logdir/f'application.log.{n}')
        if not self.logger.handlers:
            handler=RotatingFileHandler(guarded(logdir/'application.log'),maxBytes=2000000,backupCount=3,encoding='utf-8'); handler.setFormatter(logging.Formatter('%(asctime)s %(levelname)s %(message)s')); self.logger.addHandler(handler)
        root.title(f'{APP_NAME} | {APP_VERSION}'); root.geometry('1200x800'); root.minsize(850,600)
        self.style=ttk.Style(root); self.style.theme_use('clam'); self.theme(self.prefs.get('theme','Light'))
        self.nav_buttons={}
        shell=ttk.Frame(root); shell.pack(fill='both',expand=True)
        nav=ttk.Frame(shell,style='Nav.TFrame',padding=(18,24)); nav.pack(side='left',fill='y')
        ttk.Label(nav,text='DAILY SYNOPSIS',style='Brand.TLabel').pack(anchor='w')
        ttk.Label(nav,text='LOCAL REPORTING',style='NavMuted.TLabel').pack(anchor='w',pady=(0,26))
        self.body=ttk.Frame(shell,padding=(30,24)); self.body.pack(side='left',fill='both',expand=True)
        for section,names in [('WORKSPACE',('Dashboard','New Report','Issues','Preview','Copy Tables')),('MANAGEMENT',('History','Reports','Configuration','Diagnostics'))]:
            ttk.Label(nav,text=section,style='NavMuted.TLabel').pack(anchor='w',pady=(14,6))
            for name in names:
                btn=ttk.Button(nav,text=name,style='Nav.TButton',command=lambda n=name:self.show(n),width=19)
                btn.pack(fill='x',pady=2); self.nav_buttons[name]=btn
        ttk.Label(nav,text='LOCAL WORKSPACE  /  v'+APP_VERSION,style='NavMuted.TLabel').pack(side='bottom',anchor='w',pady=12)
        footer=ttk.Frame(root,style='Card.TFrame',padding=(20,9)); footer.pack(fill='x',side='bottom')
        self.status=tk.StringVar(value='Ready'); ttk.Label(footer,textvariable=self.status,style='Card.TLabel').pack(side='left')
        self.progress=ttk.Progressbar(footer,maximum=100,length=180); self.progress.pack(side='right')
        ttk.Button(footer,text='Switch theme',command=self.toggle_theme).pack(side='right',padx=12)
        self.root.bind('<Control-o>',lambda e:self.choose()); self.root.bind('<Control-r>',lambda e:self.generate()); self.root.bind('<Escape>',lambda e:self.cancel.set()); self.root.bind('<F5>',lambda e:self.analyze()); self.root.protocol('WM_DELETE_WINDOW',self.close)
        self.show('Dashboard'); root.after(80,self.poll)
    def theme(self,name):
        dark=name=='Dark'
        bg,fg,field,muted,line = ('#101827','#e8eef8','#192538','#9aacc4','#33435b') if dark else ('#f1f5fa','#17263d','#ffffff','#60728a','#dce4ef')
        self.palette=dict(bg=bg,fg=fg,field=field,muted=muted,line=line)
        st=self.style; font=('TkDefaultFont',10)
        st.configure('.',background=bg,foreground=fg,font=font)
        st.configure('TButton',background=field,foreground=fg,padding=(13,9),borderwidth=1,relief='flat')
        st.map('TButton',background=[('active',line)],foreground=[('disabled',muted)])
        st.configure('Primary.TButton',background='#2563eb',foreground='white',padding=(16,10),borderwidth=0)
        st.map('Primary.TButton',background=[('active','#1d4ed8'),('disabled',line)],foreground=[('disabled',muted)])
        st.configure('Nav.TFrame',background='#142238')
        st.configure('Brand.TLabel',background='#142238',foreground='#ffffff',font=('TkDefaultFont',21,'bold'))
        st.configure('NavMuted.TLabel',background='#142238',foreground='#9eb1cc',font=('TkDefaultFont',9,'bold'))
        for style,color in [('Nav.TButton','#142238'),('Selected.Nav.TButton','#2563eb')]:
            st.configure(style,background=color,foreground='#ffffff',anchor='w',padding=(14,10),borderwidth=0)
            st.map(style,background=[('active','#304a70')],foreground=[('active','#ffffff')])
        st.configure('Card.TFrame',background=field); st.configure('Card.TLabel',background=field,foreground=fg)
        st.configure('Metric.TLabel',background=field,foreground=fg,font=('TkDefaultFont',25,'bold'))
        st.configure('CardMuted.TLabel',background=field,foreground=muted)
        st.configure('Muted.TLabel',foreground=muted)
        st.configure('Page.TLabel',font=('TkDefaultFont',25,'bold'))
        st.configure('Treeview',background=field,fieldbackground=field,foreground=fg,rowheight=35,borderwidth=0)
        st.configure('Treeview.Heading',background=line,foreground=fg,font=('TkDefaultFont',10,'bold'),padding=8,relief='flat')
        st.map('Treeview',background=[('selected','#2563eb')],foreground=[('selected','white')])
        st.configure('TEntry',fieldbackground=field,foreground=fg,padding=8)
        st.configure('TCombobox',fieldbackground=field,foreground=fg,padding=6)
        st.map('TCombobox',fieldbackground=[('readonly',field)],foreground=[('readonly',fg)])
        st.configure('Horizontal.TProgressbar',background='#2563eb',troughcolor=line,borderwidth=0)
        self.root.configure(bg=bg)
    def toggle_theme(self):
        if self.page=='Configuration':
            messagebox.showinfo('Theme','Use the theme selector on this page and save your settings.'); return
        name='Light' if self.prefs.get('theme','Light')=='Dark' else 'Dark'
        self.prefs['theme']=name; self.save_prefs(); self.theme(name); self.show(self.page)
    def metrics(self,items):
        bar=ttk.Frame(self.body); bar.pack(fill='x',pady=(4,16))
        for i,(label,value) in enumerate(items):
            bar.columnconfigure(i,weight=1,uniform='metric')
            card=ttk.Frame(bar,style='Card.TFrame',padding=16); card.grid(row=0,column=i,sticky='nsew',padx=(0,8))
            ttk.Label(card,text=label,style='CardMuted.TLabel').pack(anchor='w')
            ttk.Label(card,text=str(value),style='Metric.TLabel').pack(anchor='w',pady=(8,0))
    def save_prefs(self): guarded(self.prefs_path).write_text(json.dumps(self.prefs,indent=2))
    def close(self):
        if self.busy:
            self.cancel.set(); messagebox.showinfo('Processing','Cancellation requested. Close after processing stops.'); return
        self.root.destroy()
    def show(self,name):
        self.page=name
        for w in self.body.winfo_children(): w.destroy()
        for key,btn in self.nav_buttons.items(): btn.configure(style='Selected.Nav.TButton' if key==name else 'Nav.TButton')
        subtitles={'Dashboard':'Reporting activity and recent executions','New Report':'Select, validate and generate incident reports','Issues':'Review records flagged during validation','Preview':'Inspect aggregated incident counts','Copy Tables':'Copy individual log-source tables directly to your clipboard','History':'Audit trail of report generation','Reports':'Browse generated Excel workbooks','Configuration':'Manage source mappings and application preferences','Diagnostics':'Runtime and workspace information'}
        ttk.Label(self.body,text=name,style='Page.TLabel').pack(anchor='w')
        ttk.Label(self.body,text=subtitles[name],style='Muted.TLabel').pack(anchor='w',pady=(3,18))
        getattr(self,'page_'+name.lower().replace(' ','_'))()
    def buttons(self,items):
        bar=ttk.Frame(self.body); bar.pack(fill='x',pady=8)
        for label,fn in items: ttk.Button(bar,text=label,command=fn,style='Primary.TButton' if label.lower() in ('generate','new report','save','select csv(s)') else 'TButton').pack(side='left',padx=(0,8))
    def table(self,cols,rows):
        rows=list(rows); search=tk.StringVar(); ttk.Label(self.body,text='Search table',style='Muted.TLabel').pack(anchor='w'); ttk.Entry(self.body,textvariable=search).pack(fill='x',pady=(3,10))
        frame=ttk.Frame(self.body); frame.pack(fill='both',expand=True); tree=ttk.Treeview(frame,columns=cols,show='headings'); y=ttk.Scrollbar(frame,orient='vertical',command=tree.yview); x=ttk.Scrollbar(frame,orient='horizontal',command=tree.xview); tree.configure(yscrollcommand=y.set,xscrollcommand=x.set); tree.grid(row=0,column=0,sticky='nsew'); y.grid(row=0,column=1,sticky='ns'); x.grid(row=1,column=0,sticky='ew'); frame.rowconfigure(0,weight=1); frame.columnconfigure(0,weight=1)
        def refresh(*_):
            tree.delete(*tree.get_children()); q=search.get().casefold()
            for idx,r in enumerate(rows):
                if q in ' '.join(map(str,r)).casefold(): tree.insert('', 'end',values=r,tags=('odd' if idx%2 else 'even',))
            tree.tag_configure('odd',background=self.palette['bg']); tree.tag_configure('even',background=self.palette['field'])
        def sort(c,rev=False):
            def key(i):
                v=tree.set(i,c)
                try:return (0,float(v))
                except ValueError:return (1,v.casefold())
            for n,i in enumerate(sorted(tree.get_children(),key=key,reverse=rev)): tree.move(i,'',n)
            tree.heading(c,command=lambda:sort(c,not rev))
        for c in cols: tree.heading(c,text=c,command=lambda c=c:sort(c)); tree.column(c,width=145,minwidth=80)
        def copy(_=None):
            self.root.clipboard_clear(); self.root.clipboard_append(table_clipboard_text([tree.item(i,'values') for i in tree.selection()],True,True))
        tree.bind('<Control-c>',copy); menu=tk.Menu(tree,tearoff=0); menu.add_command(label='Copy selected rows',command=copy); tree.bind('<Button-3>',lambda e:menu.tk_popup(e.x_root,e.y_root)); search.trace_add('write',refresh); refresh(); return tree
    def history(self):
        rows=[]
        for path in [self.paths['history_file'],*workspace_files(self.paths['root'],'run_history_fallback_*.csv')]:
            try:
                with guarded(path).open(encoding='utf-8-sig',newline='') as f: rows.extend(list(csv.DictReader(f)))
            except OSError: pass
        return sorted(rows,key=lambda r:r.get('Timestamp',''),reverse=True)
    def page_dashboard(self):
        h=self.history(); today=datetime.now().strftime('%Y-%m-%d')
        self.metrics([('Successful runs',len(h)),('Today',sum(r.get('Timestamp','').startswith(today) for r in h)),('Excel reports',len(list(workspace_files(self.paths['excel_dir'],'*.xlsx'))))])
        self.buttons([('New report',lambda:self.show('New Report')),('Copy Tables',lambda:self.show('Copy Tables'))])
        ttk.Label(self.body,text='Recent activity',font=('TkDefaultFont',13,'bold')).pack(anchor='w',pady=(12,5))
        self.table(('Timestamp','Records','Reconciled','Notes'),[(r.get('Timestamp'),r.get('Total Records'),r.get('Reconciled'),r.get('Notes')) for r in h[:10]])
    def page_new_report(self):
        self.buttons([('Select CSV(s)',self.choose),('Analyze',self.analyze),('Generate',self.generate),('Cancel',self.cancel.set),('Open last report',lambda:open_path(self.generated) if self.generated else None)])
        label=ttk.Label(self.body,text='\n'.join(map(str,self.files)) or 'Select or drop CSV files here',padding=24,wraplength=650,style='Card.TLabel'); label.pack(fill='x')
        if DND_AVAILABLE:
            try: label.drop_target_register(DND_FILES); label.dnd_bind('<<Drop>>',lambda e:self.select(self.root.tk.splitlist(e.data)))
            except Exception: pass
        if self.preview:
            p=self.preview; self.metrics([('Records',p.total),('Flagged rows',len(p.issues)),('Rows without issues',f'{100*(1-len(p.issues)/p.total):.1f}%')]); self.table(('Source','Total','Open','Closed','Unknown'),p.metrics)
        else: ttk.Label(self.body,text='Analyze the first selected file before generating. Batch files are validated individually.').pack(anchor='w')
    def select(self,paths):
        if self.busy:return
        self.files=[Path(p).expanduser().resolve() for p in paths if str(p).lower().endswith('.csv')]; self.preview=None
        if self.files: pass
        self.show('New Report')
    def choose(self):
        if not self.busy:
            paths=filedialog.askopenfilenames(filetypes=[('CSV','*.csv')],initialdir=str(self.paths['root']))
            if paths:self.select(paths)
    def start(self,fn):
        if self.busy:return
        self.busy=True; self.cancel.clear(); self.progress['value']=0
        def worker():
            try:self.events.put(('done',fn()))
            except Exception as e:self.logger.warning('Operation stopped: %s', type(e).__name__); self.events.put(('error', 'Operation stopped: '+type(e).__name__+'. Check input, configuration and workspace permissions.'))
        threading.Thread(target=worker,daemon=True).start()
    def analyze(self):
        if not self.files or self.busy:return
        path=self.files[0]; cfg=load_or_create_config(self.paths['config_file']); self.status.set('Analyzing'); self.start(lambda:analyze_csv(path,cfg))
    def generate(self):
        if self.busy or not self.files:return
        if not self.preview: messagebox.showinfo('Analyze first','Analyze the CSV before generating.'); return
        cfg=load_or_create_config(self.paths['config_file'])
        if cfg!=self.preview.config: self.preview=None; messagebox.showwarning('Configuration changed','Analyze again.'); return
        files=list(self.files); preview=self.preview
        if not messagebox.askyesno('Generate',f'Generate {len(files)} report(s)? First file has {len(preview.issues)} flagged rows.'):return
        def work():
            results=[]
            for i,path in enumerate(files):
                if self.cancel.is_set():raise OperationCancelled('Cancelled; completed reports retained')
                def progress(n,msg):self.events.put(('progress',((i*100+n)/len(files),f'{i+1}/{len(files)} {msg}')))
                result=run_pipeline(path,progress,self.cancel,preview.digest if i==0 else None); results.append(result); self.logger.info('Report generated successfully')
            return results
        self.start(work)
    def poll(self):
        try:
            while True:
                kind,value=self.events.get_nowait()
                if kind=='progress': self.progress['value']=value[0]; self.status.set(value[1]); continue
                self.busy=False
                if kind=='error': self.status.set(value); messagebox.showerror('Operation stopped',value)
                elif isinstance(value,Preview): self.preview=value; self.status.set('Analysis complete'); self.progress['value']=100; self.show('New Report')
                else:
                    self.generated=value[-1]['excel_path']; self.status.set(f'{len(value)} reports generated'); self.show('Copy Tables')
                    if self.prefs.get('auto_open'):open_path(self.generated)
        except queue.Empty:pass
        self.root.after(80,self.poll)
    def page_issues(self):
        if not self.preview: ttk.Label(self.body,text='Analyze a CSV first.').pack(); return
        self.buttons([('Export issues',self.export_issues)])
        self.table(('Record','Source','Name','ID','Status','Issues'),self.preview.issues)
    def export_issues(self):
        path=filedialog.asksaveasfilename(initialdir=str(self.paths['root']),defaultextension='.csv',filetypes=[('CSV','*.csv')]);
        if path:
            try: path=guarded(path)
            except PermissionError: messagebox.showerror('Export blocked','Select a path inside the authorized workspace.'); return
            with open(path,'w',encoding='utf-8-sig',newline='') as f:
                w=csv.writer(f); w.writerow(('Record','Source','Name','ID','Status','Issues')); w.writerows([[safe_excel_text(str(v)) for v in r] for r in self.preview.issues])
    def page_preview(self):
        self.table(('Source','Incident','Total','Open','Closed','Unknown'),self.preview.groups if self.preview else [])
    def page_copy_tables(self):
        reports = sorted(workspace_files(self.paths['excel_dir'],'*.xlsx'), key=lambda p:p.stat().st_mtime, reverse=True)
        if not reports:
            ttk.Label(self.body, text='Generate a report first.').pack(anchor='w')
            return
        selected = tk.StringVar(value=str(self.generated if self.generated in reports else reports[0]))
        ttk.Label(self.body, text='Select generated report').pack(anchor='w')
        picker = ttk.Combobox(self.body, textvariable=selected, values=[str(p) for p in reports], state='readonly')
        picker.pack(fill='x', pady=5)
        headers = tk.BooleanVar(value=True)
        totals = tk.BooleanVar(value=False)
        opts = ttk.Frame(self.body); opts.pack(fill='x')
        ttk.Checkbutton(opts, text='Include column headers', variable=headers).pack(side='left')
        ttk.Checkbutton(opts, text='Include TOTAL row', variable=totals).pack(side='left', padx=12)
        panel = ttk.Frame(self.body); panel.pack(fill='both', expand=True)
        def copy(rows, label):
            payload = table_clipboard_text(rows, headers.get(), totals.get())
            if not payload:
                messagebox.showinfo('Copy table', 'No rows to copy with the selected options.')
                return
            self.root.clipboard_clear()
            self.root.clipboard_append(payload)
            self.status.set(f'Copied {label} to clipboard')
        def view(rows, label):
            win = tk.Toplevel(self.root); win.title(label); win.geometry('950x550')
            ttk.Button(win, text='Copy Table', command=lambda:copy(rows,label)).pack(anchor='w', padx=8, pady=8)
            frame = ttk.Frame(win); frame.pack(fill='both', expand=True)
            txt = tk.Text(frame, wrap='none',bg=self.palette['field'],fg=self.palette['fg'],relief='flat',padx=12,pady=12); y = ttk.Scrollbar(frame, command=txt.yview); x = ttk.Scrollbar(frame, orient='horizontal', command=txt.xview)
            txt.configure(yscrollcommand=y.set, xscrollcommand=x.set)
            txt.grid(row=0,column=0,sticky='nsew'); y.grid(row=0,column=1,sticky='ns'); x.grid(row=1,column=0,sticky='ew')
            frame.rowconfigure(0,weight=1); frame.columnconfigure(0,weight=1)
            for row in rows[1:]:
                txt.insert('end', '\n'.join(f'{col}: {value if value is not None else ""}' for col,value in zip(rows[0],row))+'\n'+'-'*65+'\n')
            txt.configure(state='disabled')
        def refresh(event=None):
            for child in panel.winfo_children(): child.destroy()
            try:
                tables = read_copy_tables(Path(selected.get()))
            except Exception as exc:
                messagebox.showerror('Cannot read report', 'Report could not be read safely.'); return
            if not tables:
                ttk.Label(panel,text='No compatible incident tables found.').pack(); return
            canvas = tk.Canvas(panel, highlightthickness=0, background=self.style.lookup('TFrame','background'))
            scroll = ttk.Scrollbar(panel, orient='vertical', command=canvas.yview)
            canvas.configure(yscrollcommand=scroll.set); scroll.pack(side='right',fill='y'); canvas.pack(side='left',fill='both',expand=True)
            inner = ttk.Frame(canvas); item = canvas.create_window((0,0),window=inner,anchor='nw')
            inner.bind('<Configure>',lambda e:canvas.configure(scrollregion=canvas.bbox('all')))
            canvas.bind('<Configure>',lambda e:canvas.itemconfigure(item,width=e.width))
            for label, rows in tables.values():
                card = ttk.LabelFrame(inner,text=label,padding=10); card.pack(fill='x',pady=5)
                ttk.Label(card,text=f'{len(rows)-1-int(len(rows)>1 and rows[-1][0]=="TOTAL")} incident types').pack(side='left')
                ttk.Button(card,text='Copy Table',style='Primary.TButton',command=lambda r=rows,l=label:copy(r,l)).pack(side='right',padx=4)
                ttk.Button(card,text='View Table',command=lambda r=rows,l=label:view(r,l)).pack(side='right',padx=4)
        picker.bind('<<ComboboxSelected>>',refresh)
        refresh()

    def page_history(self):
        h=self.history(); tree=self.table(('Timestamp','Records','Reconciled','Report','Archive','Notes'),[(r.get('Timestamp'),r.get('Total Records'),r.get('Reconciled'),r.get('Excel Report'),r.get('Archived CSV'),r.get('Notes')) for r in h]);
        def open_selected(i):
            if tree.selection():open_path(Path(tree.item(tree.selection()[0],'values')[i]))
        self.buttons([('Open report',lambda:open_selected(3)),('Open archived CSV',lambda:open_selected(4))])
    def page_reports(self):
        tree=self.table(('Report','Bytes','Path'),[(p.name,p.stat().st_size,str(p)) for p in sorted(workspace_files(self.paths['excel_dir'],'*.xlsx'),reverse=True)]); self.buttons([('Open selected',lambda:open_path(Path(tree.item(tree.selection()[0],'values')[2])) if tree.selection() else None),('Open folder',lambda:open_path(self.paths['excel_dir']))])
    def page_configuration(self):
        cfg=load_or_create_config(self.paths['config_file']); fields={}
        for key in ('primary_log_sources','open_statuses','closed_statuses'):
            ttk.Label(self.body,text=key.replace('_',' ').title()+' (one per line)').pack(anchor='w'); t=tk.Text(self.body,height=3,bg=self.palette['field'],fg=self.palette['fg'],insertbackground=self.palette['fg'],relief='flat',padx=10,pady=6); t.pack(fill='x'); t.insert('1.0','\n'.join(cfg[key])); fields[key]=t
        dynamic=tk.BooleanVar(value=cfg['allow_dynamic_sources']); ttk.Checkbutton(self.body,text='Allow new log sources',variable=dynamic).pack(anchor='w'); theme=tk.StringVar(value=self.prefs.get('theme','Light')); ttk.Combobox(self.body,textvariable=theme,values=['Light','Dark'],state='readonly').pack(anchor='w'); auto=tk.BooleanVar(value=self.prefs.get('auto_open',False)); ttk.Checkbutton(self.body,text='Auto-open report',variable=auto).pack(anchor='w')
        archive=tk.BooleanVar(value=cfg['archive_csv']); ttk.Checkbutton(self.body,text='Keep raw CSV archive (optional)',variable=archive).pack(anchor='w')
        retention=tk.StringVar(value=str(cfg['retention_days'])); ttk.Label(self.body,text='Retention days (0 = never delete)').pack(anchor='w'); ttk.Entry(self.body,textvariable=retention).pack(anchor='w')
        def purge():
            if self.busy:return
            if messagebox.askyesno('Retention','Delete expired generated reports and archives using saved retention settings? History is retained.'):
                try: messagebox.showinfo('Retention',f'Removed {purge_expired(ensure_workspace_structure())} expired files.')
                except Exception: messagebox.showerror('Retention','Cleanup stopped; check workspace permissions.')
        def save():
            if self.busy:return
            try:
                days=int(retention.get()); assert 0 <= days <= 3650
            except (ValueError,AssertionError): messagebox.showerror('Retention','Enter 0–3650 days'); return
            new={k:list(dict.fromkeys(x.strip() for x in t.get('1.0','end').splitlines() if x.strip())) for k,t in fields.items()}; new['allow_dynamic_sources']=dynamic.get(); new['archive_csv']=archive.get(); new['retention_days']=days
            for k in ('open_statuses','closed_statuses'):new[k]=list(dict.fromkeys(x.casefold() for x in new[k]))
            if set(new['open_statuses']) & set(new['closed_statuses']):messagebox.showerror('Invalid mapping','Open and closed mappings overlap');return
            path=self.paths['config_file']; backup=guarded(self.paths['root']/'config_backups'); backup.mkdir(exist_ok=True); shutil.copy2(path,unique_path(backup,datetime.now().strftime(TIME_FORMAT),'.json')); temp=unique_path(path.parent,'config_pending','.tmp'); temp.write_text(json.dumps(new,indent=2)); temp.replace(path); self.preview=None; self.prefs.update(theme=theme.get(),auto_open=auto.get()); self.save_prefs(); self.theme(theme.get()); self.status.set('Configuration saved; analyze again')
        def defaults():
            for k,t in fields.items():t.delete('1.0','end');t.insert('1.0','\n'.join(DEFAULT_CONFIG[k]))
            dynamic.set(DEFAULT_CONFIG['allow_dynamic_sources']); archive.set(False); retention.set('0')
        self.buttons([('Save',save),('Load defaults',defaults),('Apply retention',purge),('Backups',lambda:open_path(self.paths['root']/'config_backups'))])
    def page_diagnostics(self):
        self.table(('Check','Value'),[('Version',APP_VERSION),('Python',sys.version),('OS',platform.platform()),('pandas',pd.__version__),('Drag and drop',DND_AVAILABLE),('Workspace',str(self.paths['root'])),('Publisher','Not configured'),('Archive default','Disabled'),('Writable',os.access(self.paths['root'],os.W_OK))]); self.buttons([('Open logs',lambda:open_path(self.paths['root']/'logs')),('Open workspace',lambda:open_path(self.paths['root']))])


def main():
    parser = argparse.ArgumentParser(description=APP_NAME)
    parser.add_argument(
        "--csv",
        type=str,
        help="Run in headless mode on the specified CSV file without opening the GUI."
    )
    parser.add_argument("--workspace", type=Path, help="Explicitly authorized local workspace")
    args = parser.parse_args()

    # Headless CLI Mode
    if args.csv:
        try:
            if not args.workspace: raise ValueError("--workspace is required in CLI mode")
            authorize_workspace(args.workspace)
            result = run_pipeline(Path(args.csv).expanduser().resolve())
            print(format_summary_text(result))
            sys.exit(0)
        except Exception as exc:
            print(f"ERROR: {type(exc).__name__}", file=sys.stderr)
            sys.exit(1)

    # Interactive Desktop GUI Mode
    if DND_AVAILABLE:
        try:
            root = TkinterDnD.Tk()
        except Exception:
            root = tk.Tk()
    else:
        root = tk.Tk()

    root.withdraw()
    try:
        proposed = application_directory() / WORKSPACE_FOLDER_NAME
        if args.workspace:
            chosen = args.workspace
        elif messagebox.askyesno(APP_NAME, f"Authorize local workspace?\n{proposed}\n\nChoose No to select another dedicated folder. Avoid synced folders.", parent=root):
            chosen = proposed
        else:
            chosen = filedialog.askdirectory(parent=root, title="Authorize a dedicated local workspace", initialdir=str(application_directory()))
        if not chosen: root.destroy(); return
        authorize_workspace(chosen)
        DailySynopsisApp(root)
    except Exception as exc:
        messagebox.showerror(APP_NAME, f"Startup stopped: {type(exc).__name__}. Select a writable, non-linked local workspace and check configuration.", parent=root); root.destroy(); return
    root.deiconify()
    root.mainloop()


if __name__ == "__main__":
    main()