#!/usr/bin/env python3
"""
convert.py — Reads Scoreboard Test.xlsx and produces a clean, queryable JSON file.

Design goals:
  - Preserve every data cell and heading (lossless).
  - Structure JSON around logical sections so consumers can find what they need
    without scanning 140+ flat columns.
  - Resolve merged cells by propagating their value across the merge range.
  - Convert percentages stored as decimals (0.0–1.0) to their string form (e.g. "93%")
    only when the column header hints at a percentage; raw numeric value is always kept.
"""

import json
import re
import sys
from pathlib import Path

import openpyxl


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

def col_letter(idx: int) -> str:
    """0-based column index → Excel column letter (A, B, …, AZ)."""
    result = ""
    while True:
        result = chr(idx % 26 + ord("A")) + result
        idx = idx // 26 - 1
        if idx < 0:
            break
    return result


def normalize_header(text: str) -> str:
    """Turn a messy multi-line header into a clean, snake_case key."""
    if not isinstance(text, str):
        text = str(text)
    text = text.replace("\n", " ").strip()
    # Remove special chars, collapse whitespace
    text = re.sub(r"[^A-Za-z0-9\s]", "", text)
    text = re.sub(r"\s+", "_", text).strip("_")
    return text.lower() or "unknown"


def resolve_merged_cells(ws) -> dict:
    """Return a dict mapping (row, col) → value for merged cell ranges."""
    merged = {}
    for mr in ws.merged_cells.ranges:
        min_row, min_col, max_row, max_col = (
            mr.min_row, mr.min_col, mr.max_row, mr.max_col,
        )
        val = ws.cell(min_row, min_col).value
        for r in range(min_row, max_row + 1):
            for c in range(min_col, max_col + 1):
                merged[(r, c)] = val
    return merged


def safe_value(v):
    """Coerce a cell value into JSON-safe types."""
    if v is None:
        return None
    if isinstance(v, (int, float, bool)):
        return v
    if hasattr(v, "isoformat"):  # datetime / date
        return v.isoformat()
    return str(v)


# ---------------------------------------------------------------------------
# Section definitions (grouped by column ranges)
# ---------------------------------------------------------------------------

SECTIONS = [
    {
        "name": "financial",
        "label": "Financial",
        "columns": list(range(2, 8)),  # B–G
    },
    {
        "name": "collections",
        "label": "Collections",
        "columns": list(range(8, 12)),  # H–K
    },
    {
        "name": "bookings",
        "label": "Bookings",
        "columns": [12],  # L
    },
    {
        "name": "marketing",
        "label": "Marketing",
        "columns": list(range(13, 17)),  # M–P
    },
    {
        "name": "caseload",
        "label": "Caseload",
        "columns": [17, 20],  # Q, T
    },
    {
        "name": "treatment_plan",
        "label": "Treatment Plan",
        "columns": [22, 23],  # V, W
    },
    {
        "name": "new_clients",
        "label": "New Clients",
        "columns": [25],  # Y
    },
    {
        "name": "online",
        "label": "Online",
        "columns": [26, 27, 28],  # Z, AA, AB
    },
    {
        "name": "cancellations_falloffs",
        "label": "Cancellations & Fall-offs",
        "columns": [29, 30, 31],  # AC, AD, AE
    },
    {
        "name": "reviews",
        "label": "Reviews",
        "columns": [33, 34],  # AG, AH
    },
    {
        "name": "phone_performance",
        "label": "Phone Performance",
        "columns": list(range(36, 43)),  # AJ–AP
    },
    {
        "name": "tx_plan_nar",
        "label": "Treatment Plan / NAR",
        "columns": list(range(44, 53)),  # AR–AW  (NAR at Ax through TP Utilization)
    },
    {
        "name": "satisfaction_rapport",
        "label": "Satisfaction & Rapport",
        "columns": [50, 51, 52, 53],  # AX, AY, AZ, BA
    },
    {
        "name": "nar_submission",
        "label": "NAR Submission",
        "columns": [55, 56],  # BC, BD
    },
    {
        "name": "shockwave",
        "label": "Shockwave",
        "columns": [58, 59, 60],  # BF, BG, BH
    },
    {
        "name": "patient_database",
        "label": "Patient Database",
        "columns": [62, 63],  # BJ, BK
    },
    {
        "name": "outreach_tracy",
        "label": "Outreach (Tracy)",
        "columns": list(range(64, 72)),  # BL–BQ
    },
    {
        "name": "email_marketing",
        "label": "Email Marketing (Paula)",
        "columns": list(range(70, 76)),  # BR–BV
    },
    {
        "name": "beth_calls",
        "label": "Beth Outbound/Discovery",
        "columns": list(range(73, 84)),  # BU–CC
    },
    {
        "name": "pt",
        "label": "PT (Physiotherapy)",
        "columns": list(range(88, 107)),  # CJ–CY
    },
    {
        "name": "rmt",
        "label": "RMT (Massage Therapy)",
        "columns": list(range(107, 118)),  # DC–DM
    },
    {
        "name": "chiro",
        "label": "Chiropractic",
        "columns": list(range(119, 130)),  # DO–DY
    },
    {
        "name": "pelvic_health",
        "label": "Pelvic Health",
        "columns": list(range(130, 143)),  # EA–EL
    },
]


# ---------------------------------------------------------------------------
# Main conversion
# ---------------------------------------------------------------------------

def convert(xlsx_path: str, json_path: str) -> dict:
    wb = openpyxl.load_workbook(xlsx_path, data_only=True)
    ws = wb[wb.sheetnames[0]]  # first sheet

    merged = resolve_merged_cells(ws)

    def cell_value(row, col):
        """Get cell value, falling back to merged-cell resolution."""
        if (row, col) in merged:
            return merged[(row, col)]
        return ws.cell(row, col).value

    # ---- Row 2: metric headers (the primary column names) ----
    # ---- Row 3: category (Focus)  ----
    # ---- Row 4: source (EMR, CallHero, etc.) ----
    # ---- Row 5: role / owner ----
    # ---- Row 6-7: metadata / targets ----
    # ---- Row 8+: data rows (date in col A) ----

    # Build column metadata
    col_meta = {}  # 1-based col → dict with header, focus, source, role, key
    for col in range(1, ws.max_column + 1):
        raw_header = cell_value(2, col)
        if raw_header is None:
            continue
        header = str(raw_header).strip()
        key = normalize_header(header)
        col_meta[col] = {
            "header": header,
            "key": key,
            "focus": safe_value(cell_value(3, col)),
            "source": safe_value(cell_value(4, col)),
            "role": safe_value(cell_value(5, col)),
            "target": safe_value(cell_value(6, col)) or safe_value(cell_value(7, col)),
        }

    # ---- Collect data rows ----
    data_rows = []
    for row_num in range(8, ws.max_row + 1):
        date_val = cell_value(row_num, 1)
        if date_val is None:
            continue
        record = {"week_ending": safe_value(date_val)}
        metrics = {}
        for col, meta in col_meta.items():
            if col == 1:
                continue
            v = safe_value(cell_value(row_num, col))
            metrics[meta["key"]] = v
        record["metrics"] = metrics
        data_rows.append(record)

    # ---- Build sectioned metrics per row ----
    def row_to_sections(metrics: dict) -> dict:
        sections = {}
        for sec in SECTIONS:
            sec_data = {}
            has_data = False
            for col in sec["columns"]:
                meta = col_meta.get(col)
                if meta is None:
                    continue
                val = metrics.get(meta["key"])
                if val is not None:
                    has_data = True
                entry = {"value": val}
                if meta["target"]:
                    entry["target"] = meta["target"]
                if meta["source"]:
                    entry["source"] = meta["source"]
                sec_data[meta["key"]] = entry
            if has_data:
                sections[sec["name"]] = {
                    "label": sec["label"],
                    "metrics": sec_data,
                }
        return sections

    # ---- Column reference (all columns with their metadata) ----
    column_reference = {}
    for col, meta in col_meta.items():
        if col == 1:
            continue
        column_reference[col_letter(col - 1)] = {
            "header": meta["header"],
            "key": meta["key"],
            "focus": meta["focus"],
            "source": meta["source"],
            "role": meta["role"],
            "target": meta["target"],
        }

    # ---- Assemble final output ----
    weeks = []
    for row in data_rows:
        week = {
            "week_ending": row["week_ending"],
            "sections": row_to_sections(row["metrics"]),
        }
        weeks.append(week)

    output = {
        "schema": "clinic-scoreboard-v1",
        "description": "Weekly clinic performance scoreboard",
        "column_reference": column_reference,
        "sections_order": [s["name"] for s in SECTIONS],
        "weeks": weeks,
    }

    with open(json_path, "w", encoding="utf-8") as f:
        json.dump(output, f, indent=2, ensure_ascii=False)

    return output


if __name__ == "__main__":
    src = sys.argv[1] if len(sys.argv) > 1 else "Scoreboard Test.xlsx"
    dst = sys.argv[2] if len(sys.argv) > 2 else "output.json"
    result = convert(src, dst)
    print(f"Converted {len(result['weeks'])} weeks → {dst}")
