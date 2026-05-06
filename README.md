# Clinic Scoreboard — XLSX → JSON Converter

## How to Run

```bash
pip install -r requirements.txt
python convert.py "Scoreboard Test.xlsx" output.json
```

Optionally pass custom input/output paths as arguments.

## JSON Structure

The output is organized into **weeks** (one per data row), each containing **sections** of related metrics. This mirrors how a clinic manager would think about the scoreboard — not 140 flat columns, but grouped concepts like "Financial", "Phone Performance", "PT (Physiotherapy)", etc.

```json
{
  "schema": "clinic-scoreboard-v1",
  "column_reference": {
    "B": {
      "header": "Total Revenue \n- All Services",
      "key": "total_revenue_all_services",
      "focus": "Financial",
      "source": "EMR",
      "role": "J"
    }
  },
  "weeks": [
    {
      "week_ending": "2026-02-16T00:00:00",
      "sections": {
        "financial": {
          "label": "Financial",
          "metrics": {
            "total_revenue_all_services": {
              "value": 40454.28,
              "source": "EMR"
            }
          }
        },
        "phone_performance": {
          "label": "Phone Performance",
          "metrics": {
            "total_calls_5530": { "value": 255, "source": "CallHero" },
            "answer_rate": { "value": 0.93, "source": "CallHero" }
          }
        }
      }
    }
  ]
}
```

### Why this shape?

- **`column_reference`** — A full lookup of every column's original header, snake_case key, focus area, data source, and responsible role. Any consumer can trace a metric back to its spreadsheet column.
- **`sections`** — Metrics are grouped by business domain (Financial, Phone Performance, PT, RMT, etc.). A dashboard or LLM can pull just `weeks[0].sections.phone_performance` without scanning 140 keys.
- **Flat within sections** — Inside each section, metrics are a simple `{key: {value, source?, target?}}` map. Easy to iterate, filter, or display.
- **Preserves metadata** — Focus area, source system (EMR, CallHero, etc.), and role/owner are retained per metric so consumers know provenance.

## Messy Bits & Trade-offs

| Issue | Decision |
|-------|----------|
| **Merged cells** (e.g. "PHONE PERFORMANCE" spanning AJ1:AP1) | Resolved by propagating the top-left value across the entire merge range. No data is lost. |
| **Multi-line headers** (`"Total Revenue \n- All Services"`) | Normalized to snake_case keys (`total_revenue_all_services`) while preserving the original header text in `column_reference`. |
| **Empty / spacer columns** (S, X, etc.) | Skipped — no metric header means no data to preserve. The column reference excludes them too. |
| **Formulas** | Opened with `data_only=True` so formula cells resolve to their cached values. If a formula had no cached result (e.g. `#REF!` errors), that error string is preserved as the value. |
| **Percentage columns** (stored as 0–1 decimals) | Left as raw numbers. The column headers and focus area make the semantics clear; converting to string percentages would lose numeric queryability. |
| **Row 6-7 metadata** (targets, notes) | Captured as the `target` field on each column's metadata when present. |
| **Mixed data types** (dates, floats, strings, errors) | Dates → ISO 8601 strings. Numbers kept as numbers. Errors kept as strings. Nulls → `null`. |

## What would I do with Another Two Hours

1. **Auto-detect sections** — Currently the section → column mapping is hardcoded after inspecting the sheet. A more robust approach would parse the group-header row (row 3 "Focus" tags) to auto-cluster columns.
3. **Diff / trend computation** — Add week-over-week deltas and rolling averages directly in the JSON so consumers don't have to compute them.
4. **Schema validation** — Add a JSON Schema file that the output can be validated against.
5. **Multi-sheet support** — Handle workbooks with multiple sheets (currently only reads the first).
6. **Tests** — Unit tests for header normalization, merged-cell resolution, and round-trip data integrity checks.
