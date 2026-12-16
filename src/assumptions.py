"""Round-trip the workbook's editable financial inputs through SQLite."""

import hashlib
import json

from .database import FEE_FIELDS, MARKETS, financial_values, validate_settings

SHEET = "Assumptions and Settings"
VERSION_CELL = "M2"
FEE_FIRST, FEE_LAST = 7, 12
MINIMUM_ROWS = {"minimum_profit": (17, "Minimum profit"), "minimum_roi": (18, "Minimum ROI")}


def financial_version(settings):
    contents = json.dumps(financial_values(settings), sort_keys=True)
    return hashlib.sha256(contents.encode("utf-8")).hexdigest()


def read_financial_inputs(book):
    if SHEET not in book:
        return None
    sheet = book[SHEET]
    baseline = sheet[VERSION_CELL].value
    if baseline is None:
        return None  # Workbooks exported before financial inputs were editable.

    def literal(cell):
        if cell.data_type in ("f", "e"):
            raise ValueError(f"{SHEET}!{cell.coordinate} requires a literal numeric assumption")
        return cell.value

    fees = {}
    for cells in sheet.iter_rows(min_row=FEE_FIRST, max_row=FEE_LAST, min_col=2, max_col=7):
        name, *values = cells
        if name.value not in MARKETS or name.value in fees:
            raise ValueError(f"{SHEET} must contain one fee row for every marketplace")
        fees[name.value] = dict(zip(FEE_FIELDS, map(literal, values)))
    ranking = {}
    for key, (row, label) in MINIMUM_ROWS.items():
        if sheet[f"B{row}"].value != label:
            raise ValueError(f"{SHEET} is missing the {label} input")
        ranking[key] = literal(sheet[f"C{row}"])
    return baseline, fees, ranking


def save_financial_inputs(conn, workbook, defaults, current):
    if workbook is None:
        return False
    baseline, fees, ranking = workbook
    proposed = validate_settings({**current, "marketplaces": fees, "ranking": {**current["ranking"], **ranking}})
    if financial_values(proposed) == financial_values(current):
        return False
    if baseline != financial_version(current):
        raise ValueError("Financial assumptions have changed since export. Reconcile edits in a fresh workbook")
    changed = financial_values(proposed)
    base = financial_values(defaults)
    overrides = {
        "marketplaces": {
            name: {key: value for key, value in fields.items() if value != base["marketplaces"][name][key]}
            for name, fields in changed["marketplaces"].items()
        },
        "ranking": {key: value for key, value in changed["ranking"].items() if value != base["ranking"][key]},
    }
    conn.execute("INSERT INTO workspace_metadata VALUES ('financial_overrides', ?) "
                 "ON CONFLICT(key) DO UPDATE SET value=excluded.value", (json.dumps(overrides),))
    return True
