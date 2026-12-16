"""Typed CSV and Excel adapters with transactional, stable-ID imports."""

import csv
import hashlib
import json
import math
import sqlite3
import unicodedata
from datetime import date, datetime
from io import BytesIO
from pathlib import Path
from urllib.parse import urlsplit

from openpyxl import load_workbook

from .database import CONDITIONS, MARKETS, STATUSES, marketplace_ids

PRODUCT = ("product_id", "title", "brand", "model", "category", "size")
TARGET = (*PRODUCT, "condition")
COMPARABLE = ("listing_id", *PRODUCT, "condition", "marketplace", "asking_price", "sold_price",
              "shipping_cost", "currency", "listing_date", "sale_date", "status",
              "observation_date", "source_url", "source_type", "evidence_ref")
OPPORTUNITY = ("opportunity_id", "product_id", "condition", "purchase_price",
               "acquisition_expenses", "source", "notes")
INVENTORY = ("inventory_id", "product_id", "condition", "purchase_date", "purchase_price",
             "acquisition_expenses", "listing_date", "asking_price", "marketplace", "status",
             "sale_date", "sale_price", "actual_expenses", "planned_net_profit", "notes")
INVENTORY_CORE = INVENTORY[:10] + INVENTORY[13:]
SALE = ("sale_date", "sale_price", "actual_expenses")
SOURCES = ("Synthetic", "Manual", "Public Listing", "Authorized Export", "Authorized API")
OPTIONAL = {"sold_price", "sale_date", "source_url", "source", "notes", "planned_net_profit",
            "sale_price", "actual_expenses", "record_version", "evidence_ref"}


def clean(value):
    return " ".join(unicodedata.normalize("NFKC", value).split())


def product_key(row):
    return json.dumps([clean(row[key]).casefold() for key in PRODUCT[2:]], ensure_ascii=False)


def string(value, field, optional=False, max_length=500):
    if value is None or (isinstance(value, str) and not value.strip()):
        if optional:
            return None
        raise ValueError(f"{field} is required")
    if not isinstance(value, str):
        raise ValueError(f"{field} must be stored as text")
    value = value.strip()
    if len(value) > max_length or any(ord(char) < 32 and char not in "\t\n\r" for char in value):
        raise ValueError(f"{field} has invalid characters or exceeds {max_length} characters")
    return value


def choice(value, field, choices, optional=False):
    value = string(value, field, optional)
    if value is None:
        return None
    for candidate in choices:
        if clean(value).casefold() == candidate.casefold():
            return candidate
    raise ValueError(f"{field} must be one of {', '.join(choices)}")


def money(value, field, optional=False, minimum=0):
    if value is None or value == "":
        if optional:
            return None
        raise ValueError(f"{field} is required (enter 0 for no cost)")
    try:
        if isinstance(value, bool):
            raise ValueError
        amount = float(value)
        if not math.isfinite(amount) or not minimum <= amount <= 1e9:
            raise ValueError
        if not math.isclose(amount, round(amount, 2), abs_tol=0.000001, rel_tol=0):
            raise ValueError
    except (ValueError, TypeError, OverflowError) as exc:
        raise ValueError(f"{field} must be a currency amount from {minimum:g} to 1 billion") from exc
    return round(amount, 2) or 0.0


def iso_date(value, field, optional=False):
    if value is None or value == "":
        if optional:
            return None
        raise ValueError(f"{field} is required")
    if isinstance(value, datetime):
        value = value.date()
    try:
        parsed = value if isinstance(value, date) else date.fromisoformat(value)
    except (TypeError, ValueError) as exc:
        raise ValueError(f"{field} must be an Excel date or YYYY-MM-DD") from exc
    if not date(1901, 1, 1) <= parsed <= date(2200, 12, 31):
        raise ValueError(f"{field} falls outside the supported date range (1901–2200)")
    return parsed.isoformat()


def headers(values, fields, label, inventory=False):
    names = [str(value or "").strip().lower().replace(" ", "_") for value in values]
    supplied = [name for name in names if name]
    required = set(fields) - OPTIONAL
    if "listing_id" in fields:
        required -= {"asking_price", "shipping_cost", "listing_date"}
    if inventory:
        required -= {"listing_date", "asking_price", "marketplace"}
    missing = required - set(supplied)
    if missing:
        raise ValueError(f"{label} is missing columns: {', '.join(sorted(missing))}")
    if len(set(supplied)) != len(supplied):
        raise ValueError(f"{label} contains duplicate column names")
    return names


def read_xlsx(sheet, fields, header_row=1):
    rows = sheet.iter_rows(min_row=header_row)
    header = next(rows, ())
    names = headers([cell.value for cell in header], fields, sheet.title, "inventory_id" in fields)
    accepted = set(fields) | {"record_version"}
    for line, cells in enumerate(rows, header_row + 1):
        record = {}
        for name, cell in zip(names, cells):
            if name in accepted:
                if cell.data_type in ("f", "e"):
                    raise ValueError(f"{sheet.title} row {line}: enter a plain value in {name}")
                record[name] = cell.value
        if any(value is not None and value != "" for value in record.values()):
            yield line, record


def read_records(path, fields, sheet_name=None, header_row=1):
    path = Path(path)
    if path.suffix.lower() == ".csv":
        with path.open(newline="", encoding="utf-8-sig") as file:
            reader = csv.reader(file)
            names = headers(next(reader, []), fields, path.name, "inventory_id" in fields)
            for line, values in enumerate(reader, 2):
                if any(value.strip() for value in values):
                    if len(values) != len(names):
                        raise ValueError(f"{path.name} row {line}: unexpected number of columns")
                    yield line, dict(zip(names, values))
    elif path.suffix.lower() == ".xlsx":
        book = load_workbook(path, read_only=True, data_only=False, keep_links=False)
        try:
            if sheet_name and sheet_name not in book:
                raise ValueError(f"Workbook is missing the {sheet_name} sheet")
            yield from read_xlsx(book[sheet_name] if sheet_name else book.active, fields, header_row)
        finally:
            book.close()
    else:
        raise ValueError("Use a .csv or .xlsx file")


def workspace_records(contents, mode):
    from .assumptions import read_financial_inputs

    book = load_workbook(BytesIO(contents), read_only=True, data_only=False, keep_links=False)
    try:
        if not {"Executive Dashboard", "Purchasing Decisions", "Inventory Management"} <= set(book.sheetnames):
            raise ValueError("Use a generated Product Sourcing Analysis workbook")
        marker = book["Executive Dashboard"]["B5"].value or ""
        if ("SYNTHETIC" in marker) != (mode == "demo"):
            raise ValueError("The workbook and SQLite workspace have different data modes")
        return (list(read_xlsx(book["Purchasing Decisions"], OPPORTUNITY, 6)),
                list(read_xlsx(book["Inventory Management"], INVENTORY, 6)),
                read_financial_inputs(book))
    finally:
        book.close()


def version(row, fields):
    if row is None:
        return None
    payload = json.dumps([row[field] for field in fields], ensure_ascii=False)
    return hashlib.sha256(payload.encode("utf-8")).hexdigest()


def normalize_product(raw):
    row = {key: string(raw.get(key), key) for key in PRODUCT}
    for key in PRODUCT[1:]:
        row[key] = clean(row[key])
    return row


def normalize_listing(raw):
    row = normalize_product(raw)
    row.update(
        listing_id=string(raw.get("listing_id"), "listing_id"),
        condition=choice(raw.get("condition"), "condition", CONDITIONS),
        marketplace=choice(raw.get("marketplace"), "marketplace", MARKETS),
        asking_price=money(raw.get("asking_price"), "asking_price", optional=True, minimum=0.01),
        sold_price=money(raw.get("sold_price"), "sold_price", optional=True, minimum=0.01),
        shipping_cost=money(raw.get("shipping_cost"), "shipping_cost", optional=True),
        currency=choice(raw.get("currency"), "currency", ("USD",)),
        listing_date=iso_date(raw.get("listing_date"), "listing_date", optional=True),
        sale_date=iso_date(raw.get("sale_date"), "sale_date", optional=True),
        status=choice(raw.get("status"), "status", ("Active", "Sold")),
        observation_date=iso_date(raw.get("observation_date"), "observation_date"),
        source_url=string(raw.get("source_url"), "source_url", optional=True, max_length=2000),
        source_type=choice(raw.get("source_type"), "source_type", SOURCES),
        evidence_ref=string(raw.get("evidence_ref"), "evidence_ref", optional=True),
    )
    if row["source_url"]:
        url = urlsplit(row["source_url"])
        if url.scheme not in ("http", "https") or not url.hostname or url.username or url.password:
            raise ValueError("source_url must be a public HTTP(S) address without credentials")
    if row["source_type"] == "Public Listing" and not row["source_url"]:
        raise ValueError("Public Listing requires a source_url")
    if row["listing_date"] and row["listing_date"] > row["observation_date"]:
        raise ValueError("listing_date must be on or before observation_date")
    if row["status"] == "Active" and (row["sale_date"] is not None or row["sold_price"] is not None):
        raise ValueError("Active listings cannot have sale fields")
    if row["sale_date"] and (row["sale_date"] > row["observation_date"]
                            or row["listing_date"] and row["sale_date"] < row["listing_date"]):
        raise ValueError("sale_date must be between the known listing and observation dates")
    return row


def save_product(conn, row):
    product = conn.execute("SELECT * FROM products WHERE product_id = ?", (row["product_id"],)).fetchone()
    key = product_key(row)
    if product is None:
        conn.execute("INSERT INTO products VALUES (?, ?, ?, ?, ?, ?, ?)",
                     (*[row[field] for field in PRODUCT], key))
    elif product["match_key"] != key:
        raise ValueError(f"product_id {row['product_id']} has conflicting brand, model, category or size")


def save_listing(conn, row, markets, mode):
    if (row["source_type"] == "Synthetic") != (mode == "demo"):
        raise ValueError(f"Source type {row['source_type']} is incompatible with the {mode} workspace")
    save_product(conn, row)
    prior = conn.execute("SELECT * FROM listing_details WHERE listing_id = ?", (row["listing_id"],)).fetchone()
    fields = tuple(field for field in COMPARABLE if field not in PRODUCT[1:])
    if prior is not None:
        if row["observation_date"] == prior["observation_date"]:
            # Same-day evidence may fill blanks while preserving known facts.
            enrich = {"asking_price", "sold_price", "shipping_cost", "listing_date", "sale_date",
                      "source_url", "evidence_ref"}
            for field in enrich:
                if row[field] is None:
                    row[field] = prior[field]
            compatible = all(prior[field] == row[field] or (field in enrich and prior[field] is None)
                             for field in fields)
        else:
            identity = ("product_id", "marketplace", "currency")
            same_identity = all(prior[field] == row[field] for field in identity)
            compatible_dates = (not prior["listing_date"] or not row["listing_date"]
                                or prior["listing_date"] == row["listing_date"])
            same_sale = row["status"] == "Sold" and all(
                prior[key] is None or row[key] is None or prior[key] == row[key] for key in ("sale_date", "sold_price")
            )
            compatible = (row["observation_date"] > prior["observation_date"] and same_identity
                          and compatible_dates and (prior["status"] == "Active" or same_sale))
            for field in ("listing_date", "sale_date", "sold_price"):
                if row[field] is None:
                    row[field] = prior[field]
        if not compatible:
            raise ValueError(f"conflicting duplicate listing_id {row['listing_id']}")
        if all(prior[field] == row[field] for field in fields):
            return False
    values = {field: row[field] for field in fields}
    values["marketplace_id"] = markets[values.pop("marketplace")]
    upsert(conn, "comparable_listings", values, "listing_id")
    return True


def upsert(conn, table, values, key):
    # Table and column names come from this module's field definitions.
    columns = ", ".join(values)
    placeholders = ", ".join("?" for _ in values)
    assignments = ", ".join(f"{field}=excluded.{field}" for field in values if field != key)
    conn.execute(f"INSERT INTO {table} ({columns}) VALUES ({placeholders}) "
                 f"ON CONFLICT({key}) DO UPDATE SET {assignments}", tuple(values.values()))


def normalize_input(raw, fields):
    row = {key: string(raw.get(key), key) for key in (fields[0], "product_id")}
    row.update(
        condition=choice(raw.get("condition"), "condition", CONDITIONS),
        purchase_price=money(raw.get("purchase_price"), "purchase_price"),
        acquisition_expenses=money(raw.get("acquisition_expenses"), "acquisition_expenses"),
        notes=string(raw.get("notes"), "notes", optional=True),
    )
    if fields == OPPORTUNITY:
        row["source"] = string(raw.get("source"), "source", optional=True)
        return row
    row.update(
        status=choice(raw.get("status"), "status", STATUSES),
        purchase_date=iso_date(raw.get("purchase_date"), "purchase_date"),
        listing_date=iso_date(raw.get("listing_date"), "listing_date", optional=True),
        asking_price=money(raw.get("asking_price"), "asking_price", optional=True, minimum=0.01),
        marketplace=choice(raw.get("marketplace"), "marketplace", MARKETS, optional=True),
        sale_date=iso_date(raw.get("sale_date"), "sale_date", optional=True),
        sale_price=money(raw.get("sale_price"), "sale_price", optional=True, minimum=0.01),
        actual_expenses=money(raw.get("actual_expenses"), "actual_expenses", optional=True),
        planned_net_profit=money(raw.get("planned_net_profit"), "planned_net_profit", optional=True,
                                 minimum=-1e9),
    )
    if row["listing_date"] and row["listing_date"] < row["purchase_date"]:
        raise ValueError("listing_date must be on or after purchase_date")
    if row["status"] in ("Listed", "Sold") and any(
        row[key] is None for key in ("listing_date", "asking_price", "marketplace")
    ):
        raise ValueError("Listed and Sold require listing_date, asking_price and marketplace")
    if row["status"] == "Sold":
        if any(row[key] is None for key in SALE) or row["sale_date"] < row["listing_date"]:
            raise ValueError("Sold requires sale_date on or after listing_date, sale_price and actual_expenses")
    elif any(row[key] is not None for key in SALE):
        raise ValueError("Sale fields require Sold status")
    return row


def save_input(conn, row, fields, markets, record_version, workbook):
    table, source = (("sourcing_opportunities", "sourcing_opportunities") if fields == OPPORTUNITY
                     else ("inventory", "inventory_details"))
    key = fields[0]
    prior = conn.execute(f"SELECT * FROM {source} WHERE {key} = ?", (row[key],)).fetchone()
    if prior is not None and all(prior[field] == row[field] for field in fields):
        return False
    if workbook and record_version != version(prior, fields):
        raise ValueError(f"{row[key]} has a stale or missing record version. Reconcile against a fresh export")
    if fields == OPPORTUNITY:
        upsert(conn, table, row, key)
    else:
        values = {field: row[field] for field in INVENTORY_CORE}
        values["marketplace_id"] = markets.get(values.pop("marketplace"))
        sales_values = {key: row[key], **{field: row[field] for field in SALE}}
        sold = row["status"] == "Sold"
        sale_first = sold and prior is not None and prior["sale_date"] is not None and row["listing_date"] > prior["sale_date"]
        if sale_first:
            upsert(conn, "sales_transactions", sales_values, key)
        upsert(conn, table, values, key)
        if sold and not sale_first:
            upsert(conn, "sales_transactions", sales_values, key)
    return True


def import_records(conn, records, fields, mode, workbook=False):
    markets = marketplace_ids(conn)
    seen = set()
    changed = 0
    for line, raw in records:
        try:
            if fields == COMPARABLE:
                row = normalize_listing(raw)
            elif fields == TARGET:
                row = normalize_product(raw)
                row["condition"] = choice(raw.get("condition"), "condition", CONDITIONS)
            else:
                row = normalize_input(raw, fields)
            identifier = (row["product_id"], row["condition"]) if fields == TARGET else row[fields[0]]
            if identifier in seen:
                raise ValueError(f"duplicate {fields[0]} {identifier} within this file")
            seen.add(identifier)
            if fields == COMPARABLE:
                changed += save_listing(conn, row, markets, mode)
            elif fields == TARGET:
                save_product(conn, row)
                changed += conn.execute("INSERT OR IGNORE INTO research_targets VALUES (?, ?)", identifier).rowcount
            else:
                changed += save_input(conn, row, fields, markets, raw.get("record_version") or None, workbook)
        except (ValueError, TypeError) as exc:
            raise ValueError(f"Row {line}: {exc}") from exc
        except sqlite3.IntegrityError as exc:
            raise ValueError(f"Row {line} ({identifier}): {exc}") from exc
    return changed
