#!/usr/bin/env python3
"""Command-line entry point for Product Sourcing Analysis."""

import argparse
import hashlib
import os
import sqlite3
import sys
import tempfile
from contextlib import closing
from datetime import date
from pathlib import Path
from zipfile import BadZipFile

from openpyxl.utils.exceptions import InvalidFileException

from src.database import ROOT, apply_fees, connect, initialize, workspace_mode
from src.database import load_settings
from src.demo_data import AS_OF, demo_records, write_demo_data
from src.excel_export import export_workbook
from src.ingestion import (COMPARABLE, INVENTORY, OPPORTUNITY, import_records, iso_date,
                           read_records, workspace_records)
from src.inventory import inventory_rows
from src.pricing import analyze_prices
from src.ranking import rank_opportunities

WORKBOOK = "Product_Sourcing_Analysis.xlsx"
DEMO_OUTPUT = ROOT / "outputs" / WORKBOOK
LOCAL_OUTPUT = ROOT / ".local" / WORKBOOK
DEMO_WORKING_OUTPUT = ROOT / ".local" / "demo" / WORKBOOK


def parser():
    cli = argparse.ArgumentParser(description=__doc__)
    cli.add_argument("--db", type=Path, help="SQLite workspace path")
    cli.add_argument("--config", type=Path, default=ROOT / "config" / "settings.json")
    cli.add_argument("--demo-workspace", action="store_true", help="Use the synthetic demo database")
    cli.add_argument("--as-of", metavar="YYYY-MM-DD", help="Report cutoff date")
    commands = cli.add_subparsers(dest="command", required=True)
    commands.add_parser("init-db", help="Create a workspace and load the marketplace fee configuration")
    sample = commands.add_parser("generate-demo-data", help="Write reproducible synthetic CSV files")
    sample.add_argument("--directory", type=Path, default=ROOT / "data" / "sample")
    imports = {
        "import-comps": "Import comparable listings from CSV or XLSX",
        "import-opportunities": "Import sourcing opportunities from CSV or XLSX",
        "import-inventory": "Import inventory from CSV or XLSX",
    }
    for command, description in imports.items():
        sub = commands.add_parser(command, help=description)
        sub.add_argument("path", type=Path)
        sub.add_argument("--sheet", help="Input worksheet name (defaults to the active sheet)")
        sub.add_argument("--header-row", type=int, default=1, help="One-based Excel column header row")
    sync = commands.add_parser("sync-workbook", help="Import both input tables from a generated workbook")
    sync.add_argument("path", type=Path)
    commands.add_parser("analyze", help="Summarize matched marketplace pricing evidence")
    commands.add_parser("rank", help="Persist rankings and print the leading opportunities")
    for command, description in (("workbook", "Analyze, rank and export the Excel workbook"),
                                 ("demo", "Seed and run the complete synthetic demonstration")):
        sub = commands.add_parser(command, help=description)
        sub.add_argument("--output", type=Path, help="Destination .xlsx file")
        sub.add_argument("--replace-workbook", action="store_true",
                         help="Explicitly replace a workbook with unsynced changes")
    reset = commands.add_parser("reset-demo", help="Clear only the synthetic workspace records")
    reset.add_argument("--yes", action="store_true", help="Confirm deletion of the demo workspace records")
    return cli


def digest(contents):
    return hashlib.sha256(contents).hexdigest()


def current_digest(path):
    return digest(path.read_bytes()) if path.exists() else None


def record_export(conn, path, fingerprint):
    conn.execute("INSERT INTO workbook_exports VALUES (?, ?) ON CONFLICT(path) DO UPDATE SET digest=excluded.digest",
                 (str(path), fingerprint))


def save_workbook(conn, output, mode, settings, as_of, prices, rankings, inventory, replace):
    output = output.resolve()
    if output.suffix.lower() != ".xlsx":
        raise ValueError("Workbook destination must end in .xlsx")
    if output == DEMO_OUTPUT.resolve() and (mode == "personal" or demo_has_edits(conn)):
        raise ValueError("Choose a private output path for edited workspace records")
    published = conn.execute("SELECT digest FROM workbook_exports WHERE path = ?", (str(output),)).fetchone()
    old = current_digest(output)
    output.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.NamedTemporaryFile(prefix=".sourcing-", suffix=".xlsx", dir=output.parent, delete=False) as handle:
        temp = Path(handle.name)
    try:
        export_workbook(temp, conn, as_of, mode, settings, prices, rankings, inventory)
        new = current_digest(temp)
        if current_digest(output) != old:
            raise ValueError(f"{output} changed during export. Save and sync the latest copy")
        if old != new:
            if old is not None and not replace and (published is None or published["digest"] != old):
                raise ValueError(f"{output} has unrecognized changes. Sync it first or choose a new output path")
            os.replace(temp, output)
        record_export(conn, output, new)
    finally:
        if temp.exists():
            temp.unlink()


def demo_has_edits(conn):
    return conn.execute("SELECT 1 FROM workspace_metadata WHERE key = 'demo_edited'").fetchone() is not None


def record_edits(conn, mode, count):
    if count:
        conn.execute("DELETE FROM analysis_results")
        if mode == "demo":
            conn.execute("INSERT OR IGNORE INTO workspace_metadata VALUES ('demo_edited', 'true')")


def seed_demo(conn):
    if conn.execute("SELECT 1 FROM workspace_metadata WHERE key = 'seeded'").fetchone():
        return
    for records, fields in zip(demo_records().values(), (COMPARABLE, OPPORTUNITY, INVENTORY)):
        import_records(conn, enumerate(records, 2), fields, "demo")
    conn.execute("INSERT INTO workspace_metadata VALUES ('seeded', 'true')")


def main(argv=None):
    cli = parser()
    args = cli.parse_args(argv)
    command = args.command
    mode = "demo" if args.demo_workspace or command in ("demo", "reset-demo") else "personal"
    db = args.db or ROOT / ".local" / ("demo.sqlite" if mode == "demo" else "workspace.sqlite")
    try:
        if command == "generate-demo-data":
            for name, count in write_demo_data(args.directory).items():
                print(f"{args.directory / name} | {count:,} synthetic records")
            return 0
        if command == "reset-demo" and not args.yes:
            raise ValueError("Pass --yes to confirm deletion of records in the synthetic database")
        settings = load_settings(args.config)
        as_of = iso_date(args.as_of or (AS_OF if mode == "demo" else date.today().isoformat()), "as_of")
        if command not in ("init-db", "demo") and not db.is_file():
            raise ValueError(f"{db} does not exist. Run init-db or demo first")
        with closing(connect(db)) as conn, conn:
            if command in ("init-db", "demo"):
                initialize(conn, settings, mode)
            conn.execute("BEGIN IMMEDIATE")
            if not workspace_mode(conn, mode):
                raise ValueError(f"{db} is not a {mode} workspace")
            if command == "init-db":
                print(f"Initialized {mode} workspace at {db}")
            elif command == "reset-demo":
                for table in ("analysis_results", "sales_transactions", "inventory", "sourcing_opportunities",
                              "comparable_listings", "products"):
                    conn.execute(f"DELETE FROM {table}")
                conn.execute("DELETE FROM workspace_metadata WHERE key IN ('seeded', 'demo_edited')")
                print(f"Cleared synthetic records in {db}. Existing workbooks remain on disk")
            elif command in ("import-comps", "import-opportunities", "import-inventory"):
                if args.header_row < 1:
                    raise ValueError("--header-row must be at least 1")
                fields = {"import-comps": COMPARABLE, "import-opportunities": OPPORTUNITY,
                          "import-inventory": INVENTORY}[command]
                records = read_records(args.path, fields, args.sheet, args.header_row)
                count = import_records(conn, records, fields, mode)
                record_edits(conn, mode, count)
                print(f"{count:,} records inserted or updated")
            elif command == "sync-workbook":
                path = args.path.resolve()
                contents = path.read_bytes()
                opportunities, inventory = workspace_records(contents)
                updated_opportunities = import_records(conn, opportunities, OPPORTUNITY, mode, workbook=True)
                updated_inventory = import_records(conn, inventory, INVENTORY, mode, workbook=True)
                record_edits(conn, mode, updated_opportunities + updated_inventory)
                record_export(conn, path, digest(contents))
                print(f"Synced {updated_opportunities} sourcing and {updated_inventory} inventory changes")
            else:
                if command == "demo":
                    seed_demo(conn)
                apply_fees(conn, settings)
                prices = analyze_prices(conn, as_of, settings["pricing"])
                if command == "analyze":
                    rows = [row for group in prices.values() for row in group]
                    print(f"{len(prices):,} product-condition pairs, {len(rows):,} marketplace comparisons, "
                          f"{sum(row['estimate'] is not None for row in rows):,} price estimates as of {as_of}")
                    return 0
                ranked = rank_opportunities(conn, prices, settings, as_of)
                if command == "rank":
                    print(f"{len(ranked):,} opportunities ranked as of {as_of}")
                    for row in ranked[:10]:
                        print(f"{row['rank']:>2}  {row['title']} | {row['points']:5.2f} | "
                              f"{row['decision']} | {row['marketplace'] or 'Unavailable'}")
                    return 0
                inventory = inventory_rows(conn, prices, as_of, settings["inventory"]["aging_days"])
                if mode == "personal":
                    default_output = LOCAL_OUTPUT
                elif command == "demo" and not demo_has_edits(conn):
                    default_output = DEMO_OUTPUT
                else:
                    default_output = DEMO_WORKING_OUTPUT
                output = args.output or default_output
                save_workbook(conn, output, mode, settings, as_of, prices, ranked, inventory,
                              args.replace_workbook)
                print(f"{len(ranked):,} opportunities ranked, {len(inventory):,} inventory records, "
                      f"{len(prices):,} matched product-condition pairs")
                print(f"Workbook: {output.resolve()}")
        return 0
    except (OSError, ValueError, TypeError, KeyError, sqlite3.Error, BadZipFile, InvalidFileException) as error:
        print(f"Error: {error}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    sys.exit(main())
