#!/usr/bin/env python3
"""Command-line entry point for Product Sourcing Analysis."""

import argparse
import hashlib
import os
import sqlite3
import sys
import tempfile
from collections import Counter
from contextlib import closing
from datetime import date
from pathlib import Path
from zipfile import BadZipFile

from openpyxl.utils.exceptions import InvalidFileException

from src.assumptions import save_financial_inputs
from src.database import ROOT, apply_fees, connect, effective_settings, initialize, load_settings
from src.demo_data import AS_OF, demo_records, write_demo_data
from src.excel_export import export_workbook
from src.ingestion import (COMPARABLE, INVENTORY, OPPORTUNITY, TARGET, import_records, iso_date,
                           read_records, workspace_records)
from src.inventory import inventory_rows
from src.pricing import analyze_prices
from src.ranking import rank_opportunities

WORKBOOK = "Product_Sourcing_Analysis.xlsx"
LOCAL_OUTPUT = ROOT / ".local" / WORKBOOK
FIXTURE_OUTPUT = ROOT / ".local" / "demo" / WORKBOOK
IMPORTS = (
    ("targets", TARGET, "exact product and condition research targets"),
    ("comparables", COMPARABLE, "marketplace observations"),
    ("opportunities", OPPORTUNITY, "purchase opportunities"),
    ("inventory", INVENTORY, "inventory and completed sales"),
)


def parser():
    cli = argparse.ArgumentParser(description=__doc__)
    cli.add_argument("--db", type=Path, help="SQLite workspace path")
    cli.add_argument("--config", type=Path, default=ROOT / "config" / "settings.json")
    cli.add_argument("--demo-workspace", action="store_true", help="Use the synthetic demo database")
    cli.add_argument("--as-of", metavar="YYYY-MM-DD", help="Report cutoff date")
    commands = cli.add_subparsers(dest="command")
    commands.add_parser("init-db", help="Create a workspace and load the marketplace fee configuration")
    sample = commands.add_parser("generate-demo-data", help="Write reproducible synthetic CSV files")
    sample.add_argument("--directory", type=Path, default=ROOT / ".local" / "fixtures")
    imports = {
        "import-targets": "Register exact product and condition research targets",
        "import-comps": "Import comparable listings from CSV or XLSX",
        "import-opportunities": "Import sourcing opportunities from CSV or XLSX",
        "import-inventory": "Import inventory from CSV or XLSX",
    }
    for command, description in imports.items():
        sub = commands.add_parser(command, help=description)
        sub.add_argument("path", type=Path)
        sub.add_argument("--sheet", help="Input worksheet name (defaults to the active sheet)")
        sub.add_argument("--header-row", type=int, default=1, help="One-based Excel column header row")
    sync = commands.add_parser("sync-workbook", help="Persist sourcing, inventory and financial workbook edits")
    sync.add_argument("path", type=Path)
    commands.add_parser("analyze", help="Summarize matched marketplace pricing evidence")
    commands.add_parser("rank", help="Persist rankings and print the leading opportunities")
    for command, description in (("refresh", "Import research, update SQLite, rank and refresh Excel (default)"),
                                 ("workbook", "Analyze, rank and export the Excel workbook"),
                                 ("demo", "Run the optional isolated synthetic test fixture")):
        sub = commands.add_parser(command, help=description)
        sub.add_argument("--output", type=Path, help="Destination .xlsx file")
        sub.add_argument("--replace-workbook", action="store_true",
                         help="Explicitly replace a workbook with unsynced changes")
        if command == "refresh":
            for name, _, description in IMPORTS:
                sub.add_argument(f"--{name}", type=Path, action="append", default=[],
                                 help=f"CSV or XLSX with {description}. May be repeated")
            sub.add_argument("--sync", type=Path, metavar="WORKBOOK",
                             help="Persist saved workbook edits during the same refresh")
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
    reserved = LOCAL_OUTPUT if mode == "demo" else FIXTURE_OUTPUT
    if output == reserved.resolve():
        raise ValueError("Operational and fixture exports require separate output files")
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


def record_edits(conn, count):
    if count:
        conn.execute("DELETE FROM analysis_results")


def seed_demo(conn):
    if conn.execute("SELECT 1 FROM workspace_metadata WHERE key = 'seeded'").fetchone():
        return
    for records, fields in zip(demo_records().values(), (COMPARABLE, OPPORTUNITY, INVENTORY)):
        import_records(conn, enumerate(records, 2), fields, "demo")
    conn.execute("INSERT INTO workspace_metadata VALUES ('seeded', 'true')")


def sync_workbook(conn, path, mode, defaults):
    path = path.resolve()
    contents = path.read_bytes()
    opportunities, inventory, financial = workspace_records(contents, mode)
    updated_opportunities = import_records(conn, opportunities, OPPORTUNITY, mode, workbook=True)
    updated_inventory = import_records(conn, inventory, INVENTORY, mode, workbook=True)
    changed = save_financial_inputs(conn, financial, defaults, effective_settings(conn, defaults))
    record_edits(conn, updated_opportunities + updated_inventory + changed)
    record_export(conn, path, digest(contents))
    return f"Synced {updated_opportunities} sourcing and {updated_inventory} inventory changes, financial inputs {'updated' if changed else 'unchanged'}"


def coverage_summary(prices):
    if not prices:
        return "No research targets or comparable observations are available at this cutoff."
    gaps = Counter(row["gap"] for rows in prices.values() for row in rows)
    detail = ", ".join(f"{label.lower()} {count}" for label, count in sorted(gaps.items()))
    return f"Research coverage across {sum(gaps.values())} product-condition-market comparisons: {detail}."


def main(argv=None):
    cli = parser()
    args = cli.parse_args(argv)
    command = args.command or "refresh"
    mode = "demo" if args.demo_workspace or command in ("demo", "reset-demo") else "personal"
    db = args.db or ROOT / ".local" / ("demo.sqlite" if mode == "demo" else "workspace.sqlite")
    try:
        if command == "generate-demo-data":
            for name, count in write_demo_data(args.directory).items():
                print(f"{args.directory / name} | {count:,} synthetic records")
            return 0
        if command == "reset-demo" and not args.yes:
            raise ValueError("Pass --yes to confirm deletion of records in the synthetic database")
        defaults = load_settings(args.config)
        as_of = iso_date(args.as_of or (AS_OF if mode == "demo" else date.today().isoformat()), "as_of")
        if command == "reset-demo" and not db.is_file():
            raise ValueError(f"{db} does not exist")
        messages = []
        with closing(connect(db)) as conn, conn:
            initialize(conn, defaults, mode)
            conn.execute("BEGIN IMMEDIATE")
            if command == "init-db":
                print(f"Initialized {mode} workspace at {db}")
            elif command == "reset-demo":
                for table in ("analysis_results", "sales_transactions", "inventory", "sourcing_opportunities",
                              "comparable_listings", "research_targets", "products"):
                    conn.execute(f"DELETE FROM {table}")
                conn.execute("DELETE FROM workspace_metadata WHERE key IN ('seeded', 'demo_edited', 'financial_overrides')")
                print(f"Cleared synthetic records in {db}. Existing workbooks remain on disk")
            elif command in ("import-targets", "import-comps", "import-opportunities", "import-inventory"):
                if args.header_row < 1:
                    raise ValueError("--header-row must be at least 1")
                fields = {"import-targets": TARGET, "import-comps": COMPARABLE, "import-opportunities": OPPORTUNITY,
                          "import-inventory": INVENTORY}[command]
                records = read_records(args.path, fields, args.sheet, args.header_row)
                count = import_records(conn, records, fields, mode)
                record_edits(conn, count)
                print(f"{count:,} records inserted or updated")
            elif command == "sync-workbook":
                sync_message = sync_workbook(conn, args.path, mode, defaults)
                apply_fees(conn, effective_settings(conn, defaults))
                messages.append(sync_message)
            else:
                if command == "demo":
                    seed_demo(conn)
                if command == "refresh":
                    for name, fields, _ in IMPORTS:
                        for path in getattr(args, name, ()):
                            try:
                                count = import_records(conn, read_records(path, fields), fields, mode)
                            except ValueError as exc:
                                raise ValueError(f"{path}: {exc}") from exc
                            messages.append(f"{path.name}: {count:,} {name} inserted or updated")
                    if getattr(args, "sync", None):
                        messages.append(sync_workbook(conn, args.sync, mode, defaults))
                settings = effective_settings(conn, defaults)
                apply_fees(conn, settings)
                prices = analyze_prices(conn, as_of, settings["pricing"])
                if command == "analyze":
                    rows = [row for group in prices.values() for row in group]
                    print(f"{len(prices):,} product-condition pairs, {len(rows):,} marketplace comparisons, "
                          f"{sum(row['estimate'] is not None for row in rows):,} price estimates as of {as_of}")
                    print(coverage_summary(prices))
                    return 0
                ranked = rank_opportunities(conn, prices, settings, as_of)
                if command == "rank":
                    print(f"{len(ranked):,} opportunities ranked as of {as_of}")
                    for row in ranked[:10]:
                        print(f"{row['rank']:>2}  {row['title']} | {row['points']:5.2f} | "
                              f"{row['decision']} | {row['marketplace'] or 'Unavailable'}")
                    return 0
                inventory = inventory_rows(conn, prices, as_of, settings["inventory"]["aging_days"])
                default_output = LOCAL_OUTPUT if mode == "personal" else FIXTURE_OUTPUT
                output = getattr(args, "output", None) or getattr(args, "sync", None) or default_output
                save_workbook(conn, output, mode, settings, as_of, prices, ranked, inventory,
                              getattr(args, "replace_workbook", False))
                messages.extend([
                    f"{len(ranked):,} opportunities ranked, {len(inventory):,} inventory records, "
                    f"{len(prices):,} product-condition pairs",
                    coverage_summary(prices),
                    f"Workbook: {output.resolve()}",
                ])
        for message in messages:
            print(message)
        return 0
    except (OSError, ValueError, TypeError, KeyError, sqlite3.Error, BadZipFile, InvalidFileException) as error:
        print(f"Error: {error}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    sys.exit(main())
