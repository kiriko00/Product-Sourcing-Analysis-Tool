from contextlib import closing
import csv
import shutil

import pytest
from openpyxl import load_workbook

from main import LOCAL_OUTPUT, main
from src.database import MARKETS, connect
from src.excel_export import SHEETS
from src.ingestion import COMPARABLE, INVENTORY, OPPORTUNITY, TARGET


def columns(sheet):
    return {cell.value.lower().replace(" ", "_"): cell.column
            for cell in sheet[6] if isinstance(cell.value, str)}


def set_input(sheet, row, field, value):
    sheet.cell(row, columns(sheet)[field]).value = value


def inspect(path):
    book = load_workbook(path, data_only=False)
    assert tuple(book.sheetnames) == SHEETS
    assert book.active.title == SHEETS[0]
    assert book.calculation.calcMode == "autoNoTable"
    assert len(book[SHEETS[0]]._charts) == 2
    assert book[SHEETS[0]]["B9"].data_type == "f"
    for name in SHEETS[1:6]:
        assert book[name].tables and book[name].freeze_panes
    for name, expected in ((SHEETS[2], OPPORTUNITY), (SHEETS[3], INVENTORY), (SHEETS[4], COMPARABLE)):
        assert set(expected) <= set(columns(book[name]))
    for name, expected in ((SHEETS[2], ("est._roi", "est._net_profit", "score", "rank", "recommendation")),
                           (SHEETS[3], ("acquisition_cost", "realized_profit", "actual_roi"))):
        assert all(book[name].cell(7, columns(book[name])[key]).data_type == "f" for key in expected)
        assert len(book[name].data_validations.dataValidation) >= 4
        assert len(book[name].conditional_formatting) >= 1
    book.close()


def test_end_to_end_demo_workflow_with_round_trip_and_stale_edit_protection(tmp_path):
    db = tmp_path / "demo.sqlite"
    report = tmp_path / "report.xlsx"
    stale = tmp_path / "stale.xlsx"
    base_args = ["--db", str(db), "--demo-workspace"]
    assert main([*base_args, "demo", "--output", str(report)]) == 0
    inspect(report)
    with closing(connect(db)) as conn:
        assert conn.execute("SELECT count(*) FROM products").fetchone()[0] >= 100
        assert conn.execute("SELECT count(*) FROM comparable_listings").fetchone()[0] >= 1500
        assert set(row["marketplace"] for row in conn.execute("SELECT DISTINCT marketplace FROM listing_details")) == set(MARKETS)
        assert conn.execute("SELECT count(*) FROM analysis_results").fetchone()[0] == 125
        assert conn.execute("PRAGMA foreign_key_check").fetchall() == []
        expected_profit = conn.execute("SELECT sum(net_profit) FROM analysis_results").fetchone()[0]
    data = load_workbook(report, data_only=True)
    assert data[SHEETS[0]]["B9"].value == 125
    assert data[SHEETS[0]]["B12"].value == pytest.approx(expected_profit)
    assert all(cell.data_type != "e" for sheet in data for row in sheet for cell in row)
    data.close()

    shutil.copyfile(report, stale)
    book = load_workbook(report)
    purchase, stock = book[SHEETS[2]], book[SHEETS[3]]
    purchase_id = purchase.cell(7, columns(purchase)["opportunity_id"]).value
    inventory_id = stock.cell(7, columns(stock)["inventory_id"]).value
    product_id = stock.cell(7, columns(stock)["product_id"]).value
    set_input(purchase, 7, "purchase_price", 9999)
    set_input(stock, 7, "notes", "Edited inventory notes")
    new_opportunity_row = purchase.max_row + 1
    for field, val in dict(opportunity_id="FREE-1", product_id=purchase.cell(7, columns(purchase)["product_id"]).value,
                           condition=purchase.cell(7, columns(purchase)["condition"]).value,
                           purchase_price=0, acquisition_expenses=0).items():
        set_input(purchase, new_opportunity_row, field, val)
    new_inventory_row = stock.max_row + 1
    for field, val in dict(inventory_id="NEW-1", product_id=product_id, condition="Good",
                           purchase_date="2026-01-14", purchase_price=9, acquisition_expenses=0,
                           status="Purchased").items():
        set_input(stock, new_inventory_row, field, val)
    book.save(report)
    book.close()
    edited_bytes = report.read_bytes()
    assert main([*base_args, "workbook", "--output", str(report)]) == 1
    assert report.read_bytes() == edited_bytes
    assert main([*base_args, "sync-workbook", str(report)]) == 0
    assert main([*base_args, "workbook", "--output", str(LOCAL_OUTPUT)]) == 1
    assert main([*base_args, "workbook", "--output", str(report)]) == 0
    with closing(connect(db)) as conn:
        assert conn.execute("SELECT recommendation FROM analysis_results WHERE opportunity_id=?",
                            (purchase_id,)).fetchone()[0] == "Avoid"
        assert conn.execute("SELECT notes FROM inventory WHERE inventory_id=?", (inventory_id,)).fetchone()[0] == "Edited inventory notes"
        assert conn.execute("SELECT purchase_price FROM inventory WHERE inventory_id='NEW-1'").fetchone()[0] == 9
    updated = load_workbook(report, data_only=True)
    assert "Edited inventory notes" in [cell.value for cell in updated[SHEETS[3]]["Z"]]
    purchase = updated[SHEETS[2]]
    free = next(cell.row for cell in purchase["Z"] if cell.value == "FREE-1")
    assert purchase.cell(free, columns(purchase)["est._roi"]).value == "n.a."
    updated.close()
    assert main([*base_args, "sync-workbook", str(stale)]) == 1
    assert main([*base_args, "reset-demo"]) == 1
    assert main([*base_args, "reset-demo", "--yes"]) == 0
    with closing(connect(db)) as conn:
        assert conn.execute("SELECT count(*) FROM inventory").fetchone()[0] == 0
    assert report.is_file()


def test_empty_personal_workspace_and_reset_isolation(tmp_path):
    db = tmp_path / "personal.sqlite"
    report = tmp_path / "personal.xlsx"
    assert main(["--db", str(db), "refresh", "--output", str(report)]) == 0
    assert main(["--db", str(db), "reset-demo", "--yes"]) == 1
    assert main(["--db", str(db), "demo", "--output", str(report)]) == 1
    with closing(connect(db)) as conn:
        assert conn.execute("SELECT value FROM workspace_metadata WHERE key='mode'").fetchone()[0] == "personal"
        assert conn.execute("SELECT COUNT(*) FROM comparable_listings").fetchone()[0] == 0


def write_rows(path, fields, rows):
    with path.open("w", newline="", encoding="utf-8") as stream:
        writer = csv.DictWriter(stream, fieldnames=fields, extrasaction="ignore")
        writer.writeheader()
        writer.writerows(rows)
    return str(path)


def test_operational_batch_reports_gaps_and_persists_financial_edits(tmp_path, listing, capsys):
    db = tmp_path / "workspace.sqlite"
    report = tmp_path / "working.xlsx"
    base = ["--db", str(db), "--as-of", "2026-01-15"]
    files = [
        "--targets", write_rows(tmp_path / "targets.csv", TARGET,
                                [listing, dict(listing, product_id="P-002", size="US 10")]),
        "--comparables", write_rows(tmp_path / "comps.csv", COMPARABLE, [
            dict(listing, listing_id="P-001-sale-unknown", status="Sold", listing_date=None, sold_price=150,
                 asking_price=None, shipping_cost=None, source_url=None, evidence_ref="Test export row 2"),
            *[dict(listing, listing_id=f"sale-{i}", status="Sold", sale_date="2026-01-10",
                   sold_price=120 + i, source_url=None) for i in range(5)],
        ]),
        "--opportunities", write_rows(tmp_path / "offers.csv", OPPORTUNITY, [
            dict(opportunity_id="O-1", product_id="P-001", condition="Good", purchase_price=24, acquisition_expenses=2),
        ]),
    ]
    assert main([*base, "refresh", *files, "--output", str(report)]) == 0
    assert "no evidence recorded" in capsys.readouterr().out
    with closing(connect(db)) as conn:
        assert conn.execute("SELECT COUNT(*) FROM research_targets").fetchone()[0] == 2
        assert conn.execute("SELECT COUNT(*) FROM comparable_listings").fetchone()[0] == 6
        prior_profit = conn.execute("SELECT net_profit FROM analysis_results").fetchone()[0]
    book = load_workbook(report)
    pricing = book["Pricing Analysis"]
    assert pricing.cell(7, columns(pricing)["sold_without_date"]).value == 1
    assert pricing.cell(7, columns(pricing)["sold_in_window"]).value == 5
    assm = book["Assumptions and Settings"]
    assert len(assm.data_validations.dataValidation) == 4
    assert assm["C7"].fill.fgColor.rgb.endswith("FFF2D7")
    assert book["Purchasing Decisions"]["S7"].data_type == "f"
    stale = tmp_path / "stale.xlsx"
    shutil.copyfile(report, stale)
    assm["C7"] = 0.21
    assm["C17"] = 35
    book.save(report)
    book.close()

    assert main([*base, "refresh", "--sync", str(report)]) == 0
    with closing(connect(db)) as conn:
        assert conn.execute("SELECT selling_rate FROM marketplace_fees JOIN marketplaces USING (marketplace_id) "
                            "WHERE name='eBay'").fetchone()[0] == 0.21
        new_profit, resale = conn.execute("SELECT net_profit, expected_resale FROM analysis_results").fetchone()
        assert new_profit == pytest.approx(prior_profit - resale * 0.08)
    assert main([*base, "refresh", "--output", str(report)]) == 0
    refreshed = load_workbook(report, data_only=True)
    assert refreshed["Assumptions and Settings"]["C7"].value == 0.21
    assert refreshed["Assumptions and Settings"]["C17"].value == 35
    refreshed.close()
    book = load_workbook(stale)
    book["Assumptions and Settings"]["C7"] = 0.27
    book.save(stale)
    book.close()
    assert main([*base, "refresh", "--sync", str(stale)]) == 1
    assert "Financial assumptions have changed" in capsys.readouterr().err
    book = load_workbook(report)
    book["Assumptions and Settings"]["C7"] = None
    book.save(report)
    book.close()
    unsynced = report.read_bytes()
    assert main([*base, "refresh", "--sync", str(report)]) == 1
    assert report.read_bytes() == unsynced
    with closing(connect(db)) as conn:
        assert conn.execute("SELECT selling_rate FROM marketplace_fees JOIN marketplaces USING (marketplace_id) "
                            "WHERE name='eBay'").fetchone()[0] == 0.21
