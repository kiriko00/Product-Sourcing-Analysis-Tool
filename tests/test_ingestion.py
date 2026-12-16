import csv
import sqlite3

import pytest
from openpyxl import Workbook

from src.ingestion import COMPARABLE, INVENTORY, import_records, normalize_input, normalize_listing, read_records


@pytest.mark.parametrize("changes, message", [
    ({"asking_price": -1}, "asking_price"),
    ({"asking_price": "NaN"}, "asking_price"),
    ({"shipping_cost": -1}, "shipping_cost"),
    ({"shipping_cost": "1.001"}, "shipping_cost"),
    ({"currency": "CAD"}, "USD"),
    ({"condition": "Broken"}, "condition"),
    ({"marketplace": "Unsupported"}, "marketplace"),
    ({"listing_date": "2026-02-30"}, "YYYY-MM-DD"),
    ({"observation_date": "2025-12-31"}, "observation_date"),
    ({"sold_price": 30}, "Active"),
    ({"status": "Sold", "sale_date": "2026-01-11"}, "sale_date"),
    ({"source_type": "Public Listing", "source_url": None}, "source_url"),
    ({"source_url": "file:///tmp/demo"}, "HTTP"),
])
def test_invalid_listing(listing, changes, message):
    with pytest.raises(ValueError, match=message):
        normalize_listing(dict(listing, **changes))


def test_duplicates_and_later_sale_observation(conn, listing):
    assert import_records(conn, [(2, listing)], COMPARABLE, "personal") == 1
    assert import_records(conn, [(2, listing)], COMPARABLE, "personal") == 0
    with pytest.raises(ValueError, match="conflicting duplicate"):
        import_records(conn, [(2, dict(listing, asking_price=160))], COMPARABLE, "personal")
    with pytest.raises(ValueError, match="within this file"):
        import_records(conn, [(2, listing), (3, listing)], COMPARABLE, "personal")
    sold = dict(listing, status="Sold", sold_price=110, sale_date="2026-01-11", observation_date="2026-01-15")
    assert import_records(conn, [(2, sold)], COMPARABLE, "personal") == 1
    assert conn.execute("SELECT status, sold_price FROM comparable_listings").fetchone()[:] == ("Sold", 110)
    with pytest.raises(ValueError, match="source_url"):
        import_records(conn, [(2, dict(listing, listing_id="alias-id"))], COMPARABLE, "personal")


def test_normalized_product_matching(conn, listing):
    variant = dict(listing, listing_id="L-002", brand="  bRaNd  ", model="TRAIL   Model", size="us 9", source_url=None)
    assert import_records(conn, [(2, listing), (3, variant)], COMPARABLE, "personal") == 2
    assert conn.execute("SELECT count(*) FROM products").fetchone()[0] == 1
    with pytest.raises(ValueError, match="conflicting brand"):
        import_records(conn, [(3, dict(variant, size="US 10"))], COMPARABLE, "personal")
    with pytest.raises(ValueError, match="match_key"):
        import_records(conn, [(3, dict(variant, product_id="new-id"))], COMPARABLE, "personal")


def test_sql_constraints(conn, listing):
    import_records(conn, [(2, listing)], COMPARABLE, "personal")
    with pytest.raises(sqlite3.IntegrityError, match="FOREIGN KEY"):
        conn.execute("UPDATE comparable_listings SET product_id='missing'")
    with pytest.raises(sqlite3.IntegrityError, match="CHECK"):
        conn.execute("UPDATE comparable_listings SET asking_price=-8")
    with pytest.raises(sqlite3.IntegrityError, match="CHECK"):
        conn.execute("UPDATE comparable_listings SET observation_date='2026-02-31'")
    with pytest.raises(sqlite3.IntegrityError, match="Sold inventory"):
        conn.execute("INSERT INTO sales_transactions VALUES ('missing', '2026-01-15', 25, 0)")
    assert conn.execute("PRAGMA integrity_check").fetchone()[0] == "ok"
    assert conn.execute("PRAGMA foreign_key_check").fetchall() == []


def test_csv_and_excel_input_adapters(tmp_path, conn, listing):
    csv_path = tmp_path / "sample.csv"
    with csv_path.open("w", newline="", encoding="utf-8-sig") as stream:
        writer = csv.DictWriter(stream, fieldnames=COMPARABLE)
        writer.writeheader()
        writer.writerow(listing)
    assert import_records(conn, read_records(csv_path, COMPARABLE), COMPARABLE, "personal") == 1
    xlsx = tmp_path / "sample.xlsx"
    book = Workbook()
    tab = book.create_sheet("Export")
    tab.append(("Authorized export",))
    tab.append(COMPARABLE)
    tab.append([dict(listing, listing_id="L-002", source_url=None)[key] for key in COMPARABLE])
    book.save(xlsx)
    assert import_records(conn, read_records(xlsx, COMPARABLE, "Export", 2), COMPARABLE, "personal") == 1
    tab["L3"] = "=130+10"
    book.save(xlsx)
    with pytest.raises(ValueError, match="plain value"):
        list(read_records(xlsx, COMPARABLE, "Export", 2))


@pytest.mark.parametrize("changes", [{"actual_expenses": None}, {"sale_date": "2026-01-08"}, {"status": "Listed"}])
def test_inventory_requires_valid_sale_fields(changes):
    record = dict(inventory_id="I", product_id="P", condition="Good", purchase_date="2026-01-01",
                  purchase_price=20, acquisition_expenses=0, listing_date="2026-01-09", asking_price=40,
                  marketplace="eBay", status="Sold", sale_date="2026-01-10", sale_price=35, actual_expenses=1)
    with pytest.raises(ValueError):
        normalize_input(dict(record, **changes), INVENTORY)


def test_personal_rejects_synthetic_listing(conn, listing):
    with pytest.raises(ValueError, match="incompatible"):
        import_records(conn, [(2, dict(listing, source_type="Synthetic"))], COMPARABLE, "personal")


def test_correct_both_listing_and_sale_dates(conn, listing):
    import_records(conn, [(2, listing)], COMPARABLE, "personal")
    item = dict(inventory_id="I", product_id=listing["product_id"], condition="Good", purchase_date="2026-01-01",
                purchase_price=20, acquisition_expenses=0, listing_date="2026-01-03", asking_price=40,
                marketplace="eBay", status="Sold", sale_date="2026-01-07", sale_price=35, actual_expenses=1)
    assert import_records(conn, [(2, item)], INVENTORY, "personal") == 1
    new_dates = dict(item, listing_date="2026-01-10", sale_date="2026-01-12")
    assert import_records(conn, [(2, new_dates)], INVENTORY, "personal") == 1
    assert conn.execute("SELECT listing_date, sale_date FROM inventory_details").fetchone()[:] == (
        "2026-01-10", "2026-01-12"
    )


def test_partially_observed_sale_can_be_enriched_without_losing_known_values(conn, listing):
    partial = dict(listing, status="Sold", asking_price=None, sold_price=110, shipping_cost=None,
                   listing_date=None, evidence_ref="Private test evidence, row 3")
    assert import_records(conn, [(2, partial)], COMPARABLE, "personal") == 1
    first_report = dict(partial, sale_date="2026-01-09", sold_price=None)
    assert import_records(conn, [(2, first_report)], COMPARABLE, "personal") == 1
    assert import_records(conn, [(2, partial)], COMPARABLE, "personal") == 0
    followup = dict(partial, observation_date="2026-01-11", sold_price=None, sale_date="2026-01-09")
    assert import_records(conn, [(2, followup)], COMPARABLE, "personal") == 1
    saved = conn.execute("SELECT asking_price, sold_price, shipping_cost, listing_date, sale_date, evidence_ref "
                         "FROM comparable_listings").fetchone()
    assert saved[:] == (None, 110, None, None, "2026-01-09", "Private test evidence, row 3")
