import pandas as pd
import pytest

from src.ingestion import COMPARABLE, INVENTORY, import_records
from src.inventory import inventory_rows, inventory_summary
from src.pricing import analyze_prices, trim_outliers, weighted_median
from src.profitability import evaluate
from src.ranking import score
from src.resale_estimation import resale_timing


def test_robust_price_statistics_and_recency():
    assert trim_outliers(pd.Series([90, 100, 101, 105, 110, 450])).tolist() == [90, 100, 101, 105, 110]
    prices = pd.DataFrame({"sold_price": [70, 75, 110], "age": [100, 110, 1]})
    assert weighted_median(prices, 12) == 110
    assert weighted_median(prices.assign(age=[1000, 1010, 1110]), 1) == 70


def test_pricing_separates_asking_sold_market_condition_and_observation_cutoff(conn, listing, settings):
    cutoff = "2026-01-15"
    comps = [listing]
    for idx, price in enumerate((92, 97, None), 2):
        comps.append(dict(listing, listing_id=f"L-{idx}", source_url=None, status="Sold",
                          sold_price=price, sale_date="2026-01-07"))
    comps.extend([
        dict(comps[1], listing_id="L-5", condition="Fair", sold_price=10),
        dict(comps[1], listing_id="L-6", observation_date="2026-01-16", sold_price=930),
        dict(listing, listing_id="L-7", marketplace="Vinted", source_url=None),
    ])
    import_records(conn, enumerate(comps, 2), COMPARABLE, "personal")
    result = analyze_prices(conn, cutoff, settings["pricing"])
    exact = {row["marketplace"]: row for row in result[("P-001", "Good")]}
    assert len(exact) == 6
    ebay = exact["eBay"]
    assert (ebay["sold_count"], ebay["priced_sales"], ebay["active_count"]) == (3, 2, 1)
    assert ebay["sold_median"] == 94.5 and ebay["ask_median"] == 130
    assert ebay["estimate"] in (92, 97) and ebay["basis"] == "Sold prices"
    assert ebay["days"] == 6 and ebay["days_low"] is None and ebay["confidence"] <= 0.45
    assert exact["Vinted"]["basis"] == "Discounted asks"
    assert exact["Vinted"]["estimate"] == 110.5
    assert exact["Vinted"]["days"] is None and exact["Vinted"]["premium"] is None
    assert exact["Grailed"]["estimate"] is None and exact["Grailed"]["confidence"] == 0


def test_timing_minimum_and_iqr(settings):
    base = pd.Timestamp("2026-01-01")
    sold = pd.DataFrame({"listing_date": [base] * 6,
                         "sale_date": [base + pd.Timedelta(days=x) for x in (0, 5, 10, 15, 20, 35)]})
    assert resale_timing(sold.iloc[:2], settings["pricing"]) == (None, None, None)
    assert resale_timing(sold.iloc[:3], settings["pricing"]) == (5, None, None)
    assert resale_timing(sold, settings["pricing"]) == (12.5, 6.25, 18.75)


def test_fees_net_profit_roi_ceiling_and_undefined_metrics(settings):
    fees = settings["marketplaces"]["Depop"]
    policy = settings["ranking"]
    row = evaluate(40, 10, 100, 10, fees, policy)
    assert row["spread"] == 60 and row["acquisition"] == 50
    assert row["selling_fee"] == 5
    assert row["processing_fee"] == pytest.approx(3.75)
    assert row["total_cost"] == pytest.approx(67.50)
    assert row["net_profit"] == pytest.approx(32.5)
    assert row["roi"] == pytest.approx(0.65)
    assert row["margin"] == pytest.approx(0.325)
    assert row["velocity"] == pytest.approx(3.25)
    assert row["maximum_purchase"] == 56.0
    assert evaluate(0, 0, 100, 0, fees, policy)["roi"] is None
    assert evaluate(10, 0, 100, None, fees, policy)["velocity"] is None
    assert evaluate(10, 0, None, 4, fees, policy)["net_profit"] is None
    assert evaluate(10, 0, 1, 4, fees, policy)["maximum_purchase"] is None


def test_scoring_benchmarks_and_risk_gates(settings):
    fees, policy = settings["marketplaces"]["Vinted"], settings["ranking"]
    fast = evaluate(30, 2, 140, 5, fees, policy)
    slow = evaluate(30, 2, 140, 50, fees, policy)
    first = score(fast, 9, 0.95, policy)
    assert first == score(fast, 9, 0.95, policy)
    assert first[0] > score(slow, 9, 0.95, policy)[0]
    assert first[1] == "Strong Buy"
    assert score(fast, 9, 0.2, policy)[1] not in ("Buy", "Strong Buy")
    assert score(dict(fast, days=None), 9, 0.95, policy)[1] not in ("Buy", "Strong Buy")
    assert score(evaluate(200, 0, 140, 2, fees, policy), 9, 1, policy)[:2] == (0, "Avoid")
    assert score(evaluate(0, 0, None, None, fees, policy), 0, 0, policy)[1] == "Avoid"


def test_inventory_aging_actual_profit_and_period_turnover(conn, listing, settings):
    import_records(conn, [(2, listing)], COMPARABLE, "personal")
    item = dict(inventory_id="I-1", product_id="P-001", condition="Good", purchase_date="2025-10-01",
                purchase_price=40, acquisition_expenses=5, status="Purchased", planned_net_profit=30)
    sold = dict(item, inventory_id="I-2", marketplace="eBay", status="Sold", asking_price=90,
                listing_date="2025-12-01", sale_date="2025-12-15", sale_price=85, actual_expenses=10)
    returned = dict(item, inventory_id="I-3", status="Returned")
    import_records(conn, [(2, item), (3, sold), (4, returned)], INVENTORY, "personal")
    prices = analyze_prices(conn, "2026-01-15", settings["pricing"])
    rows = inventory_rows(conn, prices, "2026-01-15", 60)
    assert rows[0]["days_inventory"] == 106 and rows[0]["reprice"] == "List item"
    assert rows[0]["resale_value"] is None  # Only an active ask exists.
    assert rows[1]["realized_profit"] == 30 and rows[1]["actual_roi"] == pytest.approx(2 / 3)
    assert rows[1]["variance"] == 0 and rows[1]["actual_days"] == 14
    assert rows[2]["days_inventory"] is None
    totals = inventory_summary(rows, "2026-01-15", 90)
    assert totals["capital"] == 45 and totals["opening"] == 90 and totals["cogs"] == 45
    assert totals["turnover"] == pytest.approx(2 / 3)
