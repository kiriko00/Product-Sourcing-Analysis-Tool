"""Inventory valuation, aging and actual performance."""

from datetime import date, timedelta
from statistics import mean

OPEN_STATUSES = ("Purchased", "Ready to List", "Listed")


def days_between(start, end):
    return (date.fromisoformat(end) - date.fromisoformat(start)).days


def inventory_rows(conn, prices, as_of, aging_days):
    rows = []
    for item in conn.execute(
        """SELECT i.*, p.title || ' / ' || p.size AS title FROM inventory_details i JOIN products p USING (product_id)
           ORDER BY inventory_id"""
    ):
        row = dict(item)
        if any(row[key] is not None and row[key] > as_of for key in ("purchase_date", "listing_date", "sale_date")):
            raise ValueError(f"{row['inventory_id']} contains an inventory date after the report cutoff")
        exact = prices[(row["product_id"], row["condition"])]
        eligible = [comp for comp in exact if comp["basis"] == "Sold prices"
                    and (not row["marketplace"] or comp["marketplace"] == row["marketplace"])]
        best = max(eligible, key=lambda comp: comp["confidence"], default=None)
        status = row["status"]
        is_open = status in OPEN_STATUSES
        sold = status == "Sold"
        acquisition = row["purchase_price"] + row["acquisition_expenses"]
        value = best["estimate"] if best and is_open else None
        age = days_between(row["purchase_date"], as_of) if is_open else None
        profit = row["sale_price"] - acquisition - row["actual_expenses"] if sold else None
        plan = row["planned_net_profit"]
        rows.append(dict(
            **row, acquisition=acquisition, is_open=int(is_open),
            resale_value=value, estimated_market=best["marketplace"] if value is not None else None,
            days_inventory=age, reprice=("Review price" if status == "Listed" else "List item")
            if age is not None and age >= aging_days else None,
            realized_profit=profit, actual_roi=profit / acquisition if sold and acquisition > 0 else None,
            actual_days=days_between(row["listing_date"], row["sale_date"]) if sold else None,
            variance=profit - plan if sold and plan is not None else None,
        ))
    return rows


def inventory_summary(rows, as_of, turnover_days):
    start = (date.fromisoformat(as_of) - timedelta(days=turnover_days - 1)).isoformat()
    active = [row for row in rows if row["is_open"]]
    sold = [row for row in rows if row["status"] == "Sold"]
    # Returned acquisitions lack an exit date and are excluded from the turnover cohort.
    opening = sum(row["acquisition"] for row in rows if row["status"] != "Returned"
                  and row["purchase_date"] < start and (not row["sale_date"] or row["sale_date"] >= start))
    closing = sum(row["acquisition"] for row in active)
    average_stock = (opening + closing) / 2
    cogs = sum(row["acquisition"] for row in sold if row["sale_date"] >= start)
    return dict(acquisition=sum(row["acquisition"] for row in rows),
                resale=sum(row["resale_value"] for row in active if row["resale_value"] is not None),
                valued=sum(row["resale_value"] is not None for row in active),
                open_count=len(active), capital=closing, opening=opening, cogs=cogs,
                realized=sum(row["realized_profit"] for row in sold),
                average_age=mean(row["days_inventory"] for row in active) if active else None,
                average_actual_days=mean(row["actual_days"] for row in sold) if sold else None,
                turnover=cogs / average_stock if average_stock else None)
