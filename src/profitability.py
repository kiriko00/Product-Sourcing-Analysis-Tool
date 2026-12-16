"""Seller-paid costs and purchase ceilings under the configured profit and ROI hurdles."""

from decimal import Decimal, ROUND_FLOOR


def maximum_purchase(resale, sell_cost, expenses, minimum_profit, minimum_roi):
    proceeds = Decimal(str(resale)) - Decimal(str(round(sell_cost, 9)))
    ceiling = min(proceeds - Decimal(str(minimum_profit)),
                  proceeds / (1 + Decimal(str(minimum_roi)))) - Decimal(str(expenses))
    return float(ceiling.quantize(Decimal(".01"), rounding=ROUND_FLOOR)) if ceiling >= 0 else None


def evaluate(purchase_price, expenses, resale, days, fees, policy):
    acquisition = purchase_price + expenses
    costs = dict(acquisition=acquisition, resale=resale, days=days,
                 shipping=fees["shipping"], packaging=fees["packaging"])
    if resale is None:
        costs.update(dict.fromkeys(("spread", "selling_fee", "processing_fee", "sell_cost", "total_cost",
                                    "net_profit", "margin", "roi", "velocity", "maximum_purchase")))
        return costs
    selling_fee = resale * fees["selling_rate"]
    processing_fee = resale * fees["processing_rate"] + fees["fixed_fee"]
    sell_cost = selling_fee + processing_fee + fees["shipping"] + fees["packaging"]
    total_cost = acquisition + sell_cost
    profit = resale - total_cost
    return dict(
        **costs, spread=resale - purchase_price, selling_fee=selling_fee,
        processing_fee=processing_fee, sell_cost=sell_cost, total_cost=total_cost,
        net_profit=profit, margin=profit / resale if resale else None,
        roi=profit / acquisition if acquisition else None,
        velocity=profit / days if days else None,
        maximum_purchase=maximum_purchase(resale, sell_cost, expenses,
                                          policy["minimum_profit"], policy["minimum_roi"]),
    )
