"""Recency-weighted, condition-matched sold estimates and comparable price summaries."""

from collections import defaultdict

import numpy as np
import pandas as pd

from .database import MARKETS
from .resale_estimation import resale_timing


def trim_outliers(prices):
    if len(prices) < 5:
        return prices
    q1, q3 = prices.quantile([0.25, 0.75])
    iqr = q3 - q1
    return prices[prices.between(q1 - 1.5 * iqr, q3 + 1.5 * iqr)]


def weighted_median(prices, half_life):
    ordered = prices.sort_values("sold_price")
    ages = ordered["age"].to_numpy(dtype=float)
    weights = np.exp2(-(ages - ages.min()) / half_life)
    i = np.searchsorted(np.cumsum(weights), np.sum(weights) / 2)
    return float(ordered["sold_price"].iloc[i])


def statistics(series):
    if series.empty:
        return None, None
    return float(series.mean()), float(series.median())


def summarize(group, as_of, settings):
    window = settings["lookback_days"]
    sold = group[(group["status"] == "Sold") & ((as_of - group["sale_date"]).dt.days < window)]
    active = group[(group["status"] == "Active")
                   & ((as_of - group["observation_date"]).dt.days < window)]
    asks = trim_outliers(active["asking_price"].dropna())
    sales = trim_outliers(sold["sold_price"].dropna())
    recent_prices = sold.loc[sales.index].copy()
    recent_prices["age"] = (as_of - recent_prices["sale_date"]).dt.days
    ask_avg, ask_median = statistics(asks)
    sold_avg, sold_median = statistics(sales)
    if len(sales):
        estimate = weighted_median(recent_prices, settings["half_life_days"])
        basis = "Sold prices"
        freshness = 1 - min(1, float(recent_prices["age"].median()) / window)
        confidence = 0.10 + 0.75 * min(1, len(sales) / 6) + 0.15 * freshness
        if len(sales) < 3:
            confidence = min(confidence, 0.45)
    elif len(asks):
        estimate = ask_median * settings["asking_discount"]
        confidence = min(0.25, 0.10 + 0.03 * len(asks))
        basis = "Discounted asks"
    else:
        estimate, confidence, basis = None, 0, "Unavailable"
    distribution = sales if len(sales) else asks
    quantiles = (None,) * 4 if distribution.empty else tuple(
        float(value) for value in distribution.quantile([0, 0.25, 0.75, 1])
    )
    timed = sold.dropna(subset=["listing_date"])
    undated_sales = int(((group["status"] == "Sold") & group["sale_date"].isna()).sum())
    days, low, high = resale_timing(timed, settings)
    if group.empty:
        gap = "No evidence recorded"
    elif sold.empty:
        gap = "Sale dates missing" if undated_sales else "No recent dated sales"
    elif not len(sales):
        gap = "Recent sold prices missing"
    elif days is None:
        gap = "Listing dates missing for timing" if len(timed) < len(sold) else "Too few timed sales"
    elif len(sales) < 3:
        gap = "Too few priced sales"
    else:
        gap = "Price and timing available"
    return dict(
        active_count=len(active), sold_count=len(sold), comparable_count=len(active) + len(sold),
        priced_sales=len(sales), ask_average=ask_avg, ask_median=ask_median,
        sold_average=sold_avg, sold_median=sold_median, price_min=quantiles[0],
        price_q1=quantiles[1], price_q3=quantiles[2], price_max=quantiles[3],
        estimate=max(0.01, round(estimate, 2)) if estimate is not None else None,
        listing_price=max(0.01, round(estimate * settings["listing_markup"], 2)) if estimate is not None else None,
        basis=basis, confidence=round(confidence, 6), days=days, days_low=low, days_high=high,
        gap=gap, timed_sales=len(timed), undated_sales=undated_sales,
    )


def analyze_prices(conn, as_of, settings):
    data = pd.read_sql_query(
        """SELECT * FROM listing_details WHERE observation_date <= ?
           ORDER BY listing_id""", conn, params=(as_of,),
        parse_dates=["listing_date", "sale_date", "observation_date"],
    )
    groups = dict(tuple(data.groupby(["product_id", "condition", "marketplace"], sort=False)))
    pairs = conn.execute(
        """SELECT product_id, condition FROM comparable_listings WHERE observation_date <= ?
           UNION SELECT product_id, condition FROM sourcing_opportunities
           UNION SELECT product_id, condition FROM inventory
           UNION SELECT product_id, condition FROM research_targets ORDER BY 1, 2""", (as_of,)
    )
    products = {row["product_id"]: dict(row) for row in conn.execute("SELECT * FROM products")}
    available = defaultdict(list)
    empty = data.iloc[:0]
    empty_stats = summarize(empty, pd.Timestamp(as_of), settings)
    for pair in pairs:
        product, condition = pair
        for market in MARKETS:
            group = groups.get((product, condition, market))
            stats = empty_stats if group is None else summarize(group, pd.Timestamp(as_of), settings)
            available[(product, condition)].append(
                {**products[product], "condition": condition, "marketplace": market, **stats}
            )
    for comparisons in available.values():
        sold_prices = [row["estimate"] for row in comparisons if row["basis"] == "Sold prices"]
        benchmark = float(np.median(sold_prices)) if sold_prices else None
        for row in comparisons:
            row["premium"] = (row["estimate"] - benchmark
                              if row["basis"] == "Sold prices" and benchmark is not None else None)
    return dict(available)
