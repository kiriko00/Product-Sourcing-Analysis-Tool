"""Transparent, fixed-benchmark 0–100 ranking with mandatory purchase gates."""

from decimal import Decimal, ROUND_HALF_UP

from .database import RANK_METRICS, marketplace_ids
from .profitability import evaluate

RECOMMENDATIONS = ("Strong Buy", "Buy", "Monitor", "Avoid")


def clamp(value):
    return max(0, min(1, value))


def score(metrics, demand, confidence, policy, sold_price_evidence=True):
    targets, weights, thresholds = (policy[key] for key in ("targets", "weights", "thresholds"))
    net, roi, days = metrics["net_profit"], metrics["roi"], metrics["days"]
    velocity = metrics["velocity"]
    components = {
        "roi": clamp(roi / targets["roi"]) if roi is not None else 0,
        "speed": clamp(1 - days / targets["speed"]) if days is not None else 0,
        "profit": clamp(net / targets["profit"]) if net is not None else 0,
        "velocity": clamp(velocity / targets["velocity"]) if velocity is not None else 0,
        "demand": clamp(demand / targets["demand"]),
        "confidence": confidence,
    }
    contributions = {metric: 100 * weights[metric] * components[metric] for metric in RANK_METRICS}
    raw = sum(contributions.values())
    reason = None
    if net is None:
        reason = "Resale estimate unavailable"
    elif net <= 0:
        reason = "No expected profit"
    elif roi is None or days is None:
        reason = "ROI or resale time unavailable"
    elif not sold_price_evidence:
        reason = "Confirmed sold prices unavailable"
    elif confidence < policy["minimum_confidence"]:
        reason = "Below confidence floor"
    elif net < policy["minimum_profit"] or roi < policy["minimum_roi"]:
        reason = "Below profit or ROI floor"

    if net is None or net <= 0:
        return 0, "Avoid", reason, contributions
    if reason:
        raw = min(raw, max(0, thresholds["buy"] - 0.01))
    result = float(Decimal(str(raw)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))
    if not reason and result >= thresholds["strong_buy"]:
        decision = "Strong Buy"
    elif not reason and result >= thresholds["buy"]:
        decision = "Buy"
    elif result >= thresholds["monitor"]:
        decision = "Monitor"
    else:
        decision = "Avoid"
    return result, decision, reason or "All purchase gates pass", contributions


def rank_opportunities(conn, prices, settings, as_of):
    ranked = []
    policy = settings["ranking"]
    market_ids = marketplace_ids(conn)
    for opportunity in conn.execute(
        """SELECT o.*, p.title || ' / ' || p.size AS title FROM sourcing_opportunities o JOIN products p USING (product_id)
           ORDER BY o.opportunity_id"""
    ):
        candidates = []
        for comp in prices[(opportunity["product_id"], opportunity["condition"])]:
            if comp["estimate"] is None:
                continue
            market = comp["marketplace"]
            fees = settings["marketplaces"][market]
            financials = evaluate(opportunity["purchase_price"], opportunity["acquisition_expenses"],
                                  comp["estimate"], comp["days"], fees, policy)
            points, decision, gate, contributions = score(financials, comp["sold_count"],
                                                          comp["confidence"], policy, bool(comp["priced_sales"]))
            candidates.append(dict(**dict(opportunity), **financials, marketplace=market,
                                   sold_count=comp["sold_count"], confidence=comp["confidence"],
                                   priced_sales=comp["priced_sales"], points=points, decision=decision,
                                   gate=gate, contributions=contributions))
        if not candidates:
            zero_fees = {key: 0 for key in next(iter(settings["marketplaces"].values()))}
            financials = evaluate(opportunity["purchase_price"], opportunity["acquisition_expenses"],
                                  None, None, zero_fees, policy)
            points, decision, gate, contributions = score(financials, 0, 0, policy)
            candidates.append(dict(**dict(opportunity), **financials, marketplace=None, sold_count=0,
                                   confidence=0, priced_sales=0, points=points, decision=decision, gate=gate,
                                   contributions=contributions))
        ranked.append(max(candidates, key=lambda row: (
            -RECOMMENDATIONS.index(row["decision"]), row["points"], row["confidence"], row["net_profit"] or 0
        )))

    ranked.sort(key=lambda row: (-row["points"], row["opportunity_id"]))
    conn.execute("DELETE FROM analysis_results")
    for rank, row in enumerate(ranked, 1):
        row["rank"] = rank
        drivers = sorted(row["contributions"], key=row["contributions"].get, reverse=True)[:2]
        row["explanation"] = (row["gate"] + ". Top score contributions: "
                              + ", ".join(f"{key} {row['contributions'][key]:.1f} pts" for key in drivers) + ".")
        conn.execute(
            "INSERT INTO analysis_results VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)",
            (row["opportunity_id"], as_of, market_ids.get(row["marketplace"]), rank, row["points"],
             row["confidence"], row["decision"], row["resale"], row["net_profit"], row["roi"],
             row["days"], row["explanation"]),
        )
    return ranked
