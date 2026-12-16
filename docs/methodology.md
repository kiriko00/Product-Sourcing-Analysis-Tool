# Analytical methodology

## Evidence and pricing

Product identity uses brand, model or style, category, and size or variant. The import normalizes text with Unicode NFKC, collapsed whitespace and case folding before comparing the identity. Titles remain display labels. A product ID must always resolve to the same identity, and an identity can have only one product ID. Analysis keeps condition and marketplace separate. A reseller can encode a color, material or width in the model or size when it materially affects comparability.

A listing qualifies only if its observation date is on or before the report date. Within the default 120-day lookback, sold records qualify by sale date and active records by observation date. The window includes the report date. Undated sales remain source observations and are excluded from recent price, demand, and timing metrics. The import retains the latest valid observation for each listing ID. Reports on an earlier date can omit an older observation replaced by a later one.

For each marketplace and exact product-condition pair:

- Active and sold counts describe the observed cohort. Sold counts include records where the sale date is known and the price is unavailable. This is demand observed in the imported sample.
- Ask statistics use active asking prices. Sold statistics use available transaction prices. Each price series uses a 1.5× interquartile range filter when at least five prices are available. Sample counts appear alongside cleaned price statistics.
- Resale uses a weighted median of filtered sold prices. A sale aged `d` days receives weight `2^(-d / half_life)`. The default half-life is 45 days. If the sold price sample is empty, the model uses 85% of the median active ask, when available.
- The suggested list price applies the configured multiplier to the estimate (105% by default). It is a negotiation starting point. Price min, P25, P75 and max use the filtered sold series when available and the ask series otherwise.
- The marketplace premium compares a marketplace's sold-based estimate with the median of the sold-based estimates for the same product and condition. Ask-based estimates are excluded from this comparison.
- Sold-price confidence is `0.10 + 0.75 × min(1, priced sales / 6) + 0.15 × freshness`, where freshness is `1 - median sale age / lookback days` using the filtered sold-price cohort. Fewer than three priced sales cap confidence at 45%. The ask fallback uses `min(0.25, 0.10 + 0.03 × usable asks)`. No usable price yields zero confidence. Interpret confidence as an evidence score.

## Resale time and demand

The timing proxy requires both dates and measures days between listing and completed sale for the same product, condition and marketplace, restricted to the recent sale cohort. It includes known sale dates even when the actual price is unavailable. Same-day sales count as one modeled day so profit-per-day remains defined. A median needs at least three completed sales by default. The middle 50% of observed durations (P25 to P75) needs at least five. These limits are configurable.

An active listing has a known minimum duration, from listing date to observation date, and is right-censored. The sold-only median excludes these records, so selection bias can make the proxy optimistic. Timing quartiles describe the past sold sample and provide no prediction interval. Buy-tier recommendations require a timing estimate and at least one eligible actual sold price. This project has no independent historical evaluation or demonstrated prediction accuracy.

## Purchasing economics

The price basis is the USD item price. The model assumes the seller pays the outbound shipping and packaging in the configured schedule. The observed shipping field stays with each comparable record for context. If a marketplace passes shipping through or charges fees on taxes or shipping, reflect its economics in verified inputs or extend the fee model before relying on the estimate.

| Metric | Calculation |
| --- | --- |
| Acquisition cost | Purchase price + acquisition expenses such as inbound shipping or repairs |
| Gross spread | Estimated resale − purchase price |
| Marketplace fee | Estimated resale × illustrative selling rate |
| Payment processing | Estimated resale × processing rate + fixed transaction charge |
| Selling cost | Marketplace fee + processing + outbound shipping + packaging |
| Total expected costs | Acquisition cost + selling cost |
| Expected net profit | Estimated resale − total expected costs |
| Expected ROI | Expected net profit ÷ acquisition cost |
| Expected margin | Expected net profit ÷ estimated resale |
| Profit per day | Expected net profit ÷ estimated resale days |
| Maximum purchase price | `min(P − minimum profit, P / (1 + minimum ROI)) − acquisition expenses`, where `P` is estimated resale after selling costs |

The maximum offer rounds down to cents. A negative result means the profit and ROI floors are infeasible even at a zero purchase price. Unknown prices, unknown resale times and zero denominators produce unavailable metrics. USD inputs require cents and an explicit zero for a known zero cost. Rates and calculations use full precision before display rounding. Factory fee assumptions are illustrative across all six marketplaces. The workbook supports editable selling rates, processing fees, shipping, packaging, minimum profit, and minimum ROI. Saved inputs override their defaults after sync. The repository does not supply live fees, taxes, foreign exchange rates, or payout reconciliations.

## Score and marketplace selection

Each metric contributes its configured weight times its normalized value times 100. ROI, profit, velocity, and sales count divide by fixed benchmarks and clamp to [0, 1]. Speed uses `max(0, 1 − median days / speed benchmark)`. Confidence already uses [0, 1]. Missing score components contribute zero. Fixed benchmarks mean an opportunity's underlying score does not depend on which other opportunities are present.

An opportunity with no estimate or nonpositive expected profit is Avoid at zero points. Missing ROI, timing or confirmed sold prices, below-floor confidence, or a missed profit or ROI minimum blocks Buy tiers and caps the score below the Buy threshold. Eligible opportunities follow the configured Strong Buy, Buy and Monitor thresholds in descending order.

The engine evaluates every marketplace with price evidence. It selects the best recommendation tier, then the highest score, confidence and net profit. Exact ties follow the stable marketplace order. It sorts opportunities by descending score and uses opportunity ID to break ties on refresh. Excel recalculates financials, score and rank for the selected marketplace after cost edits. The Excel rank uses current row order for score ties. Marketplace reselection and evidence changes require a CLI refresh. The dashboard values sum or average applicable rows and show realized inventory performance separately.

## Inventory analytics

Open inventory includes Purchased, Ready to List and Listed. Capital tied up is its acquisition cost. Estimated inventory resale sums available sold-based values for open items. The dashboard reports estimate coverage. A listed marketplace, when supplied, restricts the value to that marketplace. Without a listing marketplace, the model chooses the highest-confidence sold-based estimate. Age counts days since acquisition for open stock. Listed items reaching the configured threshold are flagged for price review. Other aging open items are flagged to list.

Realized profit uses recorded item sale price minus acquisition and actual selling expenses. Actual ROI uses acquisition cost as denominator. Actual time to sell counts calendar days from listing to sale. A manually recorded profit plan provides the baseline for actual-minus-plan variance, which remains blank until both amounts exist. The database queries aggregate these metrics by product.

Trailing inventory turnover is the period acquisition cost of sold units divided by average opening and closing acquisition value. It uses a two-balance average and excludes Returned units, since the schema has no return date or refund ledger. A zero average balance makes turnover unavailable. The tool models one sale per inventory item. It rejects changing an item with a recorded sale back to an unsold status. Reports reject inventory dated after the cutoff because the database stores current inventory status. An as-of inventory status history and refund modeling would require additional records.

## Authorized data extensions

Start with accessible public listing pages and evidence supplied by the user. Use official APIs or exports where marketplace access and license terms allow it. An adapter can map platform IDs, sold status, date and price fields to the comparable schema, use a stable marketplace-prefixed listing ID, and tag the source Authorized API or Authorized Export. Retain the observation date and original URL where disclosure is permitted. Store raw exports privately. A future integration can reuse the same validations and transaction boundaries. Use the operational workspace for actual observations. [Research workflow](research_workflow.md)

Validation on real data would need known observation coverage, held-out sales collected after each forecast cutoff, and reported price and timing errors by marketplace and category. Survival modeling could include active listing durations if collection dates, delisting and censoring are reliable.
