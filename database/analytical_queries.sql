-- Run with sqlite3 .local/workspace.sqlite < database/analytical_queries.sql
-- Price and liquidity by marketplace and category (all observed history).
SELECT marketplace, category, COUNT(*) AS observations,
       SUM(status = 'Active') AS active_count, SUM(status = 'Sold') AS sold_count,
       ROUND(AVG(CASE WHEN status = 'Active' THEN asking_price END), 2) AS avg_active_ask,
       ROUND(AVG(sold_price), 2) AS avg_closed_sale
FROM listing_details
GROUP BY marketplace, category
ORDER BY category, avg_closed_sale DESC;

-- Exact matched-product marketplace comparison, with each mean ranked in its peer set.
WITH matched AS (
    SELECT product_id, condition, marketplace, AVG(sold_price) AS mean_price, COUNT(sold_price) AS sales
    FROM listing_details
    WHERE status = 'Sold'
    GROUP BY product_id, condition, marketplace
    HAVING COUNT(sold_price) >= 3
), compared AS (
    SELECT *, DENSE_RANK() OVER (PARTITION BY product_id, condition ORDER BY mean_price DESC) AS price_rank,
           mean_price - AVG(mean_price) OVER (PARTITION BY product_id, condition) AS difference_from_peer_mean
    FROM matched
)
SELECT p.title, p.size, c.condition, c.marketplace, c.sales, ROUND(c.mean_price, 2) AS mean_price,
       c.price_rank, ROUND(c.difference_from_peer_mean, 2) AS difference_from_peer_mean
FROM compared c JOIN products p USING (product_id)
WHERE c.product_id IN (SELECT product_id FROM matched GROUP BY product_id HAVING COUNT(*) > 1)
ORDER BY c.product_id, c.condition, c.price_rank, c.marketplace LIMIT 30;

-- Score rank and volume of Buy-tier opportunities by the selected marketplace.
SELECT a.rank, p.title, p.size, o.condition, m.name AS marketplace, a.score, a.recommendation,
       ROUND(a.net_profit, 2) AS net_profit, ROUND(a.roi * 100, 1) AS roi_pct,
       SUM(a.recommendation IN ('Buy', 'Strong Buy')) OVER (PARTITION BY a.marketplace_id) AS market_buy_count
FROM analysis_results a
JOIN sourcing_opportunities o USING (opportunity_id) JOIN products p USING (product_id)
LEFT JOIN marketplaces m ON m.marketplace_id = a.marketplace_id
ORDER BY a.rank LIMIT 20;

-- Open stock aging as of the last analysis, with current date as a fallback.
WITH cutoff AS (
    SELECT COALESCE(MAX(as_of), date('now')) AS as_of FROM analysis_results
), aging AS (
    SELECT inventory_id, p.category, i.status,
           CAST(julianday(c.as_of) - julianday(i.purchase_date) AS INTEGER) AS days_held,
           i.purchase_price + i.acquisition_expenses AS capital
    FROM inventory i JOIN products p USING (product_id) CROSS JOIN cutoff c
    WHERE i.status IN ('Purchased', 'Ready to List', 'Listed') AND i.purchase_date <= c.as_of
)
SELECT category, CASE WHEN days_held >= 60 THEN '60+ days' WHEN days_held >= 30 THEN '30–59 days'
                      ELSE '0–29 days' END AS age_band, COUNT(*) AS units, ROUND(SUM(capital), 2) AS capital
FROM aging GROUP BY category, age_band ORDER BY category, MIN(days_held);

-- Product-level realized performance. Aggregate ROI uses total acquisition as denominator.
WITH actuals AS (
    SELECT product_id, purchase_price + acquisition_expenses AS acquisition,
           sale_price - actual_expenses - purchase_price - acquisition_expenses AS realized,
           planned_net_profit, julianday(sale_date) - julianday(listing_date) AS days_to_sell
    FROM inventory_details WHERE status = 'Sold'
)
SELECT p.title, p.size, COUNT(*) AS units_sold, ROUND(SUM(a.realized), 2) AS realized_profit,
       ROUND(100 * SUM(a.realized) / NULLIF(SUM(a.acquisition), 0), 1) AS actual_roi_pct,
       ROUND(AVG(a.days_to_sell), 1) AS mean_days_to_sell,
       ROUND(SUM(CASE WHEN a.planned_net_profit IS NOT NULL THEN a.realized - a.planned_net_profit END), 2)
       AS total_variance_from_recorded_plans
FROM actuals a JOIN products p USING (product_id)
GROUP BY p.product_id ORDER BY realized_profit DESC;
