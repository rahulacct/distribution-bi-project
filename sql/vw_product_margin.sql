CREATE OR REPLACE VIEW `rahul-bi-portfolio.analytics.vw_product_margin` AS
WITH product_perf AS (
  SELECT
    dc_name,
    category,
    product_name,
    COUNT(*)           AS units_sold,
    SUM(revenue)       AS revenue,
    SUM(product_cost)  AS cost,
    SUM(gross_margin)  AS gross_margin
  FROM `rahul-bi-portfolio.analytics.vw_order_items_enriched`
  WHERE is_cancelled = 0 AND is_returned = 0
  GROUP BY dc_name, category, product_name
)
SELECT
  *,
  SAFE_DIVIDE(gross_margin, revenue)                                       AS margin_pct,
  ROW_NUMBER() OVER (PARTITION BY dc_name ORDER BY gross_margin DESC)      AS margin_rank_in_dc,
  SAFE_DIVIDE(gross_margin, SUM(gross_margin) OVER (PARTITION BY dc_name)) AS share_of_dc_margin
FROM product_perf
