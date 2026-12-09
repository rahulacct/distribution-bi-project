CREATE OR REPLACE VIEW `rahul-bi-portfolio.analytics.vw_dc_monthly_kpis` AS
WITH monthly AS (
  SELECT
    dc_name,
    order_month,
    COUNT(DISTINCT order_id)                                        AS orders,
    COUNT(*)                                                        AS items,
    SUM(IF(is_cancelled = 0 AND is_returned = 0, revenue, 0))       AS net_revenue,
    SUM(IF(is_cancelled = 0 AND is_returned = 0, gross_margin, 0))  AS net_gross_margin,
    AVG(hours_to_ship)                                              AS avg_hours_to_ship,
    AVG(hours_to_deliver)                                           AS avg_hours_to_deliver,
    AVG(is_returned)                                                AS return_rate,
    AVG(is_cancelled)                                               AS cancel_rate
  FROM `rahul-bi-portfolio.analytics.vw_order_items_enriched`
  GROUP BY dc_name, order_month
)
SELECT
  *,
  SAFE_DIVIDE(net_gross_margin, net_revenue)                       AS margin_pct,
  LAG(net_revenue) OVER w                                          AS prev_month_revenue,
  SAFE_DIVIDE(net_revenue - LAG(net_revenue) OVER w,
              LAG(net_revenue) OVER w)                             AS mom_growth,
  RANK() OVER (PARTITION BY order_month ORDER BY net_revenue DESC) AS revenue_rank_in_month
FROM monthly
WINDOW w AS (PARTITION BY dc_name ORDER BY order_month)
