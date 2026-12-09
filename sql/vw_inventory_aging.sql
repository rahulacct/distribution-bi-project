CREATE OR REPLACE VIEW `rahul-bi-portfolio.analytics.vw_inventory_aging` AS
WITH inv AS (
  SELECT
    dc.name                AS dc_name,
    ii.product_category    AS category,
    ii.cost,
    ii.sold_at IS NOT NULL AND ii.sold_at <= CURRENT_TIMESTAMP() AS is_sold,
    DATE_DIFF(CURRENT_DATE(), DATE(ii.created_at), DAY)          AS age_days
  FROM `bigquery-public-data.thelook_ecommerce.inventory_items` AS ii
  JOIN `bigquery-public-data.thelook_ecommerce.distribution_centers` AS dc
    ON ii.product_distribution_center_id = dc.id
  WHERE ii.created_at <= CURRENT_TIMESTAMP()
)
SELECT
  dc_name,
  category,
  CASE
    WHEN age_days <= 30  THEN '1) 0-30 days'
    WHEN age_days <= 90  THEN '2) 31-90 days'
    WHEN age_days <= 180 THEN '3) 91-180 days'
    ELSE '4) 180+ days'
  END                                      AS age_bucket,
  COUNT(*)                                 AS units_received,
  COUNTIF(is_sold)                         AS units_sold,
  COUNTIF(NOT is_sold)                     AS units_on_hand,
  ROUND(SUM(IF(NOT is_sold, cost, 0)), 2)  AS inventory_value_at_cost
FROM inv
GROUP BY dc_name, category, age_bucket
