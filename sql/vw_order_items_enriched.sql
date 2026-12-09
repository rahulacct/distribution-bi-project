CREATE OR REPLACE VIEW `rahul-bi-portfolio.analytics.vw_order_items_enriched` AS
SELECT
  oi.id                AS order_item_id,
  oi.order_id,
  oi.status,
  oi.created_at,
  oi.shipped_at,
  oi.delivered_at,
  oi.returned_at,
  DATE_TRUNC(DATE(oi.created_at), MONTH)          AS order_month,
  dc.id                AS dc_id,
  dc.name              AS dc_name,
  p.category,
  p.name               AS product_name,
  oi.sale_price        AS revenue,
  p.cost               AS product_cost,
  oi.sale_price - p.cost                           AS gross_margin,
  TIMESTAMP_DIFF(oi.shipped_at, oi.created_at, HOUR)   AS hours_to_ship,
  TIMESTAMP_DIFF(oi.delivered_at, oi.created_at, HOUR) AS hours_to_deliver,
  IF(oi.status = 'Returned', 1, 0)                 AS is_returned,
  IF(oi.status = 'Cancelled', 1, 0)                AS is_cancelled
FROM `bigquery-public-data.thelook_ecommerce.order_items` AS oi
JOIN `bigquery-public-data.thelook_ecommerce.products` AS p
  ON oi.product_id = p.id
JOIN `bigquery-public-data.thelook_ecommerce.distribution_centers` AS dc
  ON p.distribution_center_id = dc.id
WHERE oi.created_at <= CURRENT_TIMESTAMP()
