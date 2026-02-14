-- EDA SQL Queries for Metric: order_service_time
-- Date Range: 2026-01-01 to 2026-01-31
-- Generated: 2026-02-10 14:58:58

-- Query 1: Analysis by item_category
SELECT item_category AS item_category, AVG(order_service_time) AS mean_order_service_time, COUNT(*) * 100.0 / SUM(COUNT(*)) OVER() AS share_pct
FROM `gcp-daci-omni-edp-prd.daci_omni_edp_gold.edp_dst_orderline_level`
WHERE DATE(order_delivered_timestamp) >= '2026-01-01'
  AND DATE(order_delivered_timestamp) <= '2026-01-31'
  AND order_line_number = 1
  AND order_service_time IS NOT NULL
  AND UPPER(resource_type) NOT IN (
    'HALF DEDICATED BOX TRUCK',
    'DEDICATED BOX TRUCK',
    'GIG EXTRA LARGE',
    'GIG LARGE',
    'GIG MEDIUM',
    'GIG MICRO',
    'GIG SMALL',
    'GIG STANDARD',
    'NO_DATA'
  )
GROUP BY item_category
ORDER BY share_pct DESC;

-- Query 2: Analysis by resource_type
SELECT resource_type AS resource_type, AVG(order_service_time) AS mean_order_service_time, COUNT(*) * 100.0 / SUM(COUNT(*)) OVER() AS share_pct
FROM `gcp-daci-omni-edp-prd.daci_omni_edp_gold.edp_dst_orderline_level`
WHERE DATE(order_delivered_timestamp) >= '2026-01-01'
  AND DATE(order_delivered_timestamp) <= '2026-01-31'
  AND order_line_number = 1
  AND order_service_time IS NOT NULL
  AND UPPER(resource_type) NOT IN (
    'HALF DEDICATED BOX TRUCK',
    'DEDICATED BOX TRUCK',
    'GIG EXTRA LARGE',
    'GIG LARGE',
    'GIG MEDIUM',
    'GIG MICRO',
    'GIG SMALL',
    'GIG STANDARD',
    'NO_DATA'
  )
GROUP BY resource_type
ORDER BY share_pct DESC;

-- Query 3: Analysis by major_appliance_flag
SELECT major_appliance_flag AS major_appliance_flag, AVG(order_service_time) AS mean_order_service_time, COUNT(*) * 100.0 / SUM(COUNT(*)) OVER() AS share_pct
FROM `gcp-daci-omni-edp-prd.daci_omni_edp_gold.edp_dst_orderline_level`
WHERE DATE(order_delivered_timestamp) >= '2026-01-01'
  AND DATE(order_delivered_timestamp) <= '2026-01-31'
  AND order_line_number = 1
  AND order_service_time IS NOT NULL
  AND UPPER(resource_type) NOT IN (
    'HALF DEDICATED BOX TRUCK',
    'DEDICATED BOX TRUCK',
    'GIG EXTRA LARGE',
    'GIG LARGE',
    'GIG MEDIUM',
    'GIG MICRO',
    'GIG SMALL',
    'GIG STANDARD',
    'NO_DATA'
  )
GROUP BY major_appliance_flag
ORDER BY share_pct DESC;

-- Query 4: Analysis by source_channel
SELECT source_channel AS source_channel, AVG(order_service_time) AS mean_order_service_time, COUNT(*) * 100.0 / SUM(COUNT(*)) OVER() AS share_pct
FROM `gcp-daci-omni-edp-prd.daci_omni_edp_gold.edp_dst_orderline_level`
WHERE DATE(order_delivered_timestamp) >= '2026-01-01'
  AND DATE(order_delivered_timestamp) <= '2026-01-31'
  AND order_line_number = 1
  AND order_service_time IS NOT NULL
  AND UPPER(resource_type) NOT IN (
    'HALF DEDICATED BOX TRUCK',
    'DEDICATED BOX TRUCK',
    'GIG EXTRA LARGE',
    'GIG LARGE',
    'GIG MEDIUM',
    'GIG MICRO',
    'GIG SMALL',
    'GIG STANDARD',
    'NO_DATA'
  )
GROUP BY source_channel
ORDER BY share_pct DESC;

-- Query 5: Analysis by haul_away_flag
SELECT haul_away_flag AS haul_away_flag, AVG(order_service_time) AS mean_order_service_time, COUNT(*) * 100.0 / SUM(COUNT(*)) OVER() AS share_pct
FROM `gcp-daci-omni-edp-prd.daci_omni_edp_gold.edp_dst_orderline_level`
WHERE DATE(order_delivered_timestamp) >= '2026-01-01'
  AND DATE(order_delivered_timestamp) <= '2026-01-31'
  AND order_line_number = 1
  AND order_service_time IS NOT NULL
  AND UPPER(resource_type) NOT IN (
    'HALF DEDICATED BOX TRUCK',
    'DEDICATED BOX TRUCK',
    'GIG EXTRA LARGE',
    'GIG LARGE',
    'GIG MEDIUM',
    'GIG MICRO',
    'GIG SMALL',
    'GIG STANDARD',
    'NO_DATA'
  )
GROUP BY haul_away_flag
ORDER BY share_pct DESC;

-- Query 6: Analysis by customer_is_pro_order
SELECT customer_is_pro_order AS customer_is_pro_order, AVG(order_service_time) AS mean_order_service_time, COUNT(*) * 100.0 / SUM(COUNT(*)) OVER() AS share_pct
FROM `gcp-daci-omni-edp-prd.daci_omni_edp_gold.edp_dst_orderline_level`
WHERE DATE(order_delivered_timestamp) >= '2026-01-01'
  AND DATE(order_delivered_timestamp) <= '2026-01-31'
  AND order_line_number = 1
  AND order_service_time IS NOT NULL
  AND UPPER(resource_type) NOT IN (
    'HALF DEDICATED BOX TRUCK',
    'DEDICATED BOX TRUCK',
    'GIG EXTRA LARGE',
    'GIG LARGE',
    'GIG MEDIUM',
    'GIG MICRO',
    'GIG SMALL',
    'GIG STANDARD',
    'NO_DATA'
  )
GROUP BY customer_is_pro_order
ORDER BY share_pct DESC;

-- Query 7: Analysis by delivery_task_type
SELECT delivery_task_type AS delivery_task_type, AVG(order_service_time) AS mean_order_service_time, COUNT(*) * 100.0 / SUM(COUNT(*)) OVER() AS share_pct
FROM `gcp-daci-omni-edp-prd.daci_omni_edp_gold.edp_dst_orderline_level`
WHERE DATE(order_delivered_timestamp) >= '2026-01-01'
  AND DATE(order_delivered_timestamp) <= '2026-01-31'
  AND order_line_number = 1
  AND order_service_time IS NOT NULL
  AND UPPER(resource_type) NOT IN (
    'HALF DEDICATED BOX TRUCK',
    'DEDICATED BOX TRUCK',
    'GIG EXTRA LARGE',
    'GIG LARGE',
    'GIG MEDIUM',
    'GIG MICRO',
    'GIG SMALL',
    'GIG STANDARD',
    'NO_DATA'
  )
GROUP BY delivery_task_type
ORDER BY share_pct DESC;

-- Query 8: Analysis by commercial_or_customer
SELECT commercial_or_customer AS commercial_or_customer, AVG(order_service_time) AS mean_order_service_time, COUNT(*) * 100.0 / SUM(COUNT(*)) OVER() AS share_pct
FROM `gcp-daci-omni-edp-prd.daci_omni_edp_gold.edp_dst_orderline_level`
WHERE DATE(order_delivered_timestamp) >= '2026-01-01'
  AND DATE(order_delivered_timestamp) <= '2026-01-31'
  AND order_line_number = 1
  AND order_service_time IS NOT NULL
  AND UPPER(resource_type) NOT IN (
    'HALF DEDICATED BOX TRUCK',
    'DEDICATED BOX TRUCK',
    'GIG EXTRA LARGE',
    'GIG LARGE',
    'GIG MEDIUM',
    'GIG MICRO',
    'GIG SMALL',
    'GIG STANDARD',
    'NO_DATA'
  )
GROUP BY commercial_or_customer
ORDER BY share_pct DESC;

-- Query 9: Analysis by resource_company_name
SELECT resource_company_name AS resource_company_name, AVG(order_service_time) AS mean_order_service_time, COUNT(*) * 100.0 / SUM(COUNT(*)) OVER() AS share_pct
FROM `gcp-daci-omni-edp-prd.daci_omni_edp_gold.edp_dst_orderline_level`
WHERE DATE(order_delivered_timestamp) >= '2026-01-01'
  AND DATE(order_delivered_timestamp) <= '2026-01-31'
  AND order_line_number = 1
  AND order_service_time IS NOT NULL
  AND UPPER(resource_type) NOT IN (
    'HALF DEDICATED BOX TRUCK',
    'DEDICATED BOX TRUCK',
    'GIG EXTRA LARGE',
    'GIG LARGE',
    'GIG MEDIUM',
    'GIG MICRO',
    'GIG SMALL',
    'GIG STANDARD',
    'NO_DATA'
  )
GROUP BY resource_company_name
ORDER BY share_pct DESC;

-- Query 10: Analysis by Weekday
SELECT FORMAT_DATE('%A', order_delivered_timestamp) AS Weekday, AVG(order_service_time) AS mean_order_service_time, COUNT(*) * 100.0 / SUM(COUNT(*)) OVER() AS share_pct
FROM `gcp-daci-omni-edp-prd.daci_omni_edp_gold.edp_dst_orderline_level`
WHERE DATE(order_delivered_timestamp) >= '2026-01-01'
  AND DATE(order_delivered_timestamp) <= '2026-01-31'
  AND order_line_number = 1
  AND order_service_time IS NOT NULL
  AND UPPER(resource_type) NOT IN (
    'HALF DEDICATED BOX TRUCK',
    'DEDICATED BOX TRUCK',
    'GIG EXTRA LARGE',
    'GIG LARGE',
    'GIG MEDIUM',
    'GIG MICRO',
    'GIG SMALL',
    'GIG STANDARD',
    'NO_DATA'
  )
GROUP BY FORMAT_DATE('%A', order_delivered_timestamp)
ORDER BY share_pct DESC;

-- Query 11: Analysis by Month
SELECT FORMAT_DATE('%B', order_delivered_timestamp) AS Month, AVG(order_service_time) AS mean_order_service_time, COUNT(*) * 100.0 / SUM(COUNT(*)) OVER() AS share_pct
FROM `gcp-daci-omni-edp-prd.daci_omni_edp_gold.edp_dst_orderline_level`
WHERE DATE(order_delivered_timestamp) >= '2026-01-01'
  AND DATE(order_delivered_timestamp) <= '2026-01-31'
  AND order_line_number = 1
  AND order_service_time IS NOT NULL
  AND UPPER(resource_type) NOT IN (
    'HALF DEDICATED BOX TRUCK',
    'DEDICATED BOX TRUCK',
    'GIG EXTRA LARGE',
    'GIG LARGE',
    'GIG MEDIUM',
    'GIG MICRO',
    'GIG SMALL',
    'GIG STANDARD',
    'NO_DATA'
  )
GROUP BY FORMAT_DATE('%B', order_delivered_timestamp)
ORDER BY share_pct DESC;

-- Query 12: Analysis by Hour
SELECT EXTRACT(HOUR FROM order_delivered_timestamp) AS Hour, AVG(order_service_time) AS mean_order_service_time, COUNT(*) * 100.0 / SUM(COUNT(*)) OVER() AS share_pct
FROM `gcp-daci-omni-edp-prd.daci_omni_edp_gold.edp_dst_orderline_level`
WHERE DATE(order_delivered_timestamp) >= '2026-01-01'
  AND DATE(order_delivered_timestamp) <= '2026-01-31'
  AND order_line_number = 1
  AND order_service_time IS NOT NULL
  AND UPPER(resource_type) NOT IN (
    'HALF DEDICATED BOX TRUCK',
    'DEDICATED BOX TRUCK',
    'GIG EXTRA LARGE',
    'GIG LARGE',
    'GIG MEDIUM',
    'GIG MICRO',
    'GIG SMALL',
    'GIG STANDARD',
    'NO_DATA'
  )
GROUP BY EXTRACT(HOUR FROM order_delivered_timestamp)
ORDER BY share_pct DESC;
