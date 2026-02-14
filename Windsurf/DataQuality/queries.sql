-- =============================================================================
-- BigQuery SQL Queries for Metric-Level Data Quality Agent
-- All queries used by agent.py for outlier detection and quantification
-- =============================================================================

-- -----------------------------------------------------------------------------
-- Query 1: Check if table exists in the dataset
-- Purpose: Validate that the target table exists before proceeding
-- -----------------------------------------------------------------------------
SELECT COUNT(*) as cnt
FROM `{project}.{dataset}.INFORMATION_SCHEMA.TABLES`
WHERE table_name = @table_name;


-- -----------------------------------------------------------------------------
-- Query 2: Check if column exists and get its data type
-- Purpose: Validate column existence and ensure it is a numeric type
-- -----------------------------------------------------------------------------
SELECT data_type
FROM `{project}.{dataset}.INFORMATION_SCHEMA.COLUMNS`
WHERE table_name = @table_name 
  AND column_name = @column_name;


-- -----------------------------------------------------------------------------
-- Query 3: Get all column names for primary key detection
-- Purpose: Identify potential primary key columns for outlier row identification
-- -----------------------------------------------------------------------------
SELECT column_name
FROM `{project}.{dataset}.INFORMATION_SCHEMA.COLUMNS`
WHERE table_name = @table_name
ORDER BY ordinal_position;


-- -----------------------------------------------------------------------------
-- Query 4: Get row count and null ratio for data readiness check
-- Purpose: Assess data completeness and determine if sufficient data exists
-- -----------------------------------------------------------------------------
SELECT
    COUNT(*) as total_rows,
    COUNTIF(`{metric_column}` IS NULL) as null_count
FROM `{project}.{dataset}.{table}`;


-- -----------------------------------------------------------------------------
-- Query 5: Check for constant value in metric column
-- Purpose: Detect if metric has single distinct value (no variance = no outliers)
-- -----------------------------------------------------------------------------
SELECT
    COUNT(DISTINCT `{metric_column}`) as distinct_count,
    MIN(`{metric_column}`) as min_val
FROM `{project}.{dataset}.{table}`
WHERE `{metric_column}` IS NOT NULL;


-- -----------------------------------------------------------------------------
-- Query 6: Profile metric - compute descriptive statistics and percentiles
-- Purpose: Generate statistical profile for threshold computation
-- -----------------------------------------------------------------------------
SELECT
    COUNT(`{metric_column}`) as count,
    AVG(`{metric_column}`) as mean,
    STDDEV(`{metric_column}`) as stddev,
    MIN(`{metric_column}`) as min,
    MAX(`{metric_column}`) as max,
    APPROX_QUANTILES(`{metric_column}`, 100)[OFFSET(25)] as p25,
    APPROX_QUANTILES(`{metric_column}`, 100)[OFFSET(50)] as median,
    APPROX_QUANTILES(`{metric_column}`, 100)[OFFSET(75)] as p75,
    APPROX_QUANTILES(`{metric_column}`, 100)[OFFSET(5)] as p05,
    APPROX_QUANTILES(`{metric_column}`, 100)[OFFSET(95)] as p95
FROM `{project}.{dataset}.{table}`
WHERE `{metric_column}` IS NOT NULL;


-- -----------------------------------------------------------------------------
-- Query 7: Compute Median Absolute Deviation (MAD) for MAD-based detection
-- Purpose: Calculate MAD statistic for robust outlier threshold computation
-- -----------------------------------------------------------------------------
SELECT
    APPROX_QUANTILES(ABS(`{metric_column}` - @median), 100)[OFFSET(50)] as mad
FROM `{project}.{dataset}.{table}`
WHERE `{metric_column}` IS NOT NULL;


-- -----------------------------------------------------------------------------
-- Query 8: Extract candidate outlier rows using IQR method
-- Purpose: Fetch all rows where metric value falls outside IQR-based thresholds
-- -----------------------------------------------------------------------------
SELECT
    {pk_columns},
    `{metric_column}` as metric_value,
    CASE
        WHEN `{metric_column}` < @lower_threshold THEN 'OUTLIER_LOW'
        WHEN `{metric_column}` > @upper_threshold THEN 'OUTLIER_HIGH'
    END as outlier_type,
    CASE
        WHEN `{metric_column}` < @lower_threshold THEN (@p25 - `{metric_column}`) / NULLIF(@iqr, 0)
        WHEN `{metric_column}` > @upper_threshold THEN (`{metric_column}` - @p75) / NULLIF(@iqr, 0)
        ELSE 0
    END as deviation
FROM `{project}.{dataset}.{table}`
WHERE `{metric_column}` IS NOT NULL
  AND (`{metric_column}` < @lower_threshold OR `{metric_column}` > @upper_threshold)
ORDER BY deviation DESC;


-- -----------------------------------------------------------------------------
-- Query 9: Extract candidate outlier rows using Z-score method
-- Purpose: Fetch all rows where metric value exceeds Z-score threshold (default: 3)
-- -----------------------------------------------------------------------------
SELECT
    {pk_columns},
    `{metric_column}` as metric_value,
    CASE
        WHEN `{metric_column}` < @lower_threshold THEN 'OUTLIER_LOW'
        WHEN `{metric_column}` > @upper_threshold THEN 'OUTLIER_HIGH'
    END as outlier_type,
    ABS((`{metric_column}` - @mean) / NULLIF(@stddev, 0)) as deviation
FROM `{project}.{dataset}.{table}`
WHERE `{metric_column}` IS NOT NULL
  AND (`{metric_column}` < @lower_threshold OR `{metric_column}` > @upper_threshold)
ORDER BY deviation DESC;


-- -----------------------------------------------------------------------------
-- Query 10: Extract candidate outlier rows using MAD method
-- Purpose: Fetch all rows where metric value exceeds MAD-based threshold
-- -----------------------------------------------------------------------------
SELECT
    {pk_columns},
    `{metric_column}` as metric_value,
    CASE
        WHEN `{metric_column}` < @lower_threshold THEN 'OUTLIER_LOW'
        WHEN `{metric_column}` > @upper_threshold THEN 'OUTLIER_HIGH'
    END as outlier_type,
    ABS((`{metric_column}` - @median) / NULLIF(1.4826 * @mad, 0)) as deviation
FROM `{project}.{dataset}.{table}`
WHERE `{metric_column}` IS NOT NULL
  AND (`{metric_column}` < @lower_threshold OR `{metric_column}` > @upper_threshold)
ORDER BY deviation DESC;


-- -----------------------------------------------------------------------------
-- Query 11: Compute outlier counts and shares
-- Purpose: Quantify outliers by counting high/low outliers for summary statistics
-- -----------------------------------------------------------------------------
SELECT
    COUNTIF(`{metric_column}` < @lower_threshold) as low_count,
    COUNTIF(`{metric_column}` > @upper_threshold) as high_count,
    COUNTIF(`{metric_column}` < @lower_threshold OR `{metric_column}` > @upper_threshold) as total_outliers
FROM `{project}.{dataset}.{table}`
WHERE `{metric_column}` IS NOT NULL;


-- =============================================================================
-- THRESHOLD COMPUTATION FORMULAS (for reference, computed in Python)
-- =============================================================================

-- IQR Method (default):
--   IQR = Q3 - Q1 (p75 - p25)
--   lower_threshold = Q1 - 1.5 * IQR
--   upper_threshold = Q3 + 1.5 * IQR

-- Z-score Method:
--   lower_threshold = mean - 3 * stddev
--   upper_threshold = mean + 3 * stddev

-- MAD Method (Modified Z-score):
--   k = 1.4826 (consistency constant for normal distribution)
--   lower_threshold = median - 3 * k * MAD
--   upper_threshold = median + 3 * k * MAD
