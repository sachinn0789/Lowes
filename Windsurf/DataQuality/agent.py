#!/usr/bin/env python3
"""
Metric-Level Data Quality Agent for BigQuery
Detects statistical outliers for a specified numeric metric.
"""

import argparse
import json
import os
import sys
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import pandas as pd
import yaml
from google.cloud import bigquery
from google.oauth2 import service_account
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils.dataframe import dataframe_to_rows

# Constants
MIN_ROWS_THRESHOLD = 30
RANDOM_SEED = 42


def load_config(config_path: str) -> Dict[str, Any]:
    """Load and validate YAML configuration."""
    with open(config_path, "r") as f:
        config = yaml.safe_load(f)
    
    required_keys = ["gcp_project", "dataset", "table", "metric_column"]
    for key in required_keys:
        if key not in config or not config[key]:
            raise ValueError(f"Missing required config key: {key}")
    
    config.setdefault("detection_method", "iqr")
    config.setdefault("output_path", "./output")
    config.setdefault("credentials_path", None)
    
    if config["detection_method"] not in ("iqr", "zscore", "mad"):
        raise ValueError(f"Invalid detection_method: {config['detection_method']}. Must be iqr, zscore, or mad.")
    
    return config


def get_bq_client(config: Dict[str, Any]) -> bigquery.Client:
    """Initialize BigQuery client with optional service account credentials."""
    if config.get("credentials_path"):
        credentials = service_account.Credentials.from_service_account_file(
            config["credentials_path"],
            scopes=["https://www.googleapis.com/auth/bigquery.readonly"]
        )
        return bigquery.Client(project=config["gcp_project"], credentials=credentials)
    return bigquery.Client(project=config["gcp_project"])


def get_full_table_id(config: Dict[str, Any]) -> str:
    """Return fully qualified table ID."""
    return f"{config['gcp_project']}.{config['dataset']}.{config['table']}"


def validate_table_exists(client: bigquery.Client, config: Dict[str, Any]) -> bool:
    """Check if table exists in BigQuery."""
    query = """
    SELECT COUNT(*) as cnt
    FROM `{project}.{dataset}.INFORMATION_SCHEMA.TABLES`
    WHERE table_name = @table_name
    """.format(project=config["gcp_project"], dataset=config["dataset"])
    
    job_config = bigquery.QueryJobConfig(
        query_parameters=[
            bigquery.ScalarQueryParameter("table_name", "STRING", config["table"])
        ]
    )
    result = client.query(query, job_config=job_config).result()
    row = list(result)[0]
    return row.cnt > 0


def validate_column_exists(client: bigquery.Client, config: Dict[str, Any]) -> Tuple[bool, Optional[str]]:
    """Check if column exists and is numeric."""
    query = """
    SELECT data_type
    FROM `{project}.{dataset}.INFORMATION_SCHEMA.COLUMNS`
    WHERE table_name = @table_name AND column_name = @column_name
    """.format(project=config["gcp_project"], dataset=config["dataset"])
    
    job_config = bigquery.QueryJobConfig(
        query_parameters=[
            bigquery.ScalarQueryParameter("table_name", "STRING", config["table"]),
            bigquery.ScalarQueryParameter("column_name", "STRING", config["metric_column"])
        ]
    )
    result = client.query(query, job_config=job_config).result()
    rows = list(result)
    if not rows:
        return False, None
    
    data_type = rows[0].data_type.upper()
    numeric_types = ("INT64", "FLOAT64", "NUMERIC", "BIGNUMERIC", "INT", "FLOAT", "INTEGER", "DECIMAL")
    if not any(nt in data_type for nt in numeric_types):
        return False, data_type
    return True, data_type


def get_primary_key_columns(client: bigquery.Client, config: Dict[str, Any]) -> List[str]:
    """Attempt to identify primary key columns (columns with 'id' in name or first column)."""
    query = """
    SELECT column_name
    FROM `{project}.{dataset}.INFORMATION_SCHEMA.COLUMNS`
    WHERE table_name = @table_name
    ORDER BY ordinal_position
    """.format(project=config["gcp_project"], dataset=config["dataset"])
    
    job_config = bigquery.QueryJobConfig(
        query_parameters=[
            bigquery.ScalarQueryParameter("table_name", "STRING", config["table"])
        ]
    )
    result = client.query(query, job_config=job_config).result()
    columns = [row.column_name for row in result]
    
    pk_candidates = [c for c in columns if "id" in c.lower()]
    if pk_candidates:
        return pk_candidates[:2]
    return columns[:1] if columns else []


def get_row_count_and_null_ratio(client: bigquery.Client, config: Dict[str, Any]) -> Tuple[int, float]:
    """Get total row count and null ratio for the metric column."""
    table_id = get_full_table_id(config)
    metric_col = config["metric_column"]
    
    query = f"""
    SELECT
        COUNT(*) as total_rows,
        COUNTIF(`{metric_col}` IS NULL) as null_count
    FROM `{table_id}`
    """
    result = client.query(query).result()
    row = list(result)[0]
    total_rows = row.total_rows
    null_ratio = row.null_count / total_rows if total_rows > 0 else 0.0
    return total_rows, null_ratio


def check_constant_value(client: bigquery.Client, config: Dict[str, Any]) -> Tuple[bool, Optional[float]]:
    """Check if metric column has constant (single distinct) value."""
    table_id = get_full_table_id(config)
    metric_col = config["metric_column"]
    
    query = f"""
    SELECT
        COUNT(DISTINCT `{metric_col}`) as distinct_count,
        MIN(`{metric_col}`) as min_val
    FROM `{table_id}`
    WHERE `{metric_col}` IS NOT NULL
    """
    result = client.query(query).result()
    row = list(result)[0]
    is_constant = row.distinct_count <= 1
    return is_constant, row.min_val if is_constant else None


def get_metric_profile(client: bigquery.Client, config: Dict[str, Any]) -> Dict[str, Any]:
    """Profile the metric: count, mean, median, stddev, min, max, percentiles."""
    table_id = get_full_table_id(config)
    metric_col = config["metric_column"]
    
    query = f"""
    SELECT
        COUNT(`{metric_col}`) as count,
        AVG(`{metric_col}`) as mean,
        STDDEV(`{metric_col}`) as stddev,
        MIN(`{metric_col}`) as min,
        MAX(`{metric_col}`) as max,
        APPROX_QUANTILES(`{metric_col}`, 100)[OFFSET(25)] as p25,
        APPROX_QUANTILES(`{metric_col}`, 100)[OFFSET(50)] as median,
        APPROX_QUANTILES(`{metric_col}`, 100)[OFFSET(75)] as p75,
        APPROX_QUANTILES(`{metric_col}`, 100)[OFFSET(5)] as p05,
        APPROX_QUANTILES(`{metric_col}`, 100)[OFFSET(95)] as p95
    FROM `{table_id}`
    WHERE `{metric_col}` IS NOT NULL
    """
    result = client.query(query).result()
    row = list(result)[0]
    
    return {
        "count": row.count,
        "mean": float(row.mean) if row.mean is not None else None,
        "stddev": float(row.stddev) if row.stddev is not None else None,
        "min": float(row.min) if row.min is not None else None,
        "max": float(row.max) if row.max is not None else None,
        "p05": float(row.p05) if row.p05 is not None else None,
        "p25": float(row.p25) if row.p25 is not None else None,
        "median": float(row.median) if row.median is not None else None,
        "p75": float(row.p75) if row.p75 is not None else None,
        "p95": float(row.p95) if row.p95 is not None else None,
    }


def compute_thresholds_iqr(profile: Dict[str, Any], multiplier: float = 1.5) -> Tuple[float, float]:
    """Compute IQR-based thresholds."""
    q1 = profile["p25"]
    q3 = profile["p75"]
    iqr = q3 - q1
    lower = q1 - multiplier * iqr
    upper = q3 + multiplier * iqr
    return lower, upper


def compute_thresholds_zscore(profile: Dict[str, Any], threshold: float = 3.0) -> Tuple[float, float]:
    """Compute Z-score based thresholds."""
    mean = profile["mean"]
    stddev = profile["stddev"]
    if stddev is None or stddev == 0:
        return mean, mean
    lower = mean - threshold * stddev
    upper = mean + threshold * stddev
    return lower, upper


def get_mad(client: bigquery.Client, config: Dict[str, Any], median: float) -> float:
    """Compute Median Absolute Deviation (MAD)."""
    table_id = get_full_table_id(config)
    metric_col = config["metric_column"]
    
    query = f"""
    SELECT
        APPROX_QUANTILES(ABS(`{metric_col}` - @median), 100)[OFFSET(50)] as mad
    FROM `{table_id}`
    WHERE `{metric_col}` IS NOT NULL
    """
    job_config = bigquery.QueryJobConfig(
        query_parameters=[
            bigquery.ScalarQueryParameter("median", "FLOAT64", median)
        ]
    )
    result = client.query(query, job_config=job_config).result()
    row = list(result)[0]
    return float(row.mad) if row.mad is not None else 0.0


def compute_thresholds_mad(profile: Dict[str, Any], mad: float, threshold: float = 3.0) -> Tuple[float, float]:
    """Compute MAD-based thresholds using modified Z-score."""
    median = profile["median"]
    k = 1.4826  # consistency constant for normal distribution
    if mad == 0:
        return median, median
    lower = median - threshold * k * mad
    upper = median + threshold * k * mad
    return lower, upper


def fetch_outliers(
    client: bigquery.Client,
    config: Dict[str, Any],
    pk_columns: List[str],
    lower_threshold: float,
    upper_threshold: float,
    profile: Dict[str, Any],
    method: str
) -> pd.DataFrame:
    """Fetch outlier rows from BigQuery."""
    table_id = get_full_table_id(config)
    metric_col = config["metric_column"]
    
    pk_select = ", ".join([f"`{c}`" for c in pk_columns]) if pk_columns else "ROW_NUMBER() OVER() as row_num"
    
    if method == "zscore":
        deviation_expr = f"ABS((`{metric_col}` - {profile['mean']}) / NULLIF({profile['stddev']}, 0))"
    elif method == "mad":
        mad_val = profile.get("mad", 1)
        k = 1.4826
        deviation_expr = f"ABS((`{metric_col}` - {profile['median']}) / NULLIF({k * mad_val}, 0))"
    else:  # iqr
        iqr = profile["p75"] - profile["p25"]
        deviation_expr = f"""
        CASE
            WHEN `{metric_col}` < {lower_threshold} THEN ({profile['p25']} - `{metric_col}`) / NULLIF({iqr}, 0)
            WHEN `{metric_col}` > {upper_threshold} THEN (`{metric_col}` - {profile['p75']}) / NULLIF({iqr}, 0)
            ELSE 0
        END
        """
    
    query = f"""
    SELECT
        {pk_select},
        `{metric_col}` as metric_value,
        CASE
            WHEN `{metric_col}` < @lower_threshold THEN 'OUTLIER_LOW'
            WHEN `{metric_col}` > @upper_threshold THEN 'OUTLIER_HIGH'
        END as outlier_type,
        {deviation_expr} as deviation
    FROM `{table_id}`
    WHERE `{metric_col}` IS NOT NULL
      AND (`{metric_col}` < @lower_threshold OR `{metric_col}` > @upper_threshold)
    ORDER BY deviation DESC
    """
    
    job_config = bigquery.QueryJobConfig(
        query_parameters=[
            bigquery.ScalarQueryParameter("lower_threshold", "FLOAT64", lower_threshold),
            bigquery.ScalarQueryParameter("upper_threshold", "FLOAT64", upper_threshold)
        ]
    )
    result = client.query(query, job_config=job_config).result()
    return result.to_dataframe()


def compute_outlier_counts(
    client: bigquery.Client,
    config: Dict[str, Any],
    lower_threshold: float,
    upper_threshold: float
) -> Dict[str, int]:
    """Compute outlier counts directly in BigQuery."""
    table_id = get_full_table_id(config)
    metric_col = config["metric_column"]
    
    query = f"""
    SELECT
        COUNTIF(`{metric_col}` < @lower_threshold) as low_count,
        COUNTIF(`{metric_col}` > @upper_threshold) as high_count,
        COUNTIF(`{metric_col}` < @lower_threshold OR `{metric_col}` > @upper_threshold) as total_outliers
    FROM `{table_id}`
    WHERE `{metric_col}` IS NOT NULL
    """
    
    job_config = bigquery.QueryJobConfig(
        query_parameters=[
            bigquery.ScalarQueryParameter("lower_threshold", "FLOAT64", lower_threshold),
            bigquery.ScalarQueryParameter("upper_threshold", "FLOAT64", upper_threshold)
        ]
    )
    result = client.query(query, job_config=job_config).result()
    row = list(result)[0]
    return {
        "low_count": row.low_count,
        "high_count": row.high_count,
        "total_outliers": row.total_outliers
    }


def write_summary(
    output_path: Path,
    config: Dict[str, Any],
    profile: Dict[str, Any],
    thresholds: Tuple[float, float],
    outlier_counts: Dict[str, int],
    total_rows: int,
    null_ratio: float,
    status: str = "success",
    message: str = ""
) -> None:
    """Write summary.json with all statistics and metadata."""
    non_null_count = profile.get("count", 0)
    total_outliers = outlier_counts.get("total_outliers", 0)
    high_count = outlier_counts.get("high_count", 0)
    low_count = outlier_counts.get("low_count", 0)
    
    summary = {
        "status": status,
        "message": message,
        "timestamp": datetime.now(timezone.utc).isoformat(),
        "config": {
            "gcp_project": config["gcp_project"],
            "dataset": config["dataset"],
            "table": config["table"],
            "metric_column": config["metric_column"],
            "detection_method": config["detection_method"]
        },
        "data_readiness": {
            "total_rows": total_rows,
            "null_ratio": round(null_ratio, 6),
            "non_null_count": non_null_count
        },
        "statistics": {
            "count": profile.get("count"),
            "mean": profile.get("mean"),
            "median": profile.get("median"),
            "stddev": profile.get("stddev"),
            "min": profile.get("min"),
            "max": profile.get("max"),
            "p05": profile.get("p05"),
            "p25": profile.get("p25"),
            "p75": profile.get("p75"),
            "p95": profile.get("p95")
        },
        "thresholds": {
            "lower": thresholds[0],
            "upper": thresholds[1],
            "method": config["detection_method"]
        },
        "outliers": {
            "total_count": total_outliers,
            "high_count": high_count,
            "low_count": low_count,
            "outlier_share": round(total_outliers / non_null_count, 6) if non_null_count > 0 else 0,
            "high_outlier_share": round(high_count / non_null_count, 6) if non_null_count > 0 else 0,
            "low_outlier_share": round(low_count / non_null_count, 6) if non_null_count > 0 else 0
        }
    }
    
    output_file = output_path / "summary.json"
    with open(output_file, "w") as f:
        json.dump(summary, f, indent=2)
    print(f"Summary written to {output_file}")


def write_outliers_csv(output_path: Path, df: pd.DataFrame, metric_column: str) -> None:
    """Write outliers to CSV."""
    output_file = output_path / "outliers.csv"
    df.to_csv(output_file, index=False)
    print(f"Outliers written to {output_file} ({len(df)} rows)")


def write_excel_report(
    output_path: Path,
    metric_column: str,
    config: Dict[str, Any],
    profile: Dict[str, Any],
    thresholds: Tuple[float, float],
    outlier_counts: Dict[str, int],
    total_rows: int,
    null_ratio: float,
    outliers_df: pd.DataFrame,
    status: str = "success",
    message: str = ""
) -> None:
    """Write comprehensive data quality analysis to Excel file named after metric."""
    wb = Workbook()
    
    # Styles
    header_font = Font(bold=True, color="FFFFFF")
    header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
    border = Border(
        left=Side(style="thin"),
        right=Side(style="thin"),
        top=Side(style="thin"),
        bottom=Side(style="thin")
    )
    
    # Sheet 1: Summary
    ws_summary = wb.active
    ws_summary.title = "Summary"
    
    summary_data = [
        ["Data Quality Analysis Report", ""],
        ["", ""],
        ["Configuration", ""],
        ["GCP Project", config.get("gcp_project", "")],
        ["Dataset", config.get("dataset", "")],
        ["Table", config.get("table", "")],
        ["Metric Column", config.get("metric_column", "")],
        ["Detection Method", config.get("detection_method", "iqr")],
        ["Timestamp", datetime.now(timezone.utc).isoformat()],
        ["Status", status],
        ["Message", message],
        ["", ""],
        ["Data Readiness", ""],
        ["Total Rows", total_rows],
        ["Null Ratio", round(null_ratio, 6)],
        ["Non-Null Count", profile.get("count", 0)],
    ]
    
    for row in summary_data:
        ws_summary.append(row)
    
    ws_summary["A1"].font = Font(bold=True, size=14)
    ws_summary["A3"].font = Font(bold=True)
    ws_summary["A13"].font = Font(bold=True)
    ws_summary.column_dimensions["A"].width = 20
    ws_summary.column_dimensions["B"].width = 40
    
    # Sheet 2: Statistics
    ws_stats = wb.create_sheet("Statistics")
    
    stats_data = [
        ["Statistic", "Value"],
        ["Count", profile.get("count")],
        ["Mean", profile.get("mean")],
        ["Median", profile.get("median")],
        ["Std Dev", profile.get("stddev")],
        ["Min", profile.get("min")],
        ["Max", profile.get("max")],
        ["P05 (5th Percentile)", profile.get("p05")],
        ["P25 (25th Percentile)", profile.get("p25")],
        ["P75 (75th Percentile)", profile.get("p75")],
        ["P95 (95th Percentile)", profile.get("p95")],
    ]
    
    for row in stats_data:
        ws_stats.append(row)
    
    for cell in ws_stats[1]:
        cell.font = header_font
        cell.fill = header_fill
        cell.border = border
    
    ws_stats.column_dimensions["A"].width = 25
    ws_stats.column_dimensions["B"].width = 20
    
    # Sheet 3: Thresholds
    ws_thresh = wb.create_sheet("Thresholds")
    
    non_null_count = profile.get("count", 0)
    total_outliers = outlier_counts.get("total_outliers", 0)
    high_count = outlier_counts.get("high_count", 0)
    low_count = outlier_counts.get("low_count", 0)
    
    thresh_data = [
        ["Threshold Analysis", ""],
        ["", ""],
        ["Detection Method", config.get("detection_method", "iqr")],
        ["Lower Threshold", thresholds[0]],
        ["Upper Threshold", thresholds[1]],
        ["", ""],
        ["Outlier Counts", ""],
        ["Total Outliers", total_outliers],
        ["High Outliers (OUTLIER_HIGH)", high_count],
        ["Low Outliers (OUTLIER_LOW)", low_count],
        ["", ""],
        ["Outlier Shares", ""],
        ["Total Outlier Share", round(total_outliers / non_null_count, 6) if non_null_count > 0 else 0],
        ["High Outlier Share", round(high_count / non_null_count, 6) if non_null_count > 0 else 0],
        ["Low Outlier Share", round(low_count / non_null_count, 6) if non_null_count > 0 else 0],
    ]
    
    for row in thresh_data:
        ws_thresh.append(row)
    
    ws_thresh["A1"].font = Font(bold=True, size=12)
    ws_thresh["A7"].font = Font(bold=True)
    ws_thresh["A12"].font = Font(bold=True)
    ws_thresh.column_dimensions["A"].width = 30
    ws_thresh.column_dimensions["B"].width = 20
    
    # Sheet 4: Outliers
    ws_outliers = wb.create_sheet("Outliers")
    
    if not outliers_df.empty:
        for r_idx, row in enumerate(dataframe_to_rows(outliers_df, index=False, header=True), 1):
            for c_idx, value in enumerate(row, 1):
                cell = ws_outliers.cell(row=r_idx, column=c_idx, value=value)
                if r_idx == 1:
                    cell.font = header_font
                    cell.fill = header_fill
                cell.border = border
        
        for col in ws_outliers.columns:
            max_length = 0
            column = col[0].column_letter
            for cell in col:
                try:
                    if len(str(cell.value)) > max_length:
                        max_length = len(str(cell.value))
                except:
                    pass
            ws_outliers.column_dimensions[column].width = min(max_length + 2, 50)
    else:
        ws_outliers.append(["No outliers detected"])
    
    # Sheet 5: Method Explanation
    ws_method = wb.create_sheet("Method")
    
    method_info = {
        "iqr": [
            ["IQR (Interquartile Range) Method", ""],
            ["", ""],
            ["Formula", ""],
            ["IQR", "Q3 - Q1 (75th percentile - 25th percentile)"],
            ["Lower Threshold", "Q1 - 1.5 * IQR"],
            ["Upper Threshold", "Q3 + 1.5 * IQR"],
            ["", ""],
            ["Interpretation", "Values beyond 1.5x the interquartile range from quartiles are flagged as outliers."],
            ["Best For", "General-purpose outlier detection, robust to non-normal distributions."],
        ],
        "zscore": [
            ["Z-Score Method", ""],
            ["", ""],
            ["Formula", ""],
            ["Lower Threshold", "Mean - 3 * StdDev"],
            ["Upper Threshold", "Mean + 3 * StdDev"],
            ["", ""],
            ["Interpretation", "Values more than 3 standard deviations from the mean are flagged (~0.3% of normal data)."],
            ["Best For", "Normally distributed data where mean/stddev are meaningful."],
        ],
        "mad": [
            ["MAD (Median Absolute Deviation) Method", ""],
            ["", ""],
            ["Formula", ""],
            ["MAD", "median(|Xi - median(X)|)"],
            ["k (consistency constant)", "1.4826"],
            ["Lower Threshold", "Median - 3 * k * MAD"],
            ["Upper Threshold", "Median + 3 * k * MAD"],
            ["", ""],
            ["Interpretation", "Uses median-based statistics resistant to outlier influence."],
            ["Best For", "Data with extreme outliers where mean/stddev are unreliable. Most robust method."],
        ],
    }
    
    method = config.get("detection_method", "iqr")
    for row in method_info.get(method, method_info["iqr"]):
        ws_method.append(row)
    
    ws_method["A1"].font = Font(bold=True, size=12)
    ws_method["A3"].font = Font(bold=True)
    ws_method.column_dimensions["A"].width = 25
    ws_method.column_dimensions["B"].width = 70
    
    # Save workbook
    excel_filename = f"{metric_column}.xlsx"
    output_file = output_path / excel_filename
    wb.save(output_file)
    print(f"Excel report written to {output_file}")


def main():
    parser = argparse.ArgumentParser(description="Metric-Level Data Quality Agent for BigQuery")
    parser.add_argument("--config", required=True, help="Path to YAML configuration file")
    args = parser.parse_args()
    
    # Load configuration
    try:
        config = load_config(args.config)
    except Exception as e:
        print(f"Error loading config: {e}")
        sys.exit(1)
    
    # Setup output directory
    output_path = Path(config["output_path"])
    output_path.mkdir(parents=True, exist_ok=True)
    
    # Initialize BigQuery client
    try:
        client = get_bq_client(config)
    except Exception as e:
        print(f"Error initializing BigQuery client: {e}")
        sys.exit(1)
    
    # Validate table exists
    print(f"Validating table: {get_full_table_id(config)}")
    if not validate_table_exists(client, config):
        write_summary(
            output_path, config, {}, (0, 0), {}, 0, 0,
            status="error", message=f"Table {config['table']} does not exist"
        )
        print(f"Error: Table {config['table']} does not exist")
        sys.exit(1)
    
    # Validate column exists and is numeric
    col_exists, data_type = validate_column_exists(client, config)
    if not col_exists:
        write_summary(
            output_path, config, {}, (0, 0), {}, 0, 0,
            status="error", message=f"Column {config['metric_column']} does not exist"
        )
        print(f"Error: Column {config['metric_column']} does not exist")
        sys.exit(1)
    
    if data_type and not any(nt in data_type.upper() for nt in ("INT", "FLOAT", "NUMERIC", "DECIMAL")):
        write_summary(
            output_path, config, {}, (0, 0), {}, 0, 0,
            status="error", message=f"Column {config['metric_column']} is not numeric (type: {data_type})"
        )
        print(f"Error: Column {config['metric_column']} is not numeric (type: {data_type})")
        sys.exit(1)
    
    # Data readiness checks
    print("Performing data readiness checks...")
    total_rows, null_ratio = get_row_count_and_null_ratio(client, config)
    print(f"  Total rows: {total_rows}, Null ratio: {null_ratio:.4f}")
    
    if total_rows < MIN_ROWS_THRESHOLD:
        write_summary(
            output_path, config, {}, (0, 0), {}, total_rows, null_ratio,
            status="insufficient_data",
            message=f"Row count ({total_rows}) is below minimum threshold ({MIN_ROWS_THRESHOLD})"
        )
        print(f"Error: Insufficient data. Row count ({total_rows}) < minimum ({MIN_ROWS_THRESHOLD})")
        sys.exit(1)
    
    # Check for constant value
    is_constant, constant_val = check_constant_value(client, config)
    if is_constant:
        write_summary(
            output_path, config, {"count": total_rows}, (constant_val, constant_val), 
            {"total_outliers": 0, "high_count": 0, "low_count": 0}, 
            total_rows, null_ratio,
            status="constant_value",
            message=f"Metric column has constant value: {constant_val}. No outliers possible."
        )
        print(f"Warning: Metric column has constant value ({constant_val}). No outliers detected.")
        # Write empty outliers CSV
        pd.DataFrame(columns=["metric_value", "outlier_type", "deviation"]).to_csv(
            output_path / "outliers.csv", index=False
        )
        sys.exit(0)
    
    # Profile the metric
    print("Profiling metric...")
    profile = get_metric_profile(client, config)
    print(f"  Count: {profile['count']}, Mean: {profile['mean']:.4f}, Median: {profile['median']:.4f}")
    
    # Compute thresholds based on method
    method = config["detection_method"]
    print(f"Computing thresholds using {method.upper()} method...")
    
    if method == "iqr":
        lower_threshold, upper_threshold = compute_thresholds_iqr(profile)
    elif method == "zscore":
        lower_threshold, upper_threshold = compute_thresholds_zscore(profile)
    elif method == "mad":
        mad = get_mad(client, config, profile["median"])
        profile["mad"] = mad
        lower_threshold, upper_threshold = compute_thresholds_mad(profile, mad)
    else:
        lower_threshold, upper_threshold = compute_thresholds_iqr(profile)
    
    print(f"  Lower threshold: {lower_threshold:.4f}, Upper threshold: {upper_threshold:.4f}")
    
    # Get primary key columns for output
    pk_columns = get_primary_key_columns(client, config)
    
    # Fetch outliers
    print("Fetching outliers...")
    outliers_df = fetch_outliers(
        client, config, pk_columns, lower_threshold, upper_threshold, profile, method
    )
    
    # Compute outlier counts
    outlier_counts = compute_outlier_counts(client, config, lower_threshold, upper_threshold)
    print(f"  Total outliers: {outlier_counts['total_outliers']} "
          f"(High: {outlier_counts['high_count']}, Low: {outlier_counts['low_count']})")
    
    # Write outputs
    write_outliers_csv(output_path, outliers_df, config["metric_column"])
    write_summary(
        output_path, config, profile, (lower_threshold, upper_threshold),
        outlier_counts, total_rows, null_ratio
    )
    write_excel_report(
        output_path, config["metric_column"], config, profile,
        (lower_threshold, upper_threshold), outlier_counts,
        total_rows, null_ratio, outliers_df
    )
    
    print("\nData quality assessment complete.")
    print(f"Outlier share: {outlier_counts['total_outliers'] / profile['count'] * 100:.2f}%")


if __name__ == "__main__":
    main()
