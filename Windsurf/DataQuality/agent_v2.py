#!/usr/bin/env python3
"""
Metric-Level Data Quality Agent for BigQuery
Detects statistical outliers for a specified numeric metric.
Supports custom BigQuery queries as data source.
"""

import argparse
import json
import sys
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import pandas as pd
import yaml
from google.cloud import bigquery
from google.oauth2 import service_account
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Border, Side
from openpyxl.utils.dataframe import dataframe_to_rows

# Constants
MIN_ROWS_THRESHOLD = 30
RANDOM_SEED = 42


def load_config(config_path: str) -> Dict[str, Any]:
    """Load and validate YAML configuration."""
    with open(config_path, "r") as f:
        config = yaml.safe_load(f)
    
    # Support new config format with bigquery.query
    if "bigquery" in config and "query" in config["bigquery"]:
        config["gcp_project"] = config["bigquery"].get("project_id")
        config["source_query"] = config["bigquery"]["query"]
        config["metric_column"] = config.get("metric", {}).get("column")
        config["metric_description"] = config.get("metric", {}).get("description", "")
    else:
        # Legacy format
        required_keys = ["gcp_project", "dataset", "table", "metric_column"]
        for key in required_keys:
            if key not in config or not config[key]:
                raise ValueError(f"Missing required config key: {key}")
    
    if not config.get("gcp_project"):
        raise ValueError("Missing required: bigquery.project_id or gcp_project")
    if not config.get("metric_column"):
        raise ValueError("Missing required: metric.column or metric_column")
    
    config.setdefault("detection_method", "iqr")
    config.setdefault("output_path", config.get("output", {}).get("directory", "./output"))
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


def fetch_data_from_query(client: bigquery.Client, config: Dict[str, Any]) -> pd.DataFrame:
    """Execute the source query and return data as DataFrame."""
    if "source_query" in config:
        query = config["source_query"]
    else:
        # Legacy: build query from table reference
        table_id = f"{config['gcp_project']}.{config['dataset']}.{config['table']}"
        query = f"SELECT * FROM `{table_id}`"
    
    print(f"Executing query...")
    result = client.query(query).result()
    df = result.to_dataframe()
    print(f"  Fetched {len(df)} rows")
    return df


def validate_metric_column(df: pd.DataFrame, metric_column: str) -> Tuple[bool, str]:
    """Validate that metric column exists and is numeric."""
    if metric_column not in df.columns:
        return False, f"Column '{metric_column}' not found in data"
    
    if not pd.api.types.is_numeric_dtype(df[metric_column]):
        return False, f"Column '{metric_column}' is not numeric (type: {df[metric_column].dtype})"
    
    return True, str(df[metric_column].dtype)


def get_data_readiness(df: pd.DataFrame, metric_column: str) -> Tuple[int, float, int]:
    """Get total row count, null ratio, and non-null count for the metric column."""
    total_rows = len(df)
    null_count = df[metric_column].isna().sum()
    null_ratio = null_count / total_rows if total_rows > 0 else 0.0
    non_null_count = total_rows - null_count
    return total_rows, null_ratio, non_null_count


def check_constant_value(df: pd.DataFrame, metric_column: str) -> Tuple[bool, Optional[float]]:
    """Check if metric column has constant (single distinct) value."""
    non_null = df[metric_column].dropna()
    distinct_count = non_null.nunique()
    is_constant = distinct_count <= 1
    return is_constant, non_null.iloc[0] if is_constant and len(non_null) > 0 else None


def get_metric_profile(df: pd.DataFrame, metric_column: str) -> Dict[str, Any]:
    """Profile the metric: count, mean, median, stddev, min, max, percentiles."""
    series = df[metric_column].dropna()
    
    return {
        "count": int(len(series)),
        "mean": float(series.mean()) if len(series) > 0 else None,
        "stddev": float(series.std()) if len(series) > 0 else None,
        "min": float(series.min()) if len(series) > 0 else None,
        "max": float(series.max()) if len(series) > 0 else None,
        "p05": float(series.quantile(0.05)) if len(series) > 0 else None,
        "p25": float(series.quantile(0.25)) if len(series) > 0 else None,
        "median": float(series.median()) if len(series) > 0 else None,
        "p75": float(series.quantile(0.75)) if len(series) > 0 else None,
        "p95": float(series.quantile(0.95)) if len(series) > 0 else None,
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


def compute_thresholds_mad(df: pd.DataFrame, metric_column: str, profile: Dict[str, Any], threshold: float = 3.0) -> Tuple[float, float, float]:
    """Compute MAD-based thresholds using modified Z-score."""
    series = df[metric_column].dropna()
    median = profile["median"]
    mad = (series - median).abs().median()
    k = 1.4826  # consistency constant for normal distribution
    if mad == 0:
        return median, median, 0.0
    lower = median - threshold * k * mad
    upper = median + threshold * k * mad
    return lower, upper, float(mad)


def identify_outliers(
    df: pd.DataFrame,
    metric_column: str,
    lower_threshold: float,
    upper_threshold: float,
    profile: Dict[str, Any],
    method: str
) -> pd.DataFrame:
    """Identify outlier rows and compute deviation scores."""
    # Get non-null data
    mask_non_null = df[metric_column].notna()
    
    # Identify outliers
    mask_low = df[metric_column] < lower_threshold
    mask_high = df[metric_column] > upper_threshold
    mask_outlier = mask_non_null & (mask_low | mask_high)
    
    outliers_df = df[mask_outlier].copy()
    
    if len(outliers_df) == 0:
        return pd.DataFrame(columns=["metric_value", "outlier_type", "deviation"])
    
    # Add outlier type
    outliers_df["outlier_type"] = "OUTLIER_HIGH"
    outliers_df.loc[outliers_df[metric_column] < lower_threshold, "outlier_type"] = "OUTLIER_LOW"
    
    # Compute deviation based on method
    if method == "zscore":
        stddev = profile["stddev"] if profile["stddev"] and profile["stddev"] != 0 else 1
        outliers_df["deviation"] = abs((outliers_df[metric_column] - profile["mean"]) / stddev)
    elif method == "mad":
        mad = profile.get("mad", 1)
        k = 1.4826
        denominator = k * mad if mad != 0 else 1
        outliers_df["deviation"] = abs((outliers_df[metric_column] - profile["median"]) / denominator)
    else:  # iqr
        iqr = profile["p75"] - profile["p25"]
        iqr = iqr if iqr != 0 else 1
        outliers_df["deviation"] = outliers_df.apply(
            lambda row: (profile["p25"] - row[metric_column]) / iqr if row[metric_column] < lower_threshold
            else (row[metric_column] - profile["p75"]) / iqr,
            axis=1
        )
    
    # Rename metric column for clarity
    outliers_df = outliers_df.rename(columns={metric_column: "metric_value"})
    
    # Sort by deviation
    outliers_df = outliers_df.sort_values("deviation", ascending=False)
    
    return outliers_df


def compute_outlier_counts(
    df: pd.DataFrame,
    metric_column: str,
    lower_threshold: float,
    upper_threshold: float
) -> Dict[str, int]:
    """Compute outlier counts."""
    series = df[metric_column].dropna()
    low_count = int((series < lower_threshold).sum())
    high_count = int((series > upper_threshold).sum())
    return {
        "low_count": low_count,
        "high_count": high_count,
        "total_outliers": low_count + high_count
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
) -> Dict[str, Any]:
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
            "gcp_project": config.get("gcp_project", ""),
            "metric_column": config.get("metric_column", ""),
            "metric_description": config.get("metric_description", ""),
            "detection_method": config.get("detection_method", "iqr")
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
            "method": config.get("detection_method", "iqr")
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
    
    return summary


def write_outliers_csv(output_path: Path, df: pd.DataFrame) -> None:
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
        ["Metric Column", config.get("metric_column", "")],
        ["Metric Description", config.get("metric_description", "")],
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
    ws_summary["A12"].font = Font(bold=True)
    ws_summary.column_dimensions["A"].width = 20
    ws_summary.column_dimensions["B"].width = 50
    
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
        ["", ""],
        ["Outlier Share (%)", f"{(total_outliers / non_null_count * 100):.2f}%" if non_null_count > 0 else "0%"],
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
    
    metric_column = config["metric_column"]
    print(f"Analyzing metric: {metric_column}")
    
    # Initialize BigQuery client
    try:
        client = get_bq_client(config)
    except Exception as e:
        print(f"Error initializing BigQuery client: {e}")
        sys.exit(1)
    
    # Fetch data
    try:
        df = fetch_data_from_query(client, config)
    except Exception as e:
        print(f"Error fetching data: {e}")
        sys.exit(1)
    
    # Validate metric column
    col_valid, col_info = validate_metric_column(df, metric_column)
    if not col_valid:
        print(f"Error: {col_info}")
        sys.exit(1)
    print(f"  Metric column type: {col_info}")
    
    # Data readiness checks
    print("Performing data readiness checks...")
    total_rows, null_ratio, non_null_count = get_data_readiness(df, metric_column)
    print(f"  Total rows: {total_rows}, Null ratio: {null_ratio:.4f}, Non-null: {non_null_count}")
    
    if total_rows < MIN_ROWS_THRESHOLD:
        write_summary(
            output_path, config, {}, (0, 0), {}, total_rows, null_ratio,
            status="insufficient_data",
            message=f"Row count ({total_rows}) is below minimum threshold ({MIN_ROWS_THRESHOLD})"
        )
        print(f"Error: Insufficient data. Row count ({total_rows}) < minimum ({MIN_ROWS_THRESHOLD})")
        sys.exit(1)
    
    # Check for constant value
    is_constant, constant_val = check_constant_value(df, metric_column)
    if is_constant:
        profile = {"count": non_null_count}
        write_summary(
            output_path, config, profile, (constant_val, constant_val), 
            {"total_outliers": 0, "high_count": 0, "low_count": 0}, 
            total_rows, null_ratio,
            status="constant_value",
            message=f"Metric column has constant value: {constant_val}. No outliers possible."
        )
        print(f"Warning: Metric column has constant value ({constant_val}). No outliers detected.")
        pd.DataFrame(columns=["metric_value", "outlier_type", "deviation"]).to_csv(
            output_path / "outliers.csv", index=False
        )
        sys.exit(0)
    
    # Profile the metric
    print("Profiling metric...")
    profile = get_metric_profile(df, metric_column)
    print(f"  Count: {profile['count']}, Mean: {profile['mean']:.4f}, Median: {profile['median']:.4f}")
    print(f"  Min: {profile['min']:.4f}, Max: {profile['max']:.4f}, StdDev: {profile['stddev']:.4f}")
    
    # Compute thresholds based on method
    method = config["detection_method"]
    print(f"Computing thresholds using {method.upper()} method...")
    
    if method == "iqr":
        lower_threshold, upper_threshold = compute_thresholds_iqr(profile)
    elif method == "zscore":
        lower_threshold, upper_threshold = compute_thresholds_zscore(profile)
    elif method == "mad":
        lower_threshold, upper_threshold, mad = compute_thresholds_mad(df, metric_column, profile)
        profile["mad"] = mad
    else:
        lower_threshold, upper_threshold = compute_thresholds_iqr(profile)
    
    print(f"  Lower threshold: {lower_threshold:.4f}, Upper threshold: {upper_threshold:.4f}")
    
    # Identify outliers
    print("Identifying outliers...")
    outliers_df = identify_outliers(df, metric_column, lower_threshold, upper_threshold, profile, method)
    
    # Compute outlier counts
    outlier_counts = compute_outlier_counts(df, metric_column, lower_threshold, upper_threshold)
    print(f"  Total outliers: {outlier_counts['total_outliers']} "
          f"(High: {outlier_counts['high_count']}, Low: {outlier_counts['low_count']})")
    
    # Write outputs
    write_outliers_csv(output_path, outliers_df)
    write_summary(
        output_path, config, profile, (lower_threshold, upper_threshold),
        outlier_counts, total_rows, null_ratio
    )
    write_excel_report(
        output_path, metric_column, config, profile,
        (lower_threshold, upper_threshold), outlier_counts,
        total_rows, null_ratio, outliers_df
    )
    
    print("\n" + "="*60)
    print("DATA QUALITY ASSESSMENT COMPLETE")
    print("="*60)
    print(f"Metric: {metric_column}")
    print(f"Total records: {total_rows}")
    print(f"Outliers detected: {outlier_counts['total_outliers']}")
    print(f"Outlier share: {outlier_counts['total_outliers'] / profile['count'] * 100:.2f}%")
    print(f"\nOutputs written to: {output_path}")
    print(f"  - summary.json")
    print(f"  - outliers.csv")
    print(f"  - {metric_column}.xlsx")


if __name__ == "__main__":
    main()
