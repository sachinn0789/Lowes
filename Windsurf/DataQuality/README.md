# Metric-Level Data Quality Agent for BigQuery

A deterministic, self-service Python agent that detects statistical outliers for a specified numeric metric in a BigQuery table, quantifies anomaly impact, and produces clear, actionable data-quality signals for downstream consumption.

## Requirements

- **Python**: 3.8+
- **GCP**: BigQuery read-only access
- **Authentication**: Service account JSON or Application Default Credentials (ADC)

### Dependencies

Install via pip:

```bash
pip install -r requirements.txt
```

Required packages:
- `google-cloud-bigquery`
- `pandas`
- `pyyaml`
- `openpyxl`

## Configuration

Create a YAML configuration file (e.g., `config.yaml`):

```yaml
gcp_project: "my-gcp-project"
dataset: "my_dataset"
table: "my_table"
metric_column: "revenue"
credentials_path: "/path/to/service-account.json"  # optional
detection_method: "iqr"  # optional: iqr | zscore | mad (default: iqr)
output_path: "./output"  # optional (default: ./output)
```

### Authentication

**Option 1: Service Account (Recommended for production)**
```yaml
credentials_path: "/path/to/service-account.json"
```

**Option 2: Application Default Credentials**
```bash
gcloud auth application-default login
```
Then omit `credentials_path` from config.

## Usage

```bash
python agent.py --config config.yaml
```

## Outputs

All outputs are written to the `output_path` directory:

| File | Description |
|------|-------------|
| `outliers.csv` | Outlier rows with PK columns, metric value, outlier type, and deviation score |
| `summary.json` | Complete statistics, thresholds, counts, shares, method, and timestamp |
| `{metric_column}.xlsx` | Comprehensive Excel report with multiple sheets (named after the metric column) |

### outliers.csv Schema

| Column | Description |
|--------|-------------|
| `{pk_columns}` | Primary key column(s) for row identification |
| `metric_value` | The actual metric value |
| `outlier_type` | `OUTLIER_HIGH` or `OUTLIER_LOW` |
| `deviation` | Distance from threshold (method-dependent) |

### summary.json Structure

```json
{
  "status": "success",
  "timestamp": "2024-01-15T10:30:00+00:00",
  "config": { ... },
  "data_readiness": {
    "total_rows": 10000,
    "null_ratio": 0.05,
    "non_null_count": 9500
  },
  "statistics": {
    "count": 9500,
    "mean": 150.5,
    "median": 145.0,
    "stddev": 25.3,
    "min": 10.0,
    "max": 500.0,
    "p05": 100.0,
    "p25": 130.0,
    "p75": 170.0,
    "p95": 200.0
  },
  "thresholds": {
    "lower": 70.0,
    "upper": 230.0,
    "method": "iqr"
  },
  "outliers": {
    "total_count": 150,
    "high_count": 100,
    "low_count": 50,
    "outlier_share": 0.0158,
    "high_outlier_share": 0.0105,
    "low_outlier_share": 0.0053
  }
}
```

### {metric_column}.xlsx Structure

The Excel report contains 5 sheets:

| Sheet | Contents |
|-------|----------|
| **Summary** | Configuration, timestamp, status, data readiness metrics |
| **Statistics** | Descriptive statistics (count, mean, median, stddev, min, max, percentiles) |
| **Thresholds** | Detection method, threshold values, outlier counts and shares |
| **Outliers** | Full list of outlier rows with PK columns, metric value, type, and deviation |
| **Method** | Explanation of the detection method used, formulas, and interpretation guidance |

## Detection Methods

### IQR (Interquartile Range) — Default

**Formula:**
- IQR = Q3 - Q1 (75th percentile - 25th percentile)
- Lower threshold = Q1 - 1.5 × IQR
- Upper threshold = Q3 + 1.5 × IQR

**Best for:** General-purpose outlier detection, robust to non-normal distributions.

**Interpretation:** Values beyond 1.5× the interquartile range from quartiles are flagged.

### Z-score

**Formula:**
- Lower threshold = mean - 3 × stddev
- Upper threshold = mean + 3 × stddev

**Best for:** Normally distributed data where mean/stddev are meaningful.

**Interpretation:** Values more than 3 standard deviations from the mean are flagged (~0.3% of normal data).

### MAD (Median Absolute Deviation)

**Formula:**
- MAD = median(|Xi - median(X)|)
- k = 1.4826 (consistency constant)
- Lower threshold = median - 3 × k × MAD
- Upper threshold = median + 3 × k × MAD

**Best for:** Data with extreme outliers where mean/stddev are unreliable. Most robust method.

**Interpretation:** Uses median-based statistics resistant to outlier influence.

## Interpretation Guide

| Metric | Meaning |
|--------|---------|
| `outlier_share` | Fraction of non-null records flagged as outliers |
| `high_outlier_share` | Fraction flagged as unusually high |
| `low_outlier_share` | Fraction flagged as unusually low |
| `deviation` | How far the value is from the threshold (higher = more extreme) |

**Typical thresholds for concern:**
- `outlier_share` > 5%: Investigate data quality or distribution assumptions
- `outlier_share` > 10%: Likely data quality issue or wrong detection method
- Asymmetric high/low shares: May indicate systematic bias or truncation

## Data Readiness Checks

The agent performs these checks before outlier detection:

1. **Table existence**: Validates table exists in BigQuery
2. **Column existence**: Validates metric column exists and is numeric
3. **Minimum rows**: Requires ≥30 rows (configurable via `MIN_ROWS_THRESHOLD`)
4. **Null ratio**: Reports percentage of null values
5. **Constant value**: Detects if metric has no variance

## Limitations

**Scope is strictly metric-level outlier detection:**

- ❌ No multi-table joins
- ❌ No data corrections or remediation
- ❌ No root-cause analysis
- ❌ No trend or temporal anomaly detection
- ❌ No non-numeric metrics (categorical, text, etc.)
- ❌ No multivariate outlier detection
- ❌ No writes to BigQuery (read-only)

**Technical constraints:**

- Requires BigQuery read-only permissions
- Outputs are local files only
- Deterministic for identical config and table snapshot
- Minimum 30 rows required for statistical validity

## Example

```bash
# Create config
cat > config.yaml << EOF
gcp_project: "analytics-prod"
dataset: "sales"
table: "transactions"
metric_column: "amount"
detection_method: "iqr"
output_path: "./output"
EOF

# Run agent
python agent.py --config config.yaml

# Check results
cat output/summary.json | jq '.outliers'
head output/outliers.csv
open output/amount.xlsx  # Excel report named after metric column
```

## Exit Codes

| Code | Meaning |
|------|---------|
| 0 | Success |
| 1 | Error (config, validation, or insufficient data) |

## License

Internal use only.
