# EDA-Agent

Automated Exploratory Data Analysis (EDA) workbook generator that produces comprehensive Excel reports from tabular data.

## Features

- **Summary Tab**: Metadata, metric definition, date range, row counts, missing values
- **Dimension Tabs**: One tab per categorical dimension with aggregations, charts, and top/bottom N analysis
- **TimeSeries Tab**: Temporal aggregations (daily/weekly/monthly) with optional decomposition
- **Distributions Tab**: Numeric distribution summaries, percentiles, and histogram
- **Outliers Tab**: IQR and Z-score based outlier detection with sample rows

## Installation

```bash
pip install -r requirements.txt
```

## Quick Start

### Using Configuration File (Recommended)

1. Edit `eda_config.yaml` with your settings
2. Run:

```bash
python eda_agent.py --config eda_config.yaml
```

Or programmatically:

```python
from eda_agent import run_from_config

filepath = run_from_config('eda_config.yaml')
print(f"Report saved to: {filepath}")
```

### Run Demo with Sample Data

```bash
python eda_agent.py --demo
```

### From a DataFrame (Direct API)

```python
from eda_agent import EDAAgent
import pandas as pd

# Load your data
df = pd.read_csv('your_data.csv')

# Initialize and run EDA
agent = EDAAgent(
    df=df,
    metric='revenue',
    date_column='transaction_date',
    start_date='2024-01-01',
    end_date='2024-12-31'
)

filepath = agent.run()
print(f"Report saved to: {filepath}")
```

### From Google BigQuery

```python
from eda_agent import EDAAgent, load_from_bigquery

# Load from BigQuery
query = """
    SELECT *
    FROM `project.dataset.table`
    WHERE date BETWEEN '2024-01-01' AND '2024-12-31'
"""
df = load_from_bigquery('your-project-id', query)

# Run EDA
agent = EDAAgent(
    df=df,
    metric='revenue',
    date_column='date',
    start_date='2024-01-01',
    end_date='2024-12-31',
    temporal_grain='weekly'
)

filepath = agent.run()
```

## Parameters

| Parameter | Type | Default | Description |
|-----------|------|---------|-------------|
| `df` | DataFrame | required | Input data |
| `metric` | str | required | Metric column to analyze |
| `date_column` | str | required | Date/timestamp column |
| `start_date` | str | required | Start date (YYYY-MM-DD) |
| `end_date` | str | required | End date (YYYY-MM-DD) |
| `dimensions` | List[str] | None | Dimension columns (auto-detected if None) |
| `temporal_grain` | str | 'daily' | Aggregation: 'daily', 'weekly', 'monthly' |
| `output_dir` | str | '.' | Output directory |
| `max_categorical_dims` | int | 6 | Max categorical dimensions to auto-detect |
| `max_temporal_dims` | int | 3 | Max temporal dimensions to derive |
| `cardinality_threshold` | int | 50 | Max unique values for categorical detection |
| `top_n` | int | 10 | Number of top/bottom rows per dimension |
| `decompose_timeseries` | bool | False | Include time series decomposition |

## Output

The generated Excel file follows the naming convention:
```
EDA_<metric>_<start_date>_to_<end_date>.xlsx
```

### Tabs Included

1. **Summary**: Overview statistics and metadata
2. **[Dimension Name]**: One tab per categorical dimension
3. **Weekday/Month/Hour**: Derived temporal dimensions
4. **TimeSeries**: Temporal aggregations and trends
5. **Distributions**: Statistical distribution analysis
6. **Outliers_[metric]**: Outlier detection results

## Outlier Detection

Two methods are used:
- **IQR Method**: Values outside Q1 - 1.5×IQR to Q3 + 1.5×IQR
- **Z-Score Method**: Values with |z-score| > 3

## Notes

- Uses deterministic seed (42) for reproducibility
- Auto-detects up to 6 categorical dimensions based on cardinality
- Derives temporal dimensions (weekday, month, hour) from date column
- Handles missing values gracefully with reporting
