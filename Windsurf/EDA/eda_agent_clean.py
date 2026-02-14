"""
EDA-Agent: Automated Exploratory Data Analysis Workbook Generator
Usage: python eda_agent.py --config eda_config.yaml
"""

import pandas as pd
import numpy as np
from datetime import datetime
from typing import Optional, List, Tuple, Dict, Any
import warnings
import os
import yaml
import json
import re

from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils.dataframe import dataframe_to_rows
from openpyxl.utils import get_column_letter

warnings.filterwarnings('ignore')
RANDOM_SEED = 42
np.random.seed(RANDOM_SEED)


class DimensionAnalyzer:
    """Uses Ollama (local LLM) to rank dimensions by importance for a metric."""
    
    def __init__(self, model: str = None, base_url: str = None):
        self.base_url = base_url or "http://localhost:11434"
        self.model = model or "llama3.2"
        self.provider = "ollama"
        self.llm = None
    
    def _compute_dimension_stats(self, df: pd.DataFrame, metric: str, dimensions: List[str]) -> Dict[str, Any]:
        stats = {}
        for dim in dimensions:
            try:
                agg = df.groupby(dim, dropna=False)[metric].agg(['count', 'mean', 'std', 'sum']).reset_index()
                group_means = agg['mean'].dropna()
                cv = group_means.std() / group_means.mean() if group_means.mean() != 0 else 0
                mean_range = group_means.max() - group_means.min() if len(group_means) > 1 else 0
                stats[dim] = {
                    'n_unique': df[dim].nunique(),
                    'coefficient_of_variation': round(cv, 4),
                    'mean_range': round(mean_range, 2)
                }
            except Exception as e:
                stats[dim] = {'error': str(e)}
        return stats
    
    def _build_prompt(self, metric: str, dimension_stats: Dict[str, Any]) -> str:
        dim_summary = []
        dim_names = []
        for dim, stats in dimension_stats.items():
            if 'error' in stats:
                continue
            dim_names.append(dim)
            dim_summary.append(f"- {dim}: CV={stats['coefficient_of_variation']}, range={stats['mean_range']}")
        
        return f"""Task: Rank these exact dimension names by importance for metric '{metric}'.

Dimensions with statistics (CV=coefficient of variation, higher=more important):
{chr(10).join(dim_summary)}

IMPORTANT: You must ONLY use dimension names from this exact list: {json.dumps(dim_names)}

Return a JSON array with the dimension names sorted from most important to least important.
Example format: ["dimension_name_1", "dimension_name_2", "dimension_name_3"]

Your response (JSON array only):"""
    
    def _init_llm(self):
        if self.llm is not None:
            return
        try:
            from langchain_ollama import ChatOllama
            self.llm = ChatOllama(model=self.model, base_url=self.base_url, temperature=0.1)
        except ImportError:
            raise ImportError("langchain-ollama not installed. Run: pip install langchain-ollama")
    
    def _call_llm(self, prompt: str) -> str:
        from langchain_core.messages import HumanMessage, SystemMessage
        self._init_llm()
        messages = [
            SystemMessage(content="You are a data analysis expert. Always respond with valid JSON only, no markdown formatting."),
            HumanMessage(content=prompt)
        ]
        return self.llm.invoke(messages).content
    
    def analyze(self, df: pd.DataFrame, metric: str, candidate_dimensions: List[str], max_dimensions: int = 6) -> Tuple[List[str], Dict[str, Any]]:
        print("  Computing dimension statistics...")
        dimension_stats = self._compute_dimension_stats(df, metric, candidate_dimensions)
        
        prompt = self._build_prompt(metric, dimension_stats)
        print(f"  Calling {self.provider} LLM ({self.model}) for dimension analysis...")
        response_text = self._call_llm(prompt)
        
        try:
            json_match = re.search(r'```(?:json)?\s*\n?(.*?)\n?\s*```', response_text, re.DOTALL)
            if json_match:
                response_text = json_match.group(1).strip()
            
            array_match = re.search(r'\[[\s\S]*?\]', response_text)
            if array_match:
                response_text = array_match.group(0)
            
            analysis = json.loads(response_text)
            
            if isinstance(analysis, list):
                ranked_dims = [dim for dim in analysis if dim in candidate_dimensions][:max_dimensions]
            else:
                ranked_dims = [item['dimension'] for item in analysis.get('ranked_dimensions', [])[:max_dimensions] if item['dimension'] in candidate_dimensions]
            
            print(f"  LLM ranked dimensions: {ranked_dims}")
            return ranked_dims, {'llm_response': analysis}
        
        except Exception as e:
            print(f"  Warning: Failed to parse LLM response: {e}")
            print(f"  Falling back to statistical ranking...")
            ranked = sorted([(dim, stats.get('coefficient_of_variation', 0)) for dim, stats in dimension_stats.items() if 'error' not in stats], key=lambda x: x[1], reverse=True)
            return [dim for dim, _ in ranked[:max_dimensions]], {'fallback': True}


class EDAAgent:
    """Generates a reproducible EDA Excel workbook from a DataFrame."""
    
    def __init__(self, df: pd.DataFrame, metric: str, date_column: str, start_date: str, end_date: str,
                 dimensions: Optional[List[str]] = None, temporal_grain: str = 'daily', output_dir: str = '.',
                 max_categorical_dims: int = 6, max_temporal_dims: int = 3, cardinality_threshold: int = 50,
                 top_n: int = 10, decompose_timeseries: bool = False, use_llm_dimensions: bool = False,
                 llm_model: str = None, llm_base_url: str = None, metric_description: str = None):
        
        self.df_original = df.copy()
        self.metric = metric
        self.date_column = date_column
        self.start_date = pd.to_datetime(start_date)
        self.end_date = pd.to_datetime(end_date)
        self.dimensions = dimensions
        self.temporal_grain = temporal_grain
        self.output_dir = output_dir
        self.max_categorical_dims = max_categorical_dims
        self.max_temporal_dims = max_temporal_dims
        self.cardinality_threshold = cardinality_threshold
        self.top_n = top_n
        self.decompose_timeseries = decompose_timeseries
        self.use_llm_dimensions = use_llm_dimensions
        self.llm_model = llm_model
        self.llm_base_url = llm_base_url
        self.metric_description = metric_description
        self.llm_analysis = None
        
        self.wb = Workbook()
        self.header_font = Font(bold=True, color='FFFFFF')
        self.header_fill = PatternFill(start_color='4472C4', end_color='4472C4', fill_type='solid')
        self.border = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))
        
        self._prepare_data()
    
    def _prepare_data(self):
        if self.metric not in self.df_original.columns:
            raise ValueError(f"Metric column '{self.metric}' not found")
        if self.date_column not in self.df_original.columns:
            raise ValueError(f"Date column '{self.date_column}' not found")
        
        self.df_original[self.date_column] = pd.to_datetime(self.df_original[self.date_column], errors='coerce')
        
        date_col = self.df_original[self.date_column]
        if date_col.dt.tz is not None:
            start_dt = pd.Timestamp(self.start_date).tz_localize(date_col.dt.tz)
            end_dt = pd.Timestamp(self.end_date).tz_localize(date_col.dt.tz) + pd.Timedelta(days=1) - pd.Timedelta(seconds=1)
        else:
            start_dt, end_dt = self.start_date, self.end_date
        
        mask = (self.df_original[self.date_column] >= start_dt) & (self.df_original[self.date_column] <= end_dt)
        self.df = self.df_original[mask].copy()
        
        if self.df[self.date_column].dt.tz is not None:
            self.df[self.date_column] = self.df[self.date_column].dt.tz_convert('UTC').dt.tz_localize(None)
        
        self.total_rows_original = len(self.df_original)
        self.total_rows_filtered = len(self.df)
        
        if self.dimensions is None:
            candidate_dims = self._auto_detect_dimensions()
            if self.use_llm_dimensions and candidate_dims:
                print("Using LLM to identify top driver dimensions...")
                try:
                    self.dimensions, self.llm_analysis = self._llm_select_dimensions(candidate_dims)
                    print(f"  LLM selected dimensions: {self.dimensions}")
                except Exception as e:
                    print(f"  Warning: LLM analysis failed ({e}), falling back to statistical ranking...")
                    self.dimensions = candidate_dims
            else:
                self.dimensions = candidate_dims
        
        self.temporal_dimensions = self._derive_temporal_dimensions()
    
    def _auto_detect_dimensions(self) -> List[str]:
        categorical_dims = []
        for col in self.df.columns:
            if col in [self.metric, self.date_column]:
                continue
            if self.df[col].dtype == 'object' or self.df[col].dtype.name == 'category' or pd.api.types.is_integer_dtype(self.df[col]):
                n_unique = self.df[col].nunique()
                if 1 < n_unique <= self.cardinality_threshold:
                    categorical_dims.append((col, n_unique))
        categorical_dims.sort(key=lambda x: x[1])
        return [col for col, _ in categorical_dims[:self.max_categorical_dims]]
    
    def _llm_select_dimensions(self, candidate_dims: List[str]) -> Tuple[List[str], Dict[str, Any]]:
        analyzer = DimensionAnalyzer(model=self.llm_model, base_url=self.llm_base_url)
        return analyzer.analyze(df=self.df, metric=self.metric, candidate_dimensions=candidate_dims, max_dimensions=self.max_categorical_dims)
    
    def _derive_temporal_dimensions(self) -> List[str]:
        temporal_dims = []
        if self.max_temporal_dims >= 1:
            self.df['_weekday'] = self.df[self.date_column].dt.day_name()
            temporal_dims.append('_weekday')
        if self.max_temporal_dims >= 2:
            self.df['_month'] = self.df[self.date_column].dt.month_name()
            temporal_dims.append('_month')
        if self.max_temporal_dims >= 3 and (self.df[self.date_column].dt.hour != 0).any():
            self.df['_hour'] = self.df[self.date_column].dt.hour
            temporal_dims.append('_hour')
        return temporal_dims[:self.max_temporal_dims]
    
    def _write_dataframe(self, ws, df: pd.DataFrame, start_row: int = 1, start_col: int = 1) -> int:
        for r_idx, row in enumerate(dataframe_to_rows(df, index=False, header=True), start=start_row):
            for c_idx, value in enumerate(row, start=start_col):
                cell = ws.cell(row=r_idx, column=c_idx, value=value)
                cell.border = self.border
                if r_idx == start_row:
                    cell.font = self.header_font
                    cell.fill = self.header_fill
                    cell.alignment = Alignment(horizontal='center')
        for col_idx, col_name in enumerate(df.columns, start=start_col):
            max_length = max(len(str(col_name)), df[col_name].astype(str).str.len().max() if len(df) > 0 else 0)
            ws.column_dimensions[get_column_letter(col_idx)].width = min(max_length + 2, 50)
        return start_row + len(df) + 1
    
    def _add_bar_chart(self, ws, data_range: Tuple, categories_range: Tuple, title: str, position: str,
                       width: int = 10, height: int = 8, x_axis_title: str = None, y_axis_title: str = None):
        chart = BarChart()
        chart.type = "col"
        chart.style = 10
        chart.title = title
        chart.y_axis.title = y_axis_title or self.metric
        chart.x_axis.title = x_axis_title or "Category"
        chart.y_axis.tickLblPos = "nextTo"
        chart.x_axis.tickLblPos = "nextTo"
        chart.y_axis.delete = False
        chart.x_axis.delete = False
        data = Reference(ws, min_col=data_range[0], min_row=data_range[1], max_col=data_range[2], max_row=data_range[3])
        cats = Reference(ws, min_col=categories_range[0], min_row=categories_range[1], max_row=categories_range[3])
        chart.add_data(data, titles_from_data=True)
        chart.set_categories(cats)
        chart.width = width
        chart.height = height
        ws.add_chart(chart, position)
    
    def _add_line_chart(self, ws, data_range: Tuple, categories_range: Tuple, title: str, position: str,
                        width: int = 15, height: int = 8, x_axis_title: str = "Date", y_axis_title: str = None):
        chart = LineChart()
        chart.style = 10
        chart.title = title
        chart.y_axis.title = y_axis_title or self.metric
        chart.x_axis.title = x_axis_title
        chart.y_axis.tickLblPos = "nextTo"
        chart.x_axis.tickLblPos = "nextTo"
        chart.y_axis.delete = False
        chart.x_axis.delete = False
        data = Reference(ws, min_col=data_range[0], min_row=data_range[1], max_col=data_range[2], max_row=data_range[3])
        cats = Reference(ws, min_col=categories_range[0], min_row=categories_range[1] + 1, max_row=categories_range[3])
        chart.add_data(data, titles_from_data=True)
        chart.set_categories(cats)
        chart.width = width
        chart.height = height
        ws.add_chart(chart, position)
    
    def _create_summary_tab(self):
        ws = self.wb.active
        ws.title = "Summary"
        
        metadata = [
            ("EDA Report", ""), ("", ""),
            ("Metric", self.metric),
            ("Date Column", self.date_column),
            ("Date Range", f"{self.start_date.strftime('%Y-%m-%d')} to {self.end_date.strftime('%Y-%m-%d')}"),
            ("Report Generated", datetime.now().strftime('%Y-%m-%d %H:%M:%S')),
            ("", ""), ("Data Overview", ""),
            ("Total Rows (Original)", self.total_rows_original),
            ("Total Rows (Filtered)", self.total_rows_filtered),
            ("", ""), ("Metric Statistics", ""),
            ("Count", self.df[self.metric].count()),
            ("Mean", round(self.df[self.metric].mean(), 4)),
            ("Median", round(self.df[self.metric].median(), 4)),
            ("Std Dev", round(self.df[self.metric].std(), 4)),
            ("Min", round(self.df[self.metric].min(), 4)),
            ("Max", round(self.df[self.metric].max(), 4)),
            ("", ""), ("Dimensions Analyzed", ""),
        ]
        
        for dim in self.dimensions:
            metadata.append((f"  - {dim}", f"({self.df[dim].nunique()} unique values)"))
        for dim in self.temporal_dimensions:
            metadata.append((f"  - {dim.replace('_', '').title()} (derived)", f"({self.df[dim].nunique()} unique values)"))
        
        for row_idx, (label, value) in enumerate(metadata, start=1):
            ws.cell(row=row_idx, column=1, value=label)
            ws.cell(row=row_idx, column=2, value=value)
            if label in ["EDA Report", "Data Overview", "Metric Statistics", "Dimensions Analyzed"]:
                ws.cell(row=row_idx, column=1).font = Font(bold=True, size=12)
        
        ws.column_dimensions['A'].width = 25
        ws.column_dimensions['B'].width = 40
    
    def _create_dimension_tab(self, dimension: str, is_temporal: bool = False):
        tab_name = dimension.replace('_', '') if is_temporal else dimension
        tab_name = tab_name[:31]
        ws = self.wb.create_sheet(title=tab_name)
        
        agg_df = self.df.groupby(dimension, dropna=False).agg(count=(self.metric, 'count'), sum=(self.metric, 'sum'), mean=(self.metric, 'mean')).reset_index()
        total_count = agg_df['count'].sum()
        agg_df['share_pct'] = (agg_df['count'] / total_count * 100).round(2)
        agg_df = agg_df.sort_values('sum', ascending=False).reset_index(drop=True)
        agg_df['mean'] = agg_df['mean'].round(2)
        agg_df = agg_df[[dimension, 'mean', 'share_pct']]
        agg_df.columns = [dimension, 'Mean', 'Share (%)']
        
        ws.cell(row=1, column=1, value=f"Analysis by {tab_name}")
        ws.cell(row=1, column=1).font = Font(bold=True, size=14)
        
        end_row = self._write_dataframe(ws, agg_df, start_row=3)
        
        num_rows = len(agg_df)
        if num_rows > 0:
            chart_rows = min(num_rows, 20)
            self._add_bar_chart(ws, data_range=(2, 3, 2, 3 + chart_rows), categories_range=(1, 3, 1, 3 + chart_rows),
                               title=f"Mean {self.metric} by {tab_name}", position="F3", x_axis_title=tab_name, y_axis_title=f"Mean {self.metric}")
            self._add_bar_chart(ws, data_range=(3, 3, 3, 3 + chart_rows), categories_range=(1, 3, 1, 3 + chart_rows),
                               title=f"Share (%) by {tab_name}", position="P3", x_axis_title=tab_name, y_axis_title="Share (%)")
        
        ws.cell(row=end_row + 2, column=1, value=f"Top {self.top_n} by Mean {self.metric}")
        ws.cell(row=end_row + 2, column=1).font = Font(bold=True, size=12)
        end_row = self._write_dataframe(ws, agg_df.head(self.top_n).copy(), start_row=end_row + 4)
        
        ws.cell(row=end_row + 2, column=1, value=f"Bottom {self.top_n} by Mean {self.metric}")
        ws.cell(row=end_row + 2, column=1).font = Font(bold=True, size=12)
        self._write_dataframe(ws, agg_df.tail(self.top_n).copy(), start_row=end_row + 4)
    
    def _create_timeseries_tab(self):
        ws = self.wb.create_sheet(title="TimeSeries")
        freq_map = {'daily': 'D', 'weekly': 'W', 'monthly': 'M'}
        freq = freq_map.get(self.temporal_grain, 'D')
        
        ts_df = self.df.set_index(self.date_column).resample(freq).agg({self.metric: ['count', 'sum', 'mean']}).reset_index()
        ts_df.columns = [self.date_column, 'Count', 'Sum', 'Mean']
        ts_df[self.date_column] = ts_df[self.date_column].dt.strftime('%Y-%m-%d')
        for col in ['Sum', 'Mean']:
            ts_df[col] = ts_df[col].round(2)
        
        ws.cell(row=1, column=1, value=f"Time Series Analysis ({self.temporal_grain.title()})")
        ws.cell(row=1, column=1).font = Font(bold=True, size=14)
        
        end_row = self._write_dataframe(ws, ts_df, start_row=3)
        
        if len(ts_df) > 0:
            self._add_line_chart(ws, data_range=(3, 3, 3, 3 + len(ts_df)), categories_range=(1, 3, 1, 3 + len(ts_df)),
                                title=f"{self.metric} Over Time", position="I3")
    
    def _create_distributions_tab(self):
        ws = self.wb.create_sheet(title="Distributions")
        ws.cell(row=1, column=1, value=f"Distribution Analysis: {self.metric}")
        ws.cell(row=1, column=1).font = Font(bold=True, size=14)
        
        metric_data = self.df[self.metric].dropna()
        
        stats = [
            ("Statistic", "Value"),
            ("Count", len(metric_data)),
            ("Mean", round(metric_data.mean(), 4)),
            ("Median", round(metric_data.median(), 4)),
            ("Std Dev", round(metric_data.std(), 4)),
            ("Min", round(metric_data.min(), 4)),
            ("Max", round(metric_data.max(), 4)),
            ("25%", round(metric_data.quantile(0.25), 4)),
            ("75%", round(metric_data.quantile(0.75), 4)),
            ("95%", round(metric_data.quantile(0.95), 4)),
        ]
        
        for row_idx, (label, value) in enumerate(stats, start=3):
            ws.cell(row=row_idx, column=1, value=label)
            ws.cell(row=row_idx, column=2, value=value)
        
        n_bins = min(20, int(np.sqrt(len(metric_data))))
        hist, bin_edges = np.histogram(metric_data, bins=n_bins)
        hist_df = pd.DataFrame({'Bin Start': bin_edges[:-1].round(2), 'Bin End': bin_edges[1:].round(2), 'Count': hist})
        
        ws.cell(row=3, column=4, value="Histogram Data")
        ws.cell(row=3, column=4).font = Font(bold=True, size=12)
        self._write_dataframe(ws, hist_df, start_row=5, start_col=4)
        
        if len(hist_df) > 0:
            self._add_bar_chart(ws, data_range=(6, 5, 6, 5 + len(hist_df)), categories_range=(4, 5, 4, 5 + len(hist_df)),
                               title=f"Distribution of {self.metric}", position="I3", width=12, height=8)
    
    def _generate_sql_file(self, table_name: str, where_clause: str = None) -> str:
        start_str = self.start_date.strftime('%Y-%m-%d')
        end_str = self.end_date.strftime('%Y-%m-%d')
        
        sql_lines = [
            f"-- EDA SQL Queries for Metric: {self.metric}",
            f"-- Date Range: {start_str} to {end_str}",
            f"-- Generated: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}",
            ""
        ]
        
        base_where = where_clause if where_clause else f"DATE({self.date_column}) >= '{start_str}' AND DATE({self.date_column}) <= '{end_str}'"
        
        for idx, dim in enumerate(self.dimensions + self.temporal_dimensions, start=1):
            if dim.startswith('_'):
                dim_display = dim.replace('_', '').title()
                dim_expr = f"FORMAT_DATE('%A', {self.date_column})" if dim == '_weekday' else f"FORMAT_DATE('%B', {self.date_column})" if dim == '_month' else f"EXTRACT(HOUR FROM {self.date_column})"
            else:
                dim_display, dim_expr = dim, dim
            
            sql_lines.extend([
                f"-- Query {idx}: Analysis by {dim_display}",
                f"SELECT {dim_expr} AS {dim_display}, AVG({self.metric}) AS mean_{self.metric}, COUNT(*) * 100.0 / SUM(COUNT(*)) OVER() AS share_pct",
                f"FROM {table_name}",
                f"WHERE {base_where}",
                f"GROUP BY {dim_expr}",
                f"ORDER BY share_pct DESC;",
                ""
            ])
        
        sql_filename = f"{self.metric}_eda_queries.sql"
        sql_filepath = os.path.join(self.output_dir, sql_filename)
        with open(sql_filepath, 'w') as f:
            f.write('\n'.join(sql_lines))
        return sql_filepath
    
    def run(self, table_name: str = None, where_clause: str = None) -> str:
        self._create_summary_tab()
        for dim in self.dimensions:
            self._create_dimension_tab(dim, is_temporal=False)
        for dim in self.temporal_dimensions:
            self._create_dimension_tab(dim, is_temporal=True)
        self._create_timeseries_tab()
        self._create_distributions_tab()
        
        if table_name:
            sql_path = self._generate_sql_file(table_name, where_clause)
            print(f"SQL queries generated: {sql_path}")
        
        filename = f"EDA_{self.metric}_{self.start_date.strftime('%Y-%m-%d')}_to_{self.end_date.strftime('%Y-%m-%d')}.xlsx"
        filepath = os.path.join(self.output_dir, filename)
        self.wb.save(filepath)
        return filepath


def load_from_bigquery(project_id: str, query: str) -> pd.DataFrame:
    return pd.read_gbq(query, project_id=project_id)


def load_config(config_path: str) -> Dict[str, Any]:
    with open(config_path, 'r') as f:
        return yaml.safe_load(f)


def run_from_config(config_path: str) -> str:
    config = load_config(config_path)
    
    data_source = config.get('data_source', {})
    bq_config = data_source.get('bigquery') or config.get('bigquery', {})
    df = load_from_bigquery(bq_config['project_id'], bq_config['query'])
    
    metric_config = config.get('metric', {})
    date_config = config.get('date', {})
    dimensions_config = config.get('dimensions', {})
    output_config = config.get('output', {})
    llm_config = config.get('llm', {})
    
    agent = EDAAgent(
        df=df,
        metric=metric_config.get('column'),
        date_column=date_config.get('column'),
        start_date=date_config.get('start_date'),
        end_date=date_config.get('end_date'),
        temporal_grain=date_config.get('temporal_grain', 'daily'),
        output_dir=output_config.get('directory', '.'),
        max_categorical_dims=dimensions_config.get('max_categorical', 6),
        cardinality_threshold=dimensions_config.get('cardinality_threshold', 50),
        use_llm_dimensions=llm_config.get('enabled', False),
        llm_model=llm_config.get('model', 'llama3.2'),
        llm_base_url=llm_config.get('base_url', 'http://localhost:11434'),
        metric_description=metric_config.get('description')
    )
    
    table_name, where_clause = None, None
    query = bq_config.get('query', '')
    table_match = re.search(r'FROM\s+`?([^`\s]+)`?', query, re.IGNORECASE)
    if table_match:
        table_name = f"`{table_match.group(1)}`"
    where_match = re.search(r'WHERE\s+(.+?)(?:GROUP BY|ORDER BY|LIMIT|$)', query, re.IGNORECASE | re.DOTALL)
    if where_match:
        where_clause = re.sub(r'[;\s]+$', '', where_match.group(1).strip())
    
    return agent.run(table_name=table_name, where_clause=where_clause)


if __name__ == "__main__":
    import argparse
    parser = argparse.ArgumentParser(description='EDA-Agent')
    parser.add_argument('-c', '--config', type=str, help='Path to YAML config file')
    args = parser.parse_args()
    
    if args.config:
        print(f"Loading configuration from: {args.config}")
        filepath = run_from_config(args.config)
        print(f"\nEDA Report generated: {filepath}")
    else:
        print("Usage: python eda_agent.py --config eda_config.yaml")
