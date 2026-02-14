"""
EDA-Agent: Automated Exploratory Data Analysis Workbook Generator

Generates a comprehensive Excel workbook with:
- Summary tab (metadata, metric definition, date range, row counts, missing values)
- Dimension tabs (one per categorical dimension with aggregations and charts)
- TimeSeries tab (temporal aggregations and optional decomposition)
- Distributions tab (numeric distribution summaries and histograms)
- Outliers tab (IQR and Z-score based outlier detection)

Usage:
    from eda_agent import EDAAgent
    
    agent = EDAAgent(
        df=your_dataframe,
        metric='revenue',
        date_column='transaction_date',
        start_date='2024-01-01',
        end_date='2024-12-31'
    )
    filepath = agent.run()
"""

import pandas as pd
import numpy as np
from datetime import datetime
from typing import Optional, List, Tuple, Union, Dict, Any
import warnings
from io import BytesIO
import os
import yaml
import json
import re

# Excel and charting
from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.chart.series import DataPoint
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils.dataframe import dataframe_to_rows
from openpyxl.utils import get_column_letter

import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt

warnings.filterwarnings('ignore')

# Deterministic seed
RANDOM_SEED = 42
np.random.seed(RANDOM_SEED)


# =============================================================================
# LLM-Powered Dimension Analyzer (Ollama - Local LLM)
# =============================================================================

class DimensionAnalyzer:
    """
    Uses Ollama (local LLM) via LangChain to analyze and rank dimensions by their importance as drivers for a metric.
    Ollama is free and runs locally - no API key required.
    """
    
    def __init__(
        self,
        provider: str = "ollama",
        model: str = None,
        api_key: str = None,
        base_url: str = None
    ):
        """
        Initialize the Dimension Analyzer with Ollama (local LLM).
        
        Parameters:
        -----------
        provider : str
            LLM provider (only 'ollama' supported for local execution)
        model : str
            Ollama model name (default: llama3.2)
            Other options: mistral, codellama, phi, gemma, etc.
        api_key : str
            Not used for Ollama (kept for interface compatibility)
        base_url : str
            Base URL for Ollama server (default: http://localhost:11434)
        """
        self.provider = "ollama"
        self.base_url = base_url or "http://localhost:11434"
        self.model = model or "llama3.2"
        self.api_key = None  # Ollama doesn't need API key
        self.llm = None
    
    def _compute_dimension_stats(self, df: pd.DataFrame, metric: str, dimensions: List[str]) -> Dict[str, Any]:
        """
        Compute statistical summaries for each dimension's relationship with the metric.
        """
        stats = {}
        
        for dim in dimensions:
            try:
                agg = df.groupby(dim, dropna=False)[metric].agg(['count', 'mean', 'std', 'sum']).reset_index()
                agg = agg.sort_values('sum', ascending=False)
                
                # Calculate coefficient of variation across groups
                group_means = agg['mean'].dropna()
                cv = group_means.std() / group_means.mean() if group_means.mean() != 0 else 0
                
                # Calculate the range of means (max - min)
                mean_range = group_means.max() - group_means.min() if len(group_means) > 1 else 0
                
                stats[dim] = {
                    'n_unique': df[dim].nunique(),
                    'top_5_values': agg.head(5)[dim].tolist(),
                    'top_5_means': agg.head(5)['mean'].round(2).tolist(),
                    'top_5_counts': agg.head(5)['count'].tolist(),
                    'coefficient_of_variation': round(cv, 4),
                    'mean_range': round(mean_range, 2),
                    'overall_contribution_pct': (agg['sum'] / agg['sum'].sum() * 100).head(5).round(2).tolist() if agg['sum'].sum() > 0 else []
                }
            except Exception as e:
                stats[dim] = {'error': str(e)}
        
        return stats
    
    def _build_prompt(self, metric: str, dimension_stats: Dict[str, Any], metric_description: str = None) -> str:
        """
        Build the prompt for the LLM to analyze dimensions.
        """
        # Build dimension summary
        dim_summary = []
        dim_names = []
        for dim, stats in dimension_stats.items():
            if 'error' in stats:
                continue
            dim_names.append(dim)
            dim_summary.append(f"- {dim}: CV={stats['coefficient_of_variation']}, range={stats['mean_range']}")
        
        dims_text = "\n".join(dim_summary)
        dim_list = json.dumps(dim_names)
        
        prompt = f"""Task: Rank these exact dimension names by importance for metric '{metric}'.

Dimensions with statistics (CV=coefficient of variation, higher=more important):
{dims_text}

IMPORTANT: You must ONLY use dimension names from this exact list: {dim_list}

Return a JSON array with the dimension names sorted from most important to least important.
Example format: ["dimension_name_1", "dimension_name_2", "dimension_name_3"]

Your response (JSON array only):"""
        
        return prompt
    
    def _init_llm(self):
        """Initialize the Ollama LLM via LangChain."""
        if self.llm is not None:
            return
        
        try:
            from langchain_ollama import ChatOllama
            self.llm = ChatOllama(
                model=self.model,
                base_url=self.base_url,
                temperature=0.1
            )
        except ImportError:
            raise ImportError("langchain-ollama not installed. Run: pip install langchain-ollama")
    
    def _call_llm(self, prompt: str) -> str:
        """Call the LLM using LangChain."""
        from langchain_core.messages import HumanMessage, SystemMessage
        
        self._init_llm()
        
        messages = [
            SystemMessage(content="You are a data analysis expert. Always respond with valid JSON only, no markdown formatting."),
            HumanMessage(content=prompt)
        ]
        
        response = self.llm.invoke(messages)
        return response.content
    
    def analyze(
        self,
        df: pd.DataFrame,
        metric: str,
        candidate_dimensions: List[str],
        metric_description: str = None,
        max_dimensions: int = 6
    ) -> Tuple[List[str], Dict[str, Any]]:
        """
        Analyze dimensions and return ranked list of top drivers.
        
        Parameters:
        -----------
        df : pd.DataFrame
            Input data
        metric : str
            Metric column name
        candidate_dimensions : List[str]
            List of candidate dimension columns to analyze
        metric_description : str, optional
            Description of what the metric represents
        max_dimensions : int
            Maximum number of dimensions to return
        
        Returns:
        --------
        Tuple[List[str], Dict[str, Any]]
            - List of dimension names ranked by importance
            - Full analysis results from LLM
        """
        # Ollama runs locally - no API key needed
        
        # Compute statistics
        print("  Computing dimension statistics...")
        dimension_stats = self._compute_dimension_stats(df, metric, candidate_dimensions)
        
        # Build and send prompt
        prompt = self._build_prompt(metric, dimension_stats, metric_description)
        
        print(f"  Calling {self.provider} LLM ({self.model}) for dimension analysis...")
        response_text = self._call_llm(prompt)
        
        # Parse response
        try:
            # Extract JSON array from response (handle markdown code blocks)
            # Match ```json or ``` followed by content
            json_match = re.search(r'```(?:json)?\s*\n?(.*?)\n?\s*```', response_text, re.DOTALL)
            if json_match:
                response_text = json_match.group(1).strip()
            
            # Try to find JSON array in response
            array_match = re.search(r'\[[\s\S]*?\]', response_text)
            if array_match:
                response_text = array_match.group(0)
            
            analysis = json.loads(response_text)
            
            # Handle both array format and object format
            if isinstance(analysis, list):
                # New simplified format: ["dim1", "dim2", ...]
                ranked_dims = [dim for dim in analysis if dim in candidate_dimensions][:max_dimensions]
            else:
                # Old format with ranked_dimensions key
                ranked_dims = [
                    item['dimension'] 
                    for item in analysis.get('ranked_dimensions', [])[:max_dimensions]
                    if item['dimension'] in candidate_dimensions
                ]
            
            print(f"  LLM ranked dimensions: {ranked_dims}")
            return ranked_dims, {'llm_response': analysis}
        
        except (json.JSONDecodeError, Exception) as e:
            print(f"  Warning: Failed to parse LLM response: {e}")
            print(f"  Falling back to statistical ranking...")
            # Fallback: rank by coefficient of variation
            ranked = sorted(
                [(dim, stats.get('coefficient_of_variation', 0)) 
                 for dim, stats in dimension_stats.items() if 'error' not in stats],
                key=lambda x: x[1],
                reverse=True
            )
            return [dim for dim, _ in ranked[:max_dimensions]], {'fallback': True, 'stats': dimension_stats}


class EDAAgent:
    """
    EDA-Agent: Generates a reproducible EDA Excel workbook from a DataFrame.
    """
    
    def __init__(
        self,
        df: pd.DataFrame,
        metric: str,
        date_column: str,
        start_date: str,
        end_date: str,
        dimensions: Optional[List[str]] = None,
        temporal_grain: str = 'daily',
        output_dir: str = '.',
        max_categorical_dims: int = 6,
        max_temporal_dims: int = 3,
        cardinality_threshold: int = 50,
        top_n: int = 10,
        decompose_timeseries: bool = False,
        use_llm_dimensions: bool = False,
        llm_provider: str = "google",
        llm_model: str = None,
        llm_api_key: str = None,
        llm_base_url: str = None,
        metric_description: str = None
    ):
        """
        Initialize the EDA Agent.
        
        Parameters:
        -----------
        df : pd.DataFrame
            Input DataFrame
        metric : str
            Name of the metric column to analyze
        date_column : str
            Name of the date/timestamp column
        start_date : str
            Start date in ISO format (YYYY-MM-DD)
        end_date : str
            End date in ISO format (YYYY-MM-DD)
        dimensions : List[str], optional
            List of dimension columns. If None, auto-detect.
        temporal_grain : str
            Aggregation grain: 'daily', 'weekly', 'monthly'
        output_dir : str
            Directory to save the output file
        max_categorical_dims : int
            Max categorical dimensions to auto-detect
        max_temporal_dims : int
            Max temporal dimensions to derive (weekday, hour, month)
        cardinality_threshold : int
            Max unique values for a column to be considered categorical
        top_n : int
            Number of top/bottom rows to show per dimension
        decompose_timeseries : bool
            Whether to include time series decomposition
        use_llm_dimensions : bool
            Use LLM to select top driver dimensions
        llm_provider : str
            LLM provider: 'openai' or 'anthropic'
        llm_model : str
            LLM model name (optional, uses defaults)
        llm_api_key : str
            API key for LLM provider
        metric_description : str
            Description of the metric for LLM context
        """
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
        self.llm_provider = llm_provider
        self.llm_model = llm_model
        self.llm_api_key = llm_api_key
        self.llm_base_url = llm_base_url
        self.metric_description = metric_description
        self.llm_analysis = None
        
        # Workbook
        self.wb = Workbook()
        
        # Styles
        self.header_font = Font(bold=True, color='FFFFFF')
        self.header_fill = PatternFill(start_color='4472C4', end_color='4472C4', fill_type='solid')
        self.border = Border(
            left=Side(style='thin'),
            right=Side(style='thin'),
            top=Side(style='thin'),
            bottom=Side(style='thin')
        )
        
        # Prepare data
        self._prepare_data()
        
    def _prepare_data(self):
        """Filter data by date range and validate columns."""
        # Validate metric column
        if self.metric not in self.df_original.columns:
            raise ValueError(f"Metric column '{self.metric}' not found in DataFrame")
        
        # Validate date column
        if self.date_column not in self.df_original.columns:
            raise ValueError(f"Date column '{self.date_column}' not found in DataFrame")
        
        # Convert date column
        self.df_original[self.date_column] = pd.to_datetime(self.df_original[self.date_column], errors='coerce')
        
        # Handle timezone-aware datetimes
        date_col = self.df_original[self.date_column]
        if date_col.dt.tz is not None:
            # Convert start/end dates to same timezone
            start_dt = pd.Timestamp(self.start_date).tz_localize(date_col.dt.tz)
            end_dt = pd.Timestamp(self.end_date).tz_localize(date_col.dt.tz) + pd.Timedelta(days=1) - pd.Timedelta(seconds=1)
        else:
            start_dt = self.start_date
            end_dt = self.end_date
        
        # Filter by date range
        mask = (self.df_original[self.date_column] >= start_dt) & \
               (self.df_original[self.date_column] <= end_dt)
        self.df = self.df_original[mask].copy()
        
        # Convert timezone-aware datetime to naive for Excel compatibility
        if self.df[self.date_column].dt.tz is not None:
            self.df[self.date_column] = self.df[self.date_column].dt.tz_convert('UTC').dt.tz_localize(None)
        
        # Store counts
        self.total_rows_original = len(self.df_original)
        self.total_rows_filtered = len(self.df)
        
        # Auto-detect or LLM-select dimensions if not provided
        if self.dimensions is None:
            candidate_dims = self._auto_detect_dimensions()
            
            if self.use_llm_dimensions and candidate_dims:
                print("Using LLM to identify top driver dimensions...")
                try:
                    self.dimensions, self.llm_analysis = self._llm_select_dimensions(candidate_dims)
                    print(f"  LLM selected dimensions: {self.dimensions}")
                except Exception as e:
                    print(f"  Warning: LLM analysis failed ({e})")
                    print(f"  Falling back to statistical ranking...")
                    self.dimensions = candidate_dims
                    self.llm_analysis = None
            else:
                self.dimensions = candidate_dims
                self.llm_analysis = None
        
        # Derive temporal dimensions
        self.temporal_dimensions = self._derive_temporal_dimensions()
        
    def _auto_detect_dimensions(self) -> List[str]:
        """Auto-detect categorical dimensions based on cardinality."""
        categorical_dims = []
        
        for col in self.df.columns:
            if col in [self.metric, self.date_column]:
                continue
            
            # Check if categorical or object type with low cardinality
            if self.df[col].dtype == 'object' or self.df[col].dtype.name == 'category':
                n_unique = self.df[col].nunique()
                if 1 < n_unique <= self.cardinality_threshold:
                    categorical_dims.append((col, n_unique))
            elif pd.api.types.is_integer_dtype(self.df[col]):
                n_unique = self.df[col].nunique()
                if 1 < n_unique <= self.cardinality_threshold:
                    categorical_dims.append((col, n_unique))
        
        # Sort by cardinality (prefer lower) and take top N
        categorical_dims.sort(key=lambda x: x[1])
        return [col for col, _ in categorical_dims[:self.max_categorical_dims]]
    
    def _llm_select_dimensions(self, candidate_dims: List[str]) -> Tuple[List[str], Dict[str, Any]]:
        """Use LLM to select top driver dimensions for the metric."""
        analyzer = DimensionAnalyzer(
            provider=self.llm_provider,
            model=self.llm_model,
            api_key=self.llm_api_key,
            base_url=getattr(self, 'llm_base_url', None)
        )
        
        return analyzer.analyze(
            df=self.df,
            metric=self.metric,
            candidate_dimensions=candidate_dims,
            metric_description=self.metric_description,
            max_dimensions=self.max_categorical_dims
        )
    
    def _derive_temporal_dimensions(self) -> List[str]:
        """Derive temporal dimensions from date column."""
        temporal_dims = []
        
        if self.max_temporal_dims >= 1:
            self.df['_weekday'] = self.df[self.date_column].dt.day_name()
            temporal_dims.append('_weekday')
        
        if self.max_temporal_dims >= 2:
            self.df['_month'] = self.df[self.date_column].dt.month_name()
            temporal_dims.append('_month')
        
        if self.max_temporal_dims >= 3:
            # Only add hour if timestamp has time component
            if (self.df[self.date_column].dt.hour != 0).any():
                self.df['_hour'] = self.df[self.date_column].dt.hour
                temporal_dims.append('_hour')
        
        return temporal_dims[:self.max_temporal_dims]
    
    def _style_header(self, ws, row: int, num_cols: int):
        """Apply header styling to a row."""
        for col in range(1, num_cols + 1):
            cell = ws.cell(row=row, column=col)
            cell.font = self.header_font
            cell.fill = self.header_fill
            cell.alignment = Alignment(horizontal='center')
            cell.border = self.border
    
    def _write_dataframe(self, ws, df: pd.DataFrame, start_row: int = 1, start_col: int = 1) -> int:
        """Write DataFrame to worksheet with styling."""
        for r_idx, row in enumerate(dataframe_to_rows(df, index=False, header=True), start=start_row):
            for c_idx, value in enumerate(row, start=start_col):
                cell = ws.cell(row=r_idx, column=c_idx, value=value)
                cell.border = self.border
                if r_idx == start_row:
                    cell.font = self.header_font
                    cell.fill = self.header_fill
                    cell.alignment = Alignment(horizontal='center')
        
        # Auto-adjust column widths
        for col_idx, col_name in enumerate(df.columns, start=start_col):
            max_length = max(
                len(str(col_name)),
                df[col_name].astype(str).str.len().max() if len(df) > 0 else 0
            )
            ws.column_dimensions[get_column_letter(col_idx)].width = min(max_length + 2, 50)
        
        return start_row + len(df) + 1
    
    def _add_bar_chart(self, ws, data_range: Tuple, categories_range: Tuple, 
                       title: str, position: str, width: int = 10, height: int = 8,
                       x_axis_title: str = None, y_axis_title: str = None):
        """Add a bar chart to the worksheet with axis titles."""
        chart = BarChart()
        chart.type = "col"
        chart.style = 10
        chart.title = title
        
        # Set axis titles
        chart.y_axis.title = y_axis_title or self.metric
        chart.x_axis.title = x_axis_title or "Category"
        
        # Configure axis to show tick labels
        chart.y_axis.tickLblPos = "nextTo"
        chart.x_axis.tickLblPos = "nextTo"
        chart.y_axis.delete = False
        chart.x_axis.delete = False
        
        data = Reference(ws, min_col=data_range[0], min_row=data_range[1],
                        max_col=data_range[2], max_row=data_range[3])
        cats = Reference(ws, min_col=categories_range[0], min_row=categories_range[1],
                        max_row=categories_range[3])
        
        chart.add_data(data, titles_from_data=True)
        chart.set_categories(cats)
        chart.width = width
        chart.height = height
        
        ws.add_chart(chart, position)
    
    def _add_line_chart(self, ws, data_range: Tuple, categories_range: Tuple,
                        title: str, position: str, width: int = 15, height: int = 8,
                        x_axis_title: str = "Date", y_axis_title: str = None):
        """Add a line chart to the worksheet with axis titles."""
        chart = LineChart()
        chart.style = 10
        chart.title = title
        
        # Set axis titles
        chart.y_axis.title = y_axis_title or self.metric
        chart.x_axis.title = x_axis_title
        
        # Configure axis to show tick labels
        chart.y_axis.tickLblPos = "nextTo"
        chart.x_axis.tickLblPos = "nextTo"
        chart.y_axis.delete = False
        chart.x_axis.delete = False
        
        data = Reference(ws, min_col=data_range[0], min_row=data_range[1],
                        max_col=data_range[2], max_row=data_range[3])
        cats = Reference(ws, min_col=categories_range[0], min_row=categories_range[1] + 1,
                        max_row=categories_range[3])
        
        chart.add_data(data, titles_from_data=True)
        chart.set_categories(cats)
        chart.width = width
        chart.height = height
        
        ws.add_chart(chart, position)
    
    def _create_summary_tab(self):
        """Create the Summary tab with metadata and overview statistics."""
        ws = self.wb.active
        ws.title = "Summary"
        
        # Metadata section
        metadata = [
            ("EDA Report", ""),
            ("", ""),
            ("Metric", self.metric),
            ("Date Column", self.date_column),
            ("Date Range", f"{self.start_date.strftime('%Y-%m-%d')} to {self.end_date.strftime('%Y-%m-%d')}"),
            ("Temporal Grain", self.temporal_grain),
            ("Report Generated", datetime.now().strftime('%Y-%m-%d %H:%M:%S')),
            ("", ""),
            ("Data Overview", ""),
            ("Total Rows (Original)", self.total_rows_original),
            ("Total Rows (Filtered)", self.total_rows_filtered),
            ("Rows Excluded", self.total_rows_original - self.total_rows_filtered),
            ("", ""),
            ("Missing Values", ""),
            (f"Missing {self.metric}", self.df[self.metric].isna().sum()),
            (f"Missing {self.date_column}", self.df[self.date_column].isna().sum()),
            ("", ""),
            ("Metric Statistics", ""),
            ("Count", self.df[self.metric].count()),
            ("Sum", round(self.df[self.metric].sum(), 2)),
            ("Mean", round(self.df[self.metric].mean(), 4)),
            ("Median", round(self.df[self.metric].median(), 4)),
            ("Std Dev", round(self.df[self.metric].std(), 4)),
            ("Min", round(self.df[self.metric].min(), 4)),
            ("Max", round(self.df[self.metric].max(), 4)),
            ("25th Percentile", round(self.df[self.metric].quantile(0.25), 4)),
            ("75th Percentile", round(self.df[self.metric].quantile(0.75), 4)),
            ("", ""),
            ("Dimensions Analyzed", ""),
        ]
        
        # Add dimensions
        for dim in self.dimensions:
            metadata.append((f"  - {dim}", f"({self.df[dim].nunique()} unique values)"))
        
        for dim in self.temporal_dimensions:
            dim_name = dim.replace('_', '').title()
            metadata.append((f"  - {dim_name} (derived)", f"({self.df[dim].nunique()} unique values)"))
        
        # Write metadata
        for row_idx, (label, value) in enumerate(metadata, start=1):
            ws.cell(row=row_idx, column=1, value=label)
            ws.cell(row=row_idx, column=2, value=value)
            
            if label in ["EDA Report", "Data Overview", "Missing Values", "Metric Statistics", "Dimensions Analyzed"]:
                ws.cell(row=row_idx, column=1).font = Font(bold=True, size=12)
        
        # Adjust column widths
        ws.column_dimensions['A'].width = 25
        ws.column_dimensions['B'].width = 40
    
    def _create_dimension_tab(self, dimension: str, is_temporal: bool = False):
        """Create a tab for a single dimension with aggregations and chart."""
        # Clean dimension name for tab
        tab_name = dimension.replace('_', '') if is_temporal else dimension
        tab_name = tab_name[:31]  # Excel tab name limit
        
        ws = self.wb.create_sheet(title=tab_name)
        
        # Aggregate by dimension
        agg_df = self.df.groupby(dimension, dropna=False).agg(
            count=(self.metric, 'count'),
            sum=(self.metric, 'sum'),
            mean=(self.metric, 'mean')
        ).reset_index()
        
        # Calculate share
        total_sum = agg_df['sum'].sum()
        agg_df['share_pct'] = (agg_df['sum'] / total_sum * 100).round(2)
        
        # Sort by sum descending
        agg_df = agg_df.sort_values('sum', ascending=False).reset_index(drop=True)
        
        # Round numeric columns
        agg_df['mean'] = agg_df['mean'].round(2)
        
        # Keep only dimension, mean, and share%
        agg_df = agg_df[[dimension, 'mean', 'share_pct']]
        
        # Rename columns for clarity
        agg_df.columns = [dimension, 'Mean', 'Share (%)']
        
        # Write title
        ws.cell(row=1, column=1, value=f"Analysis by {tab_name}")
        ws.cell(row=1, column=1).font = Font(bold=True, size=14)
        
        # Write aggregated table
        end_row = self._write_dataframe(ws, agg_df, start_row=3)
        
        # Add bar chart for Mean
        num_rows = len(agg_df)
        if num_rows > 0:
            chart_rows = min(num_rows, 20)  # Limit chart to top 20
            self._add_bar_chart(
                ws,
                data_range=(2, 3, 2, 3 + chart_rows),  # Mean column (column 2)
                categories_range=(1, 3, 1, 3 + chart_rows),  # Dimension column
                title=f"Mean {self.metric} by {tab_name}",
                position="F3",
                x_axis_title=tab_name,
                y_axis_title=f"Mean {self.metric}"
            )
            
            # Add bar chart for Share%
            self._add_bar_chart(
                ws,
                data_range=(3, 3, 3, 3 + chart_rows),  # Share% column (column 3)
                categories_range=(1, 3, 1, 3 + chart_rows),  # Dimension column
                title=f"Share (%) by {tab_name}",
                position="P3",
                x_axis_title=tab_name,
                y_axis_title="Share (%)"
            )
        
        # Top N section
        ws.cell(row=end_row + 2, column=1, value=f"Top {self.top_n} by Mean {self.metric}")
        ws.cell(row=end_row + 2, column=1).font = Font(bold=True, size=12)
        
        top_n_df = agg_df.head(self.top_n).copy()
        end_row = self._write_dataframe(ws, top_n_df, start_row=end_row + 4)
        
        # Bottom N section
        ws.cell(row=end_row + 2, column=1, value=f"Bottom {self.top_n} by Mean {self.metric}")
        ws.cell(row=end_row + 2, column=1).font = Font(bold=True, size=12)
        
        bottom_n_df = agg_df.tail(self.top_n).copy()
        self._write_dataframe(ws, bottom_n_df, start_row=end_row + 4)
    
    def _create_timeseries_tab(self):
        """Create the TimeSeries tab with temporal aggregations."""
        ws = self.wb.create_sheet(title="TimeSeries")
        
        # Determine aggregation frequency
        freq_map = {
            'daily': 'D',
            'weekly': 'W',
            'monthly': 'M'
        }
        freq = freq_map.get(self.temporal_grain, 'D')
        
        # Aggregate by time period
        ts_df = self.df.set_index(self.date_column).resample(freq).agg({
            self.metric: ['count', 'sum', 'mean', 'median', 'std']
        }).reset_index()
        
        # Flatten column names
        ts_df.columns = [self.date_column, 'Count', 'Sum', 'Mean', 'Median', 'Std Dev']
        
        # Format date column
        ts_df[self.date_column] = ts_df[self.date_column].dt.strftime('%Y-%m-%d')
        
        # Round numeric columns
        for col in ['Sum', 'Mean', 'Median', 'Std Dev']:
            ts_df[col] = ts_df[col].round(2)
        
        # Write title
        ws.cell(row=1, column=1, value=f"Time Series Analysis ({self.temporal_grain.title()})")
        ws.cell(row=1, column=1).font = Font(bold=True, size=14)
        
        # Write time series table
        end_row = self._write_dataframe(ws, ts_df, start_row=3)
        
        # Add line chart
        num_rows = len(ts_df)
        if num_rows > 0:
            self._add_line_chart(
                ws,
                data_range=(3, 3, 3, 3 + num_rows),  # Sum column
                categories_range=(1, 3, 1, 3 + num_rows),  # Date column
                title=f"{self.metric} Over Time",
                position="I3"
            )
        
        # Summary statistics section
        ws.cell(row=end_row + 2, column=1, value="Time Series Summary")
        ws.cell(row=end_row + 2, column=1).font = Font(bold=True, size=12)
        
        summary_data = [
            ("Number of Periods", len(ts_df)),
            ("First Period", ts_df[self.date_column].iloc[0] if len(ts_df) > 0 else "N/A"),
            ("Last Period", ts_df[self.date_column].iloc[-1] if len(ts_df) > 0 else "N/A"),
            ("Total Sum", round(ts_df['Sum'].sum(), 2)),
            ("Average per Period", round(ts_df['Sum'].mean(), 2)),
            ("Max Period Sum", round(ts_df['Sum'].max(), 2)),
            ("Min Period Sum", round(ts_df['Sum'].min(), 2)),
            ("Period with Max", ts_df.loc[ts_df['Sum'].idxmax(), self.date_column] if len(ts_df) > 0 else "N/A"),
            ("Period with Min", ts_df.loc[ts_df['Sum'].idxmin(), self.date_column] if len(ts_df) > 0 else "N/A"),
        ]
        
        for row_idx, (label, value) in enumerate(summary_data, start=end_row + 4):
            ws.cell(row=row_idx, column=1, value=label)
            ws.cell(row=row_idx, column=2, value=value)
        
        # Decomposition section (if requested and enough data)
        if self.decompose_timeseries and len(ts_df) >= 4:
            try:
                from statsmodels.tsa.seasonal import seasonal_decompose
                
                # Prepare series for decomposition
                ts_series = ts_df.set_index(self.date_column)['Sum'].astype(float)
                ts_series.index = pd.to_datetime(ts_series.index)
                
                # Determine period
                period = min(7 if self.temporal_grain == 'daily' else 4, len(ts_series) // 2)
                
                if period >= 2:
                    decomposition = seasonal_decompose(ts_series, model='additive', period=period)
                    
                    decomp_df = pd.DataFrame({
                        'Date': ts_series.index.strftime('%Y-%m-%d'),
                        'Observed': ts_series.values,
                        'Trend': decomposition.trend,
                        'Seasonal': decomposition.seasonal,
                        'Residual': decomposition.resid
                    })
                    
                    # Round values
                    for col in ['Observed', 'Trend', 'Seasonal', 'Residual']:
                        decomp_df[col] = decomp_df[col].round(2)
                    
                    ws.cell(row=end_row + 16, column=1, value="Time Series Decomposition")
                    ws.cell(row=end_row + 16, column=1).font = Font(bold=True, size=12)
                    
                    self._write_dataframe(ws, decomp_df, start_row=end_row + 18)
            except ImportError:
                pass  # statsmodels not available
            except Exception:
                pass  # Decomposition failed
    
    def _create_distributions_tab(self):
        """Create the Distributions tab with numeric distribution summaries."""
        ws = self.wb.create_sheet(title="Distributions")
        
        # Title
        ws.cell(row=1, column=1, value=f"Distribution Analysis: {self.metric}")
        ws.cell(row=1, column=1).font = Font(bold=True, size=14)
        
        # Detailed statistics
        metric_data = self.df[self.metric].dropna()
        
        stats = [
            ("Statistic", "Value"),
            ("Count", len(metric_data)),
            ("Mean", round(metric_data.mean(), 4)),
            ("Median", round(metric_data.median(), 4)),
            ("Mode", round(metric_data.mode().iloc[0], 4) if len(metric_data.mode()) > 0 else "N/A"),
            ("Std Dev", round(metric_data.std(), 4)),
            ("Variance", round(metric_data.var(), 4)),
            ("Skewness", round(metric_data.skew(), 4)),
            ("Kurtosis", round(metric_data.kurtosis(), 4)),
            ("Min", round(metric_data.min(), 4)),
            ("Max", round(metric_data.max(), 4)),
            ("Range", round(metric_data.max() - metric_data.min(), 4)),
            ("IQR", round(metric_data.quantile(0.75) - metric_data.quantile(0.25), 4)),
            ("", ""),
            ("Percentiles", ""),
            ("1%", round(metric_data.quantile(0.01), 4)),
            ("5%", round(metric_data.quantile(0.05), 4)),
            ("10%", round(metric_data.quantile(0.10), 4)),
            ("25%", round(metric_data.quantile(0.25), 4)),
            ("50%", round(metric_data.quantile(0.50), 4)),
            ("75%", round(metric_data.quantile(0.75), 4)),
            ("90%", round(metric_data.quantile(0.90), 4)),
            ("95%", round(metric_data.quantile(0.95), 4)),
            ("99%", round(metric_data.quantile(0.99), 4)),
        ]
        
        for row_idx, (label, value) in enumerate(stats, start=3):
            ws.cell(row=row_idx, column=1, value=label)
            ws.cell(row=row_idx, column=2, value=value)
            if label in ["Statistic", "Percentiles"]:
                ws.cell(row=row_idx, column=1).font = Font(bold=True)
        
        # Histogram data (binned distribution)
        ws.cell(row=3, column=4, value="Histogram Data")
        ws.cell(row=3, column=4).font = Font(bold=True, size=12)
        
        # Create histogram bins
        n_bins = min(20, int(np.sqrt(len(metric_data))))
        hist, bin_edges = np.histogram(metric_data, bins=n_bins)
        
        hist_df = pd.DataFrame({
            'Bin Start': bin_edges[:-1].round(2),
            'Bin End': bin_edges[1:].round(2),
            'Count': hist,
            'Percentage': (hist / hist.sum() * 100).round(2)
        })
        
        self._write_dataframe(ws, hist_df, start_row=5, start_col=4)
        
        # Add histogram chart
        num_bins = len(hist_df)
        if num_bins > 0:
            self._add_bar_chart(
                ws,
                data_range=(6, 5, 6, 5 + num_bins),  # Count column
                categories_range=(4, 5, 4, 5 + num_bins),  # Bin Start column
                title=f"Distribution of {self.metric}",
                position="I3",
                width=12,
                height=8
            )
        
        # Adjust column widths
        ws.column_dimensions['A'].width = 15
        ws.column_dimensions['B'].width = 15
    
    def _create_outliers_tab(self):
        """Create the Outliers tab with IQR and Z-score based detection."""
        tab_name = f"Outliers_{self.metric}"[:31]
        ws = self.wb.create_sheet(title=tab_name)
        
        # Title
        ws.cell(row=1, column=1, value=f"Outlier Analysis: {self.metric}")
        ws.cell(row=1, column=1).font = Font(bold=True, size=14)
        
        metric_data = self.df[self.metric].dropna()
        
        # IQR method
        Q1 = metric_data.quantile(0.25)
        Q3 = metric_data.quantile(0.75)
        IQR = Q3 - Q1
        iqr_lower = Q1 - 1.5 * IQR
        iqr_upper = Q3 + 1.5 * IQR
        
        iqr_outliers_mask = (self.df[self.metric] < iqr_lower) | (self.df[self.metric] > iqr_upper)
        iqr_outliers = self.df[iqr_outliers_mask]
        
        # Z-score method
        mean = metric_data.mean()
        std = metric_data.std()
        z_threshold = 3
        
        self.df['_zscore'] = np.abs((self.df[self.metric] - mean) / std) if std > 0 else 0
        zscore_outliers_mask = self.df['_zscore'] > z_threshold
        zscore_outliers = self.df[zscore_outliers_mask]
        
        # Summary statistics
        summary = [
            ("Outlier Detection Summary", ""),
            ("", ""),
            ("IQR Method", ""),
            ("Q1 (25th percentile)", round(Q1, 4)),
            ("Q3 (75th percentile)", round(Q3, 4)),
            ("IQR", round(IQR, 4)),
            ("Lower Bound (Q1 - 1.5*IQR)", round(iqr_lower, 4)),
            ("Upper Bound (Q3 + 1.5*IQR)", round(iqr_upper, 4)),
            ("Outliers Count (IQR)", len(iqr_outliers)),
            ("Outliers Percentage (IQR)", f"{round(len(iqr_outliers) / len(self.df) * 100, 2)}%"),
            ("", ""),
            ("Z-Score Method (threshold=3)", ""),
            ("Mean", round(mean, 4)),
            ("Std Dev", round(std, 4)),
            ("Outliers Count (Z-score)", len(zscore_outliers)),
            ("Outliers Percentage (Z-score)", f"{round(len(zscore_outliers) / len(self.df) * 100, 2)}%"),
        ]
        
        for row_idx, (label, value) in enumerate(summary, start=3):
            ws.cell(row=row_idx, column=1, value=label)
            ws.cell(row=row_idx, column=2, value=value)
            if label in ["Outlier Detection Summary", "IQR Method", "Z-Score Method (threshold=3)"]:
                ws.cell(row=row_idx, column=1).font = Font(bold=True, size=11)
        
        # Sample outliers (IQR method)
        ws.cell(row=22, column=1, value="Sample Outliers (IQR Method) - Up to 20 rows")
        ws.cell(row=22, column=1).font = Font(bold=True, size=12)
        
        if len(iqr_outliers) > 0:
            # Select columns to display
            display_cols = [self.date_column, self.metric] + self.dimensions[:3]
            display_cols = [c for c in display_cols if c in iqr_outliers.columns]
            
            sample_iqr = iqr_outliers[display_cols].sample(
                n=min(20, len(iqr_outliers)), 
                random_state=RANDOM_SEED
            ).sort_values(self.metric, ascending=False)
            
            end_row = self._write_dataframe(ws, sample_iqr, start_row=24)
        else:
            ws.cell(row=24, column=1, value="No outliers detected using IQR method")
            end_row = 25
        
        # Sample outliers (Z-score method)
        ws.cell(row=end_row + 2, column=1, value="Sample Outliers (Z-Score Method) - Up to 20 rows")
        ws.cell(row=end_row + 2, column=1).font = Font(bold=True, size=12)
        
        if len(zscore_outliers) > 0:
            display_cols = [self.date_column, self.metric, '_zscore'] + self.dimensions[:3]
            display_cols = [c for c in display_cols if c in zscore_outliers.columns]
            
            sample_zscore = zscore_outliers[display_cols].sample(
                n=min(20, len(zscore_outliers)), 
                random_state=RANDOM_SEED
            ).sort_values('_zscore', ascending=False)
            
            sample_zscore['_zscore'] = sample_zscore['_zscore'].round(2)
            sample_zscore = sample_zscore.rename(columns={'_zscore': 'Z-Score'})
            
            self._write_dataframe(ws, sample_zscore, start_row=end_row + 4)
        else:
            ws.cell(row=end_row + 4, column=1, value="No outliers detected using Z-score method")
        
        # Clean up temporary column
        if '_zscore' in self.df.columns:
            self.df.drop('_zscore', axis=1, inplace=True)
        
        # Adjust column widths
        ws.column_dimensions['A'].width = 35
        ws.column_dimensions['B'].width = 20
    
    def _generate_sql_file(self, table_name: str, where_clause: str = None) -> str:
        """
        Generate a .sql file with BigQuery SQL queries for all analyzed dimensions.
        
        Parameters:
        -----------
        table_name : str
            Full BigQuery table name (e.g., `project.dataset.table`)
        where_clause : str
            Optional WHERE clause conditions (without 'WHERE' keyword)
        
        Returns:
        --------
        str : Path to the generated SQL file
        """
        start_str = self.start_date.strftime('%Y-%m-%d')
        end_str = self.end_date.strftime('%Y-%m-%d')
        
        sql_lines = []
        sql_lines.append(f"-- ============================================================================")
        sql_lines.append(f"-- EDA SQL Queries for Metric: {self.metric}")
        sql_lines.append(f"-- Date Range: {start_str} to {end_str}")
        sql_lines.append(f"-- Generated: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
        sql_lines.append(f"-- ============================================================================")
        sql_lines.append("")
        
        # Use the original WHERE clause from config if provided, otherwise build date filter
        if where_clause:
            base_where = where_clause
        else:
            base_where = f"DATE({self.date_column}) >= '{start_str}' AND DATE({self.date_column}) <= '{end_str}'"
        
        # Generate SQL for each dimension
        all_dimensions = self.dimensions + self.temporal_dimensions
        
        for idx, dim in enumerate(all_dimensions, start=1):
            # Handle temporal dimensions (derived columns)
            if dim.startswith('_'):
                dim_display = dim.replace('_', '').title()
                if dim == '_weekday':
                    dim_expr = f"FORMAT_DATE('%A', {self.date_column})"
                elif dim == '_month':
                    dim_expr = f"FORMAT_DATE('%B', {self.date_column})"
                elif dim == '_hour':
                    dim_expr = f"EXTRACT(HOUR FROM {self.date_column})"
                else:
                    dim_expr = dim
            else:
                dim_display = dim
                dim_expr = dim
            
            sql_lines.append(f"-- ----------------------------------------------------------------------------")
            sql_lines.append(f"-- Query {idx}: Analysis by {dim_display}")
            sql_lines.append(f"-- ----------------------------------------------------------------------------")
            sql_lines.append(f"SELECT")
            sql_lines.append(f"    {dim_expr} AS {dim_display},")
            sql_lines.append(f"    AVG({self.metric}) AS mean_{self.metric},")
            sql_lines.append(f"    COUNT(*) * 100.0 / SUM(COUNT(*)) OVER() AS share_pct")
            sql_lines.append(f"FROM")
            sql_lines.append(f"    {table_name}")
            sql_lines.append(f"WHERE")
            sql_lines.append(f"    {base_where}")
            sql_lines.append(f"GROUP BY")
            sql_lines.append(f"    {dim_expr}")
            sql_lines.append(f"ORDER BY")
            sql_lines.append(f"    share_pct DESC;")
            sql_lines.append("")
        
        # Generate overall summary query
        sql_lines.append(f"-- ----------------------------------------------------------------------------")
        sql_lines.append(f"-- Query: Overall Summary Statistics")
        sql_lines.append(f"-- ----------------------------------------------------------------------------")
        sql_lines.append(f"SELECT")
        sql_lines.append(f"    COUNT(*) AS total_count,")
        sql_lines.append(f"    AVG({self.metric}) AS mean_{self.metric},")
        sql_lines.append(f"    STDDEV({self.metric}) AS stddev_{self.metric},")
        sql_lines.append(f"    MIN({self.metric}) AS min_{self.metric},")
        sql_lines.append(f"    MAX({self.metric}) AS max_{self.metric},")
        sql_lines.append(f"    APPROX_QUANTILES({self.metric}, 4)[OFFSET(1)] AS q1_{self.metric},")
        sql_lines.append(f"    APPROX_QUANTILES({self.metric}, 4)[OFFSET(2)] AS median_{self.metric},")
        sql_lines.append(f"    APPROX_QUANTILES({self.metric}, 4)[OFFSET(3)] AS q3_{self.metric}")
        sql_lines.append(f"FROM")
        sql_lines.append(f"    {table_name}")
        sql_lines.append(f"WHERE")
        sql_lines.append(f"    {base_where};")
        sql_lines.append("")
        
        # Write to file
        sql_filename = f"{self.metric}_eda_queries.sql"
        sql_filepath = os.path.join(self.output_dir, sql_filename)
        
        with open(sql_filepath, 'w') as f:
            f.write('\n'.join(sql_lines))
        
        return sql_filepath
    
    def run(self, table_name: str = None, where_clause: str = None) -> str:
        """
        Execute the EDA and generate the Excel workbook.
        
        Parameters:
        -----------
        table_name : str
            Optional BigQuery table name for SQL file generation
        where_clause : str
            Optional WHERE clause for SQL file generation
        
        Returns:
        --------
        str : Path to the generated Excel file
        """
        # Create all tabs
        self._create_summary_tab()
        
        # Dimension tabs
        for dim in self.dimensions:
            self._create_dimension_tab(dim, is_temporal=False)
        
        for dim in self.temporal_dimensions:
            self._create_dimension_tab(dim, is_temporal=True)
        
        # TimeSeries tab
        self._create_timeseries_tab()
        
        # Distributions tab
        self._create_distributions_tab()
        
        # Outliers tab
        self._create_outliers_tab()
        
        # Generate SQL file if table_name provided
        if table_name:
            sql_path = self._generate_sql_file(table_name, where_clause)
            print(f"SQL queries generated: {sql_path}")
        
        # Generate filename
        start_str = self.start_date.strftime('%Y-%m-%d')
        end_str = self.end_date.strftime('%Y-%m-%d')
        filename = f"EDA_{self.metric}_{start_str}_to_{end_str}.xlsx"
        filepath = os.path.join(self.output_dir, filename)
        
        # Save workbook
        self.wb.save(filepath)
        
        return filepath


# =============================================================================
# Data Loading Utilities
# =============================================================================

def load_from_bigquery(project_id: str, query: str) -> pd.DataFrame:
    """
    Load data from Google BigQuery.
    
    Parameters:
    -----------
    project_id : str
        GCP project ID
    query : str
        SQL query to execute
    
    Returns:
    --------
    pd.DataFrame : Query results
    
    Example:
    --------
    >>> query = '''
    ...     SELECT *
    ...     FROM `project.dataset.table`
    ...     WHERE date BETWEEN '2024-01-01' AND '2024-12-31'
    ... '''
    >>> df = load_from_bigquery('my-project', query)
    """
    try:
        df = pd.read_gbq(query, project_id=project_id)
        return df
    except Exception as e:
        raise RuntimeError(f"Failed to load from BigQuery: {e}")


def load_from_csv(filepath: str, **kwargs) -> pd.DataFrame:
    """
    Load data from a CSV file.
    
    Parameters:
    -----------
    filepath : str
        Path to the CSV file
    **kwargs : dict
        Additional arguments passed to pd.read_csv
    
    Returns:
    --------
    pd.DataFrame : Loaded data
    """
    return pd.read_csv(filepath, **kwargs)


# =============================================================================
# Configuration Loader
# =============================================================================

def load_config(config_path: str) -> Dict[str, Any]:
    """
    Load EDA configuration from a YAML file.
    
    Parameters:
    -----------
    config_path : str
        Path to the YAML configuration file
    
    Returns:
    --------
    Dict[str, Any] : Configuration dictionary
    """
    with open(config_path, 'r') as f:
        config = yaml.safe_load(f)
    return config


def load_data_from_config(config: Dict[str, Any]) -> pd.DataFrame:
    """
    Load data based on configuration settings.
    
    Parameters:
    -----------
    config : Dict[str, Any]
        Configuration dictionary from YAML file
    
    Returns:
    --------
    pd.DataFrame : Loaded data
    """
    data_source = config.get('data_source', {})
    source_type = data_source.get('type', 'bigquery')
    
    if source_type == 'csv':
        csv_config = data_source.get('csv', {})
        filepath = csv_config.get('filepath')
        if not filepath:
            raise ValueError("CSV filepath not specified in config")
        
        return pd.read_csv(
            filepath,
            encoding=csv_config.get('encoding', 'utf-8'),
            sep=csv_config.get('separator', ',')
        )
    
    elif source_type == 'bigquery':
        # Support both nested (data_source.bigquery) and top-level (bigquery) config
        bq_config = data_source.get('bigquery') or config.get('bigquery', {})
        project_id = bq_config.get('project_id')
        query = bq_config.get('query')
        
        if not project_id:
            raise ValueError("BigQuery project_id not specified in config")
        if not query:
            raise ValueError("BigQuery query not specified in config")
        
        return load_from_bigquery(project_id, query)
    
    elif source_type == 'dataframe':
        raise ValueError("For 'dataframe' source type, pass DataFrame directly to run_from_config()")
    
    else:
        raise ValueError(f"Unknown data source type: {source_type}")


def run_from_config(config_path: str, df: Optional[pd.DataFrame] = None) -> str:
    """
    Run EDA analysis using a YAML configuration file.
    
    Parameters:
    -----------
    config_path : str
        Path to the YAML configuration file
    df : pd.DataFrame, optional
        DataFrame to use (required if data_source.type is 'dataframe')
    
    Returns:
    --------
    str : Path to the generated Excel file
    
    Example:
    --------
    >>> filepath = run_from_config('eda_config.yaml')
    >>> print(f"Report saved to: {filepath}")
    """
    # Load configuration
    config = load_config(config_path)
    
    # Load data
    data_source = config.get('data_source', {})
    if data_source.get('type') == 'dataframe':
        if df is None:
            raise ValueError("DataFrame must be provided when data_source.type is 'dataframe'")
    else:
        df = load_data_from_config(config)
    
    # Extract configuration values
    metric_config = config.get('metric', {})
    date_config = config.get('date', {})
    dimensions_config = config.get('dimensions', {})
    analysis_config = config.get('analysis', {})
    output_config = config.get('output', {})
    advanced_config = config.get('advanced', {})
    llm_config = config.get('llm', {})
    
    # Set random seed
    seed = advanced_config.get('random_seed', 42)
    np.random.seed(seed)
    global RANDOM_SEED
    RANDOM_SEED = seed
    
    # Determine dimensions
    dimensions = None
    if not dimensions_config.get('auto_detect', True):
        dimensions = dimensions_config.get('columns')
    elif 'columns' in dimensions_config and dimensions_config['columns']:
        dimensions = dimensions_config['columns']
    
    # LLM settings (Ollama - local LLM)
    use_llm = llm_config.get('enabled', False)
    llm_model = llm_config.get('model', 'llama3.2')
    llm_base_url = llm_config.get('base_url', 'http://localhost:11434')
    
    # Initialize EDA Agent
    agent = EDAAgent(
        df=df,
        metric=metric_config.get('column'),
        date_column=date_config.get('column'),
        start_date=date_config.get('start_date'),
        end_date=date_config.get('end_date'),
        dimensions=dimensions,
        temporal_grain=date_config.get('temporal_grain', 'daily'),
        output_dir=output_config.get('directory', '.'),
        max_categorical_dims=dimensions_config.get('max_categorical', 6),
        max_temporal_dims=dimensions_config.get('max_temporal', 3),
        cardinality_threshold=dimensions_config.get('cardinality_threshold', 50),
        top_n=analysis_config.get('top_n', 10),
        decompose_timeseries=analysis_config.get('decompose_timeseries', False),
        use_llm_dimensions=use_llm,
        llm_provider='ollama',
        llm_model=llm_model,
        llm_api_key=None,
        llm_base_url=llm_base_url,
        metric_description=metric_config.get('description')
    )
    
    # Extract table name and where clause for SQL generation (BigQuery only)
    table_name = None
    where_clause = None
    if data_source.get('type', 'bigquery') == 'bigquery':
        # Support both nested and top-level bigquery config
        bq_config = data_source.get('bigquery') or config.get('bigquery', {})
        query = bq_config.get('query', '')
        
        # Extract table name from query (look for FROM clause)
        import re
        table_match = re.search(r'FROM\s+`?([^`\s]+)`?', query, re.IGNORECASE)
        if table_match:
            table_name = f"`{table_match.group(1)}`"
        
        # Extract WHERE clause conditions (excluding date filters we add)
        where_match = re.search(r'WHERE\s+(.+?)(?:GROUP BY|ORDER BY|LIMIT|$)', query, re.IGNORECASE | re.DOTALL)
        if where_match:
            where_clause = where_match.group(1).strip()
            # Remove trailing semicolons or whitespace
            where_clause = re.sub(r'[;\s]+$', '', where_clause)
    
    # Run and return filepath
    return agent.run(table_name=table_name, where_clause=where_clause)


# =============================================================================
# Example Usage
# =============================================================================

def create_sample_data() -> pd.DataFrame:
    """Create sample data for demonstration."""
    np.random.seed(RANDOM_SEED)
    
    n_rows = 10000
    
    # Generate dates
    dates = pd.date_range(start='2024-01-01', end='2024-12-31', periods=n_rows)
    
    # Generate categorical dimensions
    categories = ['Electronics', 'Clothing', 'Food', 'Home', 'Sports']
    regions = ['North', 'South', 'East', 'West']
    channels = ['Online', 'Store', 'Mobile']
    
    # Generate data
    df = pd.DataFrame({
        'transaction_date': dates,
        'revenue': np.random.exponential(scale=100, size=n_rows) + np.random.normal(50, 20, n_rows),
        'category': np.random.choice(categories, size=n_rows),
        'region': np.random.choice(regions, size=n_rows),
        'channel': np.random.choice(channels, size=n_rows),
        'customer_segment': np.random.choice(['Premium', 'Standard', 'Basic'], size=n_rows, p=[0.2, 0.5, 0.3]),
        'quantity': np.random.randint(1, 10, size=n_rows)
    })
    
    # Add some outliers
    outlier_indices = np.random.choice(n_rows, size=50, replace=False)
    df.loc[outlier_indices, 'revenue'] = df.loc[outlier_indices, 'revenue'] * 10
    
    # Add some missing values
    missing_indices = np.random.choice(n_rows, size=100, replace=False)
    df.loc[missing_indices, 'revenue'] = np.nan
    
    return df


if __name__ == "__main__":
    import argparse
    
    parser = argparse.ArgumentParser(description='EDA-Agent: Automated EDA Workbook Generator')
    parser.add_argument(
        '-c', '--config',
        type=str,
        help='Path to YAML configuration file'
    )
    parser.add_argument(
        '--demo',
        action='store_true',
        help='Run with sample data for demonstration'
    )
    
    args = parser.parse_args()
    
    if args.config:
        # Run from config file
        print(f"Loading configuration from: {args.config}")
        filepath = run_from_config(args.config)
        print(f"\nEDA Report generated: {filepath}")
    
    elif args.demo:
        # Run demo with sample data
        print("Creating sample data...")
        df = create_sample_data()
        
        print("Initializing EDA Agent...")
        agent = EDAAgent(
            df=df,
            metric='revenue',
            date_column='transaction_date',
            start_date='2024-01-01',
            end_date='2024-12-31',
            temporal_grain='monthly',
            output_dir='.',
            decompose_timeseries=True
        )
        
        print("Running EDA...")
        filepath = agent.run()
        print(f"\nEDA Report generated: {filepath}")
    
    else:
        print("EDA-Agent: Automated EDA Workbook Generator")
        print("\nUsage:")
        print("  python eda_agent.py --config eda_config.yaml  # Run from config file")
        print("  python eda_agent.py --demo                    # Run demo with sample data")
        print("\nFor programmatic usage:")
        print("  from eda_agent import run_from_config")
        print("  filepath = run_from_config('eda_config.yaml')")
