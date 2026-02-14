#!/usr/bin/env python3
"""Generate objectives.xlsx with MECE objective tabs."""

from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side

def create_objectives_excel():
    wb = Workbook()
    
    # Styles
    header_font = Font(bold=True, size=12)
    subheader_font = Font(bold=True)
    header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
    white_font = Font(bold=True, color="FFFFFF")
    border = Border(
        left=Side(style="thin"),
        right=Side(style="thin"),
        top=Side(style="thin"),
        bottom=Side(style="thin")
    )
    
    # Tab 1: Detect
    ws_detect = wb.active
    ws_detect.title = "Detect"
    
    detect_data = [
        ["Objective", "Detect statistical outliers for a specified numeric metric in a given BigQuery table"],
        ["", ""],
        ["Output/Indicator", "Description"],
        ["outliers.csv", "CSV file listing all detected outlier rows"],
        ["outlier_type column", "Labels each outlier as OUTLIER_HIGH or OUTLIER_LOW"],
        ["deviation column", "Numeric distance from threshold boundary"],
        ["thresholds.lower", "Computed lower bound for normal range"],
        ["thresholds.upper", "Computed upper bound for normal range"],
        ["Query 8-10 in queries.sql", "SQL to extract candidate outlier rows using IQR/Z-score/MAD methods"],
    ]
    
    for row in detect_data:
        ws_detect.append(row)
    
    ws_detect["A1"].font = header_font
    ws_detect["A3"].font = white_font
    ws_detect["A3"].fill = header_fill
    ws_detect["B3"].font = white_font
    ws_detect["B3"].fill = header_fill
    ws_detect.column_dimensions["A"].width = 30
    ws_detect.column_dimensions["B"].width = 70
    
    # Tab 2: Quantify
    ws_quantify = wb.create_sheet("Quantify")
    
    quantify_data = [
        ["Objective", "Quantify anomaly impact by calculating the share of outliers relative to total record count"],
        ["", ""],
        ["Output/Indicator", "Description"],
        ["outlier_count", "Total number of outliers detected"],
        ["outlier_share", "Fraction of non-null records flagged (0.0-1.0)"],
        ["high_outlier_share", "Fraction flagged as unusually high"],
        ["low_outlier_share", "Fraction flagged as unusually low"],
        ["high_count / low_count", "Absolute counts by direction"],
        ["Query 11 in queries.sql", "SELECT COUNTIF(...) as low_count, COUNTIF(...) as high_count..."],
        ["", ""],
        ["Interpretation Guidance", ""],
        [">5% outlier_share", "Investigate data quality or distribution assumptions"],
        [">10% outlier_share", "Likely data quality issue or wrong detection method"],
        ["Asymmetric high/low", "May indicate systematic bias or truncation"],
    ]
    
    for row in quantify_data:
        ws_quantify.append(row)
    
    ws_quantify["A1"].font = header_font
    ws_quantify["A3"].font = white_font
    ws_quantify["A3"].fill = header_fill
    ws_quantify["B3"].font = white_font
    ws_quantify["B3"].fill = header_fill
    ws_quantify["A11"].font = subheader_font
    ws_quantify.column_dimensions["A"].width = 30
    ws_quantify.column_dimensions["B"].width = 70
    
    # Tab 3: Deterministic
    ws_deterministic = wb.create_sheet("Deterministic")
    
    deterministic_data = [
        ["Objective", "Ensure assessment is objective, deterministic, and reproducible for identical inputs"],
        ["", ""],
        ["Output/Indicator", "Description"],
        ["RANDOM_SEED = 42", "Fixed seed for any random operations"],
        ["timestamp in summary.json", "ISO-8601 timestamp for audit trail"],
        ["Config echo in summary.json", "Full config recorded for reproducibility"],
        ["No sampling", "All rows processed; no random sampling"],
        ["Fixed threshold formulas", "IQR: Q1-1.5*IQR, Q3+1.5*IQR"],
        ["", "Z-score: mean +/- 3*stddev"],
        ["", "MAD: median +/- 3*1.4826*MAD"],
        ["", ""],
        ["Reproducibility Guarantee", "Same config + same table snapshot = identical outputs"],
    ]
    
    for row in deterministic_data:
        ws_deterministic.append(row)
    
    ws_deterministic["A1"].font = header_font
    ws_deterministic["A3"].font = white_font
    ws_deterministic["A3"].fill = header_fill
    ws_deterministic["B3"].font = white_font
    ws_deterministic["B3"].fill = header_fill
    ws_deterministic["A12"].font = subheader_font
    ws_deterministic.column_dimensions["A"].width = 30
    ws_deterministic.column_dimensions["B"].width = 70
    
    # Tab 4: SelfService
    ws_selfservice = wb.create_sheet("SelfService")
    
    selfservice_data = [
        ["Objective", "Enable self-service validation using only a table name and metric (provided in YAML)"],
        ["", ""],
        ["Output/Indicator", "Description"],
        ["Single YAML config", "Only requires gcp_project, dataset, table, metric_column"],
        ["CLI invocation", "python agent.py --config config.yaml"],
        ["Auto-validation", "Table/column existence checked automatically"],
        ["Auto PK detection", "Identifies ID columns for row-level output"],
        ["Default method", "IQR used if detection_method omitted"],
        ["README.md", "Full usage documentation included"],
        ["config.yaml template", "Sample input file with all parameters documented"],
        ["", ""],
        ["Minimal User Input", ""],
        ["Required", "gcp_project, dataset, table, metric_column"],
        ["Optional", "credentials_path, detection_method, output_path"],
    ]
    
    for row in selfservice_data:
        ws_selfservice.append(row)
    
    ws_selfservice["A1"].font = header_font
    ws_selfservice["A3"].font = white_font
    ws_selfservice["A3"].fill = header_fill
    ws_selfservice["B3"].font = white_font
    ws_selfservice["B3"].fill = header_fill
    ws_selfservice["A12"].font = subheader_font
    ws_selfservice.column_dimensions["A"].width = 30
    ws_selfservice.column_dimensions["B"].width = 70
    
    # Tab 5: Actionable
    ws_actionable = wb.create_sheet("Actionable")
    
    actionable_data = [
        ["Objective", "Produce clear, actionable data-quality signals that downstream systems or humans can consume"],
        ["", ""],
        ["Output/Indicator", "Description"],
        ["summary.json", "Machine-readable JSON for pipeline integration"],
        ["outliers.csv", "Human-readable CSV for manual review"],
        ["{metric}.xlsx", "Comprehensive Excel report for business users"],
        ["status field", "Clear success/error/insufficient_data states"],
        ["message field", "Human-readable explanation of any issues"],
        ["Exit codes", "0=success, 1=error for CI/CD integration"],
        ["Threshold interpretation", "README explains what outlier_share values mean"],
        ["", ""],
        ["Output Formats", ""],
        ["JSON", "For automated pipelines and APIs"],
        ["CSV", "For data analysts and spreadsheet tools"],
        ["Excel", "For business stakeholders with formatted sheets"],
    ]
    
    for row in actionable_data:
        ws_actionable.append(row)
    
    ws_actionable["A1"].font = header_font
    ws_actionable["A3"].font = white_font
    ws_actionable["A3"].fill = header_fill
    ws_actionable["B3"].font = white_font
    ws_actionable["B3"].fill = header_fill
    ws_actionable["A12"].font = subheader_font
    ws_actionable.column_dimensions["A"].width = 30
    ws_actionable.column_dimensions["B"].width = 70
    
    # Save
    wb.save("objectives.xlsx")
    print("Created objectives.xlsx with tabs: Detect, Quantify, Deterministic, SelfService, Actionable")


if __name__ == "__main__":
    create_objectives_excel()
