import pandas as pd
import openpyxl
from openpyxl.chart import BarChart, PieChart, Reference
from openpyxl.utils.dataframe import dataframe_to_rows


def create_dynamic_dashboard(input_file, output_file):
    # Load data
    df = pd.read_csv(input_file)

    # Fix missing values properly
    for col in df.columns:
        if df[col].dtype in ['int64', 'float64']:
            df[col].fillna(0, inplace=True)
        else:
            df[col].fillna("Unknown", inplace=True)

    # Create workbook
    wb = openpyxl.Workbook()
    ws_data = wb.active
    ws_data.title = "Raw Data"

    # Write raw data
    for r in dataframe_to_rows(df, index=False, header=True):
        ws_data.append(r)

    # Summary Sheet
    ws_summary = wb.create_sheet("Summary")
    ws_summary.append(['Column', 'Metric', 'Value'])

    for col in df.columns:
        if df[col].dtype in ['int64', 'float64']:
            ws_summary.append([col, 'Mean', df[col].mean()])
            ws_summary.append([col, 'Min', df[col].min()])
            ws_summary.append([col, 'Max', df[col].max()])
        else:
            ws_summary.append([col, 'Unique Count', df[col].nunique()])
            ws_summary.append([col, 'Most Common', df[col].mode()[0]])

    # Charts Sheet
    ws_charts = wb.create_sheet("Charts")

    row_offset = 2

    for col in df.columns:
        # Categorical → Pie Chart
        if df[col].dtype == 'object' and df[col].nunique() <= 10:
            value_counts = df[col].value_counts()

            ws_charts.append([col, 'Count'])
            for category, count in value_counts.items():
                ws_charts.append([category, count])

            pie = PieChart()
            data = Reference(ws_charts, min_col=2, min_row=row_offset, max_row=row_offset + len(value_counts))
            categories = Reference(ws_charts, min_col=1, min_row=row_offset, max_row=row_offset + len(value_counts))

            pie.add_data(data, titles_from_data=True)
            pie.set_categories(categories)
            pie.title = f"{col} Distribution"

            ws_charts.add_chart(pie, f"D{row_offset}")
            row_offset += len(value_counts) + 5

        # Numeric → Bar Chart
        elif df[col].dtype in ['int64', 'float64']:
            ws_charts.append([col, col])

            for val in df[col].head(10):
                ws_charts.append(['', val])

            bar = BarChart()
            data = Reference(ws_charts, min_col=2, min_row=row_offset, max_row=row_offset + 10)

            bar.add_data(data, titles_from_data=True)
            bar.title = f"{col} Values"

            ws_charts.add_chart(bar, f"D{row_offset}")
            row_offset += 15

    # Add filter
    ws_data.auto_filter.ref = ws_data.dimensions

    # Save file
    wb.save(output_file)
    print(f"✅ Dashboard generated: {output_file}")