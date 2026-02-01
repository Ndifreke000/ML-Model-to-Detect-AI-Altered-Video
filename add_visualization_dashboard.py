#!/usr/bin/env python3
"""
Add visualization dashboard to the enhanced model
"""

from openpyxl import load_workbook
from openpyxl.chart import BarChart, LineChart, PieChart, Reference
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

def add_dashboard(filename):
    """Add a visualization dashboard sheet"""
    
    print(f"Adding visualization dashboard to {filename}...")
    
    wb = load_workbook(filename)
    
    # Create dashboard sheet
    ws_dash = wb.create_sheet("Dashboard & Charts", 0)  # Insert as first sheet
    
    # Styles
    title_font = Font(bold=True, size=16, color="FFFFFF")
    title_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
    header_font = Font(bold=True, size=12)
    currency_format = '"₦"#,##0'
    
    # Title
    ws_dash['A1'] = "COST-BENEFIT ANALYSIS DASHBOARD"
    ws_dash['A1'].font = title_font
    ws_dash['A1'].fill = title_fill
    ws_dash.merge_cells('A1:H1')
    ws_dash['A1'].alignment = Alignment(horizontal='center', vertical='center')
    ws_dash.row_dimensions[1].height = 30
    
    # Key Metrics Summary (pulling from Analysis sheet)
    ws_dash['A3'] = "KEY METRICS SUMMARY"
    ws_dash['A3'].font = Font(bold=True, size=14)
    ws_dash.merge_cells('A3:D3')
    
    metrics_data = [
        ["Metric", "Value"],
        ["Total 5-Year Legacy Costs", "='Analysis & Summary'!B12"],
        ["Total 5-Year Digital Costs", "='Analysis & Summary'!B13"],
        ["Total 5-Year Benefits", "='Analysis & Summary'!B14"],
        ["Total Net Savings", "='Analysis & Summary'!B15"],
        ["ROI Percentage", "='Analysis & Summary'!B16"],
        ["Annual Cost Reduction", "='Analysis & Summary'!B17"],
    ]
    
    row = 4
    for metric in metrics_data:
        ws_dash[f'A{row}'] = metric[0]
        ws_dash[f'B{row}'] = metric[1]
        if row > 4:
            ws_dash[f'A{row}'].font = Font(bold=True)
            if row < 11:
                ws_dash[f'B{row}'].number_format = currency_format
            else:
                ws_dash[f'B{row}'].number_format = '0.00"%"'
        else:
            ws_dash[f'A{row}'].font = header_font
            ws_dash[f'B{row}'].font = header_font
        row += 1
    
    # Chart 1: Legacy vs Digital Costs (Bar Chart)
    ws_dash['A13'] = "CHART 1: Legacy vs Digital Costs Comparison"
    ws_dash['A13'].font = Font(bold=True, size=12)
    
    # Data for chart
    ws_dash['A15'] = "Cost Type"
    ws_dash['B15'] = "Annual Cost"
    ws_dash['A16'] = "Legacy System"
    ws_dash['B16'] = "='Enhanced Cost Input'!C40"  # Grand total legacy
    ws_dash['A17'] = "Digital/Cloud"
    ws_dash['B17'] = "='Enhanced Cost Input'!D40"  # Grand total digital
    
    # Create bar chart
    chart1 = BarChart()
    chart1.type = "col"
    chart1.title = "Legacy vs Digital Annual Costs"
    chart1.y_axis.title = "Cost (₦)"
    chart1.x_axis.title = "System Type"
    
    data1 = Reference(ws_dash, min_col=2, min_row=15, max_row=17)
    cats1 = Reference(ws_dash, min_col=1, min_row=16, max_row=17)
    chart1.add_data(data1, titles_from_data=True)
    chart1.set_categories(cats1)
    chart1.height = 10
    chart1.width = 15
    
    ws_dash.add_chart(chart1, "D13")
    
    # Chart 2: 5-Year Cumulative Savings (Line Chart)
    ws_dash['A30'] = "CHART 2: 5-Year Cumulative Savings"
    ws_dash['A30'].font = Font(bold=True, size=12)
    
    # Data for cumulative savings chart
    ws_dash['A32'] = "Year"
    ws_dash['B32'] = "Cumulative Savings"
    
    years = ["Year 0", "Year 1", "Year 2", "Year 3", "Year 4", "Year 5"]
    for i, year in enumerate(years):
        ws_dash[f'A{33+i}'] = year
        ws_dash[f'B{33+i}'] = f"='Analysis & Summary'!{chr(66+i)}8"  # B8 to G8
    
    # Create line chart
    chart2 = LineChart()
    chart2.title = "Cumulative Savings Over Time"
    chart2.y_axis.title = "Cumulative Savings (₦)"
    chart2.x_axis.title = "Year"
    
    data2 = Reference(ws_dash, min_col=2, min_row=32, max_row=38)
    cats2 = Reference(ws_dash, min_col=1, min_row=33, max_row=38)
    chart2.add_data(data2, titles_from_data=True)
    chart2.set_categories(cats2)
    chart2.height = 10
    chart2.width = 15
    
    ws_dash.add_chart(chart2, "D30")
    
    # Chart 3: Cost Breakdown by Category (Pie Chart)
    ws_dash['A47'] = "CHART 3: Legacy Cost Breakdown by Category"
    ws_dash['A47'].font = Font(bold=True, size=12)
    
    # Data for pie chart
    ws_dash['A49'] = "Category"
    ws_dash['B49'] = "Cost"
    
    categories = [
        ["IT Running Costs", "='Enhanced Cost Input'!C11"],
        ["Professional Services", "='Enhanced Cost Input'!C18"],
        ["People Costs", "='Enhanced Cost Input'!C24"],
        ["Operational Costs", "='Enhanced Cost Input'!C31"],
        ["Hidden Costs", "='Enhanced Cost Input'!C38"],
    ]
    
    row = 50
    for cat in categories:
        ws_dash[f'A{row}'] = cat[0]
        ws_dash[f'B{row}'] = cat[1]
        ws_dash[f'B{row}'].number_format = currency_format
        row += 1
    
    # Create pie chart
    chart3 = PieChart()
    chart3.title = "Legacy System Cost Distribution"
    
    data3 = Reference(ws_dash, min_col=2, min_row=49, max_row=54)
    cats3 = Reference(ws_dash, min_col=1, min_row=50, max_row=54)
    chart3.add_data(data3, titles_from_data=True)
    chart3.set_categories(cats3)
    chart3.height = 12
    chart3.width = 15
    
    ws_dash.add_chart(chart3, "D47")
    
    # Chart 4: Benefits Breakdown (Bar Chart)
    ws_dash['A65'] = "CHART 4: Top Benefits (Annual Value)"
    ws_dash['A65'].font = Font(bold=True, size=12)
    
    # Data for benefits chart (top 8 benefits)
    ws_dash['A67'] = "Benefit"
    ws_dash['B67'] = "Annual Value"
    
    benefits = [
        ["Increased Productivity", "='Enhanced Benefits'!B3"],
        ["Reduced Manual Work", "='Enhanced Benefits'!B12"],
        ["Eliminated Generator", "='Enhanced Benefits'!B6"],
        ["Reduced Downtime", "='Enhanced Benefits'!B2"],
        ["Remote Work", "='Enhanced Benefits'!B11"],
        ["Lower Maintenance", "='Enhanced Benefits'!B4"],
        ["Faster Deployment", "='Enhanced Benefits'!B9"],
        ["Energy Savings", "='Enhanced Benefits'!B5"],
    ]
    
    row = 68
    for benefit in benefits:
        ws_dash[f'A{row}'] = benefit[0]
        ws_dash[f'B{row}'] = benefit[1]
        ws_dash[f'B{row}'].number_format = currency_format
        row += 1
    
    # Create bar chart
    chart4 = BarChart()
    chart4.type = "bar"
    chart4.title = "Top 8 Benefits by Value"
    chart4.y_axis.title = "Benefit"
    chart4.x_axis.title = "Annual Value (₦)"
    
    data4 = Reference(ws_dash, min_col=2, min_row=67, max_row=75)
    cats4 = Reference(ws_dash, min_col=1, min_row=68, max_row=75)
    chart4.add_data(data4, titles_from_data=True)
    chart4.set_categories(cats4)
    chart4.height = 12
    chart4.width = 15
    
    ws_dash.add_chart(chart4, "D65")
    
    # Column widths
    ws_dash.column_dimensions['A'].width = 35
    ws_dash.column_dimensions['B'].width = 20
    
    # Save
    wb.save(filename)
    print(f"  ✓ Dashboard added with 4 charts!")

def main():
    """Add dashboard to both files"""
    
    print("=" * 80)
    print("ADDING VISUALIZATION DASHBOARD")
    print("=" * 80)
    
    files = [
        "Enhanced_Cost_Benefit_Analysis_Naira.xlsx",
        "Enhanced_Cost_Benefit_Analysis_Naira_WITH_SAMPLES.xlsx"
    ]
    
    for file in files:
        print(f"\nProcessing: {file}")
        add_dashboard(file)
    
    print("\n" + "=" * 80)
    print("✓ VISUALIZATION DASHBOARDS ADDED!")
    print("=" * 80)
    print("\nDashboard includes:")
    print("  1. Key Metrics Summary table")
    print("  2. Legacy vs Digital Costs comparison (Bar Chart)")
    print("  3. 5-Year Cumulative Savings trend (Line Chart)")
    print("  4. Legacy Cost Breakdown by Category (Pie Chart)")
    print("  5. Top 8 Benefits by Value (Bar Chart)")

if __name__ == "__main__":
    main()
