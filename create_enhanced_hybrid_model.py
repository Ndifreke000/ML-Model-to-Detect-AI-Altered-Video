#!/usr/bin/env python3
"""
Enhanced Hybrid Cost-Benefit Analysis Model
Combines ACE Template's granular categories with Cost-Benefit ROI analysis
"""

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

def create_enhanced_model():
    """Create the ultimate hybrid model"""
    
    print("=" * 80)
    print("CREATING ENHANCED HYBRID COST-BENEFIT ANALYSIS MODEL")
    print("=" * 80)
    
    wb = Workbook()
    if 'Sheet' in wb.sheetnames:
        wb.remove(wb['Sheet'])
    
    # Define styles
    header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
    header_font = Font(bold=True, color="FFFFFF", size=12)
    
    section_fill = PatternFill(start_color="44546A", end_color="44546A", fill_type="solid")
    section_font = Font(bold=True, color="FFFFFF", size=11)
    
    cost_fill = PatternFill(start_color="FFE6E6", end_color="FFE6E6", fill_type="solid")
    benefit_fill = PatternFill(start_color="E6FFE6", end_color="E6FFE6", fill_type="solid")
    total_fill = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
    hidden_fill = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
    
    bold_font = Font(bold=True)
    currency_format = '"₦"#,##0.00'
    percent_format = '0.00"%"'
    
    thin_border = Border(
        left=Side(style='thin'),
        right=Side(style='thin'),
        top=Side(style='thin'),
        bottom=Side(style='thin')
    )
    
    # ==================== SHEET 1: ENHANCED COST INPUT ====================
    print("\nCreating Sheet 1: Enhanced Cost Input...")
    ws1 = wb.create_sheet("Enhanced Cost Input", 0)
    
    # Headers
    headers1 = ["Cost Category", "Sub-Category", "Legacy System Cost (Annual)", 
                "New Digital/Cloud Cost (Annual)", "Implementation Cost (One-time)", "Notes"]
    ws1.append(headers1)
    
    # Format header row
    for cell in ws1[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    
    current_row = 2
    
    # SECTION 1: IT RUNNING COSTS
    ws1.append(["IT RUNNING COSTS", "", "", "", "", ""])
    ws1[f'A{current_row}'].fill = section_fill
    ws1[f'A{current_row}'].font = section_font
    for col in ['B', 'C', 'D', 'E', 'F']:
        ws1[f'{col}{current_row}'].fill = section_fill
    current_row += 1
    
    it_running_costs = [
        ["", "Software as a Service (SaaS)", 0, 0, 0, "Cloud subscriptions, SaaS tools"],
        ["", "Software Licenses (On-premise)", 0, 0, 0, "Traditional software licenses"],
        ["", "Hosting Services", 0, 0, 0, "Web hosting, application hosting"],
        ["", "Cloud Spend (Azure/AWS/GCP)", 0, 0, 0, "Cloud infrastructure costs"],
        ["", "Support & Maintenance", 0, 0, 0, "Vendor support contracts"],
        ["", "Data Centre Costs", 0, 0, 0, "Physical data center expenses"],
        ["", "Hardware (Servers, Storage)", 0, 0, 0, "Physical hardware costs"],
        ["", "Network Infrastructure", 0, 0, 0, "Routers, switches, firewalls"],
    ]
    
    it_start_row = current_row
    for item in it_running_costs:
        ws1.append(item)
        current_row += 1
    it_end_row = current_row - 1
    
    # IT Running Costs Total
    ws1.append(["IT Running Costs TOTAL", "", 
                f"=SUM(C{it_start_row}:C{it_end_row})",
                f"=SUM(D{it_start_row}:D{it_end_row})",
                f"=SUM(E{it_start_row}:E{it_end_row})", "Auto-calculated"])
    ws1[f'A{current_row}'].font = bold_font
    ws1[f'A{current_row}'].fill = total_fill
    for col in ['B', 'C', 'D', 'E']:
        ws1[f'{col}{current_row}'].fill = total_fill
        ws1[f'{col}{current_row}'].font = bold_font
    current_row += 1
    
    # SECTION 2: PROFESSIONAL SERVICES
    ws1.append(["PROFESSIONAL SERVICES", "", "", "", "", ""])
    ws1[f'A{current_row}'].fill = section_fill
    ws1[f'A{current_row}'].font = section_font
    for col in ['B', 'C', 'D', 'E', 'F']:
        ws1[f'{col}{current_row}'].fill = section_fill
    current_row += 1
    
    prof_services = [
        ["", "Contractors/Consultants", 0, 0, 0, "External contractors"],
        ["", "Managed Services", 0, 0, 0, "Outsourced IT services"],
        ["", "Implementation Partners", 0, 0, 0, "System integrators"],
        ["", "Training & Certification", 0, 0, 0, "Staff training costs"],
    ]
    
    prof_start_row = current_row
    for item in prof_services:
        ws1.append(item)
        current_row += 1
    prof_end_row = current_row - 1
    
    # Professional Services Total
    ws1.append(["Professional Services TOTAL", "",
                f"=SUM(C{prof_start_row}:C{prof_end_row})",
                f"=SUM(D{prof_start_row}:D{prof_end_row})",
                f"=SUM(E{prof_start_row}:E{prof_end_row})", "Auto-calculated"])
    ws1[f'A{current_row}'].font = bold_font
    ws1[f'A{current_row}'].fill = total_fill
    for col in ['B', 'C', 'D', 'E']:
        ws1[f'{col}{current_row}'].fill = total_fill
        ws1[f'{col}{current_row}'].font = bold_font
    current_row += 1
    
    # SECTION 3: PEOPLE COSTS (FTE)
    ws1.append(["PEOPLE COSTS (FTE)", "", "", "", "", ""])
    ws1[f'A{current_row}'].fill = section_fill
    ws1[f'A{current_row}'].font = section_font
    for col in ['B', 'C', 'D', 'E', 'F']:
        ws1[f'{col}{current_row}'].fill = section_fill
    current_row += 1
    
    people_costs = [
        ["", "IT Staff Salaries", 0, 0, 0, "Full-time IT staff"],
        ["", "Business Staff Time", 0, 0, 0, "Business users' time on IT"],
        ["", "Help Desk Support Staff", 0, 0, 0, "Support team salaries"],
        ["", "Development Team", 0, 0, 0, "Developers, testers"],
    ]
    
    people_start_row = current_row
    for item in people_costs:
        ws1.append(item)
        current_row += 1
    people_end_row = current_row - 1
    
    # People Costs Total
    ws1.append(["People Costs TOTAL", "",
                f"=SUM(C{people_start_row}:C{people_end_row})",
                f"=SUM(D{people_start_row}:D{people_end_row})",
                f"=SUM(E{people_start_row}:E{people_end_row})", "Auto-calculated"])
    ws1[f'A{current_row}'].font = bold_font
    ws1[f'A{current_row}'].fill = total_fill
    for col in ['B', 'C', 'D', 'E']:
        ws1[f'{col}{current_row}'].fill = total_fill
        ws1[f'{col}{current_row}'].font = bold_font
    current_row += 1
    
    # SECTION 4: OPERATIONAL COSTS
    ws1.append(["OPERATIONAL COSTS", "", "", "", "", ""])
    ws1[f'A{current_row}'].fill = section_fill
    ws1[f'A{current_row}'].font = section_font
    for col in ['B', 'C', 'D', 'E', 'F']:
        ws1[f'{col}{current_row}'].fill = section_fill
    current_row += 1
    
    operational_costs = [
        ["", "Power/Electricity (Servers)", 0, 0, 0, "Server power consumption"],
        ["", "Generator & Diesel", 0, 0, 0, "Backup power (Nigeria-specific)"],
        ["", "Cooling/AC for Server Rooms", 0, 0, 0, "24/7 cooling costs"],
        ["", "Internet Connectivity", 0, 0, 0, "ISP costs, redundancy"],
        ["", "Physical Security", 0, 0, 0, "Guards, access control"],
        ["", "Backup & Recovery Systems", 0, 0, 0, "Backup infrastructure"],
    ]
    
    ops_start_row = current_row
    for item in operational_costs:
        ws1.append(item)
        current_row += 1
    ops_end_row = current_row - 1
    
    # Operational Costs Total
    ws1.append(["Operational Costs TOTAL", "",
                f"=SUM(C{ops_start_row}:C{ops_end_row})",
                f"=SUM(D{ops_start_row}:D{ops_end_row})",
                f"=SUM(E{ops_start_row}:E{ops_end_row})", "Auto-calculated"])
    ws1[f'A{current_row}'].font = bold_font
    ws1[f'A{current_row}'].fill = total_fill
    for col in ['B', 'C', 'D', 'E']:
        ws1[f'{col}{current_row}'].fill = total_fill
        ws1[f'{col}{current_row}'].font = bold_font
    current_row += 1
    
    # SECTION 5: HIDDEN OPERATIONAL COSTS (NEW!)
    ws1.append(["HIDDEN OPERATIONAL COSTS", "", "", "", "", ""])
    ws1[f'A{current_row}'].fill = PatternFill(start_color="FF9900", end_color="FF9900", fill_type="solid")
    ws1[f'A{current_row}'].font = Font(bold=True, color="FFFFFF", size=11)
    for col in ['B', 'C', 'D', 'E', 'F']:
        ws1[f'{col}{current_row}'].fill = PatternFill(start_color="FF9900", end_color="FF9900", fill_type="solid")
    current_row += 1
    
    hidden_costs = [
        ["", "Manual Workarounds", 0, 0, 0, "Staff time on manual processes"],
        ["", "Duplicate Tools/Licenses", 0, 0, 0, "Redundant software/tools"],
        ["", "Failed Change/Rework", 0, 0, 0, "Cost of failed projects"],
        ["", "System Downtime Losses", 0, 0, 0, "Revenue lost during outages"],
        ["", "Data Quality Issues", 0, 0, 0, "Cost of poor data quality"],
    ]
    
    hidden_start_row = current_row
    for item in hidden_costs:
        ws1.append(item)
        ws1[f'A{current_row}'].fill = hidden_fill
        ws1[f'B{current_row}'].fill = hidden_fill
        current_row += 1
    hidden_end_row = current_row - 1
    
    # Hidden Costs Total
    ws1.append(["Hidden Costs TOTAL", "",
                f"=SUM(C{hidden_start_row}:C{hidden_end_row})",
                f"=SUM(D{hidden_start_row}:D{hidden_end_row})",
                f"=SUM(E{hidden_start_row}:E{hidden_end_row})", "Auto-calculated"])
    ws1[f'A{current_row}'].font = bold_font
    ws1[f'A{current_row}'].fill = hidden_fill
    for col in ['B', 'C', 'D', 'E']:
        ws1[f'{col}{current_row}'].fill = hidden_fill
        ws1[f'{col}{current_row}'].font = bold_font
    current_row += 1
    
    # GRAND TOTAL
    ws1.append([])
    current_row += 1
    
    total_row = current_row
    ws1.append(["GRAND TOTAL (All Costs)", "",
                f"=C{it_end_row+1}+C{prof_end_row+1}+C{people_end_row+1}+C{ops_end_row+1}+C{hidden_end_row+1}",
                f"=D{it_end_row+1}+D{prof_end_row+1}+D{people_end_row+1}+D{ops_end_row+1}+D{hidden_end_row+1}",
                f"=E{it_end_row+1}+E{prof_end_row+1}+E{people_end_row+1}+E{ops_end_row+1}+E{hidden_end_row+1}",
                "Total of all categories"])
    
    ws1[f'A{current_row}'].font = Font(bold=True, size=12)
    ws1[f'A{current_row}'].fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
    ws1[f'A{current_row}'].font = Font(bold=True, size=12, color="FFFFFF")
    for col in ['B', 'C', 'D', 'E']:
        ws1[f'{col}{current_row}'].fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
        ws1[f'{col}{current_row}'].font = Font(bold=True, size=12, color="FFFFFF")
    
    # Format all data cells
    for row in range(2, current_row + 1):
        for col in ['C', 'D', 'E']:
            cell = ws1[f'{col}{row}']
            if cell.value is not None:
                cell.number_format = currency_format
                cell.border = thin_border
    
    # Column widths
    ws1.column_dimensions['A'].width = 30
    ws1.column_dimensions['B'].width = 35
    ws1.column_dimensions['C'].width = 28
    ws1.column_dimensions['D'].width = 32
    ws1.column_dimensions['E'].width = 30
    ws1.column_dimensions['F'].width = 35
    
    print("  ✓ Sheet 1 complete with 5 major sections and hidden costs!")
    
    # Continue with Sheet 2 and 3...
    # (I'll create these in the next part to keep the code manageable)
    
    return wb, total_row

# This is part 1 - I'll continue in the next function


def create_benefits_sheet(wb):
    """Create enhanced benefits sheet"""
    
    print("\nCreating Sheet 2: Enhanced Benefits...")
    
    ws2 = wb.create_sheet("Enhanced Benefits", 1)
    
    # Styles
    header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
    header_font = Font(bold=True, color="FFFFFF", size=12)
    benefit_fill = PatternFill(start_color="E6FFE6", end_color="E6FFE6", fill_type="solid")
    total_fill = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
    bold_font = Font(bold=True)
    currency_format = '"₦"#,##0.00'
    thin_border = Border(
        left=Side(style='thin'),
        right=Side(style='thin'),
        top=Side(style='thin'),
        bottom=Side(style='thin')
    )
    
    # Headers
    headers2 = ["Benefit Category", "Annual Value", "Year 1", "Year 2", "Year 3", "Year 4", "Year 5", "Notes"]
    ws2.append(headers2)
    
    for cell in ws2[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal='center', vertical='center')
    
    # Enhanced benefits list
    benefits = [
        ["Reduced System Downtime", 0, "=B2", "=B2", "=B2", "=B2", "=B2", "Less failures, better uptime"],
        ["Increased Staff Productivity", 0, "=B3", "=B3", "=B3", "=B3", "=B3", "Automation, efficiency gains"],
        ["Lower Maintenance Costs", 0, "=B4", "=B4", "=B4", "=B4", "=B4", "Reduced manual maintenance"],
        ["Energy Savings (Power/Generator)", 0, "=B5", "=B5", "=B5", "=B5", "=B5", "Cloud vs on-premise power"],
        ["Eliminated Generator/Diesel Costs", 0, "=B6", "=B6", "=B6", "=B6", "=B6", "No more diesel expenses"],
        ["Reduced Cooling/AC Costs", 0, "=B7", "=B7", "=B7", "=B7", "=B7", "No server room cooling"],
        ["Scalability Benefits", 0, "=B8", "=B8", "=B8", "=B8", "=B8", "Easier to scale resources"],
        ["Faster Deployment/Time-to-Market", 0, "=B9", "=B9", "=B9", "=B9", "=B9", "Quicker project launches"],
        ["Improved Security & Compliance", 0, "=B10", "=B10", "=B10", "=B10", "=B10", "Better security features"],
        ["Remote Work Enablement", 0, "=B11", "=B11", "=B11", "=B11", "=B11", "Cloud accessibility"],
        ["Reduced Manual Workarounds", 0, "=B12", "=B12", "=B12", "=B12", "=B12", "Automation of manual tasks"],
        ["Better Data Quality", 0, "=B13", "=B13", "=B13", "=B13", "=B13", "Improved data accuracy"],
        ["Disaster Recovery Improvements", 0, "=B14", "=B14", "=B14", "=B14", "=B14", "Better backup/recovery"],
        ["Reduced Physical Security Costs", 0, "=B15", "=B15", "=B15", "=B15", "=B15", "No on-premise security"],
    ]
    
    for benefit in benefits:
        ws2.append(benefit)
    
    # Total row
    ws2.append(["TOTAL BENEFITS", "=SUM(B2:B15)", "=SUM(C2:C15)", "=SUM(D2:D15)", 
                "=SUM(E2:E15)", "=SUM(F2:F15)", "=SUM(G2:G15)", "Auto-calculated"])
    
    # Format data cells
    for row in range(2, 17):
        ws2[f'A{row}'].font = bold_font if row == 16 else Font()
        ws2[f'A{row}'].fill = total_fill if row == 16 else PatternFill()
        
        for col in ['B', 'C', 'D', 'E', 'F', 'G']:
            cell = ws2[f'{col}{row}']
            cell.number_format = currency_format
            cell.fill = benefit_fill if row < 16 else total_fill
            cell.font = bold_font if row == 16 else Font()
            cell.border = thin_border
    
    # Column widths
    ws2.column_dimensions['A'].width = 35
    for col in ['B', 'C', 'D', 'E', 'F', 'G']:
        ws2.column_dimensions[col].width = 18
    ws2.column_dimensions['H'].width = 35
    
    print("  ✓ Sheet 2 complete with 14 benefit categories!")


def create_analysis_sheet(wb, cost_total_row):
    """Create enhanced analysis and summary sheet"""
    
    print("\nCreating Sheet 3: Analysis & Summary...")
    
    ws3 = wb.create_sheet("Analysis & Summary", 2)
    
    # Styles
    header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
    header_font = Font(bold=True, color="FFFFFF", size=12)
    cost_fill = PatternFill(start_color="FFE6E6", end_color="FFE6E6", fill_type="solid")
    benefit_fill = PatternFill(start_color="E6FFE6", end_color="E6FFE6", fill_type="solid")
    total_fill = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
    savings_fill = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
    bold_font = Font(bold=True)
    currency_format = '"₦"#,##0.00'
    percent_format = '0.00"%"'
    thin_border = Border(
        left=Side(style='thin'),
        right=Side(style='thin'),
        top=Side(style='thin'),
        bottom=Side(style='thin')
    )
    
    # Headers
    headers3 = ["Financial Analysis", "Year 0", "Year 1", "Year 2", "Year 3", "Year 4", "Year 5"]
    ws3.append(headers3)
    
    for cell in ws3[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal='center', vertical='center')
    
    # Analysis data - referencing the grand total row from Sheet 1
    analysis_data = [
        ["Legacy System Costs", 0, f"='Enhanced Cost Input'!C{cost_total_row}", 
         f"='Enhanced Cost Input'!C{cost_total_row}", f"='Enhanced Cost Input'!C{cost_total_row}", 
         f"='Enhanced Cost Input'!C{cost_total_row}", f"='Enhanced Cost Input'!C{cost_total_row}"],
        ["New Digital/Cloud Costs", 0, f"='Enhanced Cost Input'!D{cost_total_row}", 
         f"='Enhanced Cost Input'!D{cost_total_row}", f"='Enhanced Cost Input'!D{cost_total_row}", 
         f"='Enhanced Cost Input'!D{cost_total_row}", f"='Enhanced Cost Input'!D{cost_total_row}"],
        ["Implementation Costs", f"='Enhanced Cost Input'!E{cost_total_row}", 0, 0, 0, 0, 0],
        ["Total Costs", "=SUM(B2:B4)", "=SUM(C2:C4)", "=SUM(D2:D4)", 
         "=SUM(E2:E4)", "=SUM(F2:F4)", "=SUM(G2:G4)"],
        ["Total Benefits", 0, "='Enhanced Benefits'!C16", "='Enhanced Benefits'!D16", 
         "='Enhanced Benefits'!E16", "='Enhanced Benefits'!F16", "='Enhanced Benefits'!G16"],
        ["Net Savings (Benefits - Costs)", "=B6-B5", "=C6-C5", "=D6-D5", 
         "=E6-E5", "=F6-F5", "=G6-G5"],
        ["Cumulative Savings", "=B7", "=C7+B8", "=D7+C8", "=E7+D8", "=F7+E8", "=G7+F8"]
    ]
    
    for row_data in analysis_data:
        ws3.append(row_data)
    
    # Format analysis rows
    for row in range(2, 9):
        ws3[f'A{row}'].font = bold_font
        
        if row in [2, 3, 4, 5]:
            fill = cost_fill if row < 5 else total_fill
        elif row == 6:
            fill = benefit_fill
        else:
            fill = savings_fill
        
        for col in ['B', 'C', 'D', 'E', 'F', 'G']:
            cell = ws3[f'{col}{row}']
            cell.number_format = currency_format
            cell.fill = fill
            cell.font = bold_font if row in [5, 7, 8] else Font()
            cell.border = thin_border
    
    # Add spacing
    ws3.append([])
    ws3.append([])
    
    # Key Metrics section
    ws3.append(["KEY METRICS", "Value"])
    ws3['A11'].font = Font(bold=True, size=14, color="FFFFFF")
    ws3['A11'].fill = PatternFill(start_color="44546A", end_color="44546A", fill_type="solid")
    ws3['B11'].fill = PatternFill(start_color="44546A", end_color="44546A", fill_type="solid")
    ws3['B11'].font = Font(bold=True, size=14, color="FFFFFF")
    
    metrics = [
        ["Total 5-Year Legacy Costs", "=SUM(C2:G2)"],
        ["Total 5-Year Digital Costs (incl. Implementation)", "=SUM(C3:G3)+B4"],
        ["Total 5-Year Benefits", "=SUM(C6:G6)"],
        ["Total Net Savings", "=B14-B13"],
        ["ROI Percentage", "=(B15/B13)*100"],
        ["Annual Cost Reduction", "=(C2-C3)"],
        ["Break-even Point", "Check Cumulative Savings row above"]
    ]
    
    for metric in metrics:
        ws3.append(metric)
    
    # Format metrics
    for row in range(12, 19):
        ws3[f'A{row}'].font = bold_font
        ws3[f'B{row}'].border = thin_border
        
        if row < 18:
            ws3[f'B{row}'].number_format = currency_format if row != 16 else percent_format
    
    # Column widths
    ws3.column_dimensions['A'].width = 45
    for col in ['B', 'C', 'D', 'E', 'F', 'G']:
        ws3.column_dimensions[col].width = 20
    
    print("  ✓ Sheet 3 complete with enhanced metrics!")


def main():
    """Main function to create the complete enhanced model"""
    
    wb, total_row = create_enhanced_model()
    create_benefits_sheet(wb)
    create_analysis_sheet(wb, total_row)
    
    # Save workbook
    output_file = "Enhanced_Cost_Benefit_Analysis_Naira.xlsx"
    wb.save(output_file)
    
    print("\n" + "=" * 80)
    print("✓ SUCCESS! Enhanced Hybrid Model Created!")
    print("=" * 80)
    print(f"\nFile: {output_file}")
    print("\nWhat's NEW in this enhanced model:")
    print("  ✓ 5 major cost sections (vs 1 simple list)")
    print("  ✓ Hidden Operational Costs section (NEW!)")
    print("  ✓ 30+ granular cost categories (vs 8)")
    print("  ✓ 14 benefit categories (vs 8)")
    print("  ✓ Nigerian-specific costs (generators, diesel, cooling)")
    print("  ✓ Professional Services breakdown")
    print("  ✓ FTE costs separated")
    print("  ✓ All ROI and benefits analysis from original model")
    print("  ✓ Nigerian Naira (₦) currency")
    print("\nThis is the ULTIMATE cost-benefit analysis tool!")

if __name__ == "__main__":
    main()
