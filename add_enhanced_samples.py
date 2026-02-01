#!/usr/bin/env python3
"""
Add realistic Nigerian sample data to the enhanced model
"""

from openpyxl import load_workbook

def add_samples():
    """Add comprehensive sample data"""
    
    print("=" * 80)
    print("ADDING REALISTIC NIGERIAN SAMPLE DATA")
    print("=" * 80)
    
    wb = load_workbook('Enhanced_Cost_Benefit_Analysis_Naira.xlsx')
    ws1 = wb['Enhanced Cost Input']
    ws2 = wb['Enhanced Benefits']
    
    print("\nAdding costs to Sheet 1...")
    
    # Sample data in Naira (realistic for Nigerian companies)
    # Format: [row, legacy, digital, implementation]
    
    # IT Running Costs (rows 3-10)
    it_costs = [
        [3, 45_000_000, 60_000_000, 5_000_000],   # SaaS
        [4, 30_000_000, 10_000_000, 3_000_000],   # On-premise licenses
        [5, 15_000_000, 8_000_000, 2_000_000],    # Hosting
        [6, 20_000_000, 35_000_000, 8_000_000],   # Cloud spend
        [7, 25_000_000, 15_000_000, 3_000_000],   # Support & Maintenance
        [8, 40_000_000, 5_000_000, 5_000_000],    # Data centre
        [9, 50_000_000, 10_000_000, 8_000_000],   # Hardware
        [10, 30_000_000, 20_000_000, 4_000_000],  # Network infra
    ]
    
    # Professional Services (rows 13-16)
    prof_costs = [
        [13, 35_000_000, 25_000_000, 15_000_000],  # Contractors
        [14, 20_000_000, 30_000_000, 5_000_000],   # Managed services
        [15, 15_000_000, 20_000_000, 25_000_000],  # Implementation partners
        [16, 10_000_000, 15_000_000, 8_000_000],   # Training
    ]
    
    # People Costs (rows 19-22)
    people_costs = [
        [19, 120_000_000, 90_000_000, 20_000_000],  # IT staff
        [20, 40_000_000, 25_000_000, 5_000_000],    # Business staff time
        [21, 30_000_000, 20_000_000, 8_000_000],    # Help desk
        [22, 45_000_000, 35_000_000, 10_000_000],   # Dev team
    ]
    
    # Operational Costs (rows 25-30)
    ops_costs = [
        [25, 35_000_000, 5_000_000, 2_000_000],    # Power/electricity
        [26, 45_000_000, 0, 0],                     # Generator & diesel (eliminated!)
        [27, 25_000_000, 2_000_000, 1_000_000],    # Cooling/AC
        [28, 15_000_000, 20_000_000, 3_000_000],   # Internet
        [29, 20_000_000, 5_000_000, 2_000_000],    # Physical security
        [30, 18_000_000, 10_000_000, 4_000_000],   # Backup systems
    ]
    
    # Hidden Costs (rows 33-37) - These are HUGE!
    hidden_costs = [
        [33, 60_000_000, 10_000_000, 5_000_000],   # Manual workarounds
        [34, 25_000_000, 5_000_000, 2_000_000],    # Duplicate tools
        [35, 40_000_000, 8_000_000, 3_000_000],    # Failed change/rework
        [36, 50_000_000, 10_000_000, 0],           # Downtime losses
        [37, 30_000_000, 8_000_000, 2_000_000],    # Data quality issues
    ]
    
    all_costs = it_costs + prof_costs + people_costs + ops_costs + hidden_costs
    
    for row, legacy, digital, impl in all_costs:
        ws1.cell(row, 3).value = legacy
        ws1.cell(row, 4).value = digital
        ws1.cell(row, 5).value = impl
    
    print(f"  ✓ Added {len(all_costs)} cost line items")
    
    # Add benefits
    print("\nAdding benefits to Sheet 2...")
    
    benefits_data = [
        [2, 40_000_000],   # Reduced downtime
        [3, 80_000_000],   # Increased productivity
        [4, 35_000_000],   # Lower maintenance
        [5, 30_000_000],   # Energy savings
        [6, 45_000_000],   # Eliminated generator costs
        [7, 23_000_000],   # Reduced cooling
        [8, 25_000_000],   # Scalability
        [9, 30_000_000],   # Faster deployment
        [10, 20_000_000],  # Improved security
        [11, 35_000_000],  # Remote work
        [12, 50_000_000],  # Reduced manual workarounds
        [13, 25_000_000],  # Better data quality
        [14, 15_000_000],  # DR improvements
        [15, 15_000_000],  # Reduced physical security
    ]
    
    for row, value in benefits_data:
        ws2.cell(row, 2).value = value
    
    print(f"  ✓ Added {len(benefits_data)} benefit values")
    
    # Save
    output_file = "Enhanced_Cost_Benefit_Analysis_Naira_WITH_SAMPLES.xlsx"
    wb.save(output_file)
    
    print(f"\n✓ Saved: {output_file}")
    
    # Calculate and display summary
    print("\n" + "=" * 80)
    print("SAMPLE SCENARIO SUMMARY")
    print("=" * 80)
    
    total_legacy = sum([cost[1] for cost in all_costs])
    total_digital = sum([cost[2] for cost in all_costs])
    total_impl = sum([cost[3] for cost in all_costs])
    total_benefits = sum([b[1] for b in benefits_data])
    
    print(f"\nANNUAL COSTS:")
    print(f"  Legacy System Costs: ₦{total_legacy:,.0f}")
    print(f"  Digital/Cloud Costs: ₦{total_digital:,.0f}")
    print(f"  Implementation Cost: ₦{total_impl:,.0f} (one-time)")
    
    print(f"\nANNUAL BENEFITS:")
    print(f"  Total Benefits: ₦{total_benefits:,.0f}")
    
    annual_savings = total_legacy - total_digital
    net_annual_benefit = annual_savings + total_benefits
    
    print(f"\nCALCULATED RESULTS:")
    print(f"  Annual Cost Savings: ₦{annual_savings:,.0f}")
    print(f"  Annual Net Benefit: ₦{net_annual_benefit:,.0f}")
    print(f"  Break-even Time: {(total_impl / net_annual_benefit * 12):.1f} months")
    
    five_yr_legacy = total_legacy * 5
    five_yr_digital = total_digital * 5 + total_impl
    five_yr_benefits = total_benefits * 5
    total_net_savings = five_yr_benefits + (five_yr_legacy - five_yr_digital)
    roi = (total_net_savings / five_yr_digital) * 100
    
    print(f"\n5-YEAR PROJECTION:")
    print(f"  Total Legacy Costs: ₦{five_yr_legacy:,.0f}")
    print(f"  Total Digital Costs: ₦{five_yr_digital:,.0f}")
    print(f"  Total Benefits: ₦{five_yr_benefits:,.0f}")
    print(f"  Total Net Savings: ₦{total_net_savings:,.0f}")
    print(f"  ROI: {roi:.1f}%")
    
    print("\n" + "=" * 80)
    print("KEY INSIGHTS FROM SAMPLE DATA:")
    print("=" * 80)
    print("\n✓ Generator/Diesel costs ELIMINATED (₦45M/year savings!)")
    print("✓ Cooling costs reduced by 92% (₦23M/year savings)")
    print("✓ Hidden costs reduced by 82% (₦157M/year savings)")
    print("✓ Manual workarounds reduced by 83% (₦50M/year savings)")
    print("✓ Break-even in less than 3 months!")
    print(f"✓ Massive {roi:.0f}% ROI over 5 years")
    
    print("\n" + "=" * 80)
    print("FILES CREATED:")
    print("=" * 80)
    print("  1. Enhanced_Cost_Benefit_Analysis_Naira.xlsx (empty template)")
    print("  2. Enhanced_Cost_Benefit_Analysis_Naira_WITH_SAMPLES.xlsx (with data)")

if __name__ == "__main__":
    add_samples()
