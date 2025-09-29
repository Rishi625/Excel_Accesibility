#!/usr/bin/env python3
"""
Create Test Excel File with All Accessibility Violations
This creates a comprehensive test file with every type of accessibility issue
"""
import os
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo

def create_comprehensive_test_excel():
    """Create Excel file with all possible accessibility violations"""
    print("Creating comprehensive test Excel file with all accessibility violations...")
    
    wb = Workbook()
    
    # ===== WORKSHEET 1: Main Data Sheet with Multiple Violations =====
    ws1 = wb.active
    ws1.title = "Sheet1"  # Violation: Generic name
    
    # Violation 1: Empty A1 cell (screen readers start here)
    # A1 is intentionally left empty
    
    # Violation 2: Merged cells (bad for screen readers)
    ws1.merge_cells('A1:D1')
    ws1['A1'] = "Employee Database"  # This will be merged
    
    # Violation 3: Raw URLs instead of descriptive text
    ws1['A2'] = "Employee ID"
    ws1['B2'] = "Full Name"
    ws1['C2'] = "Email Address"
    ws1['D2'] = "Department"
    ws1['E2'] = "Website"
    ws1['F2'] = "Phone"
    ws1['G2'] = "Salary"
    ws1['H2'] = "Notes"
    
    # Data rows with violations
    ws1['A3'] = "EMP001"
    ws1['B3'] = "John Smith"
    ws1['C3'] = "john.smith@company.com"
    ws1['D3'] = "Engineering"
    ws1['E3'] = "https://www.mass.gov/info-details/artificial-intelligence-ai-and-accessibility"
    ws1['F3'] = "555-1234"
    ws1['G3'] = "$75,000"
    ws1['H3'] = "Senior developer with 5 years experience"
    
    ws1['A4'] = "EMP002"
    ws1['B4'] = "Sarah Johnson"
    ws1['C4'] = "sarah.johnson@company.com"
    ws1['D4'] = "Marketing"
    ws1['E4'] = "https://www.mass.gov/orgs/executive-office-of-technology-services-and-security"
    ws1['F4'] = "555-5678"
    ws1['G4'] = "$65,000"
    ws1['H4'] = "Marketing specialist, handles social media campaigns"
    
    ws1['A5'] = "EMP003"
    ws1['B5'] = "Michael Brown"
    ws1['C5'] = "michael.brown@company.com"
    ws1['D5'] = "HR"
    ws1['E5'] = "https://www.google.com/search?q=accessibility+guidelines"
    ws1['F5'] = "555-9012"
    ws1['G5'] = "$70,000"
    ws1['H5'] = "HR manager, responsible for hiring and employee relations"
    
    # Violation 4: Blank row (confuses screen readers)
    # Row 6 is intentionally left blank
    
    ws1['A7'] = "EMP004"
    ws1['B7'] = "Emily Davis"
    ws1['C7'] = "emily.davis@company.com"
    ws1['D7'] = "Finance"
    ws1['E7'] = "https://www.microsoft.com/en-us/accessibility"
    ws1['F7'] = "555-3456"
    ws1['G7'] = "$80,000"
    ws1['H7'] = "Financial analyst, handles budget planning and analysis"
    
    # Violation 5: Low contrast colors
    light_gray_font = Font(color="DDDDDD")  # Very light gray - poor contrast
    light_blue_font = Font(color="CCCCFF")  # Light blue - poor contrast
    ws1['A2'].font = light_gray_font
    ws1['B2'].font = light_gray_font
    ws1['C2'].font = light_blue_font
    ws1['D2'].font = light_blue_font
    ws1['E2'].font = light_gray_font
    ws1['F2'].font = light_gray_font
    ws1['G2'].font = light_blue_font
    ws1['H2'].font = light_blue_font
    
    # Violation 6: No proper table structure
    # Data is just in cells, not in an Excel table
    
    # Violation 7: No named ranges
    # Missing TitleCell and DataTableRange
    
    # ===== WORKSHEET 2: Charts and Images Sheet =====
    ws2 = wb.create_sheet("Sheet2")  # Violation: Generic name
    
    ws2['A1'] = "Sales Data"
    ws2['B1'] = "Q1"
    ws2['C1'] = "Q2"
    ws2['D1'] = "Q3"
    ws2['E1'] = "Q4"
    
    ws2['A2'] = "Product A"
    ws2['B2'] = 1000
    ws2['C2'] = 1200
    ws2['D2'] = 1100
    ws2['E2'] = 1300
    
    ws2['A3'] = "Product B"
    ws2['B3'] = 800
    ws2['C3'] = 900
    ws2['D3'] = 950
    ws2['E3'] = 1000
    
    ws2['A4'] = "Product C"
    ws2['B4'] = 600
    ws2['C4'] = 700
    ws2['D4'] = 650
    ws2['E4'] = 750
    
    # Violation 8: Raw URLs in chart data
    ws2['A6'] = "Resources"
    ws2['B6'] = "https://www.mass.gov/info-details/artificial-intelligence-ai-and-accessibility"
    ws2['A7'] = "Documentation"
    ws2['B7'] = "https://www.mass.gov/orgs/executive-office-of-technology-services-and-security"
    ws2['A8'] = "Support"
    ws2['B8'] = "https://www.google.com"
    
    # ===== WORKSHEET 3: Blank Sheet (Violation) =====
    ws3 = wb.create_sheet("Blank Sheet")
    # Intentionally left completely empty - this is a violation
    
    # ===== WORKSHEET 4: Mixed Content Sheet =====
    ws4 = wb.create_sheet("Sheet3")  # Violation: Generic name
    
    # Long text that will overlap (no text wrapping)
    ws4['A1'] = "This is a very long text that will definitely overlap with other cells because it doesn't have text wrapping enabled and the column width is not adjusted properly"
    ws4['B1'] = "Short"
    ws4['C1'] = "Another very long text that will overlap and cause accessibility issues for screen readers and users with visual impairments"
    
    # More raw URLs
    ws4['A2'] = "Government Resources"
    ws4['B2'] = "https://www.mass.gov/info-details/artificial-intelligence-ai-and-accessibility"
    ws4['A3'] = "Technology Services"
    ws4['B3'] = "https://www.mass.gov/orgs/executive-office-of-technology-services-and-security"
    ws4['A4'] = "Search Engine"
    ws4['B4'] = "https://www.google.com/search?q=excel+accessibility"
    ws4['A5'] = "Microsoft Resources"
    ws4['B5'] = "https://www.microsoft.com/en-us/accessibility"
    
    # Low contrast text
    very_light_font = Font(color="EEEEEE")  # Almost white
    ws4['A1'].font = very_light_font
    ws4['C1'].font = very_light_font
    
    # ===== WORKSHEET 5: Data with Special Characters =====
    ws5 = wb.create_sheet("Data")  # Good name, but will test other violations
    
    ws5['A1'] = "Special Characters Test"
    ws5['A2'] = "Symbols: @#$%^&*()"
    ws5['A3'] = "Numbers: 1234567890"
    ws5['A4'] = "Mixed: Test123@#$"
    
    # More raw URLs
    ws5['A6'] = "AI Resources"
    ws5['B6'] = "https://www.mass.gov/info-details/artificial-intelligence-ai-and-accessibility"
    ws5['A7'] = "Tech Services"
    ws5['B7'] = "https://www.mass.gov/orgs/executive-office-of-technology-services-and-security"
    
    # Save the file
    filename = "comprehensive_accessibility_test.xlsx"
    wb.save(filename)
    
    print(f"✅ Created comprehensive test file: {filename}")
    print("\n" + "="*60)
    print("ACCESSIBILITY VIOLATIONS INCLUDED:")
    print("="*60)
    print("1. ❌ Empty A1 cell (screen readers start here)")
    print("2. ❌ Generic sheet names (Sheet1, Sheet2, Sheet3)")
    print("3. ❌ Merged cells (A1:D1)")
    print("4. ❌ Raw URLs instead of descriptive text")
    print("5. ❌ Blank row (row 6)")
    print("6. ❌ Low contrast colors (light gray, light blue)")
    print("7. ❌ No Excel table structure")
    print("8. ❌ No named ranges (TitleCell, DataTableRange)")
    print("9. ❌ Blank worksheet (Blank Sheet)")
    print("10. ❌ Text overlapping (no wrapping)")
    print("11. ❌ No borders on cells")
    print("12. ❌ No auto-adjusted column widths")
    print("\n" + "="*60)
    print("TESTING INSTRUCTIONS:")
    print("="*60)
    print("1. Run analysis:")
    print("   python microsoft_accessibility_tool.py comprehensive_accessibility_test.xlsx")
    print("\n2. Apply fixes:")
    print("   python microsoft_accessibility_tool.py comprehensive_accessibility_test.xlsx --fix --output fixed_test.xlsx")
    print("\n3. Validate fixes:")
    print("   python microsoft_accessibility_tool.py fixed_test.xlsx")
    print("\n4. Run rule tests:")
    print("   python test_accessibility_rules.py --file comprehensive_accessibility_test.xlsx")
    print("="*60)
    
    return filename

if __name__ == "__main__":
    create_comprehensive_test_excel()
