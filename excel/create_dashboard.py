#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
Create Excel Dashboard Template
================================
Creates the KPI Automation Dashboard Excel file with all sheets,
formatting, and named ranges.
"""

import os
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import (
    Font, Fill, PatternFill, Alignment, Border, Side,
    NamedStyle
)
from openpyxl.utils import get_column_letter
from openpyxl.chart import LineChart, BarChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.workbook.defined_name import DefinedName


def create_styles():
    """Create reusable styles."""
    styles = {}

    # Header style
    styles['header'] = NamedStyle(name='header')
    styles['header'].font = Font(bold=True, size=12, color='FFFFFF')
    styles['header'].fill = PatternFill('solid', fgColor='1F4E79')
    styles['header'].alignment = Alignment(horizontal='center', vertical='center')

    # KPI card title
    styles['kpi_title'] = NamedStyle(name='kpi_title')
    styles['kpi_title'].font = Font(bold=True, size=11)
    styles['kpi_title'].fill = PatternFill('solid', fgColor='D9E2F3')
    styles['kpi_title'].alignment = Alignment(horizontal='center', vertical='center')

    # KPI card value
    styles['kpi_value'] = NamedStyle(name='kpi_value')
    styles['kpi_value'].font = Font(bold=True, size=24, color='1F4E79')
    styles['kpi_value'].alignment = Alignment(horizontal='center', vertical='center')

    # Section header
    styles['section'] = NamedStyle(name='section')
    styles['section'].font = Font(bold=True, size=14, color='1F4E79')
    styles['section'].alignment = Alignment(horizontal='left', vertical='center')

    return styles


def create_home_sheet(wb, styles):
    """Create the Home (control panel) sheet."""
    ws = wb.active
    ws.title = "Home"

    # Title
    ws.merge_cells('B2:G2')
    ws['B2'] = "KPI AUTOMATION TOOLKIT"
    ws['B2'].font = Font(bold=True, size=20, color='1F4E79')
    ws['B2'].alignment = Alignment(horizontal='center')

    ws.merge_cells('B3:G3')
    ws['B3'] = "Manufacturing Performance Dashboard"
    ws['B3'].font = Font(size=12, italic=True)
    ws['B3'].alignment = Alignment(horizontal='center')

    # Selection Panel
    ws['B5'] = "FILTER SELECTION"
    ws['B5'].font = Font(bold=True, size=14, color='FFFFFF')
    ws['B5'].fill = PatternFill('solid', fgColor='1F4E79')
    ws.merge_cells('B5:D5')

    # Plant/Line dropdown
    ws['B7'] = "Plant/Line:"
    ws['B7'].font = Font(bold=True)
    ws['C7'] = "ALL"

    # Create named range for selection
    wb.defined_names['SelectedLine'] = DefinedName('SelectedLine', attr_text='Home!$C$7')

    # Date range
    ws['B9'] = "Start Date:"
    ws['B9'].font = Font(bold=True)
    ws['C9'] = "2025-01-01"

    ws['B11'] = "End Date:"
    ws['B11'].font = Font(bold=True)
    ws['C11'] = "2025-01-31"

    wb.defined_names['StartDate'] = DefinedName('StartDate', attr_text='Home!$C$9')
    wb.defined_names['EndDate'] = DefinedName('EndDate', attr_text='Home!$C$11')

    # Supplier dropdown
    ws['B13'] = "Supplier:"
    ws['B13'].font = Font(bold=True)
    ws['C13'] = "ALL"

    # Data validations
    line_validation = DataValidation(
        type="list",
        formula1='"ALL,LINE-A,LINE-B,LINE-C,LINE-D"',
        allow_blank=True
    )
    ws.add_data_validation(line_validation)
    line_validation.add(ws['C7'])

    # Action Buttons (placeholder - actual buttons need VBA)
    ws['F5'] = "ACTIONS"
    ws['F5'].font = Font(bold=True, size=14, color='FFFFFF')
    ws['F5'].fill = PatternFill('solid', fgColor='1F4E79')
    ws.merge_cells('F5:G5')

    button_fill = PatternFill('solid', fgColor='2E75B6')
    button_font = Font(bold=True, size=11, color='FFFFFF')

    buttons = [
        ('F7', 'Import/Update Data'),
        ('F9', 'Recalculate KPIs'),
        ('F11', 'Generate Weekly Report'),
        ('F13', 'Open Logs')
    ]

    for cell, text in buttons:
        ws[cell] = text
        ws[cell].fill = button_fill
        ws[cell].font = button_font
        ws[cell].alignment = Alignment(horizontal='center', vertical='center')
        ws.merge_cells(f'{cell}:G{cell[1:]}')

    # Quick Stats Panel
    ws['B16'] = "QUICK STATS (Last Run)"
    ws['B16'].font = Font(bold=True, size=14, color='FFFFFF')
    ws['B16'].fill = PatternFill('solid', fgColor='1F4E79')
    ws.merge_cells('B16:G16')

    stats = [
        ('B18', 'Last Updated:', 'C18', '-'),
        ('B19', 'Run Status:', 'C19', '-'),
        ('B20', 'Records Processed:', 'C20', '-'),
        ('B21', 'Exceptions Found:', 'C21', '-'),
    ]

    for label_cell, label, value_cell, value in stats:
        ws[label_cell] = label
        ws[label_cell].font = Font(bold=True)
        ws[value_cell] = value

    # Column widths
    ws.column_dimensions['A'].width = 3
    ws.column_dimensions['B'].width = 20
    ws.column_dimensions['C'].width = 20
    ws.column_dimensions['D'].width = 15
    ws.column_dimensions['E'].width = 5
    ws.column_dimensions['F'].width = 15
    ws.column_dimensions['G'].width = 15

    return ws


def create_dashboard_sheet(wb, styles):
    """Create the Dashboard sheet with KPI cards and charts."""
    ws = wb.create_sheet("Dashboard")

    # Title
    ws.merge_cells('B2:K2')
    ws['B2'] = "MANUFACTURING KPI DASHBOARD"
    ws['B2'].font = Font(bold=True, size=18, color='1F4E79')
    ws['B2'].alignment = Alignment(horizontal='center')

    # KPI Cards Row 1 - OEE Components
    kpi_cards = [
        ('B', 'OEE', '0.0', '%', 'OEE_Value'),
        ('D', 'Availability', '0.0', '%', 'Availability_Value'),
        ('F', 'Performance', '0.0', '%', 'Performance_Value'),
        ('H', 'Quality', '0.0', '%', 'Quality_Value'),
    ]

    for col, title, value, unit, name in kpi_cards:
        # Title
        title_cell = f'{col}4'
        ws[title_cell] = title
        ws[title_cell].font = Font(bold=True, size=11)
        ws[title_cell].fill = PatternFill('solid', fgColor='D9E2F3')
        ws[title_cell].alignment = Alignment(horizontal='center')

        # Value
        value_cell = f'{col}5'
        ws[value_cell] = float(value)
        ws[value_cell].font = Font(bold=True, size=22, color='1F4E79')
        ws[value_cell].alignment = Alignment(horizontal='center')
        ws[value_cell].number_format = '0.0"%"'

        # Create named range
        wb.defined_names[name] = DefinedName(name, attr_text=f'Dashboard!${col}$5')

        # Unit
        unit_cell = f'{col}6'
        ws[unit_cell] = unit
        ws[unit_cell].alignment = Alignment(horizontal='center')
        ws[unit_cell].font = Font(size=10, italic=True)

    # KPI Cards Row 2 - MTTR/MTBF
    kpi_cards_2 = [
        ('B', 'MTTR', '0.0', 'min', 'MTTR_Value'),
        ('D', 'MTBF', '0.0', 'min', 'MTBF_Value'),
        ('F', 'Failure Count', '0', '', 'FailureCount_Value'),
        ('H', 'Supplier On-Time', '0.0', '%', 'SupplierOnTime_Value'),
    ]

    for col, title, value, unit, name in kpi_cards_2:
        title_cell = f'{col}8'
        ws[title_cell] = title
        ws[title_cell].font = Font(bold=True, size=11)
        ws[title_cell].fill = PatternFill('solid', fgColor='E2EFDA')
        ws[title_cell].alignment = Alignment(horizontal='center')

        value_cell = f'{col}9'
        if '.' in value:
            ws[value_cell] = float(value)
            if '%' in unit:
                ws[value_cell].number_format = '0.0"%"'
            else:
                ws[value_cell].number_format = '0.0'
        else:
            ws[value_cell] = int(value)
        ws[value_cell].font = Font(bold=True, size=22, color='2E7D32')
        ws[value_cell].alignment = Alignment(horizontal='center')

        wb.defined_names[name] = DefinedName(name, attr_text=f'Dashboard!${col}$9')

        unit_cell = f'{col}10'
        ws[unit_cell] = unit
        ws[unit_cell].alignment = Alignment(horizontal='center')
        ws[unit_cell].font = Font(size=10, italic=True)

    # Section: Weekly Trend (placeholder for chart)
    ws['B13'] = "WEEKLY OEE TREND"
    ws['B13'].font = Font(bold=True, size=14, color='1F4E79')
    ws.merge_cells('B13:E13')

    # Sample trend data headers
    ws['B15'] = 'Week'
    ws['C15'] = 'OEE %'
    ws['D15'] = 'Target %'

    for cell in ['B15', 'C15', 'D15']:
        ws[cell].font = Font(bold=True)
        ws[cell].fill = PatternFill('solid', fgColor='D9E2F3')

    # Sample data
    sample_weeks = [
        ('W01', 78.5, 85),
        ('W02', 80.2, 85),
        ('W03', 82.1, 85),
        ('W04', 79.8, 85),
    ]

    for i, (week, oee, target) in enumerate(sample_weeks, start=16):
        ws[f'B{i}'] = week
        ws[f'C{i}'] = oee
        ws[f'D{i}'] = target

    # Section: Top 5 Downtime Reasons
    ws['G13'] = "TOP 5 DOWNTIME REASONS"
    ws['G13'].font = Font(bold=True, size=14, color='1F4E79')
    ws.merge_cells('G13:K13')

    ws['G15'] = 'Reason'
    ws['H15'] = 'Duration (min)'
    ws['I15'] = 'Count'
    ws['J15'] = '% of Total'

    for cell in ['G15', 'H15', 'I15', 'J15']:
        ws[cell].font = Font(bold=True)
        ws[cell].fill = PatternFill('solid', fgColor='FCE4D6')

    # Sample data
    sample_reasons = [
        ('Mechanical Failure', 285, 12, 32.5),
        ('Electrical Issue', 185, 8, 21.1),
        ('Sensor Malfunction', 145, 7, 16.5),
        ('PLC Error', 135, 6, 15.4),
        ('Hydraulic Leak', 125, 5, 14.3),
    ]

    for i, (reason, duration, count, pct) in enumerate(sample_reasons, start=16):
        ws[f'G{i}'] = reason
        ws[f'H{i}'] = duration
        ws[f'I{i}'] = count
        ws[f'J{i}'] = pct
        ws[f'J{i}'].number_format = '0.0"%"'

    # Column widths
    for col in ['B', 'C', 'D', 'E', 'F', 'G', 'H', 'I', 'J', 'K']:
        ws.column_dimensions[col].width = 15

    ws.column_dimensions['A'].width = 3
    ws.column_dimensions['G'].width = 20

    return ws


def create_data_sheets(wb):
    """Create data sheets for raw and clean data."""
    sheets = [
        ('Raw_Orders', ['Order_ID', 'Plant', 'Line', 'Product_Code', 'Order_Date',
                        'Due_Date', 'Quantity_Ordered', 'Quantity_Produced',
                        'Quantity_Good', 'Cycle_Time_Sec', 'Status']),
        ('Raw_Downtime', ['Downtime_ID', 'Plant', 'Line', 'Start_Time', 'End_Time',
                          'Duration_Min', 'Reason_Code', 'Reason_Description',
                          'Technician', 'Repair_Time_Min', 'Failure_Type']),
        ('Raw_Suppliers', ['Supplier_ID', 'Supplier_Name', 'Material_Code', 'PO_Number',
                           'Order_Date', 'Expected_Date', 'Actual_Delivery_Date',
                           'Quantity_Ordered', 'Quantity_Delivered', 'Quality_Score']),
        ('Clean_Orders', ['Order_ID', 'Plant', 'Line', 'Product_Code', 'Order_Date',
                          'Quantity_Produced', 'Quantity_Good', 'OEE_Contribution']),
        ('Clean_Downtime', ['Downtime_ID', 'Plant', 'Line', 'Start_Time', 'Duration_Min',
                            'Reason_Code', 'Standard_Reason', 'Category']),
        ('Exceptions', ['Source', 'Record_ID', 'Exception_Type', 'Field', 'Value',
                        'Timestamp', 'Details'])
    ]

    header_fill = PatternFill('solid', fgColor='1F4E79')
    header_font = Font(bold=True, color='FFFFFF')

    for sheet_name, headers in sheets:
        ws = wb.create_sheet(sheet_name)

        for col, header in enumerate(headers, start=1):
            cell = ws.cell(row=1, column=col)
            cell.value = header
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal='center')
            ws.column_dimensions[get_column_letter(col)].width = 18


def create_config_sheet(wb):
    """Create the Config sheet."""
    ws = wb.create_sheet("Config")

    # Title
    ws['B2'] = "CONFIGURATION"
    ws['B2'].font = Font(bold=True, size=16, color='1F4E79')

    # KPI Parameters Section
    ws['B4'] = "KPI Parameters"
    ws['B4'].font = Font(bold=True, size=12)
    ws['B4'].fill = PatternFill('solid', fgColor='D9E2F3')
    ws.merge_cells('B4:D4')

    params = [
        ('Planned Production Time (min/day)', 480),
        ('Default Cycle Time (sec)', 15),
        ('OEE Target (%)', 85),
        ('Availability Target (%)', 90),
        ('Performance Target (%)', 95),
        ('Quality Target (%)', 99),
        ('Supplier On-Time Target (%)', 95),
    ]

    for i, (param, value) in enumerate(params, start=5):
        ws[f'B{i}'] = param
        ws[f'D{i}'] = value

    # Reason Code Mapping Section
    ws['B14'] = "Reason Code Mapping"
    ws['B14'].font = Font(bold=True, size=12)
    ws['B14'].fill = PatternFill('solid', fgColor='E2EFDA')
    ws.merge_cells('B14:E14')

    ws['B15'] = 'SAP Code'
    ws['C15'] = 'Standard Name'
    ws['D15'] = 'Category'
    ws['E15'] = 'Priority'

    for cell in ['B15', 'C15', 'D15', 'E15']:
        ws[cell].font = Font(bold=True)

    mappings = [
        ('RC-001', 'Mechanical Failure', 'Equipment', 'High'),
        ('RC-002', 'Electrical Issue', 'Equipment', 'High'),
        ('RC-003', 'Material Shortage', 'Supply Chain', 'Medium'),
        ('RC-004', 'Quality Check', 'Planned', 'Low'),
        ('RC-005', 'Sensor Malfunction', 'Equipment', 'High'),
        ('RC-006', 'Tooling Change', 'Planned', 'Low'),
        ('RC-007', 'PLC Error', 'Equipment', 'High'),
        ('RC-008', 'Preventive Maintenance', 'Planned', 'Low'),
        ('RC-009', 'Hydraulic Leak', 'Equipment', 'High'),
        ('UNKNOWN', 'Unknown/Unclassified', 'Other', 'Medium'),
    ]

    for i, (code, name, category, priority) in enumerate(mappings, start=16):
        ws[f'B{i}'] = code
        ws[f'C{i}'] = name
        ws[f'D{i}'] = category
        ws[f'E{i}'] = priority

    # Column widths
    ws.column_dimensions['B'].width = 30
    ws.column_dimensions['C'].width = 25
    ws.column_dimensions['D'].width = 15
    ws.column_dimensions['E'].width = 12


def create_logs_sheet(wb):
    """Create the Logs sheet."""
    ws = wb.create_sheet("Logs")

    headers = ['Timestamp', 'Level', 'Category', 'Message', 'User']
    header_fill = PatternFill('solid', fgColor='1F4E79')
    header_font = Font(bold=True, color='FFFFFF')

    for col, header in enumerate(headers, start=1):
        cell = ws.cell(row=1, column=col)
        cell.value = header
        cell.fill = header_fill
        cell.font = header_font
        ws.column_dimensions[get_column_letter(col)].width = 20

    ws.column_dimensions['D'].width = 50  # Message column wider


def main():
    """Create the Excel dashboard file."""
    base_dir = Path(__file__).parent.parent
    output_file = base_dir / "KPI_Dashboard.xlsx"

    print("Creating KPI Dashboard Excel file...")

    wb = Workbook()
    styles = create_styles()

    # Create all sheets
    create_home_sheet(wb, styles)
    create_dashboard_sheet(wb, styles)
    create_data_sheets(wb)
    create_config_sheet(wb)
    create_logs_sheet(wb)

    # Save workbook
    wb.save(output_file)
    print(f"Dashboard created: {output_file}")

    # Note about VBA
    print("\nNOTE: To add VBA functionality:")
    print("1. Open the Excel file")
    print("2. Press Alt+F11 to open VBA editor")
    print("3. Import Module_Main.bas from the excel folder")
    print("4. Save as .xlsm (macro-enabled)")


if __name__ == '__main__':
    main()
