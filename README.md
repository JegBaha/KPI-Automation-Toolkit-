# KPI Automation Toolkit

Automated manufacturing KPI calculation system that transforms SAP exports into actionable dashboards.

## Features

- **Automated Data Pipeline**: Python-based ETL for SAP export processing
- **Excel Dashboard**: VBA-powered user interface with one-click refresh
- **KPI Calculations**: OEE, MTTR, MTBF, Supplier Performance
- **Exception Tracking**: Automatic detection of data quality issues
- **Comprehensive Logging**: Full audit trail of all operations

## Quick Start

### Prerequisites

- Python 3.10 or higher
- Microsoft Excel (with macros enabled)
- Required Python packages:
  ```
  pip install pandas numpy openpyxl
  ```

### Installation

1. Clone or download this repository
2. Install Python dependencies:
   ```bash
   pip install -r requirements.txt
   ```
3. Open `KPI_Dashboard.xlsx` in Excel
4. Enable macros when prompted

### Running the Pipeline

#### Option 1: From Excel (Recommended)
1. Open `KPI_Dashboard.xlsx`
2. Go to "Home" sheet
3. Select filters (Line, Date Range)
4. Click "Import/Update Data"

#### Option 2: From Command Line
```bash
python src/pipeline.py --base-dir "." --line LINE-A --start 2025-01-01 --end 2025-01-31
```

**Parameters:**
- `--base-dir`: Project root directory
- `--line`: Filter by production line (LINE-A, LINE-B, etc. or ALL)
- `--start`: Start date (YYYY-MM-DD)
- `--end`: End date (YYYY-MM-DD)

## Project Structure

```
KpiAutomation/
├── data/
│   ├── input/                  # Place SAP exports here
│   │   ├── SAP_Export_Orders.csv
│   │   ├── SAP_Export_Downtime.csv
│   │   ├── Suppliers.csv
│   │   └── Audit_List.json
│   └── output/                 # Generated outputs
│       ├── output_kpis.json
│       ├── output_kpis.csv
│       ├── output_weekly_trends.csv
│       ├── output_downtime_reasons.csv
│       └── output_exceptions.csv
├── src/
│   ├── pipeline.py             # Main data pipeline
│   └── config.json             # KPI parameters & mappings
├── excel/
│   ├── Module_Main.bas         # VBA module for Excel
│   └── create_dashboard.py     # Dashboard generator
├── logs/                       # Pipeline run logs
├── docs/
│   └── Solution_Overview.md    # Technical documentation
├── KPI_Dashboard.xlsx          # Main Excel dashboard
├── requirements.txt            # Python dependencies
└── README.md
```

## Input File Formats

### SAP_Export_Orders.csv
```csv
Order_ID,Plant,Line,Product_Code,Order_Date,Due_Date,Quantity_Ordered,Quantity_Produced,Quantity_Good,Cycle_Time_Sec,Planned_Time_Min,Actual_Time_Min,Status
ORD-2025-001,PLT-01,LINE-A,PRD-1001,2025-01-06,2025-01-06,500,498,485,12,600,590,Completed
```

### SAP_Export_Downtime.csv
```csv
Downtime_ID,Plant,Line,Start_Time,End_Time,Duration_Min,Reason_Code,Reason_Description,Technician,Repair_Time_Min,Failure_Type
DT-2025-001,PLT-01,LINE-A,2025-01-06 09:15:00,2025-01-06 09:45:00,30,RC-001,Mechanical Failure,John Smith,25,Breakdown
```

### Suppliers.csv
```csv
Supplier_ID,Supplier_Name,Material_Code,PO_Number,Order_Date,Expected_Date,Actual_Delivery_Date,Quantity_Ordered,Quantity_Delivered,Quality_Score,Country
SUP-001,Alpha Components GmbH,MAT-1001,PO-2025-0001,2025-01-02,2025-01-06,2025-01-06,1000,1000,98.5,Germany
```

## KPI Definitions

| KPI | Formula | Description |
|-----|---------|-------------|
| OEE | A × P × Q | Overall Equipment Effectiveness |
| Availability | Operating Time / Planned Time | Equipment uptime |
| Performance | (Ideal Cycle × Count) / Op. Time | Speed efficiency |
| Quality | Good Units / Total Units | First-pass yield |
| MTTR | Repair Time / Failures | Mean Time To Repair |
| MTBF | Operating Time / Failures | Mean Time Between Failures |

## Configuration

Edit `src/config.json` to customize:

- **KPI Targets**: OEE, Availability, Performance thresholds
- **Ideal Cycle Times**: Per product code
- **Reason Code Mapping**: SAP codes to standard categories
- **Validation Rules**: Required columns, date formats

## Excel Dashboard

### Home Sheet
- Filter selection (Line, Dates, Supplier)
- Action buttons for pipeline control
- Quick stats from last run

### Dashboard Sheet
- KPI cards with visual indicators
- Weekly OEE trend chart
- Top 5 downtime reasons (Pareto)
- Supplier performance summary

### Data Sheets
- Raw_Orders, Raw_Downtime, Raw_Suppliers
- Clean_* sheets (processed data)
- Exceptions sheet (data quality issues)

## Adding VBA to Excel

1. Open `KPI_Dashboard.xlsx`
2. Press `Alt+F11` to open VBA editor
3. Right-click on project → Import File
4. Select `excel/Module_Main.bas`
5. Save as `.xlsm` (macro-enabled workbook)
6. Assign macros to buttons on Home sheet

## Troubleshooting

### "Python not found" error
- Ensure Python is in system PATH
- Or update `PYTHON_EXE` constant in VBA module

### "Module not found" error
```bash
pip install pandas numpy openpyxl
```

### Excel shows old data
- Click "Import/Update Data" to refresh
- Check `logs/latest_run.json` for errors

## IT Compliance

This toolkit is designed to operate **without SAP GUI scripting**:
- Uses only standardized SAP export files
- No direct SAP system connections
- No IT infrastructure changes required
- All processing happens locally

## License

Internal use only. Created for manufacturing KPI automation.

## Version History

- **1.0.0** (2025-01): Initial release
  - Core pipeline functionality
  - Excel dashboard with VBA
  - OEE, MTTR, MTBF calculations
  - Supplier performance tracking
