# KPI Automation Toolkit
## Solution Overview

---

### Problem Statement

Manufacturing facilities often rely on manual processes to:
- Export data from SAP systems
- Clean and transform data in Excel
- Calculate KPIs (OEE, MTTR, MTBF)
- Generate weekly reports

This manual workflow is:
- Time-consuming (hours per week)
- Error-prone (manual data manipulation)
- Inconsistent (different analysts, different methods)
- Difficult to audit (no logging)

---

### Solution Approach

**"SAP Export → Automated Pipeline → Excel Dashboard"**

The KPI Automation Toolkit provides:

1. **Automated Data Pipeline** (Python)
   - Ingests SAP export files (CSV/Excel/JSON)
   - Validates data against defined schemas
   - Cleans and transforms data
   - Calculates manufacturing KPIs
   - Generates structured outputs

2. **Excel Dashboard** (VBA)
   - User-friendly control panel
   - One-click data refresh
   - Visual KPI cards and charts
   - Exception tracking

3. **Comprehensive Logging**
   - Run history with timestamps
   - Input file versioning
   - Error tracking
   - User audit trail

---

### Architecture

```
┌─────────────────┐     ┌──────────────────┐     ┌─────────────────┐
│   SAP Exports   │────▶│  Python Pipeline │────▶│ Excel Dashboard │
│  (CSV/XLSX)     │     │                  │     │                 │
└─────────────────┘     └──────────────────┘     └─────────────────┘
                               │
                               ▼
                        ┌──────────────────┐
                        │   Output Files   │
                        │ - KPIs (JSON/CSV)│
                        │ - Exceptions     │
                        │ - Logs           │
                        └──────────────────┘
```

**Key Design Decision:**
- Designed to operate **without SAP GUI scripting**
- Relies on standardized SAP exports (manual or scheduled)
- No IT infrastructure changes required

---

### KPI Definitions

| KPI | Formula | Target |
|-----|---------|--------|
| **OEE** | Availability × Performance × Quality | 85% |
| **Availability** | Operating Time / Planned Time | 90% |
| **Performance** | (Ideal Cycle Time × Total Count) / Operating Time | 95% |
| **Quality** | Good Count / Total Count | 99% |
| **MTTR** | Total Repair Time / Number of Failures | - |
| **MTBF** | Total Operating Time / Number of Failures | - |
| **Supplier On-Time** | On-Time Deliveries / Total Deliveries | 95% |

---

### Data Flow

1. **Input Files** (data/input/)
   - `SAP_Export_Orders.csv` - Production orders
   - `SAP_Export_Downtime.csv` - Downtime records
   - `Suppliers.csv` - Supplier deliveries
   - `Audit_List.json` - Audit checklist (optional)

2. **Processing**
   - Schema validation
   - Duplicate removal
   - Date normalization
   - Missing value handling
   - Reason code mapping

3. **Output Files** (data/output/)
   - `output_kpis.json` - Complete KPI summary
   - `output_kpis.csv` - KPIs for Excel import
   - `output_weekly_trends.csv` - Weekly OEE trends
   - `output_downtime_reasons.csv` - Pareto analysis
   - `output_exceptions.csv` - Data quality issues

---

### Exception Handling

The system captures and reports:

| Exception Type | Description | Action |
|----------------|-------------|--------|
| SCHEMA_MISMATCH | Missing required columns | Abort with error |
| MISSING_VALUE | Null in required field | Log + continue |
| NEGATIVE_DURATION | Invalid time values | Move to exceptions |
| DUPLICATE | Repeated record IDs | Remove duplicates |

---

### Logging

Every pipeline run generates:

```json
{
  "run_id": "ABC12345",
  "start_time": "2025-01-23T09:00:00",
  "end_time": "2025-01-23T09:00:15",
  "duration_seconds": 15.2,
  "user": "john.smith",
  "status": "SUCCESS",
  "input_files": {
    "SAP_Export_Orders.csv": "2025-01-23T08:30:00"
  },
  "errors": [],
  "warnings": ["1 duplicate removed"]
}
```

---

### Limitations & Future Enhancements

**Current Limitations:**
- No real-time SAP connection (by design)
- Single-user Excel file
- Manual export trigger required

**Potential Enhancements:**
- Power Automate integration for notifications
- SharePoint deployment for multi-user access
- Scheduled Python execution via Task Scheduler
- Power BI dashboard alternative

---

### Technology Stack

| Component | Technology |
|-----------|------------|
| Data Processing | Python 3.10+ (pandas, numpy) |
| User Interface | Excel VBA |
| Data Storage | CSV, JSON, Excel |
| Configuration | JSON |

---

### Contact

**Author:** KPI Automation Toolkit
**Version:** 1.0.0
**Last Updated:** January 2025
