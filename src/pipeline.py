#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
KPI Automation Pipeline
=======================
Processes SAP exports to calculate manufacturing KPIs including OEE, MTTR, MTBF,
and supplier performance metrics.

Designed to operate without SAP GUI scripting; relies on standardized SAP exports.

Author: KPI Automation Toolkit
Version: 1.0.0
"""

import argparse
import json
import os
import sys
from datetime import datetime
from pathlib import Path
from typing import Dict, List, Optional, Tuple, Any
import uuid

import pandas as pd
import numpy as np


class NumpyEncoder(json.JSONEncoder):
    """Custom JSON encoder for numpy types."""
    def default(self, obj):
        if isinstance(obj, (np.integer, np.int64, np.int32)):
            return int(obj)
        if isinstance(obj, (np.floating, np.float64, np.float32)):
            return float(obj)
        if isinstance(obj, np.ndarray):
            return obj.tolist()
        if pd.isna(obj):
            return None
        return super().default(obj)


class PipelineLogger:
    """Handles logging for pipeline runs."""

    def __init__(self, log_dir: Path):
        self.log_dir = log_dir
        self.log_dir.mkdir(parents=True, exist_ok=True)
        self.run_id = str(uuid.uuid4())[:8].upper()
        self.start_time = datetime.now()
        self.logs: List[Dict] = []
        self.errors: List[str] = []
        self.warnings: List[str] = []

    def log(self, message: str, level: str = "INFO"):
        """Add a log entry."""
        entry = {
            "timestamp": datetime.now().isoformat(),
            "level": level,
            "message": message
        }
        self.logs.append(entry)
        print(f"[{level}] {message}")

    def error(self, message: str):
        """Log an error."""
        self.errors.append(message)
        self.log(message, "ERROR")

    def warning(self, message: str):
        """Log a warning."""
        self.warnings.append(message)
        self.log(message, "WARNING")

    def save_run_log(self, status: str, input_files: Dict[str, str],
                     output_files: List[str], user: str = "system") -> Dict:
        """Save the run log to JSON file."""
        end_time = datetime.now()
        duration = (end_time - self.start_time).total_seconds()

        run_log = {
            "run_id": self.run_id,
            "start_time": self.start_time.isoformat(),
            "end_time": end_time.isoformat(),
            "duration_seconds": round(duration, 2),
            "user": user,
            "status": status,
            "input_files": input_files,
            "output_files": output_files,
            "errors": self.errors,
            "warnings": self.warnings,
            "log_entries": self.logs
        }

        log_file = self.log_dir / f"run_log_{self.run_id}.json"
        with open(log_file, 'w', encoding='utf-8') as f:
            json.dump(run_log, f, indent=2, ensure_ascii=False, cls=NumpyEncoder)

        # Also update latest run log
        latest_log = self.log_dir / "latest_run.json"
        with open(latest_log, 'w', encoding='utf-8') as f:
            json.dump(run_log, f, indent=2, ensure_ascii=False, cls=NumpyEncoder)

        return run_log


class DataValidator:
    """Validates input data against schema requirements."""

    def __init__(self, config: Dict, logger: PipelineLogger):
        self.config = config
        self.logger = logger
        self.exceptions: List[Dict] = []

    def validate_columns(self, df: pd.DataFrame, required_cols: List[str],
                        source: str) -> bool:
        """Check if required columns exist."""
        missing = set(required_cols) - set(df.columns)
        if missing:
            self.logger.error(f"Schema mismatch in {source}: Missing columns {missing}")
            self.exceptions.append({
                "source": source,
                "type": "SCHEMA_MISMATCH",
                "details": f"Missing columns: {list(missing)}",
                "timestamp": datetime.now().isoformat()
            })
            return False
        return True

    def validate_dates(self, df: pd.DataFrame, date_cols: List[str],
                      source: str) -> pd.DataFrame:
        """Normalize and validate date columns."""
        for col in date_cols:
            if col not in df.columns:
                continue
            try:
                df[col] = pd.to_datetime(df[col], errors='coerce')
                invalid_count = df[col].isna().sum()
                if invalid_count > 0:
                    self.logger.warning(f"{invalid_count} invalid dates in {source}.{col}")
            except Exception as e:
                self.logger.warning(f"Date parsing issue in {source}.{col}: {e}")
        return df

    def get_exceptions(self) -> List[Dict]:
        """Return collected exceptions."""
        return self.exceptions


class DataIngester:
    """Handles data ingestion from various sources."""

    def __init__(self, input_dir: Path, logger: PipelineLogger):
        self.input_dir = input_dir
        self.logger = logger
        self.file_info: Dict[str, str] = {}

    def read_csv(self, filename: str) -> Optional[pd.DataFrame]:
        """Read a CSV file."""
        filepath = self.input_dir / filename
        if not filepath.exists():
            self.logger.error(f"File not found: {filename}")
            return None
        try:
            df = pd.read_csv(filepath, encoding='utf-8')
            mod_time = datetime.fromtimestamp(filepath.stat().st_mtime).isoformat()
            self.file_info[filename] = mod_time
            self.logger.log(f"Loaded {filename}: {len(df)} rows")
            return df
        except Exception as e:
            self.logger.error(f"Error reading {filename}: {e}")
            return None

    def read_excel(self, filename: str, sheet_name: str = None) -> Optional[pd.DataFrame]:
        """Read an Excel file."""
        filepath = self.input_dir / filename
        if not filepath.exists():
            # Try CSV fallback
            csv_name = filename.replace('.xlsx', '.csv').replace('.xls', '.csv')
            return self.read_csv(csv_name)
        try:
            df = pd.read_excel(filepath, sheet_name=sheet_name)
            mod_time = datetime.fromtimestamp(filepath.stat().st_mtime).isoformat()
            self.file_info[filename] = mod_time
            self.logger.log(f"Loaded {filename}: {len(df)} rows")
            return df
        except Exception as e:
            self.logger.error(f"Error reading {filename}: {e}")
            return None

    def read_json(self, filename: str) -> Optional[Dict]:
        """Read a JSON file."""
        filepath = self.input_dir / filename
        if not filepath.exists():
            self.logger.warning(f"Optional file not found: {filename}")
            return None
        try:
            with open(filepath, 'r', encoding='utf-8') as f:
                data = json.load(f)
            mod_time = datetime.fromtimestamp(filepath.stat().st_mtime).isoformat()
            self.file_info[filename] = mod_time
            self.logger.log(f"Loaded {filename}")
            return data
        except Exception as e:
            self.logger.error(f"Error reading {filename}: {e}")
            return None


class DataCleaner:
    """Cleans and transforms raw data."""

    def __init__(self, config: Dict, logger: PipelineLogger, validator: DataValidator):
        self.config = config
        self.logger = logger
        self.validator = validator

    def clean_orders(self, df: pd.DataFrame) -> Tuple[pd.DataFrame, pd.DataFrame]:
        """Clean orders data."""
        exceptions = []

        # Remove duplicates
        initial_count = len(df)
        df = df.drop_duplicates(subset=['Order_ID'])
        dup_count = initial_count - len(df)
        if dup_count > 0:
            self.logger.warning(f"Removed {dup_count} duplicate orders")

        # Handle missing values
        for col in ['Quantity_Produced', 'Quantity_Good']:
            if col in df.columns:
                null_mask = df[col].isna()
                if null_mask.any():
                    exc_rows = df[null_mask].copy()
                    exc_rows['exception_type'] = 'MISSING_VALUE'
                    exc_rows['exception_field'] = col
                    exceptions.append(exc_rows)
                    self.logger.warning(f"{null_mask.sum()} orders with missing {col}")

        # Validate cycle times (no negative values)
        if 'Cycle_Time_Sec' in df.columns:
            negative_mask = df['Cycle_Time_Sec'] < 0
            if negative_mask.any():
                exc_rows = df[negative_mask].copy()
                exc_rows['exception_type'] = 'NEGATIVE_VALUE'
                exc_rows['exception_field'] = 'Cycle_Time_Sec'
                exceptions.append(exc_rows)
                self.logger.warning(f"{negative_mask.sum()} orders with negative cycle time")
                # Remove from clean data
                df = df[~negative_mask]

        # Parse dates
        for col in ['Order_Date', 'Due_Date']:
            if col in df.columns:
                df[col] = pd.to_datetime(df[col], errors='coerce')

        exception_df = pd.concat(exceptions) if exceptions else pd.DataFrame()
        return df, exception_df

    def clean_downtime(self, df: pd.DataFrame) -> Tuple[pd.DataFrame, pd.DataFrame]:
        """Clean downtime data."""
        exceptions = []

        # Remove duplicates
        initial_count = len(df)
        df = df.drop_duplicates(subset=['Downtime_ID'])
        dup_count = initial_count - len(df)
        if dup_count > 0:
            self.logger.warning(f"Removed {dup_count} duplicate downtime records")

        # Handle empty reason codes
        if 'Reason_Code' in df.columns:
            empty_mask = df['Reason_Code'].isna() | (df['Reason_Code'] == '')
            if empty_mask.any():
                df.loc[empty_mask, 'Reason_Code'] = 'UNKNOWN'
                self.logger.warning(f"Set {empty_mask.sum()} empty reason codes to UNKNOWN")

        # Validate duration (no negative values)
        if 'Duration_Min' in df.columns:
            negative_mask = df['Duration_Min'] < 0
            if negative_mask.any():
                exc_rows = df[negative_mask].copy()
                exc_rows['exception_type'] = 'NEGATIVE_DURATION'
                exc_rows['exception_field'] = 'Duration_Min'
                exceptions.append(exc_rows)
                self.logger.warning(f"{negative_mask.sum()} records with negative duration")
                df = df[~negative_mask]

        # Parse datetime columns
        for col in ['Start_Time', 'End_Time']:
            if col in df.columns:
                df[col] = pd.to_datetime(df[col], errors='coerce')

        exception_df = pd.concat(exceptions) if exceptions else pd.DataFrame()
        return df, exception_df

    def clean_suppliers(self, df: pd.DataFrame) -> Tuple[pd.DataFrame, pd.DataFrame]:
        """Clean supplier data."""
        exceptions = []

        # Remove duplicates
        initial_count = len(df)
        df = df.drop_duplicates(subset=['PO_Number'])
        dup_count = initial_count - len(df)
        if dup_count > 0:
            self.logger.warning(f"Removed {dup_count} duplicate POs")

        # Parse dates
        for col in ['Order_Date', 'Expected_Date', 'Actual_Delivery_Date']:
            if col in df.columns:
                df[col] = pd.to_datetime(df[col], errors='coerce')

        # Calculate delay days
        if 'Expected_Date' in df.columns and 'Actual_Delivery_Date' in df.columns:
            df['Delay_Days'] = (df['Actual_Delivery_Date'] - df['Expected_Date']).dt.days
            df['On_Time'] = df['Delay_Days'] <= 0

        exception_df = pd.concat(exceptions) if exceptions else pd.DataFrame()
        return df, exception_df


class KPICalculator:
    """Calculates manufacturing KPIs."""

    def __init__(self, config: Dict, logger: PipelineLogger):
        self.config = config
        self.logger = logger
        self.kpi_params = config.get('kpi_parameters', {})

    def calculate_oee(self, orders_df: pd.DataFrame, downtime_df: pd.DataFrame,
                     line: str = None, start_date: str = None,
                     end_date: str = None) -> Dict[str, Any]:
        """Calculate OEE metrics."""
        self.logger.log("Calculating OEE metrics...")

        # Filter by line and date if specified
        orders = orders_df.copy()
        downtime = downtime_df.copy()

        if line and line != 'ALL':
            orders = orders[orders['Line'] == line]
            downtime = downtime[downtime['Line'] == line]

        if start_date:
            start = pd.to_datetime(start_date)
            if 'Order_Date' in orders.columns:
                orders = orders[orders['Order_Date'] >= start]
            if 'Start_Time' in downtime.columns:
                downtime = downtime[downtime['Start_Time'] >= start]

        if end_date:
            end = pd.to_datetime(end_date)
            if 'Order_Date' in orders.columns:
                orders = orders[orders['Order_Date'] <= end]
            if 'Start_Time' in downtime.columns:
                downtime = downtime[downtime['Start_Time'] <= end]

        if orders.empty:
            self.logger.warning("No orders data for OEE calculation")
            return {}

        # Calculate components
        # Planned Time (minutes)
        planned_time = orders['Planned_Time_Min'].sum() if 'Planned_Time_Min' in orders.columns else 0

        # Downtime (unplanned only)
        unplanned_downtime = downtime[downtime['Failure_Type'] == 'Breakdown']['Duration_Min'].sum() \
            if 'Failure_Type' in downtime.columns else downtime['Duration_Min'].sum()

        # Operating Time
        operating_time = planned_time - unplanned_downtime

        # Availability
        availability = operating_time / planned_time if planned_time > 0 else 0

        # Performance
        total_count = orders['Quantity_Produced'].sum() if 'Quantity_Produced' in orders.columns else 0

        # Get ideal cycle time (weighted average)
        ideal_cycle_times = self.kpi_params.get('ideal_cycle_times', {'default': 15})
        default_cycle = ideal_cycle_times.get('default', 15)

        # Calculate ideal production time
        ideal_time = 0
        for _, row in orders.iterrows():
            product = row.get('Product_Code', '')
            cycle = ideal_cycle_times.get(product, default_cycle)
            qty = row.get('Quantity_Produced', 0) or 0
            ideal_time += (cycle * qty) / 60  # Convert seconds to minutes

        performance = ideal_time / operating_time if operating_time > 0 else 0
        performance = min(performance, 1.0)  # Cap at 100%

        # Quality
        good_count = orders['Quantity_Good'].sum() if 'Quantity_Good' in orders.columns else 0
        quality = good_count / total_count if total_count > 0 else 0

        # OEE
        oee = availability * performance * quality

        return {
            'planned_time_min': round(planned_time, 2),
            'operating_time_min': round(operating_time, 2),
            'unplanned_downtime_min': round(unplanned_downtime, 2),
            'total_count': int(total_count),
            'good_count': int(good_count),
            'availability_pct': round(availability * 100, 2),
            'performance_pct': round(performance * 100, 2),
            'quality_pct': round(quality * 100, 2),
            'oee_pct': round(oee * 100, 2)
        }

    def calculate_mttr_mtbf(self, downtime_df: pd.DataFrame,
                           line: str = None) -> Dict[str, float]:
        """Calculate MTTR and MTBF."""
        self.logger.log("Calculating MTTR/MTBF...")

        df = downtime_df.copy()

        if line and line != 'ALL':
            df = df[df['Line'] == line]

        # Filter to breakdowns only
        if 'Failure_Type' in df.columns:
            breakdowns = df[df['Failure_Type'] == 'Breakdown']
        else:
            breakdowns = df

        if breakdowns.empty:
            return {'mttr_min': 0, 'mtbf_min': 0, 'failure_count': 0}

        # MTTR = Total Repair Time / Number of Failures
        total_repair_time = breakdowns['Repair_Time_Min'].sum() if 'Repair_Time_Min' in breakdowns.columns else 0
        failure_count = len(breakdowns)
        mttr = total_repair_time / failure_count if failure_count > 0 else 0

        # MTBF = Total Operating Time / Number of Failures
        # Estimate operating time from date range
        if 'Start_Time' in breakdowns.columns:
            date_range = (breakdowns['Start_Time'].max() - breakdowns['Start_Time'].min()).total_seconds() / 60
            operating_time = max(date_range, self.kpi_params.get('planned_production_time_minutes', 480))
        else:
            operating_time = self.kpi_params.get('planned_production_time_minutes', 480) * len(breakdowns)

        mtbf = operating_time / failure_count if failure_count > 0 else 0

        return {
            'mttr_min': round(mttr, 2),
            'mtbf_min': round(mtbf, 2),
            'failure_count': failure_count,
            'total_repair_time_min': round(total_repair_time, 2)
        }

    def analyze_downtime_reasons(self, downtime_df: pd.DataFrame,
                                top_n: int = 5) -> List[Dict]:
        """Analyze top downtime reasons (Pareto)."""
        self.logger.log("Analyzing downtime reasons...")

        if downtime_df.empty or 'Reason_Code' not in downtime_df.columns:
            return []

        # Get reason code mapping
        reason_mapping = self.config.get('reason_code_mapping', {})

        # Group by reason
        reason_stats = downtime_df.groupby('Reason_Code').agg({
            'Duration_Min': 'sum',
            'Downtime_ID': 'count'
        }).reset_index()
        reason_stats.columns = ['reason_code', 'total_duration_min', 'occurrence_count']

        # Calculate percentages
        total_duration = reason_stats['total_duration_min'].sum()
        reason_stats['duration_pct'] = (reason_stats['total_duration_min'] / total_duration * 100).round(2)

        # Add standard names
        reason_stats['reason_name'] = reason_stats['reason_code'].apply(
            lambda x: reason_mapping.get(x, {}).get('standard_name', x)
        )
        reason_stats['category'] = reason_stats['reason_code'].apply(
            lambda x: reason_mapping.get(x, {}).get('category', 'Other')
        )

        # Sort by duration and get top N
        reason_stats = reason_stats.sort_values('total_duration_min', ascending=False)

        # Calculate cumulative percentage for Pareto
        reason_stats['cumulative_pct'] = reason_stats['duration_pct'].cumsum()

        return reason_stats.head(top_n).to_dict('records')

    def calculate_supplier_kpis(self, suppliers_df: pd.DataFrame) -> Dict[str, Any]:
        """Calculate supplier performance KPIs."""
        self.logger.log("Calculating supplier KPIs...")

        if suppliers_df.empty:
            return {}

        df = suppliers_df.copy()

        # Overall on-time delivery
        on_time_count = df['On_Time'].sum() if 'On_Time' in df.columns else 0
        total_deliveries = len(df)
        on_time_pct = (on_time_count / total_deliveries * 100) if total_deliveries > 0 else 0

        # Average delay (for late deliveries)
        if 'Delay_Days' in df.columns:
            late_deliveries = df[df['Delay_Days'] > 0]
            avg_delay = late_deliveries['Delay_Days'].mean() if not late_deliveries.empty else 0
        else:
            avg_delay = 0

        # Supplier-level stats
        supplier_stats = df.groupby('Supplier_ID').agg({
            'Supplier_Name': 'first',
            'On_Time': 'mean',
            'Delay_Days': 'mean',
            'Quality_Score': 'mean',
            'PO_Number': 'count'
        }).reset_index()
        supplier_stats.columns = ['supplier_id', 'supplier_name', 'on_time_rate',
                                  'avg_delay_days', 'avg_quality_score', 'order_count']
        supplier_stats['on_time_pct'] = (supplier_stats['on_time_rate'] * 100).round(2)

        # Top delayed suppliers
        top_delayed = supplier_stats.nlargest(5, 'avg_delay_days')[
            ['supplier_id', 'supplier_name', 'avg_delay_days', 'on_time_pct']
        ].to_dict('records')

        # Best performers
        best_performers = supplier_stats.nlargest(5, 'on_time_pct')[
            ['supplier_id', 'supplier_name', 'on_time_pct', 'avg_quality_score']
        ].to_dict('records')

        return {
            'overall_on_time_pct': round(on_time_pct, 2),
            'avg_delay_days': round(avg_delay, 2),
            'total_deliveries': total_deliveries,
            'on_time_deliveries': int(on_time_count),
            'supplier_count': len(supplier_stats),
            'top_delayed_suppliers': top_delayed,
            'best_performers': best_performers
        }

    def calculate_weekly_trends(self, orders_df: pd.DataFrame,
                               downtime_df: pd.DataFrame) -> List[Dict]:
        """Calculate weekly KPI trends."""
        self.logger.log("Calculating weekly trends...")

        if orders_df.empty:
            return []

        orders = orders_df.copy()

        if 'Order_Date' not in orders.columns:
            return []

        # Add week number
        orders['Week'] = orders['Order_Date'].dt.isocalendar().week
        orders['Year'] = orders['Order_Date'].dt.isocalendar().year

        weekly_trends = []

        for (year, week), group in orders.groupby(['Year', 'Week']):
            week_start = group['Order_Date'].min()
            week_end = group['Order_Date'].max()

            # Filter downtime for this week
            week_downtime = downtime_df[
                (downtime_df['Start_Time'] >= week_start) &
                (downtime_df['Start_Time'] <= week_end)
            ] if 'Start_Time' in downtime_df.columns else pd.DataFrame()

            # Calculate weekly OEE
            oee_metrics = self.calculate_oee(group, week_downtime)

            weekly_trends.append({
                'year': int(year),
                'week': int(week),
                'week_start': week_start.strftime('%Y-%m-%d'),
                'week_end': week_end.strftime('%Y-%m-%d'),
                'orders_count': len(group),
                'total_produced': int(group['Quantity_Produced'].sum()) if 'Quantity_Produced' in group.columns else 0,
                **oee_metrics
            })

        return sorted(weekly_trends, key=lambda x: (x['year'], x['week']))


class Pipeline:
    """Main pipeline orchestrator."""

    def __init__(self, base_dir: Path, line: str = None,
                 start_date: str = None, end_date: str = None):
        self.base_dir = base_dir
        self.input_dir = base_dir / 'data' / 'input'
        self.output_dir = base_dir / 'data' / 'output'
        self.log_dir = base_dir / 'logs'
        self.config_file = base_dir / 'src' / 'config.json'

        self.line = line or 'ALL'
        self.start_date = start_date
        self.end_date = end_date

        self.output_dir.mkdir(parents=True, exist_ok=True)

        # Initialize components
        self.logger = PipelineLogger(self.log_dir)
        self.config = self._load_config()
        self.ingester = DataIngester(self.input_dir, self.logger)
        self.validator = DataValidator(self.config, self.logger)
        self.cleaner = DataCleaner(self.config, self.logger, self.validator)
        self.calculator = KPICalculator(self.config, self.logger)

    def _load_config(self) -> Dict:
        """Load configuration file."""
        try:
            with open(self.config_file, 'r', encoding='utf-8') as f:
                return json.load(f)
        except Exception as e:
            self.logger.warning(f"Could not load config: {e}. Using defaults.")
            return {}

    def run(self) -> bool:
        """Execute the full pipeline."""
        self.logger.log(f"Starting pipeline run {self.logger.run_id}")
        self.logger.log(f"Filters: Line={self.line}, Start={self.start_date}, End={self.end_date}")

        output_files = []
        all_exceptions = []

        try:
            # ========== INGEST ==========
            self.logger.log("=" * 50)
            self.logger.log("PHASE 1: DATA INGESTION")
            self.logger.log("=" * 50)

            orders_raw = self.ingester.read_csv('SAP_Export_Orders.csv')
            downtime_raw = self.ingester.read_csv('SAP_Export_Downtime.csv')
            suppliers_raw = self.ingester.read_excel('Suppliers.xlsx')
            audit_data = self.ingester.read_json('Audit_List.json')

            if orders_raw is None or downtime_raw is None:
                self.logger.error("Critical input files missing. Aborting.")
                self._save_failed_run()
                return False

            # ========== VALIDATE ==========
            self.logger.log("=" * 50)
            self.logger.log("PHASE 2: DATA VALIDATION")
            self.logger.log("=" * 50)

            required = self.config.get('data_validation', {}).get('required_columns', {})

            self.validator.validate_columns(orders_raw, required.get('orders', []), 'orders')
            self.validator.validate_columns(downtime_raw, required.get('downtime', []), 'downtime')
            if suppliers_raw is not None:
                self.validator.validate_columns(suppliers_raw, required.get('suppliers', []), 'suppliers')

            # ========== CLEAN ==========
            self.logger.log("=" * 50)
            self.logger.log("PHASE 3: DATA CLEANING")
            self.logger.log("=" * 50)

            orders_clean, orders_exc = self.cleaner.clean_orders(orders_raw)
            downtime_clean, downtime_exc = self.cleaner.clean_downtime(downtime_raw)

            if suppliers_raw is not None:
                suppliers_clean, suppliers_exc = self.cleaner.clean_suppliers(suppliers_raw)
            else:
                suppliers_clean = pd.DataFrame()
                suppliers_exc = pd.DataFrame()

            # Collect exceptions
            for exc_df, source in [(orders_exc, 'orders'), (downtime_exc, 'downtime'),
                                   (suppliers_exc, 'suppliers')]:
                if not exc_df.empty:
                    exc_df['source'] = source
                    all_exceptions.append(exc_df)

            # ========== CALCULATE KPIs ==========
            self.logger.log("=" * 50)
            self.logger.log("PHASE 4: KPI CALCULATION")
            self.logger.log("=" * 50)

            # OEE
            oee_metrics = self.calculator.calculate_oee(
                orders_clean, downtime_clean,
                self.line, self.start_date, self.end_date
            )

            # MTTR/MTBF
            mttr_mtbf = self.calculator.calculate_mttr_mtbf(downtime_clean, self.line)

            # Downtime analysis
            top_reasons = self.calculator.analyze_downtime_reasons(downtime_clean)

            # Supplier KPIs
            supplier_kpis = self.calculator.calculate_supplier_kpis(suppliers_clean)

            # Weekly trends
            weekly_trends = self.calculator.calculate_weekly_trends(orders_clean, downtime_clean)

            # ========== OUTPUT ==========
            self.logger.log("=" * 50)
            self.logger.log("PHASE 5: GENERATING OUTPUT")
            self.logger.log("=" * 50)

            # Compile KPIs
            kpi_summary = {
                'run_id': self.logger.run_id,
                'generated_at': datetime.now().isoformat(),
                'filters': {
                    'line': self.line,
                    'start_date': self.start_date,
                    'end_date': self.end_date
                },
                'oee': oee_metrics,
                'mttr_mtbf': mttr_mtbf,
                'top_downtime_reasons': top_reasons,
                'supplier_performance': supplier_kpis,
                'weekly_trends': weekly_trends
            }

            # Save KPI summary
            kpi_file = self.output_dir / 'output_kpis.json'
            with open(kpi_file, 'w', encoding='utf-8') as f:
                json.dump(kpi_summary, f, indent=2, ensure_ascii=False, cls=NumpyEncoder)
            output_files.append(str(kpi_file))
            self.logger.log(f"Saved: {kpi_file}")

            # Save KPIs as CSV (for Excel import)
            kpi_flat = []
            kpi_flat.append({'metric': 'OEE', 'value': oee_metrics.get('oee_pct', 0), 'unit': '%'})
            kpi_flat.append({'metric': 'Availability', 'value': oee_metrics.get('availability_pct', 0), 'unit': '%'})
            kpi_flat.append({'metric': 'Performance', 'value': oee_metrics.get('performance_pct', 0), 'unit': '%'})
            kpi_flat.append({'metric': 'Quality', 'value': oee_metrics.get('quality_pct', 0), 'unit': '%'})
            kpi_flat.append({'metric': 'MTTR', 'value': mttr_mtbf.get('mttr_min', 0), 'unit': 'min'})
            kpi_flat.append({'metric': 'MTBF', 'value': mttr_mtbf.get('mtbf_min', 0), 'unit': 'min'})
            kpi_flat.append({'metric': 'Failure_Count', 'value': mttr_mtbf.get('failure_count', 0), 'unit': 'count'})
            kpi_flat.append({'metric': 'Supplier_OnTime', 'value': supplier_kpis.get('overall_on_time_pct', 0), 'unit': '%'})

            kpi_csv = pd.DataFrame(kpi_flat)
            kpi_csv_file = self.output_dir / 'output_kpis.csv'
            kpi_csv.to_csv(kpi_csv_file, index=False)
            output_files.append(str(kpi_csv_file))

            # Save weekly trends
            if weekly_trends:
                trends_df = pd.DataFrame(weekly_trends)
                trends_file = self.output_dir / 'output_weekly_trends.csv'
                trends_df.to_csv(trends_file, index=False)
                output_files.append(str(trends_file))
                self.logger.log(f"Saved: {trends_file}")

            # Save top downtime reasons
            if top_reasons:
                reasons_df = pd.DataFrame(top_reasons)
                reasons_file = self.output_dir / 'output_downtime_reasons.csv'
                reasons_df.to_csv(reasons_file, index=False)
                output_files.append(str(reasons_file))
                self.logger.log(f"Saved: {reasons_file}")

            # Save exceptions
            if all_exceptions:
                exceptions_df = pd.concat(all_exceptions, ignore_index=True)
            else:
                exceptions_df = pd.DataFrame(self.validator.get_exceptions())

            exc_file = self.output_dir / 'output_exceptions.csv'
            exceptions_df.to_csv(exc_file, index=False)
            output_files.append(str(exc_file))
            self.logger.log(f"Saved: {exc_file} ({len(exceptions_df)} exceptions)")

            # Save clean data for Excel
            orders_clean.to_csv(self.output_dir / 'clean_orders.csv', index=False)
            downtime_clean.to_csv(self.output_dir / 'clean_downtime.csv', index=False)
            if not suppliers_clean.empty:
                suppliers_clean.to_csv(self.output_dir / 'clean_suppliers.csv', index=False)

            # ========== FINISH ==========
            self.logger.log("=" * 50)
            self.logger.log("PIPELINE COMPLETED SUCCESSFULLY")
            self.logger.log("=" * 50)

            # Save run log
            run_log = self.logger.save_run_log(
                status="SUCCESS",
                input_files=self.ingester.file_info,
                output_files=output_files,
                user=os.environ.get('USERNAME', 'system')
            )

            # Print summary
            print("\n" + "=" * 50)
            print("KPI SUMMARY")
            print("=" * 50)
            print(f"OEE: {oee_metrics.get('oee_pct', 0):.1f}%")
            print(f"  - Availability: {oee_metrics.get('availability_pct', 0):.1f}%")
            print(f"  - Performance: {oee_metrics.get('performance_pct', 0):.1f}%")
            print(f"  - Quality: {oee_metrics.get('quality_pct', 0):.1f}%")
            print(f"MTTR: {mttr_mtbf.get('mttr_min', 0):.1f} min")
            print(f"MTBF: {mttr_mtbf.get('mtbf_min', 0):.1f} min")
            print(f"Supplier On-Time: {supplier_kpis.get('overall_on_time_pct', 0):.1f}%")
            print(f"Exceptions: {len(exceptions_df)}")
            print("=" * 50)

            return True

        except Exception as e:
            self.logger.error(f"Pipeline failed: {str(e)}")
            import traceback
            self.logger.error(traceback.format_exc())
            self._save_failed_run()
            return False

    def _save_failed_run(self):
        """Save log for failed run."""
        self.logger.save_run_log(
            status="FAILED",
            input_files=self.ingester.file_info if hasattr(self, 'ingester') else {},
            output_files=[],
            user=os.environ.get('USERNAME', 'system')
        )


def main():
    """Main entry point."""
    parser = argparse.ArgumentParser(
        description='KPI Automation Pipeline - Process SAP exports and calculate manufacturing KPIs'
    )
    parser.add_argument('--base-dir', '-d', type=str,
                       help='Base directory of the project')
    parser.add_argument('--line', '-l', type=str, default='ALL',
                       help='Filter by production line (e.g., LINE-A)')
    parser.add_argument('--start', '-s', type=str,
                       help='Start date (YYYY-MM-DD)')
    parser.add_argument('--end', '-e', type=str,
                       help='End date (YYYY-MM-DD)')

    args = parser.parse_args()

    # Determine base directory
    if args.base_dir:
        base_dir = Path(args.base_dir)
    else:
        base_dir = Path(__file__).parent.parent

    # Run pipeline
    pipeline = Pipeline(
        base_dir=base_dir,
        line=args.line,
        start_date=args.start,
        end_date=args.end
    )

    success = pipeline.run()
    sys.exit(0 if success else 1)


if __name__ == '__main__':
    main()
