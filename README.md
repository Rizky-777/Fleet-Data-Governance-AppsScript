# Fleet Data Governance, Automated Reporting & Maintenance Readiness (Apps Script)

Google Apps Script + Automated Excel Reporting + Data Governance & Maintenance/Accounting Readiness suite built on **12 months of anonymized fleet telematics** (Mar 2025 – Feb 2026, 50 units, 132 sheets).

## Key Capabilities
- **Google Apps Script Multi-Month Pipeline (pps-script/Code.gs):** Watches a Google Drive folder, auto-converts .xlsx via Drive API, deduplicates via Processed_Files_Log, masks PII (UNIT-XX / DRV-XX), and populates Master_Monthly_KPI, Master_Units, Master_Dwell_Time, and Data_Quality_Audit_Log.
- **12-Month Data Quality Scorecard:** 89.0% average completeness score across 50 units, flagging 192 telemetry anomalies (Missing Driver, Zero Odometer, Stale GPS).
- **Preventive Maintenance & Accounting Readiness:** Classifies units into Major Service Due (>75k km/yr), Periodic PM Scheduled, Sensor / GPS Calibration Required, and Normal Operation.
- **Automated 3-Sheet Excel Report:** [Fleet_Ops_Governance_Report_12M.xlsx](reports/Fleet_Ops_Governance_Report_12M.xlsx) (Executive_Monthly_KPI, Unit_12M_Governance_Scorecard, Top_Routes_12M).
- **RBAC Governance Matrix:** 4-role isolation (Admin / Data Governance, Ops Dispatcher, Accounting & Maintenance, Pramudi / Viewer).

## Live Demo
- https://portofolio-rizky-psi.vercel.app/fleet-governance/
