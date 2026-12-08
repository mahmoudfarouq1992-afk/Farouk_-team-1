# Data organization

## Inputs and records

- **CRM visit reports:** PM, AM, and PH (pharmacy) visit records. Weekly-analysis inputs also include missed-customer records and, when available, AM/PM calls-per-product data. The CRM is the reference for visit figures, not the exported plan sheet.
- **Plan workbook:** reps' day-by-day plans, one worksheet per rep. The manager-plan generator reads that workbook and a manager-sheet template.
- **Monthly target and sales sheets:** target values and sales by product and rep feed the dashboard. The dashboard snapshot identifies sales in LE and carries monthly and year-to-date achievement figures.
- **Service-doctors sheet:** the service-doctor list and service cost support the Service view; reported visit activity comes from CRM reports.

## Organization

The CRM/report views are organized by manager and then by the reps under that manager. Where the report format calls for it, rows or totals are shown per rep and per manager. The dashboard has the six reps in Mahmoud's Endo line and a Farouk team-total selection. Service-doctor entries can appear under each relevant rep.

## Metric definitions

- **Uncovered:** a doctor in the plan with no report in the cycle. For service doctors, this applies when they have no visit in the cycle. It is distinct from a doctor simply not found in the CRM plan or reports.
- **Planned Avg (PM):** each rep's total planned visits divided by the number of days that rep has a plan for. Use each rep's own plan days rather than a shared cycle-day count.
- **Status (Accomplished / Under / Over / Uncovered):** compare visits with the Frequency planned through the latest date in the data, not the full-cycle total. Keep planned visits and planned doctors as separate numbers.
- **Source of truth:** use CRM figures rather than the exported plan sheet for report analysis and dashboard visit performance.
- **Service coverage:** count any PM visit Mahmoud attended at a service doctor, whether alone, with the rep, or with his manager.

## References

These definitions and inputs are recorded in the work requirements and report procedures. The dashboard code snapshot contains embedded data as well as its presentation code; inspect and refresh that embedded data before reuse.
