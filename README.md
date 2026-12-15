# Automated Month-End Close, Accrual & Pending Payment Portal (Cloud SQL + Excel)

An end-to-end **Global Finance Solutions (GFS)** month-end close application modeled after **Amazon Alexa & Devices** financial operations. Built with **Cloud PostgreSQL (Supabase)**, **Streamlit**, and **OpenPyXL**, this portal automates multi-source ERP reconciliation, tracks pending vendor payouts, enforces SOX maker-checker controls, and exports a formula-driven **3-Tab Excel Close Pack (`.xlsx`)**.

## Live Architecture

[Cloud SQL Database (Supabase)]  -->  [Auto-Reconciliation SQL View]  -->  [Live Web Portal + 1-Click Excel Export]
 (PO, AP Invoices, Prior Accruals)     (₹25K Cutoff & IN/OUT Logic)         (KPI Cards, Charts & Manager Sign-Off)

## Key Finance & Accounting Features

1. **Automated Accrual Waterfall:** Supports PO Receipt matching, Project Manager (PM) email confirmations, and Trailing Run-Rate estimates.
2. **Materiality Threshold Control (`₹25,000`):** Automatically filters out immaterial unbilled balances below `₹25,000` to streamline month-end close velocity.
3. **Accrual IN / OUT & Net P&L Impact:** Separates new current-period accruals (**Accrual IN**) from prior-period reversals (**Accrual OUT**) to isolate true monthly P&L expense impact.
4. **Pending Vendor & Cash Outflow Tracking:** Distinguishes between *Unbilled Work (Accrual Needed)* and *Billed - Payment Pending (AP Cash Outflow)*.
5. **SOX Maker-Checker Governance:** Includes automated pre-close sanity checks (JE Debit=Credit balance, SQL tie-out, audit proof completeness, carryover accrual alerts) and a Manager Sign-Off workflow saved directly to SQL.
6. **1-Click GFS Excel Close Pack (`.xlsx`):** Dynamically generates a 3-tab Excel workbook (`Executive_Dashboard`, `SQL_Reconciled_Data`, `ERP_Journal_Entry_Upload`) with live Excel formulas (`SUMIFS`, `COUNTIFS`, balance checks) from current SQL state.
