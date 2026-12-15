DROP VIEW IF EXISTS vw_accrual_reconciliation;
DROP TABLE IF EXISTS ap_invoices;
DROP TABLE IF EXISTS prior_accruals;
DROP TABLE IF EXISTS po_receipts;
DROP TABLE IF EXISTS governance_signoff;

CREATE TABLE po_receipts (
    po_id VARCHAR(20) PRIMARY KEY,
    vendor_name VARCHAR(100) NOT NULL,
    department VARCHAR(50) NOT NULL,
    gl_code VARCHAR(10) NOT NULL,
    service_date DATE NOT NULL,
    accrual_method VARCHAR(30) NOT NULL,
    work_done_amt NUMERIC(12, 2) NOT NULL
);

CREATE TABLE ap_invoices (
    invoice_id VARCHAR(20) PRIMARY KEY,
    po_id VARCHAR(20) NOT NULL,
    invoice_date DATE NOT NULL,
    invoice_amt NUMERIC(12, 2) NOT NULL,
    payment_status VARCHAR(20) NOT NULL
);

CREATE TABLE prior_accruals (
    po_id VARCHAR(20) PRIMARY KEY,
    accrual_period VARCHAR(20) NOT NULL,
    prev_accrual_amt NUMERIC(12, 2) NOT NULL
);

CREATE TABLE governance_signoff (
    close_period VARCHAR(20) PRIMARY KEY,
    prepared_by VARCHAR(100),
    reviewed_by VARCHAR(100),
    approval_status VARCHAR(50),
    reviewer_remarks TEXT,
    updated_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
);

INSERT INTO po_receipts (po_id, vendor_name, department, gl_code, service_date, accrual_method, work_done_amt) VALUES
('PO-1001', 'Pixel Media Labs', 'Alexa-Mktg', '6100', '2026-12-28', 'PM Email', 240000),
('PO-1002', 'CloudScale Systems', 'OPD-Tech', '6200', '2026-12-30', 'PO Receipt', 350000),
('PO-1003', 'NeuralVoice AI', 'Alexa-R&D', '6210', '2026-12-29', 'PO Receipt', 420000),
('PO-1004', 'Apex Packaging India', 'OPD-Ops', '6300', '2026-12-27', 'PO Receipt', 180000),
('PO-1005', 'Vanguard Legal LLP', 'GFS-Shared', '6400', '2026-12-26', 'PM Email', 95000),
('PO-1006', 'QuickPrint Solutions', 'Alexa-Mktg', '6100', '2026-12-30', 'PO Receipt', 18000),
('PO-1007', 'DataStream Analytics', 'OPD-Tech', '6200', '2026-12-20', 'PO Receipt', 280000),
('PO-1008', 'SiliconForge Testing', 'Alexa-R&D', '6210', '2026-12-22', 'PO Receipt', 500000),
('PO-1009', 'SwiftFreight Logistics', 'OPD-Ops', '6300', '2026-12-18', 'PO Receipt', 145000),
('PO-1010', 'BrightWave Creative', 'Alexa-Mktg', '6100', '2026-12-29', 'PM Email', 160000),
('PO-1011', 'CoreInfra Networks', 'OPD-Tech', '6200', '2026-12-15', 'PO Receipt', 210000),
('PO-1012', 'AcousticSense Labs', 'Alexa-R&D', '6210', '2026-12-31', 'PO Receipt', 310000),
('PO-1013', 'Metro Courier Express', 'OPD-Ops', '6300', '2026-12-29', 'PO Receipt', 12500),
('PO-1014', 'FinAudit Advisory', 'GFS-Shared', '6400', '2026-12-24', 'PM Email', 110000),
('PO-1015', 'SparkSocial Digital', 'Alexa-Mktg', '6100', '2026-12-28', 'PM Email', 275000),
('PO-1016', 'EdgeChip Components', 'Alexa-R&D', '6210', '2026-12-19', 'PO Receipt', 390000),
('PO-1017', 'SecureVault Cloud', 'OPD-Tech', '6200', '2026-12-30', 'Run-Rate', 85000),
('PO-1018', 'GreenBox Warehousing', 'OPD-Ops', '6300', '2026-12-28', 'PO Receipt', 195000),
('PO-1019', 'LexCorp Compliance', 'GFS-Shared', '6400', '2026-12-29', 'PM Email', 60000),
('PO-1020', 'PulseEvents India', 'Alexa-Mktg', '6100', '2026-12-21', 'PO Receipt', 220000);

INSERT INTO ap_invoices (invoice_id, po_id, invoice_date, invoice_amt, payment_status) VALUES
('INV-501', 'PO-1007', '2026-12-23', 280000, 'Unpaid'),
('INV-502', 'PO-1008', '2026-12-24', 300000, 'Paid'),
('INV-503', 'PO-1009', '2026-12-20', 145000, 'Paid'),
('INV-504', 'PO-1011', '2026-12-18', 210000, 'Paid'),
('INV-505', 'PO-1014', '2026-12-26', 110000, 'Unpaid'),
('INV-506', 'PO-1015', '2026-12-25', 125000, 'Unpaid'),
('INV-507', 'PO-1016', '2026-12-21', 390000, 'Paid'),
('INV-508', 'PO-1020', '2026-12-23', 220000, 'Unpaid');

INSERT INTO prior_accruals (po_id, accrual_period, prev_accrual_amt) VALUES
('PO-1007', 'Nov-2026', 280000),
('PO-1008', 'Nov-2026', 250000),
('PO-1009', 'Nov-2026', 145000),
('PO-1011', 'Nov-2026', 200000),
('PO-1014', 'Nov-2026', 110000),
('PO-1016', 'Nov-2026', 390000),
('PO-1017', 'Nov-2026', 85000),
('PO-1020', 'Nov-2026', 220000);

INSERT INTO governance_signoff (close_period, prepared_by, reviewed_by, approval_status, reviewer_remarks) VALUES
('Dec-2026', 'Shubham Singh — Financial Analyst', 'Finance Manager — Alexa & OPD GFS', 'Pending Review', 'Awaiting close review sign-off');

CREATE VIEW vw_accrual_reconciliation AS
WITH invoice_agg AS (
    SELECT 
        po_id,
        SUM(invoice_amt) AS total_billed_amt,
        MAX(payment_status) AS payment_status
    FROM ap_invoices
    GROUP BY po_id
)
SELECT 
    p.po_id AS "PO_ID",
    p.vendor_name AS "Vendor_Name",
    p.department AS "Department",
    p.gl_code AS "GL_Code",
    p.accrual_method AS "Accrual_Method",
    p.work_done_amt AS "Work_Done_Amt",
    COALESCE(i.total_billed_amt, 0) AS "Billed_Amt",
    (p.work_done_amt - COALESCE(i.total_billed_amt, 0)) AS "Unbilled_Amt",
    CASE 
        WHEN (p.work_done_amt - COALESCE(i.total_billed_amt, 0)) >= 25000 
        THEN (p.work_done_amt - COALESCE(i.total_billed_amt, 0))
        ELSE 0 
    END AS "Accrual_IN",
    COALESCE(a.prev_accrual_amt, 0) AS "Accrual_OUT",
    (CASE 
        WHEN (p.work_done_amt - COALESCE(i.total_billed_amt, 0)) >= 25000 
        THEN (p.work_done_amt - COALESCE(i.total_billed_amt, 0))
        ELSE 0 
    END) - COALESCE(a.prev_accrual_amt, 0) AS "Net_Accrual_Impact",
    CASE 
        WHEN (p.work_done_amt - COALESCE(i.total_billed_amt, 0)) >= 25000 
             AND COALESCE(i.total_billed_amt, 0) > 0 
            THEN 'Partial Billed - Accrual Booked'
        WHEN (p.work_done_amt - COALESCE(i.total_billed_amt, 0)) >= 25000 
            THEN 'Unbilled - Accrual Booked'
        WHEN (p.work_done_amt - COALESCE(i.total_billed_amt, 0)) > 0 
             AND (p.work_done_amt - COALESCE(i.total_billed_amt, 0)) < 25000 
            THEN 'Below Threshold (<25K)'
        WHEN i.payment_status = 'Unpaid' 
            THEN 'Billed - Payment Pending'
        ELSE 'Settled / Paid'
    END AS "Pending_Status"
FROM po_receipts p
LEFT JOIN invoice_agg i ON p.po_id = i.po_id
LEFT JOIN prior_accruals a ON p.po_id = a.po_id
ORDER BY p.department, p.po_id;
