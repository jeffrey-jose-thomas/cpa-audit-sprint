-- CAAT #3: Duplicate Vendor Payment Detection
-- Assertion: Occurrence & Accuracy (Cash Disbursements / AP)
-- Identifies cash payouts (Credit to 1010 Chequing in AP module) sharing the
-- same vendor, invoice reference, and exact payment amount across distinct JEs.

WITH ap_disbursements AS (
    SELECT
        journal_id,
        posting_date,
        posted_timestamp,
        vendor_or_customer AS vendor,
        reference_no       AS invoice_ref,
        credit             AS paid_amount,
        posted_by,
        memo
    FROM gl_transactions
    WHERE source_module = 'AP'
      AND account_code = '1010'
      AND credit > 0
)
SELECT
    vendor,
    invoice_ref,
    ROUND(paid_amount, 2)                           AS payment_amount,
    COUNT(*)                                        AS payment_count,
    ROUND(SUM(paid_amount) - MIN(paid_amount), 2)   AS duplicate_overpayment,
    MIN(posting_date)                               AS first_paid_date,
    MAX(posting_date)                               AS duplicate_paid_date,
    STRING_AGG(journal_id, ', ' ORDER BY posting_date) AS journal_ids
FROM ap_disbursements
GROUP BY vendor, invoice_ref, paid_amount
HAVING COUNT(*) > 1
ORDER BY duplicate_overpayment DESC;
