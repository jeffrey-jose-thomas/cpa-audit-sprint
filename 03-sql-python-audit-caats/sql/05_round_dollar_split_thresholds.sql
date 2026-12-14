-- CAAT #5: Round-Dollar & Approval Threshold-Splitting Detection (Tuned)
-- Assertion: Authorization & Occurrence (ACFE Billing Schemes / Split POs)
-- Part A flags exact round thousands (>= $5,000) often used in unsupported accruals.
-- Part B detects split vendor bills posted the same day to the same vendor where
-- individual bills sit within 10% below the $5,000 dual-approval threshold
-- ($4,500.00 - $4,999.99), yet their combined daily total exceeds $5,000.00.

WITH je_headers AS (
    SELECT
        journal_id,
        MIN(posting_date)        AS posting_date,
        MAX(vendor_or_customer)  AS counterparty,
        MAX(reference_no)        AS reference_no,
        MAX(posted_by)           AS posted_by,
        ROUND(SUM(debit), 2)     AS je_amount,
        MAX(memo)                AS memo
    FROM gl_transactions
    GROUP BY journal_id
),
round_dollar_flags AS (
    SELECT
        'ROUND_THOUSAND_AMOUNT' AS anomaly_type,
        posting_date,
        counterparty,
        journal_id,
        reference_no,
        je_amount               AS flagged_amount,
        je_amount               AS combined_daily_vendor_total,
        posted_by,
        memo
    FROM je_headers
    WHERE je_amount >= 5000.00
      AND CAST(je_amount AS BIGINT) % 1000 = 0
),
split_threshold_flags AS (
    SELECT
        'SPLIT_APPROVAL_THRESHOLD' AS anomaly_type,
        posting_date,
        counterparty,
        STRING_AGG(journal_id, ' + ' ORDER BY journal_id)     AS journal_id,
        STRING_AGG(reference_no, ' + ' ORDER BY reference_no) AS reference_no,
        COUNT(*)                                              AS flagged_amount,
        ROUND(SUM(je_amount), 2)                              AS combined_daily_vendor_total,
        MAX(posted_by)                                        AS posted_by,
        STRING_AGG(memo, ' | ' ORDER BY journal_id)           AS memo
    FROM je_headers
    WHERE counterparty LIKE 'V-%'
      AND je_amount BETWEEN 4500.00 AND 4999.99
    GROUP BY posting_date, counterparty
    HAVING COUNT(*) > 1 AND SUM(je_amount) >= 5000.00
)
SELECT * FROM round_dollar_flags
UNION ALL
SELECT * FROM split_threshold_flags
ORDER BY posting_date, anomaly_type;
