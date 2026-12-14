-- CAAT #2: Sequential AR Invoice Gap Detection
-- Assertion: Completeness (AU-C 315 / CAS 315)
-- Parses numeric suffix from INV-2026-XXXX and uses LEAD() window function
-- to detect missing sequence numbers in the billing series.

WITH ar_invoices AS (
    SELECT DISTINCT
        reference_no,
        CAST(SPLIT_PART(reference_no, '-', 3) AS INTEGER) AS seq_num,
        posting_date,
        posted_by
    FROM gl_transactions
    WHERE source_module = 'AR'
      AND reference_no LIKE 'INV-2026-%'
),
sequenced AS (
    SELECT
        reference_no,
        seq_num,
        posting_date,
        LEAD(seq_num) OVER (ORDER BY seq_num)      AS next_seq_num,
        LEAD(reference_no) OVER (ORDER BY seq_num) AS next_reference_no,
        LEAD(posting_date) OVER (ORDER BY seq_num) AS next_posting_date
    FROM ar_invoices
)
SELECT
    reference_no                                   AS prior_invoice,
    next_reference_no                              AS following_invoice,
    (seq_num + 1)                                  AS first_missing_seq,
    (next_seq_num - 1)                             AS last_missing_seq,
    (next_seq_num - seq_num - 1)                   AS missing_count,
    posting_date                                   AS prior_invoice_date,
    next_posting_date                              AS following_invoice_date
FROM sequenced
WHERE next_seq_num - seq_num > 1
ORDER BY first_missing_seq;
