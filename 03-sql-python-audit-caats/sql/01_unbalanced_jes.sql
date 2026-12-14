-- CAAT #1: Unbalanced Journal Entry Detection
-- Assertion: Accuracy & Valuation (Double-Entry Integrity)
-- Flags any journal_id where total debits != total credits.

SELECT
    journal_id,
    MIN(posting_date)                          AS posting_date,
    MAX(posted_by)                             AS posted_by,
    MAX(source_module)                         AS source_module,
    COUNT(*)                                   AS line_count,
    ROUND(SUM(debit), 2)                       AS total_debits,
    ROUND(SUM(credit), 2)                      AS total_credits,
    ROUND(SUM(debit) - SUM(credit), 2)         AS variance_dr_minus_cr,
    STRING_AGG(DISTINCT memo, ' | ')           AS memos
FROM gl_transactions
GROUP BY journal_id
HAVING ROUND(SUM(debit) - SUM(credit), 2) <> 0.00
ORDER BY ABS(ROUND(SUM(debit) - SUM(credit), 2)) DESC;
