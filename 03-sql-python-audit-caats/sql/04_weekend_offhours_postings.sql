-- CAAT #4: Weekend & After-Hours Manual Posting Detection
-- Assertion: Occurrence & Cutoff (Management Override of Controls - AU-C 240 / CAS 240)
-- Flags entries posted on Saturday/Sunday (ISODOW 6 or 7) or outside standard
-- business hours (before 07:00 or after 20:00).

SELECT DISTINCT
    journal_id,
    posting_date,
    posted_timestamp,
    STRFTIME(posted_timestamp, '%A') AS day_of_week,
    EXTRACT(HOUR FROM posted_timestamp) AS post_hour,
    posted_by,
    source_module,
    reference_no,
    ROUND(SUM(debit) OVER (PARTITION BY journal_id), 2) AS je_total_amount,
    memo
FROM gl_transactions
WHERE EXTRACT(ISODOW FROM posted_timestamp) IN (6, 7)
   OR EXTRACT(HOUR FROM posted_timestamp) < 7
   OR EXTRACT(HOUR FROM posted_timestamp) >= 20
ORDER BY posted_timestamp;
