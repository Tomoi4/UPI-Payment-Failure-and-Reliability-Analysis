-- Phase 3B business analysis queries for MySQL 8.0.
-- Bank-rate KPIs use the quality-filtered views. Role volumes remain separate.
USE upi_payment_analytics;

-- Query 01: National product volume/value trends. These are not failure rates.
SELECT
    month_key,
    reporting_date,
    banks_live_on_upi,
    upi_volume_mn,
    upi_value_crore
FROM vw_national_monthly_statistics
ORDER BY month_key;

-- Query 02: Monthly volume-weighted remitter rates, including denominator
-- coverage. The denominator is eligible remitter volume for the same month.
SELECT
    month_key,
    eligible_bank_rows,
    eligible_volume_mn,
    volume_weighted_approval_percent,
    volume_weighted_business_declined_percent,
    volume_weighted_technical_declined_percent
FROM vw_remitter_monthly_kpis
ORDER BY month_key;

-- Query 03: Role-specific weighted technical-decline rankings. Only banks
-- with at least 18 eligible months are ranked. Rates are rounded to 10
-- decimal places for tie handling; ranks are dense and ascending by role.
WITH bank_rates AS (
    SELECT
        b.participant_role,
        r.bank_id,
        b.bank_name_key,
        b.bank_name_standardized,
        COUNT(DISTINCT r.month_key) AS eligible_months,
        SUM(r.total_volume_mn) AS eligible_volume_mn,
        SUM(r.total_volume_mn * r.technical_declined_percent)
            / NULLIF(SUM(r.total_volume_mn), 0)
            AS weighted_technical_decline_percent
    FROM vw_remitter_kpi_eligible AS r
    JOIN dim_bank AS b ON b.bank_id = r.bank_id
    GROUP BY b.participant_role, r.bank_id, b.bank_name_key, b.bank_name_standardized
    HAVING COUNT(DISTINCT r.month_key) >= 18
    UNION ALL
    SELECT
        b.participant_role,
        r.bank_id,
        b.bank_name_key,
        b.bank_name_standardized,
        COUNT(DISTINCT r.month_key) AS eligible_months,
        SUM(r.total_volume_mn) AS eligible_volume_mn,
        SUM(r.total_volume_mn * r.technical_declined_percent)
            / NULLIF(SUM(r.total_volume_mn), 0)
            AS weighted_technical_decline_percent
    FROM vw_beneficiary_kpi_eligible AS r
    JOIN dim_bank AS b ON b.bank_id = r.bank_id
    GROUP BY b.participant_role, r.bank_id, b.bank_name_key, b.bank_name_standardized
    HAVING COUNT(DISTINCT r.month_key) >= 18
)
SELECT
    DENSE_RANK() OVER (
        PARTITION BY participant_role
        ORDER BY ROUND(weighted_technical_decline_percent, 10) ASC
    ) AS lower_technical_decline_rank,
    participant_role,
    bank_name_standardized,
    eligible_months,
    eligible_volume_mn,
    weighted_technical_decline_percent
FROM bank_rates
ORDER BY participant_role, lower_technical_decline_rank, bank_name_key;

-- Query 04: Estimated technical-decline volume in millions. Estimates use
-- published rounded rates and are not exact transaction counts. Shares are
-- calculated separately for the 18-month-eligible cohort in each role.
WITH bank_estimates AS (
    SELECT
        b.participant_role,
        r.bank_id,
        b.bank_name_key,
        b.bank_name_standardized,
        COUNT(DISTINCT r.month_key) AS eligible_months,
        SUM(r.estimated_technical_declined_transactions_mn)
            AS estimated_technical_declines_mn
    FROM vw_remitter_kpi_eligible AS r
    JOIN dim_bank AS b ON b.bank_id = r.bank_id
    GROUP BY b.participant_role, r.bank_id, b.bank_name_key, b.bank_name_standardized
    HAVING COUNT(DISTINCT r.month_key) >= 18
    UNION ALL
    SELECT
        b.participant_role,
        r.bank_id,
        b.bank_name_key,
        b.bank_name_standardized,
        COUNT(DISTINCT r.month_key) AS eligible_months,
        SUM(r.estimated_technical_declined_transactions_mn)
            AS estimated_technical_declines_mn
    FROM vw_beneficiary_kpi_eligible AS r
    JOIN dim_bank AS b ON b.bank_id = r.bank_id
    GROUP BY b.participant_role, r.bank_id, b.bank_name_key, b.bank_name_standardized
    HAVING COUNT(DISTINCT r.month_key) >= 18
)
SELECT
    participant_role,
    bank_name_standardized,
    eligible_months,
    estimated_technical_declines_mn,
    100 * estimated_technical_declines_mn
        / NULLIF(SUM(estimated_technical_declines_mn)
            OVER (PARTITION BY participant_role), 0)
        AS share_of_eligible_estimated_technical_declines_percent
FROM bank_estimates
ORDER BY participant_role, estimated_technical_declines_mn DESC, bank_name_key;

-- Query 05: Business and technical decline rates by month and role. UNION ALL
-- keeps role results as separate rows and does not add their volumes.
SELECT
    'remitter' AS participant_role,
    month_key,
    eligible_bank_rows,
    eligible_volume_mn,
    volume_weighted_business_declined_percent,
    volume_weighted_technical_declined_percent
FROM vw_remitter_monthly_kpis
UNION ALL
SELECT
    'beneficiary',
    month_key,
    eligible_bank_rows,
    eligible_volume_mn,
    volume_weighted_business_declined_percent,
    volume_weighted_technical_declined_percent
FROM vw_beneficiary_monthly_kpis
ORDER BY participant_role, month_key;

-- Query 06: Higher approval banks with adequate reporting coverage. This is a
-- descriptive ranking, not a universal "reliable bank" threshold.
WITH role_bank_rates AS (
    SELECT
        'remitter' AS participant_role,
        r.bank_id,
        b.bank_name_standardized,
        COUNT(DISTINCT r.month_key) AS eligible_months,
        SUM(r.total_volume_mn) AS eligible_volume_mn,
        SUM(r.total_volume_mn * r.approved_percent)
            / NULLIF(SUM(r.total_volume_mn), 0)
            AS weighted_approval_percent
    FROM vw_remitter_kpi_eligible AS r
    JOIN dim_bank AS b ON b.bank_id = r.bank_id
    GROUP BY r.bank_id, b.bank_name_standardized
    HAVING COUNT(DISTINCT r.month_key) >= 18

    UNION ALL

    SELECT
        'beneficiary',
        r.bank_id,
        b.bank_name_standardized,
        COUNT(DISTINCT r.month_key),
        SUM(r.total_volume_mn),
        SUM(r.total_volume_mn * r.approved_percent)
            / NULLIF(SUM(r.total_volume_mn), 0)
    FROM vw_beneficiary_kpi_eligible AS r
    JOIN dim_bank AS b ON b.bank_id = r.bank_id
    GROUP BY r.bank_id, b.bank_name_standardized
    HAVING COUNT(DISTINCT r.month_key) >= 18
)
SELECT
    participant_role,
    DENSE_RANK() OVER (
        PARTITION BY participant_role
        ORDER BY weighted_approval_percent DESC
    ) AS approval_rank_within_role,
    bank_name_standardized,
    eligible_months,
    eligible_volume_mn,
    weighted_approval_percent
FROM role_bank_rates
ORDER BY participant_role, approval_rank_within_role, bank_name_standardized;

-- Query 07: Debit reversal success weighted by reversal count (not UPI volume).
-- NULL markers, unexpected count units, and IQR-flagged months are excluded
-- from the primary KPI view but remain traceable in the underlying fact table.
SELECT
    b.bank_name_standardized,
    COUNT(DISTINCT r.month_key) AS eligible_reversal_months,
    COUNT(*) AS eligible_reversal_rows,
    SUM(r.debit_reversal_count_mn) AS eligible_reversal_count_mn,
    SUM(r.debit_reversal_count_mn * r.debit_reversal_success_percent)
        / NULLIF(SUM(r.debit_reversal_count_mn), 0)
        AS reversal_count_weighted_success_percent
FROM vw_remitter_reversal_kpi_eligible AS r
JOIN dim_bank AS b ON b.bank_id = r.bank_id
GROUP BY r.bank_id, b.bank_name_standardized
HAVING COUNT(DISTINCT r.month_key) >= 18
ORDER BY reversal_count_weighted_success_percent DESC;

-- Query 08: Month-over-month change in each bank's remitter technical decline
-- rate, in percentage points. NULL means no preceding eligible month.
WITH bank_month AS (
    SELECT
        r.bank_id,
        b.bank_name_standardized,
        r.month_key,
        SUM(r.total_volume_mn * r.technical_declined_percent)
            / NULLIF(SUM(r.total_volume_mn), 0)
            AS technical_decline_percent
    FROM vw_remitter_kpi_eligible AS r
    JOIN dim_bank AS b ON b.bank_id = r.bank_id
    GROUP BY r.bank_id, b.bank_name_standardized, r.month_key
),
lagged AS (
    SELECT
        bank_id,
        bank_name_standardized,
        month_key,
        technical_decline_percent,
        LAG(technical_decline_percent) OVER (
            PARTITION BY bank_id ORDER BY month_key
        ) AS previous_eligible_month_percent
    FROM bank_month
)
SELECT
    bank_name_standardized,
    month_key,
    technical_decline_percent,
    previous_eligible_month_percent,
    technical_decline_percent - previous_eligible_month_percent
        AS change_percentage_points
FROM lagged
ORDER BY bank_name_standardized, month_key;

-- Query 09: Bank versus same-month remitter benchmark gap in percentage points.
WITH bank_month AS (
    SELECT
        r.bank_id,
        b.bank_name_standardized,
        r.month_key,
        SUM(r.total_volume_mn * r.technical_declined_percent)
            / NULLIF(SUM(r.total_volume_mn), 0)
            AS bank_technical_decline_percent
    FROM vw_remitter_kpi_eligible AS r
    JOIN dim_bank AS b ON b.bank_id = r.bank_id
    GROUP BY r.bank_id, b.bank_name_standardized, r.month_key
),
monthly_benchmark AS (
    SELECT
        month_key,
        SUM(total_volume_mn * technical_declined_percent)
            / NULLIF(SUM(total_volume_mn), 0)
            AS monthly_weighted_benchmark_percent
    FROM vw_remitter_kpi_eligible
    GROUP BY month_key
)
SELECT
    bank_month.bank_name_standardized,
    bank_month.month_key,
    bank_month.bank_technical_decline_percent,
    monthly_benchmark.monthly_weighted_benchmark_percent,
    bank_month.bank_technical_decline_percent
        - monthly_benchmark.monthly_weighted_benchmark_percent
        AS gap_percentage_points
FROM bank_month
JOIN monthly_benchmark
    ON monthly_benchmark.month_key = bank_month.month_key
ORDER BY bank_month.month_key, gap_percentage_points DESC;

-- Query 10: Role-specific bank variability of valid monthly technical-decline
-- rates. Population standard deviation is in percentage points; no outlier
-- is deleted.
WITH eligible_monthly_rates AS (
    SELECT
        b.participant_role,
        r.bank_id,
        r.month_key,
        r.technical_declined_percent
    FROM vw_remitter_kpi_eligible AS r
    JOIN dim_bank AS b ON b.bank_id = r.bank_id
    UNION ALL
    SELECT
        b.participant_role,
        r.bank_id,
        r.month_key,
        r.technical_declined_percent
    FROM vw_beneficiary_kpi_eligible AS r
    JOIN dim_bank AS b ON b.bank_id = r.bank_id
)
SELECT
    r.participant_role,
    b.bank_name_standardized,
    COUNT(DISTINCT r.month_key) AS eligible_months,
    AVG(r.technical_declined_percent) AS mean_monthly_percent,
    STDDEV_POP(r.technical_declined_percent) AS population_stddev_percentage_points,
    MIN(r.technical_declined_percent) AS minimum_monthly_percent,
    MAX(r.technical_declined_percent) AS maximum_monthly_percent
FROM eligible_monthly_rates AS r
JOIN dim_bank AS b ON b.bank_id = r.bank_id
GROUP BY r.participant_role, r.bank_id, b.bank_name_standardized
HAVING COUNT(DISTINCT r.month_key) >= 18
ORDER BY r.participant_role, population_stddev_percentage_points DESC, b.bank_name_standardized;

-- Query 11: Financial-quarter weighted rates. Results remain role-separated.
SELECT
    'remitter' AS participant_role,
    m.financial_year,
    m.financial_quarter,
    COUNT(DISTINCT r.month_key) AS months_with_eligible_rows,
    COUNT(*) AS eligible_bank_month_rows,
    SUM(r.total_volume_mn) AS eligible_volume_mn,
    SUM(r.total_volume_mn * r.approved_percent)
        / NULLIF(SUM(r.total_volume_mn), 0) AS weighted_approval_percent,
    SUM(r.total_volume_mn * r.technical_declined_percent)
        / NULLIF(SUM(r.total_volume_mn), 0) AS weighted_technical_decline_percent
FROM vw_remitter_kpi_eligible AS r
JOIN dim_month AS m ON m.month_key = r.month_key
GROUP BY m.financial_year, m.financial_quarter

UNION ALL

SELECT
    'beneficiary',
    m.financial_year,
    m.financial_quarter,
    COUNT(DISTINCT r.month_key),
    COUNT(*),
    SUM(r.total_volume_mn),
    SUM(r.total_volume_mn * r.approved_percent)
        / NULLIF(SUM(r.total_volume_mn), 0),
    SUM(r.total_volume_mn * r.technical_declined_percent)
        / NULLIF(SUM(r.total_volume_mn), 0)
FROM vw_beneficiary_kpi_eligible AS r
JOIN dim_month AS m ON m.month_key = r.month_key
GROUP BY m.financial_year, m.financial_quarter
ORDER BY participant_role, financial_year, financial_quarter;

-- Query 12: Quality statuses, missing reversal metrics, and review flags.
SELECT
    'remitter' AS participant_role,
    primary_percentage_sum_status,
    COUNT(*) AS records,
    SUM(debit_reversal_count_mn IS NULL) AS missing_reversal_count_rows,
    SUM(debit_reversal_success_percent IS NULL) AS missing_reversal_success_rows,
    SUM(JSON_CONTAINS(
        quality_flags,
        JSON_QUOTE('reversal_success_month_iqr_outlier')
    )) AS reversal_month_review_rows,
    SUM(JSON_CONTAINS(
        quality_flags,
        JSON_QUOTE('reversal_count_has_unexpected_percent_symbol')
    )) AS unexpected_reversal_count_unit_rows
FROM fact_remitter_performance
GROUP BY primary_percentage_sum_status

UNION ALL

SELECT
    'beneficiary',
    primary_percentage_sum_status,
    COUNT(*),
    0,
    0,
    0,
    0
FROM fact_beneficiary_performance
GROUP BY primary_percentage_sum_status
ORDER BY participant_role, primary_percentage_sum_status;

-- Query 13: Top 50 source-list coverage by role-specific bank identity.
-- Absence from a month means absent from that month's published Top 50 only.
WITH role_coverage AS (
    SELECT 'remitter' AS participant_role, bank_id, month_key
    FROM fact_remitter_performance
    UNION ALL
    SELECT 'beneficiary', bank_id, month_key
    FROM fact_beneficiary_performance
)
SELECT
    c.participant_role,
    b.bank_name_standardized,
    COUNT(DISTINCT c.month_key) AS months_in_published_top_50,
    100 * COUNT(DISTINCT c.month_key) / 24 AS coverage_percent
FROM role_coverage AS c
JOIN dim_bank AS b ON b.bank_id = c.bank_id
GROUP BY c.participant_role, c.bank_id, b.bank_name_standardized
ORDER BY c.participant_role, months_in_published_top_50 DESC,
         b.bank_name_standardized;

-- Query 14: First-versus-last eligible technical decline rate for banks with
-- at least 18 months. The difference is percentage points, not percent change.
WITH bank_month AS (
    SELECT
        r.bank_id,
        b.bank_name_standardized,
        r.month_key,
        SUM(r.total_volume_mn * r.technical_declined_percent)
            / NULLIF(SUM(r.total_volume_mn), 0)
            AS technical_decline_percent
    FROM vw_remitter_kpi_eligible AS r
    JOIN dim_bank AS b ON b.bank_id = r.bank_id
    GROUP BY r.bank_id, b.bank_name_standardized, r.month_key
),
ranked AS (
    SELECT
        bank_id,
        bank_name_standardized,
        month_key,
        technical_decline_percent,
        ROW_NUMBER() OVER (
            PARTITION BY bank_id ORDER BY month_key
        ) AS first_row,
        ROW_NUMBER() OVER (
            PARTITION BY bank_id ORDER BY month_key DESC
        ) AS last_row,
        COUNT(*) OVER (PARTITION BY bank_id) AS eligible_months
    FROM bank_month
),
endpoints AS (
    SELECT
        bank_id,
        bank_name_standardized,
        MAX(eligible_months) AS eligible_months,
        MAX(CASE WHEN first_row = 1 THEN technical_decline_percent END)
            AS first_eligible_percent,
        MAX(CASE WHEN last_row = 1 THEN technical_decline_percent END)
            AS last_eligible_percent
    FROM ranked
    GROUP BY bank_id, bank_name_standardized
)
SELECT
    bank_name_standardized,
    eligible_months,
    first_eligible_percent,
    last_eligible_percent,
    last_eligible_percent - first_eligible_percent AS change_percentage_points,
    CASE
        WHEN last_eligible_percent < first_eligible_percent THEN 'improved'
        WHEN last_eligible_percent > first_eligible_percent THEN 'deteriorated'
        ELSE 'unchanged'
    END AS endpoint_direction
FROM endpoints
WHERE eligible_months >= 18
ORDER BY change_percentage_points;

-- Query 15: Cross-role identity safeguard. dim_bank deliberately stores
-- separate role identities; a name-key overlap is not verified identity.
-- No remitter-versus-beneficiary performance join is performed.
SELECT
    participant_role,
    COUNT(*) AS role_specific_bank_identities,
    'No cross-role identity mapping was verified; compare roles separately.'
        AS comparison_status
FROM dim_bank
GROUP BY participant_role
ORDER BY participant_role;

-- Query 16: Reversal KPI sensitivity (supplemental).
-- Retain both the observed archive rate and the review-gated primary KPI.
-- The observed row still excludes missing/invalid
-- fields and the unexpected percent marker on the reversal-count field.
WITH observed_reversal_rows AS (
    SELECT
        debit_reversal_count_mn,
        debit_reversal_success_percent
    FROM fact_remitter_performance
    WHERE debit_reversal_count_mn IS NOT NULL
      AND debit_reversal_count_mn >= 0
      AND debit_reversal_success_percent BETWEEN 0 AND 100
      AND NOT JSON_CONTAINS(
          quality_flags,
          JSON_QUOTE('reversal_count_has_unexpected_percent_symbol')
      )
)
SELECT
    'Observed archive values (all valid months)' AS result_basis,
    COUNT(*) AS eligible_rows,
    SUM(debit_reversal_count_mn) AS eligible_reversal_count_mn,
    SUM(debit_reversal_count_mn * debit_reversal_success_percent)
        / NULLIF(SUM(debit_reversal_count_mn), 0)
        AS reversal_count_weighted_success_percent
FROM observed_reversal_rows

UNION ALL

SELECT
    'Review-gated primary KPI',
    COUNT(*),
    SUM(debit_reversal_count_mn),
    SUM(debit_reversal_count_mn * debit_reversal_success_percent)
        / NULLIF(SUM(debit_reversal_count_mn), 0)
FROM vw_remitter_reversal_kpi_eligible;
