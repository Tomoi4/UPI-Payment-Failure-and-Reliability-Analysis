-- Run once after schema.sql in the dedicated upi_payment_analytics database.
-- These views intentionally filter unreconciled/invalid role metrics.
USE upi_payment_analytics;

CREATE VIEW vw_remitter_kpi_eligible AS
SELECT
    r.*,
    CASE
        WHEN r.approved_percent BETWEEN 0 AND 100
         AND r.primary_percentage_sum_status = 'within_rounding_tolerance'
        THEN 1 ELSE 0
    END AS approval_kpi_eligible,
    CASE
        WHEN r.technical_declined_percent BETWEEN 0 AND 100
         AND r.primary_percentage_sum_status = 'within_rounding_tolerance'
        THEN 1 ELSE 0
    END AS technical_kpi_eligible
FROM fact_remitter_performance AS r
WHERE r.total_volume_mn >= 0
  AND r.approved_percent BETWEEN 0 AND 100
  AND r.business_declined_percent BETWEEN 0 AND 100
  AND r.technical_declined_percent BETWEEN 0 AND 100
  AND r.primary_percentage_sum_status = 'within_rounding_tolerance';

CREATE VIEW vw_beneficiary_kpi_eligible AS
SELECT
    b.*,
    CASE
        WHEN b.approved_percent BETWEEN 0 AND 100
         AND b.primary_percentage_sum_status = 'within_rounding_tolerance'
        THEN 1 ELSE 0
    END AS approval_kpi_eligible,
    CASE
        WHEN b.technical_declined_percent BETWEEN 0 AND 100
         AND b.primary_percentage_sum_status = 'within_rounding_tolerance'
        THEN 1 ELSE 0
    END AS technical_kpi_eligible
FROM fact_beneficiary_performance AS b
WHERE b.total_volume_mn >= 0
  AND b.approved_percent BETWEEN 0 AND 100
  AND b.business_declined_percent BETWEEN 0 AND 100
  AND b.technical_declined_percent BETWEEN 0 AND 100
  AND b.primary_percentage_sum_status = 'within_rounding_tolerance';

CREATE VIEW vw_remitter_monthly_kpis AS
SELECT
    month_key,
    COUNT(*) AS eligible_bank_rows,
    SUM(total_volume_mn) AS eligible_volume_mn,
    SUM(total_volume_mn * approved_percent)
        / NULLIF(SUM(total_volume_mn), 0) AS volume_weighted_approval_percent,
    SUM(total_volume_mn * business_declined_percent)
        / NULLIF(SUM(total_volume_mn), 0) AS volume_weighted_business_declined_percent,
    SUM(total_volume_mn * technical_declined_percent)
        / NULLIF(SUM(total_volume_mn), 0) AS volume_weighted_technical_declined_percent,
    SUM(estimated_technical_declined_transactions_mn)
        AS estimated_technical_declined_transactions_mn
FROM vw_remitter_kpi_eligible
GROUP BY month_key;

CREATE VIEW vw_beneficiary_monthly_kpis AS
SELECT
    month_key,
    COUNT(*) AS eligible_bank_rows,
    SUM(total_volume_mn) AS eligible_volume_mn,
    SUM(total_volume_mn * approved_percent)
        / NULLIF(SUM(total_volume_mn), 0) AS volume_weighted_approval_percent,
    SUM(total_volume_mn * business_declined_percent)
        / NULLIF(SUM(total_volume_mn), 0) AS volume_weighted_business_declined_percent,
    SUM(total_volume_mn * technical_declined_percent)
        / NULLIF(SUM(total_volume_mn), 0) AS volume_weighted_technical_declined_percent,
    SUM(estimated_technical_declined_transactions_mn)
        AS estimated_technical_declined_transactions_mn
FROM vw_beneficiary_kpi_eligible
GROUP BY month_key;

-- Reversal success is weighted by the published reversal count, not total UPI
-- volume. Invalid count units, missing fields, and source-wide IQR review
-- months are retained in the fact table but cannot contribute to this KPI.
CREATE VIEW vw_remitter_reversal_kpi_eligible AS
SELECT r.*
FROM fact_remitter_performance AS r
WHERE r.debit_reversal_count_mn IS NOT NULL
  AND r.debit_reversal_count_mn >= 0
  AND r.debit_reversal_success_percent BETWEEN 0 AND 100
  AND NOT JSON_CONTAINS(
      r.quality_flags,
      JSON_QUOTE('reversal_count_has_unexpected_percent_symbol')
  )
  AND NOT JSON_CONTAINS(
      r.quality_flags,
      JSON_QUOTE('reversal_success_month_iqr_outlier')
  );

CREATE VIEW vw_remitter_monthly_reversal_kpis AS
SELECT
    month_key,
    COUNT(*) AS eligible_reversal_bank_rows,
    SUM(debit_reversal_count_mn) AS eligible_reversal_count_mn,
    SUM(debit_reversal_count_mn * debit_reversal_success_percent)
        / NULLIF(SUM(debit_reversal_count_mn), 0)
        AS reversal_count_weighted_success_percent
FROM vw_remitter_reversal_kpi_eligible
GROUP BY month_key;

CREATE VIEW vw_national_monthly_statistics AS
SELECT
    n.month_key,
    m.reporting_date,
    m.financial_year,
    m.financial_quarter,
    n.banks_live_on_upi,
    n.upi_volume_mn,
    n.upi_value_crore,
    n.source_filename,
    n.source_row_number
FROM fact_national_monthly_statistics AS n
JOIN dim_month AS m ON m.month_key = n.month_key;
