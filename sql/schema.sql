-- Phase 3A schema for the approved aggregate UPI datasets.
-- Safe to rerun: no DROP, TRUNCATE, or data replacement is used.
CREATE DATABASE IF NOT EXISTS upi_payment_analytics
    CHARACTER SET utf8mb4
    COLLATE utf8mb4_0900_ai_ci;

USE upi_payment_analytics;

CREATE TABLE IF NOT EXISTS dim_month (
    month_key CHAR(7) NOT NULL,
    reporting_date DATE NOT NULL,
    calendar_year SMALLINT UNSIGNED NOT NULL,
    calendar_month TINYINT UNSIGNED NOT NULL,
    financial_year CHAR(9) NOT NULL,
    financial_quarter ENUM('Q1', 'Q2', 'Q3', 'Q4') NOT NULL,
    PRIMARY KEY (month_key),
    UNIQUE KEY uq_dim_month_reporting_date (reporting_date),
    CHECK (calendar_month BETWEEN 1 AND 12)
) ENGINE=InnoDB;

-- A bank identity is role-specific. Similar names in different roles are not
-- assumed to identify the same legal participant.
CREATE TABLE IF NOT EXISTS dim_bank (
    bank_id BIGINT UNSIGNED NOT NULL AUTO_INCREMENT,
    participant_role ENUM('remitter', 'beneficiary') NOT NULL,
    bank_name_key VARCHAR(255) NOT NULL,
    bank_name_standardized VARCHAR(255) NOT NULL,
    PRIMARY KEY (bank_id),
    UNIQUE KEY uq_dim_bank_role_key (participant_role, bank_name_key)
) ENGINE=InnoDB;

CREATE TABLE IF NOT EXISTS fact_remitter_performance (
    fact_id BIGINT UNSIGNED NOT NULL AUTO_INCREMENT,
    month_key CHAR(7) NOT NULL,
    bank_id BIGINT UNSIGNED NOT NULL,
    source_filename VARCHAR(255) NOT NULL,
    source_row_number SMALLINT UNSIGNED NOT NULL,
    source_record_id BIGINT UNSIGNED NOT NULL,
    bank_rank SMALLINT UNSIGNED NOT NULL,
    bank_rank_raw VARCHAR(32) NOT NULL,
    bank_name_original VARCHAR(255) NOT NULL,
    source_tab VARCHAR(128) NOT NULL,
    product_name VARCHAR(128) NOT NULL,
    total_volume_mn DECIMAL(20, 2) NOT NULL,
    total_volume_mn_raw VARCHAR(64) NOT NULL,
    approved_percent DECIMAL(9, 4) NOT NULL,
    approved_percent_raw VARCHAR(64) NOT NULL,
    business_declined_percent DECIMAL(9, 4) NOT NULL,
    business_declined_percent_raw VARCHAR(64) NOT NULL,
    technical_declined_percent DECIMAL(9, 4) NOT NULL,
    technical_declined_percent_raw VARCHAR(64) NOT NULL,
    debit_reversal_count_mn DECIMAL(20, 2) NULL,
    debit_reversal_count_mn_raw VARCHAR(64) NOT NULL,
    debit_reversal_success_percent DECIMAL(9, 4) NULL,
    debit_reversal_success_percent_raw VARCHAR(64) NOT NULL,
    primary_percentage_sum_pct DECIMAL(9, 4) NOT NULL,
    primary_percentage_sum_status VARCHAR(48) NOT NULL,
    estimated_approved_transactions_mn DECIMAL(22, 6) NULL,
    estimated_business_declined_transactions_mn DECIMAL(22, 6) NULL,
    estimated_technical_declined_transactions_mn DECIMAL(22, 6) NULL,
    quality_flags JSON NOT NULL,
    source_fingerprint CHAR(64) NOT NULL,
    PRIMARY KEY (fact_id),
    UNIQUE KEY uq_remitter_month_bank (month_key, bank_id),
    UNIQUE KEY uq_remitter_source_row (source_filename, source_row_number),
    KEY ix_remitter_bank_month (bank_id, month_key),
    KEY ix_remitter_month_quality (month_key, primary_percentage_sum_status),
    CONSTRAINT fk_remitter_month
        FOREIGN KEY (month_key) REFERENCES dim_month (month_key)
        ON UPDATE CASCADE ON DELETE RESTRICT,
    CONSTRAINT fk_remitter_bank
        FOREIGN KEY (bank_id) REFERENCES dim_bank (bank_id)
        ON UPDATE CASCADE ON DELETE RESTRICT
) ENGINE=InnoDB;

CREATE TABLE IF NOT EXISTS fact_beneficiary_performance (
    fact_id BIGINT UNSIGNED NOT NULL AUTO_INCREMENT,
    month_key CHAR(7) NOT NULL,
    bank_id BIGINT UNSIGNED NOT NULL,
    source_filename VARCHAR(255) NOT NULL,
    source_row_number SMALLINT UNSIGNED NOT NULL,
    source_record_id BIGINT UNSIGNED NOT NULL,
    bank_rank SMALLINT UNSIGNED NOT NULL,
    bank_rank_raw VARCHAR(32) NOT NULL,
    bank_name_original VARCHAR(255) NOT NULL,
    source_tab VARCHAR(128) NOT NULL,
    product_name VARCHAR(128) NOT NULL,
    total_volume_mn DECIMAL(20, 2) NOT NULL,
    total_volume_mn_raw VARCHAR(64) NOT NULL,
    approved_percent DECIMAL(9, 4) NOT NULL,
    approved_percent_raw VARCHAR(64) NOT NULL,
    business_declined_percent DECIMAL(9, 4) NOT NULL,
    business_declined_percent_raw VARCHAR(64) NOT NULL,
    technical_declined_percent DECIMAL(9, 4) NOT NULL,
    technical_declined_percent_raw VARCHAR(64) NOT NULL,
    deemed_approved_percent DECIMAL(9, 4) NOT NULL,
    deemed_approved_percent_raw VARCHAR(64) NOT NULL,
    primary_percentage_sum_pct DECIMAL(9, 4) NOT NULL,
    primary_percentage_sum_status VARCHAR(48) NOT NULL,
    estimated_approved_transactions_mn DECIMAL(22, 6) NULL,
    estimated_business_declined_transactions_mn DECIMAL(22, 6) NULL,
    estimated_technical_declined_transactions_mn DECIMAL(22, 6) NULL,
    estimated_deemed_approved_transactions_mn DECIMAL(22, 6) NULL,
    quality_flags JSON NOT NULL,
    source_fingerprint CHAR(64) NOT NULL,
    PRIMARY KEY (fact_id),
    UNIQUE KEY uq_beneficiary_month_bank (month_key, bank_id),
    UNIQUE KEY uq_beneficiary_source_row (source_filename, source_row_number),
    KEY ix_beneficiary_bank_month (bank_id, month_key),
    KEY ix_beneficiary_month_quality (month_key, primary_percentage_sum_status),
    CONSTRAINT fk_beneficiary_month
        FOREIGN KEY (month_key) REFERENCES dim_month (month_key)
        ON UPDATE CASCADE ON DELETE RESTRICT,
    CONSTRAINT fk_beneficiary_bank
        FOREIGN KEY (bank_id) REFERENCES dim_bank (bank_id)
        ON UPDATE CASCADE ON DELETE RESTRICT
) ENGINE=InnoDB;

CREATE TABLE IF NOT EXISTS fact_national_monthly_statistics (
    fact_id BIGINT UNSIGNED NOT NULL AUTO_INCREMENT,
    month_key CHAR(7) NOT NULL,
    source_filename VARCHAR(255) NOT NULL,
    source_row_number SMALLINT UNSIGNED NOT NULL,
    source_month_label VARCHAR(64) NOT NULL,
    banks_live_on_upi INT UNSIGNED NOT NULL,
    banks_live_on_upi_raw VARCHAR(64) NOT NULL,
    upi_volume_mn DECIMAL(20, 2) NOT NULL,
    upi_volume_mn_raw VARCHAR(64) NOT NULL,
    upi_value_crore DECIMAL(22, 2) NOT NULL,
    upi_value_crore_raw VARCHAR(64) NOT NULL,
    source_fingerprint CHAR(64) NOT NULL,
    PRIMARY KEY (fact_id),
    UNIQUE KEY uq_national_month (month_key),
    UNIQUE KEY uq_national_source_row (source_filename, source_row_number),
    CONSTRAINT fk_national_month
        FOREIGN KEY (month_key) REFERENCES dim_month (month_key)
        ON UPDATE CASCADE ON DELETE RESTRICT
) ENGINE=InnoDB;
