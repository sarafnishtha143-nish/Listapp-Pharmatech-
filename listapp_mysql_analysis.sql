-- ============================================================================
-- ListApp Pharmatech Pvt Ltd, Indore (HQ: Vijay Nagar, Indore)
-- Senior Data Analyst — Simple & Clear MySQL Business Analysis
-- ============================================================================
-- Step 0: Create Database & Table (MySQL 8.0+)
-- Note: Export your cleaned DataFrame from the .ipynb notebook using:
--       df.to_csv("cleaned_listapp_pharma.csv", index=False)
--       Then import it into `pharma_sales` via MySQL Workbench Table Data Import Wizard
--       or LOAD DATA LOCAL INFILE.
-- ============================================================================

CREATE DATABASE IF NOT EXISTS listapp_pharma_db;
USE listapp_pharma_db;

CREATE TABLE IF NOT EXISTS pharma_sales (
    record_id VARCHAR(30) PRIMARY KEY,
    company_name VARCHAR(100),
    sku_code VARCHAR(30),
    brand_name VARCHAR(100),
    composition VARCHAR(255),
    manufacturer VARCHAR(100),
    dosage_form VARCHAR(50),
    pack_size VARCHAR(50),
    schedule_type VARCHAR(30),
    therapeutic_category VARCHAR(80),
    distributor_zone VARCHAR(80),
    order_date DATE,
    expiry_date DATE,
    mrp_inr DECIMAL(10, 2),
    ptr_inr DECIMAL(10, 2),
    units_sold INT,
    gst_percent DECIMAL(5, 2),
    is_sku_active BOOLEAN,
    has_date_anomaly BOOLEAN,
    has_pricing_anomaly BOOLEAN,
    had_composition_mismatch BOOLEAN,
    order_month VARCHAR(7),
    order_quarter VARCHAR(10),
    days_to_expiry INT,
    gross_revenue_inr DECIMAL(12, 2),
    net_revenue_inr DECIMAL(12, 2),
    retailer_margin_inr DECIMAL(12, 2),
    margin_pct DECIMAL(5, 2)
);


-- ----------------------------------------------------------------------------
-- 1. Executive Business Overview (Overall KPIs)
-- ----------------------------------------------------------------------------
SELECT
    COUNT(*) AS total_orders,
    COUNT(DISTINCT sku_code) AS unique_skus,
    COUNT(DISTINCT manufacturer) AS total_manufacturers,
    SUM(units_sold) AS total_units_sold,
    ROUND(SUM(gross_revenue_inr), 2) AS total_gross_mrp_inr,
    ROUND(SUM(net_revenue_inr), 2) AS total_net_ptr_inr,
    ROUND(SUM(retailer_margin_inr), 2) AS total_retailer_margin_inr,
    ROUND(AVG(margin_pct), 2) AS avg_margin_pct
FROM pharma_sales;


-- ----------------------------------------------------------------------------
-- 2. Top 10 Revenue-Generating Brands & Revenue Share %
-- ----------------------------------------------------------------------------
SELECT
    sku_code,
    brand_name,
    therapeutic_category,
    manufacturer,
    SUM(units_sold) AS total_units,
    ROUND(SUM(net_revenue_inr), 2) AS net_revenue_inr,
    ROUND(
        SUM(net_revenue_inr) * 100.0 / (SELECT SUM(net_revenue_inr) FROM pharma_sales),
        2
    ) AS revenue_share_pct,
    ROUND(AVG(margin_pct), 2) AS avg_margin_pct
FROM pharma_sales
GROUP BY sku_code, brand_name, therapeutic_category, manufacturer
ORDER BY net_revenue_inr DESC
LIMIT 10;


-- ----------------------------------------------------------------------------
-- 3. Indore Zone-wise Sales Performance (Vijay Nagar HQ vs Other Zones)
-- ----------------------------------------------------------------------------
SELECT
    distributor_zone,
    CASE
        WHEN distributor_zone = 'Vijay Nagar' THEN 'Headquarters Hub'
        ELSE 'Regional Hub'
    END AS hub_type,
    COUNT(*) AS total_orders,
    SUM(units_sold) AS total_units,
    ROUND(SUM(net_revenue_inr), 2) AS net_revenue_inr,
    ROUND(AVG(net_revenue_inr), 2) AS avg_order_value_inr
FROM pharma_sales
GROUP BY distributor_zone, hub_type
ORDER BY net_revenue_inr DESC;


-- ----------------------------------------------------------------------------
-- 4. Monthly Revenue Trend & Month-over-Month (MoM) Growth %
-- ----------------------------------------------------------------------------
WITH monthly_sales AS (
    SELECT
        order_month,
        COUNT(*) AS total_orders,
        SUM(units_sold) AS total_units,
        ROUND(SUM(net_revenue_inr), 2) AS net_revenue_inr
    FROM pharma_sales
    GROUP BY order_month
)
SELECT
    order_month,
    total_orders,
    total_units,
    net_revenue_inr,
    LAG(net_revenue_inr) OVER (ORDER BY order_month) AS prev_month_revenue,
    ROUND(
        (net_revenue_inr - LAG(net_revenue_inr) OVER (ORDER BY order_month)) * 100.0
        / NULLIF(LAG(net_revenue_inr) OVER (ORDER BY order_month), 0),
        2
    ) AS mom_growth_pct
FROM monthly_sales
ORDER BY order_month;


-- ----------------------------------------------------------------------------
-- 5. Therapeutic Category Revenue & Margin Analysis
-- ----------------------------------------------------------------------------
SELECT
    therapeutic_category,
    COUNT(DISTINCT sku_code) AS sku_count,
    SUM(units_sold) AS total_units,
    ROUND(SUM(net_revenue_inr), 2) AS net_revenue_inr,
    ROUND(SUM(retailer_margin_inr), 2) AS retailer_margin_inr,
    ROUND(AVG(margin_pct), 2) AS avg_margin_pct
FROM pharma_sales
GROUP BY therapeutic_category
ORDER BY net_revenue_inr DESC;


-- ----------------------------------------------------------------------------
-- 6. Regulatory Schedule Type Mix (OTC vs Prescription Schedules)
-- ----------------------------------------------------------------------------
SELECT
    schedule_type,
    COUNT(DISTINCT sku_code) AS sku_count,
    COUNT(*) AS total_orders,
    SUM(units_sold) AS total_units,
    ROUND(SUM(net_revenue_inr), 2) AS net_revenue_inr
FROM pharma_sales
GROUP BY schedule_type
ORDER BY net_revenue_inr DESC;


-- ----------------------------------------------------------------------------
-- 7. Top Brand per Manufacturer (Vendor Negotiation Insights)
-- ----------------------------------------------------------------------------
WITH mfg_ranked AS (
    SELECT
        manufacturer,
        brand_name,
        SUM(units_sold) AS total_units,
        ROUND(SUM(net_revenue_inr), 2) AS net_revenue_inr,
        DENSE_RANK() OVER (
            PARTITION BY manufacturer
            ORDER BY SUM(net_revenue_inr) DESC
        ) AS brand_rank
    FROM pharma_sales
    GROUP BY manufacturer, brand_name
)
SELECT
    manufacturer,
    brand_name AS top_brand,
    total_units,
    net_revenue_inr
FROM mfg_ranked
WHERE brand_rank = 1
ORDER BY net_revenue_inr DESC;


-- ----------------------------------------------------------------------------
-- 8. Shelf-Life & Expiry Risk Segmentation (FEFO Inventory Control)
-- ----------------------------------------------------------------------------
SELECT
    CASE
        WHEN days_to_expiry < 270 THEN 'High Risk (< 9 Months)'
        WHEN days_to_expiry BETWEEN 270 AND 540 THEN 'Moderate (9-18 Months)'
        ELSE 'Safe (> 18 Months)'
    END AS expiry_risk_bucket,
    COUNT(*) AS total_orders,
    SUM(units_sold) AS total_units,
    ROUND(SUM(net_revenue_inr), 2) AS net_revenue_inr
FROM pharma_sales
GROUP BY expiry_risk_bucket
ORDER BY net_revenue_inr DESC;


-- ----------------------------------------------------------------------------
-- 9. Dosage Form Demand & Average Pricing
-- ----------------------------------------------------------------------------
SELECT
    dosage_form,
    COUNT(DISTINCT sku_code) AS sku_count,
    SUM(units_sold) AS total_units,
    ROUND(AVG(mrp_inr), 2) AS avg_mrp_inr,
    ROUND(AVG(ptr_inr), 2) AS avg_ptr_inr,
    ROUND(SUM(net_revenue_inr), 2) AS net_revenue_inr
FROM pharma_sales
GROUP BY dosage_form
ORDER BY net_revenue_inr DESC;


-- ----------------------------------------------------------------------------
-- 10. Post-Cleaning Data Quality Audit
-- ----------------------------------------------------------------------------
SELECT
    SUM(CASE WHEN has_date_anomaly = TRUE THEN 1 ELSE 0 END) AS date_anomalies_fixed,
    SUM(CASE WHEN has_pricing_anomaly = TRUE THEN 1 ELSE 0 END) AS pricing_anomalies_fixed,
    SUM(CASE WHEN had_composition_mismatch = TRUE THEN 1 ELSE 0 END) AS composition_mismatches_fixed,
    SUM(CASE WHEN is_sku_active = TRUE THEN 1 ELSE 0 END) AS active_sku_orders,
    SUM(CASE WHEN is_sku_active = FALSE THEN 1 ELSE 0 END) AS inactive_sku_orders
FROM pharma_sales;
