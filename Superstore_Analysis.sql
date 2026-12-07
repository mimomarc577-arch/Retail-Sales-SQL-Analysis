/* ============================================================================
   MINI-PROJECT 5: RETAIL SALES & PROFITABILITY ANALYSIS USING SQL
   Database Engine : Microsoft SQL Server (T-SQL)
   Database Name   : SuperstoreDB
   Author          : Marco Maged
   Dataset         : Central_Superstore.xlsx (Central_Region — 2,323 rows)
   Schema Design   : 5 Normalized Tables in Third Normal Form (3NF)
   ============================================================================ */

-- ============================================================================
-- PART 1 & 2: DATABASE INITIALIZATION & 3NF RELATIONAL SCHEMA CREATION
-- ============================================================================

CREATE DATABASE SuperstoreDB;
GO

USE SuperstoreDB;
GO

-- Drop existing tables in dependency order if re-running script
DROP TABLE IF EXISTS dbo.fact_order_items;
DROP TABLE IF EXISTS dbo.dim_orders;
DROP TABLE IF EXISTS dbo.dim_products;
DROP TABLE IF EXISTS dbo.dim_locations;
DROP TABLE IF EXISTS dbo.dim_customers;
DROP TABLE IF EXISTS dbo.Central_Superstore;
GO

-- 1. Customers Dimension (629 unique customers)
CREATE TABLE dbo.dim_customers (
    customer_id   NVARCHAR(20)  PRIMARY KEY,
    customer_name NVARCHAR(100) NOT NULL,
    segment       NVARCHAR(30)  NOT NULL
);

-- 2. Locations Dimension (195 unique postal codes across 13 Central US states)
CREATE TABLE dbo.dim_locations (
    postal_code INT          PRIMARY KEY,
    city        NVARCHAR(60) NOT NULL,
    state       NVARCHAR(50) NOT NULL,
    country     NVARCHAR(50) NOT NULL,
    region      NVARCHAR(30) NOT NULL
);

-- 3. Products Dimension (1,326 unique Product ID + Product Name combinations)
CREATE TABLE dbo.dim_products (
    product_key  INT           IDENTITY(1,1) PRIMARY KEY,
    product_id   NVARCHAR(25)  NOT NULL,
    product_name NVARCHAR(200) NOT NULL,
    category     NVARCHAR(40)  NOT NULL,
    sub_category NVARCHAR(40)  NOT NULL,
    CONSTRAINT uq_product_id_name UNIQUE (product_id, product_name)
);

-- 4. Orders Header Table (1,175 unique orders)
CREATE TABLE dbo.dim_orders (
    order_id    NVARCHAR(25) PRIMARY KEY,
    order_date  DATE         NOT NULL,
    ship_date   DATE         NOT NULL,
    ship_mode   NVARCHAR(30) NOT NULL,
    customer_id NVARCHAR(20) NOT NULL,
    postal_code INT          NOT NULL,
    CONSTRAINT fk_orders_customer FOREIGN KEY (customer_id) REFERENCES dbo.dim_customers(customer_id),
    CONSTRAINT fk_orders_location FOREIGN KEY (postal_code) REFERENCES dbo.dim_locations(postal_code),
    CONSTRAINT chk_ship_dates     CHECK (ship_date >= order_date)
);

-- 5. Order Line-Items Fact Table (2,323 transaction line items)
CREATE TABLE dbo.fact_order_items (
    row_id      INT            PRIMARY KEY,
    order_id    NVARCHAR(25)   NOT NULL,
    product_key INT            NOT NULL,
    sales       DECIMAL(12, 4) NOT NULL,
    quantity    INT            NOT NULL CHECK (quantity > 0),
    discount    DECIMAL(5, 4)  NOT NULL CHECK (discount >= 0 AND discount <= 1),
    profit      DECIMAL(12, 4) NOT NULL,
    CONSTRAINT fk_fact_order   FOREIGN KEY (order_id)    REFERENCES dbo.dim_orders(order_id),
    CONSTRAINT fk_fact_product FOREIGN KEY (product_key) REFERENCES dbo.dim_products(product_key)
);
GO

-- ============================================================================
-- PART 3: STAGING IMPORT, DIMENSION/FACT POPULATION & DATA VALIDATION
-- ============================================================================

CREATE TABLE dbo.Central_Superstore (
    Row_ID        INT,
    Order_ID      NVARCHAR(50),
    Order_Date    NVARCHAR(30),
    Ship_Date     NVARCHAR(30),
    Ship_Mode     NVARCHAR(50),
    Customer_ID   NVARCHAR(50),
    Customer_Name NVARCHAR(100),
    Segment       NVARCHAR(50),
    Country       NVARCHAR(50),
    City          NVARCHAR(60),
    State         NVARCHAR(50),
    Postal_Code   INT,
    Region        NVARCHAR(50),
    Product_ID    NVARCHAR(50),
    Category      NVARCHAR(50),
    Sub_Category  NVARCHAR(50),
    Product_Name  NVARCHAR(255),
    Sales         DECIMAL(12, 4),
    Quantity      INT,
    Discount      DECIMAL(5, 4),
    Profit        DECIMAL(12, 4)
);
GO

-- Bulk load CSV file (update file path if executing on another machine)
BULK INSERT dbo.Central_Superstore
FROM 'C:\Users\Marco\Downloads\Central_Superstore.csv'
WITH (
    FORMAT = 'CSV',
    FIRSTROW = 2
);
GO

-- Populate Dimension Tables
INSERT INTO dbo.dim_customers (customer_id, customer_name, segment)
SELECT DISTINCT Customer_ID, Customer_Name, Segment
FROM dbo.Central_Superstore;

INSERT INTO dbo.dim_locations (postal_code, city, state, country, region)
SELECT DISTINCT Postal_Code, City, State, Country, Region
FROM dbo.Central_Superstore;

INSERT INTO dbo.dim_products (product_id, product_name, category, sub_category)
SELECT DISTINCT Product_ID, Product_Name, Category, Sub_Category
FROM dbo.Central_Superstore;

INSERT INTO dbo.dim_orders (order_id, order_date, ship_date, ship_mode, customer_id, postal_code)
SELECT DISTINCT
    Order_ID,
    TRY_CONVERT(DATE, Order_Date),
    TRY_CONVERT(DATE, Ship_Date),
    Ship_Mode,
    Customer_ID,
    Postal_Code
FROM dbo.Central_Superstore;

-- Populate Central Fact Table
INSERT INTO dbo.fact_order_items (row_id, order_id, product_key, sales, quantity, discount, profit)
SELECT
    s.Row_ID,
    s.Order_ID,
    p.product_key,
    s.Sales,
    s.Quantity,
    s.Discount,
    s.Profit
FROM dbo.Central_Superstore s
INNER JOIN dbo.dim_products p
    ON s.Product_ID = p.product_id
   AND s.Product_Name = p.product_name;
GO

-- Remove temporary staging table
DROP TABLE IF EXISTS dbo.Central_Superstore;
GO

-- Validation Checks (Row Counts & Financial Totals Reconciliation)
SELECT 'dim_customers'    AS table_name, COUNT(*) AS row_count FROM dbo.dim_customers    -- 629
UNION ALL
SELECT 'dim_locations',                  COUNT(*)              FROM dbo.dim_locations    -- 195
UNION ALL
SELECT 'dim_products',                   COUNT(*)              FROM dbo.dim_products     -- 1,326
UNION ALL
SELECT 'dim_orders',                     COUNT(*)              FROM dbo.dim_orders       -- 1,175
UNION ALL
SELECT 'fact_order_items',               COUNT(*)              FROM dbo.fact_order_items;-- 2,323

SELECT
    ROUND(SUM(sales), 2)  AS total_sales,   -- 501239.89
    ROUND(SUM(profit), 2) AS total_profit   -- 39706.36
FROM dbo.fact_order_items;
GO

-- ============================================================================
-- PART 4: CORE ANALYTICAL QUERIES & MULTI-TABLE JOINS
-- ============================================================================

-- Q1: Executive KPI Summary (Total Sales, Profit, Margin %, Max Sales, Discount %)
SELECT
    COUNT(DISTINCT o.order_id)                                AS total_orders,
    COUNT(f.row_id)                                           AS total_line_items,
    ROUND(SUM(f.sales), 2)                                    AS total_sales,
    ROUND(SUM(f.profit), 2)                                   AS total_profit,
    ROUND((SUM(f.profit) / SUM(f.sales)) * 100, 2)            AS overall_profit_margin_pct,
    ROUND(AVG(f.profit), 2)                                   AS avg_profit_per_item,
    ROUND(MAX(f.sales), 2)                                    AS max_single_item_sales,
    ROUND(AVG(f.discount) * 100, 2)                           AS avg_discount_pct
FROM dbo.fact_order_items f
INNER JOIN dbo.dim_orders o ON f.order_id = o.order_id;

-- Q2 (Required JOIN #1): Sales, Profitability & Discount Rate by State
SELECT
    l.state,
    COUNT(DISTINCT o.order_id)                                AS total_orders,
    ROUND(SUM(f.sales), 2)                                    AS total_sales,
    ROUND(SUM(f.profit), 2)                                   AS total_profit,
    ROUND((SUM(f.profit) / SUM(f.sales)) * 100, 2)            AS profit_margin_pct,
    ROUND(AVG(f.discount) * 100, 2)                           AS avg_discount_pct
FROM dbo.fact_order_items f
INNER JOIN dbo.dim_orders o    ON f.order_id = o.order_id
INNER JOIN dbo.dim_locations l ON o.postal_code = l.postal_code
GROUP BY l.state
ORDER BY total_sales DESC;

-- Q3: Top 10 Most Profitable Cities
SELECT TOP 10
    l.city,
    l.state,
    COUNT(DISTINCT o.order_id)                                AS total_orders,
    ROUND(SUM(f.sales), 2)                                    AS total_sales,
    ROUND(SUM(f.profit), 2)                                   AS total_profit
FROM dbo.fact_order_items f
INNER JOIN dbo.dim_orders o    ON f.order_id = o.order_id
INNER JOIN dbo.dim_locations l ON o.postal_code = l.postal_code
GROUP BY l.city, l.state
ORDER BY total_profit DESC;

-- Q4: Loss-Making States Only (Using HAVING Filter)
SELECT
    l.state,
    COUNT(DISTINCT o.order_id)                                AS total_orders,
    ROUND(SUM(f.sales), 2)                                    AS total_sales,
    ROUND(SUM(f.profit), 2)                                   AS total_loss,
    ROUND(AVG(f.discount) * 100, 2)                           AS avg_discount_pct
FROM dbo.fact_order_items f
INNER JOIN dbo.dim_orders o    ON f.order_id = o.order_id
INNER JOIN dbo.dim_locations l ON o.postal_code = l.postal_code
GROUP BY l.state
HAVING SUM(f.profit) < 0
ORDER BY total_loss ASC;

-- Q5: Customer Segment Sales & Profitability Performance
SELECT
    c.segment,
    COUNT(DISTINCT c.customer_id)                             AS unique_customers,
    COUNT(DISTINCT o.order_id)                                AS total_orders,
    ROUND(SUM(f.sales), 2)                                    AS total_sales,
    ROUND(SUM(f.profit), 2)                                   AS total_profit,
    ROUND((SUM(f.profit) / SUM(f.sales)) * 100, 2)            AS profit_margin_pct
FROM dbo.fact_order_items f
INNER JOIN dbo.dim_orders o    ON f.order_id = o.order_id
INNER JOIN dbo.dim_customers c ON o.customer_id = c.customer_id
GROUP BY c.segment
ORDER BY total_sales DESC;

-- Q6: Monthly Sales Trends & Month-over-Month (MoM) Growth %
WITH monthly_sales AS (
    SELECT
        YEAR(o.order_date)                                    AS order_year,
        MONTH(o.order_date)                                   AS order_month,
        FORMAT(o.order_date, 'yyyy-MM')                       AS year_month,
        ROUND(SUM(f.sales), 2)                                AS monthly_sales,
        ROUND(SUM(f.profit), 2)                               AS monthly_profit
    FROM dbo.fact_order_items f
    INNER JOIN dbo.dim_orders o ON f.order_id = o.order_id
    GROUP BY YEAR(o.order_date), MONTH(o.order_date), FORMAT(o.order_date, 'yyyy-MM')
)
SELECT
    year_month,
    monthly_sales,
    monthly_profit,
    LAG(monthly_sales) OVER (ORDER BY order_year, order_month) AS prev_month_sales,
    ROUND(
        ((monthly_sales - LAG(monthly_sales) OVER (ORDER BY order_year, order_month))
        / NULLIF(LAG(monthly_sales) OVER (ORDER BY order_year, order_month), 0)) * 100, 2
    )                                                          AS mom_growth_pct
FROM monthly_sales
ORDER BY order_year, order_month;

-- Q7 (Required JOIN #2): Average Profit & Discount Rate by Product Category & Sub-Category
SELECT
    p.category,
    p.sub_category,
    SUM(f.quantity)                                           AS units_sold,
    ROUND(SUM(f.sales), 2)                                    AS total_sales,
    ROUND(SUM(f.profit), 2)                                   AS total_profit,
    ROUND(AVG(f.profit), 2)                                   AS avg_profit_per_item,
    ROUND(AVG(f.discount) * 100, 2)                           AS avg_discount_pct
FROM dbo.fact_order_items f
INNER JOIN dbo.dim_products p ON f.product_key = p.product_key
GROUP BY p.category, p.sub_category
ORDER BY p.category, total_profit DESC;

-- Q8: Shipping Mode Performance & Average Fulfillment Lead Time (Days)
SELECT
    o.ship_mode,
    COUNT(DISTINCT o.order_id)                                AS total_orders,
    ROUND(AVG(CAST(DATEDIFF(DAY, o.order_date, o.ship_date) AS FLOAT)), 2) AS avg_shipping_days,
    ROUND(SUM(f.sales), 2)                                    AS total_sales,
    ROUND(SUM(f.profit), 2)                                   AS total_profit
FROM dbo.fact_order_items f
INNER JOIN dbo.dim_orders o ON f.order_id = o.order_id
GROUP BY o.ship_mode
ORDER BY total_orders DESC;

-- ============================================================================
-- PART 5: ADVANCED SQL (CASE STATEMENTS & SUBQUERIES)
-- ============================================================================

-- Q9 (CASE Statement #1): Classify Products into Profit Tiers
SELECT
    p.product_id,
    p.product_name,
    p.category,
    ROUND(SUM(f.sales), 2)                                    AS total_sales,
    ROUND(SUM(f.profit), 2)                                   AS total_profit,
    CASE
        WHEN SUM(f.profit) >= 500 THEN 'High Profit'
        WHEN SUM(f.profit) > 0    THEN 'Medium Profit'
        ELSE 'Low / Negative Profit'
    END                                                       AS profit_tier
FROM dbo.fact_order_items f
INNER JOIN dbo.dim_products p ON f.product_key = p.product_key
GROUP BY p.product_id, p.product_name, p.category
ORDER BY total_profit DESC;

-- Q10 (CASE Statement #2): Categorize States by Sales & Profitability Performance
SELECT
    l.state,
    ROUND(SUM(f.sales), 2)                                    AS total_sales,
    ROUND(SUM(f.profit), 2)                                   AS total_profit,
    CASE
        WHEN SUM(f.sales) >= 50000 AND SUM(f.profit) > 0  THEN 'High Sales - Profitable'
        WHEN SUM(f.sales) >= 50000 AND SUM(f.profit) <= 0 THEN 'High Sales - Loss Making'
        WHEN SUM(f.sales) < 50000  AND SUM(f.profit) > 0  THEN 'Moderate Sales - Profitable'
        ELSE 'Underperforming - Loss Making'
    END                                                       AS state_performance_tier
FROM dbo.fact_order_items f
INNER JOIN dbo.dim_orders o    ON f.order_id = o.order_id
INNER JOIN dbo.dim_locations l ON o.postal_code = l.postal_code
GROUP BY l.state
ORDER BY total_sales DESC;

-- Q11 (Subquery #1): Products with Total Profit Higher Than Average Product Profit
SELECT
    p.product_id,
    p.product_name,
    p.category,
    ROUND(SUM(f.sales), 2)                                    AS total_sales,
    ROUND(SUM(f.profit), 2)                                   AS total_profit
FROM dbo.fact_order_items f
INNER JOIN dbo.dim_products p ON f.product_key = p.product_key
GROUP BY p.product_id, p.product_name, p.category
HAVING SUM(f.profit) > (
    SELECT AVG(product_total_profit)
    FROM (
        SELECT SUM(profit) AS product_total_profit
        FROM dbo.fact_order_items
        GROUP BY product_key
    ) AS prod_avg
)
ORDER BY total_profit DESC;

-- Q12 (Subquery #2): States Performing Below Average State Sales
SELECT
    l.state,
    ROUND(SUM(f.sales), 2)                                    AS total_sales,
    ROUND(SUM(f.profit), 2)                                   AS total_profit
FROM dbo.fact_order_items f
INNER JOIN dbo.dim_orders o    ON f.order_id = o.order_id
INNER JOIN dbo.dim_locations l ON o.postal_code = l.postal_code
GROUP BY l.state
HAVING SUM(f.sales) < (
    SELECT AVG(state_total_sales)
    FROM (
        SELECT SUM(f2.sales) AS state_total_sales
        FROM dbo.fact_order_items f2
        INNER JOIN dbo.dim_orders o2    ON f2.order_id = o2.order_id
        INNER JOIN dbo.dim_locations l2 ON o2.postal_code = l2.postal_code
        GROUP BY l2.state
    ) AS state_avg
)
ORDER BY total_sales DESC;
GO
