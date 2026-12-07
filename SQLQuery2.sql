USE SuperstoreDB;
GO

-- 1. Create clean staging table
DROP TABLE IF EXISTS dbo.Central_Superstore;
GO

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

-- 2. Bulk load CSV (handles commas & quotes inside Product_Name natively)
BULK INSERT dbo.Central_Superstore
FROM 'C:\Users\Marco\Downloads\Central_Superstore.csv'
WITH (
    FORMAT = 'CSV',
    FIRSTROW = 2
);
GO

-- 3. Populate your 4 dimension/header tables first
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

-- 4. Populate the fact table second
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

-- 5. Validate row counts and financial totals
SELECT 'dim_customers'    AS table_name, COUNT(*) AS row_count FROM dbo.dim_customers    -- Expected: 629
UNION ALL
SELECT 'dim_locations',                  COUNT(*)              FROM dbo.dim_locations    -- Expected: 195
UNION ALL
SELECT 'dim_products',                   COUNT(*)              FROM dbo.dim_products     -- Expected: 1,326
UNION ALL
SELECT 'dim_orders',                     COUNT(*)              FROM dbo.dim_orders       -- Expected: 1,175
UNION ALL
SELECT 'fact_order_items',               COUNT(*)              FROM dbo.fact_order_items;-- Expected: 2,323

SELECT
    ROUND(SUM(sales), 2)  AS total_sales,   -- Expected: 501239.89
    ROUND(SUM(profit), 2) AS total_profit   -- Expected: 39706.36
FROM dbo.fact_order_items;