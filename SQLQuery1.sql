CREATE DATABASE SuperstoreDB;
GO

USE SuperstoreDB;
GO

CREATE TABLE dbo.stg_central_superstore (
    [Row ID]        INT,
    [Order ID]      NVARCHAR(25),
    [Order Date]    DATE,
    [Ship Date]     DATE,
    [Ship Mode]     NVARCHAR(30),
    [Customer ID]   NVARCHAR(20),
    [Customer Name] NVARCHAR(100),
    [Segment]       NVARCHAR(30),
    [Country]       NVARCHAR(50),
    [City]          NVARCHAR(60),
    [State]         NVARCHAR(50),
    [Postal Code]   INT,
    [Region]        NVARCHAR(30),
    [Product ID]    NVARCHAR(25),
    [Category]      NVARCHAR(40),
    [Sub-Category]  NVARCHAR(40),
    [Product Name]  NVARCHAR(200),
    [Sales]         DECIMAL(12, 4),
    [Quantity]      INT,
    [Discount]      DECIMAL(5, 4),
    [Profit]        DECIMAL(12, 4)
);
GO