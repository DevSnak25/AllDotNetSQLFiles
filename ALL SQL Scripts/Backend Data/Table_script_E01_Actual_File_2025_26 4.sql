/* =====================================================================================
Create tables (one per Excel tab) ONLY if they do NOT already exist.
- Table name = sheet name
- ONLY Excel columns (plus InsertedDateTime logging column)
- All columns VARCHAR
- No square brackets for E01 tables
===================================================================================== */

-----------------------------------------------------------------
-- 1) Balancesheet
-----------------------------------------------------------------
IF OBJECT_ID('dbo.E01_Balancesheet','U') IS NULL
BEGIN
    CREATE TABLE dbo.E01_Balancesheet (
        FY VARCHAR(50) NULL,
        DataType VARCHAR(200) NULL,
        Metric VARCHAR(200) NULL,
        Category VARCHAR(200) NULL,
        Subcategory VARCHAR(200) NULL,
        APR VARCHAR(50) NULL,
        MAY VARCHAR(50) NULL,
        JUN VARCHAR(50) NULL,
        JUL VARCHAR(50) NULL,
        AUG VARCHAR(50) NULL,
        SEP VARCHAR(50) NULL,
        OCT VARCHAR(50) NULL,
        NOV VARCHAR(50) NULL,
        DEC VARCHAR(50) NULL,
        JAN VARCHAR(50) NULL,
        FEB VARCHAR(50) NULL,
        MAR VARCHAR(50) NULL,
        InsertedDateTime DATETIME DEFAULT GETDATE()
    );
END
GO

IF NOT EXISTS (SELECT 1 FROM sys.indexes WHERE name = 'IX_E01_Balancesheet_FY_DataType' AND object_id = OBJECT_ID('dbo.E01_Balancesheet'))
BEGIN
    CREATE NONCLUSTERED INDEX IX_E01_Balancesheet_FY_DataType ON dbo.E01_Balancesheet (FY, DataType);
END
GO

-----------------------------------------------------------------
-- 2) Othergain_and_Financeincome
-----------------------------------------------------------------
IF OBJECT_ID('dbo.E01_Othergain_and_Financeincome','U') IS NULL
BEGIN
    CREATE TABLE dbo.E01_Othergain_and_Financeincome (
        FY VARCHAR(50) NULL,
        DataType VARCHAR(200) NULL,
        Metric VARCHAR(200) NULL,
        Category VARCHAR(200) NULL,
        Subcategory VARCHAR(200) NULL,
        APR VARCHAR(50) NULL,
        MAY VARCHAR(50) NULL,
        JUN VARCHAR(50) NULL,
        JUL VARCHAR(50) NULL,
        AUG VARCHAR(50) NULL,
        SEP VARCHAR(50) NULL,
        OCT VARCHAR(50) NULL,
        NOV VARCHAR(50) NULL,
        DEC VARCHAR(50) NULL,
        JAN VARCHAR(50) NULL,
        FEB VARCHAR(50) NULL,
        MAR VARCHAR(50) NULL,
        InsertedDateTime DATETIME DEFAULT GETDATE()
    );
END
GO

IF NOT EXISTS (SELECT 1 FROM sys.indexes WHERE name = 'IX_E01_Othergain_and_Financeincome_FY_DataType' AND object_id = OBJECT_ID('dbo.E01_Othergain_and_Financeincome'))
BEGIN
    CREATE NONCLUSTERED INDEX IX_E01_Othergain_and_Financeincome_FY_DataType ON dbo.E01_Othergain_and_Financeincome (FY, DataType);
END
GO

-----------------------------------------------------------------
-- 3) AdminExpense
-----------------------------------------------------------------
IF OBJECT_ID('dbo.E01_AdminExpense','U') IS NULL
BEGIN
    CREATE TABLE dbo.E01_AdminExpense (
        FY VARCHAR(50) NULL,
        DataType VARCHAR(200) NULL,
        Metric VARCHAR(200) NULL,
        Category VARCHAR(200) NULL,
        Subcategory VARCHAR(200) NULL,
        APR VARCHAR(50) NULL,
        MAY VARCHAR(50) NULL,
        JUN VARCHAR(50) NULL,
        JUL VARCHAR(50) NULL,
        AUG VARCHAR(50) NULL,
        SEP VARCHAR(50) NULL,
        OCT VARCHAR(50) NULL,
        NOV VARCHAR(50) NULL,
        DEC VARCHAR(50) NULL,
        JAN VARCHAR(50) NULL,
        FEB VARCHAR(50) NULL,
        MAR VARCHAR(50) NULL,
        InsertedDateTime DATETIME DEFAULT GETDATE()
    );
END
GO

IF NOT EXISTS (SELECT 1 FROM sys.indexes WHERE name = 'IX_E01_AdminExpense_FY_DataType' AND object_id = OBJECT_ID('dbo.E01_AdminExpense'))
BEGIN
    CREATE NONCLUSTERED INDEX IX_E01_AdminExpense_FY_DataType ON dbo.E01_AdminExpense (FY, DataType);
END
GO

-----------------------------------------------------------------
-- 4) E01_Domestic_Product
-----------------------------------------------------------------
IF OBJECT_ID('dbo.E01_Domestic_Product','U') IS NULL
BEGIN
    CREATE TABLE dbo.E01_Domestic_Product (
        FY VARCHAR(50) NULL,
        DataType VARCHAR(200) NULL,
        Metric VARCHAR(200) NULL,
        Category VARCHAR(200) NULL,
        Subcategory VARCHAR(200) NULL,
        APR VARCHAR(50) NULL,
        MAY VARCHAR(50) NULL,
        JUN VARCHAR(50) NULL,
        JUL VARCHAR(50) NULL,
        AUG VARCHAR(50) NULL,
        SEP VARCHAR(50) NULL,
        OCT VARCHAR(50) NULL,
        NOV VARCHAR(50) NULL,
        DEC VARCHAR(50) NULL,
        JAN VARCHAR(50) NULL,
        FEB VARCHAR(50) NULL,
        MAR VARCHAR(50) NULL,
        InsertedDateTime DATETIME DEFAULT GETDATE()
    );
END
GO

IF NOT EXISTS (SELECT 1 FROM sys.indexes WHERE name = 'IX_E01_Domestic_Product_FY_DataType' AND object_id = OBJECT_ID('dbo.E01_Domestic_Product'))
BEGIN
    CREATE NONCLUSTERED INDEX IX_E01_Domestic_Product_FY_DataType ON dbo.E01_Domestic_Product (FY, DataType);
END
GO

-----------------------------------------------------------------
-- 5) E01_Domestic_Parts
-----------------------------------------------------------------
IF OBJECT_ID('dbo.E01_Domestic_Parts','U') IS NULL
BEGIN
    CREATE TABLE dbo.E01_Domestic_Parts (
        FY VARCHAR(50) NULL,
        DataType VARCHAR(200) NULL,
        Metric VARCHAR(200) NULL,
        Category VARCHAR(200) NULL,
        Subcategory VARCHAR(200) NULL,
        APR VARCHAR(50) NULL,
        MAY VARCHAR(50) NULL,
        JUN VARCHAR(50) NULL,
        JUL VARCHAR(50) NULL,
        AUG VARCHAR(50) NULL,
        SEP VARCHAR(50) NULL,
        OCT VARCHAR(50) NULL,
        NOV VARCHAR(50) NULL,
        DEC VARCHAR(50) NULL,
        JAN VARCHAR(50) NULL,
        FEB VARCHAR(50) NULL,
        MAR VARCHAR(50) NULL,
        InsertedDateTime DATETIME DEFAULT GETDATE()
    );
END
GO

IF NOT EXISTS (SELECT 1 FROM sys.indexes WHERE name = 'IX_E01_Domestic_Parts_FY_DataType' AND object_id = OBJECT_ID('dbo.E01_Domestic_Parts'))
BEGIN
    CREATE NONCLUSTERED INDEX IX_E01_Domestic_Parts_FY_DataType ON dbo.E01_Domestic_Parts (FY, DataType);
END
GO

-----------------------------------------------------------------
-- 6) E01_Dom_Man_Product_Expense
-----------------------------------------------------------------
IF OBJECT_ID('dbo.E01_Dom_Man_Product_Expense','U') IS NULL
BEGIN
    CREATE TABLE dbo.E01_Dom_Man_Product_Expense (
        FY VARCHAR(50) NULL,
        DataType VARCHAR(200) NULL,
        Metric VARCHAR(200) NULL,
        Category VARCHAR(200) NULL,
        Subcategory VARCHAR(200) NULL,
        APR VARCHAR(50) NULL,
        MAY VARCHAR(50) NULL,
        JUN VARCHAR(50) NULL,
        JUL VARCHAR(50) NULL,
        AUG VARCHAR(50) NULL,
        SEP VARCHAR(50) NULL,
        OCT VARCHAR(50) NULL,
        NOV VARCHAR(50) NULL,
        DEC VARCHAR(50) NULL,
        JAN VARCHAR(50) NULL,
        FEB VARCHAR(50) NULL,
        MAR VARCHAR(50) NULL,
        InsertedDateTime DATETIME DEFAULT GETDATE()
    );
END
GO

IF NOT EXISTS (SELECT 1 FROM sys.indexes WHERE name = 'IX_E01_Dom_Man_Product_Expense_FY_DataType' AND object_id = OBJECT_ID('dbo.E01_Dom_Man_Product_Expense'))
BEGIN
    CREATE NONCLUSTERED INDEX IX_E01_Dom_Man_Product_Expense_FY_DataType ON dbo.E01_Dom_Man_Product_Expense (FY, DataType);
END
GO

-----------------------------------------------------------------
-- 7) E01_Dom_Man_Parts_Expense
-----------------------------------------------------------------
IF OBJECT_ID('dbo.E01_Dom_Man_Parts_Expense','U') IS NULL
BEGIN
    CREATE TABLE dbo.E01_Dom_Man_Parts_Expense (
        FY VARCHAR(50) NULL,
        DataType VARCHAR(200) NULL,
        Metric VARCHAR(200) NULL,
        Category VARCHAR(200) NULL,
        Subcategory VARCHAR(200) NULL,
        APR VARCHAR(50) NULL,
        MAY VARCHAR(50) NULL,
        JUN VARCHAR(50) NULL,
        JUL VARCHAR(50) NULL,
        AUG VARCHAR(50) NULL,
        SEP VARCHAR(50) NULL,
        OCT VARCHAR(50) NULL,
        NOV VARCHAR(50) NULL,
        DEC VARCHAR(50) NULL,
        JAN VARCHAR(50) NULL,
        FEB VARCHAR(50) NULL,
        MAR VARCHAR(50) NULL,
        InsertedDateTime DATETIME DEFAULT GETDATE()
    );
END
GO

IF NOT EXISTS (SELECT 1 FROM sys.indexes WHERE name = 'IX_E01_Dom_Man_Parts_Expense_FY_DataType' AND object_id = OBJECT_ID('dbo.E01_Dom_Man_Parts_Expense'))
BEGIN
    CREATE NONCLUSTERED INDEX IX_E01_Dom_Man_Parts_Expense_FY_DataType ON dbo.E01_Dom_Man_Parts_Expense (FY, DataType);
END
GO

-----------------------------------------------------------------
-- 8) E01_Dom_Selling_Product_Expense
-----------------------------------------------------------------
IF OBJECT_ID('dbo.E01_Dom_Selling_Product_Expense','U') IS NULL
BEGIN
    CREATE TABLE dbo.E01_Dom_Selling_Product_Expense (
        FY VARCHAR(50) NULL,
        DataType VARCHAR(200) NULL,
        Metric VARCHAR(200) NULL,
        Category VARCHAR(200) NULL,
        Subcategory VARCHAR(200) NULL,
        APR VARCHAR(50) NULL,
        MAY VARCHAR(50) NULL,
        JUN VARCHAR(50) NULL,
        JUL VARCHAR(50) NULL,
        AUG VARCHAR(50) NULL,
        SEP VARCHAR(50) NULL,
        OCT VARCHAR(50) NULL,
        NOV VARCHAR(50) NULL,
        DEC VARCHAR(50) NULL,
        JAN VARCHAR(50) NULL,
        FEB VARCHAR(50) NULL,
        MAR VARCHAR(50) NULL,
        InsertedDateTime DATETIME DEFAULT GETDATE()
    );
END
GO

IF NOT EXISTS (SELECT 1 FROM sys.indexes WHERE name = 'IX_E01_Dom_Selling_Product_Expense_FY_DataType' AND object_id = OBJECT_ID('dbo.E01_Dom_Selling_Product_Expense'))
BEGIN
    CREATE NONCLUSTERED INDEX IX_E01_Dom_Selling_Product_Expense_FY_DataType ON dbo.E01_Dom_Selling_Product_Expense (FY, DataType);
END
GO

-----------------------------------------------------------------
-- 9) E01_Dom_Selling_Parts_Expense
-----------------------------------------------------------------
IF OBJECT_ID('dbo.E01_Dom_Selling_Parts_Expense','U') IS NULL
BEGIN
    CREATE TABLE dbo.E01_Dom_Selling_Parts_Expense (
        FY VARCHAR(50) NULL,
        DataType VARCHAR(200) NULL,
        Metric VARCHAR(200) NULL,
        Category VARCHAR(200) NULL,
        Subcategory VARCHAR(200) NULL,
        APR VARCHAR(50) NULL,
        MAY VARCHAR(50) NULL,
        JUN VARCHAR(50) NULL,
        JUL VARCHAR(50) NULL,
        AUG VARCHAR(50) NULL,
        SEP VARCHAR(50) NULL,
        OCT VARCHAR(50) NULL,
        NOV VARCHAR(50) NULL,
        DEC VARCHAR(50) NULL,
        JAN VARCHAR(50) NULL,
        FEB VARCHAR(50) NULL,
        MAR VARCHAR(50) NULL,
        InsertedDateTime DATETIME DEFAULT GETDATE()
    );
END
GO

IF NOT EXISTS (SELECT 1 FROM sys.indexes WHERE name = 'IX_E01_Dom_Selling_Parts_Expense_FY_DataType' AND object_id = OBJECT_ID('dbo.E01_Dom_Selling_Parts_Expense'))
BEGIN
    CREATE NONCLUSTERED INDEX IX_E01_Dom_Selling_Parts_Expense_FY_DataType ON dbo.E01_Dom_Selling_Parts_Expense (FY, DataType);
END
GO

-----------------------------------------------------------------
-- 10) E01_Export_Product
-----------------------------------------------------------------
IF OBJECT_ID('dbo.E01_Export_Product','U') IS NULL
BEGIN
    CREATE TABLE dbo.E01_Export_Product (
        FY VARCHAR(50) NULL,
        DataType VARCHAR(200) NULL,
        Metric VARCHAR(200) NULL,
        Category VARCHAR(200) NULL,
        Subcategory VARCHAR(200) NULL,
        APR VARCHAR(50) NULL,
        MAY VARCHAR(50) NULL,
        JUN VARCHAR(50) NULL,
        JUL VARCHAR(50) NULL,
        AUG VARCHAR(50) NULL,
        SEP VARCHAR(50) NULL,
        OCT VARCHAR(50) NULL,
        NOV VARCHAR(50) NULL,
        DEC VARCHAR(50) NULL,
        JAN VARCHAR(50) NULL,
        FEB VARCHAR(50) NULL,
        MAR VARCHAR(50) NULL,
        InsertedDateTime DATETIME DEFAULT GETDATE()
    );
END
GO

IF NOT EXISTS (SELECT 1 FROM sys.indexes WHERE name = 'IX_E01_Export_Product_FY_DataType' AND object_id = OBJECT_ID('dbo.E01_Export_Product'))
BEGIN
    CREATE NONCLUSTERED INDEX IX_E01_Export_Product_FY_DataType ON dbo.E01_Export_Product (FY, DataType);
END
GO

-----------------------------------------------------------------
-- 11) E01_Export_Parts
-----------------------------------------------------------------
IF OBJECT_ID('dbo.E01_Export_Parts','U') IS NULL
BEGIN
    CREATE TABLE dbo.E01_Export_Parts (
        FY VARCHAR(50) NULL,
        DataType VARCHAR(200) NULL,
        Metric VARCHAR(200) NULL,
        Category VARCHAR(200) NULL,
        Subcategory VARCHAR(200) NULL,
        APR VARCHAR(50) NULL,
        MAY VARCHAR(50) NULL,
        JUN VARCHAR(50) NULL,
        JUL VARCHAR(50) NULL,
        AUG VARCHAR(50) NULL,
        SEP VARCHAR(50) NULL,
        OCT VARCHAR(50) NULL,
        NOV VARCHAR(50) NULL,
        DEC VARCHAR(50) NULL,
        JAN VARCHAR(50) NULL,
        FEB VARCHAR(50) NULL,
        MAR VARCHAR(50) NULL,
        InsertedDateTime DATETIME DEFAULT GETDATE()
    );
END
GO

IF NOT EXISTS (SELECT 1 FROM sys.indexes WHERE name = 'IX_E01_Export_Parts_FY_DataType' AND object_id = OBJECT_ID('dbo.E01_Export_Parts'))
BEGIN
    CREATE NONCLUSTERED INDEX IX_E01_Export_Parts_FY_DataType ON dbo.E01_Export_Parts (FY, DataType);
END
GO

-----------------------------------------------------------------
-- 12) E01_Exp_Man_Product_Expense
-----------------------------------------------------------------
IF OBJECT_ID('dbo.E01_Exp_Man_Product_Expense','U') IS NULL
BEGIN
    CREATE TABLE dbo.E01_Exp_Man_Product_Expense (
        FY VARCHAR(50) NULL,
        DataType VARCHAR(200) NULL,
        Metric VARCHAR(200) NULL,
        Category VARCHAR(200) NULL,
        Subcategory VARCHAR(200) NULL,
        APR VARCHAR(50) NULL,
        MAY VARCHAR(50) NULL,
        JUN VARCHAR(50) NULL,
        JUL VARCHAR(50) NULL,
        AUG VARCHAR(50) NULL,
        SEP VARCHAR(50) NULL,
        OCT VARCHAR(50) NULL,
        NOV VARCHAR(50) NULL,
        DEC VARCHAR(50) NULL,
        JAN VARCHAR(50) NULL,
        FEB VARCHAR(50) NULL,
        MAR VARCHAR(50) NULL,
        InsertedDateTime DATETIME DEFAULT GETDATE()
    );
END
GO

IF NOT EXISTS (SELECT 1 FROM sys.indexes WHERE name = 'IX_E01_Exp_Man_Product_Expense_FY_DataType' AND object_id = OBJECT_ID('dbo.E01_Exp_Man_Product_Expense'))
BEGIN
    CREATE NONCLUSTERED INDEX IX_E01_Exp_Man_Product_Expense_FY_DataType ON dbo.E01_Exp_Man_Product_Expense (FY, DataType);
END
GO

-----------------------------------------------------------------
-- 13) E01_Exp_Man_Parts_Expense
-----------------------------------------------------------------
IF OBJECT_ID('dbo.E01_Exp_Man_Parts_Expense','U') IS NULL
BEGIN
    CREATE TABLE dbo.E01_Exp_Man_Parts_Expense (
        FY VARCHAR(50) NULL,
        DataType VARCHAR(200) NULL,
        Metric VARCHAR(200) NULL,
        Category VARCHAR(200) NULL,
        Subcategory VARCHAR(200) NULL,
        APR VARCHAR(50) NULL,
        MAY VARCHAR(50) NULL,
        JUN VARCHAR(50) NULL,
        JUL VARCHAR(50) NULL,
        AUG VARCHAR(50) NULL,
        SEP VARCHAR(50) NULL,
        OCT VARCHAR(50) NULL,
        NOV VARCHAR(50) NULL,
        DEC VARCHAR(50) NULL,
        JAN VARCHAR(50) NULL,
        FEB VARCHAR(50) NULL,
        MAR VARCHAR(50) NULL,
        InsertedDateTime DATETIME DEFAULT GETDATE()
    );
END
GO

IF NOT EXISTS (SELECT 1 FROM sys.indexes WHERE name = 'IX_E01_Exp_Man_Parts_Expense_FY_DataType' AND object_id = OBJECT_ID('dbo.E01_Exp_Man_Parts_Expense'))
BEGIN
    CREATE NONCLUSTERED INDEX IX_E01_Exp_Man_Parts_Expense_FY_DataType ON dbo.E01_Exp_Man_Parts_Expense (FY, DataType);
END
GO

-----------------------------------------------------------------
-- 14) E01_Exp_Selling_Product_Exp
-----------------------------------------------------------------
IF OBJECT_ID('dbo.E01_Exp_Selling_Product_Exp','U') IS NULL
BEGIN
    CREATE TABLE dbo.E01_Exp_Selling_Product_Exp (
        FY VARCHAR(50) NULL,
        DataType VARCHAR(200) NULL,
        Metric VARCHAR(200) NULL,
        Category VARCHAR(200) NULL,
        Subcategory VARCHAR(200) NULL,
        APR VARCHAR(50) NULL,
        MAY VARCHAR(50) NULL,
        JUN VARCHAR(50) NULL,
        JUL VARCHAR(50) NULL,
        AUG VARCHAR(50) NULL,
        SEP VARCHAR(50) NULL,
        OCT VARCHAR(50) NULL,
        NOV VARCHAR(50) NULL,
        DEC VARCHAR(50) NULL,
        JAN VARCHAR(50) NULL,
        FEB VARCHAR(50) NULL,
        MAR VARCHAR(50) NULL,
        InsertedDateTime DATETIME DEFAULT GETDATE()
    );
END
GO

IF NOT EXISTS (SELECT 1 FROM sys.indexes WHERE name = 'IX_E01_Exp_Selling_Product_Exp_FY_DataType' AND object_id = OBJECT_ID('dbo.E01_Exp_Selling_Product_Exp'))
BEGIN
    CREATE NONCLUSTERED INDEX IX_E01_Exp_Selling_Product_Exp_FY_DataType ON dbo.E01_Exp_Selling_Product_Exp (FY, DataType);
END
GO

-----------------------------------------------------------------
-- 15) E01_Exp_Selling_Parts_Expense
-----------------------------------------------------------------
IF OBJECT_ID('dbo.E01_Exp_Selling_Parts_Expense','U') IS NULL
BEGIN
    CREATE TABLE dbo.E01_Exp_Selling_Parts_Expense (
        FY VARCHAR(50) NULL,
        DataType VARCHAR(200) NULL,
        Metric VARCHAR(200) NULL,
        Category VARCHAR(200) NULL,
        Subcategory VARCHAR(200) NULL,
        APR VARCHAR(50) NULL,
        MAY VARCHAR(50) NULL,
        JUN VARCHAR(50) NULL,
        JUL VARCHAR(50) NULL,
        AUG VARCHAR(50) NULL,
        SEP VARCHAR(50) NULL,
        OCT VARCHAR(50) NULL,
        NOV VARCHAR(50) NULL,
        DEC VARCHAR(50) NULL,
        JAN VARCHAR(50) NULL,
        FEB VARCHAR(50) NULL,
        MAR VARCHAR(50) NULL,
        InsertedDateTime DATETIME DEFAULT GETDATE()
    );
END
GO

IF NOT EXISTS (SELECT 1 FROM sys.indexes WHERE name = 'IX_E01_Exp_Selling_Parts_Expense_FY_DataType' AND object_id = OBJECT_ID('dbo.E01_Exp_Selling_Parts_Expense'))
BEGIN
    CREATE NONCLUSTERED INDEX IX_E01_Exp_Selling_Parts_Expense_FY_DataType ON dbo.E01_Exp_Selling_Parts_Expense (FY, DataType);
END
GO


-----------------------------------------------------------------
-- 16) PL_Budget
-----------------------------------------------------------------
IF OBJECT_ID('dbo.PL_Budget','U') IS NULL
BEGIN
    CREATE TABLE dbo.PL_Budget
    (
        FY VARCHAR(255),
        DataType VARCHAR(255),
        CompanyCode VARCHAR(255),
        CompanyName VARCHAR(500),
        Segment VARCHAR(255),
        CurrencyCode VARCHAR(255),
        [Year] VARCHAR(255),
        [Month] VARCHAR(255),
        CommodityTypeProcurement VARCHAR(255),
        PurchaseFrom VARCHAR(255),
        ManufacturingCompany VARCHAR(255),
        LocalUseModel VARCHAR(255),
        SummaryModelName VARCHAR(255),
        SummaryEngineType VARCHAR(255),
        CommodityTypeForSales VARCHAR(255),
        SalesTradeType VARCHAR(255), 
        ToSuzukiGroupOrOthers VARCHAR(255),
        LocalUseSalesDestination VARCHAR(255),
        SummaryGeographicArea VARCHAR(255),
        SummaryCompanyForSalesDest VARCHAR(500),
        SalesUnit VARCHAR(255),
        GrossSalesAmount VARCHAR(255),
        SalesRebateDeductFromSales VARCHAR(255),
        NetSalesAmount VARCHAR(255),
        CostOfSalesForCBUImported VARCHAR(255),
        LandedCostForCBUImported VARCHAR(255),
        ImportSeaFreightInsuranceFees VARCHAR(255),
        TotalVariableCostForCBUImported VARCHAR(255),
        KDParts VARCHAR(255),
        ImportedParts VARCHAR(255),
        LocalParts VARCHAR(255),
        RawMaterials VARCHAR(255),
        ExpensesForLandedCost VARCHAR(255),
        ImportSeaFreightInsuranceFeesForKDParts VARCHAR(255),
        OtherDirectMaterials VARCHAR(255),
        TotalMaterialExpenses VARCHAR(255),
        SalariesAndWages VARCHAR(255),
        OtherLaborExpenses VARCHAR(255),
        TotalLaborExpenses VARCHAR(255),
        PowerAndWater VARCHAR(255),
        Fuel VARCHAR(255),
        SubMaterials VARCHAR(255),
        RunningRoyalty VARCHAR(255),
        MiscellaneousExpenses VARCHAR(255),
        TotalOtherExpenses VARCHAR(255),
        VariableCostDifference VARCHAR(255),
        TotalCostOfSaleForManufacturingProduct VARCHAR(255),
        TotalVariableManufacturingSales VARCHAR(255),
        DispatchCarriage VARCHAR(255),
        PackingAndWrapping VARCHAR(255),
        SalesCommission VARCHAR(255),
        FlooringCost VARCHAR(255),
        FactoringCost VARCHAR(255),
        SalesSundryExpenses VARCHAR(255),
        OtherSalesRebate VARCHAR(255),
        SuppliersSupport VARCHAR(255),
        Others VARCHAR(255),
        TotalVariableSellingExpenses VARCHAR(255),
        MarginalProfit VARCHAR(255),
        MPPercentage VARCHAR(255),
        InsertedDateTime DATETIME DEFAULT GETDATE()
    );
END
GO

-- 2. Check if Index exists, and create it if it does not
IF NOT EXISTS (
    SELECT * FROM sys.indexes 
    WHERE name = 'IX_PL_Budget_FY_DataType' AND object_id = OBJECT_ID('dbo.PL_Budget')
)
BEGIN
    -- Creates a Non-Clustered index on FY and DataType for fast filtering/modifications
    CREATE NONCLUSTERED INDEX [IX_PL_Budget_FY_DataType] 
    ON [dbo].[PL_Budget] ([FY], [DataType]);
END
GO

IF OBJECT_ID('dbo.Excel_Job_Tracker','U') IS NULL
BEGIN
    CREATE TABLE [dbo].[Excel_Job_Tracker]
    (
        [BatchID] [bigint] NULL,
        [Id] [int] IDENTITY(1,1) NOT NULL,
        [FileName] [nvarchar](255) NOT NULL,
        [FullPath] [nvarchar](400) NOT NULL,
        [LastModified] [datetime2](7) NOT NULL,
        [ProcessedAt] [datetime2](7) NOT NULL DEFAULT (sysutcdatetime()), -- Default moved inline here
        [SheetName] [nvarchar](255) NULL,
        [InsertedRows] [int] NULL,
        [DeletedRows] [int] NULL,
        [ErrorMessages] [nvarchar](max) NULL,
        [InsertedDateTime] DATETIME DEFAULT GETDATE(),
        PRIMARY KEY CLUSTERED 
        (
            [Id] ASC
        ) WITH (PAD_INDEX = OFF, STATISTICS_NORECOMPUTE = OFF, IGNORE_DUP_KEY = OFF, ALLOW_ROW_LOCKS = ON, ALLOW_PAGE_LOCKS = ON, OPTIMIZE_FOR_SEQUENTIAL_KEY = OFF) ON [PRIMARY]
    ) ON [PRIMARY] TEXTIMAGE_ON [PRIMARY];
    
END
GO

IF OBJECT_ID('dbo.ExcelTabMapping', 'U') IS NULL
BEGIN
    CREATE TABLE dbo.ExcelTabMapping
    (
        MappingId INT IDENTITY(1,1) PRIMARY KEY,
        ExcelTabName VARCHAR(255) NOT NULL,
        SqlSchemaName VARCHAR(50) NOT NULL DEFAULT 'dbo',
        SqlTableName VARCHAR(255) NOT NULL,
        IsActive BIT NOT NULL DEFAULT 1,
        InsertedDate DATETIME DEFAULT GETDATE(),
        UpdatedDate DATETIME DEFAULT GETDATE()
    );
    
    -- Prevent duplicate tab mappings
    CREATE UNIQUE NONCLUSTERED INDEX UQ_ExcelTabMapping_TabName ON dbo.ExcelTabMapping(ExcelTabName);
END
GO