/***************************************************************

Setup: ExcelTabMapping.sql

DATE         VERSION  NAME
02/25/2026    1.0.0   Database Admin
Created initupdate script for Excel to SQL tab mappings.

****************************************************************/

CREATE OR ALTER PROCEDURE dbo.#ExcelTabMapping_Init
(
  @ExcelTabName varchar(255), 
  @SqlSchemaName varchar(50),
  @SqlTableName varchar(255),
  @IsActive bit = 1
)
AS
BEGIN
  SET NOCOUNT ON;

  -- Update the mapping if the SqlTableName already exists
  UPDATE dbo.ExcelTabMapping SET 
    ExcelTabName = @ExcelTabName,
    IsActive = @IsActive,
    UpdatedDate = GETDATE()
  WHERE SqlTableName = @SqlTableName 
    AND SqlSchemaName = @SqlSchemaName;

  -- If it doesn't exist, insert a new mapping
  IF @@ROWCOUNT=0
    INSERT INTO dbo.ExcelTabMapping
    (ExcelTabName, SqlSchemaName, SqlTableName, IsActive)
    SELECT @ExcelTabName, @SqlSchemaName, @SqlTableName, @IsActive;

END
go

-- Execute for all initial tables
EXEC dbo.#ExcelTabMapping_Init @ExcelTabName='E01_Balancesheet', @SqlSchemaName='dbo', @SqlTableName='E01_Balancesheet';
EXEC dbo.#ExcelTabMapping_Init @ExcelTabName='E01_Othergain_and_Financeincome', @SqlSchemaName='dbo', @SqlTableName='E01_Othergain_and_Financeincome';
EXEC dbo.#ExcelTabMapping_Init @ExcelTabName='E01_AdminExpense', @SqlSchemaName='dbo', @SqlTableName='E01_AdminExpense';
EXEC dbo.#ExcelTabMapping_Init @ExcelTabName='E01_Domestic_Product', @SqlSchemaName='dbo', @SqlTableName='E01_Domestic_Product';
EXEC dbo.#ExcelTabMapping_Init @ExcelTabName='E01_Domestic_Parts', @SqlSchemaName='dbo', @SqlTableName='E01_Domestic_Parts';
EXEC dbo.#ExcelTabMapping_Init @ExcelTabName='E01_Dom_Man_Product_Expense', @SqlSchemaName='dbo', @SqlTableName='E01_Dom_Man_Product_Expense';
EXEC dbo.#ExcelTabMapping_Init @ExcelTabName='E01_Dom_Man_Parts_Expense', @SqlSchemaName='dbo', @SqlTableName='E01_Dom_Man_Parts_Expense';
EXEC dbo.#ExcelTabMapping_Init @ExcelTabName='E01_Dom_Selling_Product_Expense', @SqlSchemaName='dbo', @SqlTableName='E01_Dom_Selling_Product_Expense';
EXEC dbo.#ExcelTabMapping_Init @ExcelTabName='E01_Dom_Selling_Parts_Expense', @SqlSchemaName='dbo', @SqlTableName='E01_Dom_Selling_Parts_Expense';
EXEC dbo.#ExcelTabMapping_Init @ExcelTabName='E01_Export_Product', @SqlSchemaName='dbo', @SqlTableName='E01_Export_Product';
EXEC dbo.#ExcelTabMapping_Init @ExcelTabName='E01_Export_Parts', @SqlSchemaName='dbo', @SqlTableName='E01_Export_Parts';
EXEC dbo.#ExcelTabMapping_Init @ExcelTabName='E01_Exp_Man_Product_Expense', @SqlSchemaName='dbo', @SqlTableName='E01_Exp_Man_Product_Expense';
EXEC dbo.#ExcelTabMapping_Init @ExcelTabName='E01_Exp_Man_Parts_Expense', @SqlSchemaName='dbo', @SqlTableName='E01_Exp_Man_Parts_Expense';
EXEC dbo.#ExcelTabMapping_Init @ExcelTabName='E01_Exp_Selling_Product_Exp', @SqlSchemaName='dbo', @SqlTableName='E01_Exp_Selling_Product_Exp';
EXEC dbo.#ExcelTabMapping_Init @ExcelTabName='E01_Exp_Selling_Parts_Expense', @SqlSchemaName='dbo', @SqlTableName='E01_Exp_Selling_Parts_Expense';
EXEC dbo.#ExcelTabMapping_Init @ExcelTabName='PL_Budget', @SqlSchemaName='dbo', @SqlTableName='PL_Budget';
EXEC dbo.#ExcelTabMapping_Init @ExcelTabName='HPVData', @SqlSchemaName='dbo', @SqlTableName='HPVData';
EXEC dbo.#ExcelTabMapping_Init @ExcelTabName='SMC_MOD_DATA', @SqlSchemaName='dbo', @SqlTableName='SMC_MOD_DATA';


go

-- Clean up the temporary procedure
DROP PROCEDURE dbo.#ExcelTabMapping_Init;
go

