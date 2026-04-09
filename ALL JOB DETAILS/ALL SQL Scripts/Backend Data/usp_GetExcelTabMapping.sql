/***************************************************************
Procedure: dbo.GetExcelTabMapping
Description: Retrieves SQL table mappings for Excel tabs.
****************************************************************/
CREATE OR ALTER PROCEDURE dbo.usp_GetExcelTabMapping
(
    @ExcelTabName VARCHAR(255) = NULL,
    @IsActive BIT = 1 -- Defaults to only returning Active mappings
)
AS
BEGIN
    SET NOCOUNT ON;

    SELECT 
        ExcelTabName,
        SqlSchemaName+'.'+ SqlTableName AS SqlTableName
        
    FROM 
        dbo.ExcelTabMapping
    WHERE 
        (@ExcelTabName IS NULL OR ExcelTabName = @ExcelTabName)
        AND (@IsActive IS NULL OR IsActive = @IsActive);

END
GO
