/*
    KSP_SpinRiseScrapSales_Tax_Delete
    Scrap Sales > Setup > Tax (legacy VB6 Taxcode.frm, ModuleMenu mnutax, module 15).
    Table dbo.ig_tax - shared by every division (no division column).

    List / Add / Modify reuse Spinrise's Purchase Order Tax Master procedures as they are
    (ksp_PO_GetTaxMasterList, ksp_PO_AddTaxMaster, ksp_PO_UpdateTaxMaster) and the GL dropdown
    reuses ksp_PO_GetGLCodeLookup - same table, same fields, same rules.

    Delete needs one more thing than ksp_PO_DeleteTaxMaster: the Scrap Sales records that carry
    a Tax ID. This procedure refuses the delete while any of these use the Tax ID
        ig_scraptype.tax            (Scrap Type setup)
        ig_scraprate.Gst_ID         (Scrap Rate setup - only when the column exists)
        in_scraphead.TAXCODE, in_scraptail.TAX_CODE (Scrap invoices)
    and otherwise hands over to ksp_PO_DeleteTaxMaster, which checks the Purchase Order tables,
    deletes the row and writes the logpo_setup audit row.

    Returns one row: Status = DELETED / NOTFOUND / BLOCKED, Message for BLOCKED.

    Test (deletes a row):  EXEC KSP_SpinRiseScrapSales_Tax_Delete @Code = 'ZZ', @UserId = 'KSL', @DivCode = '01'

    Re-runnable: creates a stub only when the procedure is missing, then ALTERs it.

    Change 27-Nov-2026: refused when scrap sales invoices (ig_winvhd.Tax_Code) use the Tax.
*/
IF OBJECT_ID('dbo.KSP_SpinRiseScrapSales_Tax_Delete', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_SpinRiseScrapSales_Tax_Delete AS RETURN 0;');
GO

ALTER PROCEDURE dbo.KSP_SpinRiseScrapSales_Tax_Delete
    @Code     VARCHAR(3),
    @UserId   VARCHAR(50) = NULL,
    @UserName VARCHAR(50) = NULL,
    @DivCode  VARCHAR(2)  = NULL,
    @Ip       VARCHAR(50) = NULL,
    @Host     VARCHAR(50) = NULL
AS
BEGIN
    SET NOCOUNT ON;

    SET @Code = UPPER(LTRIM(RTRIM(ISNULL(@Code, ''))));

    DECLARE @Message VARCHAR(200) = NULL;
    DECLARE @GstIdUsed BIT = 0;

    IF NOT EXISTS (SELECT 1 FROM dbo.ig_tax WHERE TAX_CODE = @Code)
    BEGIN
        SELECT 'NOTFOUND' AS Status, CAST(NULL AS VARCHAR(200)) AS Message;
        RETURN;
    END;

    -- ig_scraprate.Gst_ID is missing on some databases (see Setup\Scrap Rate\00_ig_scraprate_Add_Gst_ID.sql).
    IF COL_LENGTH('dbo.ig_scraprate', 'Gst_ID') IS NOT NULL
        EXEC sp_executesql
            N'IF EXISTS (SELECT 1 FROM dbo.ig_scraprate WHERE RTRIM(Gst_ID) = @Code) SET @Used = 1;',
            N'@Code VARCHAR(3), @Used BIT OUTPUT',
            @Code = @Code, @Used = @GstIdUsed OUTPUT;

    IF EXISTS (SELECT 1 FROM dbo.ig_scraptype WHERE RTRIM(tax) = @Code)
        SET @Message = 'This Tax cannot be deleted because Scrap Type records use it.';
    ELSE IF @GstIdUsed = 1
        SET @Message = 'This Tax cannot be deleted because Scrap Rate records use it.';
    ELSE IF EXISTS (SELECT 1 FROM dbo.ig_winvhd WHERE RTRIM(Tax_Code) = @Code)
         OR EXISTS (SELECT 1 FROM dbo.in_scraphead WHERE RTRIM(TAXCODE) = @Code)
         OR EXISTS (SELECT 1 FROM dbo.in_scraptail WHERE RTRIM(TAX_CODE) = @Code)
        SET @Message = 'This Tax cannot be deleted because Scrap invoices use it.';

    IF @Message IS NOT NULL
    BEGIN
        SELECT 'BLOCKED' AS Status, @Message AS Message;
        RETURN;
    END;

    DECLARE @Result TABLE (Status VARCHAR(20));
    INSERT INTO @Result (Status)
    EXEC dbo.ksp_PO_DeleteTaxMaster
        @Code = @Code, @UserId = @UserId, @UserName = @UserName,
        @DivCode = @DivCode, @Ip = @Ip, @Host = @Host;

    SELECT TOP 1
        r.Status,
        CAST(CASE WHEN r.Status = 'BLOCKED'
                  THEN 'This Tax cannot be deleted because Purchase Order records use it.' END AS VARCHAR(200)) AS Message
    FROM @Result r;
END
GO
