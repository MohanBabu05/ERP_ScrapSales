/*
    KSP_SpinRiseScrapSales_InvoiceGroup_GetList
    Scrap Sales > Setup > Invoice Group (legacy VB6 cexInvType.frm, ModuleMenu mnucex, module 15).
    Table dbo.IG_CEXINVTYPE - one set per division.

    Replaces the VB inline list: select CEX_INVTYPE, DESCRIPTION, PRODUCT_CAT from ig_cexinvtype
    where divcode = '<division>'. @Code narrows to one row. Also feeds the Invoice Group
    dropdowns of the Invoice Type screen.

    Test:  EXEC KSP_SpinRiseScrapSales_InvoiceGroup_GetList @DivCode = '01'

    Re-runnable: creates a stub only when the procedure is missing, then ALTERs it.
*/
IF OBJECT_ID('dbo.KSP_SpinRiseScrapSales_InvoiceGroup_GetList', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_SpinRiseScrapSales_InvoiceGroup_GetList AS RETURN 0;');
GO

ALTER PROCEDURE dbo.KSP_SpinRiseScrapSales_InvoiceGroup_GetList
    @DivCode VARCHAR(5),
    @Code    VARCHAR(10) = NULL
AS
BEGIN
    SET NOCOUNT ON;

    SET @DivCode = LTRIM(RTRIM(ISNULL(@DivCode, '')));
    SET @Code    = NULLIF(UPPER(LTRIM(RTRIM(@Code))), '');

    SELECT
        RTRIM(t.CEX_INVTYPE)              AS Code,
        RTRIM(ISNULL(t.DESCRIPTION, ''))  AS Description,
        RTRIM(ISNULL(t.PRODUCT_CAT, ''))  AS ProductCat,
        RTRIM(ISNULL(t.USER_ID, ''))      AS UserId,
        t.ENTDATE                         AS EntDate
    FROM dbo.IG_CEXINVTYPE t
    WHERE t.DIVCODE = @DivCode
      AND (@Code IS NULL OR t.CEX_INVTYPE = @Code)
    ORDER BY t.CEX_INVTYPE;
END
GO
