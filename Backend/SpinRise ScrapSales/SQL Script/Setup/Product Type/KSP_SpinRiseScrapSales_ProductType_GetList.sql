/*
    KSP_SpinRiseScrapSales_ProductType_GetList
    Scrap Sales > Setup > Product Type (legacy VB6 Producttype.frm, ModuleMenu mnup, module 15).
    Table dbo.ig_producttype - shared by every division (no division column).

    Replaces the VB inline queries:
      Query mode : select ... from ig_producttype a order by product_type
      Modify     : select ... from ig_producttype where product_type = '<code>'
    The Notify description (VB txtfields(24), filled from ig_notify) comes back as NotifyName.
    The existing ksp_Product_Type is a report query (division print name, COTTON/SYNTHETIC label,
    no TCS) and does not return what this screen needs, so it is not reused.
    @Code NULL returns every product type; a code returns that one.

    Test:  EXEC KSP_SpinRiseScrapSales_ProductType_GetList
           EXEC KSP_SpinRiseScrapSales_ProductType_GetList @Code = 'CO'

    Re-runnable: creates a stub only when the procedure is missing, then ALTERs it.
*/
IF OBJECT_ID('dbo.KSP_SpinRiseScrapSales_ProductType_GetList', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_SpinRiseScrapSales_ProductType_GetList AS RETURN 0;');
GO

ALTER PROCEDURE dbo.KSP_SpinRiseScrapSales_ProductType_GetList
    @Code VARCHAR(2) = NULL
AS
BEGIN
    SET NOCOUNT ON;

    SELECT
        RTRIM(p.PRODUCT_TYPE)              AS Code,
        RTRIM(ISNULL(p.DESCRIPTION, ''))   AS Description,
        RTRIM(p.PRODUCT_CAT)               AS ProductCat,
        RTRIM(p.BLENDED)                   AS Blended,
        RTRIM(p.NOTIFY_CODE)               AS NotifyCode,
        RTRIM(ISNULL(n.DESCRIPTION, ''))   AS NotifyName,
        CAST(ISNULL(p.TCS_PER, 0) AS INT)  AS TcsPer,
        RTRIM(ISNULL(p.USER_ID, ''))       AS UserId,
        p.ENTDATE                          AS EntDate
    FROM dbo.ig_producttype p
    LEFT JOIN dbo.ig_notify n ON n.NOTIFY_CODE = p.NOTIFY_CODE
    WHERE @Code IS NULL
       OR p.PRODUCT_TYPE = UPPER(@Code)
    ORDER BY p.PRODUCT_TYPE;
END
GO
