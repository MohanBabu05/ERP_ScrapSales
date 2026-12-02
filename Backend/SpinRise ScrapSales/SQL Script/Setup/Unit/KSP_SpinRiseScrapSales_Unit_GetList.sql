/*
    KSP_SpinRiseScrapSales_Unit_GetList
    Scrap Sales > Setup > Unit (legacy VB6 Unit.frm, ModuleMenu mnuUnit, module 15).
    Table dbo.ig_PackType - shared by every division (no division column).

    Replaces the VB inline queries:
      List / query mode : select Pack_Type, Description from ig_PackType Order by Pack_Type
      Modify / Delete   : select Pack_Type, Description, user_id, entdate from ig_PackType where Pack_Type = '<code>'
    @Code NULL returns every unit; a code returns that one unit.

    Test:  EXEC KSP_SpinRiseScrapSales_Unit_GetList
           EXEC KSP_SpinRiseScrapSales_Unit_GetList @Code = '1'

    Re-runnable: creates a stub only when the procedure is missing, then ALTERs it.
*/
IF OBJECT_ID('dbo.KSP_SpinRiseScrapSales_Unit_GetList', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_SpinRiseScrapSales_Unit_GetList AS RETURN 0;');
GO

ALTER PROCEDURE dbo.KSP_SpinRiseScrapSales_Unit_GetList
    @Code CHAR(1) = NULL
AS
BEGIN
    SET NOCOUNT ON;

    SELECT
        RTRIM(p.PACK_TYPE)            AS Code,
        RTRIM(p.DESCRIPTION)          AS Description,
        RTRIM(ISNULL(p.USER_ID, ''))  AS UserId,
        p.ENTDATE                     AS EntDate
    FROM dbo.ig_PackType p
    WHERE @Code IS NULL
       OR p.PACK_TYPE = UPPER(@Code)
    ORDER BY p.PACK_TYPE;
END
GO
