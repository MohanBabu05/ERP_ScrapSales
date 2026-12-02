/*
    KSP_SpinRiseScrapSales_ScrapType_GetList
    Scrap Sales > Setup > Scrap Type (legacy VB6 State.frm, ModuleMenu srtype, module 15).
    Table dbo.ig_scraptype - one set per division.

    Replaces the VB inline list: select * from ig_scraptype where divcode = '<division>'
    with the UOM, Tax and HSN names joined in. @Code narrows to one row. Also feeds the
    Scrap Type dropdown of the Scrap Rate screen.

    Test:  EXEC KSP_SpinRiseScrapSales_ScrapType_GetList @DivCode = '01'

    Re-runnable: creates a stub only when the procedure is missing, then ALTERs it.

    Change 27-Nov-2026: blank (or old 0) From / To Year-Month is returned as blank (NULL).
*/
IF OBJECT_ID('dbo.KSP_SpinRiseScrapSales_ScrapType_GetList', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_SpinRiseScrapSales_ScrapType_GetList AS RETURN 0;');
GO

ALTER PROCEDURE dbo.KSP_SpinRiseScrapSales_ScrapType_GetList
    @DivCode VARCHAR(5),
    @Code    VARCHAR(10) = NULL
AS
BEGIN
    SET NOCOUNT ON;

    SET @DivCode = LTRIM(RTRIM(ISNULL(@DivCode, '')));
    SET @Code    = NULLIF(UPPER(LTRIM(RTRIM(@Code))), '');

    SELECT
        RTRIM(s.scrtyp)                                  AS Code,
        RTRIM(ISNULL(s.scrdesc, ''))                     AS Description,
        RTRIM(ISNULL(s.uom, ''))                         AS Uom,
        RTRIM(ISNULL(u.UNITNAME, ''))                    AS UomName,
        ISNULL(s.scrate, 0)                              AS Rate,
        RTRIM(ISNULL(NULLIF(s.tax, '0'), ''))            AS TaxCode,
        RTRIM(ISNULL(t.DESCRIPTION, ''))                 AS TaxName,
        CAST(NULLIF(s.from_yearmon, 0) AS INT)           AS FromYearMon,
        CAST(NULLIF(s.to_yearmon, 0) AS INT)             AS ToYearMon,
        RTRIM(ISNULL(s.HSN, ''))                         AS Hsn,
        RTRIM(ISNULL(h.description, ''))                 AS HsnName
    FROM dbo.ig_scraptype s
    LEFT JOIN dbo.IN_UNIT u     ON u.UNITCODE = s.uom
    LEFT JOIN dbo.ig_tax t      ON t.TAX_CODE = s.tax
    LEFT JOIN dbo.ig_hsncode h  ON RTRIM(h.code) = RTRIM(s.HSN)
    WHERE s.divcode = @DivCode
      AND (@Code IS NULL OR s.scrtyp = @Code)
    ORDER BY s.scrtyp;
END
GO
