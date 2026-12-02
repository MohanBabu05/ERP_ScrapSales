/*
    KSP_SpinRiseScrapSales_SalesRate
    Source of the Scrap Sales > Reports > Sales Rate report:
    CrystalReportService\Reports\ScrapSales\Reports\SalesRateReport.rpt

    Rate at which each scrap type was sold to each party, from the party's latest invoice date in
    @FDATE .. @TDATE, for scrap types @FSCRAPTYPE .. @TSCRAPTYPE.
    Same query and columns as the existing ERP 7.4 procedure Ksp_Scrapsales_rate. That procedure
    declared the scrap type range as VARCHAR(5) while scrap type IDs are up to 10 characters
    (ig_scraptype.scrtyp), so the range was cut short; here it is VARCHAR(10).

    Test (read-only):
        EXEC dbo.KSP_SpinRiseScrapSales_SalesRate '01', '2025-04-01', '2026-03-31', '', 'ZZZZZZZZZZ'

    Re-runnable: creates a stub only when the procedure is missing, then ALTERs it.

    Change 28-Nov-2026: only parties of the scrap party types (MasterLen.PTYPE_SCRAP).
*/
IF OBJECT_ID('dbo.KSP_SpinRiseScrapSales_SalesRate', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_SpinRiseScrapSales_SalesRate AS RETURN 0;');
GO

ALTER PROCEDURE dbo.KSP_SpinRiseScrapSales_SalesRate
    @DIVCODE    VARCHAR(2),
    @FDATE      VARCHAR(10),   -- dates as 'yyyy-MM-dd' text: the report's parameters are text and its
    @TDATE      VARCHAR(10),   -- Rep_Title formula reads CDate({?@FDATE})
    @FSCRAPTYPE VARCHAR(10),
    @TSCRAPTYPE VARCHAR(10)
AS
BEGIN
    SET NOCOUNT ON;

    DECLARE @fromDt DATE = CONVERT(DATE, @FDATE), @toDt DATE = CONVERT(DATE, @TDATE);

    IF @fromDt > @toDt
    BEGIN
        RAISERROR('From Date should not be greater than To Date.', 16, 1);
        RETURN;
    END

    SELECT hd.INVDT, dt.PROD_CODE, s.scrdesc, f.slname, dt.RATE, d.DIV_PRINTNAME, d.DIV_UNITNAME, hd.DIVCODE, hd.PARTY_CODE
    FROM dbo.IG_WINVHD hd
    INNER JOIN dbo.IG_WINVDT dt ON hd.INVONO = dt.INVONO AND hd.INV_TYPE = dt.INV_TYPE AND hd.DIVCODE = dt.DIVCODE
    INNER JOIN dbo.ig_scraptype s ON s.scrtyp = dt.PROD_CODE AND s.hsn = dt.HSN AND s.divcode = dt.DIVCODE
    INNER JOIN dbo.FA_SLMAS f ON f.slcode = hd.PARTY_CODE
    LEFT JOIN dbo.PP_DIVMAS d ON d.DIVCODE = hd.DIVCODE
    WHERE hd.INVDT >= @fromDt AND hd.INVDT < DATEADD(DAY, 1, @toDt)
      AND s.scrtyp BETWEEN @FSCRAPTYPE AND @TSCRAPTYPE
      AND hd.DIVCODE = @DIVCODE
      AND EXISTS (SELECT 1 FROM dbo.MasterLen m
                  WHERE CHARINDEX(',' + LEFT(hd.PARTY_CODE, 2) + ',', ',' + REPLACE(ISNULL(m.PTYPE_SCRAP, ''), ' ', '') + ',') > 0)
      AND hd.INVDT = (SELECT MAX(ha.INVDT)
                      FROM dbo.IG_WINVHD ha
                      INNER JOIN dbo.IG_WINVDT da ON ha.INVONO = da.INVONO AND ha.INV_TYPE = da.INV_TYPE AND ha.DIVCODE = da.DIVCODE
                      WHERE ha.PARTY_CODE = hd.PARTY_CODE AND da.DIVCODE = ha.DIVCODE)
    ORDER BY hd.INVDT, f.slname;
END
GO
