/*
    KSP_SpinRiseScrapSales_ProcessingDate_Check
    Scrap Sales > House Keeping > Processing Date (ERP 7.4 Change Processing Date). Nothing is
    saved: as in ERP 7.4 the processing date belongs to the logged-in session. This procedure
    checks the new date and returns its financial year.

    Rules (ERP 7.4):
      - not later than the system date;
      - a transaction year (IG_TRANYEAR) is defined for it. ERP 7.4 looked up the date being
        replaced; here the new date is checked.
      - it falls within a financial year (PP_YEAR), the same rule the login uses.

    Test (read-only):  EXEC dbo.KSP_SpinRiseScrapSales_ProcessingDate_Check '2026-04-01'

    Re-runnable: creates a stub only when the procedure is missing, then ALTERs it.
*/
IF OBJECT_ID('dbo.KSP_SpinRiseScrapSales_ProcessingDate_Check', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_SpinRiseScrapSales_ProcessingDate_Check AS RETURN 0;');
GO

ALTER PROCEDURE dbo.KSP_SpinRiseScrapSales_ProcessingDate_Check
    @ProcessingDate DATE
AS
BEGIN
    SET NOCOUNT ON;

    IF @ProcessingDate IS NULL
        BEGIN RAISERROR('Processing Date is required.', 16, 1); RETURN; END;
    IF @ProcessingDate > CAST(GETDATE() AS DATE)
        BEGIN RAISERROR('Processing Date must be earlier or equal to System Date.', 16, 1); RETURN; END;
    IF NOT EXISTS (SELECT 1 FROM dbo.IG_TRANYEAR
                   WHERE @ProcessingDate BETWEEN CAST(START_DATE AS DATE) AND CAST(END_DATE AS DATE))
        BEGIN RAISERROR('Please define Year Number for this Processing Date.', 16, 1); RETURN; END;
    IF NOT EXISTS (SELECT 1 FROM dbo.PP_YEAR
                   WHERE @ProcessingDate BETWEEN CAST(AYFDATE AS DATE) AND CAST(AYLDATE AS DATE))
        BEGIN RAISERROR('Selected date does not fall within any financial year.', 16, 1); RETURN; END;

    SELECT TOP 1
        @ProcessingDate      AS ProcessingDate,
        CAST(AYFDATE AS DATE) AS YearFrom,
        CAST(AYLDATE AS DATE) AS YearTo
    FROM dbo.PP_YEAR
    WHERE @ProcessingDate BETWEEN CAST(AYFDATE AS DATE) AND CAST(AYLDATE AS DATE)
    ORDER BY AYFDATE DESC;
END
GO
