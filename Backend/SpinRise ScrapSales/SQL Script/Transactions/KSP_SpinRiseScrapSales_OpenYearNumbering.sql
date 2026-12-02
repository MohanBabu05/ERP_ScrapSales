/*
    KSP_SpinRiseScrapSales_OpenYearNumbering  —  ADDS DATA (IG_DOCCONTROL rows only).
    The invoice numbering rows of a financial year. For every division and every financial year of
    IG_TRANYEAR that is current or later, each scrap Invoice Type with a numbering row in an earlier
    year and none in this one gets a row copied from the latest earlier year, with the last numbers 0
    (the first invoice of year 26 is 26000001). Existing rows are never changed.

    Run it for every new financial year (after the year is defined in IG_TRANYEAR) and on every
    deployment: the deploy script calls it. Re-runnable: a second run adds nothing.
    (@Today replaces the server date in tests only.)

    Test:  EXEC dbo.KSP_SpinRiseScrapSales_OpenYearNumbering          -- lists the rows it added
*/
IF OBJECT_ID('dbo.KSP_SpinRiseScrapSales_OpenYearNumbering', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_SpinRiseScrapSales_OpenYearNumbering AS RETURN 0;');
GO

ALTER PROCEDURE dbo.KSP_SpinRiseScrapSales_OpenYearNumbering
    @Today DATE = NULL
AS
BEGIN
    SET NOCOUNT ON;
    SET XACT_ABORT ON;

    DECLARE @AsOn DATE = ISNULL(@Today, CAST(GETDATE() AS DATE));

    BEGIN TRANSACTION;

    -- Financial years still open, oldest first, so a year can copy the one added just before it.
    SELECT IDENTITY(INT, 1, 1) AS Id, y.DIVCODE, y.YEAR_CODE, y.START_DATE
    INTO #year
    FROM dbo.IG_TRANYEAR y
    WHERE y.END_DATE >= @AsOn
    ORDER BY y.START_DATE, y.DIVCODE;

    SELECT TOP 0 DIVCODE, YEAR_NO, DOC_REF, DESCRIPTION INTO #added FROM dbo.ig_doccontrol;

    DECLARE @Id INT = 1, @Div VARCHAR(2), @Year VARCHAR(2), @Start DATETIME;
    WHILE @Id <= (SELECT ISNULL(MAX(Id), 0) FROM #year)
    BEGIN
        SELECT @Div = DIVCODE, @Year = YEAR_CODE, @Start = START_DATE FROM #year WHERE Id = @Id;

        INSERT INTO dbo.ig_doccontrol
            (DIVCODE, YEAR_NO, DOC_TYPE, DOC_REF, DESCRIPTION, START_NO, LAST_NO, DocNoGrp, Cex_LastNo, CexNoGrp, DIVGRP, DIVLASTNO, Doc_Prefix, DocNO)
        OUTPUT inserted.DIVCODE, inserted.YEAR_NO, inserted.DOC_REF, inserted.DESCRIPTION INTO #added
        SELECT c.DIVCODE, @Year, c.DOC_TYPE, c.DOC_REF, c.DESCRIPTION, c.START_NO, 0, c.DocNoGrp, 0, c.CexNoGrp, c.DIVGRP, 0, c.Doc_Prefix, 0
        FROM dbo.ig_doccontrol c
        INNER JOIN dbo.IG_INVTYPE t ON t.DIVCODE = c.DIVCODE AND t.INV_TYPE = c.DOC_REF
        WHERE c.DIVCODE = @Div AND c.DOC_TYPE = 'I'
          AND (t.[DESCRIPTION] LIKE '%SCRAP%' OR t.[DESCRIPTION] LIKE '%SPARES%'
               OR t.[DESCRIPTION] LIKE '%SERVICE%' OR t.[DESCRIPTION] LIKE '%SECONDARY%')
          -- the latest earlier year that has a row for this type
          AND c.YEAR_NO = (SELECT TOP 1 p.YEAR_NO FROM dbo.ig_doccontrol p
                           INNER JOIN dbo.IG_TRANYEAR py ON py.DIVCODE = p.DIVCODE AND py.YEAR_CODE = p.YEAR_NO
                           WHERE p.DIVCODE = c.DIVCODE AND p.DOC_TYPE = 'I' AND p.DOC_REF = c.DOC_REF AND py.START_DATE < @Start
                           ORDER BY py.START_DATE DESC)
          AND NOT EXISTS (SELECT 1 FROM dbo.ig_doccontrol n
                          WHERE n.DIVCODE = c.DIVCODE AND n.YEAR_NO = @Year AND n.DOC_TYPE = 'I' AND n.DOC_REF = c.DOC_REF);

        SET @Id += 1;
    END;

    COMMIT TRANSACTION;

    SELECT DIVCODE, YEAR_NO, DOC_REF, DESCRIPTION FROM #added ORDER BY YEAR_NO, DIVCODE, DOC_REF;
END
GO
