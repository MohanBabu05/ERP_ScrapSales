/*
    03_Fix_ScrapType_Blank_YearMonth  —  CHANGES DATA.
    Scrap Type From / To Year-Month stored as 0 become blank (NULL): blank stays blank and 0 is not
    a Year-Month. Re-runnable.
    (Scan of 27-Nov-2026 on JAT: every value was 0; no Scrap Type had a wrong To Year-Month from the
    old Modify defect.)
*/
SET NOCOUNT ON;
SET XACT_ABORT ON;

BEGIN TRANSACTION;

UPDATE dbo.ig_scraptype
   SET from_yearmon = NULLIF(from_yearmon, 0),
       to_yearmon   = NULLIF(to_yearmon, 0)
 WHERE from_yearmon = 0 OR to_yearmon = 0;

PRINT CAST(@@ROWCOUNT AS VARCHAR(10)) + ' Scrap Type(s) corrected.';

COMMIT TRANSACTION;
GO
