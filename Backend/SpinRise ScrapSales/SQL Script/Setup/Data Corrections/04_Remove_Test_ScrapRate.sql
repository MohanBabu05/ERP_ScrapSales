/*
    04_Remove_Test_ScrapRate  —  DELETES ONE ROW.
    Removes the test Scrap Rate: division 01, S00002, 202604 - 202611, rate 7000, TCS 5 %.
    Deletes it only when it still has exactly those values and no scrap invoice exists for S00002 in
    that period. Re-runnable.
*/
SET NOCOUNT ON;

IF EXISTS (SELECT 1 FROM dbo.ig_winvhd h
           INNER JOIN dbo.ig_winvdt d ON d.DIVCODE = h.DIVCODE AND d.INV_TYPE = h.INV_TYPE AND d.INVONO = h.INVONO
           WHERE h.DIVCODE = '01' AND d.PROD_CODE = 'S00002'
             AND YEAR(h.INVDT) * 100 + MONTH(h.INVDT) BETWEEN 202604 AND 202611)
    PRINT 'Not deleted: scrap invoices exist for S00002 in 202604 - 202611.';
ELSE
BEGIN
    DELETE FROM dbo.IG_SCRAPRATE
     WHERE divcode = '01' AND scrtyp = 'S00002' AND from_yearmon = 202604 AND to_yearmon = 202611
       AND rate = 7000 AND TCS_per = 5;
    PRINT CAST(@@ROWCOUNT AS VARCHAR(10)) + ' test Scrap Rate row(s) deleted.';
END
GO
