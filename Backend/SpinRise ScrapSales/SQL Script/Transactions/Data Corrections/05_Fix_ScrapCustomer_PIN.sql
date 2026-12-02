/*
    05_Fix_ScrapCustomer_PIN  —  CHANGES DATA.
    QA 29-Nov-2026: a customer PIN Code is stored as 6 digits without a space (e-invoice / e-way bill).
    PINs of the scrap party types (MasterLen.PTYPE_SCRAP) saved by ERP 7.4 as "624 002" become "624002".
    Only values that are exactly 6 digits once spaces are removed are changed; other ledgers of
    FA_SLMAS are not touched. Re-runnable. The old values are kept in dbo.FA_SLMAS_pin_bkp.
    Delivery Address PINs were corrected earlier (Setup script 02); run that one again if new
    spaced values have been entered since.
*/
SET NOCOUNT ON;
SET XACT_ABORT ON;

IF OBJECT_ID('dbo.FA_SLMAS_pin_bkp', 'U') IS NULL
    CREATE TABLE dbo.FA_SLMAS_pin_bkp (slcode VARCHAR(7), pin VARCHAR(20), saved_on DATETIME);

BEGIN TRANSACTION;

SELECT s.slcode
INTO #fix
FROM dbo.FA_SLMAS s
WHERE s.pin LIKE '% %' AND LEN(REPLACE(s.pin, ' ', '')) = 6 AND REPLACE(s.pin, ' ', '') NOT LIKE '%[^0-9]%'
  AND EXISTS (SELECT 1 FROM dbo.MasterLen m
              WHERE CHARINDEX(',' + LEFT(s.slcode, 2) + ',', ',' + REPLACE(ISNULL(m.PTYPE_SCRAP, ''), ' ', '') + ',') > 0);

INSERT INTO dbo.FA_SLMAS_pin_bkp (slcode, pin, saved_on)
SELECT s.slcode, s.pin, GETDATE() FROM dbo.FA_SLMAS s INNER JOIN #fix f ON f.slcode = s.slcode;

UPDATE s SET s.pin = REPLACE(s.pin, ' ', '')
FROM dbo.FA_SLMAS s INNER JOIN #fix f ON f.slcode = s.slcode;

PRINT CAST(@@ROWCOUNT AS VARCHAR(10)) + ' customer PIN value(s) corrected.';

COMMIT TRANSACTION;
DROP TABLE #fix;
GO
