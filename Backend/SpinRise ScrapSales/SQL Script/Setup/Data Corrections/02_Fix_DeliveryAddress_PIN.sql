/*
    02_Fix_DeliveryAddress_PIN  —  CHANGES DATA.
    Delivery Address PINs saved as "641 663" become "641663" (e-invoice / e-way bill need 6 digits
    without a space). Only values that are exactly 6 digits once spaces are removed are changed.
    Re-runnable. The old values are kept in dbo.ig_deladd_pin_bkp.
    Note: ig_deladd is shared with Domestic Sales.
*/
SET NOCOUNT ON;
SET XACT_ABORT ON;

IF OBJECT_ID('dbo.ig_deladd_pin_bkp', 'U') IS NULL
    CREATE TABLE dbo.ig_deladd_pin_bkp (slcode VARCHAR(7), delcode VARCHAR(12), pin VARCHAR(12), saved_on DATETIME);

BEGIN TRANSACTION;

INSERT INTO dbo.ig_deladd_pin_bkp (slcode, delcode, pin, saved_on)
SELECT slcode, delcode, pin, GETDATE() FROM dbo.ig_deladd
WHERE pin LIKE '% %' AND LEN(REPLACE(pin, ' ', '')) = 6 AND REPLACE(pin, ' ', '') NOT LIKE '%[^0-9]%';

UPDATE dbo.ig_deladd SET pin = REPLACE(pin, ' ', '')
WHERE pin LIKE '% %' AND LEN(REPLACE(pin, ' ', '')) = 6 AND REPLACE(pin, ' ', '') NOT LIKE '%[^0-9]%';

PRINT CAST(@@ROWCOUNT AS VARCHAR(10)) + ' PIN value(s) corrected.';

COMMIT TRANSACTION;
GO
