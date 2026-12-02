/*
    KSFN_SpinRiseScrapSales_PrintedSerial
    The invoice serial as it is printed and registered on the e-invoice, e.g. SS/00051/25-26:
    invoice type / last 5 digits of the invoice number / financial year (April to March) of the
    invoice date. The same formula as the print procedure Ksp_Scrapsales_Invoice_gst.

    Test:  SELECT dbo.KSFN_SpinRiseScrapSales_PrintedSerial('SS', '25000051', '2026-02-23')   -- SS/00051/25-26

    Re-runnable: creates a stub only when the function is missing, then ALTERs it.
*/
IF OBJECT_ID('dbo.KSFN_SpinRiseScrapSales_PrintedSerial', 'FN') IS NULL
    EXEC ('CREATE FUNCTION dbo.KSFN_SpinRiseScrapSales_PrintedSerial () RETURNS INT AS BEGIN RETURN 0; END');
GO

ALTER FUNCTION dbo.KSFN_SpinRiseScrapSales_PrintedSerial
(
    @InvType VARCHAR(5),
    @InvNo   VARCHAR(10),
    @InvDate DATETIME
)
RETURNS VARCHAR(30)
AS
BEGIN
    DECLARE @Year INT = YEAR(DATEADD(MONTH, -3, @InvDate));
    RETURN RTRIM(@InvType) + '/' + RIGHT(RTRIM(@InvNo), 5) + '/'
         + RIGHT('0' + CAST(@Year % 100 AS VARCHAR(2)), 2) + '-' + RIGHT('0' + CAST((@Year + 1) % 100 AS VARCHAR(2)), 2);
END
GO
