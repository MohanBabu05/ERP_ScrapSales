/*
    KSFN_SpinRiseScrapSales_Round
    Rounding of the invoice line values as ERP 7.4 does it (VB Round): a value exactly half way goes to
    the EVEN neighbour (212.5 -> 212, 127.5 -> 128). The JAT invoices of ERP 7.4 are stored this way;
    SQL ROUND (half goes up) would differ from them by 1 on such lines. For values of zero or more.

    Test:  SELECT dbo.KSFN_SpinRiseScrapSales_Round(212.5, 0), dbo.KSFN_SpinRiseScrapSales_Round(127.5, 0)  -- 212, 128

    Re-runnable: creates a stub only when the function is missing, then ALTERs it.
*/
IF OBJECT_ID('dbo.KSFN_SpinRiseScrapSales_Round', 'FN') IS NULL
    EXEC ('CREATE FUNCTION dbo.KSFN_SpinRiseScrapSales_Round () RETURNS INT AS BEGIN RETURN 0; END');
GO

ALTER FUNCTION dbo.KSFN_SpinRiseScrapSales_Round
(
    @Value    DECIMAL(19, 6),
    @Decimals INT
)
RETURNS DECIMAL(19, 6)
AS
BEGIN
    DECLARE @Scale DECIMAL(19, 6) = CASE @Decimals WHEN 0 THEN 1 WHEN 1 THEN 10 WHEN 2 THEN 100 WHEN 3 THEN 1000 ELSE 10000 END;
    DECLARE @Scaled DECIMAL(28, 6) = @Value * @Scale;
    DECLARE @Whole DECIMAL(28, 0) = FLOOR(@Scaled);

    IF @Scaled - @Whole = 0.5 AND @Whole % 2 = 0
        RETURN @Whole / @Scale;

    RETURN ROUND(@Value, @Decimals);
END
GO
