/*
    KSFN_SpinRiseScrapSales_TypeGstRate
    The one GST rate an Invoice Type may bill: the rate named on its output tax account
    ("OUTPUT CGST @ 2.5%" = 5% within the state; "OUTPUT IGST @ 5%" = 5% to another state).
    NULL when the account is blank or its name carries no rate: the type is then not restricted here.

    Test:  SELECT dbo.KSFN_SpinRiseScrapSales_TypeGstRate('01', 'SS', 0), dbo.KSFN_SpinRiseScrapSales_TypeGstRate('01', 'SG', 0)

    Re-runnable: creates a stub only when the function is missing, then ALTERs it.
*/
IF OBJECT_ID('dbo.KSFN_SpinRiseScrapSales_TypeGstRate', 'FN') IS NULL
    EXEC ('CREATE FUNCTION dbo.KSFN_SpinRiseScrapSales_TypeGstRate () RETURNS INT AS BEGIN RETURN 0; END');
GO

ALTER FUNCTION dbo.KSFN_SpinRiseScrapSales_TypeGstRate
(
    @DivCode VARCHAR(2),
    @InvType VARCHAR(5),
    @Inter   BIT          -- 1 = another state (IGST)
)
RETURNS DECIMAL(5, 2)
AS
BEGIN
    DECLARE @Head VARCHAR(100), @Rate DECIMAL(5, 2);

    SELECT @Head = RTRIM(g.glhead)
    FROM dbo.IG_INVTYPE t
    INNER JOIN dbo.FA_GLMAS g ON g.glcode = CASE WHEN @Inter = 1 THEN t.IGST_AC ELSE t.CGST_AC END
    WHERE t.DIVCODE = @DivCode AND t.INV_TYPE = @InvType;

    IF CHARINDEX('@', @Head) > 0
        SET @Rate = TRY_CAST(LTRIM(RTRIM(REPLACE(SUBSTRING(@Head, CHARINDEX('@', @Head) + 1, 20), '%', ''))) AS DECIMAL(5, 2));

    RETURN CASE WHEN @Inter = 1 THEN @Rate ELSE @Rate * 2 END;
END
GO
