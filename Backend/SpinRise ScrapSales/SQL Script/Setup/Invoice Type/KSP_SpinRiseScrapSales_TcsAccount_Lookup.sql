/*
    KSFN_SpinRiseScrapSales_IsTcsPayableAc / KSP_SpinRiseScrapSales_TcsAccount_Lookup
    Setup > Invoice Type - the TCS accounts (QA, 30-Nov-2026): only a TCS payable / output (liability)
    account may be chosen, never an input or receivable TCS account. Decided by the account name:
    it contains TCS and neither INPUT nor RECEIV.

    Test (read-only):  EXEC dbo.KSP_SpinRiseScrapSales_TcsAccount_Lookup

    Re-runnable: creates a stub only when an object is missing, then ALTERs it.
*/
IF OBJECT_ID('dbo.KSFN_SpinRiseScrapSales_IsTcsPayableAc', 'FN') IS NULL
    EXEC ('CREATE FUNCTION dbo.KSFN_SpinRiseScrapSales_IsTcsPayableAc () RETURNS INT AS BEGIN RETURN 0; END');
GO

ALTER FUNCTION dbo.KSFN_SpinRiseScrapSales_IsTcsPayableAc (@GlCode VARCHAR(10))
RETURNS BIT
AS
BEGIN
    RETURN CASE WHEN EXISTS (SELECT 1 FROM dbo.FA_GLMAS g
                             WHERE RTRIM(g.glcode) = @GlCode AND g.glhead LIKE '%TCS%'
                               AND g.glhead NOT LIKE '%INPUT%' AND g.glhead NOT LIKE '%RECEIV%')
                THEN 1 ELSE 0 END;
END
GO

IF OBJECT_ID('dbo.KSP_SpinRiseScrapSales_TcsAccount_Lookup', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_SpinRiseScrapSales_TcsAccount_Lookup AS RETURN 0;');
GO

ALTER PROCEDURE dbo.KSP_SpinRiseScrapSales_TcsAccount_Lookup
AS
BEGIN
    SET NOCOUNT ON;

    SELECT RTRIM(g.glcode) AS GlCode, RTRIM(ISNULL(g.glhead, '')) AS GlHead
    FROM dbo.FA_GLMAS g
    WHERE dbo.KSFN_SpinRiseScrapSales_IsTcsPayableAc(RTRIM(g.glcode)) = 1
    ORDER BY g.glhead, g.glcode;
END
GO
