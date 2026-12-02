/*
    KSP_SpinRiseScrapSales_TransactionCode_Lookup
    Scrap Sales > Setup > Invoice Type (legacy VB6 InvType.frm, ModuleMenu mnucomm, module 15).
    Table dbo.IG_INVTYPE - one set per division; number control in dbo.IG_DOCCONTROL (DOC_TYPE 'I').

    Transaction ID dropdown (VB "Transaction Code Listing": select tc, tchead from fa_tcmas).
    IG_INVTYPE.TC_CODE is DECIMAL(2,0), so only IDs 1 - 99 can be stored and listed.

    Test:  EXEC KSP_SpinRiseScrapSales_TransactionCode_Lookup @DivCode = '01'

    Re-runnable: creates a stub only when the procedure is missing, then ALTERs it.
*/
IF OBJECT_ID('dbo.KSP_SpinRiseScrapSales_TransactionCode_Lookup', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_SpinRiseScrapSales_TransactionCode_Lookup AS RETURN 0;');
GO

ALTER PROCEDURE dbo.KSP_SpinRiseScrapSales_TransactionCode_Lookup
    @DivCode VARCHAR(5)
AS
BEGIN
    SET NOCOUNT ON;

    SET @DivCode = LTRIM(RTRIM(ISNULL(@DivCode, '')));

    -- One row per transaction ID; the division's own head is preferred.
    SELECT CAST(x.tc AS VARCHAR(10)) AS Code, RTRIM(ISNULL(x.tchead, '')) AS Name
    FROM (SELECT c.tc, c.tchead,
                 ROW_NUMBER() OVER (PARTITION BY c.tc ORDER BY CASE WHEN c.divcode = @DivCode THEN 0 ELSE 1 END) AS rn
            FROM dbo.fa_tcmas c
           WHERE c.tc BETWEEN 1 AND 99) x
    WHERE x.rn = 1
    ORDER BY x.tc;
END
GO
