/*
    KSP_SpinRiseScrapSales_Parameter_Get
    Scrap Sales > House Keeping > Parameter (ERP 7.4 Parameter screen). Table dbo.ig_wparam,
    one row for each division. Returns no row when the division has none yet.

    Blank flags are returned as 'N' and blank rounding values as 0, as the ERP 7.4 screen showed them.

    Needs 00_ig_wparam_Add_Columns and Transactions\00_Transaction_Add_Columns (TcsPer_NoPan).

    Test (read-only):  EXEC dbo.KSP_SpinRiseScrapSales_Parameter_Get '01'

    Re-runnable: creates a stub only when the procedure is missing, then ALTERs it.
*/
IF OBJECT_ID('dbo.KSP_SpinRiseScrapSales_Parameter_Get', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_SpinRiseScrapSales_Parameter_Get AS RETURN 0;');
GO

ALTER PROCEDURE dbo.KSP_SpinRiseScrapSales_Parameter_Get
    @DivCode VARCHAR(2)
AS
BEGIN
    SET NOCOUNT ON;

    SELECT TOP 1
        RTRIM(p.divcode)                                                        AS DivCode,
        CASE WHEN UPPER(p.InvNoEdit) = 'Y' THEN 'Y' ELSE 'N' END                AS InvNoEdit,
        ISNULL(p.Assvall_Roff, 0)                                               AS AssessableRound,
        ISNULL(p.Tax_Roff, 0)                                                   AS TaxRound,
        ISNULL(p.Cgst_Roff, 0)                                                  AS CgstRound,
        ISNULL(p.Sgst_Roff, 0)                                                  AS SgstRound,
        ISNULL(p.Igst_Roff, 0)                                                  AS IgstRound,
        ISNULL(p.TCS_Roff, 0)                                                   AS TcsRound,
        ISNULL(p.InvTot_Roff, 0)                                                AS InvoiceTotalRound,
        CASE WHEN UPPER(p.tax_add_tcs_flg) = 'Y' THEN 'Y' ELSE 'N' END          AS TaxAddForTcs,
        CASE WHEN UPPER(p.Tax_incl_Tcs_Amt) = 'Y' THEN 'Y' ELSE 'N' END         AS TaxIncludesTcs,
        CASE WHEN UPPER(p.PackCharge_Add_Tax) = 'Y' THEN 'Y' ELSE 'N' END       AS PackingForTax,
        CASE WHEN UPPER(p.PackCharge_Add_Tcs) = 'Y' THEN 'Y' ELSE 'N' END       AS PackingForTcs,
        CASE WHEN UPPER(p.EInvoice_Btn) = 'Y' THEN 'Y' ELSE 'N' END             AS EInvoice,
        LTRIM(RTRIM(ISNULL(p.EInvoice_URL, '')))                                AS EInvoiceUrl,
        p.TcsPer_NoPan                                                          AS TcsPerNoPan,
        CASE WHEN UPPER(p.OthersCharge_Add_Tax) = 'Y' THEN 'Y' ELSE 'N' END     AS OthersForTax,
        CASE WHEN UPPER(p.ScrapStockCheck) = 'Y' THEN 'Y' ELSE 'N' END          AS StockCheck,
        p.WbTolerancePer                                                        AS WbTolerancePer
    FROM dbo.ig_wparam p
    WHERE p.divcode = @DivCode;
END
GO
