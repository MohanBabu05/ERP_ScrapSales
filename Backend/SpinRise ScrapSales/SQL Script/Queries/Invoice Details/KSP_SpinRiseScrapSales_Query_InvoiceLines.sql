/*
    KSP_SpinRiseScrapSales_Query_InvoiceLines
    Scrap Sales > Queries > Invoice Details: the scrap lines of the selected invoice.

    ERP 7.4 showed the old levies (BED, cess, IT, surcharge, ...) rounded to rupees and the whole
    invoice's tax on every line. Scrap invoices are now taxed by GST, so each line shows its own
    CGST, SGST, IGST, TCS and other charges, to 2 decimals.

    Change 28-Nov-2026: packing charges are returned on their own, and the line's round off:
    Total Amount less Material Value, Packing Charges, Others, GST and TCS. Others holds the other
    charges, freight and any old levy of the line.

    Change 28-Nov-2026: Taxable Value added, as the ERP 7.4 invoice entry works it out: Material
    Value + Packing Charges + Cess. It is a subtotal and is not added again in the round off.

    Only an invoice of the logged-in division and of a scrap customer (MasterLen.PTYPE_SCRAP).

    Test (read-only):  EXEC dbo.KSP_SpinRiseScrapSales_Query_InvoiceLines '01', 'SS', '25000051'

    Change 29-Nov-2026 (QA): Taxable Value is the value stored with the line. A line saved before it
    was stored shows its Material Value (+ cess), plus Packing Charges only when the Parameter
    "Packing Charges Added for Tax" is Yes. Others is outside the taxable value.

    Needs Transactions\00_Transaction_Add_Columns.

    Re-runnable: creates a stub only when the procedure is missing, then ALTERs it.
*/
IF OBJECT_ID('dbo.KSP_SpinRiseScrapSales_Query_InvoiceLines', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_SpinRiseScrapSales_Query_InvoiceLines AS RETURN 0;');
GO

ALTER PROCEDURE dbo.KSP_SpinRiseScrapSales_Query_InvoiceLines
    @DivCode VARCHAR(2),
    @InvType VARCHAR(10),
    @InvNo   VARCHAR(20)
AS
BEGIN
    SET NOCOUNT ON;

    SET @InvType = UPPER(LTRIM(RTRIM(ISNULL(@InvType, ''))));
    SET @InvNo   = UPPER(LTRIM(RTRIM(ISNULL(@InvNo, ''))));

    SELECT
        RTRIM(ISNULL(d.PROD_CODE, ''))                  AS ScrapCode,
        RTRIM(COALESCE(t.scrdesc, d.PROD_DESC, ''))     AS ScrapName,
        RTRIM(ISNULL(t.uom, ''))                        AS Uom,
        RTRIM(ISNULL(d.HSN, ''))                        AS Hsn,
        ISNULL(d.QTY, 0)                                AS Qty,
        ISNULL(d.RATE, 0)                               AS Rate,
        ISNULL(d.AMOUNT, 0)                             AS Amount,
        ISNULL(d.packchrg_amt, 0)                       AS PackingCharges,
        x.Others                                        AS Others,
        ISNULL(d.CGSTPER, 0)                            AS CgstPer,
        ISNULL(d.CGSTAMT, 0)                            AS CgstAmount,
        ISNULL(d.SGSTPER, 0)                            AS SgstPer,
        ISNULL(d.SGSTAMT, 0)                            AS SgstAmount,
        ISNULL(d.IGSTPER, 0)                            AS IgstPer,
        ISNULL(d.IGSTAMT, 0)                            AS IgstAmount,
        CAST(ISNULL(d.TaxableValue,
                    ISNULL(d.AMOUNT, 0) + ISNULL(d.CESS_AMT, 0)
                    + CASE WHEN EXISTS (SELECT 1 FROM dbo.ig_wparam p WHERE p.divcode = d.DIVCODE AND p.PackCharge_Add_Tax = 'Y')
                           THEN ISNULL(d.packchrg_amt, 0) ELSE 0 END) AS DECIMAL(15, 2)) AS TaxableValue,
        ISNULL(d.TCS_AMT, 0)                            AS TcsAmount,
        CAST(ISNULL(d.TOTALAMT, 0)
             - (ISNULL(d.AMOUNT, 0) + ISNULL(d.packchrg_amt, 0) + x.Others + ISNULL(d.CGSTAMT, 0)
                + ISNULL(d.SGSTAMT, 0) + ISNULL(d.IGSTAMT, 0) + ISNULL(d.TCS_AMT, 0)) AS DECIMAL(15, 2)) AS RoundOff,
        ISNULL(d.TOTALAMT, 0)                           AS TotalAmount
    FROM dbo.ig_winvhd h
    INNER JOIN dbo.ig_winvdt d ON d.DIVCODE = h.DIVCODE AND d.INV_TYPE = h.INV_TYPE AND d.INVONO = h.INVONO
    LEFT JOIN dbo.ig_scraptype t ON t.divcode = d.DIVCODE AND t.scrtyp = d.PROD_CODE
    CROSS APPLY (SELECT CAST(ISNULL(d.others, 0) + ISNULL(d.fre_amt, 0)
                 + ISNULL(d.BED_AMT, 0) + ISNULL(d.AED_AMT, 0) + ISNULL(d.SC_AMT, 0) + ISNULL(d.IT_AMT, 0)
                 + ISNULL(d.ITSC_AMT, 0) + ISNULL(d.EDU_CESSAMT, 0) + ISNULL(d.CESS_AMT, 0) + ISNULL(d.HS_CESSAMT, 0)
                 + ISNULL(d.EDUCESS_TCSAMT, 0) + ISNULL(d.HSCESS_TCSAMT, 0)
                 -- old sales tax: only on a line without GST (on GST lines ST_AMT repeats the GST)
                 + CASE WHEN ISNULL(d.CGSTAMT, 0) + ISNULL(d.SGSTAMT, 0) + ISNULL(d.IGSTAMT, 0) = 0
                        THEN ISNULL(d.ST_AMT, 0) ELSE 0 END AS DECIMAL(15, 2)) AS Others) x
    WHERE h.DIVCODE = @DivCode
      AND h.INV_TYPE = @InvType
      AND h.INVONO = @InvNo
      AND EXISTS (SELECT 1 FROM dbo.MasterLen m
                  WHERE CHARINDEX(',' + LEFT(h.PARTY_CODE, 2) + ',', ',' + REPLACE(ISNULL(m.PTYPE_SCRAP, ''), ' ', '') + ',') > 0)
    ORDER BY d.PROD_CODE, d.INVSNO;
END
GO
