/*
    KSFN_SpinRiseScrapSales_InvoiceStatus
    The state of one scrap invoice that decides what may still be done with it. One row (or none
    when the invoice does not exist). Used by the Scrap Invoice list, view, modify, delete and cancel.

      IsCancelled  IG_WINVHD.cancelled = 'Y'
      IsApproved   the invoice or its sales voucher is approved in Financial Accounting
      HasOutpass   an OutPass lists the invoice
      HasIrn       an e-invoice reference (IRN) exists
      IrnAckDate   the e-invoice acknowledgement date (cancellation is allowed for 24 hours)
      IsPrinted    the web application has printed the invoice (IG_WINVHD.Printed_On)

    Re-runnable: creates a stub only when the function is missing, then ALTERs it.
*/
IF OBJECT_ID('dbo.KSFN_SpinRiseScrapSales_InvoiceStatus', 'IF') IS NULL
    EXEC ('CREATE FUNCTION dbo.KSFN_SpinRiseScrapSales_InvoiceStatus () RETURNS TABLE AS RETURN (SELECT 1 AS Stub);');
GO

ALTER FUNCTION dbo.KSFN_SpinRiseScrapSales_InvoiceStatus
(
    @DivCode VARCHAR(2),
    @InvType VARCHAR(2),
    @InvNo   VARCHAR(8)
)
RETURNS TABLE
AS
RETURN
(
    SELECT
        CAST(CASE WHEN ISNULL(h.cancelled, 'N') = 'Y' THEN 1 ELSE 0 END AS BIT) AS IsCancelled,
        CAST(CASE WHEN ISNULL(h.appflg, 'N') = 'Y'
                    OR EXISTS (SELECT 1 FROM dbo.FA_SALJVHEAD v
                               WHERE v.DIVCODE = h.DIVCODE AND v.TRNTYPE = 'SA' AND v.SALES_TYPE = 'S' AND v.INVTYPE = h.INV_TYPE
                                 AND v.VOCDT = h.INVDT AND v.VOCNO = TRY_CAST(SUBSTRING(h.INVONO, 3, 6) AS INT)
                                 AND ISNULL(v.APPFLG, 'N') = 'Y')
                  THEN 1 ELSE 0 END AS BIT) AS IsApproved,
        CAST(CASE WHEN EXISTS (SELECT 1 FROM dbo.ig_woutpassdt o
                               WHERE o.divcode = h.DIVCODE AND o.inv_tye = h.INV_TYPE AND o.inv_no = h.INVONO)
                  THEN 1 ELSE 0 END AS BIT) AS HasOutpass,
        CAST(CASE WHEN ISNULL(h.irn_no, '') <> '' OR e.Found = 1 THEN 1 ELSE 0 END AS BIT) AS HasIrn,
        e.AckDate AS IrnAckDate,
        CAST(CASE WHEN h.Printed_On IS NULL THEN 0 ELSE 1 END AS BIT) AS IsPrinted
    FROM dbo.IG_WINVHD h
    OUTER APPLY (SELECT 1 AS Found, MAX(x.ACK_Date) AS AckDate
                 FROM dbo.IG_WEinvoice x
                 WHERE x.DIVCODE = h.DIVCODE AND x.INV_TYPE = h.INV_TYPE AND x.INV_NO = h.INVONO AND ISNULL(x.irn_no, '') <> ''
                 HAVING COUNT(*) > 0) e
    WHERE h.DIVCODE = @DivCode AND h.INV_TYPE = @InvType AND h.INVONO = @InvNo
);
GO
