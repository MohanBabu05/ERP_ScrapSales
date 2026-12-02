/*
    Scrap Sales - checks for the QA replies of 30-Nov-2026. READ ONLY: nothing is changed.

    Run on JAT; run check 1 on every other live customer database before the invoice print procedure
    (Ksp_Scrapsales_Invoice_gst, shared with ERP 7.4) is deployed there.

      1  Printed invoice serial against the registered e-invoice (IRN)
      2  Tax of ERP 7.4 invoices: lines where the stored tax differs from the calculation
      3  HSN and GST rate with the first and last invoice date (list for Accounts)
      4  HSN descriptions beside the scrap names that use them (list for Accounts)
      5  Invoice Types: tax accounts and Financial Accounting transfer
      6  TCS ledger accounts
      7  Scrap stock: receipts and adjustments held
*/
SET NOCOUNT ON;

-- 1. An IRN is the SHA-256 of seller GSTIN + financial year + document type + document number, so it shows
--    whether the registered number is the serial that is printed (type / last 5 digits / year of the date).
;WITH inv AS (
    SELECT h.DIVCODE, RTRIM(h.INV_TYPE) AS InvType, RTRIM(h.INVONO) AS InvNo, h.INVDT,
           y.StartYear,
           CONCAT(RTRIM(h.INV_TYPE), '/', RIGHT(RTRIM(h.INVONO), 5), '/',
                  RIGHT(CAST(y.StartYear AS VARCHAR(4)), 2), '-', RIGHT(CAST(y.StartYear + 1 AS VARCHAR(4)), 2)) AS Serial,
           RTRIM(d.gstinno) AS SellerGstin, e.Irn
    FROM dbo.IG_WINVHD h
    INNER JOIN dbo.PP_DIVMAS d ON d.DIVCODE = h.DIVCODE
    CROSS APPLY (SELECT YEAR(h.INVDT) - CASE WHEN MONTH(h.INVDT) < 4 THEN 1 ELSE 0 END AS StartYear) y
    CROSS APPLY (SELECT TOP 1 LOWER(RTRIM(x.irn_no)) AS Irn FROM dbo.IG_WEinvoice x
                 WHERE x.DIVCODE = h.DIVCODE AND x.INV_TYPE = h.INV_TYPE AND x.INV_NO = h.INVONO
                   AND ISNULL(x.irn_no, '') <> '') e
),
chk AS (
    SELECT i.*,
           CASE WHEN EXISTS (SELECT 1 FROM (VALUES ('INV'), ('CRN'), ('DBN')) t(DocType)
                             WHERE LOWER(CONVERT(VARCHAR(64), HASHBYTES('SHA2_256',
                                   CAST(CONCAT(i.SellerGstin, i.StartYear, '-', RIGHT(CAST(i.StartYear + 1 AS VARCHAR(4)), 2),
                                               t.DocType, i.Serial) AS VARCHAR(200))), 2)) = i.Irn)
                THEN 1 ELSE 0 END AS Matches
    FROM inv i
)
SELECT '1 summary' AS [Check], DIVCODE, COUNT(*) AS InvoicesWithIrn, SUM(Matches) AS SerialMatchesIrn,
       COUNT(*) - SUM(Matches) AS DoesNotMatch
FROM chk GROUP BY DIVCODE;

;WITH inv AS (
    SELECT h.DIVCODE, RTRIM(h.INV_TYPE) AS InvType, RTRIM(h.INVONO) AS InvNo, h.INVDT, y.StartYear,
           CONCAT(RTRIM(h.INV_TYPE), '/', RIGHT(RTRIM(h.INVONO), 5), '/',
                  RIGHT(CAST(y.StartYear AS VARCHAR(4)), 2), '-', RIGHT(CAST(y.StartYear + 1 AS VARCHAR(4)), 2)) AS Serial,
           RTRIM(d.gstinno) AS SellerGstin, e.Irn
    FROM dbo.IG_WINVHD h
    INNER JOIN dbo.PP_DIVMAS d ON d.DIVCODE = h.DIVCODE
    CROSS APPLY (SELECT YEAR(h.INVDT) - CASE WHEN MONTH(h.INVDT) < 4 THEN 1 ELSE 0 END AS StartYear) y
    CROSS APPLY (SELECT TOP 1 LOWER(RTRIM(x.irn_no)) AS Irn FROM dbo.IG_WEinvoice x
                 WHERE x.DIVCODE = h.DIVCODE AND x.INV_TYPE = h.INV_TYPE AND x.INV_NO = h.INVONO
                   AND ISNULL(x.irn_no, '') <> '') e
)
SELECT TOP 100 '1 not matching' AS [Check], i.DIVCODE, i.InvType, i.InvNo, i.INVDT, i.Serial AS SerialNow
FROM inv i
WHERE NOT EXISTS (SELECT 1 FROM (VALUES ('INV'), ('CRN'), ('DBN')) t(DocType)
                  WHERE LOWER(CONVERT(VARCHAR(64), HASHBYTES('SHA2_256',
                        CAST(CONCAT(i.SellerGstin, i.StartYear, '-', RIGHT(CAST(i.StartYear + 1 AS VARCHAR(4)), 2),
                                    t.DocType, i.Serial) AS VARCHAR(200))), 2)) = i.Irn)
ORDER BY i.INVDT, i.InvNo;

-- 2. Line by line: Material Value (+ packing when the Parameter adds it) x rate, an exact half going to the
--    even paisa, beside the stored tax. HalfPaisa = 1: the exact amount ends in half a paisa.
;WITH line AS (
    SELECT d.DIVCODE, d.INV_TYPE, d.INVONO, d.INVSNO, d.PROD_CODE,
           CAST(ISNULL(d.AMOUNT, 0) + ISNULL(d.CESS_AMT, 0)
                + CASE WHEN EXISTS (SELECT 1 FROM dbo.ig_wparam p WHERE p.divcode = d.DIVCODE
                                    AND p.PackCharge_Add_Tax = 'Y') THEN ISNULL(d.packchrg_amt, 0) ELSE 0 END AS DECIMAL(19, 6)) AS Taxable,
           x.Part, x.Per, x.Stored
    FROM dbo.IG_WINVDT d
    CROSS APPLY (VALUES ('CGST', ISNULL(d.CGSTPER, 0), ISNULL(d.CGSTAMT, 0)),
                        ('SGST', ISNULL(d.SGSTPER, 0), ISNULL(d.SGSTAMT, 0)),
                        ('IGST', ISNULL(d.IGSTPER, 0), ISNULL(d.IGSTAMT, 0))) x(Part, Per, Stored)
    WHERE x.Per > 0 OR x.Stored <> 0
),
calc AS (
    SELECT l.*, c.Paise,
           CASE WHEN c.Paise - FLOOR(c.Paise) = 0.5 THEN 1 ELSE 0 END AS HalfPaisa,
           CAST(CASE WHEN c.Paise - FLOOR(c.Paise) = 0.5 AND CAST(FLOOR(c.Paise) AS BIGINT) % 2 = 0
                     THEN FLOOR(c.Paise) ELSE ROUND(c.Paise, 0) END / 100 AS DECIMAL(19, 2)) AS Calculated
    FROM line l
    CROSS APPLY (SELECT CAST(l.Taxable * l.Per AS DECIMAL(19, 6)) AS Paise) c
)
SELECT '2 tax difference' AS [Check], c.DIVCODE, c.INV_TYPE, c.INVONO, h.INVDT, c.INVSNO, c.PROD_CODE, c.Taxable,
       c.Part, c.Per, c.Stored, c.Calculated, c.Stored - c.Calculated AS Difference, c.HalfPaisa
FROM calc c
INNER JOIN dbo.IG_WINVHD h ON h.DIVCODE = c.DIVCODE AND h.INV_TYPE = c.INV_TYPE AND h.INVONO = c.INVONO
WHERE c.Stored <> c.Calculated
ORDER BY c.DIVCODE, c.INV_TYPE, c.INVONO, c.INVSNO, c.Part;

-- 3. Two rates for one HSN whose periods overlap are an error; a change on a law-change date is not.
;WITH r AS (
    SELECT RTRIM(ISNULL(d.HSN, '')) AS HSN, ISNULL(d.CGSTPER, 0) + ISNULL(d.SGSTPER, 0) + ISNULL(d.IGSTPER, 0) AS GstPer,
           MIN(h.INVDT) AS FirstDate, MAX(h.INVDT) AS LastDate,
           COUNT(DISTINCT h.DIVCODE + h.INV_TYPE + h.INVONO) AS Invoices, SUM(ISNULL(d.AMOUNT, 0)) AS MaterialValue
    FROM dbo.IG_WINVHD h
    INNER JOIN dbo.IG_WINVDT d ON d.DIVCODE = h.DIVCODE AND d.INV_TYPE = h.INV_TYPE AND d.INVONO = h.INVONO
    WHERE ISNULL(h.cancelled, 'N') <> 'Y'
    GROUP BY RTRIM(ISNULL(d.HSN, '')), ISNULL(d.CGSTPER, 0) + ISNULL(d.SGSTPER, 0) + ISNULL(d.IGSTPER, 0)
)
SELECT '3 HSN rate' AS [Check], r.HSN, r.GstPer, r.FirstDate, r.LastDate, r.Invoices, r.MaterialValue,
       CASE WHEN EXISTS (SELECT 1 FROM r o WHERE o.HSN = r.HSN AND o.GstPer <> r.GstPer
                         AND o.FirstDate <= r.LastDate AND o.LastDate >= r.FirstDate)
            THEN 'two rates in the same period' ELSE '' END AS Remark,
       CASE WHEN LEN(r.HSN) < 6 THEN 'HSN shorter than 6 digits' ELSE '' END AS HsnRemark
FROM r
ORDER BY r.HSN, r.FirstDate;

-- 4
SELECT '4 HSN description' AS [Check], s.divcode, s.scrtyp, RTRIM(s.scrdesc) AS ScrapName, RTRIM(s.HSN) AS HSN,
       RTRIM(c.[DESCRIPTION]) AS HsnDescription
FROM dbo.ig_scraptype s
LEFT JOIN dbo.ig_HSNCODE c ON RTRIM(c.code) = RTRIM(s.HSN)
ORDER BY s.divcode, s.HSN, s.scrtyp;

-- 5
SELECT '5 invoice type' AS [Check], t.DIVCODE, t.INV_TYPE, RTRIM(t.[DESCRIPTION]) AS [Description], t.FA_TRANSFER,
       t.SALE_AC_L, t.SALE_AC_IS,
       t.CGST_AC, cg.glhead AS CgstHead, t.SGST_AC, sg.glhead AS SgstHead, t.IGST_AC, ig.glhead AS IgstHead,
       t.TCS_AC, t.Packing_Charges_AC, t.OTHERS_AC, t.RNDOFF_AC
FROM dbo.IG_INVTYPE t
LEFT JOIN dbo.FA_GLMAS cg ON cg.glcode = t.CGST_AC
LEFT JOIN dbo.FA_GLMAS sg ON sg.glcode = t.SGST_AC
LEFT JOIN dbo.FA_GLMAS ig ON ig.glcode = t.IGST_AC
WHERE t.[DESCRIPTION] LIKE '%SCRAP%' OR t.[DESCRIPTION] LIKE '%SPARES%'
   OR t.[DESCRIPTION] LIKE '%SERVICE%' OR t.[DESCRIPTION] LIKE '%SECONDARY%'
ORDER BY t.DIVCODE, t.INV_TYPE;

-- 6
SELECT '6 TCS account' AS [Check], glcode, glhead FROM dbo.FA_GLMAS WHERE glhead LIKE '%TCS%' ORDER BY glhead;

-- 7
SELECT '7 stock sources' AS [Check],
       (SELECT COUNT(*) FROM dbo.IG_WRECDT) AS ReceiptLines,
       (SELECT COUNT(*) FROM dbo.ig_wadustment) AS Adjustments;
