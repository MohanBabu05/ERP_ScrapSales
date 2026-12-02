/*
    01_Setup_Data_Checks  —  READ ONLY (SELECT only; changes nothing).
    Master-data checks for the Scrap Sales Setup review points. Each result set starts with the
    check's name; an empty result set (or 0) means nothing to correct.
    Corrections that are safe to script are in 02 - 04; the others need a business decision
    (which account, which HSN, which of two duplicate names to keep).
*/
SET NOCOUNT ON;

-- 1. Scrap Rates whose periods overlap for the same Scrap Type.
SELECT 'Overlapping Scrap Rate periods' AS [Check], a.divcode, a.scrtyp,
       a.from_yearmon AS FromA, a.to_yearmon AS ToA, b.from_yearmon AS FromB, b.to_yearmon AS ToB
FROM dbo.IG_SCRAPRATE a
INNER JOIN dbo.IG_SCRAPRATE b
        ON b.divcode = a.divcode AND b.scrtyp = a.scrtyp
       AND (b.from_yearmon > a.from_yearmon OR (b.from_yearmon = a.from_yearmon AND b.to_yearmon > a.to_yearmon))
       AND b.from_yearmon <= a.to_yearmon
ORDER BY a.divcode, a.scrtyp, a.from_yearmon;

-- 2. Delivery Address PINs saved with a space (script 02 removes it).
SELECT 'PIN saved with a space' AS [Check], COUNT(*) AS Addresses
FROM dbo.ig_deladd WHERE pin LIKE '% %' AND LEN(REPLACE(pin, ' ', '')) = 6 AND REPLACE(pin, ' ', '') NOT LIKE '%[^0-9]%';

-- 3. GST Number that does not match the GST State or the PAN (correct on the Delivery Address screen).
SELECT 'GST Number mismatch' AS [Check], RTRIM(slcode) AS Customer, RTRIM(delcode) AS DeliveryId, RTRIM(cname) AS Company,
       gststatecode AS GstState, gstinno AS GstNumber, Pan,
       CASE WHEN LEN(RTRIM(ISNULL(gstinno, ''))) <> 15 THEN 'GST Number blank or not 15 characters'
            WHEN LEFT(gstinno, 2) <> RIGHT('00' + RTRIM(ISNULL(gststatecode, '')), 2) THEN 'State code differs'
            ELSE 'PAN differs' END AS Problem
FROM dbo.ig_deladd
WHERE LEN(RTRIM(ISNULL(gstinno, ''))) <> 15
   OR LEFT(gstinno, 2) <> RIGHT('00' + RTRIM(ISNULL(gststatecode, '')), 2)
   OR (LTRIM(RTRIM(ISNULL(Pan, ''))) <> '' AND SUBSTRING(gstinno, 3, 10) <> RTRIM(Pan))
ORDER BY slcode, delcode;

-- 3b. Delivery Addresses without a PAN (the screen asks for it on the next Modify; it is
--     characters 3 - 12 of the GST Number).
SELECT 'PAN blank' AS [Check], COUNT(*) AS Addresses
FROM dbo.ig_deladd WHERE LTRIM(RTRIM(ISNULL(Pan, ''))) = '';

-- 4. Scrap Type year-months stored as 0 (script 03 makes them blank).
SELECT 'Year-Month stored as 0' AS [Check],
       SUM(CASE WHEN from_yearmon = 0 THEN 1 ELSE 0 END) AS FromZero,
       SUM(CASE WHEN to_yearmon = 0 THEN 1 ELSE 0 END) AS ToZero
FROM dbo.ig_scraptype;

-- 5. Scrap Type To Year-Month written from the From value (old Modify defect) or before From.
SELECT 'Suspicious To Year-Month' AS [Check], divcode, scrtyp, scrdesc, from_yearmon, to_yearmon
FROM dbo.ig_scraptype
WHERE ISNULL(from_yearmon, 0) <> 0 AND ISNULL(to_yearmon, 0) <> 0 AND to_yearmon <= from_yearmon;

-- 6. Scrap Names that differ only by spaces / hyphens (decide which to keep or rename).
SELECT 'Duplicate Scrap Name' AS [Check], s.divcode, s.scrtyp, s.scrdesc,
       (SELECT COUNT(*) FROM dbo.ig_winvdt d WHERE d.DIVCODE = s.divcode AND d.PROD_CODE = s.scrtyp) AS InvoiceLines,
       (SELECT COUNT(*) FROM dbo.IG_SCRAPRATE r WHERE r.divcode = s.divcode AND r.scrtyp = s.scrtyp) AS Rates
FROM dbo.ig_scraptype s
WHERE EXISTS (SELECT 1 FROM dbo.ig_scraptype o
              WHERE o.divcode = s.divcode AND o.scrtyp <> s.scrtyp
                AND REPLACE(REPLACE(UPPER(RTRIM(o.scrdesc)), ' ', ''), '-', '') = REPLACE(REPLACE(UPPER(RTRIM(s.scrdesc)), ' ', ''), '-', ''))
ORDER BY s.divcode, REPLACE(REPLACE(UPPER(s.scrdesc), ' ', ''), '-', ''), s.scrtyp;

-- 7. The test Scrap Rate (script 04 removes it).
SELECT 'Test Scrap Rate' AS [Check], divcode, scrtyp, from_yearmon, to_yearmon, rate, TCS_per
FROM dbo.IG_SCRAPRATE WHERE divcode = '01' AND scrtyp = 'S00002' AND from_yearmon = 202604 AND to_yearmon = 202611;

-- 8. HSN with its Scrap Types, rate percentages and the percentages used on invoices (verify with Accounts).
SELECT 'HSN and GST %' AS [Check], x.HSN, RTRIM(h.description) AS HsnName, x.ScrapType, x.ScrapName, x.GstPercent, x.Source,
       x.Lines, x.FirstDate, x.LastDate
FROM (
    SELECT s.HSN, s.scrtyp AS ScrapType, s.scrdesc AS ScrapName, r.st_per AS GstPercent, 'Scrap Rate' AS Source,
           COUNT(*) AS Lines, NULL AS FirstDate, NULL AS LastDate
    FROM dbo.ig_scraptype s INNER JOIN dbo.IG_SCRAPRATE r ON r.divcode = s.divcode AND r.scrtyp = s.scrtyp
    GROUP BY s.HSN, s.scrtyp, s.scrdesc, r.st_per
    UNION ALL
    SELECT d.HSN, d.PROD_CODE, s.scrdesc, d.cgstper + d.sgstper + d.igstper, 'Invoice', COUNT(*), MIN(h.INVDT), MAX(h.INVDT)
    FROM dbo.ig_winvdt d
    INNER JOIN dbo.ig_winvhd h ON h.DIVCODE = d.DIVCODE AND h.INV_TYPE = d.INV_TYPE AND h.INVONO = d.INVONO
    LEFT JOIN dbo.ig_scraptype s ON s.divcode = d.DIVCODE AND s.scrtyp = d.PROD_CODE
    GROUP BY d.HSN, d.PROD_CODE, s.scrdesc, d.cgstper + d.sgstper + d.igstper
) x
LEFT JOIN dbo.ig_hsncode h ON RTRIM(h.code) = RTRIM(x.HSN)
ORDER BY x.HSN, x.ScrapType, x.Source, x.GstPercent;

-- 9. Scrap Invoice Types and their accounts (blank TCS A/c is a problem only where TCS applies).
SELECT 'Scrap Invoice Type accounts' AS [Check], t.DIVCODE, t.INV_TYPE, t.DESCRIPTION,
       t.SALE_AC_L, sl.glhead AS SalesLocal, t.CGST_AC, c.glhead AS Cgst, t.SGST_AC, sg.glhead AS Sgst,
       t.IGST_AC, ig.glhead AS Igst, t.RNDOFF_AC, ro.glhead AS RoundOff, t.TCS_AC, tcs.glhead AS Tcs
FROM dbo.IG_INVTYPE t
LEFT JOIN dbo.fa_glmas sl  ON RTRIM(sl.glcode)  = RTRIM(t.SALE_AC_L)
LEFT JOIN dbo.fa_glmas c   ON RTRIM(c.glcode)   = RTRIM(t.CGST_AC)
LEFT JOIN dbo.fa_glmas sg  ON RTRIM(sg.glcode)  = RTRIM(t.SGST_AC)
LEFT JOIN dbo.fa_glmas ig  ON RTRIM(ig.glcode)  = RTRIM(t.IGST_AC)
LEFT JOIN dbo.fa_glmas ro  ON RTRIM(ro.glcode)  = RTRIM(t.RNDOFF_AC)
LEFT JOIN dbo.fa_glmas tcs ON RTRIM(tcs.glcode) = RTRIM(t.TCS_AC)
WHERE t.DESCRIPTION LIKE '%SCRAP%'
   OR EXISTS (SELECT 1 FROM dbo.ig_winvhd h WHERE h.DIVCODE = t.DIVCODE AND h.INV_TYPE = t.INV_TYPE)
ORDER BY t.DIVCODE, t.INV_TYPE;

-- 10. TCS accounts available in the General Ledger.
SELECT 'GL accounts with TCS in the name' AS [Check], glcode, glhead, active FROM dbo.fa_glmas WHERE glhead LIKE '%TCS%';

-- 11. Scrap Rates whose GST % differs from the Tax master, or saved without a GST ID.
SELECT 'Rate GST % review' AS [Check], r.divcode, r.scrtyp, r.from_yearmon, r.to_yearmon, r.Gst_ID,
       r.st_per AS RateGstPercent, t.ST_PER AS TaxMasterPercent
FROM dbo.IG_SCRAPRATE r
LEFT JOIN dbo.ig_tax t ON t.TAX_CODE = r.Gst_ID
WHERE LTRIM(RTRIM(ISNULL(r.Gst_ID, ''))) = '' OR r.st_per <> t.ST_PER
ORDER BY r.divcode, r.scrtyp, r.from_yearmon;

-- 12. Document-number control rows of the current financial year for the scrap Invoice Types.
SELECT 'Numbering rows of this year' AS [Check], t.DIVCODE, t.INV_TYPE, y.YEAR_CODE,
       CASE WHEN d.DOC_REF IS NULL THEN 'MISSING' ELSE 'present' END AS ControlRow, d.LAST_NO
FROM dbo.IG_INVTYPE t
INNER JOIN dbo.IG_TRANYEAR y ON y.DIVCODE = t.DIVCODE AND CAST(GETDATE() AS DATE) BETWEEN y.START_DATE AND y.END_DATE
LEFT JOIN dbo.IG_DOCCONTROL d ON d.DIVCODE = t.DIVCODE AND d.YEAR_NO = y.YEAR_CODE AND d.DOC_TYPE = 'I' AND d.DOC_REF = t.INV_TYPE
WHERE EXISTS (SELECT 1 FROM dbo.ig_winvhd h WHERE h.DIVCODE = t.DIVCODE AND h.INV_TYPE = t.INV_TYPE)
ORDER BY t.DIVCODE, t.INV_TYPE;
GO
