/*
    06_InvoiceNumbering_NewYear  —  CHANGES DATA.
    QA 29-Nov-2026 (B3): the invoice numbering rows of 2026-27 (IG_DOCCONTROL, year '26') must exist
    before the first invoice of that year can be made.

    For every division and every scrap invoice type that has a numbering row in the previous year and
    none in the new year, a row is copied with the same number groups and the last numbers set to 0
    (the first invoice of the year is then 26000001). Existing rows are never changed.

    Scrap invoice types: description containing SCRAP, SPARES, SERVICE or SECONDARY, as the
    ERP 7.4 Scrap Invoice list.

    Check the list printed by the script. Re-runnable.
    To prepare a later year, change the two year codes.
*/
SET NOCOUNT ON;
SET XACT_ABORT ON;

DECLARE @OldYear VARCHAR(2) = '25', @NewYear VARCHAR(2) = '26';

BEGIN TRANSACTION;

SELECT c.DIVCODE, @NewYear AS YEAR_NO, c.DOC_TYPE, c.DOC_REF, c.DESCRIPTION, c.START_NO,
       c.DocNoGrp, c.CexNoGrp, c.DIVGRP, c.Doc_Prefix
INTO #new
FROM dbo.ig_doccontrol c
INNER JOIN dbo.IG_INVTYPE t ON t.DIVCODE = c.DIVCODE AND t.INV_TYPE = c.DOC_REF
WHERE c.DOC_TYPE = 'I' AND c.YEAR_NO = @OldYear
  AND (t.DESCRIPTION LIKE '%SCRAP%' OR t.DESCRIPTION LIKE '%SPARES%'
       OR t.DESCRIPTION LIKE '%SERVICE%' OR t.DESCRIPTION LIKE '%SECONDARY%')
  AND NOT EXISTS (SELECT 1 FROM dbo.ig_doccontrol n
                  WHERE n.DIVCODE = c.DIVCODE AND n.YEAR_NO = @NewYear AND n.DOC_TYPE = 'I' AND n.DOC_REF = c.DOC_REF);

INSERT INTO dbo.ig_doccontrol
    (DIVCODE, YEAR_NO, DOC_TYPE, DOC_REF, DESCRIPTION, START_NO, LAST_NO, DocNoGrp, Cex_LastNo, CexNoGrp, DIVGRP, DIVLASTNO, Doc_Prefix, DocNO)
SELECT DIVCODE, YEAR_NO, DOC_TYPE, DOC_REF, DESCRIPTION, START_NO, 0, DocNoGrp, 0, CexNoGrp, DIVGRP, 0, Doc_Prefix, 0
FROM #new;

PRINT CAST(@@ROWCOUNT AS VARCHAR(10)) + ' numbering row(s) added for year ' + @NewYear + '.';

COMMIT TRANSACTION;

SELECT DIVCODE, YEAR_NO, DOC_REF, DESCRIPTION, 0 AS LAST_NO, DocNoGrp, CexNoGrp, DIVGRP FROM #new ORDER BY DIVCODE, DOC_REF;
DROP TABLE #new;
GO
