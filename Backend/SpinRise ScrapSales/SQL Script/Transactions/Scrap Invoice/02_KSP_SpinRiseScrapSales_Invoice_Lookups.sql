/*
    Scrap Sales > Transactions > Scrap Invoice - the lists of the entry screen (all read-only).

      KSP_SpinRiseScrapSales_Invoice_Setup
          1 Parameter of the division   2 invoice types   3 areas (Despatch To)   4 carriers
          5 banks   6 scrap types with the Scrap Rate of the invoice month   7 active GST IDs
          8 active scrap customers
      KSP_SpinRiseScrapSales_Invoice_DeliveryAddresses   delivery addresses of one customer
      KSP_SpinRiseScrapSales_Invoice_NextNo              the number the next invoice of a type gets

    Replaces the inline lookups of the ERP 7.4 ScrapInvoice.frm. Invoice types: description containing
    SCRAP, SPARES, SERVICE or SECONDARY (as ERP 7.4). Customers: scrap party types
    (MasterLen.PTYPE_SCRAP), active.

    Tests (read-only):
        EXEC dbo.KSP_SpinRiseScrapSales_Invoice_Setup '01', '2026-03-31'
        EXEC dbo.KSP_SpinRiseScrapSales_Invoice_DeliveryAddresses 'D3Y0001'
        EXEC dbo.KSP_SpinRiseScrapSales_Invoice_NextNo '01', 'SS', '2026-03-31'

    GST (QA, 30-Nov-2026): an Invoice Type bills the one rate of its output tax account (GstRate within
    the state, IgstRate to another state); only GST IDs effective on the invoice date are listed; a Scrap
    Type's rate is that of the month's Scrap Rate GST ID when effective, else of the Scrap Type's own tax.

    Needs KSFN_SpinRiseScrapSales_TypeGstRate.

    Re-runnable: creates a stub only when a procedure is missing, then ALTERs it.
*/
IF OBJECT_ID('dbo.KSP_SpinRiseScrapSales_Invoice_Setup', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_SpinRiseScrapSales_Invoice_Setup AS RETURN 0;');
GO

ALTER PROCEDURE dbo.KSP_SpinRiseScrapSales_Invoice_Setup
    @DivCode VARCHAR(2),
    @InvDate DATE
AS
BEGIN
    SET NOCOUNT ON;

    DECLARE @YearMon INT = YEAR(@InvDate) * 100 + MONTH(@InvDate);

    -- 1 Parameter
    SELECT CAST(CASE WHEN COUNT(*) > 0 THEN 1 ELSE 0 END AS BIT)                  AS Defined,
           CAST(CASE WHEN MAX(ISNULL(InvNoEdit, 'N')) = 'Y' THEN 1 ELSE 0 END AS BIT)      AS InvNoEditable,
           CAST(CASE WHEN MAX(ISNULL(EInvoice_Btn, 'N')) = 'Y' THEN 1 ELSE 0 END AS BIT)   AS EInvoice,
           (SELECT TOP 1 ISNULL(GSTSTATECODE, '') FROM dbo.PP_DIVMAS WHERE DIVCODE = @DivCode) AS DivisionGstState
    FROM dbo.ig_wparam WHERE divcode = @DivCode;

    -- 2 Invoice types
    SELECT RTRIM(INV_TYPE) AS Code, RTRIM(ISNULL([DESCRIPTION], '')) AS [Name],
           dbo.KSFN_SpinRiseScrapSales_TypeGstRate(DIVCODE, INV_TYPE, 0) AS GstRate,
           dbo.KSFN_SpinRiseScrapSales_TypeGstRate(DIVCODE, INV_TYPE, 1) AS IgstRate
    FROM dbo.IG_INVTYPE
    WHERE DIVCODE = @DivCode
      AND ([DESCRIPTION] LIKE '%SCRAP%' OR [DESCRIPTION] LIKE '%SPARES%'
           OR [DESCRIPTION] LIKE '%SERVICE%' OR [DESCRIPTION] LIKE '%SECONDARY%')
    ORDER BY INV_TYPE;

    -- 3 Areas
    SELECT RTRIM(AREA_CODE) AS Code, RTRIM(ISNULL([NAME], '')) AS [Name]
    FROM dbo.ig_area WHERE ISNULL(active, 'Y') <> 'N' ORDER BY [NAME], AREA_CODE;

    -- 4 Carriers
    SELECT RTRIM(CARRIER_CODE) AS Code, RTRIM(ISNULL([NAME], '')) AS [Name]
    FROM dbo.ig_carrier ORDER BY [NAME], CARRIER_CODE;

    -- 5 Banks
    SELECT RTRIM(BANK_CODE) AS Code, MAX(RTRIM(ISNULL([NAME], ''))) AS [Name]
    FROM dbo.IG_BANK
    WHERE ISNULL(active, 'Y') <> 'N' AND (ISNULL(divcode, '') = '' OR divcode = @DivCode)
    GROUP BY BANK_CODE ORDER BY 2, 1;

    -- 6 Scrap types, each with the rate row of the invoice month (the latest one that covers it)
    SELECT RTRIM(s.scrtyp)                  AS Code,
           RTRIM(ISNULL(s.scrdesc, ''))     AS [Name],
           RTRIM(ISNULL(s.uom, ''))         AS Uom,
           RTRIM(ISNULL(s.HSN, ''))         AS Hsn,
           CAST(CASE WHEN r.scrtyp IS NULL THEN 0 ELSE 1 END AS BIT) AS HasRate,
           ISNULL(r.rate, 0)                AS Rate,
           RTRIM(ISNULL(rt.TAX_CODE, ''))   AS GstId,
           CAST(CASE WHEN r.tax_incl = 'Y' THEN 1 ELSE 0 END AS BIT) AS TaxInclusive,
           ISNULL(r.TCS_per, 0)             AS TcsPer,
           COALESCE(rt.ST_PER, st.ST_PER)   AS GstPer
    FROM dbo.ig_scraptype s
    OUTER APPLY (SELECT TOP 1 x.scrtyp, x.rate, x.Gst_ID, x.tax_incl, x.TCS_per
                 FROM dbo.ig_scraprate x
                 WHERE x.divcode = s.divcode AND x.scrtyp = s.scrtyp AND @YearMon BETWEEN x.from_yearmon AND x.to_yearmon
                 ORDER BY x.from_yearmon DESC, x.to_yearmon) r
    OUTER APPLY (SELECT TOP 1 t.TAX_CODE, t.ST_PER FROM dbo.ig_tax t
                 WHERE t.TAX_CODE = NULLIF(RTRIM(r.Gst_ID), '')
                   AND ISNULL(t.TAXSTATUS, '') = 'Y' AND (t.efffromdt IS NULL OR t.efffromdt < DATEADD(DAY, 1, CAST(@InvDate AS DATETIME)))
                   AND (t.efftodate IS NULL OR t.efftodate >= CAST(@InvDate AS DATETIME))) rt
    OUTER APPLY (SELECT TOP 1 t.ST_PER FROM dbo.ig_tax t
                 WHERE t.TAX_CODE = NULLIF(RTRIM(s.tax), '')
                   AND ISNULL(t.TAXSTATUS, '') = 'Y' AND (t.efffromdt IS NULL OR t.efffromdt < DATEADD(DAY, 1, CAST(@InvDate AS DATETIME)))
                   AND (t.efftodate IS NULL OR t.efftodate >= CAST(@InvDate AS DATETIME))) st
    WHERE s.divcode = @DivCode
    ORDER BY s.scrdesc, s.scrtyp;

    -- 7 GST IDs effective on the invoice date
    SELECT RTRIM(x.TAX_CODE) AS Code, RTRIM(ISNULL(x.[DESCRIPTION], '')) AS [Name], ISNULL(x.ST_PER, 0) AS Per
    FROM dbo.ig_tax x
    WHERE ISNULL(x.TAXSTATUS, '') = 'Y' AND (x.efffromdt IS NULL OR x.efffromdt < DATEADD(DAY, 1, CAST(@InvDate AS DATETIME)))
      AND (x.efftodate IS NULL OR x.efftodate >= CAST(@InvDate AS DATETIME))
    ORDER BY x.ST_PER, x.TAX_CODE;

    -- 8 Customers
    SELECT RTRIM(f.slcode)                                   AS Code,
           RTRIM(ISNULL(f.slname, ''))                       AS [Name],
           RTRIM(ISNULL(f.gstinno, ''))                      AS GstinNo,
           RTRIM(ISNULL(f.gststatecode, ''))                 AS GstStateCode,
           CASE WHEN UPPER(ISNULL(f.supptype, 'R')) = 'U' THEN 'U' ELSE 'R' END AS SuppType,
           RTRIM(ISNULL(f.pan, ''))                          AS Pan,
           RTRIM(ISNULL(f.areacode, ''))                     AS AreaCode,
           RTRIM(ISNULL(f.CARRIER_CODE, ''))                 AS CarrierCode
    FROM dbo.FA_SLMAS f
    WHERE ISNULL(f.isactive, 'Y') <> 'N' AND ISNULL(f.active, 'Y') <> 'N'
      AND EXISTS (SELECT 1 FROM dbo.MasterLen m
                  WHERE CHARINDEX(',' + LEFT(f.slcode, 2) + ',', ',' + REPLACE(ISNULL(m.PTYPE_SCRAP, ''), ' ', '') + ',') > 0)
    ORDER BY f.slname, f.slcode;
END
GO

IF OBJECT_ID('dbo.KSP_SpinRiseScrapSales_Invoice_DeliveryAddresses', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_SpinRiseScrapSales_Invoice_DeliveryAddresses AS RETURN 0;');
GO

ALTER PROCEDURE dbo.KSP_SpinRiseScrapSales_Invoice_DeliveryAddresses
    @SlCode VARCHAR(7)
AS
BEGIN
    SET NOCOUNT ON;

    SELECT RTRIM(d.delcode)                   AS DelCode,
           RTRIM(ISNULL(d.cname, ''))         AS CompanyName,
           RTRIM(ISNULL(d.add1, ''))          AS Add1,
           RTRIM(ISNULL(d.add2, ''))          AS Add2,
           RTRIM(ISNULL(d.add3, ''))          AS Add3,
           RTRIM(ISNULL(d.city, ''))          AS City,
           RTRIM(ISNULL(d.gststatecode, ''))  AS GstStateCode,
           RTRIM(ISNULL(d.gstinno, ''))       AS GstinNo
    FROM dbo.ig_deladd d
    WHERE d.slcode = @SlCode AND ISNULL(d.delcode, '') <> ''
      AND EXISTS (SELECT 1 FROM dbo.MasterLen m
                  WHERE CHARINDEX(',' + LEFT(d.slcode, 2) + ',', ',' + REPLACE(ISNULL(m.PTYPE_SCRAP, ''), ' ', '') + ',') > 0)
    ORDER BY d.delcode;
END
GO

IF OBJECT_ID('dbo.KSP_SpinRiseScrapSales_Invoice_NextNo', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_SpinRiseScrapSales_Invoice_NextNo AS RETURN 0;');
GO

ALTER PROCEDURE dbo.KSP_SpinRiseScrapSales_Invoice_NextNo
    @DivCode VARCHAR(2),
    @InvType VARCHAR(2),
    @InvDate DATE
AS
BEGIN
    SET NOCOUNT ON;

    DECLARE @Year VARCHAR(2), @Group INT, @DivGrp VARCHAR(2);
    SELECT TOP 1 @Year = YEAR_CODE FROM dbo.IG_TRANYEAR WHERE DIVCODE = @DivCode AND @InvDate BETWEEN START_DATE AND END_DATE;
    IF @Year IS NULL BEGIN RAISERROR('Please define the Year Number for this Processing Date.', 16, 1); RETURN; END;

    IF NOT EXISTS (SELECT 1 FROM dbo.ig_doccontrol WHERE DIVCODE = @DivCode AND YEAR_NO = @Year AND DOC_TYPE = 'I' AND DOC_REF = @InvType)
    BEGIN RAISERROR('Invoice numbering of this Invoice Type is not set up for year %s.', 16, 1, @Year); RETURN; END;

    SELECT @Group = ISNULL(DocNoGrp, 0), @DivGrp = ISNULL(DIVGRP, '')
    FROM dbo.ig_doccontrol WHERE DIVCODE = @DivCode AND YEAR_NO = @Year AND DOC_TYPE = 'I' AND DOC_REF = @InvType;

    SELECT @Year + RIGHT('000000' + CAST(CAST(ISNULL(MAX(LAST_NO), 0) AS INT) + 1 AS VARCHAR(7)), 6) AS InvNo
    FROM dbo.ig_doccontrol
    WHERE DIVCODE = @DivCode AND YEAR_NO = @Year AND DOC_TYPE = 'I'
      AND (DOC_REF = @InvType OR (@Group <> 0 AND DocNoGrp = @Group AND ISNULL(DIVGRP, '') = @DivGrp));
END
GO
