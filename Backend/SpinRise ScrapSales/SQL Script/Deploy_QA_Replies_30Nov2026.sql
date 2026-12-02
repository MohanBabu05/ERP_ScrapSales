/*
    Scrap Sales - the QA replies of 30-Nov-2026 (Transactions, and Setup review / Reports).
    Run once on the Scrap Sales database (re-runnable), then rebuild and restart the API at once: several
    procedures return new columns or take new parameters.

    Changes to the database:
      - nullable columns on IG_WINVHD, IG_WINVDT, ig_woutpasshd and ig_wparam;
        ig_woutpasshd.Vehicle_no widened to 15 characters;
      - procedures and functions of the web application;
      - Ksp_Scrapsales_Invoice_gst (the invoice print, also called by ERP 7.4): Place of Supply is now the
        State of the Delivery Address. Undo: Reports\Scrap Invoice\Rollback.
    Data: at the end, the invoice numbering rows of the current and later financial years are added where
    missing (KSP_SpinRiseScrapSales_OpenYearNumbering). No other data is changed.

    Scripts, in order:
      Transactions\00_Transaction_Add_Columns.sql
      Transactions\Scrap Invoice\00_KSFN_SpinRiseScrapSales_Round.sql
      Transactions\Scrap Invoice\00_KSFN_SpinRiseScrapSales_PrintedSerial.sql
      Transactions\Scrap Invoice\00_KSFN_SpinRiseScrapSales_TypeGstRate.sql
      Transactions\Scrap Invoice\01_KSFN_SpinRiseScrapSales_InvoiceStatus.sql
      Transactions\Scrap Invoice\02_KSP_SpinRiseScrapSales_Invoice_Lookups.sql
      Transactions\Scrap Invoice\03_KSP_SpinRiseScrapSales_Invoice_Save.sql
      Transactions\Scrap Invoice\04_KSP_SpinRiseScrapSales_Invoice_View_Delete_Cancel.sql
      Transactions\Scrap OutPass\KSP_SpinRiseScrapSales_Outpass.sql
      Transactions\Scrap OutPass\KSP_SpinRiseScrapSales_Outpass_Print.sql
      Transactions\KSP_SpinRiseScrapSales_OpenYearNumbering.sql
      HouseKeeping\Parameter\KSP_SpinRiseScrapSales_Parameter_Get.sql
      HouseKeeping\Parameter\KSP_SpinRiseScrapSales_Parameter_Save.sql
      Queries\Invoice Details\KSP_SpinRiseScrapSales_Query_InvoiceDetails.sql
      Queries\Invoice Details\KSP_SpinRiseScrapSales_Query_InvoiceLines.sql
      Setup\Delivery Address\KSP_SpinRiseScrapSales_Customer_Lookup.sql
      Setup\Delivery Address\KSP_SpinRiseScrapSales_DeliveryAddress_Save.sql
      Setup\Invoice Type\KSP_SpinRiseScrapSales_TcsAccount_Lookup.sql
      Setup\Invoice Type\KSP_SpinRiseScrapSales_InvoiceType_Add.sql
      Setup\Invoice Type\KSP_SpinRiseScrapSales_InvoiceType_Update.sql
      Reports\Common\KSP_SpinRiseScrapSales_Report_Lookups.sql
      Reports\Sales Day Book\KSP_SpinRiseScrapSales_SalesDayBook.sql
      Reports\Stock On Date\KSP_SpinRiseScrapSales_StockOnDate.sql
      Reports\Stock Statement\KSP_SpinRiseScrapSales_StockStatement.sql
      Reports\Sales Summary\KSP_SpinRiseScrapSales_Report_SalesSummary.sql
      Reports\Scrap Invoice\Ksp_Scrapsales_Invoice_gst.sql
*/
SET ANSI_NULLS ON;
SET QUOTED_IDENTIFIER ON;
GO

-- ============================================================
-- Transactions\00_Transaction_Add_Columns.sql
-- ============================================================
PRINT 'Transactions/00_Transaction_Add_Columns.sql';
GO
/*
    Scrap Sales > Transactions - columns the screens need that this database does not have yet.
    Only adds nullable columns; existing rows and the ERP 7.4 screens are not affected.
    (The newer ERP 7.4 Scrap Invoice / OutPass screens use the same column names.)
    Re-runnable. Run it before the other Transactions scripts.
*/
SET NOCOUNT ON;

IF COL_LENGTH('dbo.IG_WINVHD', 'Del_Code')      IS NULL ALTER TABLE dbo.IG_WINVHD ADD Del_Code VARCHAR(12) NULL;
IF COL_LENGTH('dbo.IG_WINVHD', 'TaxableValue')  IS NULL ALTER TABLE dbo.IG_WINVHD ADD TaxableValue DECIMAL(14, 2) NULL;
IF COL_LENGTH('dbo.IG_WINVHD', 'Invoice_No')    IS NULL ALTER TABLE dbo.IG_WINVHD ADD Invoice_No VARCHAR(30) NULL;

IF COL_LENGTH('dbo.IG_WINVDT', 'TaxableValue')  IS NULL ALTER TABLE dbo.IG_WINVDT ADD TaxableValue DECIMAL(14, 2) NULL;
IF COL_LENGTH('dbo.IG_WINVDT', 'GST_ID')        IS NULL ALTER TABLE dbo.IG_WINVDT ADD GST_ID VARCHAR(3) NULL;
-- The rate as entered, for a Tax Inclusive rate (RATE then holds the rate without tax).
IF COL_LENGTH('dbo.IG_WINVDT', 'Incl_Rate')     IS NULL ALTER TABLE dbo.IG_WINVDT ADD Incl_Rate DECIMAL(11, 3) NULL;

IF COL_LENGTH('dbo.ig_woutpasshd', 'Driver_Name') IS NULL ALTER TABLE dbo.ig_woutpasshd ADD Driver_Name VARCHAR(50) NULL;
IF COL_LENGTH('dbo.ig_woutpasshd', 'PhoneNo')     IS NULL ALTER TABLE dbo.ig_woutpasshd ADD PhoneNo VARCHAR(15) NULL;
IF COL_LENGTH('dbo.ig_woutpasshd', 'WbNetWt')     IS NULL ALTER TABLE dbo.ig_woutpasshd ADD WbNetWt DECIMAL(12, 3) NULL;
IF COL_LENGTH('dbo.ig_woutpasshd', 'WBWtDiff')    IS NULL ALTER TABLE dbo.ig_woutpasshd ADD WBWtDiff DECIMAL(12, 3) NULL;

-- House Keeping > Parameter: TCS % for a buyer without PAN (blank = 5).
IF COL_LENGTH('dbo.ig_wparam', 'TcsPer_NoPan')    IS NULL ALTER TABLE dbo.ig_wparam ADD TcsPer_NoPan DECIMAL(5, 2) NULL;

-- When the web application printed the invoice: a printed invoice is cancelled, never deleted.
IF COL_LENGTH('dbo.IG_WINVHD', 'Printed_On')      IS NULL ALTER TABLE dbo.IG_WINVHD ADD Printed_On DATETIME NULL;

-- House Keeping > Parameter (blank = No / No / 1 per cent).
IF COL_LENGTH('dbo.ig_wparam', 'OthersCharge_Add_Tax') IS NULL ALTER TABLE dbo.ig_wparam ADD OthersCharge_Add_Tax CHAR(1) NULL;
IF COL_LENGTH('dbo.ig_wparam', 'ScrapStockCheck')      IS NULL ALTER TABLE dbo.ig_wparam ADD ScrapStockCheck CHAR(1) NULL;
IF COL_LENGTH('dbo.ig_wparam', 'WbTolerancePer')       IS NULL ALTER TABLE dbo.ig_wparam ADD WbTolerancePer DECIMAL(5, 2) NULL;

-- OutPass Vehicle No: 15 characters, as on the invoice.
IF EXISTS (SELECT 1 FROM sys.columns c INNER JOIN sys.types t ON t.user_type_id = c.user_type_id
           WHERE c.object_id = OBJECT_ID('dbo.ig_woutpasshd') AND c.name = 'Vehicle_no' AND t.name = 'varchar'
             AND c.max_length BETWEEN 1 AND 14)
    ALTER TABLE dbo.ig_woutpasshd ALTER COLUMN Vehicle_no VARCHAR(15) NULL;
GO
PRINT 'Transaction columns are present.';
GO

-- ============================================================
-- Transactions\Scrap Invoice\00_KSFN_SpinRiseScrapSales_Round.sql
-- ============================================================
PRINT 'Transactions/Scrap Invoice/00_KSFN_SpinRiseScrapSales_Round.sql';
GO
/*
    KSFN_SpinRiseScrapSales_Round
    Rounding of the invoice line values as ERP 7.4 does it (VB Round): a value exactly half way goes to
    the EVEN neighbour (212.5 -> 212, 127.5 -> 128). The JAT invoices of ERP 7.4 are stored this way;
    SQL ROUND (half goes up) would differ from them by 1 on such lines. For values of zero or more.

    Test:  SELECT dbo.KSFN_SpinRiseScrapSales_Round(212.5, 0), dbo.KSFN_SpinRiseScrapSales_Round(127.5, 0)  -- 212, 128

    Re-runnable: creates a stub only when the function is missing, then ALTERs it.
*/
IF OBJECT_ID('dbo.KSFN_SpinRiseScrapSales_Round', 'FN') IS NULL
    EXEC ('CREATE FUNCTION dbo.KSFN_SpinRiseScrapSales_Round () RETURNS INT AS BEGIN RETURN 0; END');
GO

ALTER FUNCTION dbo.KSFN_SpinRiseScrapSales_Round
(
    @Value    DECIMAL(19, 6),
    @Decimals INT
)
RETURNS DECIMAL(19, 6)
AS
BEGIN
    DECLARE @Scale DECIMAL(19, 6) = CASE @Decimals WHEN 0 THEN 1 WHEN 1 THEN 10 WHEN 2 THEN 100 WHEN 3 THEN 1000 ELSE 10000 END;
    DECLARE @Scaled DECIMAL(28, 6) = @Value * @Scale;
    DECLARE @Whole DECIMAL(28, 0) = FLOOR(@Scaled);

    IF @Scaled - @Whole = 0.5 AND @Whole % 2 = 0
        RETURN @Whole / @Scale;

    RETURN ROUND(@Value, @Decimals);
END
GO

-- ============================================================
-- Transactions\Scrap Invoice\00_KSFN_SpinRiseScrapSales_PrintedSerial.sql
-- ============================================================
PRINT 'Transactions/Scrap Invoice/00_KSFN_SpinRiseScrapSales_PrintedSerial.sql';
GO
/*
    KSFN_SpinRiseScrapSales_PrintedSerial
    The invoice serial as it is printed and registered on the e-invoice, e.g. SS/00051/25-26:
    invoice type / last 5 digits of the invoice number / financial year (April to March) of the
    invoice date. The same formula as the print procedure Ksp_Scrapsales_Invoice_gst.

    Test:  SELECT dbo.KSFN_SpinRiseScrapSales_PrintedSerial('SS', '25000051', '2026-02-23')   -- SS/00051/25-26

    Re-runnable: creates a stub only when the function is missing, then ALTERs it.
*/
IF OBJECT_ID('dbo.KSFN_SpinRiseScrapSales_PrintedSerial', 'FN') IS NULL
    EXEC ('CREATE FUNCTION dbo.KSFN_SpinRiseScrapSales_PrintedSerial () RETURNS INT AS BEGIN RETURN 0; END');
GO

ALTER FUNCTION dbo.KSFN_SpinRiseScrapSales_PrintedSerial
(
    @InvType VARCHAR(5),
    @InvNo   VARCHAR(10),
    @InvDate DATETIME
)
RETURNS VARCHAR(30)
AS
BEGIN
    DECLARE @Year INT = YEAR(DATEADD(MONTH, -3, @InvDate));
    RETURN RTRIM(@InvType) + '/' + RIGHT(RTRIM(@InvNo), 5) + '/'
         + RIGHT('0' + CAST(@Year % 100 AS VARCHAR(2)), 2) + '-' + RIGHT('0' + CAST((@Year + 1) % 100 AS VARCHAR(2)), 2);
END
GO

-- ============================================================
-- Transactions\Scrap Invoice\00_KSFN_SpinRiseScrapSales_TypeGstRate.sql
-- ============================================================
PRINT 'Transactions/Scrap Invoice/00_KSFN_SpinRiseScrapSales_TypeGstRate.sql';
GO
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

-- ============================================================
-- Transactions\Scrap Invoice\01_KSFN_SpinRiseScrapSales_InvoiceStatus.sql
-- ============================================================
PRINT 'Transactions/Scrap Invoice/01_KSFN_SpinRiseScrapSales_InvoiceStatus.sql';
GO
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

-- ============================================================
-- Transactions\Scrap Invoice\02_KSP_SpinRiseScrapSales_Invoice_Lookups.sql
-- ============================================================
PRINT 'Transactions/Scrap Invoice/02_KSP_SpinRiseScrapSales_Invoice_Lookups.sql';
GO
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

-- ============================================================
-- Transactions\Scrap Invoice\03_KSP_SpinRiseScrapSales_Invoice_Save.sql
-- ============================================================
PRINT 'Transactions/Scrap Invoice/03_KSP_SpinRiseScrapSales_Invoice_Save.sql';
GO
/*
    KSP_SpinRiseScrapSales_Invoice_Save
    Scrap Sales > Transactions > Scrap Invoice (ERP 7.4 ScrapInvoice.frm, ModuleMenu scinvoice).

    One procedure calculates and saves the invoice, so the figures on the screen and the saved ones
    can never differ:
        @Action = 'CALC'  calculate only (nothing is written; incomplete lines are allowed)
        @Action = 'ADD'   validate, number, save and post a new invoice
        @Action = 'EDIT'  validate, save and post an existing invoice (type, number and date are kept)

    Lines (@Lines):  <Lines><L S="1" Code="S00001" Qty="10.000" Rate="5.000" Others="0" GstId="G5"/>...</Lines>
                     S = the line's position; without it the order of the elements is used.

    Rules
      Rate         The Scrap Rate of the invoice month comes first: its GST ID, Tax Inclusive flag and
                   TCS % apply. The rate itself may be changed, as in ERP 7.4.
      GST ID       Must be effective on the invoice date (Tax master dates); the GST % is the Tax
                   master's. A Scrap Rate GST ID that is not effective on that date is not used: the
                   line then needs a GST ID, as it does for a scrap type without a rate.
      Type rate    A line's GST % must be the rate of the Invoice Type's output tax account; the line
                   says which Invoice Type bills its rate.
      Tax Incl.    Material Value = Qty x Rate x 100 / (100 + GST %); the rate without tax is stored.
      Packing      The header Packing Charges are shared over the lines by quantity.
      Taxable      Material Value, plus Packing Charges only when "Packing Charges Added for Tax" is Yes,
                   plus Others only when "Others Added for Tax" is Yes (default No, as ERP 7.4).
      GST          Place of supply = GST State of the Delivery Address. Same as the division: CGST +
                   SGST, otherwise IGST. "Tax Amount Includes TCS Amount" = Yes adds TCS on the
                   Material Value to the GST base (as ERP 7.4).
      TCS          Scrap Rate TCS %; a buyer without PAN gets the higher of twice that rate and the
                   Parameter rate (5 when blank).
                   Base = Material Value, plus tax and packing as the Parameter says.
      Rounding     Line values as ERP 7.4 (an exact half goes to the even number).
      Total        Rounded as the Parameter "Invoice Total" (0 = whole rupee, half goes down).
      Stock        With "Check Scrap Stock" Yes, a line may not exceed receipts + adjustments up to the
                   invoice date less all invoices that are not cancelled.
      Stored       An existing invoice whose customer, delivery address, packing charges and lines are
                   unchanged keeps its stored values: Modify never recalculates the tax of an issued invoice.
      Modify       Only an invoice of the current GST month; later changes go through a credit note.
                   (@Today replaces the server date in tests only; the application does not send it.)
      Numbering    IG_DOCCONTROL, year of the invoice date; unique in the number series of the year
                   and in date order. Typed numbers only when "Invoice No Editable" is Yes.
      Accounts     The database triggers post the sales voucher; this procedure then writes the
                   voucher lines from the Invoice Type accounts (customer; sales, GST, packing,
                   others, TCS, round off) and refuses the invoice if the voucher does not balance.
                   The GST % of a line must be the one of the Invoice Type's output tax account.

    Result sets: 1 totals (one row), 2 lines. A line's Problem says why it cannot be saved.

    Re-runnable: creates a stub only when the procedure is missing, then ALTERs it.
    Needs 00_Transaction_Add_Columns, KSFN_SpinRiseScrapSales_Round and KSFN_SpinRiseScrapSales_InvoiceStatus.
*/
SET ANSI_NULLS ON;
SET QUOTED_IDENTIFIER ON;
GO
IF OBJECT_ID('dbo.KSP_SpinRiseScrapSales_Invoice_Save', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_SpinRiseScrapSales_Invoice_Save AS RETURN 0;');
GO

ALTER PROCEDURE dbo.KSP_SpinRiseScrapSales_Invoice_Save
    @Action         VARCHAR(4),
    @DivCode        VARCHAR(2),
    @InvType        VARCHAR(10)   = NULL,
    @InvNo          VARCHAR(20)   = NULL,
    @InvDate        DATE          = NULL,
    @PartyCode      VARCHAR(20)   = NULL,
    @DelCode        VARCHAR(20)   = NULL,
    @AreaCode       VARCHAR(10)   = NULL,
    @PayMode        VARCHAR(5)    = NULL,
    @BankCode       VARCHAR(20)   = NULL,
    @CarrierCode    VARCHAR(10)   = NULL,
    @VehicleNo      VARCHAR(100)  = NULL,
    @LrNo           VARCHAR(100)  = NULL,
    @LrDate         DATE          = NULL,
    @DelDate        DATE          = NULL,
    @PoDate         DATE          = NULL,
    @PrepTime       VARCHAR(20)   = NULL,
    @RemTime        VARCHAR(20)   = NULL,
    @ConsAdd1       VARCHAR(100)  = NULL,
    @ConsAdd2       VARCHAR(100)  = NULL,
    @ConsAdd3       VARCHAR(100)  = NULL,
    @ConsAdd4       VARCHAR(100)  = NULL,
    @BagsDetails    VARCHAR(100)  = NULL,
    @Remarks        VARCHAR(200)  = NULL,
    @Rcm            VARCHAR(5)    = NULL,
    @ServiceInvoice VARCHAR(5)    = NULL,
    @PackCharge     DECIMAL(14, 2) = 0,
    @Lines          XML           = NULL,
    @UserId         VARCHAR(10)   = NULL,
    @Ip             VARCHAR(30)   = NULL,
    @Host           VARCHAR(30)   = NULL,
    @Today          DATE          = NULL
AS
BEGIN
    SET NOCOUNT ON;
    SET XACT_ABORT ON;      -- any error, also one met while compiling a statement, rolls the save back

    SET @Action         = UPPER(LTRIM(RTRIM(ISNULL(@Action, ''))));
    SET @InvType        = UPPER(LTRIM(RTRIM(ISNULL(@InvType, ''))));
    SET @InvNo          = UPPER(LTRIM(RTRIM(ISNULL(@InvNo, ''))));
    SET @PartyCode      = UPPER(LTRIM(RTRIM(ISNULL(@PartyCode, ''))));
    SET @DelCode        = UPPER(LTRIM(RTRIM(ISNULL(@DelCode, ''))));
    SET @AreaCode       = UPPER(LTRIM(RTRIM(ISNULL(@AreaCode, ''))));
    SET @PayMode        = UPPER(LTRIM(RTRIM(ISNULL(@PayMode, ''))));
    SET @BankCode       = NULLIF(UPPER(LTRIM(RTRIM(@BankCode))), '');
    SET @CarrierCode    = UPPER(LTRIM(RTRIM(ISNULL(@CarrierCode, ''))));
    SET @VehicleNo      = NULLIF(UPPER(LTRIM(RTRIM(@VehicleNo))), '');
    SET @LrNo           = NULLIF(UPPER(LTRIM(RTRIM(@LrNo))), '');
    SET @PrepTime       = NULLIF(LTRIM(RTRIM(@PrepTime)), '');
    SET @RemTime        = NULLIF(LTRIM(RTRIM(@RemTime)), '');
    SET @ConsAdd1       = NULLIF(UPPER(LTRIM(RTRIM(@ConsAdd1))), '');
    SET @ConsAdd2       = NULLIF(UPPER(LTRIM(RTRIM(@ConsAdd2))), '');
    SET @ConsAdd3       = NULLIF(UPPER(LTRIM(RTRIM(@ConsAdd3))), '');
    SET @ConsAdd4       = NULLIF(UPPER(LTRIM(RTRIM(@ConsAdd4))), '');
    SET @BagsDetails    = NULLIF(UPPER(LTRIM(RTRIM(@BagsDetails))), '');
    SET @Remarks        = ISNULL(UPPER(LTRIM(RTRIM(@Remarks))), '');
    SET @Rcm            = ISNULL(NULLIF(UPPER(LTRIM(RTRIM(@Rcm))), ''), 'N');
    SET @ServiceInvoice = ISNULL(NULLIF(UPPER(LTRIM(RTRIM(@ServiceInvoice))), ''), 'N');
    SET @PackCharge     = ISNULL(@PackCharge, 0);

    DECLARE @Save BIT = CASE WHEN @Action IN ('ADD', 'EDIT') THEN 1 ELSE 0 END;
    DECLARE @Msg NVARCHAR(500);

    IF @Action NOT IN ('CALC', 'ADD', 'EDIT') BEGIN RAISERROR('Invalid action.', 16, 1); RETURN; END;

    BEGIN TRY
    BEGIN TRANSACTION;

    -- One scrap invoice / outpass save of a division at a time: numbering and the checks stay true.
    IF @Save = 1
    BEGIN
        DECLARE @Lock INT, @Resource NVARCHAR(100) = N'SCRAPSALES_INVOICE_' + @DivCode;
        EXEC @Lock = sp_getapplock @Resource = @Resource, @LockMode = 'Exclusive', @LockOwner = 'Transaction', @LockTimeout = 20000;
        IF @Lock < 0 RAISERROR('Another user is saving now. Please try again.', 16, 1);
    END;

    -- ───────── Existing invoice (Modify, or a calculation for it) ─────────
    DECLARE @OldDate DATE, @OldCexNo VARCHAR(8), @OldCexType VARCHAR(2);

    IF @Action = 'EDIT'
    BEGIN
        SELECT @OldDate = INVDT, @OldCexNo = CEX_INV_NO, @OldCexType = CEX_INV_TYPE
        FROM dbo.IG_WINVHD WHERE DIVCODE = @DivCode AND INV_TYPE = @InvType AND INVONO = @InvNo;
        IF @OldDate IS NULL RAISERROR('Invoice not found.', 16, 1);

        DECLARE @Cancelled BIT, @Approved BIT, @Outpass BIT, @Irn BIT;
        SELECT @Cancelled = IsCancelled, @Approved = IsApproved, @Outpass = HasOutpass, @Irn = HasIrn
        FROM dbo.KSFN_SpinRiseScrapSales_InvoiceStatus(@DivCode, @InvType, @InvNo);
        IF @Cancelled = 1 RAISERROR('A cancelled invoice cannot be modified.', 16, 1);
        IF @Approved = 1  RAISERROR('The invoice is approved in Financial Accounting and cannot be modified.', 16, 1);
        IF @Outpass = 1   RAISERROR('An OutPass is made for this invoice. Delete the OutPass first.', 16, 1);
        IF @Irn = 1       RAISERROR('The invoice has an e-invoice reference (IRN) and cannot be modified.', 16, 1);
        IF DATEDIFF(MONTH, @OldDate, ISNULL(@Today, CAST(GETDATE() AS DATE))) <> 0
            RAISERROR('Only an invoice of the current GST month can be modified. Raise a credit note instead.', 16, 1);

        SET @InvDate = @OldDate;
    END;

    IF @InvDate IS NULL RAISERROR('Invoice Date is required.', 16, 1);

    -- ───────── Parameter ─────────
    DECLARE @InvNoEdit CHAR(1), @RoundValue INT, @RoundTax INT, @RoundCgst INT, @RoundSgst INT, @RoundIgst INT,
            @RoundTcs INT, @RoundTotal INT, @TaxAddTcs CHAR(1), @TaxInclTcs CHAR(1), @PackTax CHAR(1), @PackTcs CHAR(1),
            @TcsNoPan DECIMAL(5, 2), @EInvoice CHAR(1), @OthersTax CHAR(1), @StockCheck CHAR(1), @Found BIT = 0;

    SELECT @Found = 1,
           @InvNoEdit = ISNULL(InvNoEdit, 'N'),
           @RoundValue = ISNULL(Assvall_Roff, 0), @RoundTax = ISNULL(Tax_Roff, 2),
           @RoundCgst = ISNULL(Cgst_Roff, 2), @RoundSgst = ISNULL(Sgst_Roff, 2), @RoundIgst = ISNULL(Igst_Roff, 2),
           @RoundTcs = ISNULL(TCS_Roff, 0), @RoundTotal = ISNULL(InvTot_Roff, 0),
           @TaxAddTcs = ISNULL(tax_add_tcs_flg, 'N'), @TaxInclTcs = ISNULL(Tax_incl_Tcs_Amt, 'N'),
           @PackTax = ISNULL(PackCharge_Add_Tax, 'N'), @PackTcs = ISNULL(PackCharge_Add_Tcs, 'N'),
           @TcsNoPan = ISNULL(TcsPer_NoPan, 5), @EInvoice = ISNULL(EInvoice_Btn, 'N'),
           @OthersTax = ISNULL(OthersCharge_Add_Tax, 'N'), @StockCheck = ISNULL(ScrapStockCheck, 'N')
    FROM dbo.ig_wparam WHERE divcode = @DivCode;
    IF @Found = 0 RAISERROR('Please define the Parameter of this division (House Keeping).', 16, 1);

    -- ───────── Customer and place of supply ─────────
    DECLARE @PartyName VARCHAR(100), @SuppType CHAR(1), @Gstin VARCHAR(20), @CustState VARCHAR(2), @Pan VARCHAR(20),
            @CreditDays INT, @PartyActive BIT, @OrgType VARCHAR(10);

    SELECT @PartyName = RTRIM(f.slname),
           @SuppType = CASE WHEN UPPER(ISNULL(f.supptype, 'R')) = 'U' THEN 'U' ELSE 'R' END,
           @Gstin = NULLIF(RTRIM(f.gstinno), ''), @CustState = NULLIF(RTRIM(f.gststatecode), ''),
           @Pan = NULLIF(RTRIM(f.pan), ''), @CreditDays = f.crddays,
           @PartyActive = CASE WHEN ISNULL(f.isactive, 'Y') <> 'N' AND ISNULL(f.active, 'Y') <> 'N' THEN 1 ELSE 0 END,
           @OrgType = CAST(f.ORG_TYPE AS VARCHAR(10))
    FROM dbo.FA_SLMAS f
    WHERE f.slcode = @PartyCode
      AND EXISTS (SELECT 1 FROM dbo.MasterLen m
                  WHERE CHARINDEX(',' + LEFT(f.slcode, 2) + ',', ',' + REPLACE(ISNULL(m.PTYPE_SCRAP, ''), ' ', '') + ',') > 0);

    DECLARE @DivState VARCHAR(2), @SupplyState VARCHAR(2), @DelFound BIT = 0;
    SELECT TOP 1 @DivState = RIGHT('00' + LTRIM(RTRIM(GSTSTATECODE)), 2) FROM dbo.PP_DIVMAS WHERE DIVCODE = @DivCode;
    SELECT TOP 1 @DelFound = 1, @SupplyState = NULLIF(RTRIM(gststatecode), '')
    FROM dbo.ig_deladd WHERE slcode = @PartyCode AND delcode = @DelCode;

    DECLARE @Inter BIT = CASE WHEN RIGHT('00' + ISNULL(@SupplyState, ISNULL(@CustState, @DivState)), 2) = @DivState THEN 0 ELSE 1 END;

    -- ───────── Lines ─────────
    -- Text columns take the database's collation: tempdb may use another one (it does on JAT).
    CREATE TABLE #l (
        Sno INT IDENTITY(1, 1) PRIMARY KEY, Code VARCHAR(10) COLLATE DATABASE_DEFAULT, QtyText VARCHAR(40) COLLATE DATABASE_DEFAULT, RateText VARCHAR(40) COLLATE DATABASE_DEFAULT,
        OthersText VARCHAR(40) COLLATE DATABASE_DEFAULT, GstIdIn VARCHAR(10) COLLATE DATABASE_DEFAULT, Qty DECIMAL(13, 3), Rate DECIMAL(11, 3), Others DECIMAL(12, 2),
        Descr VARCHAR(50) COLLATE DATABASE_DEFAULT, Uom VARCHAR(10) COLLATE DATABASE_DEFAULT, Hsn VARCHAR(8) COLLATE DATABASE_DEFAULT, HasRate BIT, GstId VARCHAR(3) COLLATE DATABASE_DEFAULT, GstPer DECIMAL(5, 2),
        TaxIncl BIT, TcsPer DECIMAL(5, 2), StoredRate DECIMAL(11, 3), Material DECIMAL(19, 2), Pack DECIMAL(19, 2),
        Taxable DECIMAL(19, 2), GstBase DECIMAL(19, 2), CgstPer DECIMAL(5, 2), Cgst DECIMAL(19, 2), SgstPer DECIMAL(5, 2),
        Sgst DECIMAL(19, 2), IgstPer DECIMAL(5, 2), Igst DECIMAL(19, 2), Tax DECIMAL(19, 2), TcsBase DECIMAL(19, 2),
        Tcs DECIMAL(19, 2), Total DECIMAL(19, 2), Problem VARCHAR(250) COLLATE DATABASE_DEFAULT,
        RateGstOff VARCHAR(3) COLLATE DATABASE_DEFAULT);

    INSERT INTO #l (Code, QtyText, RateText, OthersText, GstIdIn)
    SELECT UPPER(LTRIM(RTRIM(ISNULL(n.value('@Code', 'VARCHAR(20)'), '')))),
           NULLIF(LTRIM(RTRIM(n.value('@Qty', 'VARCHAR(40)'))), ''),
           NULLIF(LTRIM(RTRIM(n.value('@Rate', 'VARCHAR(40)'))), ''),
           NULLIF(LTRIM(RTRIM(n.value('@Others', 'VARCHAR(40)'))), ''),
           NULLIF(UPPER(LTRIM(RTRIM(n.value('@GstId', 'VARCHAR(20)')))), '')
    FROM @Lines.nodes('/Lines/L') AS t(n)
    ORDER BY n.value('@S', 'INT');

    DECLARE @Count INT = (SELECT COUNT(*) FROM #l);
    IF @Count > 200 RAISERROR('An invoice can have 200 lines at most.', 16, 1);

    UPDATE #l SET
        Qty    = CASE WHEN TRY_CAST(QtyText AS DECIMAL(19, 4)) BETWEEN 0 AND 999999999.999 THEN CAST(QtyText AS DECIMAL(13, 3)) END,
        Rate   = CASE WHEN TRY_CAST(RateText AS DECIMAL(19, 4)) BETWEEN 0 AND 9999999.999 THEN CAST(RateText AS DECIMAL(11, 3)) END,
        Others = CASE WHEN OthersText IS NULL THEN 0
                      WHEN TRY_CAST(OthersText AS DECIMAL(19, 4)) BETWEEN 0 AND 9999999.99 THEN CAST(OthersText AS DECIMAL(12, 2)) END;

    DECLARE @YearMon INT = YEAR(@InvDate) * 100 + MONTH(@InvDate);

    UPDATE l SET
        Descr = LEFT(RTRIM(s.scrdesc), 50), Uom = RTRIM(s.uom), Hsn = NULLIF(RTRIM(s.HSN), ''),
        HasRate = CASE WHEN r.Found = 1 THEN 1 ELSE 0 END,
        GstId = COALESCE(re.TAX_CODE, l.GstIdIn),
        GstPer = x.ST_PER,
        TaxIncl = CASE WHEN r.tax_incl = 'Y' THEN 1 ELSE 0 END,
        TcsPer = CASE WHEN ISNULL(r.TCS_per, 0) > 0 AND @Pan IS NULL
                           THEN CASE WHEN 2 * r.TCS_per > @TcsNoPan THEN 2 * r.TCS_per ELSE @TcsNoPan END
                      ELSE ISNULL(r.TCS_per, 0) END,
        RateGstOff = CASE WHEN re.TAX_CODE IS NULL AND l.GstIdIn IS NULL THEN NULLIF(RTRIM(r.Gst_ID), '') END,
        Problem = CASE WHEN s.scrtyp IS NULL THEN 'Select a Scrap Type.' END
    FROM #l l
    LEFT JOIN dbo.ig_scraptype s ON s.divcode = @DivCode AND s.scrtyp = l.Code
    OUTER APPLY (SELECT TOP 1 1 AS Found, y.Gst_ID, y.st_per, y.tax_incl, y.TCS_per
                 FROM dbo.ig_scraprate y
                 WHERE y.divcode = @DivCode AND y.scrtyp = l.Code AND @YearMon BETWEEN y.from_yearmon AND y.to_yearmon
                 ORDER BY y.from_yearmon DESC, y.to_yearmon) r
    -- The Scrap Rate's GST ID, only when that tax is effective on the invoice date.
    OUTER APPLY (SELECT TOP 1 t.TAX_CODE FROM dbo.ig_tax t
                 WHERE t.TAX_CODE = NULLIF(RTRIM(r.Gst_ID), '')
                   AND ISNULL(t.TAXSTATUS, 'N') = 'Y' AND (t.efffromdt IS NULL OR t.efffromdt < DATEADD(DAY, 1, CAST(@InvDate AS DATETIME)))
                   AND (t.efftodate IS NULL OR t.efftodate >= CAST(@InvDate AS DATETIME))) re
    LEFT JOIN dbo.ig_tax x ON x.TAX_CODE = COALESCE(re.TAX_CODE, l.GstIdIn);

    UPDATE l SET Problem = COALESCE(l.Problem,
        CASE WHEN l.Hsn IS NULL THEN 'The Scrap Type has no HSN Code.'
             WHEN l.Qty IS NULL OR l.Qty <= 0 THEN 'Enter a Quantity greater than zero (up to 3 decimals).'
             WHEN l.Rate IS NULL OR l.Rate <= 0 THEN 'Enter a Rate greater than zero (up to 3 decimals).'
             WHEN l.Others IS NULL THEN 'Others cannot be negative.'
             WHEN l.GstId IS NULL AND l.RateGstOff IS NOT NULL
                  THEN CONCAT('GST ID ', l.RateGstOff, ' of the Scrap Rate is not effective on the invoice date. Select a GST ID.')
             WHEN l.GstId IS NULL THEN 'Select a GST ID.'
             WHEN NOT EXISTS (SELECT 1 FROM dbo.ig_tax x WHERE x.TAX_CODE = l.GstId
                              AND ISNULL(x.TAXSTATUS, 'N') = 'Y' AND (x.efffromdt IS NULL OR x.efffromdt < DATEADD(DAY, 1, CAST(@InvDate AS DATETIME)))
                              AND (x.efftodate IS NULL OR x.efftodate >= CAST(@InvDate AS DATETIME)))
                  THEN CONCAT('GST ID ', l.GstId, ' is not effective on the invoice date. Select another GST ID.')
        END)
    FROM #l l;

    -- Too large to store: refused before the arithmetic.
    IF EXISTS (SELECT 1 FROM #l WHERE CAST(ISNULL(Qty, 0) AS FLOAT) * CAST(ISNULL(Rate, 0) AS FLOAT) > 99999999)
        RAISERROR('The invoice amount is too large.', 16, 1);

    UPDATE #l SET Qty = ISNULL(Qty, 0), Rate = ISNULL(Rate, 0), Others = ISNULL(Others, 0),
                  GstPer = ISNULL(GstPer, 0), TaxIncl = ISNULL(TaxIncl, 0), TcsPer = ISNULL(TcsPer, 0), HasRate = ISNULL(HasRate, 0);

    UPDATE #l SET
        Material   = dbo.KSFN_SpinRiseScrapSales_Round(CASE WHEN TaxIncl = 1 THEN CAST(Qty * Rate AS DECIMAL(19, 6)) * 100 / (100 + GstPer)
                                ELSE CAST(Qty * Rate AS DECIMAL(19, 6)) END, @RoundValue),
        StoredRate = CASE WHEN TaxIncl = 1 THEN ROUND(CAST(Rate AS DECIMAL(19, 6)) * 100 / (100 + GstPer), 3) ELSE Rate END;

    -- Packing Charges shared by quantity; the last line takes the remainder.
    DECLARE @TotalQty DECIMAL(19, 3) = (SELECT ISNULL(SUM(Qty), 0) FROM #l), @LastSno INT = (SELECT MAX(Sno) FROM #l WHERE Qty > 0);
    UPDATE #l SET Pack = CASE WHEN @PackCharge > 0 AND @TotalQty > 0 THEN dbo.KSFN_SpinRiseScrapSales_Round(@PackCharge * Qty / @TotalQty, 2) ELSE 0 END;
    UPDATE #l SET Pack = Pack + (@PackCharge - (SELECT SUM(Pack) FROM #l)) WHERE Sno = @LastSno AND @PackCharge > 0;

    UPDATE #l SET Taxable = Material + CASE WHEN @PackTax = 'Y' THEN Pack ELSE 0 END
                                     + CASE WHEN @OthersTax = 'Y' THEN Others ELSE 0 END;
    UPDATE #l SET GstBase = Taxable + CASE WHEN @TaxInclTcs = 'Y' THEN dbo.KSFN_SpinRiseScrapSales_Round(Material * TcsPer / 100, @RoundTcs) ELSE 0 END;
    UPDATE #l SET
        CgstPer = CASE WHEN @Inter = 0 THEN GstPer / 2 ELSE 0 END,
        SgstPer = CASE WHEN @Inter = 0 THEN GstPer / 2 ELSE 0 END,
        IgstPer = CASE WHEN @Inter = 1 THEN GstPer ELSE 0 END;
    UPDATE #l SET
        Cgst = dbo.KSFN_SpinRiseScrapSales_Round(GstBase * CgstPer / 100, @RoundCgst),
        Sgst = dbo.KSFN_SpinRiseScrapSales_Round(GstBase * SgstPer / 100, @RoundSgst),
        Igst = dbo.KSFN_SpinRiseScrapSales_Round(GstBase * IgstPer / 100, @RoundIgst);
    UPDATE #l SET Tax = dbo.KSFN_SpinRiseScrapSales_Round(Cgst + Sgst + Igst, @RoundTax);
    UPDATE #l SET TcsBase = Material + CASE WHEN @TaxAddTcs = 'Y' THEN Tax ELSE 0 END + CASE WHEN @PackTcs = 'Y' THEN Pack ELSE 0 END;
    UPDATE #l SET Tcs = dbo.KSFN_SpinRiseScrapSales_Round(TcsBase * TcsPer / 100, @RoundTcs);
    UPDATE #l SET Total = Material + Pack + Tax + Others + Tcs;

    -- The Invoice Type bills one GST rate: said on the line, with the type that bills this rate.
    DECLARE @TypeRate DECIMAL(5, 2) = dbo.KSFN_SpinRiseScrapSales_TypeGstRate(@DivCode, @InvType, @Inter);
    IF @TypeRate IS NOT NULL
        UPDATE l SET Problem = CONCAT('GST ', CAST(l.GstPer AS FLOAT), '% cannot be billed under Invoice Type ', @InvType,
                                      ' (', CAST(@TypeRate AS FLOAT), '%). ',
                                      ISNULL('Use Invoice Type ' + STUFF((
                                              SELECT ' or ' + RTRIM(t.INV_TYPE) FROM dbo.IG_INVTYPE t
                                              WHERE t.DIVCODE = @DivCode
                                                AND (t.[DESCRIPTION] LIKE '%SCRAP%' OR t.[DESCRIPTION] LIKE '%SPARES%'
                                                     OR t.[DESCRIPTION] LIKE '%SERVICE%' OR t.[DESCRIPTION] LIKE '%SECONDARY%')
                                                AND dbo.KSFN_SpinRiseScrapSales_TypeGstRate(@DivCode, t.INV_TYPE, @Inter) = l.GstPer
                                              ORDER BY t.INV_TYPE FOR XML PATH('')), 1, 4, '') + '.',
                                             'No Invoice Type bills this rate here: check the tax accounts in Setup > Invoice Type.'))
        FROM #l l
        WHERE l.Problem IS NULL AND l.GstPer <> 0 AND l.GstPer <> @TypeRate;

    -- Stock of the scrap type (Parameter "Check Scrap Stock").
    IF @StockCheck = 'Y'
        UPDATE l SET Problem = CONCAT('Quantity exceeds the available stock of the Scrap Type: ',
                                      CAST(k.Available AS DECIMAL(19, 3)), ' ', ISNULL(l.Uom, ''), '.')
        FROM #l l
        CROSS APPLY (SELECT
              ISNULL((SELECT SUM(r.Qty) FROM dbo.IG_WRECDT r WHERE r.divcode = @DivCode AND r.scrtyp = l.Code
                      AND r.recptdt < DATEADD(DAY, 1, CAST(@InvDate AS DATETIME))), 0)
            + ISNULL((SELECT SUM(a.qty) FROM dbo.ig_wadustment a WHERE a.divcode = @DivCode AND a.Scrap = l.Code
                      AND a.[date] < DATEADD(DAY, 1, CAST(@InvDate AS DATETIME))), 0)
            - ISNULL((SELECT SUM(d.QTY) FROM dbo.IG_WINVDT d
                      INNER JOIN dbo.IG_WINVHD h ON h.DIVCODE = d.DIVCODE AND h.INV_TYPE = d.INV_TYPE AND h.INVONO = d.INVONO
                      WHERE d.DIVCODE = @DivCode AND d.PROD_CODE = l.Code AND ISNULL(h.cancelled, 'N') <> 'Y'
                        AND NOT (h.INV_TYPE = @InvType AND h.INVONO = @InvNo)), 0) AS Available) k
        WHERE l.Problem IS NULL AND (SELECT SUM(x.Qty) FROM #l x WHERE x.Code = l.Code) > k.Available;

    -- E-invoice: the portal accepts a rounding difference of 1 rupee on a line.
    IF @EInvoice = 'Y' AND @SuppType = 'R'
        UPDATE #l SET Problem = 'The rounded value differs from Quantity x Rate by more than 1 rupee (e-invoice limit).'
        WHERE Problem IS NULL
          AND (ABS(ROUND(Qty * StoredRate, 2) - Material) > 1
               OR ABS(Cgst - ROUND(GstBase * CgstPer / 100, 2)) > 1
               OR ABS(Sgst - ROUND(GstBase * SgstPer / 100, 2)) > 1
               OR ABS(Igst - ROUND(GstBase * IgstPer / 100, 2)) > 1);

    -- ───────── Totals ─────────
    DECLARE @Material DECIMAL(19, 2), @Taxable DECIMAL(19, 2), @CgstT DECIMAL(19, 2), @SgstT DECIMAL(19, 2), @IgstT DECIMAL(19, 2),
            @TaxT DECIMAL(19, 2), @TcsT DECIMAL(19, 2), @OthersT DECIMAL(19, 2), @TcsBaseT DECIMAL(19, 2), @TcsPerT DECIMAL(5, 2),
            @Raw DECIMAL(19, 2), @Total DECIMAL(19, 2), @RoundOff DECIMAL(19, 2);

    SELECT @Material = ROUND(ISNULL(SUM(Material), 0), @RoundValue), @Taxable = ISNULL(SUM(Taxable), 0),
           @CgstT = ROUND(ISNULL(SUM(Cgst), 0), @RoundTax), @SgstT = ROUND(ISNULL(SUM(Sgst), 0), @RoundTax),
           @IgstT = ROUND(ISNULL(SUM(Igst), 0), @RoundTax), @TaxT = ROUND(ISNULL(SUM(Tax), 0), @RoundTax),
           @TcsT = ROUND(ISNULL(SUM(Tcs), 0), @RoundTcs), @OthersT = ISNULL(SUM(Others), 0),
           @TcsBaseT = ISNULL(SUM(CASE WHEN TcsPer > 0 THEN TcsBase ELSE 0 END), 0), @TcsPerT = ISNULL(MAX(TcsPer), 0)
    FROM #l;

    SET @Raw = @Material + @TaxT + @TcsT + @OthersT + @PackCharge;
    SET @Total = CASE WHEN @RoundTotal = 0 THEN CASE WHEN @Raw - FLOOR(@Raw) <= 0.5 THEN FLOOR(@Raw) ELSE CEILING(@Raw) END
                      ELSE ROUND(@Raw, @RoundTotal) END;
    SET @RoundOff = @Total - @Raw;

    -- ───────── An unchanged invoice keeps what was issued ─────────
    DECLARE @Keep BIT = 0;
    IF @Action <> 'ADD'
       AND EXISTS (SELECT 1 FROM dbo.IG_WINVHD h WHERE h.DIVCODE = @DivCode AND h.INV_TYPE = @InvType AND h.INVONO = @InvNo
                   AND h.PARTY_CODE = @PartyCode AND ISNULL(h.PACK_CHRG, 0) = @PackCharge
                   AND ISNULL(NULLIF(RTRIM(h.Del_Code), ''), @DelCode) = @DelCode)
    BEGIN
        -- The stored lines in their order, to be matched with the lines of the screen.
        SELECT IDENTITY(INT, 1, 1) AS Pos, d.PROD_CODE, d.QTY, ISNULL(d.Incl_Rate, d.RATE) AS EnteredRate, d.RATE,
               ISNULL(d.others, 0) AS others, NULLIF(RTRIM(d.GST_ID), '') AS GST_ID, d.Incl_Rate,
               ISNULL(d.CGSTPER, 0) AS CGSTPER, ISNULL(d.CGSTAMT, 0) AS CGSTAMT, ISNULL(d.SGSTPER, 0) AS SGSTPER,
               ISNULL(d.SGSTAMT, 0) AS SGSTAMT, ISNULL(d.IGSTPER, 0) AS IGSTPER, ISNULL(d.IGSTAMT, 0) AS IGSTAMT,
               ISNULL(d.TCS_PER, 0) AS TCS_PER, ISNULL(d.TCS_AMT, 0) AS TCS_AMT, ISNULL(d.AMOUNT, 0) AS AMOUNT,
               ISNULL(d.packchrg_amt, 0) AS packchrg_amt, ISNULL(d.TOTALAMT, 0) AS TOTALAMT,
               ISNULL(d.TaxableValue, ISNULL(d.AMOUNT, 0) + ISNULL(d.CESS_AMT, 0)
                      + CASE WHEN @PackTax = 'Y' THEN ISNULL(d.packchrg_amt, 0) ELSE 0 END) AS TaxableValue
        INTO #old
        FROM dbo.IG_WINVDT d
        WHERE d.DIVCODE = @DivCode AND d.INV_TYPE = @InvType AND d.INVONO = @InvNo
        ORDER BY d.INVSNO, d.PROD_CODE;

        IF (SELECT COUNT(*) FROM #old) = @Count
           AND NOT EXISTS (SELECT 1 FROM #l l LEFT JOIN #old o ON o.Pos = l.Sno
                           WHERE o.Pos IS NULL OR o.PROD_CODE <> l.Code OR o.QTY <> l.Qty OR o.EnteredRate <> l.Rate
                              OR o.others <> l.Others
                              OR (l.GstIdIn IS NOT NULL AND ISNULL(o.GST_ID, '') <> l.GstIdIn
                                  AND (o.GST_ID IS NOT NULL OR ISNULL((SELECT t.ST_PER FROM dbo.ig_tax t WHERE t.TAX_CODE = l.GstIdIn), -1)
                                       <> o.CGSTPER + o.SGSTPER + o.IGSTPER)))
        BEGIN
            SET @Keep = 1;

            UPDATE l SET
                GstId = COALESCE(o.GST_ID, l.GstIdIn, l.GstId), GstPer = o.CGSTPER + o.SGSTPER + o.IGSTPER,
                TaxIncl = CASE WHEN o.Incl_Rate IS NULL THEN 0 ELSE 1 END, StoredRate = o.RATE,
                Material = o.AMOUNT, Pack = o.packchrg_amt, Taxable = o.TaxableValue,
                CgstPer = o.CGSTPER, Cgst = o.CGSTAMT, SgstPer = o.SGSTPER, Sgst = o.SGSTAMT,
                IgstPer = o.IGSTPER, Igst = o.IGSTAMT, Tax = o.CGSTAMT + o.SGSTAMT + o.IGSTAMT,
                TcsPer = o.TCS_PER, Tcs = o.TCS_AMT, Total = o.TOTALAMT, Problem = NULL
            FROM #l l INNER JOIN #old o ON o.Pos = l.Sno;

            SELECT @Material = ISNULL(MATL_VALUE, 0), @CgstT = ISNULL(CGSTAMT, 0), @SgstT = ISNULL(SGSTAMT, 0),
                   @IgstT = ISNULL(IGSTAMT, 0), @TaxT = ISNULL(TAX, 0), @TcsT = ISNULL(TCS_AMT, 0),
                   @OthersT = ISNULL(others, 0), @RoundOff = ISNULL(roundoff, 0), @Total = ISNULL(TOTALAMT, 0),
                   @TcsPerT = ISNULL(tcs_Per, 0), @TcsBaseT = ISNULL(TCSAssValue, 0),
                   @Taxable = ISNULL(TaxableValue, (SELECT SUM(TaxableValue) FROM #old))
            FROM dbo.IG_WINVHD WHERE DIVCODE = @DivCode AND INV_TYPE = @InvType AND INVONO = @InvNo;
        END;
    END;

    -- ───────── Save ─────────
    IF @Save = 1
    BEGIN
        -- Header
        DECLARE @TypeFound BIT = 0, @FaTransfer CHAR(1), @Tc INT, @SaleL VARCHAR(7), @SaleIs VARCHAR(7), @CgstAc VARCHAR(7),
                @SgstAc VARCHAR(7), @IgstAc VARCHAR(7), @TcsAc VARCHAR(7), @PackAc VARCHAR(7), @OthersAc VARCHAR(7), @RoundAc VARCHAR(7);
        SELECT @TypeFound = 1, @FaTransfer = ISNULL(FA_TRANSFER, 'N'), @Tc = tc_code,
               @SaleL = NULLIF(RTRIM(SALE_AC_L), ''), @SaleIs = NULLIF(RTRIM(SALE_AC_IS), ''),
               @CgstAc = NULLIF(RTRIM(CGST_AC), ''), @SgstAc = NULLIF(RTRIM(SGST_AC), ''), @IgstAc = NULLIF(RTRIM(IGST_AC), ''),
               @TcsAc = NULLIF(RTRIM(tcs_AC), ''), @PackAc = NULLIF(RTRIM(Packing_Charges_AC), ''),
               @OthersAc = NULLIF(RTRIM(OTHERS_AC), ''), @RoundAc = NULLIF(RTRIM(RNDOFF_AC), '')
        FROM dbo.IG_INVTYPE
        WHERE DIVCODE = @DivCode AND INV_TYPE = @InvType
          AND ([DESCRIPTION] LIKE '%SCRAP%' OR [DESCRIPTION] LIKE '%SPARES%' OR [DESCRIPTION] LIKE '%SERVICE%' OR [DESCRIPTION] LIKE '%SECONDARY%');

        IF @InvType = ''               RAISERROR('Invoice Type is required.', 16, 1);
        IF @TypeFound = 0              RAISERROR('Invalid Invoice Type.', 16, 1);
        IF @PartyCode = ''             RAISERROR('Customer is required.', 16, 1);
        IF @PartyName IS NULL          RAISERROR('Invalid Customer. Select a scrap customer.', 16, 1);
        IF @PartyActive = 0 AND (@Action = 'ADD' OR NOT EXISTS (SELECT 1 FROM dbo.IG_WINVHD WHERE DIVCODE = @DivCode
                 AND INV_TYPE = @InvType AND INVONO = @InvNo AND PARTY_CODE = @PartyCode))
                                       RAISERROR('The Customer is inactive.', 16, 1);
        IF @CustState IS NULL          RAISERROR('The Customer has no GST State ID. Update the Customer master.', 16, 1);
        IF @SuppType = 'R' AND @Gstin IS NULL
                                       RAISERROR('The Registered Customer has no GST Number. Update the Customer master.', 16, 1);
        IF @DelCode = ''               RAISERROR('Delivery Address is required.', 16, 1);
        IF @DelFound = 0               RAISERROR('Invalid Delivery Address for this Customer.', 16, 1);
        IF @SupplyState IS NULL        RAISERROR('The Delivery Address has no GST State. Update it in Setup > Delivery Address.', 16, 1);
        IF @DivState IS NULL           RAISERROR('The division has no GST State ID.', 16, 1);
        IF @AreaCode = ''              RAISERROR('Despatch To is required.', 16, 1);
        IF NOT EXISTS (SELECT 1 FROM dbo.ig_area WHERE AREA_CODE = @AreaCode)
                                       RAISERROR('Invalid Despatch To.', 16, 1);
        IF @PayMode NOT IN ('D', 'A', 'P') RAISERROR('Payment Mode is required.', 16, 1);
        IF @BankCode IS NOT NULL AND NOT EXISTS (SELECT 1 FROM dbo.IG_BANK WHERE BANK_CODE = @BankCode)
                                       RAISERROR('Invalid Bank.', 16, 1);
        IF @CarrierCode = ''           RAISERROR('Carrier is required.', 16, 1);
        IF NOT EXISTS (SELECT 1 FROM dbo.ig_carrier WHERE CARRIER_CODE = @CarrierCode)
                                       RAISERROR('Invalid Carrier.', 16, 1);
        IF LEN(ISNULL(@VehicleNo, '')) > 15 RAISERROR('Vehicle No cannot exceed 15 characters.', 16, 1);
        IF LEN(ISNULL(@LrNo, '')) > 20      RAISERROR('LR No cannot exceed 20 characters.', 16, 1);
        IF LEN(ISNULL(@ConsAdd1, '')) > 30 OR LEN(ISNULL(@ConsAdd2, '')) > 30 OR LEN(ISNULL(@ConsAdd3, '')) > 30 OR LEN(ISNULL(@ConsAdd4, '')) > 30
                                       RAISERROR('Consignee Address lines cannot exceed 30 characters.', 16, 1);
        IF LEN(ISNULL(@BagsDetails, '')) > 25 RAISERROR('Bags Details cannot exceed 25 characters.', 16, 1);
        IF LEN(@Remarks) > 50          RAISERROR('Remarks cannot exceed 50 characters.', 16, 1);
        IF LEN(ISNULL(@PrepTime, '')) > 8 OR LEN(ISNULL(@RemTime, '')) > 8 RAISERROR('Invalid time.', 16, 1);
        IF @Rcm NOT IN ('Y', 'N')      RAISERROR('Reverse Charge must be Yes or No.', 16, 1);
        IF @ServiceInvoice NOT IN ('Y', 'N') RAISERROR('Service Invoice must be Yes or No.', 16, 1);
        IF @PackCharge < 0 OR @PackCharge > 9999999.99 RAISERROR('Invalid Packing Charges.', 16, 1);
        IF @LrDate IS NOT NULL AND @LrDate < @InvDate RAISERROR('LR Date cannot be before the Invoice Date.', 16, 1);
        IF @DelDate IS NOT NULL AND @DelDate < @InvDate RAISERROR('Delivery Date cannot be before the Invoice Date.', 16, 1);
        IF @PoDate IS NOT NULL AND @PoDate > @InvDate RAISERROR('PO Date cannot be after the Invoice Date.', 16, 1);
        IF @Action = 'ADD' AND @InvDate > CAST(GETDATE() AS DATE) RAISERROR('Invoice Date cannot be later than today.', 16, 1);

        DECLARE @Year VARCHAR(2), @YearFrom DATE, @YearTo DATE;
        SELECT TOP 1 @Year = YEAR_CODE, @YearFrom = START_DATE, @YearTo = END_DATE
        FROM dbo.IG_TRANYEAR WHERE DIVCODE = @DivCode AND @InvDate BETWEEN START_DATE AND END_DATE;
        IF @Year IS NULL               RAISERROR('Please define the Year Number for this Processing Date.', 16, 1);

        IF @Count = 0                  RAISERROR('Enter at least one Scrap line.', 16, 1);
        DECLARE @BadSno INT, @Bad VARCHAR(250);
        SELECT TOP 1 @BadSno = Sno, @Bad = Problem FROM #l WHERE Problem IS NOT NULL ORDER BY Sno;
        IF @Bad IS NOT NULL
        BEGIN
            SET @Msg = REPLACE(CONCAT('Line ', @BadSno, ': ', @Bad), '%', '%%');   -- "%" is not a format mark here
            RAISERROR(@Msg, 16, 1);
        END;
        IF @Total <= 0                 RAISERROR('The Invoice Amount must be greater than zero.', 16, 1);
        IF @Total > 99999999.99        RAISERROR('The invoice amount is too large.', 16, 1);

        -- Number
        DECLARE @Group INT, @CexGroup INT, @DivGrp VARCHAR(2), @DocFound BIT = 0;
        SELECT @DocFound = 1, @Group = ISNULL(DocNoGrp, 0), @CexGroup = ISNULL(CexNoGrp, 0), @DivGrp = ISNULL(DIVGRP, '')
        FROM dbo.ig_doccontrol WHERE DIVCODE = @DivCode AND YEAR_NO = @Year AND DOC_TYPE = 'I' AND DOC_REF = @InvType;
        IF @DocFound = 0
        BEGIN SET @Msg = CONCAT('Invoice numbering of Invoice Type ', @InvType, ' is not set up for year ', @Year, '.'); RAISERROR(@Msg, 16, 1); END;

        -- The invoice types that share the number series.
        DECLARE @Series TABLE (InvType VARCHAR(2) COLLATE DATABASE_DEFAULT PRIMARY KEY);
        INSERT INTO @Series (InvType)
        SELECT DISTINCT DOC_REF FROM dbo.ig_doccontrol
        WHERE DIVCODE = @DivCode AND YEAR_NO = @Year AND DOC_TYPE = 'I'
          AND (DOC_REF = @InvType OR (@Group <> 0 AND DocNoGrp = @Group AND ISNULL(DIVGRP, '') = @DivGrp));

        DECLARE @Seq INT, @CexNo VARCHAR(8) = @OldCexNo, @CexType VARCHAR(2) = ISNULL(@OldCexType, @InvType), @CexSeq INT;

        IF @Action = 'ADD'
        BEGIN
            IF @InvNoEdit = 'Y' AND @InvNo <> ''
            BEGIN
                IF LEN(@InvNo) <> 8 OR @InvNo LIKE '%[^0-9]%' OR LEFT(@InvNo, 2) <> @Year OR RIGHT(@InvNo, 6) = '000000'
                BEGIN SET @Msg = CONCAT('Invoice No must be 8 digits starting with the year ', @Year, '.'); RAISERROR(@Msg, 16, 1); END;
            END
            ELSE
            BEGIN
                SELECT @Seq = CAST(ISNULL(MAX(LAST_NO), 0) AS INT) + 1
                FROM dbo.ig_doccontrol
                WHERE DIVCODE = @DivCode AND YEAR_NO = @Year AND DOC_TYPE = 'I' AND DOC_REF IN (SELECT InvType FROM @Series);
                IF @Seq > 999999 RAISERROR('No Invoice No is left in this series.', 16, 1);
                SET @InvNo = @Year + RIGHT('000000' + CAST(@Seq AS VARCHAR(6)), 6);
            END;
            SET @Seq = CAST(RIGHT(@InvNo, 6) AS INT);

            DECLARE @Used VARCHAR(2);
            SELECT TOP 1 @Used = INV_TYPE FROM dbo.IG_WINVHD
            WHERE DIVCODE = @DivCode AND INVONO = @InvNo AND INV_TYPE IN (SELECT InvType FROM @Series);
            IF @Used IS NOT NULL
            BEGIN SET @Msg = CONCAT('Invoice No ', @InvNo, ' already exists (', @Used, ').'); RAISERROR(@Msg, 16, 1); END;

            -- Numbers follow the dates within the series of the year.
            DECLARE @Order VARCHAR(8), @OrderDate DATETIME;
            SELECT TOP 1 @Order = INVONO, @OrderDate = INVDT FROM dbo.IG_WINVHD
            WHERE DIVCODE = @DivCode AND INV_TYPE IN (SELECT InvType FROM @Series) AND INVDT BETWEEN @YearFrom AND @YearTo
              AND ((INVDT < @InvDate AND INVONO > @InvNo) OR (INVDT > @InvDate AND INVONO < @InvNo))
            ORDER BY INVDT DESC, INVONO DESC;
            IF @Order IS NOT NULL
            BEGIN
                SET @Msg = CONCAT('Invoice numbers must follow the dates: Invoice ', @Order, ' is dated ',
                                  CONVERT(VARCHAR(11), @OrderDate, 106), '.');
                RAISERROR(@Msg, 16, 1);
            END;

            -- Second (excise) number, as ERP 7.4.
            IF @CexGroup = 0 SET @CexNo = @InvNo;
            ELSE
            BEGIN
                SELECT @CexSeq = CAST(ISNULL(MAX(Cex_LastNo), 0) AS INT) + 1
                FROM dbo.ig_doccontrol WHERE DIVCODE = @DivCode AND YEAR_NO = @Year AND DOC_TYPE = 'I'
                  AND CexNoGrp = @CexGroup AND ISNULL(DIVGRP, '') = @DivGrp;
                SET @CexNo = @Year + RIGHT('000000' + CAST(@CexSeq AS VARCHAR(6)), 6);
            END;
            SET @CexType = @InvType;
        END;

        SET @Seq = CAST(RIGHT(@InvNo, 6) AS INT);

        -- ───────── Accounts needed for the posting ─────────
        DECLARE @Post BIT = 0, @SaleAc VARCHAR(7) = CASE WHEN @Inter = 1 THEN @SaleIs ELSE @SaleL END;
        IF EXISTS (SELECT 1 FROM dbo.fa_param WHERE ISNULL(salapp, 'N') = 'Y')
           AND EXISTS (SELECT 1 FROM dbo.ig_param WHERE divcode = @DivCode AND fa_link = 'Y') AND @FaTransfer = 'Y'
            SET @Post = 1;

        IF @Post = 1
        BEGIN
            DECLARE @Missing VARCHAR(40) =
                CASE WHEN @Tc IS NULL THEN 'transaction code'
                     WHEN @SaleAc IS NULL THEN 'Sales A/c'
                     WHEN @CgstT <> 0 AND @CgstAc IS NULL THEN 'CGST A/c'
                     WHEN @SgstT <> 0 AND @SgstAc IS NULL THEN 'SGST A/c'
                     WHEN @IgstT <> 0 AND @IgstAc IS NULL THEN 'IGST A/c'
                     WHEN @TcsT <> 0 AND @TcsAc IS NULL THEN 'TCS A/c'
                     WHEN @PackCharge <> 0 AND @PackAc IS NULL THEN 'Packing Charges A/c'
                     WHEN @OthersT <> 0 AND @OthersAc IS NULL THEN 'Others A/c'
                     WHEN @RoundOff <> 0 AND @RoundAc IS NULL THEN 'Round Off A/c'
                END;
            IF @Missing IS NOT NULL
            BEGIN SET @Msg = CONCAT('The ', @Missing, ' is not defined for Invoice Type ', @InvType, ' (Setup > Invoice Type).'); RAISERROR(@Msg, 16, 1); END;

            -- An output tax account is for one rate (its name says which, e.g. "OUTPUT CGST @ 2.5%").
            DECLARE @TaxAc VARCHAR(7) = CASE WHEN @Inter = 1 THEN @IgstAc ELSE @CgstAc END, @TaxHead VARCHAR(100), @AcPer DECIMAL(5, 2);
            SELECT @TaxHead = RTRIM(glhead) FROM dbo.FA_GLMAS WHERE glcode = @TaxAc;
            IF CHARINDEX('@', @TaxHead) > 0
                SET @AcPer = TRY_CAST(LTRIM(RTRIM(REPLACE(SUBSTRING(@TaxHead, CHARINDEX('@', @TaxHead) + 1, 20), '%', ''))) AS DECIMAL(5, 2));
            IF @AcPer IS NOT NULL AND @Keep = 0
            BEGIN
                DECLARE @OtherSno INT, @OtherPer DECIMAL(5, 2);
                SELECT TOP 1 @OtherSno = Sno, @OtherPer = GstPer FROM #l
                WHERE GstPer <> 0 AND CASE WHEN @Inter = 1 THEN IgstPer ELSE CgstPer END <> @AcPer ORDER BY Sno;
                IF @OtherSno IS NOT NULL
                BEGIN
                    SET @Msg = CONCAT('Line ', @OtherSno, ': GST ', CAST(@OtherPer AS FLOAT), '% cannot be billed under Invoice Type ', @InvType,
                                      ', which posts its tax to "', @TaxHead, '". Use the Invoice Type of that GST rate.');
                    SET @Msg = REPLACE(@Msg, '%', '%%');   -- "%" is not a format mark here
                    RAISERROR(@Msg, 16, 1);
                END;
            END;

            IF @TcsT <> 0 AND NOT EXISTS (SELECT 1 FROM dbo.fa_tds_gl WHERE CAST(ORG_TYPE AS VARCHAR(10)) = @OrgType)
                RAISERROR('TCS needs the Customer''s Organisation Type and its TDS / TCS account in Financial Accounting.', 16, 1);

            -- The voucher number (TC + number + date) is shared by the invoice types of a transaction code.
            DECLARE @SameVoucher VARCHAR(20);
            SELECT TOP 1 @SameVoucher = INVTYPE FROM dbo.FA_SALJVHEAD
            WHERE DIVCODE = @DivCode AND TC = @Tc AND VOCNO = @Seq AND VOCDT = @InvDate
              AND NOT (TRNTYPE = 'SA' AND SALES_TYPE = 'S' AND INVTYPE = @InvType);
            IF @SameVoucher IS NOT NULL
            BEGIN SET @Msg = CONCAT('The accounts voucher number ', @Seq, ' of this date is already used by Invoice Type ', @SameVoucher, '.'); RAISERROR(@Msg, 16, 1); END;
        END;

        DECLARE @PrintNo VARCHAR(30) = @InvType + '/' + RIGHT(@InvNo, 5) + '/'
            + RIGHT('0' + CAST(YEAR(DATEADD(MONTH, -3, @InvDate)) % 100 AS VARCHAR(2)), 2) + '-'
            + RIGHT('0' + CAST((YEAR(DATEADD(MONTH, -3, @InvDate)) + 1) % 100 AS VARCHAR(2)), 2);
        DECLARE @HeadTaxCode VARCHAR(3) = (SELECT TOP 1 GstId FROM #l ORDER BY Sno);

        -- The voucher is written again below: remove what an earlier save posted.
        IF @Action = 'EDIT'
            DELETE FROM dbo.FA_SALJVLINE WHERE DIVCODE = @DivCode AND TC = @Tc AND TRNTYPE = 'SA' AND VOCNO = @Seq
                AND VOCDT = @InvDate AND SALES_TYPE = 'S' AND INVTYPE = @InvType;

        -- Lines first: the database trigger on the header reads them (TCS).
        DELETE FROM dbo.IG_WINVDT WHERE DIVCODE = @DivCode AND INV_TYPE = @InvType AND INVONO = @InvNo;

        INSERT INTO dbo.IG_WINVDT
            (DIVCODE, INV_TYPE, INVONO, PROD_CODE, PROD_DESC, RATE, QTY, AMOUNT, BED_PER, BED_AMT, AED_PER, AED_AMT,
             ST_PER, ST_AMT, SC_PER, SC_AMT, TOTALAMT, INVSNO, ITSC_AMT, ITSC_PER, IT_AMT, IT_PER, EDU_CESSPER, EDU_CESSAMT,
             CESS_PER, CESS_AMT, others, HS_CESSPER, HS_CESSAMT, TCS_PER, TCS_AMT, EDUCESS_TCSPER, EDUCESS_TCSAMT,
             HSCESS_TCSPER, HSCESS_TCSAMT, packchrg_amt, HSN, CGSTPER, CGSTAMT, SGSTPER, SGSTAMT, IGSTPER, IGSTAMT,
             TaxableValue, GST_ID, Incl_Rate)
        SELECT @DivCode, @InvType, @InvNo, Code, Descr, StoredRate, Qty, Material, 0, 0, 0, 0,
               GstPer, Tax, 0, 0, Total, Sno, 0, 0, 0, 0, 0, 0,
               0, 0, Others, 0, 0, TcsPer, Tcs, 0, 0,
               0, 0, Pack, Hsn, CgstPer, Cgst, SgstPer, Sgst, IgstPer, Igst,
               Taxable, GstId, CASE WHEN TaxIncl = 1 THEN Rate END
        FROM #l ORDER BY Sno;

        IF @Action = 'ADD'
            INSERT INTO dbo.IG_WINVHD
                (DIVCODE, INV_TYPE, INVONO, INVDT, CEX_INV_TYPE, CEX_INV_NO, PARTY_CODE, PARTY_NAME, PAY_MODE, DEL_DATE,
                 CREDIT_DAY, BANK, CARR_CODE, LR_NUMBER, LRDATE, CONS_ADD1, CONS_ADD2, CONS_ADD3, CONS_ADD4, PREP_TIME, REM_TIME,
                 MATL_VALUE, BED_AMT, AED_AMT, TAX, SC_AMT, TOTALAMT, VEHICLENO, EDU_CESSAMT, LESS_DUTY, CESS_AMT, it_amt, itamt,
                 itscamt, DESPATCH_TO, roundoff, others, HS_CESSAMT, bags_det, Tax_Code, TCS_AMT, EDUCESS_TCSAMT, HSCESS_TCSAMT,
                 Remarks, PACK_CHRG, Educess_tcsPer, hscess_tcsPer, tcs_Per, TCSAssValue, TCSToTValue, CGSTAMT, SGSTAMT, IGSTAMT,
                 RCM, podate, IRNFlg, Total_Quantity, isserviceinvoice, Entry_Date, Entry_UserId, Del_Code, TaxableValue, Invoice_No)
            VALUES
                (@DivCode, @InvType, @InvNo, @InvDate, @CexType, @CexNo, @PartyCode, @PartyName, @PayMode, ISNULL(@DelDate, @InvDate),
                 @CreditDays, @BankCode, @CarrierCode, @LrNo, ISNULL(@LrDate, @InvDate), @ConsAdd1, @ConsAdd2, @ConsAdd3, @ConsAdd4, @PrepTime, @RemTime,
                 @Material, 0, 0, @TaxT, 0, @Total, @VehicleNo, 0, 'N', 0, 0, 0,
                 0, @AreaCode, @RoundOff, @OthersT, 0, @BagsDetails, @HeadTaxCode, @TcsT, 0, 0,
                 @Remarks, @PackCharge, 0, 0, @TcsPerT, @TcsBaseT, @TcsT, @CgstT, @SgstT, @IgstT,
                 @Rcm, @PoDate, 'F', @TotalQty, @ServiceInvoice, GETDATE(), @UserId, @DelCode, @Taxable, @PrintNo);
        ELSE
            UPDATE dbo.IG_WINVHD SET
                PARTY_CODE = @PartyCode, PARTY_NAME = @PartyName, PAY_MODE = @PayMode, DEL_DATE = ISNULL(@DelDate, @InvDate),
                CREDIT_DAY = @CreditDays, BANK = @BankCode, CARR_CODE = @CarrierCode, LR_NUMBER = @LrNo, LRDATE = ISNULL(@LrDate, @InvDate),
                CONS_ADD1 = @ConsAdd1, CONS_ADD2 = @ConsAdd2, CONS_ADD3 = @ConsAdd3, CONS_ADD4 = @ConsAdd4,
                PREP_TIME = @PrepTime, REM_TIME = @RemTime, MATL_VALUE = @Material, TAX = @TaxT, TOTALAMT = @Total,
                VEHICLENO = @VehicleNo, DESPATCH_TO = @AreaCode, roundoff = @RoundOff, others = @OthersT, bags_det = @BagsDetails,
                Tax_Code = @HeadTaxCode, TCS_AMT = @TcsT, Remarks = @Remarks, PACK_CHRG = @PackCharge, tcs_Per = @TcsPerT,
                TCSAssValue = @TcsBaseT, TCSToTValue = @TcsT, CGSTAMT = @CgstT, SGSTAMT = @SgstT, IGSTAMT = @IgstT,
                RCM = @Rcm, podate = @PoDate, Total_Quantity = @TotalQty, isserviceinvoice = @ServiceInvoice,
                Del_Code = @DelCode, TaxableValue = @Taxable, Invoice_No = @PrintNo
            WHERE DIVCODE = @DivCode AND INV_TYPE = @InvType AND INVONO = @InvNo;

        -- Last numbers of the series.
        IF @Action = 'ADD'
        BEGIN
            UPDATE dbo.ig_doccontrol SET LAST_NO = CASE WHEN @Seq > LAST_NO THEN @Seq ELSE LAST_NO END
            WHERE DIVCODE = @DivCode AND YEAR_NO = @Year AND DOC_TYPE = 'I' AND DOC_REF IN (SELECT InvType FROM @Series);

            IF @CexGroup <> 0
                UPDATE dbo.ig_doccontrol SET Cex_LastNo = @CexSeq
                WHERE DIVCODE = @DivCode AND YEAR_NO = @Year AND DOC_TYPE = 'I' AND CexNoGrp = @CexGroup AND ISNULL(DIVGRP, '') = @DivGrp;
        END;

        -- ───────── Sales voucher ─────────
        IF @Post = 1
        BEGIN
            IF NOT EXISTS (SELECT 1 FROM dbo.FA_SALJVHEAD WHERE DIVCODE = @DivCode AND TC = @Tc AND VOCNO = @Seq AND VOCDT = @InvDate)
                INSERT INTO dbo.FA_SALJVHEAD (DIVCODE, TC, TRNTYPE, VOCNO, VOCDT, SALES_TYPE, INVTYPE)
                VALUES (@DivCode, @Tc, 'SA', @Seq, @InvDate, 'S', @InvType);

            DECLARE @Narration VARCHAR(500) = CONCAT('Scrap Sales Invoice No: ', @InvNo, ' DT ', CONVERT(VARCHAR(10), @InvDate, 103),
                ' Qty - ', CAST(@TotalQty AS VARCHAR(30)), ' Credit Days - ', ISNULL(@CreditDays, 0), ' Div.-', @DivCode, '-', @InvType);

            DELETE FROM dbo.FA_SALJVLINE WHERE DIVCODE = @DivCode AND TC = @Tc AND TRNTYPE = 'SA' AND VOCNO = @Seq
                AND VOCDT = @InvDate AND SALES_TYPE = 'S' AND INVTYPE = @InvType;

            INSERT INTO dbo.FA_SALJVLINE (DIVCODE, TC, TRNTYPE, VOCNO, VOCDT, VOCSNO, GLCODE, NARRATION1, DEBIT, CREDIT, SALES_TYPE, INVTYPE)
            SELECT @DivCode, @Tc, 'SA', @Seq, @InvDate, v.Sno, v.Account, @Narration,
                   CASE WHEN v.Sno = 1 THEN SUM(v.Amount) END, CASE WHEN v.Sno = 2 THEN SUM(v.Amount) END, 'S', @InvType
            FROM (VALUES (1, @PartyCode, @Total),
                         (2, @SaleAc, @Material),
                         (2, @CgstAc, @CgstT),
                         (2, @SgstAc, @SgstT),
                         (2, @IgstAc, @IgstT),
                         (2, @PackAc, @PackCharge),
                         (2, @OthersAc, @OthersT),
                         (2, @TcsAc, @TcsT),
                         (CASE WHEN @RoundOff > 0 THEN 2 ELSE 1 END, @RoundAc, ABS(@RoundOff))) v (Sno, Account, Amount)
            WHERE v.Amount <> 0
            GROUP BY v.Sno, v.Account;

            DECLARE @Debit DECIMAL(19, 2), @Credit DECIMAL(19, 2);
            SELECT @Debit = ISNULL(SUM(DEBIT), 0), @Credit = ISNULL(SUM(CREDIT), 0)
            FROM dbo.FA_SALJVLINE WHERE DIVCODE = @DivCode AND TC = @Tc AND TRNTYPE = 'SA' AND VOCNO = @Seq
                AND VOCDT = @InvDate AND SALES_TYPE = 'S' AND INVTYPE = @InvType;
            IF @Debit <> @Credit OR @Debit = 0
            BEGIN
                SET @Msg = CONCAT('The accounts posting does not balance (Debit ', @Debit, ', Credit ', @Credit, '). Check the accounts of the Invoice Type.');
                RAISERROR(@Msg, 16, 1);
            END;
        END;

        INSERT INTO dbo.ig_trans_log_sales
            (DIVCODE, SDI_TYPE, DOCNO, DOCDT, SLCODE, AGENT_CODE, PRODUCT_CODE, Lot, Mix, PACKS, NETT_KGS, RATE, TAX_CODE, TAXAMT,
             VALUE, FORM_NAME, MODULE, OPT_MOD, TRACKING_DATE, TRACKING_IPADD, HOSTNAME, USR_ID)
        SELECT @DivCode, @InvType, @InvNo, @InvDate, @PartyCode, @DelCode, Code, '', '', 0, Qty, StoredRate, @HeadTaxCode, Total,
               Material, 'INVOICE', 'SCRAP SALES', CASE WHEN @Action = 'ADD' THEN 'INSERTED' ELSE 'MODIFIED' END, GETDATE(), @Ip, @Host, @UserId
        FROM #l;
    END;

    -- ───────── Results ─────────
    SELECT @InvNo AS InvNo, @InvType AS InvType, CAST(@InvDate AS DATETIME) AS InvDate, @Inter AS InterState,
           ISNULL(@SupplyState, ISNULL(@CustState, '')) AS SupplyState,
           CASE WHEN @SuppType = 'U' THEN 'B2C' WHEN @SuppType = 'R' THEN 'B2B' ELSE '' END AS EInvoiceCategory,
           @Material AS MaterialValue, @PackCharge AS PackingCharges, @Taxable AS TaxableValue, @CgstT AS Cgst, @SgstT AS Sgst,
           @IgstT AS Igst, @TaxT AS Tax, @TcsT AS Tcs, @OthersT AS Others, @RoundOff AS RoundOff, @Total AS TotalAmount,
           @Keep AS StoredValues;

    SELECT Sno, Code AS ScrapCode, ISNULL(Descr, '') AS ScrapName, ISNULL(Uom, '') AS Uom, ISNULL(Hsn, '') AS Hsn, Qty, Rate,
           StoredRate, TaxIncl AS TaxInclusive, HasRate, ISNULL(GstId, '') AS GstId, GstPer, Material AS MaterialValue,
           Pack AS PackingCharges, Others, Taxable AS TaxableValue, CgstPer, Cgst, SgstPer, Sgst, IgstPer, Igst, TcsPer, Tcs,
           Total AS TotalAmount, ISNULL(Problem, '') AS Problem
    FROM #l ORDER BY Sno;

    COMMIT TRANSACTION;
    END TRY
    BEGIN CATCH
        IF @@TRANCOUNT > 0 ROLLBACK TRANSACTION;
        THROW;
    END CATCH;
END
GO

-- ============================================================
-- Transactions\Scrap Invoice\04_KSP_SpinRiseScrapSales_Invoice_View_Delete_Cancel.sql
-- ============================================================
PRINT 'Transactions/Scrap Invoice/04_KSP_SpinRiseScrapSales_Invoice_View_Delete_Cancel.sql';
GO
/*
    Scrap Sales > Transactions > Scrap Invoice - list, view, delete and cancel.

      KSP_SpinRiseScrapSales_Invoice_GetList  invoices of a period with their state
      KSP_SpinRiseScrapSales_Invoice_Get      one invoice: header, lines, and what may be done with it
      KSP_SpinRiseScrapSales_Invoice_Delete   delete the last invoice of its number series
      KSP_SpinRiseScrapSales_Invoice_Cancel   cancel an invoice (it stays, marked Cancelled)
      KSP_SpinRiseScrapSales_Invoice_MarkPrinted   called after the web application prints

    Rules (ERP 7.4 ScrapInvoice.frm)
      Modify   not cancelled, not approved in Financial Accounting, no OutPass, no e-invoice (IRN).
      Delete   as Modify, and only the last number of its series; the numbering steps back.
      Cancel   not cancelled, not approved, no OutPass; an invoice with an e-invoice only within
               24 hours of its acknowledgement. Remarks are required.
      Delete and Cancel remove the sales voucher and keep a line in ig_trans_log_sales.

    Rules added (QA, 30-Nov-2026)
      Modify, Delete and Cancel only in the GST month of the invoice; later changes go through a
      credit note. A printed invoice cannot be deleted (the buyer holds its number): cancel it.
      (@Today replaces the server date in tests only; the application does not send it.)

    Tests (read-only):
        EXEC dbo.KSP_SpinRiseScrapSales_Invoice_GetList '01', '2025-04-01', '2026-03-31'
        EXEC dbo.KSP_SpinRiseScrapSales_Invoice_Get '01', 'SS', '25000051'

    Re-runnable. Needs 00_Transaction_Add_Columns, KSFN_SpinRiseScrapSales_PrintedSerial and
    KSFN_SpinRiseScrapSales_InvoiceStatus.
*/
SET ANSI_NULLS ON;
SET QUOTED_IDENTIFIER ON;
GO
IF OBJECT_ID('dbo.KSP_SpinRiseScrapSales_Invoice_GetList', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_SpinRiseScrapSales_Invoice_GetList AS RETURN 0;');
GO

ALTER PROCEDURE dbo.KSP_SpinRiseScrapSales_Invoice_GetList
    @DivCode  VARCHAR(2),
    @FromDate DATE,
    @ToDate   DATE
AS
BEGIN
    SET NOCOUNT ON;

    SELECT RTRIM(h.INV_TYPE)                              AS InvType,
           RTRIM(h.INVONO)                                AS InvNo,
           dbo.KSFN_SpinRiseScrapSales_PrintedSerial(h.INV_TYPE, h.INVONO, h.INVDT) AS PrintedNo,
           h.INVDT                                        AS InvDate,
           RTRIM(ISNULL(h.PARTY_CODE, ''))                AS PartyCode,
           RTRIM(COALESCE(f.slname, h.PARTY_NAME, ''))    AS PartyName,
           ISNULL(h.TOTALAMT, 0)                          AS TotalAmount,
           s.IsCancelled, s.IsApproved, s.HasOutpass, s.HasIrn, s.IsPrinted
    FROM dbo.IG_WINVHD h
    LEFT JOIN dbo.FA_SLMAS f ON f.slcode = h.PARTY_CODE
    CROSS APPLY dbo.KSFN_SpinRiseScrapSales_InvoiceStatus(h.DIVCODE, h.INV_TYPE, h.INVONO) s
    WHERE h.DIVCODE = @DivCode
      AND h.INVDT >= @FromDate AND h.INVDT < DATEADD(DAY, 1, @ToDate)
      AND EXISTS (SELECT 1 FROM dbo.MasterLen m
                  WHERE CHARINDEX(',' + LEFT(h.PARTY_CODE, 2) + ',', ',' + REPLACE(ISNULL(m.PTYPE_SCRAP, ''), ' ', '') + ',') > 0)
    ORDER BY h.INVDT DESC, h.INVONO DESC, h.INV_TYPE;
END
GO

IF OBJECT_ID('dbo.KSP_SpinRiseScrapSales_Invoice_Get', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_SpinRiseScrapSales_Invoice_Get AS RETURN 0;');
GO

ALTER PROCEDURE dbo.KSP_SpinRiseScrapSales_Invoice_Get
    @DivCode VARCHAR(2),
    @InvType VARCHAR(2),
    @InvNo   VARCHAR(8),
    @Today   DATE = NULL
AS
BEGIN
    SET NOCOUNT ON;

    DECLARE @AsOn DATE = ISNULL(@Today, CAST(GETDATE() AS DATE));
    DECLARE @PackTax BIT = CASE WHEN EXISTS (SELECT 1 FROM dbo.ig_wparam WHERE divcode = @DivCode AND PackCharge_Add_Tax = 'Y')
                                THEN 1 ELSE 0 END;

    SELECT RTRIM(h.INV_TYPE) AS InvType, RTRIM(h.INVONO) AS InvNo, h.INVDT AS InvDate,
           dbo.KSFN_SpinRiseScrapSales_PrintedSerial(h.INV_TYPE, h.INVONO, h.INVDT) AS PrintedNo,
           RTRIM(ISNULL(h.PARTY_CODE, '')) AS PartyCode, RTRIM(COALESCE(f.slname, h.PARTY_NAME, '')) AS PartyName,
           RTRIM(ISNULL(f.gstinno, '')) AS GstinNo,
           RTRIM(ISNULL(h.Del_Code, '')) AS DelCode, RTRIM(ISNULL(h.DESPATCH_TO, '')) AS AreaCode,
           -- The name too: an older invoice may use an area that is now inactive and not in the list.
           RTRIM(ISNULL((SELECT TOP 1 a.[NAME] FROM dbo.ig_area a WHERE a.AREA_CODE = h.DESPATCH_TO), '')) AS AreaName,
           RTRIM(ISNULL(h.PAY_MODE, '')) AS PayMode, RTRIM(ISNULL(h.BANK, '')) AS BankCode,
           RTRIM(ISNULL(h.CARR_CODE, '')) AS CarrierCode, RTRIM(ISNULL(h.VEHICLENO, '')) AS VehicleNo,
           RTRIM(ISNULL(h.LR_NUMBER, '')) AS LrNo, h.LRDATE AS LrDate, h.DEL_DATE AS DelDate, h.podate AS PoDate,
           RTRIM(ISNULL(h.PREP_TIME, '')) AS PrepTime, RTRIM(ISNULL(h.REM_TIME, '')) AS RemTime,
           RTRIM(ISNULL(h.CONS_ADD1, '')) AS ConsAdd1, RTRIM(ISNULL(h.CONS_ADD2, '')) AS ConsAdd2,
           RTRIM(ISNULL(h.CONS_ADD3, '')) AS ConsAdd3, RTRIM(ISNULL(h.CONS_ADD4, '')) AS ConsAdd4,
           RTRIM(ISNULL(h.bags_det, '')) AS BagsDetails, RTRIM(ISNULL(h.Remarks, '')) AS Remarks,
           CASE WHEN h.RCM = 'Y' THEN 'Y' ELSE 'N' END AS Rcm,
           CASE WHEN h.isserviceinvoice = 'Y' THEN 'Y' ELSE 'N' END AS ServiceInvoice,
           ISNULL(h.PACK_CHRG, 0) AS PackCharge,
           ISNULL(h.MATL_VALUE, 0) AS MaterialValue,
           -- Invoices saved before the column existed: the lines' value (plus packing when the Parameter adds it).
           ISNULL(h.TaxableValue, ISNULL(t.Taxable, 0)) AS TaxableValue,
           ISNULL(h.CGSTAMT, 0) AS Cgst, ISNULL(h.SGSTAMT, 0) AS Sgst, ISNULL(h.IGSTAMT, 0) AS Igst, ISNULL(h.TAX, 0) AS Tax,
           ISNULL(h.TCS_AMT, 0) AS Tcs, ISNULL(h.others, 0) AS Others, ISNULL(h.roundoff, 0) AS RoundOff,
           ISNULL(h.TOTALAMT, 0) AS TotalAmount, RTRIM(ISNULL(h.irn_no, '')) AS IrnNo,
           RTRIM(ISNULL(h.Can_Remarks, '')) AS CancelRemarks, h.Cancel_dt AS CancelDate,
           s.IsCancelled, s.IsApproved, s.HasOutpass, s.HasIrn, s.IsPrinted, m.SameMonth,
           CAST(CASE WHEN s.IsCancelled = 0 AND s.IsApproved = 0 AND s.HasOutpass = 0 AND s.HasIrn = 0
                      AND m.SameMonth = 1 THEN 1 ELSE 0 END AS BIT) AS CanModify,
           CAST(CASE WHEN s.IsCancelled = 0 AND s.IsApproved = 0 AND s.HasOutpass = 0 AND s.HasIrn = 0
                      AND s.IsPrinted = 0 AND m.SameMonth = 1 THEN 1 ELSE 0 END AS BIT) AS CanDelete,
           CAST(CASE WHEN s.IsCancelled = 0 AND s.IsApproved = 0 AND s.HasOutpass = 0 AND m.SameMonth = 1
                      AND (s.HasIrn = 0 OR s.IrnAckDate >= DATEADD(HOUR, -24, GETDATE())) THEN 1 ELSE 0 END AS BIT) AS CanCancel
    FROM dbo.IG_WINVHD h
    LEFT JOIN dbo.FA_SLMAS f ON f.slcode = h.PARTY_CODE
    CROSS APPLY dbo.KSFN_SpinRiseScrapSales_InvoiceStatus(h.DIVCODE, h.INV_TYPE, h.INVONO) s
    CROSS APPLY (SELECT CAST(CASE WHEN DATEDIFF(MONTH, h.INVDT, @AsOn) = 0 THEN 1 ELSE 0 END AS BIT) AS SameMonth) m
    OUTER APPLY (SELECT SUM(ISNULL(d.AMOUNT, 0) + ISNULL(d.CESS_AMT, 0)
                            + CASE WHEN @PackTax = 1 THEN ISNULL(d.packchrg_amt, 0) ELSE 0 END) AS Taxable
                 FROM dbo.IG_WINVDT d WHERE d.DIVCODE = h.DIVCODE AND d.INV_TYPE = h.INV_TYPE AND d.INVONO = h.INVONO) t
    WHERE h.DIVCODE = @DivCode AND h.INV_TYPE = @InvType AND h.INVONO = @InvNo
      AND EXISTS (SELECT 1 FROM dbo.MasterLen m
                  WHERE CHARINDEX(',' + LEFT(h.PARTY_CODE, 2) + ',', ',' + REPLACE(ISNULL(m.PTYPE_SCRAP, ''), ' ', '') + ',') > 0);

    SELECT CAST(ISNULL(d.INVSNO, 0) AS INT) AS Sno, RTRIM(ISNULL(d.PROD_CODE, '')) AS ScrapCode,
           RTRIM(COALESCE(s.scrdesc, d.PROD_DESC, '')) AS ScrapName, RTRIM(ISNULL(s.uom, '')) AS Uom,
           RTRIM(ISNULL(d.HSN, '')) AS Hsn, ISNULL(d.QTY, 0) AS Qty,
           ISNULL(d.Incl_Rate, d.RATE) AS Rate, ISNULL(d.RATE, 0) AS StoredRate,
           CAST(CASE WHEN d.Incl_Rate IS NULL THEN 0 ELSE 1 END AS BIT) AS TaxInclusive,
           RTRIM(ISNULL(d.GST_ID, '')) AS GstId,
           ISNULL(d.CGSTPER, 0) + ISNULL(d.SGSTPER, 0) + ISNULL(d.IGSTPER, 0) AS GstPer,
           ISNULL(d.AMOUNT, 0) AS MaterialValue, ISNULL(d.packchrg_amt, 0) AS PackingCharges, ISNULL(d.others, 0) AS Others,
           ISNULL(d.TaxableValue, ISNULL(d.AMOUNT, 0) + ISNULL(d.CESS_AMT, 0)
                  + CASE WHEN @PackTax = 1 THEN ISNULL(d.packchrg_amt, 0) ELSE 0 END) AS TaxableValue,
           ISNULL(d.CGSTPER, 0) AS CgstPer, ISNULL(d.CGSTAMT, 0) AS Cgst,
           ISNULL(d.SGSTPER, 0) AS SgstPer, ISNULL(d.SGSTAMT, 0) AS Sgst,
           ISNULL(d.IGSTPER, 0) AS IgstPer, ISNULL(d.IGSTAMT, 0) AS Igst,
           ISNULL(d.TCS_PER, 0) AS TcsPer, ISNULL(d.TCS_AMT, 0) AS Tcs, ISNULL(d.TOTALAMT, 0) AS TotalAmount
    FROM dbo.IG_WINVDT d
    LEFT JOIN dbo.ig_scraptype s ON s.divcode = d.DIVCODE AND s.scrtyp = d.PROD_CODE
    WHERE d.DIVCODE = @DivCode AND d.INV_TYPE = @InvType AND d.INVONO = @InvNo
    ORDER BY d.INVSNO, d.PROD_CODE;
END
GO

IF OBJECT_ID('dbo.KSP_SpinRiseScrapSales_Invoice_Delete', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_SpinRiseScrapSales_Invoice_Delete AS RETURN 0;');
GO

ALTER PROCEDURE dbo.KSP_SpinRiseScrapSales_Invoice_Delete
    @DivCode VARCHAR(2),
    @InvType VARCHAR(2),
    @InvNo   VARCHAR(8),
    @UserId  VARCHAR(10) = NULL,
    @Ip      VARCHAR(30) = NULL,
    @Host    VARCHAR(30) = NULL,
    @Today   DATE        = NULL
AS
BEGIN
    SET NOCOUNT ON;
    SET XACT_ABORT ON;

    DECLARE @Msg NVARCHAR(500);

    BEGIN TRY
        BEGIN TRANSACTION;

        DECLARE @Lock INT, @Resource NVARCHAR(100) = N'SCRAPSALES_INVOICE_' + @DivCode;
        EXEC @Lock = sp_getapplock @Resource = @Resource, @LockMode = 'Exclusive', @LockOwner = 'Transaction', @LockTimeout = 20000;
        IF @Lock < 0 RAISERROR('Another user is saving now. Please try again.', 16, 1);

        DECLARE @InvDate DATETIME, @Party VARCHAR(7), @DelCode VARCHAR(12), @CexNo VARCHAR(8);
        SELECT @InvDate = INVDT, @Party = PARTY_CODE, @DelCode = Del_Code, @CexNo = CEX_INV_NO
        FROM dbo.IG_WINVHD WHERE DIVCODE = @DivCode AND INV_TYPE = @InvType AND INVONO = @InvNo;
        IF @InvDate IS NULL RAISERROR('Invoice not found.', 16, 1);

        DECLARE @Cancelled BIT, @Approved BIT, @Outpass BIT, @Irn BIT, @Printed BIT;
        SELECT @Cancelled = IsCancelled, @Approved = IsApproved, @Outpass = HasOutpass, @Irn = HasIrn, @Printed = IsPrinted
        FROM dbo.KSFN_SpinRiseScrapSales_InvoiceStatus(@DivCode, @InvType, @InvNo);
        IF @Cancelled = 1 RAISERROR('A cancelled invoice cannot be deleted.', 16, 1);
        IF @Approved = 1  RAISERROR('The invoice is approved in Financial Accounting and cannot be deleted.', 16, 1);
        IF @Outpass = 1   RAISERROR('An OutPass is made for this invoice. Delete the OutPass first.', 16, 1);
        IF @Irn = 1       RAISERROR('The invoice has an e-invoice reference (IRN) and cannot be deleted. Cancel it instead.', 16, 1);
        IF @Printed = 1   RAISERROR('The invoice is printed and cannot be deleted: its number is with the buyer. Cancel it instead.', 16, 1);
        IF DATEDIFF(MONTH, @InvDate, ISNULL(@Today, CAST(GETDATE() AS DATE))) <> 0
            RAISERROR('Only an invoice of the current GST month can be deleted. Raise a credit note instead.', 16, 1);

        DECLARE @Year VARCHAR(2), @Group INT, @CexGroup INT, @DivGrp VARCHAR(2);
        SELECT TOP 1 @Year = YEAR_CODE FROM dbo.IG_TRANYEAR WHERE DIVCODE = @DivCode AND @InvDate BETWEEN START_DATE AND END_DATE;
        SELECT @Group = ISNULL(DocNoGrp, 0), @CexGroup = ISNULL(CexNoGrp, 0), @DivGrp = ISNULL(DIVGRP, '')
        FROM dbo.ig_doccontrol WHERE DIVCODE = @DivCode AND YEAR_NO = @Year AND DOC_TYPE = 'I' AND DOC_REF = @InvType;

        DECLARE @Series TABLE (InvType VARCHAR(2) COLLATE DATABASE_DEFAULT PRIMARY KEY);
        INSERT INTO @Series (InvType)
        SELECT DISTINCT DOC_REF FROM dbo.ig_doccontrol
        WHERE DIVCODE = @DivCode AND YEAR_NO = @Year AND DOC_TYPE = 'I'
          AND (DOC_REF = @InvType OR (@Group <> 0 AND DocNoGrp = @Group AND ISNULL(DIVGRP, '') = @DivGrp));

        DECLARE @Seq INT = TRY_CAST(RIGHT(@InvNo, 6) AS INT), @LastNo INT, @Later VARCHAR(8);
        SELECT @LastNo = CAST(ISNULL(MAX(LAST_NO), 0) AS INT) FROM dbo.ig_doccontrol
        WHERE DIVCODE = @DivCode AND YEAR_NO = @Year AND DOC_TYPE = 'I' AND DOC_REF IN (SELECT InvType FROM @Series);
        SELECT @Later = MAX(INVONO) FROM dbo.IG_WINVHD
        WHERE DIVCODE = @DivCode AND INV_TYPE IN (SELECT InvType FROM @Series) AND INVONO > @InvNo AND LEFT(INVONO, 2) = LEFT(@InvNo, 2);
        IF @Later IS NOT NULL OR @LastNo > @Seq
        BEGIN
            SET @Msg = CONCAT('Only the last invoice of its number series can be deleted (the series is at ',
                              ISNULL(@Later, LEFT(@InvNo, 2) + RIGHT('000000' + CAST(@LastNo AS VARCHAR(6)), 6)), '). Cancel this invoice instead.');
            RAISERROR(@Msg, 16, 1);
        END;

        INSERT INTO dbo.ig_trans_log_sales
            (DIVCODE, SDI_TYPE, DOCNO, DOCDT, SLCODE, AGENT_CODE, PRODUCT_CODE, Lot, Mix, PACKS, NETT_KGS, RATE, TAX_CODE, TAXAMT,
             VALUE, FORM_NAME, MODULE, OPT_MOD, TRACKING_DATE, TRACKING_IPADD, HOSTNAME, USR_ID)
        SELECT d.DIVCODE, d.INV_TYPE, d.INVONO, @InvDate, @Party, @DelCode, d.PROD_CODE, '', '', 0, d.QTY, d.RATE, d.GST_ID, d.TOTALAMT,
               d.AMOUNT, 'INVOICE', 'SCRAP SALES', 'DELETED', GETDATE(), @Ip, @Host, @UserId
        FROM dbo.IG_WINVDT d WHERE d.DIVCODE = @DivCode AND d.INV_TYPE = @InvType AND d.INVONO = @InvNo;

        -- Sales voucher of the invoice.
        DECLARE @Tc INT = (SELECT tc_code FROM dbo.IG_INVTYPE WHERE DIVCODE = @DivCode AND INV_TYPE = @InvType);
        DELETE FROM dbo.FA_SALJVLINE WHERE DIVCODE = @DivCode AND TC = @Tc AND TRNTYPE = 'SA' AND VOCNO = @Seq
            AND VOCDT = @InvDate AND SALES_TYPE = 'S' AND INVTYPE = @InvType;

        DELETE FROM dbo.IG_WINVDT WHERE DIVCODE = @DivCode AND INV_TYPE = @InvType AND INVONO = @InvNo;
        DELETE FROM dbo.IG_WINVHD WHERE DIVCODE = @DivCode AND INV_TYPE = @InvType AND INVONO = @InvNo;

        DELETE FROM dbo.FA_SALJVHEAD WHERE DIVCODE = @DivCode AND TC = @Tc AND TRNTYPE = 'SA' AND VOCNO = @Seq
            AND VOCDT = @InvDate AND SALES_TYPE = 'S' AND INVTYPE = @InvType;

        -- The numbering steps back to the number now last.
        UPDATE dbo.ig_doccontrol SET LAST_NO = @Seq - 1
        WHERE DIVCODE = @DivCode AND YEAR_NO = @Year AND DOC_TYPE = 'I' AND DOC_REF IN (SELECT InvType FROM @Series)
          AND LAST_NO = @Seq;
        IF @CexGroup <> 0
            UPDATE dbo.ig_doccontrol SET Cex_LastNo = Cex_LastNo - 1
            WHERE DIVCODE = @DivCode AND YEAR_NO = @Year AND DOC_TYPE = 'I' AND CexNoGrp = @CexGroup AND ISNULL(DIVGRP, '') = @DivGrp
              AND Cex_LastNo = TRY_CAST(RIGHT(@CexNo, 6) AS INT);

        COMMIT TRANSACTION;
    END TRY
    BEGIN CATCH
        IF @@TRANCOUNT > 0 ROLLBACK TRANSACTION;
        THROW;
    END CATCH;

    SELECT @InvNo AS InvNo;
END
GO

IF OBJECT_ID('dbo.KSP_SpinRiseScrapSales_Invoice_Cancel', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_SpinRiseScrapSales_Invoice_Cancel AS RETURN 0;');
GO

ALTER PROCEDURE dbo.KSP_SpinRiseScrapSales_Invoice_Cancel
    @DivCode VARCHAR(2),
    @InvType VARCHAR(2),
    @InvNo   VARCHAR(8),
    @Remarks VARCHAR(200),
    @UserId  VARCHAR(10) = NULL,
    @Ip      VARCHAR(30) = NULL,
    @Host    VARCHAR(30) = NULL,
    @Today   DATE        = NULL
AS
BEGIN
    SET NOCOUNT ON;
    SET XACT_ABORT ON;

    SET @Remarks = UPPER(LTRIM(RTRIM(ISNULL(@Remarks, ''))));
    IF @Remarks = ''       BEGIN RAISERROR('Cancellation Remarks are required.', 16, 1); RETURN; END;
    IF LEN(@Remarks) > 100 BEGIN RAISERROR('Cancellation Remarks cannot exceed 100 characters.', 16, 1); RETURN; END;

    BEGIN TRY
        BEGIN TRANSACTION;

        DECLARE @Lock INT, @Resource NVARCHAR(100) = N'SCRAPSALES_INVOICE_' + @DivCode;
        EXEC @Lock = sp_getapplock @Resource = @Resource, @LockMode = 'Exclusive', @LockOwner = 'Transaction', @LockTimeout = 20000;
        IF @Lock < 0 RAISERROR('Another user is saving now. Please try again.', 16, 1);

        DECLARE @InvDate DATETIME, @Party VARCHAR(7), @DelCode VARCHAR(12);
        SELECT @InvDate = INVDT, @Party = PARTY_CODE, @DelCode = Del_Code
        FROM dbo.IG_WINVHD WHERE DIVCODE = @DivCode AND INV_TYPE = @InvType AND INVONO = @InvNo;
        IF @InvDate IS NULL RAISERROR('Invoice not found.', 16, 1);

        DECLARE @Cancelled BIT, @Approved BIT, @Outpass BIT, @Irn BIT, @Ack DATETIME;
        SELECT @Cancelled = IsCancelled, @Approved = IsApproved, @Outpass = HasOutpass, @Irn = HasIrn, @Ack = IrnAckDate
        FROM dbo.KSFN_SpinRiseScrapSales_InvoiceStatus(@DivCode, @InvType, @InvNo);
        IF @Cancelled = 1 RAISERROR('The invoice is already cancelled.', 16, 1);
        IF @Approved = 1  RAISERROR('The invoice is approved in Financial Accounting and cannot be cancelled.', 16, 1);
        IF @Outpass = 1   RAISERROR('An OutPass is made for this invoice. Delete the OutPass first.', 16, 1);
        IF DATEDIFF(MONTH, @InvDate, ISNULL(@Today, CAST(GETDATE() AS DATE))) <> 0
            RAISERROR('Only an invoice of the current GST month can be cancelled. Raise a credit note instead.', 16, 1);
        IF @Irn = 1 AND (@Ack IS NULL OR @Ack < DATEADD(HOUR, -24, GETDATE()))
            RAISERROR('An e-invoice can be cancelled only within 24 hours of its acknowledgement. Raise a credit note instead.', 16, 1);

        DECLARE @Tc INT = (SELECT tc_code FROM dbo.IG_INVTYPE WHERE DIVCODE = @DivCode AND INV_TYPE = @InvType),
                @Seq INT = TRY_CAST(RIGHT(@InvNo, 6) AS INT);
        DELETE FROM dbo.FA_SALJVLINE WHERE DIVCODE = @DivCode AND TC = @Tc AND TRNTYPE = 'SA' AND VOCNO = @Seq
            AND VOCDT = @InvDate AND SALES_TYPE = 'S' AND INVTYPE = @InvType;

        UPDATE dbo.IG_WINVHD SET cancelled = 'Y', Cancel_dt = GETDATE(), Can_Remarks = @Remarks
        WHERE DIVCODE = @DivCode AND INV_TYPE = @InvType AND INVONO = @InvNo;

        DELETE FROM dbo.FA_SALJVHEAD WHERE DIVCODE = @DivCode AND TC = @Tc AND TRNTYPE = 'SA' AND VOCNO = @Seq
            AND VOCDT = @InvDate AND SALES_TYPE = 'S' AND INVTYPE = @InvType;

        INSERT INTO dbo.ig_trans_log_sales
            (DIVCODE, SDI_TYPE, DOCNO, DOCDT, SLCODE, AGENT_CODE, PRODUCT_CODE, Lot, Mix, PACKS, NETT_KGS, RATE, TAX_CODE, TAXAMT,
             VALUE, FORM_NAME, MODULE, OPT_MOD, TRACKING_DATE, TRACKING_IPADD, HOSTNAME, USR_ID)
        SELECT d.DIVCODE, d.INV_TYPE, d.INVONO, @InvDate, @Party, @DelCode, d.PROD_CODE, '', '', 0, d.QTY, d.RATE, d.GST_ID, d.TOTALAMT,
               d.AMOUNT, 'INVOICE', 'SCRAP SALES', 'CANCEL', GETDATE(), @Ip, @Host, @UserId
        FROM dbo.IG_WINVDT d WHERE d.DIVCODE = @DivCode AND d.INV_TYPE = @InvType AND d.INVONO = @InvNo;

        COMMIT TRANSACTION;
    END TRY
    BEGIN CATCH
        IF @@TRANCOUNT > 0 ROLLBACK TRANSACTION;
        THROW;
    END CATCH;

    SELECT @InvNo AS InvNo;
END
GO

IF OBJECT_ID('dbo.KSP_SpinRiseScrapSales_Invoice_MarkPrinted', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_SpinRiseScrapSales_Invoice_MarkPrinted AS RETURN 0;');
GO

-- Records the first print of one invoice, or of a number range of one Invoice Type (Reports > Scrap Invoice).
ALTER PROCEDURE dbo.KSP_SpinRiseScrapSales_Invoice_MarkPrinted
    @DivCode VARCHAR(2),
    @InvType VARCHAR(2),
    @InvNo   VARCHAR(8),
    @ToInvNo VARCHAR(8) = NULL
AS
BEGIN
    SET NOCOUNT ON;

    UPDATE dbo.IG_WINVHD SET Printed_On = GETDATE()
    WHERE DIVCODE = @DivCode AND INV_TYPE = @InvType
      AND INVONO BETWEEN @InvNo AND ISNULL(NULLIF(@ToInvNo, ''), @InvNo)
      AND Printed_On IS NULL;
END
GO

-- ============================================================
-- Transactions\Scrap OutPass\KSP_SpinRiseScrapSales_Outpass.sql
-- ============================================================
PRINT 'Transactions/Scrap OutPass/KSP_SpinRiseScrapSales_Outpass.sql';
GO
/*
    Scrap Sales > Transactions > Scrap OutPass (ERP 7.4 frmOutpass.frm, ModuleMenu mnuoutpass).
    Tables dbo.ig_woutpasshd / ig_woutpassdt.

      KSP_SpinRiseScrapSales_Outpass_Setup      1 areas   2 carriers   3 weighbridge tolerance %
      KSP_SpinRiseScrapSales_Outpass_Invoices   1 invoices of a date that can go on the OutPass
                                                2 their quantities per scrap type
      KSP_SpinRiseScrapSales_Outpass_GetList    OutPasses of a period
      KSP_SpinRiseScrapSales_Outpass_Get        1 header   2 lines
      KSP_SpinRiseScrapSales_Outpass_Save       add or modify
      KSP_SpinRiseScrapSales_Outpass_Delete

    Rules (ERP 7.4)
      The user picks the Invoice Date and its invoices; the lines are the invoices' quantities per
      scrap type and are not edited. Cancelled invoices and invoices already on another OutPass are
      not offered. Carrier and Area are required. OutPass No = last number of the financial year + 1
      (shared with the other OutPass registers when ig_param.outpassDoc_Flg is 'Y'). The OutPass
      date is the processing date and is kept on modify.
      Quantities of different units are never added: the list shows them per unit; total_kgs holds the
      KGS lines only, and the weighbridge difference is taken against it.

    Invoices (@Invoices):  <Invoices><I Type="SS" No="25000051"/>...</Invoices>

    Tests (read-only):
        EXEC dbo.KSP_SpinRiseScrapSales_Outpass_Invoices '01', '2026-02-23'
        EXEC dbo.KSP_SpinRiseScrapSales_Outpass_GetList '01', '2025-04-01', '2026-03-31'

    QA, 30-Nov-2026: invoices are shown by their printed serial; Vehicle No up to 15 characters; the
    weighbridge difference is warned (never refused) beyond Parameter "Weighbridge Tolerance %" (1 when blank).

    Re-runnable. Needs 00_Transaction_Add_Columns and KSFN_SpinRiseScrapSales_PrintedSerial.
*/
SET ANSI_NULLS ON;
SET QUOTED_IDENTIFIER ON;
GO
IF OBJECT_ID('dbo.KSP_SpinRiseScrapSales_Outpass_Setup', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_SpinRiseScrapSales_Outpass_Setup AS RETURN 0;');
GO

ALTER PROCEDURE dbo.KSP_SpinRiseScrapSales_Outpass_Setup
    @DivCode VARCHAR(2) = NULL
AS
BEGIN
    SET NOCOUNT ON;

    SELECT RTRIM(AREA_CODE) AS Code, RTRIM(ISNULL([NAME], '')) AS [Name]
    FROM dbo.ig_area WHERE ISNULL(active, 'Y') <> 'N' ORDER BY [NAME], AREA_CODE;

    SELECT RTRIM(CARRIER_CODE) AS Code, RTRIM(ISNULL([NAME], '')) AS [Name]
    FROM dbo.ig_carrier ORDER BY [NAME], CARRIER_CODE;

    SELECT ISNULL((SELECT TOP 1 WbTolerancePer FROM dbo.ig_wparam WHERE divcode = @DivCode), 1) AS WbTolerancePer;
END
GO

IF OBJECT_ID('dbo.KSP_SpinRiseScrapSales_Outpass_Invoices', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_SpinRiseScrapSales_Outpass_Invoices AS RETURN 0;');
GO

ALTER PROCEDURE dbo.KSP_SpinRiseScrapSales_Outpass_Invoices
    @DivCode VARCHAR(2),
    @InvDate DATE,
    @DocNo   VARCHAR(8) = NULL,      -- Modify: this OutPass's own invoices are offered too
    @DocDate DATE       = NULL
AS
BEGIN
    SET NOCOUNT ON;

    SELECT h.INV_TYPE, h.INVONO, h.INVDT, h.PARTY_CODE, h.PARTY_NAME, h.DESPATCH_TO, h.CARR_CODE, h.VEHICLENO, h.DIVCODE
    INTO #inv
    FROM dbo.IG_WINVHD h
    WHERE h.DIVCODE = @DivCode AND h.INVDT >= @InvDate AND h.INVDT < DATEADD(DAY, 1, @InvDate)
      AND ISNULL(h.cancelled, 'N') <> 'Y'
      AND EXISTS (SELECT 1 FROM dbo.MasterLen m
                  WHERE CHARINDEX(',' + LEFT(h.PARTY_CODE, 2) + ',', ',' + REPLACE(ISNULL(m.PTYPE_SCRAP, ''), ' ', '') + ',') > 0)
      AND NOT EXISTS (SELECT 1 FROM dbo.ig_woutpassdt o
                      WHERE o.divcode = h.DIVCODE AND o.inv_tye = h.INV_TYPE AND o.inv_no = h.INVONO
                        AND NOT (o.doc_no = ISNULL(@DocNo, '') AND o.doc_date = ISNULL(@DocDate, '19000101')));

    SELECT RTRIM(i.INV_TYPE) AS InvType, RTRIM(i.INVONO) AS InvNo,
           dbo.KSFN_SpinRiseScrapSales_PrintedSerial(i.INV_TYPE, i.INVONO, i.INVDT) AS PrintedNo,
           RTRIM(COALESCE(f.slname, i.PARTY_NAME, '')) AS PartyName,
           RTRIM(ISNULL(i.DESPATCH_TO, '')) AS AreaCode, RTRIM(ISNULL(i.CARR_CODE, '')) AS CarrierCode,
           RTRIM(ISNULL(i.VEHICLENO, '')) AS VehicleNo
    FROM #inv i
    LEFT JOIN dbo.FA_SLMAS f ON f.slcode = i.PARTY_CODE
    ORDER BY i.INVONO, i.INV_TYPE;

    SELECT RTRIM(d.INV_TYPE) AS InvType, RTRIM(d.INVONO) AS InvNo, RTRIM(d.PROD_CODE) AS ScrapCode,
           RTRIM(COALESCE(MAX(s.scrdesc), MAX(d.PROD_DESC), '')) AS ScrapName,
           RTRIM(ISNULL(MAX(s.uom), '')) AS Uom, SUM(ISNULL(d.QTY, 0)) AS Qty
    FROM #inv i
    INNER JOIN dbo.IG_WINVDT d ON d.DIVCODE = i.DIVCODE AND d.INV_TYPE = i.INV_TYPE AND d.INVONO = i.INVONO
    LEFT JOIN dbo.ig_scraptype s ON s.divcode = d.DIVCODE AND s.scrtyp = d.PROD_CODE
    GROUP BY d.INV_TYPE, d.INVONO, d.PROD_CODE
    ORDER BY d.INVONO, d.INV_TYPE, d.PROD_CODE;
END
GO

IF OBJECT_ID('dbo.KSP_SpinRiseScrapSales_Outpass_GetList', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_SpinRiseScrapSales_Outpass_GetList AS RETURN 0;');
GO

ALTER PROCEDURE dbo.KSP_SpinRiseScrapSales_Outpass_GetList
    @DivCode  VARCHAR(2),
    @FromDate DATE,
    @ToDate   DATE
AS
BEGIN
    SET NOCOUNT ON;

    SELECT RTRIM(h.doc_no) AS DocNo, h.doc_date AS DocDate, h.inv_date AS InvDate,
           RTRIM(ISNULL(h.dest_place, '')) AS Destination, RTRIM(ISNULL(h.Vehicle_no, '')) AS VehicleNo,
           RTRIM(ISNULL(c.[NAME], h.carrier_code)) AS CarrierName,
           STUFF((SELECT ', ' + CAST(SUM(ISNULL(q.Kgs, 0)) AS VARCHAR(30)) + ' ' + UPPER(RTRIM(ISNULL(q.UOM, '')))
                  FROM dbo.ig_woutpassdt q
                  WHERE q.divcode = h.divcode AND q.doc_no = h.doc_no AND q.doc_date = h.doc_date
                  GROUP BY UPPER(RTRIM(ISNULL(q.UOM, ''))) ORDER BY UPPER(RTRIM(ISNULL(q.UOM, '')))
                  FOR XML PATH('')), 1, 2, '') AS Quantity,
           STUFF((SELECT DISTINCT ', ' + ISNULL(dbo.KSFN_SpinRiseScrapSales_PrintedSerial(d.inv_tye, d.inv_no, n.INVDT),
                                                RTRIM(d.inv_tye) + ' ' + RTRIM(d.inv_no))
                  FROM dbo.ig_woutpassdt d
                  OUTER APPLY (SELECT TOP 1 v.INVDT FROM dbo.IG_WINVHD v
                               WHERE v.DIVCODE = d.divcode AND v.INV_TYPE = d.inv_tye AND v.INVONO = d.inv_no
                               ORDER BY CASE WHEN v.INVDT >= h.inv_date AND v.INVDT < DATEADD(DAY, 1, h.inv_date) THEN 0 ELSE 1 END, v.INVDT DESC) n
                  WHERE d.divcode = h.divcode AND d.doc_no = h.doc_no AND d.doc_date = h.doc_date
                  FOR XML PATH('')), 1, 2, '') AS Invoices
    FROM dbo.ig_woutpasshd h
    LEFT JOIN dbo.ig_carrier c ON c.CARRIER_CODE = h.carrier_code
    WHERE h.divcode = @DivCode AND h.doc_date >= @FromDate AND h.doc_date < DATEADD(DAY, 1, @ToDate)
    ORDER BY h.doc_date DESC, TRY_CAST(h.doc_no AS INT) DESC;
END
GO

IF OBJECT_ID('dbo.KSP_SpinRiseScrapSales_Outpass_Get', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_SpinRiseScrapSales_Outpass_Get AS RETURN 0;');
GO

ALTER PROCEDURE dbo.KSP_SpinRiseScrapSales_Outpass_Get
    @DivCode VARCHAR(2),
    @DocNo   VARCHAR(8),
    @DocDate DATE
AS
BEGIN
    SET NOCOUNT ON;

    SELECT RTRIM(doc_no) AS DocNo, doc_date AS DocDate, inv_date AS InvDate, RTRIM(ISNULL(AREA_CODE, '')) AS AreaCode,
           RTRIM(ISNULL(dest_place, '')) AS Destination, RTRIM(ISNULL(carrier_code, '')) AS CarrierCode,
           RTRIM(ISNULL(Vehicle_no, '')) AS VehicleNo, ISNULL(CONVERT(VARCHAR(5), del_date, 108), '') AS RemovalTime,
           RTRIM(ISNULL(Driver_Name, '')) AS DriverName, RTRIM(ISNULL(PhoneNo, '')) AS PhoneNo,
           WbNetWt
    FROM dbo.ig_woutpasshd
    WHERE divcode = @DivCode AND doc_no = @DocNo AND doc_date = @DocDate;

    SELECT TRY_CAST(d.Sno AS INT) AS Sno, RTRIM(ISNULL(d.inv_tye, '')) AS InvType, RTRIM(ISNULL(d.inv_no, '')) AS InvNo,
           ISNULL(dbo.KSFN_SpinRiseScrapSales_PrintedSerial(d.inv_tye, d.inv_no, n.INVDT), '') AS PrintedNo,
           ISNULL((SELECT TOP 1 RTRIM(f.slname) FROM dbo.IG_WINVHD v INNER JOIN dbo.FA_SLMAS f ON f.slcode = v.PARTY_CODE
                   WHERE v.DIVCODE = d.divcode AND v.INV_TYPE = d.inv_tye AND v.INVONO = d.inv_no), '') AS PartyName,
           RTRIM(ISNULL(d.product_code, '')) AS ScrapCode, RTRIM(ISNULL(s.scrdesc, '')) AS ScrapName,
           RTRIM(ISNULL(d.UOM, '')) AS Uom, ISNULL(d.Kgs, 0) AS Qty
    FROM dbo.ig_woutpassdt d
    INNER JOIN dbo.ig_woutpasshd h ON h.divcode = d.divcode AND h.doc_no = d.doc_no AND h.doc_date = d.doc_date
    OUTER APPLY (SELECT TOP 1 v.INVDT FROM dbo.IG_WINVHD v
                 WHERE v.DIVCODE = d.divcode AND v.INV_TYPE = d.inv_tye AND v.INVONO = d.inv_no
                 ORDER BY CASE WHEN v.INVDT >= h.inv_date AND v.INVDT < DATEADD(DAY, 1, h.inv_date) THEN 0 ELSE 1 END, v.INVDT DESC) n
    LEFT JOIN dbo.ig_scraptype s ON s.divcode = d.divcode AND s.scrtyp = d.product_code
    WHERE d.divcode = @DivCode AND d.doc_no = @DocNo AND d.doc_date = @DocDate
    ORDER BY TRY_CAST(d.Sno AS INT), d.Sno;
END
GO

IF OBJECT_ID('dbo.KSP_SpinRiseScrapSales_Outpass_Save', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_SpinRiseScrapSales_Outpass_Save AS RETURN 0;');
GO

ALTER PROCEDURE dbo.KSP_SpinRiseScrapSales_Outpass_Save
    @IsNew       BIT,
    @DivCode     VARCHAR(2),
    @DocNo       VARCHAR(8)     = NULL,    -- Modify
    @DocDate     DATE,
    @InvDate     DATE           = NULL,
    @AreaCode    VARCHAR(10)    = NULL,
    @CarrierCode VARCHAR(10)    = NULL,
    @VehicleNo   VARCHAR(100)   = NULL,
    @RemovalTime VARCHAR(10)    = NULL,    -- HH:mm
    @DriverName  VARCHAR(100)   = NULL,
    @PhoneNo     VARCHAR(50)    = NULL,
    @WbNetWt     DECIMAL(14, 3) = NULL,
    @Invoices    XML            = NULL,
    @UserId      VARCHAR(5)     = NULL
AS
BEGIN
    SET NOCOUNT ON;
    SET XACT_ABORT ON;

    SET @DocNo       = LTRIM(RTRIM(ISNULL(@DocNo, '')));
    SET @AreaCode    = UPPER(LTRIM(RTRIM(ISNULL(@AreaCode, ''))));
    SET @CarrierCode = UPPER(LTRIM(RTRIM(ISNULL(@CarrierCode, ''))));
    SET @VehicleNo   = NULLIF(UPPER(LTRIM(RTRIM(@VehicleNo))), '');
    SET @RemovalTime = NULLIF(LTRIM(RTRIM(@RemovalTime)), '');
    SET @DriverName  = NULLIF(UPPER(LTRIM(RTRIM(@DriverName))), '');
    SET @PhoneNo     = NULLIF(LTRIM(RTRIM(@PhoneNo)), '');

    DECLARE @Msg NVARCHAR(500);

    BEGIN TRY
        BEGIN TRANSACTION;

        -- The same lock as the invoice save: an invoice cannot be changed while it goes on an OutPass.
        DECLARE @Lock INT, @Resource NVARCHAR(100) = N'SCRAPSALES_INVOICE_' + @DivCode;
        EXEC @Lock = sp_getapplock @Resource = @Resource, @LockMode = 'Exclusive', @LockOwner = 'Transaction', @LockTimeout = 20000;
        IF @Lock < 0 RAISERROR('Another user is saving now. Please try again.', 16, 1);

        IF @IsNew = 0 AND NOT EXISTS (SELECT 1 FROM dbo.ig_woutpasshd WHERE divcode = @DivCode AND doc_no = @DocNo AND doc_date = @DocDate)
            RAISERROR('OutPass not found.', 16, 1);
        IF @DocDate IS NULL      RAISERROR('OutPass Date is required.', 16, 1);
        IF @IsNew = 1 AND @DocDate > CAST(GETDATE() AS DATE) RAISERROR('OutPass Date cannot be later than today.', 16, 1);
        IF @InvDate IS NULL      RAISERROR('Invoice Date is required.', 16, 1);
        IF @InvDate > @DocDate   RAISERROR('Invoice Date cannot be after the OutPass Date.', 16, 1);
        IF @AreaCode = ''        RAISERROR('Area is required.', 16, 1);
        DECLARE @AreaName VARCHAR(35) = (SELECT TOP 1 LEFT(RTRIM([NAME]), 35) FROM dbo.ig_area WHERE AREA_CODE = @AreaCode);
        IF @AreaName IS NULL     RAISERROR('Invalid Area.', 16, 1);
        IF @CarrierCode = ''     RAISERROR('Carrier is required.', 16, 1);
        IF NOT EXISTS (SELECT 1 FROM dbo.ig_carrier WHERE CARRIER_CODE = @CarrierCode) RAISERROR('Invalid Carrier.', 16, 1);
        IF LEN(ISNULL(@VehicleNo, '')) > 15  RAISERROR('Vehicle No cannot exceed 15 characters.', 16, 1);
        IF LEN(ISNULL(@DriverName, '')) > 50 RAISERROR('Driver Name cannot exceed 50 characters.', 16, 1);
        IF LEN(ISNULL(@PhoneNo, '')) > 15 OR @PhoneNo LIKE '%[^0-9 +()/,-]%' RAISERROR('Please enter a valid Phone No.', 16, 1);
        IF @RemovalTime IS NOT NULL AND (@RemovalTime NOT LIKE '[0-2][0-9]:[0-5][0-9]' OR LEFT(@RemovalTime, 2) > '23')
            RAISERROR('Removal Time must be HH:mm.', 16, 1);
        IF @WbNetWt < 0 OR @WbNetWt > 999999.999 RAISERROR('Invalid Weighbridge Net Weight.', 16, 1);

        CREATE TABLE #pick (InvType VARCHAR(5) COLLATE DATABASE_DEFAULT, InvNo VARCHAR(8) COLLATE DATABASE_DEFAULT);
        INSERT INTO #pick (InvType, InvNo)
        SELECT DISTINCT UPPER(LTRIM(RTRIM(n.value('@Type', 'VARCHAR(5)')))), LTRIM(RTRIM(n.value('@No', 'VARCHAR(8)')))
        FROM @Invoices.nodes('/Invoices/I') AS t(n);
        IF NOT EXISTS (SELECT 1 FROM #pick) RAISERROR('Select at least one invoice.', 16, 1);

        DECLARE @Bad VARCHAR(20);
        SELECT TOP 1 @Bad = p.InvType + ' ' + p.InvNo FROM #pick p
        WHERE NOT EXISTS (SELECT 1 FROM dbo.IG_WINVHD h
                          WHERE h.DIVCODE = @DivCode AND h.INV_TYPE = p.InvType AND h.INVONO = p.InvNo
                            AND h.INVDT >= @InvDate AND h.INVDT < DATEADD(DAY, 1, @InvDate) AND ISNULL(h.cancelled, 'N') <> 'Y'
                            AND EXISTS (SELECT 1 FROM dbo.MasterLen m
                                        WHERE CHARINDEX(',' + LEFT(h.PARTY_CODE, 2) + ',', ',' + REPLACE(ISNULL(m.PTYPE_SCRAP, ''), ' ', '') + ',') > 0));
        IF @Bad IS NOT NULL
        BEGIN SET @Msg = CONCAT('Invoice ', @Bad, ' is not an open invoice of the selected Invoice Date.'); RAISERROR(@Msg, 16, 1); END;

        DECLARE @OtherNo VARCHAR(8);
        SELECT TOP 1 @Bad = p.InvType + ' ' + p.InvNo, @OtherNo = o.doc_no
        FROM #pick p
        INNER JOIN dbo.ig_woutpassdt o ON o.divcode = @DivCode AND o.inv_tye = p.InvType AND o.inv_no = p.InvNo
        WHERE NOT (@IsNew = 0 AND o.doc_no = @DocNo AND o.doc_date = @DocDate);
        IF @Bad IS NOT NULL
        BEGIN SET @Msg = CONCAT('Invoice ', @Bad, ' is already on OutPass ', RTRIM(@OtherNo), '.'); RAISERROR(@Msg, 16, 1); END;

        SELECT IDENTITY(INT, 1, 1) AS Sno, d.INV_TYPE AS InvType, d.INVONO AS InvNo, d.PROD_CODE AS ScrapCode,
               ISNULL(MAX(s.uom), '') AS Uom, SUM(ISNULL(d.QTY, 0)) AS Qty
        INTO #line
        FROM #pick p
        INNER JOIN dbo.IG_WINVDT d ON d.DIVCODE = @DivCode AND d.INV_TYPE = p.InvType AND d.INVONO = p.InvNo
        LEFT JOIN dbo.ig_scraptype s ON s.divcode = d.DIVCODE AND s.scrtyp = d.PROD_CODE
        GROUP BY d.INV_TYPE, d.INVONO, d.PROD_CODE
        ORDER BY d.INVONO, d.INV_TYPE, d.PROD_CODE;

        DECLARE @Lines INT = (SELECT COUNT(*) FROM #line),
                @Total DECIMAL(19, 3) = (SELECT ISNULL(SUM(Qty), 0) FROM #line WHERE UPPER(RTRIM(Uom)) IN ('KGS', 'KG'));
        IF @Lines = 0            RAISERROR('The selected invoices have no lines.', 16, 1);
        IF @Lines > 999          RAISERROR('An OutPass can have 999 lines at most.', 16, 1);
        IF @Total > 999999.999 OR EXISTS (SELECT 1 FROM #line WHERE Qty > 999999.999)
                                 RAISERROR('The quantity is too large for one OutPass.', 16, 1);

        IF @IsNew = 1
        BEGIN
            DECLARE @From DATE, @To DATE, @Next BIGINT;
            SELECT TOP 1 @From = START_DATE, @To = END_DATE FROM dbo.IG_TRANYEAR
            WHERE DIVCODE = @DivCode AND @DocDate BETWEEN START_DATE AND END_DATE;
            IF @From IS NULL     RAISERROR('Please define the Year Number for this Processing Date.', 16, 1);

            SELECT @Next = ISNULL(MAX(TRY_CAST(doc_no AS BIGINT)), 0) FROM dbo.ig_woutpasshd
            WHERE divcode = @DivCode AND doc_date BETWEEN @From AND @To;

            -- One number series for every OutPass register of the division.
            IF EXISTS (SELECT 1 FROM dbo.ig_param WHERE divcode = @DivCode AND outpassDoc_Flg = 'Y')
            BEGIN
                DECLARE @Sql NVARCHAR(MAX) = N'';
                SELECT @Sql = @Sql + N' UNION ALL SELECT TRY_CAST(' + QUOTENAME(r.NoColumn) + N' AS BIGINT) AS n FROM dbo.' + QUOTENAME(r.TableName)
                              + N' WHERE divcode = @d AND ' + QUOTENAME(r.DateColumn) + N' BETWEEN @f AND @t'
                FROM (VALUES ('ig_yarnoutpasshd', 'doc_no', 'doc_date'), ('ig_routpasshd', 'doc_no', 'doc_date'),
                             ('io_VehicleOutward', 'docno', 'VehicleOutward_Date'), ('IO_Materialoutward', 'sno', 'Date1'))
                     r (TableName, NoColumn, DateColumn)
                WHERE OBJECT_ID('dbo.' + r.TableName, 'U') IS NOT NULL;

                IF @Sql <> N''
                BEGIN
                    DECLARE @Other BIGINT;
                    SET @Sql = N'SELECT @m = ISNULL(MAX(n), 0) FROM (' + STUFF(@Sql, 1, 11, N'') + N') a';
                    EXEC sp_executesql @Sql, N'@d VARCHAR(2), @f DATE, @t DATE, @m BIGINT OUTPUT', @DivCode, @From, @To, @Other OUTPUT;
                    IF @Other > @Next SET @Next = @Other;
                END;
            END;

            SET @DocNo = CAST(@Next + 1 AS VARCHAR(8));
        END
        ELSE
        BEGIN
            DELETE FROM dbo.ig_woutpassdt WHERE divcode = @DivCode AND doc_no = @DocNo AND doc_date = @DocDate;
        END;

        DECLARE @Removal DATETIME = CASE WHEN @RemovalTime IS NULL THEN NULL
                                         ELSE CAST('18991230 ' + @RemovalTime AS DATETIME) END;
        DECLARE @Diff DECIMAL(14, 3) = CASE WHEN @WbNetWt IS NULL OR @WbNetWt = 0 OR @Total = 0 THEN NULL ELSE @Total - @WbNetWt END;

        IF @IsNew = 1
            INSERT INTO dbo.ig_woutpasshd
                (divcode, doc_no, doc_date, inv_date, dest_place, del_date, Vehicle_no, Noofproducts, packs, total_kgs,
                 carrier_code, user_id, AREA_CODE, Driver_Name, PhoneNo, WbNetWt, WBWtDiff)
            VALUES
                (@DivCode, @DocNo, @DocDate, @InvDate, @AreaName, @Removal, @VehicleNo, @Lines, 0, @Total,
                 @CarrierCode, @UserId, @AreaCode, @DriverName, @PhoneNo, @WbNetWt, @Diff);
        ELSE
            UPDATE dbo.ig_woutpasshd
               SET inv_date = @InvDate, dest_place = @AreaName, del_date = @Removal, Vehicle_no = @VehicleNo,
                   Noofproducts = @Lines, total_kgs = @Total, carrier_code = @CarrierCode, user_id = @UserId,
                   AREA_CODE = @AreaCode, Driver_Name = @DriverName, PhoneNo = @PhoneNo, WbNetWt = @WbNetWt, WBWtDiff = @Diff
             WHERE divcode = @DivCode AND doc_no = @DocNo AND doc_date = @DocDate;

        INSERT INTO dbo.ig_woutpassdt (divcode, doc_no, doc_date, Sno, inv_tye, inv_no, product_code, UOM, Kgs)
        SELECT @DivCode, @DocNo, @DocDate, CAST(Sno AS VARCHAR(3)), InvType, InvNo, ScrapCode, Uom, Qty FROM #line ORDER BY Sno;

        COMMIT TRANSACTION;
    END TRY
    BEGIN CATCH
        IF @@TRANCOUNT > 0 ROLLBACK TRANSACTION;
        THROW;
    END CATCH;

    SELECT @DocNo AS DocNo;
END
GO

IF OBJECT_ID('dbo.KSP_SpinRiseScrapSales_Outpass_Delete', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_SpinRiseScrapSales_Outpass_Delete AS RETURN 0;');
GO

ALTER PROCEDURE dbo.KSP_SpinRiseScrapSales_Outpass_Delete
    @DivCode VARCHAR(2),
    @DocNo   VARCHAR(8),
    @DocDate DATE
AS
BEGIN
    SET NOCOUNT ON;
    SET XACT_ABORT ON;

    BEGIN TRY
        BEGIN TRANSACTION;

        DECLARE @Lock INT, @Resource NVARCHAR(100) = N'SCRAPSALES_INVOICE_' + @DivCode;
        EXEC @Lock = sp_getapplock @Resource = @Resource, @LockMode = 'Exclusive', @LockOwner = 'Transaction', @LockTimeout = 20000;
        IF @Lock < 0 RAISERROR('Another user is saving now. Please try again.', 16, 1);

        IF NOT EXISTS (SELECT 1 FROM dbo.ig_woutpasshd WHERE divcode = @DivCode AND doc_no = @DocNo AND doc_date = @DocDate)
            RAISERROR('OutPass not found.', 16, 1);

        DELETE FROM dbo.ig_woutpassdt WHERE divcode = @DivCode AND doc_no = @DocNo AND doc_date = @DocDate;
        DELETE FROM dbo.ig_woutpasshd WHERE divcode = @DivCode AND doc_no = @DocNo AND doc_date = @DocDate;

        COMMIT TRANSACTION;
    END TRY
    BEGIN CATCH
        IF @@TRANCOUNT > 0 ROLLBACK TRANSACTION;
        THROW;
    END CATCH;

    SELECT @DocNo AS DocNo;
END
GO

-- ============================================================
-- Transactions\Scrap OutPass\KSP_SpinRiseScrapSales_Outpass_Print.sql
-- ============================================================
PRINT 'Transactions/Scrap OutPass/KSP_SpinRiseScrapSales_Outpass_Print.sql';
GO
/*
    KSP_SpinRiseScrapSales_Outpass_Print
    Outward Gate Pass print: CrystalReportService\Reports\ScrapSales\Transactions\ScrapOutPassReport.rpt.
    Replaces ksp_Scrap_Outpass (still used by ERP 7.4, not changed). Same column names, with:
      - one row for each stored OutPass line, with its unit (uom);
      - inv_no = the printed invoice serial (SS/00051/25-26);
      - consignee = the invoice's Delivery Address (an invoice without one, saved in ERP 7.4, shows the
        customer's address). The header shows it when the pass has one consignee; consignee_line lists
        it for each invoice;
      - uom_totals = the quantity total of each unit (quantities of different units are never added).

    Test (read-only):  EXEC dbo.KSP_SpinRiseScrapSales_Outpass_Print '01', '34', '2026-02-23'

    Re-runnable: creates a stub only when the procedure is missing, then ALTERs it.
*/
SET ANSI_NULLS ON;
SET QUOTED_IDENTIFIER ON;
GO
IF OBJECT_ID('dbo.KSP_SpinRiseScrapSales_Outpass_Print', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_SpinRiseScrapSales_Outpass_Print AS RETURN 0;');
GO

ALTER PROCEDURE dbo.KSP_SpinRiseScrapSales_Outpass_Print
    @Divcode VARCHAR(3),
    @Docno   VARCHAR(10),
    @Docdt   VARCHAR(15)          -- yyyy-MM-dd
AS
BEGIN
    SET NOCOUNT ON;

    DECLARE @Date DATE = CONVERT(DATE, @Docdt);

    -- The lines of the pass with their invoice and consignee.
    SELECT TRY_CAST(d.Sno AS INT) AS Sno,
           ISNULL(dbo.KSFN_SpinRiseScrapSales_PrintedSerial(d.inv_tye, d.inv_no, v.INVDT),
                  RTRIM(d.inv_tye) + ' ' + RTRIM(d.inv_no))                                AS Serial,
           ISNULL(v.INVDT, h.inv_date)                                                     AS InvDate,
           RTRIM(ISNULL(d.product_code, ''))                                               AS ScrapCode,
           UPPER(RTRIM(ISNULL(d.UOM, '')))                                                 AS Uom,
           CAST(ISNULL(d.Kgs, 0) AS DECIMAL(15, 3))                                        AS Qty,
           RTRIM(COALESCE(NULLIF(a.cname, ''), f.slname, v.PARTY_NAME, ''))                AS CName,
           RTRIM(ISNULL(CASE WHEN a.delcode IS NOT NULL THEN a.add1 ELSE f.add1 END, ''))  AS Add1,
           RTRIM(ISNULL(CASE WHEN a.delcode IS NOT NULL THEN a.add2 ELSE f.add2 END, ''))  AS Add2,
           RTRIM(ISNULL(CASE WHEN a.delcode IS NOT NULL THEN a.add3 ELSE f.add3 END, ''))  AS Add3,
           RTRIM(ISNULL(CASE WHEN a.delcode IS NOT NULL THEN a.city ELSE f.city END, ''))  AS City,
           RTRIM(ISNULL(CASE WHEN a.delcode IS NOT NULL THEN a.pin ELSE f.pin END, ''))    AS Pin,
           RTRIM(ISNULL(CASE WHEN a.delcode IS NOT NULL THEN a.Phone ELSE f.phone1 END, '')) AS Phone1,
           CASE WHEN a.delcode IS NOT NULL THEN '' ELSE RTRIM(ISNULL(f.phone2, '')) END    AS Phone2,
           RTRIM(ISNULL(CASE WHEN a.delcode IS NOT NULL THEN a.gstinno ELSE f.gstinno END, ''))           AS Gstin,
           RTRIM(ISNULL(CASE WHEN a.delcode IS NOT NULL THEN a.gststatecode ELSE f.gststatecode END, '')) AS StateCode,
           RTRIM(ISNULL(f.country, ''))                                                    AS Country,
           RTRIM(ISNULL(s.scrdesc, ''))                                                    AS Descr,
           RTRIM(ISNULL(s.HSN, ''))                                                        AS Hsn
    INTO #line
    FROM dbo.ig_woutpasshd h
    INNER JOIN dbo.ig_woutpassdt d ON d.divcode = h.divcode AND d.doc_no = h.doc_no AND d.doc_date = h.doc_date
    OUTER APPLY (SELECT TOP 1 x.INVDT, x.PARTY_CODE, x.PARTY_NAME, x.Del_Code FROM dbo.IG_WINVHD x
                 WHERE x.DIVCODE = d.divcode AND x.INV_TYPE = d.inv_tye AND x.INVONO = d.inv_no
                 ORDER BY CASE WHEN x.INVDT >= h.inv_date AND x.INVDT < DATEADD(DAY, 1, h.inv_date) THEN 0 ELSE 1 END, x.INVDT DESC) v
    LEFT JOIN dbo.FA_SLMAS f ON f.slcode = v.PARTY_CODE
    OUTER APPLY (SELECT TOP 1 y.* FROM dbo.ig_deladd y WHERE y.slcode = v.PARTY_CODE AND y.delcode = v.Del_Code) a
    LEFT JOIN dbo.ig_scraptype s ON s.divcode = d.divcode AND s.scrtyp = d.product_code
    WHERE h.divcode = @Divcode AND h.doc_no = @Docno AND h.doc_date >= @Date AND h.doc_date < DATEADD(DAY, 1, @Date);

    DECLARE @Consignees INT =
        (SELECT COUNT(*) FROM (SELECT DISTINCT CName, Add1, Add2, Add3, City, Pin, Gstin FROM #line) x);

    DECLARE @Totals VARCHAR(500) = STUFF((SELECT CHAR(10) + FORMAT(SUM(Qty), 'N3', 'en-US') + ' ' + Uom
                                          FROM #line GROUP BY Uom ORDER BY Uom
                                          FOR XML PATH(''), TYPE).value('.', 'VARCHAR(500)'), 1, 1, '');

    SELECT h.doc_no, h.doc_date, l.InvDate AS inv_date, RTRIM(ISNULL(h.Vehicle_no, '')) AS vehicle_no,
           0 AS packs, CAST(ISNULL(h.total_kgs, 0) AS DECIMAL(15, 3)) AS total_kgs,
           CAST(l.Serial AS VARCHAR(30)) AS inv_no,
           p.add1, p.add2, p.add3, p.city, p.pincode, p.phone1, p.phone2, p.fax, p.email, p.webaddr,
           p.div_printname, p.div_unitname, ar.[NAME] AS area, cr.[NAME] AS carrier, 0 AS spack_no, 0 AS epack_no,
           CAST(CASE WHEN @Consignees = 1 THEN l.CName ELSE 'AS LISTED FOR EACH INVOICE' END AS VARCHAR(100)) AS slname,
           CASE WHEN @Consignees = 1 THEN l.Add1 ELSE '' END   AS sadd1,
           CASE WHEN @Consignees = 1 THEN l.Add2 ELSE '' END   AS sadd2,
           CASE WHEN @Consignees = 1 THEN l.Add3 ELSE '' END   AS sadd3,
           CASE WHEN @Consignees = 1 THEN l.Pin ELSE '' END    AS spin,
           CASE WHEN @Consignees = 1 THEN l.City ELSE '' END   AS scity,
           CASE WHEN @Consignees = 1 THEN ISNULL(st.[NAME], '') ELSE '' END AS sstate,
           CASE WHEN @Consignees = 1 THEN l.Country ELSE '' END AS scountry,
           CASE WHEN @Consignees = 1 THEN l.Phone1 ELSE '' END AS sphone1,
           CASE WHEN @Consignees = 1 THEN l.Phone2 ELSE '' END AS sphone2,
           0 AS invpacks, l.Qty AS invkgs, 0 AS lotcode, l.Descr AS [description],
           p.div_logo, p.mark_mail, p.iso_logo, p.cinno, p.gstinno,
           CASE WHEN @Consignees = 1 THEN l.Gstin ELSE '' END     AS sup_gstinno,
           CASE WHEN @Consignees = 1 THEN l.StateCode ELSE '' END AS sup_stcode,
           l.Hsn AS hsn, '' AS abbr,
           l.Uom AS uom,
           CAST(@Totals AS VARCHAR(500)) AS uom_totals,
           CAST(CONCAT('Consignee: ', l.CName,
                       CASE WHEN l.Add1 <> '' THEN ', ' + l.Add1 ELSE '' END,
                       CASE WHEN l.Add2 <> '' THEN ', ' + l.Add2 ELSE '' END,
                       CASE WHEN l.Add3 <> '' THEN ', ' + l.Add3 ELSE '' END,
                       CASE WHEN l.City <> '' THEN ', ' + l.City ELSE '' END,
                       CASE WHEN l.Pin <> '' THEN ' - ' + l.Pin ELSE '' END,
                       CASE WHEN st.[NAME] IS NOT NULL THEN ', ' + RTRIM(st.[NAME]) + ' (' + l.StateCode + ')' ELSE '' END,
                       CASE WHEN l.Gstin <> '' THEN '. GSTIN ' + l.Gstin ELSE '' END) AS VARCHAR(500)) AS consignee_line
    FROM dbo.ig_woutpasshd h
    INNER JOIN #line l ON 1 = 1
    INNER JOIN dbo.pp_divmas p ON p.divcode = h.divcode
    LEFT JOIN dbo.ig_area ar ON ar.area_code = h.area_code
    LEFT JOIN dbo.ig_carrier cr ON cr.carrier_code = h.carrier_code
    OUTER APPLY (SELECT TOP 1 x.[NAME] FROM dbo.IG_STATE x WHERE x.gststatecode = l.StateCode) st
    WHERE h.divcode = @Divcode AND h.doc_no = @Docno AND h.doc_date >= @Date AND h.doc_date < DATEADD(DAY, 1, @Date)
    ORDER BY l.Serial, l.Sno;
END
GO

-- ============================================================
-- Transactions\KSP_SpinRiseScrapSales_OpenYearNumbering.sql
-- ============================================================
PRINT 'Transactions/KSP_SpinRiseScrapSales_OpenYearNumbering.sql';
GO
/*
    KSP_SpinRiseScrapSales_OpenYearNumbering  —  ADDS DATA (IG_DOCCONTROL rows only).
    The invoice numbering rows of a financial year. For every division and every financial year of
    IG_TRANYEAR that is current or later, each scrap Invoice Type with a numbering row in an earlier
    year and none in this one gets a row copied from the latest earlier year, with the last numbers 0
    (the first invoice of year 26 is 26000001). Existing rows are never changed.

    Run it for every new financial year (after the year is defined in IG_TRANYEAR) and on every
    deployment: the deploy script calls it. Re-runnable: a second run adds nothing.
    (@Today replaces the server date in tests only.)

    Test:  EXEC dbo.KSP_SpinRiseScrapSales_OpenYearNumbering          -- lists the rows it added
*/
IF OBJECT_ID('dbo.KSP_SpinRiseScrapSales_OpenYearNumbering', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_SpinRiseScrapSales_OpenYearNumbering AS RETURN 0;');
GO

ALTER PROCEDURE dbo.KSP_SpinRiseScrapSales_OpenYearNumbering
    @Today DATE = NULL
AS
BEGIN
    SET NOCOUNT ON;
    SET XACT_ABORT ON;

    DECLARE @AsOn DATE = ISNULL(@Today, CAST(GETDATE() AS DATE));

    BEGIN TRANSACTION;

    -- Financial years still open, oldest first, so a year can copy the one added just before it.
    SELECT IDENTITY(INT, 1, 1) AS Id, y.DIVCODE, y.YEAR_CODE, y.START_DATE
    INTO #year
    FROM dbo.IG_TRANYEAR y
    WHERE y.END_DATE >= @AsOn
    ORDER BY y.START_DATE, y.DIVCODE;

    SELECT TOP 0 DIVCODE, YEAR_NO, DOC_REF, DESCRIPTION INTO #added FROM dbo.ig_doccontrol;

    DECLARE @Id INT = 1, @Div VARCHAR(2), @Year VARCHAR(2), @Start DATETIME;
    WHILE @Id <= (SELECT ISNULL(MAX(Id), 0) FROM #year)
    BEGIN
        SELECT @Div = DIVCODE, @Year = YEAR_CODE, @Start = START_DATE FROM #year WHERE Id = @Id;

        INSERT INTO dbo.ig_doccontrol
            (DIVCODE, YEAR_NO, DOC_TYPE, DOC_REF, DESCRIPTION, START_NO, LAST_NO, DocNoGrp, Cex_LastNo, CexNoGrp, DIVGRP, DIVLASTNO, Doc_Prefix, DocNO)
        OUTPUT inserted.DIVCODE, inserted.YEAR_NO, inserted.DOC_REF, inserted.DESCRIPTION INTO #added
        SELECT c.DIVCODE, @Year, c.DOC_TYPE, c.DOC_REF, c.DESCRIPTION, c.START_NO, 0, c.DocNoGrp, 0, c.CexNoGrp, c.DIVGRP, 0, c.Doc_Prefix, 0
        FROM dbo.ig_doccontrol c
        INNER JOIN dbo.IG_INVTYPE t ON t.DIVCODE = c.DIVCODE AND t.INV_TYPE = c.DOC_REF
        WHERE c.DIVCODE = @Div AND c.DOC_TYPE = 'I'
          AND (t.[DESCRIPTION] LIKE '%SCRAP%' OR t.[DESCRIPTION] LIKE '%SPARES%'
               OR t.[DESCRIPTION] LIKE '%SERVICE%' OR t.[DESCRIPTION] LIKE '%SECONDARY%')
          -- the latest earlier year that has a row for this type
          AND c.YEAR_NO = (SELECT TOP 1 p.YEAR_NO FROM dbo.ig_doccontrol p
                           INNER JOIN dbo.IG_TRANYEAR py ON py.DIVCODE = p.DIVCODE AND py.YEAR_CODE = p.YEAR_NO
                           WHERE p.DIVCODE = c.DIVCODE AND p.DOC_TYPE = 'I' AND p.DOC_REF = c.DOC_REF AND py.START_DATE < @Start
                           ORDER BY py.START_DATE DESC)
          AND NOT EXISTS (SELECT 1 FROM dbo.ig_doccontrol n
                          WHERE n.DIVCODE = c.DIVCODE AND n.YEAR_NO = @Year AND n.DOC_TYPE = 'I' AND n.DOC_REF = c.DOC_REF);

        SET @Id += 1;
    END;

    COMMIT TRANSACTION;

    SELECT DIVCODE, YEAR_NO, DOC_REF, DESCRIPTION FROM #added ORDER BY YEAR_NO, DIVCODE, DOC_REF;
END
GO

-- ============================================================
-- HouseKeeping\Parameter\KSP_SpinRiseScrapSales_Parameter_Get.sql
-- ============================================================
PRINT 'HouseKeeping/Parameter/KSP_SpinRiseScrapSales_Parameter_Get.sql';
GO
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

-- ============================================================
-- HouseKeeping\Parameter\KSP_SpinRiseScrapSales_Parameter_Save.sql
-- ============================================================
PRINT 'HouseKeeping/Parameter/KSP_SpinRiseScrapSales_Parameter_Save.sql';
GO
/*
    KSP_SpinRiseScrapSales_Parameter_Save
    Scrap Sales > House Keeping > Parameter. Table dbo.ig_wparam, one row for each division.
    One procedure for Add (@IsNew = 1) and Modify (@IsNew = 0).

    ERP 7.4 rules kept: Add only when the division has no row; there is no Delete; the E-Invoice URL
    is required when E-Invoice is Yes.
    Checks added: the division exists; Yes / No values; rounding 0, 1 or 2 decimal places; the URL
    starts with http:// or https://, has no spaces and fits 100 characters.

    The rounding of the old levies (cess, BED, AED, IT, surcharge, ...) is not on the screen: a new
    row stores 0 and Modify leaves the stored values. Other columns of the table are not touched.

    Needs 00_ig_wparam_Add_Columns and Transactions\00_Transaction_Add_Columns (TcsPer_NoPan).

    Change 29-Nov-2026 (QA): TCS % for a buyer without PAN (blank = the Scrap Rate TCS % applies).

    Re-runnable: creates a stub only when the procedure is missing, then ALTERs it.
*/
IF OBJECT_ID('dbo.KSP_SpinRiseScrapSales_Parameter_Save', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_SpinRiseScrapSales_Parameter_Save AS RETURN 0;');
GO

ALTER PROCEDURE dbo.KSP_SpinRiseScrapSales_Parameter_Save
    @IsNew             BIT,
    @DivCode           VARCHAR(10),
    @InvNoEdit         VARCHAR(5),
    @AssessableRound   INT,
    @TaxRound          INT,
    @CgstRound         INT,
    @SgstRound         INT,
    @IgstRound         INT,
    @TcsRound          INT,
    @InvoiceTotalRound INT,
    @TaxAddForTcs      VARCHAR(5),
    @TaxIncludesTcs    VARCHAR(5),
    @PackingForTax     VARCHAR(5),
    @PackingForTcs     VARCHAR(5),
    @EInvoice          VARCHAR(5),
    @EInvoiceUrl       VARCHAR(500) = NULL,
    @TcsPerNoPan       DECIMAL(9, 3) = NULL,
    @OthersForTax      VARCHAR(5)    = NULL,    -- NULL = leave as stored (No when new)
    @StockCheck        VARCHAR(5)    = NULL,
    @WbTolerancePer    DECIMAL(9, 3) = NULL
AS
BEGIN
    SET NOCOUNT ON;

    SET @DivCode        = LTRIM(RTRIM(ISNULL(@DivCode, '')));
    SET @InvNoEdit      = UPPER(LTRIM(RTRIM(ISNULL(@InvNoEdit, ''))));
    SET @TaxAddForTcs   = UPPER(LTRIM(RTRIM(ISNULL(@TaxAddForTcs, ''))));
    SET @TaxIncludesTcs = UPPER(LTRIM(RTRIM(ISNULL(@TaxIncludesTcs, ''))));
    SET @PackingForTax  = UPPER(LTRIM(RTRIM(ISNULL(@PackingForTax, ''))));
    SET @PackingForTcs  = UPPER(LTRIM(RTRIM(ISNULL(@PackingForTcs, ''))));
    SET @EInvoice       = UPPER(LTRIM(RTRIM(ISNULL(@EInvoice, ''))));
    SET @EInvoiceUrl    = NULLIF(LTRIM(RTRIM(@EInvoiceUrl)), '');
    SET @OthersForTax   = NULLIF(UPPER(LTRIM(RTRIM(@OthersForTax))), '');
    SET @StockCheck     = NULLIF(UPPER(LTRIM(RTRIM(@StockCheck))), '');

    IF @DivCode = '' OR LEN(@DivCode) > 2 OR NOT EXISTS (SELECT 1 FROM dbo.PP_DIVMAS WHERE DIVCODE = @DivCode)
                                  BEGIN RAISERROR('Division not found.', 16, 1); RETURN; END;
    IF @InvNoEdit      NOT IN ('Y', 'N') BEGIN RAISERROR('Select Yes or No for Invoice No Editable.', 16, 1); RETURN; END;
    IF @TaxAddForTcs   NOT IN ('Y', 'N') BEGIN RAISERROR('Select Yes or No for Tax Amount to be Added for TCS.', 16, 1); RETURN; END;
    IF @TaxIncludesTcs NOT IN ('Y', 'N') BEGIN RAISERROR('Select Yes or No for Tax Amount Includes TCS Amount.', 16, 1); RETURN; END;
    IF @PackingForTax  NOT IN ('Y', 'N') BEGIN RAISERROR('Select Yes or No for Packing Charges Added for Tax.', 16, 1); RETURN; END;
    IF @PackingForTcs  NOT IN ('Y', 'N') BEGIN RAISERROR('Select Yes or No for Packing Charges Added for TCS.', 16, 1); RETURN; END;
    IF @EInvoice       NOT IN ('Y', 'N') BEGIN RAISERROR('Select Yes or No for E-Invoice.', 16, 1); RETURN; END;

    IF EXISTS (SELECT 1 FROM (VALUES (@AssessableRound), (@TaxRound), (@CgstRound), (@SgstRound), (@IgstRound),
                                     (@TcsRound), (@InvoiceTotalRound)) v(r)
               WHERE v.r IS NULL OR v.r NOT IN (0, 1, 2))
        BEGIN RAISERROR('Rounding must be 0, 1 or 2 decimal places.', 16, 1); RETURN; END;

    IF @EInvoice = 'Y' AND @EInvoiceUrl IS NULL
        BEGIN RAISERROR('E-Invoice URL should not be empty.', 16, 1); RETURN; END;
    IF LEN(@EInvoiceUrl) > 100
        BEGIN RAISERROR('E-Invoice URL cannot exceed 100 characters.', 16, 1); RETURN; END;
    IF @EInvoiceUrl IS NOT NULL
       AND (@EInvoiceUrl LIKE '% %' OR (@EInvoiceUrl NOT LIKE 'http://_%' AND @EInvoiceUrl NOT LIKE 'https://_%'))
        BEGIN RAISERROR('E-Invoice URL should start with http:// or https:// and have no spaces.', 16, 1); RETURN; END;

    IF @TcsPerNoPan < 0 OR @TcsPerNoPan > 100 OR @TcsPerNoPan <> ROUND(@TcsPerNoPan, 2)
        BEGIN RAISERROR('TCS %% for a buyer without PAN must be between 0 and 100 with up to 2 decimals.', 16, 1); RETURN; END;

    IF @OthersForTax NOT IN ('Y', 'N') BEGIN RAISERROR('Select Yes or No for Others Added for Tax.', 16, 1); RETURN; END;
    IF @StockCheck NOT IN ('Y', 'N')   BEGIN RAISERROR('Select Yes or No for Check Scrap Stock.', 16, 1); RETURN; END;
    IF @WbTolerancePer < 0 OR @WbTolerancePer > 100 OR @WbTolerancePer <> ROUND(@WbTolerancePer, 2)
        BEGIN RAISERROR('Weighbridge Tolerance %% must be between 0 and 100 with up to 2 decimals.', 16, 1); RETURN; END;

    BEGIN TRY
        BEGIN TRANSACTION;

        DECLARE @Exists BIT = CASE WHEN EXISTS (SELECT 1 FROM dbo.ig_wparam WITH (UPDLOCK, HOLDLOCK) WHERE divcode = @DivCode)
                                   THEN 1 ELSE 0 END;

        IF @IsNew = 1
        BEGIN
            IF @Exists = 1 RAISERROR('Parameter already exists for this division. Use Modify.', 16, 1);

            INSERT INTO dbo.ig_wparam
                (divcode, InvNoEdit, Assvall_Roff, Cess_Roff, Bed_Roff, Aed_Roff, Edu_Roff, Tax_Roff, Hscess_Roff,
                 InvTot_Roff, TCS_Roff, ECONTCS_Roff, HSONTCS_Roff, IT_Roff, ITSC_Roff, Surcharge_Roff,
                 tax_add_tcs_flg, Cgst_Roff, Sgst_Roff, Igst_Roff, Tax_incl_Tcs_Amt,
                 EInvoice_Btn, EInvoice_URL, PackCharge_Add_Tax, PackCharge_Add_Tcs, TcsPer_NoPan,
                 OthersCharge_Add_Tax, ScrapStockCheck, WbTolerancePer)
            VALUES
                (@DivCode, @InvNoEdit, @AssessableRound, 0, 0, 0, 0, @TaxRound, 0,
                 @InvoiceTotalRound, @TcsRound, 0, 0, 0, 0, 0,
                 @TaxAddForTcs, @CgstRound, @SgstRound, @IgstRound, @TaxIncludesTcs,
                 @EInvoice, @EInvoiceUrl, @PackingForTax, @PackingForTcs, @TcsPerNoPan,
                 ISNULL(@OthersForTax, 'N'), ISNULL(@StockCheck, 'N'), @WbTolerancePer);
        END
        ELSE
        BEGIN
            IF @Exists = 0 RAISERROR('Parameter not found for this division.', 16, 1);

            UPDATE dbo.ig_wparam
               SET InvNoEdit = @InvNoEdit, Assvall_Roff = @AssessableRound, Tax_Roff = @TaxRound,
                   Cgst_Roff = @CgstRound, Sgst_Roff = @SgstRound, Igst_Roff = @IgstRound,
                   TCS_Roff = @TcsRound, InvTot_Roff = @InvoiceTotalRound,
                   tax_add_tcs_flg = @TaxAddForTcs, Tax_incl_Tcs_Amt = @TaxIncludesTcs,
                   PackCharge_Add_Tax = @PackingForTax, PackCharge_Add_Tcs = @PackingForTcs,
                   EInvoice_Btn = @EInvoice, EInvoice_URL = @EInvoiceUrl, TcsPer_NoPan = @TcsPerNoPan,
                   OthersCharge_Add_Tax = ISNULL(@OthersForTax, OthersCharge_Add_Tax),
                   ScrapStockCheck = ISNULL(@StockCheck, ScrapStockCheck), WbTolerancePer = @WbTolerancePer
             WHERE divcode = @DivCode;
        END;

        COMMIT TRANSACTION;
    END TRY
    BEGIN CATCH
        IF @@TRANCOUNT > 0 ROLLBACK TRANSACTION;
        THROW;
    END CATCH;

    SELECT @DivCode AS DivCode;
END
GO

-- ============================================================
-- Queries\Invoice Details\KSP_SpinRiseScrapSales_Query_InvoiceDetails.sql
-- ============================================================
PRINT 'Queries/Invoice Details/KSP_SpinRiseScrapSales_Query_InvoiceDetails.sql';
GO
/*
    KSP_SpinRiseScrapSales_Query_InvoiceDetails
    Scrap Sales > Queries > Invoice Details (ERP 7.4 Invoice Details screen): the invoices of one
    invoice type within an invoice number range and a customer range.

    Result 1: the invoices. Result 2: the quantity of each invoice per unit (UOM of the Scrap Type);
    quantities of different units are never added together.

    Change 29-Nov-2026 (QA): invoices of the login financial year only (invoice numbers restart
    every year); quantity per unit instead of one quantity.

    Change 30-Nov-2026 (QA): each invoice carries its printed serial (needs KSFN_SpinRiseScrapSales_PrintedSerial).

    Only the invoices of the logged-in division and of scrap customers (MasterLen.PTYPE_SCRAP).
    Cancelled invoices are listed and marked.

    Test (read-only):
        EXEC dbo.KSP_SpinRiseScrapSales_Query_InvoiceDetails '01', 'SS', '25000001', '25999999', 'D3A0001', 'D7Z9999', '2025-04-01', '2026-03-31'

    Re-runnable: creates a stub only when the procedure is missing, then ALTERs it.
*/
IF OBJECT_ID('dbo.KSP_SpinRiseScrapSales_Query_InvoiceDetails', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_SpinRiseScrapSales_Query_InvoiceDetails AS RETURN 0;');
GO

ALTER PROCEDURE dbo.KSP_SpinRiseScrapSales_Query_InvoiceDetails
    @DivCode   VARCHAR(2),
    @InvType   VARCHAR(10),
    @FromInvNo VARCHAR(20),
    @ToInvNo   VARCHAR(20),
    @FromParty VARCHAR(20),
    @ToParty   VARCHAR(20),
    @FromDate  DATE,
    @ToDate    DATE
AS
BEGIN
    SET NOCOUNT ON;

    SET @InvType   = UPPER(LTRIM(RTRIM(ISNULL(@InvType, ''))));
    SET @FromInvNo = UPPER(LTRIM(RTRIM(ISNULL(@FromInvNo, ''))));
    SET @ToInvNo   = UPPER(LTRIM(RTRIM(ISNULL(@ToInvNo, ''))));
    SET @FromParty = UPPER(LTRIM(RTRIM(ISNULL(@FromParty, ''))));
    SET @ToParty   = UPPER(LTRIM(RTRIM(ISNULL(@ToParty, ''))));

    IF @InvType = ''           BEGIN RAISERROR('Invoice Type is required.', 16, 1); RETURN; END;
    IF @FromInvNo = ''         BEGIN RAISERROR('From Invoice No is required.', 16, 1); RETURN; END;
    IF @ToInvNo = ''           BEGIN RAISERROR('To Invoice No is required.', 16, 1); RETURN; END;
    IF @FromParty = ''         BEGIN RAISERROR('From Customer is required.', 16, 1); RETURN; END;
    IF @ToParty = ''           BEGIN RAISERROR('To Customer is required.', 16, 1); RETURN; END;
    IF @FromInvNo > @ToInvNo   BEGIN RAISERROR('From Invoice No must be less than or equal to To Invoice No.', 16, 1); RETURN; END;
    IF @FromParty > @ToParty   BEGIN RAISERROR('From Customer ID must be less than or equal to To Customer ID.', 16, 1); RETURN; END;

    IF @FromDate IS NULL OR @ToDate IS NULL OR @FromDate > @ToDate
                               BEGIN RAISERROR('Financial year is required.', 16, 1); RETURN; END;

    SELECT
        h.INVONO, h.INV_TYPE, h.DIVCODE, h.INVDT, h.PARTY_CODE, h.PARTY_NAME, h.TOTALAMT, h.cancelled
    INTO #inv
    FROM dbo.ig_winvhd h
    WHERE h.DIVCODE = @DivCode
      AND h.INV_TYPE = @InvType
      AND h.INVDT >= @FromDate AND h.INVDT < DATEADD(DAY, 1, @ToDate)
      AND h.INVONO BETWEEN @FromInvNo AND @ToInvNo
      AND h.PARTY_CODE BETWEEN @FromParty AND @ToParty
      AND EXISTS (SELECT 1 FROM dbo.MasterLen m
                  WHERE CHARINDEX(',' + LEFT(h.PARTY_CODE, 2) + ',', ',' + REPLACE(ISNULL(m.PTYPE_SCRAP, ''), ' ', '') + ',') > 0);

    SELECT
        RTRIM(h.INVONO)                                          AS InvNo,
        RTRIM(h.INV_TYPE)                                        AS InvType,
        dbo.KSFN_SpinRiseScrapSales_PrintedSerial(h.INV_TYPE, h.INVONO, h.INVDT) AS PrintedNo,
        h.INVDT                                                  AS InvDate,
        RTRIM(ISNULL(h.PARTY_CODE, ''))                          AS PartyCode,
        RTRIM(COALESCE(f.slname, h.PARTY_NAME, ''))              AS PartyName,
        ISNULL(h.TOTALAMT, 0)                                    AS TotalAmount,
        CAST(CASE WHEN ISNULL(h.cancelled, 'N') = 'Y' THEN 1 ELSE 0 END AS BIT) AS Cancelled
    FROM #inv h
    LEFT JOIN dbo.FA_SLMAS f ON f.slcode = h.PARTY_CODE
    ORDER BY h.INVONO;

    SELECT RTRIM(h.INVONO)                                       AS InvNo,
           UPPER(RTRIM(ISNULL(s.UOM, '')))                       AS Uom,
           SUM(ISNULL(d.QTY, 0))                                 AS Qty
    FROM #inv h
    INNER JOIN dbo.ig_winvdt d ON d.DIVCODE = h.DIVCODE AND d.INV_TYPE = h.INV_TYPE AND d.INVONO = h.INVONO
    LEFT JOIN dbo.ig_scraptype s ON s.DIVCODE = d.DIVCODE AND s.SCRTYP = d.PROD_CODE
    GROUP BY h.INVONO, UPPER(RTRIM(ISNULL(s.UOM, '')))
    ORDER BY h.INVONO, Uom;
END
GO

-- ============================================================
-- Queries\Invoice Details\KSP_SpinRiseScrapSales_Query_InvoiceLines.sql
-- ============================================================
PRINT 'Queries/Invoice Details/KSP_SpinRiseScrapSales_Query_InvoiceLines.sql';
GO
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

-- ============================================================
-- Setup\Delivery Address\KSP_SpinRiseScrapSales_Customer_Lookup.sql
-- ============================================================
PRINT 'Setup/Delivery Address/KSP_SpinRiseScrapSales_Customer_Lookup.sql';
GO
/*
    KSP_SpinRiseScrapSales_Customer_Lookup
    Scrap Sales > Setup > Delivery Address - Customer dropdown.

    Replaces the VB "Customer Listing":
      Call GetPartyType("SCRAP", "slcode")   -> MasterLen.PTYPE_SCRAP, e.g. 'D3,D7'
      select slcode, slname, Add1, City from fa_slmas where slcode like 'D3%' or slcode like 'D7%'
    Only active ledgers are listed. When PTYPE_SCRAP is empty no ledger is listed.

    Change 28-Nov-2026: the fallback that listed every 'D' ledger when PTYPE_SCRAP is empty is removed
    (FA_SLMAS also holds the ledgers of other modules).

    Change 29-Nov-2026 (QA): an inactive customer is not listed (either active flag off); the
    Supplier Type is returned, because an Unregistered customer needs no GST Number / PAN.

    Test:  EXEC KSP_SpinRiseScrapSales_Customer_Lookup

    Re-runnable: creates a stub only when the procedure is missing, then ALTERs it.
*/
IF OBJECT_ID('dbo.KSP_SpinRiseScrapSales_Customer_Lookup', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_SpinRiseScrapSales_Customer_Lookup AS RETURN 0;');
GO

ALTER PROCEDURE dbo.KSP_SpinRiseScrapSales_Customer_Lookup
AS
BEGIN
    SET NOCOUNT ON;

    DECLARE @Types VARCHAR(200);
    SELECT TOP 1 @Types = RTRIM(ISNULL(PTYPE_SCRAP, '')) FROM dbo.MasterLen;
    SET @Types = NULLIF(REPLACE(ISNULL(@Types, ''), ' ', ''), '');

    -- Split the comma list into prefixes (SQL 2016 has STRING_SPLIT, but keep it 2012-safe).
    DECLARE @Prefix TABLE (P VARCHAR(20));
    -- No scrap party types defined: no customer (ledgers of other modules are never offered).
    IF @Types IS NOT NULL
    BEGIN
        DECLARE @Xml XML = CAST('<p>' + REPLACE(@Types, ',', '</p><p>') + '</p>' AS XML);
        INSERT INTO @Prefix (P)
        SELECT x.v.value('.', 'VARCHAR(20)') FROM @Xml.nodes('/p') AS x(v)
        WHERE x.v.value('.', 'VARCHAR(20)') <> '';
    END;

    SELECT
        RTRIM(s.slcode)               AS Code,
        RTRIM(ISNULL(s.slname, ''))   AS Name,
        CASE WHEN UPPER(ISNULL(s.supptype, 'R')) = 'U' THEN 'U' ELSE 'R' END AS SuppType
    FROM dbo.fa_slmas s
    WHERE ISNULL(s.active, 'Y') = 'Y'
      AND ISNULL(s.isactive, 'Y') <> 'N'
      AND EXISTS (SELECT 1 FROM @Prefix p WHERE s.slcode LIKE p.P + '%')
    ORDER BY s.slname;
END
GO

-- ============================================================
-- Setup\Delivery Address\KSP_SpinRiseScrapSales_DeliveryAddress_Save.sql
-- ============================================================
PRINT 'Setup/Delivery Address/KSP_SpinRiseScrapSales_DeliveryAddress_Save.sql';
GO
/*
    KSP_SpinRiseScrapSales_DeliveryAddress_Save
    Scrap Sales > Setup > Delivery Address (legacy VB6 Deladd.frm, ModuleMenu mnu_DelAdd, module 15).
    Table dbo.ig_deladd - shared by every division; key slcode + delcode.

    One procedure for Add (@IsNew = 1, @DelCode ignored) and Modify (@IsNew = 0) - both write the
    same columns. Replaces the VB inline save:
      customer   : select slcode, slname from FA_SLMAS where slcode = '<code>'
                   (customer list: fa_slmas where slcode like the IG MasterLen.PTYPE_SCRAP prefixes)
      next ID    : select max(CAST(substring(delcode,3,5) AS NUMERIC)) from ig_deladd where delcode like 'DA%'
                   -> 'DA' + the next number, 3 digits at least (DA001, DA010, DA889)
      company    : select Cname from ig_deladd where Cname = '<name>' and slcode = '<customer>'
                   -> "The company name already exists this customer"
      save       : recordset AddNew / update of SLCODE, SLNAME, CNAME, ADD1-3, CITY, PIN, delcode,
                   TINNO, CSTNO, Phone, gststatecode, gstinno, Pan
    Rules from VB: Customer, Company Name, GST State and GST Number are required; GST Number is
    15 characters (2 digits, 5 letters, 4 digits, 1 letter, 3 more); PAN is required, 10
    characters (5 letters, 4 digits, 1 letter); PIN is 6 digits.
    Returns one row: DelCode = the saved Delivery ID.

    Test (writes a row):  EXEC KSP_SpinRiseScrapSales_DeliveryAddress_Save @IsNew=1, @SlCode='D3A0001',
                              @CompanyName='TEST COMPANY', @GstStateCode='33', @GstinNo='33AAQFT1209G1ZB', @Pan='AAQFT1209G'

    Re-runnable: creates a stub only when the procedure is missing, then ALTERs it.

    Change 27-Nov-2026: PIN is stored as 6 digits without a space (e-invoice / e-way bill); the GST Number must
    start with the selected GST State code and carry the PAN in characters 3 - 12; the Delivery ID is
    numbered under an application lock.

    Change 28-Nov-2026: an address is added or modified only for a customer of the scrap party
    types (MasterLen.PTYPE_SCRAP).

    Change 29-Nov-2026 (QA): GST Number and PAN are required only for a Registered customer. For an
    Unregistered customer they may stay blank (the address the database creates with the customer
    has none); a value that is entered is still checked.

    Change 28-Nov-2026: TIN No. and CST No. are removed from the screen. This procedure no longer
    writes Tinno and Cstno: values already stored stay.
*/
IF OBJECT_ID('dbo.KSP_SpinRiseScrapSales_DeliveryAddress_Save', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_SpinRiseScrapSales_DeliveryAddress_Save AS RETURN 0;');
GO

ALTER PROCEDURE dbo.KSP_SpinRiseScrapSales_DeliveryAddress_Save
    @IsNew        BIT,
    @SlCode       VARCHAR(10),
    @DelCode      VARCHAR(12)  = NULL,
    @CompanyName  VARCHAR(100),
    @Add1         VARCHAR(100) = NULL,
    @Add2         VARCHAR(100) = NULL,
    @Add3         VARCHAR(100) = NULL,
    @City         VARCHAR(50)  = NULL,
    @Pin          VARCHAR(20)  = NULL,
    @Phone        VARCHAR(20)  = NULL,
    @GstStateCode VARCHAR(5),
    @GstinNo      VARCHAR(20),
    @Pan          VARCHAR(20),
    @UserId       VARCHAR(5)   = NULL
AS
BEGIN
    SET NOCOUNT ON;

    SET @SlCode       = UPPER(LTRIM(RTRIM(ISNULL(@SlCode, ''))));
    SET @DelCode      = UPPER(LTRIM(RTRIM(ISNULL(@DelCode, ''))));
    SET @CompanyName  = UPPER(LTRIM(RTRIM(ISNULL(@CompanyName, ''))));
    SET @Add1         = NULLIF(LTRIM(RTRIM(@Add1)), '');
    SET @Add2         = NULLIF(LTRIM(RTRIM(@Add2)), '');
    SET @Add3         = NULLIF(LTRIM(RTRIM(@Add3)), '');
    SET @City         = NULLIF(UPPER(LTRIM(RTRIM(@City))), '');
    SET @Pin          = NULLIF(REPLACE(LTRIM(RTRIM(@Pin)), ' ', ''), '');
    SET @Phone        = NULLIF(LTRIM(RTRIM(@Phone)), '');
    SET @GstStateCode = LTRIM(RTRIM(ISNULL(@GstStateCode, '')));
    SET @GstinNo      = NULLIF(UPPER(LTRIM(RTRIM(@GstinNo))), '');
    SET @Pan          = NULLIF(UPPER(LTRIM(RTRIM(@Pan))), '');

    IF @IsNew = 0 AND NOT EXISTS (SELECT 1 FROM dbo.ig_deladd WHERE slcode = @SlCode AND delcode = @DelCode)
                                     BEGIN RAISERROR('Delivery Address not found.', 16, 1); RETURN; END;

    DECLARE @SlName VARCHAR(100), @Unregistered BIT;
    SELECT @SlName = RTRIM(slname),
           @Unregistered = CASE WHEN UPPER(ISNULL(supptype, 'R')) = 'U' THEN 1 ELSE 0 END
    FROM dbo.fa_slmas WHERE slcode = @SlCode;

    IF @SlCode = ''                  BEGIN RAISERROR('Customer is required.', 16, 1); RETURN; END;
    IF @SlName IS NULL               BEGIN RAISERROR('Invalid Customer.', 16, 1); RETURN; END;
    -- Only a scrap party type (MasterLen PTYPE_SCRAP).
    IF NOT EXISTS (SELECT 1 FROM dbo.MasterLen
                                  WHERE CHARINDEX(',' + LEFT(@SlCode, 2) + ',', ',' + REPLACE(ISNULL(PTYPE_SCRAP, ''), ' ', '') + ',') > 0)
                                     BEGIN RAISERROR('Invalid Customer. Select a scrap customer.', 16, 1); RETURN; END;
    IF @CompanyName = ''             BEGIN RAISERROR('Company Name is required.', 16, 1); RETURN; END;
    IF LEN(@CompanyName) > 70        BEGIN RAISERROR('Company Name cannot exceed 70 characters.', 16, 1); RETURN; END;
    IF LEN(ISNULL(@Add1, '')) > 70 OR LEN(ISNULL(@Add2, '')) > 70 OR LEN(ISNULL(@Add3, '')) > 70
                                     BEGIN RAISERROR('Address lines cannot exceed 70 characters.', 16, 1); RETURN; END;
    IF LEN(ISNULL(@City, '')) > 30   BEGIN RAISERROR('City cannot exceed 30 characters.', 16, 1); RETURN; END;
    IF @Pin IS NOT NULL AND (LEN(@Pin) <> 6 OR @Pin LIKE '%[^0-9]%')
                                     BEGIN RAISERROR('Please enter a valid PIN Code.', 16, 1); RETURN; END;
    IF LEN(ISNULL(@Phone, '')) > 15  BEGIN RAISERROR('Phone cannot exceed 15 characters.', 16, 1); RETURN; END;
    IF @GstStateCode = ''            BEGIN RAISERROR('GST State is required.', 16, 1); RETURN; END;
    IF NOT EXISTS (SELECT 1 FROM dbo.IG_STATE WHERE gststatecode = @GstStateCode)
                                     BEGIN RAISERROR('Invalid GST State.', 16, 1); RETURN; END;
    IF @GstinNo IS NULL AND @Unregistered = 0
                                     BEGIN RAISERROR('GST Number is required.', 16, 1); RETURN; END;
    IF LEN(@GstinNo) <> 15 OR @GstinNo NOT LIKE '[0-9][0-9][A-Z][A-Z][A-Z][A-Z][A-Z][0-9][0-9][0-9][0-9][A-Z][0-9A-Z][0-9A-Z][0-9A-Z]'
                                     BEGIN RAISERROR('GST Number should be 15 characters: 2 digits, 5 letters, 4 digits, 1 letter and 3 more.', 16, 1); RETURN; END;
    IF @Pan IS NULL AND @Unregistered = 0
                                     BEGIN RAISERROR('PAN is required.', 16, 1); RETURN; END;
    IF LEN(@Pan) <> 10 OR @Pan NOT LIKE '[A-Z][A-Z][A-Z][A-Z][A-Z][0-9][0-9][0-9][0-9][A-Z]'
                                     BEGIN RAISERROR('PAN should be 10 characters: 5 letters, 4 digits and 1 letter.', 16, 1); RETURN; END;
    IF LEFT(@GstinNo, 2) <> RIGHT('00' + @GstStateCode, 2)
    BEGIN RAISERROR('GST Number must start with the code of the selected GST State (%s).', 16, 1, @GstStateCode); RETURN; END;
    IF SUBSTRING(@GstinNo, 3, 10) <> @Pan
                                     BEGIN RAISERROR('Characters 3 to 12 of the GST Number must be the same as the PAN.', 16, 1); RETURN; END;

    IF EXISTS (SELECT 1 FROM dbo.ig_deladd
               WHERE slcode = @SlCode AND UPPER(RTRIM(cname)) = @CompanyName
                 AND (@IsNew = 1 OR delcode <> @DelCode))
    BEGIN RAISERROR('Company Name already exists for this Customer.', 16, 1); RETURN; END;

    BEGIN TRY
        BEGIN TRANSACTION;

        IF @IsNew = 1
        BEGIN
            DECLARE @Lock INT;
            EXEC @Lock = sp_getapplock @Resource = 'SCRAPSALES_DELIVERYADDRESS_ID', @LockMode = 'Exclusive', @LockOwner = 'Transaction', @LockTimeout = 15000;
            IF @Lock < 0 RAISERROR('Another user is saving now. Please try again.', 16, 1);

            DECLARE @Next INT;
            SELECT @Next = ISNULL(MAX(CASE WHEN delcode LIKE 'DA%' AND LEN(delcode) > 2
                                                AND SUBSTRING(delcode, 3, 10) NOT LIKE '%[^0-9]%'
                                           THEN CAST(SUBSTRING(delcode, 3, 10) AS INT) END), 0) + 1
            FROM dbo.ig_deladd;

            SET @DelCode = 'DA' + CASE WHEN @Next < 1000 THEN RIGHT('000' + CAST(@Next AS VARCHAR(10)), 3)
                                       ELSE CAST(@Next AS VARCHAR(10)) END;

            INSERT INTO dbo.ig_deladd
                (slcode, slname, cname, add1, add2, add3, city, pin, delcode,
                 Phone, gstinno, gststatecode, Pan)
            VALUES
                (@SlCode, @SlName, @CompanyName, @Add1, @Add2, @Add3, @City, @Pin, @DelCode,
                 @Phone, @GstinNo, @GstStateCode, @Pan);
        END
        ELSE
        BEGIN
            UPDATE dbo.ig_deladd
               SET slname       = @SlName,
                   cname        = @CompanyName,
                   add1         = @Add1,
                   add2         = @Add2,
                   add3         = @Add3,
                   city         = @City,
                   pin          = @Pin,
                   Phone        = @Phone,
                   gstinno      = @GstinNo,
                   gststatecode = @GstStateCode,
                   Pan          = @Pan
             WHERE slcode = @SlCode AND delcode = @DelCode;
        END;

        COMMIT TRANSACTION;
    END TRY
    BEGIN CATCH
        IF @@TRANCOUNT > 0 ROLLBACK TRANSACTION;
        THROW;
    END CATCH;

    SELECT @DelCode AS DelCode;
END
GO

-- ============================================================
-- Setup\Invoice Type\KSP_SpinRiseScrapSales_TcsAccount_Lookup.sql
-- ============================================================
PRINT 'Setup/Invoice Type/KSP_SpinRiseScrapSales_TcsAccount_Lookup.sql';
GO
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

-- ============================================================
-- Setup\Invoice Type\KSP_SpinRiseScrapSales_InvoiceType_Add.sql
-- ============================================================
PRINT 'Setup/Invoice Type/KSP_SpinRiseScrapSales_InvoiceType_Add.sql';
GO
/*
    KSP_SpinRiseScrapSales_InvoiceType_Add
    Scrap Sales > Setup > Invoice Type (legacy VB6 InvType.frm, ModuleMenu mnucomm, module 15).
    Table dbo.IG_INVTYPE - one set per division; number control in dbo.IG_DOCCONTROL (DOC_TYPE 'I').

    Replaces the VB inline Add:
      save           : recordset AddNew of every Invoice Specification and FA (account) field,
                       divcode, user_id, entdate (today), zero_accept_flg Y / N
      number control : INSERT INTO IG_DOCCONTROL VALUES(divcode, YearNo, 'I', code, description, 1, 0,
                       DocNoGrp, CexNoGrp, 0, divgrp, 0, 0, 0)
    YearNo is the VB login's year: SELECT YEAR_CODE FROM IG_TRANYEAR WHERE <today> BETWEEN START_DATE AND END_DATE.
    The IG_DOCCONTROL insert names its columns (the VB relied on column order, which on this
    database's column layout puts the CEX group into Cex_LastNo).
    Rules from the VB Save: ID (2), Invoice Category (D / E / C / T / P / J), name, every Yes / No
    choice, CGST / SGST / IGST accounts, Document No. Group and CEX Document No. Group are required;
    the Division Document No. Group is required only when IG_PARAM.DIVGRP_NOGEN_FLG = 'Y'.
    Accounts must exist in fa_glmas, the Transaction ID in fa_tcmas (TC_CODE is DECIMAL(2,0)),
    Invoice Group references in IG_CEXINVTYPE of the same division.

    Test (writes rows):  EXEC KSP_SpinRiseScrapSales_InvoiceType_Add @DivCode='01', @Code='ZZ', @Description='TEST TYPE',
                             @InvCat='D', @DocNoGrp=99, @CexNoGrp=99, @CgstAc='<gl>', @SgstAc='<gl>', @IgstAc='<gl>', @UserId='KSL'

    Re-runnable: creates a stub only when the procedure is missing, then ALTERs it.

    Change 30-Nov-2026 (QA): TCS A/c only a TCS payable account (KSFN_SpinRiseScrapSales_IsTcsPayableAc).

    Change 27-Nov-2026: TCS A/c is required on a scrap Invoice Type while a current or future Scrap Rate of the
    division carries a TCS %.
*/
IF OBJECT_ID('dbo.KSP_SpinRiseScrapSales_InvoiceType_Add', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_SpinRiseScrapSales_InvoiceType_Add AS RETURN 0;');
GO

ALTER PROCEDURE dbo.KSP_SpinRiseScrapSales_InvoiceType_Add
    @DivCode          VARCHAR(5),
    @Code             VARCHAR(10),
    @Description      VARCHAR(100),
    @InvCat           VARCHAR(5),
    @CexRefCy         VARCHAR(10)  = NULL,
    @CexRefCsy        VARCHAR(10)  = NULL,
    @CexRefNcsy       VARCHAR(10)  = NULL,
    @DocNoGrp         INT          = NULL,
    @CexNoGrp         INT          = NULL,
    @DivGrp           VARCHAR(10)  = NULL,
    @TcCode           INT          = 0,
    @Declaration      VARCHAR(300) = NULL,
    @FinalInvoice     VARCHAR(5)   = 'N',
    @FaTransfer       VARCHAR(5)   = 'N',
    @Duty             VARCHAR(5)   = 'N',
    @Cess             VARCHAR(5)   = 'N',
    @Tax              VARCHAR(5)   = 'N',
    @Charity          VARCHAR(5)   = 'N',
    @EduCess          VARCHAR(5)   = 'N',
    @HsCess           VARCHAR(5)   = 'N',
    @HandlingCharges  VARCHAR(5)   = 'N',
    @ZeroAcceptFlg    VARCHAR(5)   = 'N',
    @SaleAcL          VARCHAR(10)  = NULL,
    @SaleAcIs         VARCHAR(10)  = NULL,
    @CgstAc           VARCHAR(10)  = NULL,
    @SgstAc           VARCHAR(10)  = NULL,
    @IgstAc           VARCHAR(10)  = NULL,
    @TcsAc            VARCHAR(10)  = NULL,
    @EConTcsAc        VARCHAR(10)  = NULL,
    @HsOnTcsAc        VARCHAR(10)  = NULL,
    @PackingChargesAc VARCHAR(10)  = NULL,
    @HandAc           VARCHAR(10)  = NULL,
    @AdjustmentAc     VARCHAR(10)  = NULL,
    @ItAc             VARCHAR(10)  = NULL,
    @ItscAc           VARCHAR(10)  = NULL,
    @FreightAc        VARCHAR(10)  = NULL,
    @InsAc            VARCHAR(10)  = NULL,
    @RndoffAc         VARCHAR(10)  = NULL,
    @OthersAc         VARCHAR(10)  = NULL,
    @TaxAc            VARCHAR(10)  = NULL,
    @LscAc            VARCHAR(10)  = NULL,
    @CstAc            VARCHAR(10)  = NULL,
    @CessAcL          VARCHAR(10)  = NULL,
    @CessAcIs         VARCHAR(10)  = NULL,
    @EduCessAc        VARCHAR(10)  = NULL,
    @HsCessAc         VARCHAR(10)  = NULL,
    @BedAcL           VARCHAR(10)  = NULL,
    @BedAcIs          VARCHAR(10)  = NULL,
    @AedAcL           VARCHAR(10)  = NULL,
    @AedAcIs          VARCHAR(10)  = NULL,
    @CharityAcL       VARCHAR(10)  = NULL,
    @CharityAcIs      VARCHAR(10)  = NULL,
    @Are1Ac           VARCHAR(10)  = NULL,
    @Are1RgAc         VARCHAR(10)  = NULL,
    @UserId           VARCHAR(5)   = NULL
AS
BEGIN
    SET NOCOUNT ON;

    SET @DivCode     = LTRIM(RTRIM(ISNULL(@DivCode, '')));
    SET @Code        = UPPER(LTRIM(RTRIM(ISNULL(@Code, ''))));
    SET @Description = UPPER(LTRIM(RTRIM(ISNULL(@Description, ''))));
    SET @InvCat      = UPPER(LTRIM(RTRIM(ISNULL(@InvCat, ''))));
    SET @CexRefCy    = NULLIF(UPPER(LTRIM(RTRIM(@CexRefCy))), '');
    SET @CexRefCsy   = NULLIF(UPPER(LTRIM(RTRIM(@CexRefCsy))), '');
    SET @CexRefNcsy  = NULLIF(UPPER(LTRIM(RTRIM(@CexRefNcsy))), '');
    SET @DivGrp      = NULLIF(UPPER(LTRIM(RTRIM(@DivGrp))), '');
    SET @TcCode      = ISNULL(@TcCode, 0);
    SET @Declaration = NULLIF(LTRIM(RTRIM(@Declaration)), '');
    SET @FinalInvoice    = UPPER(LTRIM(RTRIM(ISNULL(@FinalInvoice, ''))));
    SET @FaTransfer      = UPPER(LTRIM(RTRIM(ISNULL(@FaTransfer, ''))));
    SET @Duty            = UPPER(LTRIM(RTRIM(ISNULL(@Duty, ''))));
    SET @Cess            = UPPER(LTRIM(RTRIM(ISNULL(@Cess, ''))));
    SET @Tax             = UPPER(LTRIM(RTRIM(ISNULL(@Tax, ''))));
    SET @Charity         = UPPER(LTRIM(RTRIM(ISNULL(@Charity, ''))));
    SET @EduCess         = UPPER(LTRIM(RTRIM(ISNULL(@EduCess, ''))));
    SET @HsCess          = UPPER(LTRIM(RTRIM(ISNULL(@HsCess, ''))));
    SET @HandlingCharges = UPPER(LTRIM(RTRIM(ISNULL(@HandlingCharges, ''))));
    SET @ZeroAcceptFlg   = UPPER(LTRIM(RTRIM(ISNULL(@ZeroAcceptFlg, ''))));
    SET @SaleAcL         = NULLIF(LTRIM(RTRIM(@SaleAcL)), '');
    SET @SaleAcIs        = NULLIF(LTRIM(RTRIM(@SaleAcIs)), '');
    SET @CgstAc          = NULLIF(LTRIM(RTRIM(@CgstAc)), '');
    SET @SgstAc          = NULLIF(LTRIM(RTRIM(@SgstAc)), '');
    SET @IgstAc          = NULLIF(LTRIM(RTRIM(@IgstAc)), '');
    SET @TcsAc           = NULLIF(LTRIM(RTRIM(@TcsAc)), '');
    SET @EConTcsAc       = NULLIF(LTRIM(RTRIM(@EConTcsAc)), '');
    SET @HsOnTcsAc       = NULLIF(LTRIM(RTRIM(@HsOnTcsAc)), '');
    SET @PackingChargesAc= NULLIF(LTRIM(RTRIM(@PackingChargesAc)), '');
    SET @HandAc          = NULLIF(LTRIM(RTRIM(@HandAc)), '');
    SET @AdjustmentAc    = NULLIF(LTRIM(RTRIM(@AdjustmentAc)), '');
    SET @ItAc            = NULLIF(LTRIM(RTRIM(@ItAc)), '');
    SET @ItscAc          = NULLIF(LTRIM(RTRIM(@ItscAc)), '');
    SET @FreightAc       = NULLIF(LTRIM(RTRIM(@FreightAc)), '');
    SET @InsAc           = NULLIF(LTRIM(RTRIM(@InsAc)), '');
    SET @RndoffAc        = NULLIF(LTRIM(RTRIM(@RndoffAc)), '');
    SET @OthersAc        = NULLIF(LTRIM(RTRIM(@OthersAc)), '');
    SET @TaxAc           = NULLIF(LTRIM(RTRIM(@TaxAc)), '');
    SET @LscAc           = NULLIF(LTRIM(RTRIM(@LscAc)), '');
    SET @CstAc           = NULLIF(LTRIM(RTRIM(@CstAc)), '');
    SET @CessAcL         = NULLIF(LTRIM(RTRIM(@CessAcL)), '');
    SET @CessAcIs        = NULLIF(LTRIM(RTRIM(@CessAcIs)), '');
    SET @EduCessAc       = NULLIF(LTRIM(RTRIM(@EduCessAc)), '');
    SET @HsCessAc        = NULLIF(LTRIM(RTRIM(@HsCessAc)), '');
    SET @BedAcL          = NULLIF(LTRIM(RTRIM(@BedAcL)), '');
    SET @BedAcIs         = NULLIF(LTRIM(RTRIM(@BedAcIs)), '');
    SET @AedAcL          = NULLIF(LTRIM(RTRIM(@AedAcL)), '');
    SET @AedAcIs         = NULLIF(LTRIM(RTRIM(@AedAcIs)), '');
    SET @CharityAcL      = NULLIF(LTRIM(RTRIM(@CharityAcL)), '');
    SET @CharityAcIs     = NULLIF(LTRIM(RTRIM(@CharityAcIs)), '');
    SET @Are1Ac          = NULLIF(LTRIM(RTRIM(@Are1Ac)), '');
    SET @Are1RgAc        = NULLIF(LTRIM(RTRIM(@Are1RgAc)), '');

    IF @DivCode = ''                  BEGIN RAISERROR('Division is required.', 16, 1); RETURN; END;
    IF @Code = ''                     BEGIN RAISERROR('Invoice Type ID is required.', 16, 1); RETURN; END;
    IF LEN(@Code) > 2                 BEGIN RAISERROR('Invoice Type ID cannot exceed 2 characters.', 16, 1); RETURN; END;
    IF @Description = ''              BEGIN RAISERROR('Invoice Type Name is required.', 16, 1); RETURN; END;
    IF LEN(@Description) > 50         BEGIN RAISERROR('Invoice Type Name cannot exceed 50 characters.', 16, 1); RETURN; END;
    IF @InvCat NOT IN ('D', 'E', 'C', 'T', 'P', 'J')
                                      BEGIN RAISERROR('Invoice Category is required.', 16, 1); RETURN; END;
    IF @FinalInvoice NOT IN ('Y', 'N')      BEGIN RAISERROR('Final Invoice is required.', 16, 1); RETURN; END;
    IF @FaTransfer NOT IN ('Y', 'N')        BEGIN RAISERROR('FA Transfer is required.', 16, 1); RETURN; END;
    IF @Duty NOT IN ('Y', 'N')              BEGIN RAISERROR('Duty is required.', 16, 1); RETURN; END;
    IF @Cess NOT IN ('Y', 'N')              BEGIN RAISERROR('Cess is required.', 16, 1); RETURN; END;
    IF @Tax NOT IN ('Y', 'N')               BEGIN RAISERROR('Tax is required.', 16, 1); RETURN; END;
    IF @Charity NOT IN ('Y', 'N')           BEGIN RAISERROR('Charity is required.', 16, 1); RETURN; END;
    IF @EduCess NOT IN ('Y', 'N')           BEGIN RAISERROR('Edu. Cess is required.', 16, 1); RETURN; END;
    IF @HsCess NOT IN ('Y', 'N')            BEGIN RAISERROR('HS Cess is required.', 16, 1); RETURN; END;
    IF @HandlingCharges NOT IN ('Y', 'N')   BEGIN RAISERROR('Handling Charges is required.', 16, 1); RETURN; END;
    IF @ZeroAcceptFlg NOT IN ('Y', 'N')     BEGIN RAISERROR('Zero Value allowed for Invoice is required.', 16, 1); RETURN; END;
    IF @CgstAc IS NULL                BEGIN RAISERROR('CGST A/c is required.', 16, 1); RETURN; END;
    IF @SgstAc IS NULL                BEGIN RAISERROR('SGST A/c is required.', 16, 1); RETURN; END;
    IF @IgstAc IS NULL                BEGIN RAISERROR('IGST A/c is required.', 16, 1); RETURN; END;
    IF @DocNoGrp IS NULL              BEGIN RAISERROR('Document No. Group is required.', 16, 1); RETURN; END;
    IF @CexNoGrp IS NULL              BEGIN RAISERROR('CEX Document No. Group is required.', 16, 1); RETURN; END;
    IF @DivGrp IS NULL AND EXISTS (SELECT 1 FROM dbo.IG_PARAM WHERE DIVCODE = @DivCode AND ISNULL(DIVGRP_NOGEN_FLG, 'N') = 'Y')
                                      BEGIN RAISERROR('Division Document No. Group is required.', 16, 1); RETURN; END;
    IF LEN(ISNULL(@DivGrp, '')) > 2   BEGIN RAISERROR('Division Document No. Group cannot exceed 2 characters.', 16, 1); RETURN; END;
    IF @TcCode < 0 OR @TcCode > 99    BEGIN RAISERROR('Transaction ID must be between 0 and 99.', 16, 1); RETURN; END;
    IF @TcCode > 0 AND NOT EXISTS (SELECT 1 FROM dbo.fa_tcmas WHERE tc = @TcCode)
                                      BEGIN RAISERROR('Invalid Transaction ID.', 16, 1); RETURN; END;

    -- TCS applies: a scrap Invoice Type (named SCRAP, or with scrap invoices) needs the TCS A/c.
    IF @TcsAc IS NULL
       AND (@Description LIKE '%SCRAP%'
            OR EXISTS (SELECT 1 FROM dbo.ig_winvhd WHERE DIVCODE = @DivCode AND INV_TYPE = @Code))
       AND EXISTS (SELECT 1 FROM dbo.IG_SCRAPRATE
                   WHERE divcode = @DivCode AND ISNULL(TCS_per, 0) > 0
                     AND to_yearmon >= YEAR(GETDATE()) * 100 + MONTH(GETDATE()))
                                      BEGIN RAISERROR('TCS A/c is required because a Scrap Rate of this division has TCS.', 16, 1); RETURN; END;

    -- Invoice Group references must be groups of the same division (VB lookup on ig_cexinvtype).
    IF (@CexRefCy IS NOT NULL AND NOT EXISTS (SELECT 1 FROM dbo.IG_CEXINVTYPE WHERE DIVCODE = @DivCode AND CEX_INVTYPE = @CexRefCy))
       OR (@CexRefCsy IS NOT NULL AND NOT EXISTS (SELECT 1 FROM dbo.IG_CEXINVTYPE WHERE DIVCODE = @DivCode AND CEX_INVTYPE = @CexRefCsy))
       OR (@CexRefNcsy IS NOT NULL AND NOT EXISTS (SELECT 1 FROM dbo.IG_CEXINVTYPE WHERE DIVCODE = @DivCode AND CEX_INVTYPE = @CexRefNcsy))
                                      BEGIN RAISERROR('Invalid Invoice Group reference.', 16, 1); RETURN; END;

    IF @TcsAc IS NOT NULL AND dbo.KSFN_SpinRiseScrapSales_IsTcsPayableAc(@TcsAc) = 0
                                      BEGIN RAISERROR('TCS A/c must be a TCS payable (output) account, not an input or other account.', 16, 1); RETURN; END;

    -- Every account must exist in fa_glmas (VB: Glcode Listing lookup).
    DECLARE @Gl TABLE (Seq INT, Label VARCHAR(40), GlCode VARCHAR(10));
    INSERT INTO @Gl (Seq, Label, GlCode) VALUES
        (1, 'Sales A/c Local', @SaleAcL),
        (2, 'Sales A/c Inter State', @SaleAcIs),
        (3, 'CGST A/c', @CgstAc),
        (4, 'SGST A/c', @SgstAc),
        (5, 'IGST A/c', @IgstAc),
        (6, 'TCS A/c', @TcsAc),
        (7, 'EC on TCS A/c', @EConTcsAc),
        (8, 'HS on TCS A/c', @HsOnTcsAc),
        (9, 'Packing Charges A/c', @PackingChargesAc),
        (10, 'Handling Charges A/c', @HandAc),
        (11, 'Adjustment A/c', @AdjustmentAc),
        (12, 'IT A/c', @ItAc),
        (13, 'IT SC A/c', @ItscAc),
        (14, 'Freight A/c', @FreightAc),
        (15, 'Insurance A/c', @InsAc),
        (16, 'Round Off A/c', @RndoffAc),
        (17, 'Others A/c', @OthersAc),
        (18, 'Tax A/c', @TaxAc),
        (19, 'Surcharge A/c', @LscAc),
        (20, 'CST A/c', @CstAc),
        (21, 'Cess A/c Local', @CessAcL),
        (22, 'Cess A/c Inter State', @CessAcIs),
        (23, 'Edu. Cess A/c', @EduCessAc),
        (24, 'HS Cess A/c', @HsCessAc),
        (25, 'B.E.D A/c Local', @BedAcL),
        (26, 'B.E.D A/c Inter State', @BedAcIs),
        (27, 'A.E.D A/c Local', @AedAcL),
        (28, 'A.E.D A/c Inter State', @AedAcIs),
        (29, 'Charity A/c Local', @CharityAcL),
        (30, 'Charity A/c Inter State', @CharityAcIs),
        (31, 'ARE1 A/c', @Are1Ac),
        (32, 'ARE1 RG23C A/c', @Are1RgAc);
    DECLARE @BadGl VARCHAR(40);
    SELECT TOP 1 @BadGl = g.Label FROM @Gl g
    WHERE g.GlCode IS NOT NULL AND NOT EXISTS (SELECT 1 FROM dbo.fa_glmas m WHERE RTRIM(m.glcode) = g.GlCode)
    ORDER BY g.Seq;
    IF @BadGl IS NOT NULL             BEGIN RAISERROR('Invalid %s.', 16, 1, @BadGl); RETURN; END;

    IF EXISTS (SELECT 1 FROM dbo.IG_INVTYPE WHERE DIVCODE = @DivCode AND INV_TYPE = @Code)
    BEGIN RAISERROR('Invoice Type ID already exists.', 16, 1); RETURN; END;

    DECLARE @YearNo VARCHAR(2);
    SELECT TOP 1 @YearNo = RTRIM(CAST(YEAR_CODE AS VARCHAR(10)))
    FROM dbo.IG_TRANYEAR
    WHERE DIVCODE = @DivCode AND CAST(GETDATE() AS DATE) BETWEEN START_DATE AND END_DATE;

    IF @YearNo IS NULL
    BEGIN RAISERROR('Year Number is not defined for today''s date.', 16, 1); RETURN; END;

    BEGIN TRY
        BEGIN TRANSACTION;

        INSERT INTO dbo.IG_INVTYPE
            (DIVCODE, INV_TYPE, DESCRIPTION, INV_CAT,
             CEX_REF_CY, CEX_REF_CSY, CEX_REF_NCSY, DocNoGrp, CexNogrp,
             DIVGRP, TC_CODE, DECLARATION, FINAL_INVOICE, FA_TRANSFER,
             DUTY, CESS, TAX, CHARITY, EDUCESS,
             hscess, HandlingCharges, zero_accept_flg, SALE_AC_L, SALE_AC_IS,
             CGST_AC, SGST_AC, IGST_AC, TCS_AC, EConTCSAC,
             HSonTCSAC, Packing_Charges_AC, Hand_ACc, AdjustmentAC, ITAC,
             ITSCAC, FREIGHT_AC, INS_AC, RNDOFF_AC, OTHERS_AC,
             TAX_AC, LSC_AC, CST_AC, CESS_AC_L, CESS_AC_IS,
             EDUCess_AC, HSCess_AC, BED_AC_L, BED_AC_IS, AED_AC_L,
             AED_AC_IS, CHARITY_AC_L, CHARITY_AC_IS, ARE1_AC, ARE1RG_AC,
             USER_ID, ENTDATE)
        VALUES
            (@DivCode, @Code, @Description, @InvCat,
             @CexRefCy, @CexRefCsy, @CexRefNcsy, @DocNoGrp, @CexNoGrp,
             @DivGrp, @TcCode, @Declaration, @FinalInvoice, @FaTransfer,
             @Duty, @Cess, @Tax, @Charity, @EduCess,
             @HsCess, @HandlingCharges, @ZeroAcceptFlg, @SaleAcL, @SaleAcIs,
             @CgstAc, @SgstAc, @IgstAc, @TcsAc, @EConTcsAc,
             @HsOnTcsAc, @PackingChargesAc, @HandAc, @AdjustmentAc, @ItAc,
             @ItscAc, @FreightAc, @InsAc, @RndoffAc, @OthersAc,
             @TaxAc, @LscAc, @CstAc, @CessAcL, @CessAcIs,
             @EduCessAc, @HsCessAc, @BedAcL, @BedAcIs, @AedAcL,
             @AedAcIs, @CharityAcL, @CharityAcIs, @Are1Ac, @Are1RgAc,
             @UserId, CAST(GETDATE() AS DATE));

        IF NOT EXISTS (SELECT 1 FROM dbo.IG_DOCCONTROL
                       WHERE DIVCODE = @DivCode AND YEAR_NO = @YearNo AND DOC_TYPE = 'I' AND DOC_REF = @Code)
            INSERT INTO dbo.IG_DOCCONTROL
                (DIVCODE, YEAR_NO, DOC_TYPE, DOC_REF, DESCRIPTION, START_NO, LAST_NO,
                 DocNoGrp, Cex_LastNo, CexNoGrp, DIVGRP, DIVLASTNO, Doc_Prefix, DocNO)
            VALUES
                (@DivCode, @YearNo, 'I', @Code, @Description, 1, 0,
                 @DocNoGrp, 0, @CexNoGrp, @DivGrp, 0, NULL, 0);

        COMMIT TRANSACTION;
    END TRY
    BEGIN CATCH
        IF @@TRANCOUNT > 0 ROLLBACK TRANSACTION;
        THROW;
    END CATCH;
END
GO

-- ============================================================
-- Setup\Invoice Type\KSP_SpinRiseScrapSales_InvoiceType_Update.sql
-- ============================================================
PRINT 'Setup/Invoice Type/KSP_SpinRiseScrapSales_InvoiceType_Update.sql';
GO
/*
    KSP_SpinRiseScrapSales_InvoiceType_Update
    Scrap Sales > Setup > Invoice Type (legacy VB6 InvType.frm, ModuleMenu mnucomm, module 15).
    Table dbo.IG_INVTYPE - one set per division; number control in dbo.IG_DOCCONTROL (DOC_TYPE 'I').

    Replaces the VB inline Modify: every field except the ID is saved, then
      Update ig_doccontrol set divgrp, cexNogrp, docnogrp where doc_ref = <code> and year_no = <year>
      SELECT DOC_TYPE, MAX(LAST_NO), MAX(CEX_LASTNO) FROM IG_DOCCONTROL WHERE <year> AND DOC_TYPE IN ('B','C','I','E')
             AND <division> AND cexNogrp = <group> AND docnogrp = <group> GROUP BY DOC_TYPE
      UPDATE IG_DOCCONTROL SET LAST_NO, CEX_LASTNO WHERE DOC_TYPE = <each> AND doc_ref = <code> AND <year>
    Same rules as KSP_SpinRiseScrapSales_InvoiceType_Add.

    Test (changes rows):  EXEC KSP_SpinRiseScrapSales_InvoiceType_Update @DivCode='01', @Code='ZZ', ... (as _Add)

    Re-runnable: creates a stub only when the procedure is missing, then ALTERs it.

    Change 30-Nov-2026 (QA): TCS A/c only a TCS payable account (KSFN_SpinRiseScrapSales_IsTcsPayableAc).

    Change 27-Nov-2026: TCS A/c is required on a scrap Invoice Type while a current or future Scrap Rate of the
    division carries a TCS %.
*/
IF OBJECT_ID('dbo.KSP_SpinRiseScrapSales_InvoiceType_Update', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_SpinRiseScrapSales_InvoiceType_Update AS RETURN 0;');
GO

ALTER PROCEDURE dbo.KSP_SpinRiseScrapSales_InvoiceType_Update
    @DivCode          VARCHAR(5),
    @Code             VARCHAR(10),
    @Description      VARCHAR(100),
    @InvCat           VARCHAR(5),
    @CexRefCy         VARCHAR(10)  = NULL,
    @CexRefCsy        VARCHAR(10)  = NULL,
    @CexRefNcsy       VARCHAR(10)  = NULL,
    @DocNoGrp         INT          = NULL,
    @CexNoGrp         INT          = NULL,
    @DivGrp           VARCHAR(10)  = NULL,
    @TcCode           INT          = 0,
    @Declaration      VARCHAR(300) = NULL,
    @FinalInvoice     VARCHAR(5)   = 'N',
    @FaTransfer       VARCHAR(5)   = 'N',
    @Duty             VARCHAR(5)   = 'N',
    @Cess             VARCHAR(5)   = 'N',
    @Tax              VARCHAR(5)   = 'N',
    @Charity          VARCHAR(5)   = 'N',
    @EduCess          VARCHAR(5)   = 'N',
    @HsCess           VARCHAR(5)   = 'N',
    @HandlingCharges  VARCHAR(5)   = 'N',
    @ZeroAcceptFlg    VARCHAR(5)   = 'N',
    @SaleAcL          VARCHAR(10)  = NULL,
    @SaleAcIs         VARCHAR(10)  = NULL,
    @CgstAc           VARCHAR(10)  = NULL,
    @SgstAc           VARCHAR(10)  = NULL,
    @IgstAc           VARCHAR(10)  = NULL,
    @TcsAc            VARCHAR(10)  = NULL,
    @EConTcsAc        VARCHAR(10)  = NULL,
    @HsOnTcsAc        VARCHAR(10)  = NULL,
    @PackingChargesAc VARCHAR(10)  = NULL,
    @HandAc           VARCHAR(10)  = NULL,
    @AdjustmentAc     VARCHAR(10)  = NULL,
    @ItAc             VARCHAR(10)  = NULL,
    @ItscAc           VARCHAR(10)  = NULL,
    @FreightAc        VARCHAR(10)  = NULL,
    @InsAc            VARCHAR(10)  = NULL,
    @RndoffAc         VARCHAR(10)  = NULL,
    @OthersAc         VARCHAR(10)  = NULL,
    @TaxAc            VARCHAR(10)  = NULL,
    @LscAc            VARCHAR(10)  = NULL,
    @CstAc            VARCHAR(10)  = NULL,
    @CessAcL          VARCHAR(10)  = NULL,
    @CessAcIs         VARCHAR(10)  = NULL,
    @EduCessAc        VARCHAR(10)  = NULL,
    @HsCessAc         VARCHAR(10)  = NULL,
    @BedAcL           VARCHAR(10)  = NULL,
    @BedAcIs          VARCHAR(10)  = NULL,
    @AedAcL           VARCHAR(10)  = NULL,
    @AedAcIs          VARCHAR(10)  = NULL,
    @CharityAcL       VARCHAR(10)  = NULL,
    @CharityAcIs      VARCHAR(10)  = NULL,
    @Are1Ac           VARCHAR(10)  = NULL,
    @Are1RgAc         VARCHAR(10)  = NULL,
    @UserId           VARCHAR(5)   = NULL
AS
BEGIN
    SET NOCOUNT ON;

    SET @DivCode     = LTRIM(RTRIM(ISNULL(@DivCode, '')));
    SET @Code        = UPPER(LTRIM(RTRIM(ISNULL(@Code, ''))));
    SET @Description = UPPER(LTRIM(RTRIM(ISNULL(@Description, ''))));
    SET @InvCat      = UPPER(LTRIM(RTRIM(ISNULL(@InvCat, ''))));
    SET @CexRefCy    = NULLIF(UPPER(LTRIM(RTRIM(@CexRefCy))), '');
    SET @CexRefCsy   = NULLIF(UPPER(LTRIM(RTRIM(@CexRefCsy))), '');
    SET @CexRefNcsy  = NULLIF(UPPER(LTRIM(RTRIM(@CexRefNcsy))), '');
    SET @DivGrp      = NULLIF(UPPER(LTRIM(RTRIM(@DivGrp))), '');
    SET @TcCode      = ISNULL(@TcCode, 0);
    SET @Declaration = NULLIF(LTRIM(RTRIM(@Declaration)), '');
    SET @FinalInvoice    = UPPER(LTRIM(RTRIM(ISNULL(@FinalInvoice, ''))));
    SET @FaTransfer      = UPPER(LTRIM(RTRIM(ISNULL(@FaTransfer, ''))));
    SET @Duty            = UPPER(LTRIM(RTRIM(ISNULL(@Duty, ''))));
    SET @Cess            = UPPER(LTRIM(RTRIM(ISNULL(@Cess, ''))));
    SET @Tax             = UPPER(LTRIM(RTRIM(ISNULL(@Tax, ''))));
    SET @Charity         = UPPER(LTRIM(RTRIM(ISNULL(@Charity, ''))));
    SET @EduCess         = UPPER(LTRIM(RTRIM(ISNULL(@EduCess, ''))));
    SET @HsCess          = UPPER(LTRIM(RTRIM(ISNULL(@HsCess, ''))));
    SET @HandlingCharges = UPPER(LTRIM(RTRIM(ISNULL(@HandlingCharges, ''))));
    SET @ZeroAcceptFlg   = UPPER(LTRIM(RTRIM(ISNULL(@ZeroAcceptFlg, ''))));
    SET @SaleAcL         = NULLIF(LTRIM(RTRIM(@SaleAcL)), '');
    SET @SaleAcIs        = NULLIF(LTRIM(RTRIM(@SaleAcIs)), '');
    SET @CgstAc          = NULLIF(LTRIM(RTRIM(@CgstAc)), '');
    SET @SgstAc          = NULLIF(LTRIM(RTRIM(@SgstAc)), '');
    SET @IgstAc          = NULLIF(LTRIM(RTRIM(@IgstAc)), '');
    SET @TcsAc           = NULLIF(LTRIM(RTRIM(@TcsAc)), '');
    SET @EConTcsAc       = NULLIF(LTRIM(RTRIM(@EConTcsAc)), '');
    SET @HsOnTcsAc       = NULLIF(LTRIM(RTRIM(@HsOnTcsAc)), '');
    SET @PackingChargesAc= NULLIF(LTRIM(RTRIM(@PackingChargesAc)), '');
    SET @HandAc          = NULLIF(LTRIM(RTRIM(@HandAc)), '');
    SET @AdjustmentAc    = NULLIF(LTRIM(RTRIM(@AdjustmentAc)), '');
    SET @ItAc            = NULLIF(LTRIM(RTRIM(@ItAc)), '');
    SET @ItscAc          = NULLIF(LTRIM(RTRIM(@ItscAc)), '');
    SET @FreightAc       = NULLIF(LTRIM(RTRIM(@FreightAc)), '');
    SET @InsAc           = NULLIF(LTRIM(RTRIM(@InsAc)), '');
    SET @RndoffAc        = NULLIF(LTRIM(RTRIM(@RndoffAc)), '');
    SET @OthersAc        = NULLIF(LTRIM(RTRIM(@OthersAc)), '');
    SET @TaxAc           = NULLIF(LTRIM(RTRIM(@TaxAc)), '');
    SET @LscAc           = NULLIF(LTRIM(RTRIM(@LscAc)), '');
    SET @CstAc           = NULLIF(LTRIM(RTRIM(@CstAc)), '');
    SET @CessAcL         = NULLIF(LTRIM(RTRIM(@CessAcL)), '');
    SET @CessAcIs        = NULLIF(LTRIM(RTRIM(@CessAcIs)), '');
    SET @EduCessAc       = NULLIF(LTRIM(RTRIM(@EduCessAc)), '');
    SET @HsCessAc        = NULLIF(LTRIM(RTRIM(@HsCessAc)), '');
    SET @BedAcL          = NULLIF(LTRIM(RTRIM(@BedAcL)), '');
    SET @BedAcIs         = NULLIF(LTRIM(RTRIM(@BedAcIs)), '');
    SET @AedAcL          = NULLIF(LTRIM(RTRIM(@AedAcL)), '');
    SET @AedAcIs         = NULLIF(LTRIM(RTRIM(@AedAcIs)), '');
    SET @CharityAcL      = NULLIF(LTRIM(RTRIM(@CharityAcL)), '');
    SET @CharityAcIs     = NULLIF(LTRIM(RTRIM(@CharityAcIs)), '');
    SET @Are1Ac          = NULLIF(LTRIM(RTRIM(@Are1Ac)), '');
    SET @Are1RgAc        = NULLIF(LTRIM(RTRIM(@Are1RgAc)), '');

    IF NOT EXISTS (SELECT 1 FROM dbo.IG_INVTYPE WHERE DIVCODE = @DivCode AND INV_TYPE = @Code)
    BEGIN RAISERROR('Invoice Type not found.', 16, 1); RETURN; END;

    IF @Description = ''              BEGIN RAISERROR('Invoice Type Name is required.', 16, 1); RETURN; END;
    IF LEN(@Description) > 50         BEGIN RAISERROR('Invoice Type Name cannot exceed 50 characters.', 16, 1); RETURN; END;
    IF @InvCat NOT IN ('D', 'E', 'C', 'T', 'P', 'J')
                                      BEGIN RAISERROR('Invoice Category is required.', 16, 1); RETURN; END;
    IF @FinalInvoice NOT IN ('Y', 'N')      BEGIN RAISERROR('Final Invoice is required.', 16, 1); RETURN; END;
    IF @FaTransfer NOT IN ('Y', 'N')        BEGIN RAISERROR('FA Transfer is required.', 16, 1); RETURN; END;
    IF @Duty NOT IN ('Y', 'N')              BEGIN RAISERROR('Duty is required.', 16, 1); RETURN; END;
    IF @Cess NOT IN ('Y', 'N')              BEGIN RAISERROR('Cess is required.', 16, 1); RETURN; END;
    IF @Tax NOT IN ('Y', 'N')               BEGIN RAISERROR('Tax is required.', 16, 1); RETURN; END;
    IF @Charity NOT IN ('Y', 'N')           BEGIN RAISERROR('Charity is required.', 16, 1); RETURN; END;
    IF @EduCess NOT IN ('Y', 'N')           BEGIN RAISERROR('Edu. Cess is required.', 16, 1); RETURN; END;
    IF @HsCess NOT IN ('Y', 'N')            BEGIN RAISERROR('HS Cess is required.', 16, 1); RETURN; END;
    IF @HandlingCharges NOT IN ('Y', 'N')   BEGIN RAISERROR('Handling Charges is required.', 16, 1); RETURN; END;
    IF @ZeroAcceptFlg NOT IN ('Y', 'N')     BEGIN RAISERROR('Zero Value allowed for Invoice is required.', 16, 1); RETURN; END;
    IF @CgstAc IS NULL                BEGIN RAISERROR('CGST A/c is required.', 16, 1); RETURN; END;
    IF @SgstAc IS NULL                BEGIN RAISERROR('SGST A/c is required.', 16, 1); RETURN; END;
    IF @IgstAc IS NULL                BEGIN RAISERROR('IGST A/c is required.', 16, 1); RETURN; END;
    IF @DocNoGrp IS NULL              BEGIN RAISERROR('Document No. Group is required.', 16, 1); RETURN; END;
    IF @CexNoGrp IS NULL              BEGIN RAISERROR('CEX Document No. Group is required.', 16, 1); RETURN; END;
    IF @DivGrp IS NULL AND EXISTS (SELECT 1 FROM dbo.IG_PARAM WHERE DIVCODE = @DivCode AND ISNULL(DIVGRP_NOGEN_FLG, 'N') = 'Y')
                                      BEGIN RAISERROR('Division Document No. Group is required.', 16, 1); RETURN; END;
    IF LEN(ISNULL(@DivGrp, '')) > 2   BEGIN RAISERROR('Division Document No. Group cannot exceed 2 characters.', 16, 1); RETURN; END;
    IF @TcCode < 0 OR @TcCode > 99    BEGIN RAISERROR('Transaction ID must be between 0 and 99.', 16, 1); RETURN; END;
    IF @TcCode > 0 AND NOT EXISTS (SELECT 1 FROM dbo.fa_tcmas WHERE tc = @TcCode)
                                      BEGIN RAISERROR('Invalid Transaction ID.', 16, 1); RETURN; END;

    -- TCS applies: a scrap Invoice Type (named SCRAP, or with scrap invoices) needs the TCS A/c.
    IF @TcsAc IS NULL
       AND (@Description LIKE '%SCRAP%'
            OR EXISTS (SELECT 1 FROM dbo.ig_winvhd WHERE DIVCODE = @DivCode AND INV_TYPE = @Code))
       AND EXISTS (SELECT 1 FROM dbo.IG_SCRAPRATE
                   WHERE divcode = @DivCode AND ISNULL(TCS_per, 0) > 0
                     AND to_yearmon >= YEAR(GETDATE()) * 100 + MONTH(GETDATE()))
                                      BEGIN RAISERROR('TCS A/c is required because a Scrap Rate of this division has TCS.', 16, 1); RETURN; END;

    -- Invoice Group references must be groups of the same division (VB lookup on ig_cexinvtype).
    IF (@CexRefCy IS NOT NULL AND NOT EXISTS (SELECT 1 FROM dbo.IG_CEXINVTYPE WHERE DIVCODE = @DivCode AND CEX_INVTYPE = @CexRefCy))
       OR (@CexRefCsy IS NOT NULL AND NOT EXISTS (SELECT 1 FROM dbo.IG_CEXINVTYPE WHERE DIVCODE = @DivCode AND CEX_INVTYPE = @CexRefCsy))
       OR (@CexRefNcsy IS NOT NULL AND NOT EXISTS (SELECT 1 FROM dbo.IG_CEXINVTYPE WHERE DIVCODE = @DivCode AND CEX_INVTYPE = @CexRefNcsy))
                                      BEGIN RAISERROR('Invalid Invoice Group reference.', 16, 1); RETURN; END;

    IF @TcsAc IS NOT NULL AND dbo.KSFN_SpinRiseScrapSales_IsTcsPayableAc(@TcsAc) = 0
                                      BEGIN RAISERROR('TCS A/c must be a TCS payable (output) account, not an input or other account.', 16, 1); RETURN; END;

    -- Every account must exist in fa_glmas (VB: Glcode Listing lookup).
    DECLARE @Gl TABLE (Seq INT, Label VARCHAR(40), GlCode VARCHAR(10));
    INSERT INTO @Gl (Seq, Label, GlCode) VALUES
        (1, 'Sales A/c Local', @SaleAcL),
        (2, 'Sales A/c Inter State', @SaleAcIs),
        (3, 'CGST A/c', @CgstAc),
        (4, 'SGST A/c', @SgstAc),
        (5, 'IGST A/c', @IgstAc),
        (6, 'TCS A/c', @TcsAc),
        (7, 'EC on TCS A/c', @EConTcsAc),
        (8, 'HS on TCS A/c', @HsOnTcsAc),
        (9, 'Packing Charges A/c', @PackingChargesAc),
        (10, 'Handling Charges A/c', @HandAc),
        (11, 'Adjustment A/c', @AdjustmentAc),
        (12, 'IT A/c', @ItAc),
        (13, 'IT SC A/c', @ItscAc),
        (14, 'Freight A/c', @FreightAc),
        (15, 'Insurance A/c', @InsAc),
        (16, 'Round Off A/c', @RndoffAc),
        (17, 'Others A/c', @OthersAc),
        (18, 'Tax A/c', @TaxAc),
        (19, 'Surcharge A/c', @LscAc),
        (20, 'CST A/c', @CstAc),
        (21, 'Cess A/c Local', @CessAcL),
        (22, 'Cess A/c Inter State', @CessAcIs),
        (23, 'Edu. Cess A/c', @EduCessAc),
        (24, 'HS Cess A/c', @HsCessAc),
        (25, 'B.E.D A/c Local', @BedAcL),
        (26, 'B.E.D A/c Inter State', @BedAcIs),
        (27, 'A.E.D A/c Local', @AedAcL),
        (28, 'A.E.D A/c Inter State', @AedAcIs),
        (29, 'Charity A/c Local', @CharityAcL),
        (30, 'Charity A/c Inter State', @CharityAcIs),
        (31, 'ARE1 A/c', @Are1Ac),
        (32, 'ARE1 RG23C A/c', @Are1RgAc);
    DECLARE @BadGl VARCHAR(40);
    SELECT TOP 1 @BadGl = g.Label FROM @Gl g
    WHERE g.GlCode IS NOT NULL AND NOT EXISTS (SELECT 1 FROM dbo.fa_glmas m WHERE RTRIM(m.glcode) = g.GlCode)
    ORDER BY g.Seq;
    IF @BadGl IS NOT NULL             BEGIN RAISERROR('Invalid %s.', 16, 1, @BadGl); RETURN; END;

    -- The VB keeps the current year's number control in step with the groups
    -- (VB year: Right(Year(yfdate), 2) - the financial year of today).
    DECLARE @YearNo VARCHAR(2);
    SELECT TOP 1 @YearNo = RTRIM(CAST(YEAR_CODE AS VARCHAR(10)))
    FROM dbo.IG_TRANYEAR
    WHERE DIVCODE = @DivCode AND CAST(GETDATE() AS DATE) BETWEEN START_DATE AND END_DATE;

    BEGIN TRY
        BEGIN TRANSACTION;

        UPDATE dbo.IG_INVTYPE SET
            DESCRIPTION = @Description,
            INV_CAT = @InvCat,
            CEX_REF_CY = @CexRefCy,
            CEX_REF_CSY = @CexRefCsy,
            CEX_REF_NCSY = @CexRefNcsy,
            DocNoGrp = @DocNoGrp,
            CexNogrp = @CexNoGrp,
            DIVGRP = @DivGrp,
            TC_CODE = @TcCode,
            DECLARATION = @Declaration,
            FINAL_INVOICE = @FinalInvoice,
            FA_TRANSFER = @FaTransfer,
            DUTY = @Duty,
            CESS = @Cess,
            TAX = @Tax,
            CHARITY = @Charity,
            EDUCESS = @EduCess,
            hscess = @HsCess,
            HandlingCharges = @HandlingCharges,
            zero_accept_flg = @ZeroAcceptFlg,
            SALE_AC_L = @SaleAcL,
            SALE_AC_IS = @SaleAcIs,
            CGST_AC = @CgstAc,
            SGST_AC = @SgstAc,
            IGST_AC = @IgstAc,
            TCS_AC = @TcsAc,
            EConTCSAC = @EConTcsAc,
            HSonTCSAC = @HsOnTcsAc,
            Packing_Charges_AC = @PackingChargesAc,
            Hand_ACc = @HandAc,
            AdjustmentAC = @AdjustmentAc,
            ITAC = @ItAc,
            ITSCAC = @ItscAc,
            FREIGHT_AC = @FreightAc,
            INS_AC = @InsAc,
            RNDOFF_AC = @RndoffAc,
            OTHERS_AC = @OthersAc,
            TAX_AC = @TaxAc,
            LSC_AC = @LscAc,
            CST_AC = @CstAc,
            CESS_AC_L = @CessAcL,
            CESS_AC_IS = @CessAcIs,
            EDUCess_AC = @EduCessAc,
            HSCess_AC = @HsCessAc,
            BED_AC_L = @BedAcL,
            BED_AC_IS = @BedAcIs,
            AED_AC_L = @AedAcL,
            AED_AC_IS = @AedAcIs,
            CHARITY_AC_L = @CharityAcL,
            CHARITY_AC_IS = @CharityAcIs,
            ARE1_AC = @Are1Ac,
            ARE1RG_AC = @Are1RgAc
        WHERE DIVCODE = @DivCode AND INV_TYPE = @Code;

        IF @YearNo IS NOT NULL
        BEGIN
            UPDATE dbo.IG_DOCCONTROL
               SET DIVGRP = @DivGrp, CexNoGrp = @CexNoGrp, DocNoGrp = @DocNoGrp
             WHERE DIVCODE = @DivCode AND YEAR_NO = @YearNo AND DOC_REF = @Code;

            -- Re-sync this type's last numbers with the highest numbers already issued in the
            -- same Document No. / CEX groups (VB: MAX(LAST_NO), MAX(CEX_LASTNO) per DOC_TYPE B, C, I, E).
            UPDATE d
               SET LAST_NO = g.LastNo, Cex_LastNo = g.CexLastNo
              FROM dbo.IG_DOCCONTROL d
              JOIN (SELECT DOC_TYPE, MAX(ISNULL(LAST_NO, 0)) AS LastNo, MAX(ISNULL(Cex_LastNo, 0)) AS CexLastNo
                      FROM dbo.IG_DOCCONTROL
                     WHERE DIVCODE = @DivCode AND YEAR_NO = @YearNo AND DOC_TYPE IN ('B', 'C', 'I', 'E')
                       AND CexNoGrp = @CexNoGrp AND DocNoGrp = @DocNoGrp
                     GROUP BY DOC_TYPE) g ON g.DOC_TYPE = d.DOC_TYPE
             WHERE d.DIVCODE = @DivCode AND d.YEAR_NO = @YearNo AND d.DOC_REF = @Code;
        END;

        COMMIT TRANSACTION;
    END TRY
    BEGIN CATCH
        IF @@TRANCOUNT > 0 ROLLBACK TRANSACTION;
        THROW;
    END CATCH;
END
GO

-- ============================================================
-- Reports\Common\KSP_SpinRiseScrapSales_Report_Lookups.sql
-- ============================================================
PRINT 'Reports/Common/KSP_SpinRiseScrapSales_Report_Lookups.sql';
GO
/*
    Filter lists of the Scrap Sales > Reports screen (one procedure per list, all read-only):

      KSP_SpinRiseScrapSales_Report_InvoiceTypes    invoice types that have invoices in the period
      KSP_SpinRiseScrapSales_Report_InvoiceNumbers  invoices of one invoice type in the period
      KSP_SpinRiseScrapSales_Report_PrintTypes      print copies (ORIGINAL FOR BUYER, ...) of the division
      KSP_SpinRiseScrapSales_Report_Parties         parties invoiced in the period
      KSP_SpinRiseScrapSales_Report_Departments     departments of the division
      KSP_SpinRiseScrapSales_Report_DivisionHeader  division print name + unit name for the report headings

    The scrap type list reuses KSP_SpinRiseScrapSales_ScrapType_GetList (Setup).
    Same lists the existing ERP 7.4 report screens loaded with inline queries; the period is the
    logged-in financial year.

    Tests (read-only):
        EXEC dbo.KSP_SpinRiseScrapSales_Report_InvoiceTypes   '01', '2025-04-01', '2026-03-31'
        EXEC dbo.KSP_SpinRiseScrapSales_Report_InvoiceNumbers '01', 'SS', '2025-04-01', '2026-03-31'
        EXEC dbo.KSP_SpinRiseScrapSales_Report_PrintTypes     '01'
        EXEC dbo.KSP_SpinRiseScrapSales_Report_Parties        '01', '2025-04-01', '2026-03-31'
        EXEC dbo.KSP_SpinRiseScrapSales_Report_Departments    '01'
        EXEC dbo.KSP_SpinRiseScrapSales_Report_DivisionHeader '01'

    Re-runnable: creates a stub only when a procedure is missing, then ALTERs it.

    Change 30-Nov-2026 (QA): the invoice numbers carry their printed serial
    (needs KSFN_SpinRiseScrapSales_PrintedSerial).

    Change 28-Nov-2026: only parties of the scrap party types (MasterLen.PTYPE_SCRAP).
*/
IF OBJECT_ID('dbo.KSP_SpinRiseScrapSales_Report_InvoiceTypes', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_SpinRiseScrapSales_Report_InvoiceTypes AS RETURN 0;');
GO

ALTER PROCEDURE dbo.KSP_SpinRiseScrapSales_Report_InvoiceTypes
    @DivCode  VARCHAR(2),
    @FromDate DATE,
    @ToDate   DATE
AS
BEGIN
    SET NOCOUNT ON;

    SELECT h.INV_TYPE AS Code, MAX(ISNULL(t.[DESCRIPTION], '')) AS [Name]
    FROM dbo.ig_winvhd h
    LEFT JOIN dbo.IG_INVTYPE t ON t.DIVCODE = h.DIVCODE AND t.INV_TYPE = h.INV_TYPE
    WHERE h.DIVCODE = @DivCode
      AND h.INVDT >= @FromDate AND h.INVDT < DATEADD(DAY, 1, @ToDate)
      AND LTRIM(RTRIM(ISNULL(h.INV_TYPE, ''))) <> ''
      AND EXISTS (SELECT 1 FROM dbo.MasterLen m
                  WHERE CHARINDEX(',' + LEFT(h.PARTY_CODE, 2) + ',', ',' + REPLACE(ISNULL(m.PTYPE_SCRAP, ''), ' ', '') + ',') > 0)
    GROUP BY h.INV_TYPE
    ORDER BY h.INV_TYPE;
END
GO

IF OBJECT_ID('dbo.KSP_SpinRiseScrapSales_Report_InvoiceNumbers', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_SpinRiseScrapSales_Report_InvoiceNumbers AS RETURN 0;');
GO

ALTER PROCEDURE dbo.KSP_SpinRiseScrapSales_Report_InvoiceNumbers
    @DivCode  VARCHAR(2),
    @InvType  VARCHAR(10),
    @FromDate DATE,
    @ToDate   DATE
AS
BEGIN
    SET NOCOUNT ON;

    SELECT h.INVONO AS InvNo, dbo.KSFN_SpinRiseScrapSales_PrintedSerial(h.INV_TYPE, h.INVONO, h.INVDT) AS PrintedNo,
           h.INVDT AS InvDate, h.PARTY_CODE AS PartyCode,
           ISNULL(f.slname, h.PARTY_NAME) AS PartyName, h.TOTALAMT AS TotalAmount,
           CASE WHEN ISNULL(h.CANCELLED, 'N') = 'Y' THEN 'Y' ELSE 'N' END AS Cancelled
    FROM dbo.ig_winvhd h
    LEFT JOIN dbo.FA_SLMAS f ON f.slcode = h.PARTY_CODE
    WHERE h.DIVCODE = @DivCode AND h.INV_TYPE = @InvType
      AND h.INVDT >= @FromDate AND h.INVDT < DATEADD(DAY, 1, @ToDate)
      AND EXISTS (SELECT 1 FROM dbo.MasterLen m
                  WHERE CHARINDEX(',' + LEFT(h.PARTY_CODE, 2) + ',', ',' + REPLACE(ISNULL(m.PTYPE_SCRAP, ''), ' ', '') + ',') > 0)
    ORDER BY h.INVONO;
END
GO

IF OBJECT_ID('dbo.KSP_SpinRiseScrapSales_Report_PrintTypes', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_SpinRiseScrapSales_Report_PrintTypes AS RETURN 0;');
GO

ALTER PROCEDURE dbo.KSP_SpinRiseScrapSales_Report_PrintTypes
    @DivCode VARCHAR(2)
AS
BEGIN
    SET NOCOUNT ON;

    SELECT DISTINCT [DESCRIPTION] AS [Name]
    FROM dbo.WVG_PRINTTYPE
    WHERE DIVCODE = @DivCode AND LTRIM(RTRIM(ISNULL([DESCRIPTION], ''))) <> ''
    ORDER BY [DESCRIPTION];
END
GO

IF OBJECT_ID('dbo.KSP_SpinRiseScrapSales_Report_Parties', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_SpinRiseScrapSales_Report_Parties AS RETURN 0;');
GO

ALTER PROCEDURE dbo.KSP_SpinRiseScrapSales_Report_Parties
    @DivCode  VARCHAR(2),
    @FromDate DATE,
    @ToDate   DATE
AS
BEGIN
    SET NOCOUNT ON;

    SELECT h.PARTY_CODE AS Code, MAX(ISNULL(f.slname, h.PARTY_NAME)) AS [Name]
    FROM dbo.ig_winvhd h
    LEFT JOIN dbo.FA_SLMAS f ON f.slcode = h.PARTY_CODE
    WHERE h.DIVCODE = @DivCode
      AND h.INVDT >= @FromDate AND h.INVDT < DATEADD(DAY, 1, @ToDate)
      AND ISNULL(h.PARTY_CODE, '') <> ''
      AND EXISTS (SELECT 1 FROM dbo.MasterLen m
                  WHERE CHARINDEX(',' + LEFT(h.PARTY_CODE, 2) + ',', ',' + REPLACE(ISNULL(m.PTYPE_SCRAP, ''), ' ', '') + ',') > 0)
    GROUP BY h.PARTY_CODE
    ORDER BY h.PARTY_CODE;
END
GO

IF OBJECT_ID('dbo.KSP_SpinRiseScrapSales_Report_Departments', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_SpinRiseScrapSales_Report_Departments AS RETURN 0;');
GO

ALTER PROCEDURE dbo.KSP_SpinRiseScrapSales_Report_Departments
    @DivCode VARCHAR(2)
AS
BEGIN
    SET NOCOUNT ON;

    SELECT DEPCODE AS Code, MAX(DEPNAME) AS [Name]
    FROM dbo.IN_DEP
    WHERE DIVCODE = @DivCode
    GROUP BY DEPCODE
    ORDER BY DEPCODE;
END
GO

IF OBJECT_ID('dbo.KSP_SpinRiseScrapSales_Report_DivisionHeader', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_SpinRiseScrapSales_Report_DivisionHeader AS RETURN 0;');
GO

-- Division name and unit name printed in the report headings (Receipt and Stock reports:
-- formulas div and UNIT).
ALTER PROCEDURE dbo.KSP_SpinRiseScrapSales_Report_DivisionHeader
    @DivCode VARCHAR(2)
AS
BEGIN
    SET NOCOUNT ON;

    SELECT TOP 1 ISNULL(DIV_PRINTNAME, DIVNAME) AS PrintName, ISNULL(DIV_UNITNAME, '') AS UnitName
    FROM dbo.pp_divmas
    WHERE DIVCODE = @DivCode;
END
GO

-- ============================================================
-- Reports\Sales Day Book\KSP_SpinRiseScrapSales_SalesDayBook.sql
-- ============================================================
PRINT 'Reports/Sales Day Book/KSP_SpinRiseScrapSales_SalesDayBook.sql';
GO
/*
    KSP_SpinRiseScrapSales_SalesDayBook
    Source of the Scrap Sales > Reports > Sales Day Book report:
    CrystalReportService\Reports\ScrapSales\Reports\SalesDayBookReport.rpt

    The existing ERP 7.4 procedure KSP_Scarp_SalesDaybookCust (copied from JAT, 27-Nov-2026) with one
    correction: it returned the invoice total on every line of the invoice, and the report adds that
    column for its invoice, party and grand totals, so an invoice was counted once per line
    (division 01, FY 2025-26: grand total 30,54,629 against invoices worth 19,21,599).
    Here the invoice total is returned on the first line of each invoice and 0 on the others.
    Same parameters and columns. The existing procedure is left as it is.

    @CANINVFLG: A = all, N = active, Y = cancelled.  @INVTYPE: 'ALL' or an invoice type.

    Test (read-only):
        EXEC dbo.KSP_SpinRiseScrapSales_SalesDayBook '01', '2025/04/01', '2026/03/31', 'ALL', '', 'ZZZZZZZ', 'A'

    Re-runnable: creates a stub only when the procedure is missing, then ALTERs it.

    Change 28-Nov-2026: only parties of the scrap party types (MasterLen.PTYPE_SCRAP).
*/
IF OBJECT_ID('dbo.KSP_SpinRiseScrapSales_SalesDayBook', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_SpinRiseScrapSales_SalesDayBook AS RETURN 0;');
GO

-- Change 30-Nov-2026 (QA): inv_no is the printed serial (so two types with one number stay apart);
--                          quantity totals per unit in inv_qty, cust_qty, all_qty.
ALTER PROCEDURE dbo.KSP_SpinRiseScrapSales_SalesDayBook
    @DIVCODE   VARCHAR(10),
    @FDATE     VARCHAR(30),
    @TDATE     VARCHAR(30),
    @INVTYPE   VARCHAR(20),
    @FCUST     VARCHAR(30),
    @TCUST     VARCHAR(30),
    @CANINVFLG CHAR(1)
AS
BEGIN
    SET NOCOUNT ON;

    SELECT
        x.inv_type,
        x.invono,
        x.inv_no,
        x.del_date,
        x.party_code,
        x.Cust,
        x.tinno,
        x.unit,
        x.product,
        x.prod_code,
        x.RATE_EX,
        x.matl_value,
        x.tax_amt,
        x.CGSTAMT,
        x.SGSTAMT,
        x.IGSTAMT,
        x.bed_amt,
        x.CGSTPER,
        x.SGSTPER,
        x.IGSTPER,
        x.gstinno,
        x.gststatecode,
        x.edu_cessamt,
        x.itamt,
        -- The invoice total on the first line of each invoice only, so the report's invoice, party and grand
        -- totals add each invoice once.
        CASE WHEN ROW_NUMBER() OVER (PARTITION BY x.inv_type, x.invono ORDER BY x.product, x.prod_code, x.RATE_EX, x.hsn) = 1
             THEN x.TOTALAMT ELSE 0 END AS TOTALAMT,
        x.itscamt,
        x.scamt,
        x.rnd_off,
        x.kgs,
        x.others,
        x.hsn,
        x.tcs_per,
        x.tcs_amt,
        x.div_printname,
        x.div_unitname
    INTO #book
    FROM (
        select
        a.inv_type,a.invono,
        cast(dbo.KSFN_SpinRiseScrapSales_PrintedSerial(a.inv_type,a.invono,a.invdt) as varchar(30)) as inv_no,
        a.del_date,a.party_code,d.slname as Cust,
        isnull(d.tinno,'') tinno,isnull(c.uom,'') unit,  c.scrdesc AS product,b.prod_code,b.RATE AS RATE_EX ,
        isnull(b.amount,0) as matl_value, isnull(a.tax,0) as tax_amt,sum(isnull( b.CGSTAMT,0)) as CGSTAMT ,
        sum(isnull( b.SGSTAMT,0)) as SGSTAMT , sum(isnull( b.IGSTAMT,0)) as IGSTAMT, isnull(a.bed_amt,0) as bed_amt,
        isnull(b.CGSTPER,0) as CGSTPER,isnull(b.SGSTPER,0) as SGSTPER,isnull(b.IGSTPER,0) as IGSTPER,
        isnull(d.gstinno,0) as gstinno,isnull(d.gststatecode,0) as gststatecode,ISNULL(a.edu_cessamt,0) edu_cessamt,
        isnull(a.itamt,0) as itamt,  isnull(a.totalamt,0) as TOTALAMT,
        isnull(a.itscamt,0) itscamt,isnull(a.sc_amt,0)  scamt,isnull(a.roundoff,0) as rnd_off,
        sum(isnull(b.qty,0))  as kgs ,isnull(sum(b.others),0) others,b.hsn,
        isnull(a.tcs_per,0) tcs_per,isnull(sum(b.tcs_amt),0) tcs_amt,div.div_printname,div.div_unitname
        from ig_winvhd a
        INNER  join ig_winvdt b on a.divcode=b.divcode and a.inv_type=b.inv_type  and a.invono=b.invono
        inner join IG_scraptype c  on  b.divcode=c.divcode and b.prod_code=c.scrtyp
        left join fa_slmas d on a.party_code=d.slcode
        left join pp_divmas div on div.divcode=a.divcode
        where  a.divcode=@DIVCODE and a.del_date between @FDATE  and @TDATE AND A.PARTY_CODE BETWEEN @FCUST AND @TCUST
        and (a.inv_type=@INVTYPE or 'ALL'=@INVTYPE)  and ( isnull(a.cancelled,'N')=@CANINVFLG  or 'A'=@CANINVFLG)
        and EXISTS (SELECT 1 FROM dbo.MasterLen m
                  WHERE CHARINDEX(',' + LEFT(a.party_code, 2) + ',', ',' + REPLACE(ISNULL(m.PTYPE_SCRAP, ''), ' ', '') + ',') > 0)
        Group By b.CGSTPER ,b.hsn,b.SGSTPER,b.IGSTPER ,d.gstinno,d.gststatecode,a.inv_type,a.invono  ,
        a.del_date,a.party_code,d.slname ,c.scrdesc ,b.prod_code,b.RATE ,isnull(b.amount,0),  isnull(a.tax,0)  ,
        isnull(a.bed_amt,0) , ISNULL(a.edu_cessamt,0),isnull(a.TCS_amt,0),isnull(a.TOTALAMT,0) ,
        isnull(a.itscamt,0),  isnull(a.itamt,0),isnull(a.sc_amt,0), isnull(a.roundoff,0), d.state_code,div.state_code,
        isnull(d.tinno,''),  isnull(c.uom,''),a.totalamt,a.matl_value,b.amount,
        a.tcs_per,div.div_printname,div.div_unitname,a.invdt
    ) x;

    -- Quantities of different units are never added: the invoice, party and grand totals, one line per unit.
    SELECT b.*,
           CAST(STUFF((SELECT CHAR(10) + FORMAT(SUM(q.kgs), 'N3', 'en-US') + ' ' + UPPER(RTRIM(q.unit))
                       FROM #book q WHERE q.inv_no = b.inv_no GROUP BY UPPER(RTRIM(q.unit)) ORDER BY UPPER(RTRIM(q.unit))
                       FOR XML PATH(''), TYPE).value('.', 'VARCHAR(500)'), 1, 1, '') AS VARCHAR(500)) AS inv_qty,
           CAST(STUFF((SELECT CHAR(10) + FORMAT(SUM(q.kgs), 'N3', 'en-US') + ' ' + UPPER(RTRIM(q.unit))
                       FROM #book q WHERE ISNULL(q.Cust, '') = ISNULL(b.Cust, '') GROUP BY UPPER(RTRIM(q.unit)) ORDER BY UPPER(RTRIM(q.unit))
                       FOR XML PATH(''), TYPE).value('.', 'VARCHAR(500)'), 1, 1, '') AS VARCHAR(500)) AS cust_qty,
           CAST(STUFF((SELECT CHAR(10) + FORMAT(SUM(q.kgs), 'N3', 'en-US') + ' ' + UPPER(RTRIM(q.unit))
                       FROM #book q GROUP BY UPPER(RTRIM(q.unit)) ORDER BY UPPER(RTRIM(q.unit))
                       FOR XML PATH(''), TYPE).value('.', 'VARCHAR(500)'), 1, 1, '') AS VARCHAR(500)) AS all_qty
    FROM #book b
    ORDER BY b.invono, b.Cust, b.inv_type, b.product, b.prod_code, b.RATE_EX, b.hsn;
END
GO

-- ============================================================
-- Reports\Stock On Date\KSP_SpinRiseScrapSales_StockOnDate.sql
-- ============================================================
PRINT 'Reports/Stock On Date/KSP_SpinRiseScrapSales_StockOnDate.sql';
GO
/*
    KSP_SpinRiseScrapSales_StockOnDate
    Source of the Scrap Sales > Reports > Stock on Date report:
    CrystalReportService\Reports\ScrapSales\Reports\StockOnDateReport.rpt

    Scrap stock per scrap type as on @pdate, within the financial year @yfdate .. @yldate:
        OP / CLOSSTK = receipts + adjustments - sales from @yfdate up to @pdate
        CloseVal     = receipt value + adjustment value - sales value
    Same calculation as the existing ERP 7.4 procedure Ksp_ScrapStockonDate (plus the heading
    columns div_unitname and Tit that the report prints), with
    three corrections:
      - the division is taken from @divcode (the old procedure always read division '01');
      - Div_Printname comes from the division master (the old procedure returned a fixed name);
      - sales lines are matched on invoice type too, because invoice numbers repeat across
        invoice types (SS and SG share 25000011 .. 25000050 on JAT) and were counted twice.

    Change 30-Nov-2026 (QA): cancelled invoices are not sales (their scrap is back in stock); the
    quantity total is given per unit (tot_qty). Value = receipt value + adjustment value - sales value;
    the report's Rate = Value / Quantity.

    Test (read-only):
        EXEC dbo.KSP_SpinRiseScrapSales_StockOnDate '01', '2026-04-01', '2027-03-31', '2026-11-27', '', 'ZZZZZZZZZZ'

    Re-runnable: creates a stub only when the procedure is missing, then ALTERs it.
*/
IF OBJECT_ID('dbo.KSP_SpinRiseScrapSales_StockOnDate', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_SpinRiseScrapSales_StockOnDate AS RETURN 0;');
GO

ALTER PROCEDURE dbo.KSP_SpinRiseScrapSales_StockOnDate
    @divcode VARCHAR(2),
    @yfdate  VARCHAR(10),   -- dates as 'yyyy-MM-dd' text: the report's parameters are text and its
    @yldate  VARCHAR(10),   -- Title formula reads CDate({?@pdate})
    @pdate   VARCHAR(10),
    @fItem   VARCHAR(10),
    @TItem   VARCHAR(10)
AS
BEGIN
    SET NOCOUNT ON;

    DECLARE @fromDt DATE = CONVERT(DATE, @yfdate), @yearEnd DATE = CONVERT(DATE, @yldate), @asOn DATE = CONVERT(DATE, @pdate);

    -- From the year start up to the end of the earlier of the "as on" date and the year end.
    DECLARE @upto DATETIME = DATEADD(DAY, 1, CAST(CASE WHEN @asOn < @yearEnd THEN @asOn ELSE @yearEnd END AS DATETIME));
    DECLARE @divName VARCHAR(100), @unitName VARCHAR(100);
    SELECT TOP 1 @divName = ISNULL(DIV_PRINTNAME, DIVNAME), @unitName = ISNULL(DIV_UNITNAME, '')
    FROM dbo.pp_divmas WHERE DIVCODE = @divcode;

    -- The report prints Div_Printname, div_unitname and Tit (its heading line).
    SELECT
        x.SCRTYP, x.scrdesc, x.UOM,
        (SUM(x.REC) + SUM(x.Ajt)) - SUM(x.ISS) AS OP,
        @divName AS Div_Printname,
        @unitName AS div_unitname,
        'Stock on Date ' + CONVERT(VARCHAR(10), @asOn, 3) AS Tit,
        (SUM(x.REC) + SUM(x.Ajt)) - SUM(x.ISS) AS CLOSSTK,
        SUM(x.RecVal) + SUM(x.AdjVal) - SUM(x.IssVal) AS CloseVal
    INTO #stock
    FROM (
        SELECT b.SCRTYP, c.scrdesc, c.UOM, SUM(ISNULL(b.QTY, 0)) AS REC, 0 AS ISS, 0 AS Ajt,
               SUM(ISNULL(b.[Value], 0)) AS RecVal, 0 AS IssVal, 0 AS AdjVal
        FROM dbo.IG_WRECDT b
        INNER JOIN dbo.IG_SCRAPTYPE c ON b.divcode = c.divcode AND b.SCRTYP = c.SCRTYP
        WHERE b.DIVCODE = @divcode AND b.RECPTDT >= @fromDt AND b.RECPTDT < @upto
          AND c.SCRTYP >= @fItem AND c.SCRTYP <= @TItem AND b.qty > 0
        GROUP BY b.SCRTYP, c.scrdesc, c.UOM
        UNION ALL
        SELECT b.PROD_CODE, c.scrdesc, c.UOM, 0, SUM(b.qty), 0, 0, SUM(ISNULL(b.AMOUNT, 0)), 0
        FROM dbo.ig_winvhd a
        INNER JOIN dbo.ig_winvdt b ON a.divcode = b.divcode AND a.INVONO = b.INVONO AND a.INV_TYPE = b.INV_TYPE
        INNER JOIN dbo.IG_SCRAPTYPE c ON b.divcode = c.divcode AND b.PROD_CODE = c.SCRTYP
        WHERE a.DIVCODE = @divcode AND a.invdt >= @fromDt AND a.invdt < @upto
          AND ISNULL(a.cancelled, 'N') <> 'Y'
          AND c.SCRTYP >= @fItem AND c.SCRTYP <= @TItem
        GROUP BY b.PROD_CODE, c.scrdesc, c.UOM
        UNION ALL
        SELECT b.Scrap, c.scrdesc, c.UOM, 0, 0, SUM(b.qty), 0, 0, 0
        FROM dbo.ig_wadustment b
        INNER JOIN dbo.IG_SCRAPTYPE c ON b.divcode = c.divcode AND b.Scrap = c.SCRTYP
        WHERE b.DIVCODE = @divcode AND b.[date] >= @fromDt AND b.[date] < @upto
          AND c.SCRTYP >= @fItem AND c.SCRTYP <= @TItem AND b.qty > 0
        GROUP BY b.Scrap, c.scrdesc, c.UOM
    ) x
    GROUP BY x.SCRTYP, x.scrdesc, x.UOM;

    SELECT s.*,
           CAST(STUFF((SELECT CHAR(10) + FORMAT(SUM(q.CLOSSTK), 'N3', 'en-IN') + ' ' + UPPER(RTRIM(q.UOM))
                       FROM #stock q GROUP BY UPPER(RTRIM(q.UOM)) ORDER BY UPPER(RTRIM(q.UOM))
                       FOR XML PATH(''), TYPE).value('.', 'VARCHAR(500)'), 1, 1, '') AS VARCHAR(500)) AS tot_qty
    FROM #stock s
    ORDER BY s.SCRTYP;
END
GO

-- ============================================================
-- Reports\Stock Statement\KSP_SpinRiseScrapSales_StockStatement.sql
-- ============================================================
PRINT 'Reports/Stock Statement/KSP_SpinRiseScrapSales_StockStatement.sql';
GO
/*
    KSP_SpinRiseScrapSales_StockStatement
    Source of the Scrap Sales > Reports > Stock Statement report:
    CrystalReportService\Reports\ScrapSales\Reports\StockStatementReport.rpt

    Scrap stock per scrap type for @Fdate .. @Tdate:
        OP    opening  = receipts + adjustments before @Fdate - sales before @Fdate
        REC1  receipts in the period          iss1 = sales (invoices) in the period
        Ajt1  adjustments in the period       CLOS = OP + REC1 + Ajt1 - iss1
    Same calculation as the existing ERP 7.4 procedure KSP_ScrapStockStatment, which inserted the
    rows into the shared work table stkscrp before printing; here they are returned directly.

    Change 30-Nov-2026 (QA): cancelled invoices are not sales; the grand totals are given per unit
    (tot_op, tot_rec1, tot_iss1, tot_clos): quantities of different units are never added.

    @FProductCode / @TProductCode: scrap type range (ig_scraptype.scrtyp).

    Test (read-only):
        EXEC dbo.KSP_SpinRiseScrapSales_StockStatement '01', '2026-04-01', '2026-11-27', '', 'ZZZZZZZZZZ'

    Re-runnable: creates a stub only when the procedure is missing, then ALTERs it.
*/
IF OBJECT_ID('dbo.KSP_SpinRiseScrapSales_StockStatement', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_SpinRiseScrapSales_StockStatement AS RETURN 0;');
GO

ALTER PROCEDURE dbo.KSP_SpinRiseScrapSales_StockStatement
    @Divcode      VARCHAR(2),
    @Fdate        DATE,
    @Tdate        DATE,
    @FProductCode VARCHAR(10),
    @TProductCode VARCHAR(10)
AS
BEGIN
    SET NOCOUNT ON;

    IF @Fdate > @Tdate
    BEGIN
        RAISERROR('From Date should not be greater than To Date.', 16, 1);
        RETURN;
    END

    DECLARE @TdateEnd DATETIME = DATEADD(DAY, 1, CAST(@Tdate AS DATETIME));

    SELECT
        x.SCRTYP, x.scrdesc, x.UOM,
        (SUM(x.REC) + SUM(x.Ajt)) - SUM(x.ISS) AS OP,
        SUM(x.REC1) AS REC1,
        SUM(x.iss1) AS iss1,
        (SUM(x.REC) + SUM(x.Ajt) + SUM(x.REC1) + SUM(x.Ajt1)) - (SUM(x.ISS) + SUM(x.iss1)) AS CLOS,
        SUM(x.Ajt1) AS Ajt1
    INTO #stock
    FROM (
        -- receipts before the period
        SELECT b.SCRTYP, c.scrdesc, c.UOM, SUM(ISNULL(b.QTY, 0)) AS REC, 0 AS ISS, 0 AS REC1, 0 AS iss1, 0 AS Ajt, 0 AS Ajt1
        FROM dbo.IG_WRECDT b
        INNER JOIN dbo.IG_SCRAPTYPE c ON b.divcode = c.divcode AND b.SCRTYP = c.SCRTYP
        WHERE b.DIVCODE = @Divcode AND b.RECPTDT < @Fdate
          AND c.SCRTYP >= @FProductCode AND c.SCRTYP <= @TProductCode AND b.qty > 0
        GROUP BY b.SCRTYP, c.scrdesc, c.UOM
        UNION ALL
        -- sales before the period
        SELECT b.PROD_CODE, c.scrdesc, c.UOM, 0, SUM(b.qty), 0, 0, 0, 0
        FROM dbo.ig_winvhd a
        INNER JOIN dbo.ig_winvdt b ON a.divcode = b.divcode AND a.INVONO = b.INVONO AND a.inv_type = b.inv_type
        INNER JOIN dbo.IG_SCRAPTYPE c ON b.divcode = c.divcode AND b.PROD_CODE = c.SCRTYP
        WHERE a.DIVCODE = @Divcode AND a.invdt < @Fdate AND ISNULL(a.cancelled, 'N') <> 'Y'
          AND c.SCRTYP >= @FProductCode AND c.SCRTYP <= @TProductCode
        GROUP BY b.PROD_CODE, c.scrdesc, c.UOM
        UNION ALL
        -- receipts in the period
        SELECT b.SCRTYP, c.scrdesc, c.UOM, 0, 0, SUM(ISNULL(b.QTY, 0)), 0, 0, 0
        FROM dbo.IG_WRECDT b
        INNER JOIN dbo.IG_SCRAPTYPE c ON b.divcode = c.divcode AND b.SCRTYP = c.SCRTYP
        WHERE b.DIVCODE = @Divcode AND b.RECPTDT >= @Fdate AND b.RECPTDT < @TdateEnd
          AND c.SCRTYP >= @FProductCode AND c.SCRTYP <= @TProductCode AND b.qty > 0
        GROUP BY b.SCRTYP, c.scrdesc, c.UOM
        UNION ALL
        -- sales in the period
        SELECT b.PROD_CODE, c.scrdesc, c.UOM, 0, 0, 0, SUM(b.qty), 0, 0
        FROM dbo.ig_winvhd a
        INNER JOIN dbo.ig_winvdt b ON a.divcode = b.divcode AND a.INVONO = b.INVONO AND a.inv_type = b.inv_type
        INNER JOIN dbo.IG_SCRAPTYPE c ON b.divcode = c.divcode AND b.PROD_CODE = c.SCRTYP
        WHERE a.divcode = @Divcode AND a.invdt >= @Fdate AND a.invdt < @TdateEnd AND ISNULL(a.cancelled, 'N') <> 'Y'
          AND c.SCRTYP >= @FProductCode AND c.SCRTYP <= @TProductCode
        GROUP BY b.PROD_CODE, c.scrdesc, c.UOM
        UNION ALL
        -- adjustments before the period
        SELECT b.Scrap, c.scrdesc, c.UOM, 0, 0, 0, 0, SUM(b.qty), 0
        FROM dbo.ig_wadustment b
        INNER JOIN dbo.IG_SCRAPTYPE c ON b.divcode = c.divcode AND b.Scrap = c.SCRTYP
        WHERE b.DIVCODE = @Divcode AND b.[date] < @Fdate
          AND c.SCRTYP >= @FProductCode AND c.SCRTYP <= @TProductCode AND b.qty <> 0
        GROUP BY b.Scrap, c.scrdesc, c.UOM
        UNION ALL
        -- adjustments in the period
        SELECT b.Scrap, c.scrdesc, c.UOM, 0, 0, 0, 0, 0, SUM(b.qty)
        FROM dbo.ig_wadustment b
        INNER JOIN dbo.IG_SCRAPTYPE c ON b.divcode = c.divcode AND b.Scrap = c.SCRTYP
        WHERE b.DIVCODE = @Divcode AND b.[date] >= @Fdate AND b.[date] < @TdateEnd
          AND c.SCRTYP >= @FProductCode AND c.SCRTYP <= @TProductCode AND b.qty > 0
        GROUP BY b.Scrap, c.scrdesc, c.UOM
    ) x
    GROUP BY x.SCRTYP, x.scrdesc, x.UOM
    HAVING (SUM(x.REC) + SUM(x.Ajt)) - SUM(x.ISS) > 0 OR SUM(x.REC1) > 0 OR SUM(x.iss1) > 0;

    SELECT s.*,
           CAST(STUFF((SELECT CHAR(10) + FORMAT(SUM(q.OP), 'N3', 'en-US') + ' ' + UPPER(RTRIM(q.UOM))
                       FROM #stock q GROUP BY UPPER(RTRIM(q.UOM)) ORDER BY UPPER(RTRIM(q.UOM))
                       FOR XML PATH(''), TYPE).value('.', 'VARCHAR(500)'), 1, 1, '') AS VARCHAR(500)) AS tot_op,
           CAST(STUFF((SELECT CHAR(10) + FORMAT(SUM(q.REC1), 'N3', 'en-US') + ' ' + UPPER(RTRIM(q.UOM))
                       FROM #stock q GROUP BY UPPER(RTRIM(q.UOM)) ORDER BY UPPER(RTRIM(q.UOM))
                       FOR XML PATH(''), TYPE).value('.', 'VARCHAR(500)'), 1, 1, '') AS VARCHAR(500)) AS tot_rec1,
           CAST(STUFF((SELECT CHAR(10) + FORMAT(SUM(q.iss1), 'N3', 'en-US') + ' ' + UPPER(RTRIM(q.UOM))
                       FROM #stock q GROUP BY UPPER(RTRIM(q.UOM)) ORDER BY UPPER(RTRIM(q.UOM))
                       FOR XML PATH(''), TYPE).value('.', 'VARCHAR(500)'), 1, 1, '') AS VARCHAR(500)) AS tot_iss1,
           CAST(STUFF((SELECT CHAR(10) + FORMAT(SUM(q.CLOS), 'N3', 'en-US') + ' ' + UPPER(RTRIM(q.UOM))
                       FROM #stock q GROUP BY UPPER(RTRIM(q.UOM)) ORDER BY UPPER(RTRIM(q.UOM))
                       FOR XML PATH(''), TYPE).value('.', 'VARCHAR(500)'), 1, 1, '') AS VARCHAR(500)) AS tot_clos
    FROM #stock s
    ORDER BY s.SCRTYP;
END
GO

-- ============================================================
-- Reports\Sales Summary\KSP_SpinRiseScrapSales_Report_SalesSummary.sql
-- ============================================================
PRINT 'Reports/Sales Summary/KSP_SpinRiseScrapSales_Report_SalesSummary.sql';
GO
/*
    KSP_SpinRiseScrapSales_Report_SalesSummary
    Source of the Scrap Sales > Reports > Sales Summary (screen table + Excel), tabs:
        @GroupBy = 'PARTY'   Party-wise
        @GroupBy = 'SCRAP'   Scrap Type-wise
        @GroupBy = 'TAX'     Tax / HSN-wise (HSN and GST %)

    Same invoice selection as the Sales Day Book (ERP 7.4 procedure KSP_Scarp_SalesDaybookCust):
    ig_winvhd / ig_winvdt of the division, delivery date (DEL_DATE) in @FromDate .. @ToDate and
    @Status A = all, N = active, Y = cancelled - so every tab adds up to the Day Book:
        Taxable = line amount, CGST / SGST / IGST / TCS / Others = line values,
        Total   = Taxable + CGST + SGST + IGST + TCS + Others  (invoice round-off is not included),
        InvoiceAmount (PARTY only) = invoice totals including round-off.

    Test (read-only):
        EXEC dbo.KSP_SpinRiseScrapSales_Report_SalesSummary '01', '2025-04-01', '2026-03-31', 'PARTY', 'A'

    Re-runnable: creates a stub only when the procedure is missing, then ALTERs it.

    Change 30-Nov-2026 (QA): result 2 = the quantity of each row per unit (Code, GstPer, Uom, Qty);
    quantities of different units are never added.

    Change 28-Nov-2026: only parties of the scrap party types (MasterLen.PTYPE_SCRAP).
*/
IF OBJECT_ID('dbo.KSP_SpinRiseScrapSales_Report_SalesSummary', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_SpinRiseScrapSales_Report_SalesSummary AS RETURN 0;');
GO

ALTER PROCEDURE dbo.KSP_SpinRiseScrapSales_Report_SalesSummary
    @DivCode  VARCHAR(2),
    @FromDate DATE,
    @ToDate   DATE,
    @GroupBy  VARCHAR(5),
    @Status   CHAR(1) = 'N'
AS
BEGIN
    SET NOCOUNT ON;

    SET @GroupBy = UPPER(LTRIM(RTRIM(ISNULL(@GroupBy, ''))));
    IF @GroupBy NOT IN ('PARTY', 'SCRAP', 'TAX') BEGIN RAISERROR('Select the summary type.', 16, 1); RETURN; END;
    IF @Status NOT IN ('A', 'N', 'Y')            BEGIN RAISERROR('Select the invoice status.', 16, 1); RETURN; END;
    IF @FromDate > @ToDate                       BEGIN RAISERROR('From Date should not be greater than To Date.', 16, 1); RETURN; END;

    SELECT
        CASE @GroupBy WHEN 'PARTY' THEN RTRIM(h.PARTY_CODE)
                      WHEN 'SCRAP' THEN RTRIM(d.PROD_CODE)
                      ELSE RTRIM(ISNULL(d.HSN, '')) END                                    AS Code,
        CASE @GroupBy WHEN 'PARTY' THEN RTRIM(ISNULL(f.slname, h.PARTY_NAME))
                      WHEN 'SCRAP' THEN RTRIM(ISNULL(s.scrdesc, ''))
                      ELSE RTRIM(ISNULL(hs.description, '')) END                           AS [Name],
        -- PARTY: GST Number; SCRAP / TAX: unit of measure.
        CASE @GroupBy WHEN 'PARTY' THEN RTRIM(ISNULL(f.gstinno, ''))
                      ELSE RTRIM(ISNULL(s.uom, '')) END                                    AS Extra,
        CASE @GroupBy WHEN 'TAX' THEN ISNULL(d.cgstper, 0) + ISNULL(d.sgstper, 0) + ISNULL(d.igstper, 0) END AS GstPer,
        h.DIVCODE, h.INV_TYPE, h.INVONO, h.TOTALAMT,
        UPPER(RTRIM(ISNULL(s.uom, '')))                                            AS Uom,
        ISNULL(d.QTY, 0)      AS Qty,
        ISNULL(d.AMOUNT, 0)   AS Taxable,
        ISNULL(d.CGSTAMT, 0)  AS Cgst,
        ISNULL(d.SGSTAMT, 0)  AS Sgst,
        ISNULL(d.IGSTAMT, 0)  AS Igst,
        ISNULL(d.tcs_amt, 0)  AS Tcs,
        ISNULL(d.others, 0)   AS Others
    INTO #lines
    FROM dbo.ig_winvhd h
    INNER JOIN dbo.ig_winvdt d ON d.DIVCODE = h.DIVCODE AND d.INV_TYPE = h.INV_TYPE AND d.INVONO = h.INVONO
    LEFT JOIN dbo.ig_scraptype s ON s.divcode = d.DIVCODE AND s.scrtyp = d.PROD_CODE
    LEFT JOIN dbo.fa_slmas f ON f.slcode = h.PARTY_CODE
    LEFT JOIN dbo.ig_hsncode hs ON RTRIM(hs.code) = RTRIM(d.HSN)
    WHERE h.DIVCODE = @DivCode
      AND h.DEL_DATE >= @FromDate AND h.DEL_DATE < DATEADD(DAY, 1, @ToDate)
      AND (@Status = 'A' OR ISNULL(h.cancelled, 'N') = @Status)
      AND EXISTS (SELECT 1 FROM dbo.MasterLen m
                  WHERE CHARINDEX(',' + LEFT(h.PARTY_CODE, 2) + ',', ',' + REPLACE(ISNULL(m.PTYPE_SCRAP, ''), ' ', '') + ',') > 0);

    -- Each invoice's header total counted once (PARTY).
    ;WITH inv AS (
        SELECT Code, SUM(TOTALAMT) AS InvoiceAmount
        FROM (SELECT DISTINCT Code, DIVCODE, INV_TYPE, INVONO, TOTALAMT FROM #lines) i
        GROUP BY Code
    )
    SELECT
        l.Code, l.[Name], l.Extra, l.GstPer,
        COUNT(DISTINCT l.INV_TYPE + '|' + l.INVONO)   AS Invoices,
        SUM(l.Qty)     AS Qty,
        SUM(l.Taxable) AS Taxable,
        SUM(l.Cgst)    AS Cgst,
        SUM(l.Sgst)    AS Sgst,
        SUM(l.Igst)    AS Igst,
        SUM(l.Tcs)     AS Tcs,
        SUM(l.Others)  AS Others,
        SUM(l.Taxable + l.Cgst + l.Sgst + l.Igst + l.Tcs + l.Others) AS Total,
        CASE @GroupBy WHEN 'PARTY' THEN MAX(inv.InvoiceAmount) END   AS InvoiceAmount
    FROM #lines l
    LEFT JOIN inv ON inv.Code = l.Code
    GROUP BY l.Code, l.[Name], l.Extra, l.GstPer
    ORDER BY l.Code, l.GstPer, l.Extra;

    SELECT Code, Extra, GstPer, Uom, SUM(Qty) AS Qty
    FROM #lines
    GROUP BY Code, Extra, GstPer, Uom
    ORDER BY Code, GstPer, Extra, Uom;
END
GO

-- ============================================================
-- Reports\Scrap Invoice\Ksp_Scrapsales_Invoice_gst.sql
-- ============================================================
PRINT 'Reports/Scrap Invoice/Ksp_Scrapsales_Invoice_gst.sql';
GO
/*
    Ksp_Scrapsales_Invoice_gst
    Scrap Invoice print (CrystalReportService\Reports\ScrapSales\Reports\ScrapInvoiceReport.rpt).
    The ERP 7.4 Scrap Invoice screen calls the same procedure.

    JAT procedure as on 27-Nov-2026 (with the CancelFlg column), with one change:
    Change 27-Nov-2026: the year in the printed invoice number (inv_noPrefix) is the financial year of
    the invoice date, not the latest year in PP_YEAR. An invoice of 12-04-2025 prints .../25-26,
    the number registered on its e-invoice.

    Change 30-Nov-2026 (QA): Place of Supply (column d_cname, the report's @pos) is the State name and
    code of the invoice's Delivery Address GST State - the value that decides CGST+SGST or IGST - not the
    Despatch To city. An invoice without a stored Delivery Address (ERP 7.4) uses the customer's GST State.
    Needs 00_Transaction_Add_Columns (IG_WINVHD.Del_Code).

    Test (read-only):  EXEC dbo.Ksp_Scrapsales_Invoice_gst '01', '25000001', 'SS'
    Undo:              Rollback\Ksp_Scrapsales_Invoice_gst_before_place_of_supply.sql

    Re-runnable: creates a stub only when the procedure is missing, then ALTERs it.
*/
SET ANSI_NULLS ON;
SET QUOTED_IDENTIFIER ON;
GO
IF OBJECT_ID('dbo.Ksp_Scrapsales_Invoice_gst', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.Ksp_Scrapsales_Invoice_gst AS RETURN 0;');
GO

ALTER PROCEDURE dbo.Ksp_Scrapsales_Invoice_gst (                
 @DIVCODE VARCHAR(2),                                               
 @INV_NO VARCHAR(10),                                               
 @INV_TYPE VARCHAR(10)                  
)                
AS                 
BEGIN                
SELECT                 
pd.DIVCODE as p_DIVCODE,pd.DIVNAME as p_DIVNAME,pd.cinno as p_cinno,pd.ADD1 as p_ADD1,pd.ADD2 as p_ADD2,pd.ADD3 as p_ADD3,pd.CITY as p_CITY,pd.statename as p_state,                                       
pd.PINCODE as p_PINCODE,pd.PHONE1 as p_PHONE1,pd.PHONE2 as p_PHONE2,pd.FAX as p_FAX,pd.EMAIL as p_EMAIL,                                              
pd.WEBADDR as p_WEBADDR,pd.CGSTDT as p_CGSTDT,pd.CGST as p_CGST,pd.RANGE as p_RANGE,pd.DIVISION as p_DIVISION,                                              
pd.COMM_CODE as p_COMM_CODE,pd.PAN as p_PAN,pd.TINNO as p_TINNO,pd.ecc as p_ecc,pd.DIVNAME,pd.DIV_PRINTNAME,                                              
pd.DIV_UNITNAME,(select DIV_LOGO FROM pp_divmas WHERE DIVCODE=@DIVCODE)DIV_LOGO,pd.gstinno AS p_gstinno,pd.gststatecode as p_gststcode,          
f.gstinno f_gstinno,f.gststatecode AS f_gststatecode,pd.COLLECTORATE,                
t.scrdesc AS prod_desc,left(hsn.code,4) AS hsn,t.hsn AS item_hsn,hsn.DESCRIPTION,                 
a.INV_TYPE,a.INVONO,a.INVDT,                
--isnull(pd.YarnInvPrefix,'')+ISNULL(INVTYPE.invprinthead,'')+'/'+(SELECT isnull(SUBSTRING( MAX(AYEAR),3,LEN(MAX(AYEAR))),'') FROM PP_YEAR)+'/'+                
--right(a.INVONO,5) as inv_noPrefix,                
--isnull(pd.YarnInvPrefix,'') AS inv_prefix,isnull(pd.YarnInvPrefix,'')+              
--    (SELECT isnull(SUBSTRING( MAX(AYEAR),3,LEN(MAX(AYEAR))),'') FROM PP_YEAR)+'/'+              
-- right(a.INVONO,5) as inv_noPrefix,     
a.inv_type +'/'+ right(a.INVoNO,5)+'/'+RIGHT('0' + CAST(YEAR(DATEADD(MONTH,-3,a.INVDT)) % 100 AS VARCHAR(2)), 2) + '-' + RIGHT('0' + CAST((YEAR(DATEADD(MONTH,-3,a.INVDT)) + 1) % 100 AS VARCHAR(2)), 2) as inv_noPrefix,                                                          
ISNULL(pd.HODivname,'') AS ho_add1,ISNULL(pd.HOADD1,'')as ho_add2,ISNULL(pd.HOCity,'')+ISNULL(pd.HOState,'')+'-'+ISNULL(pd.HOPin,'') AS ho_add3,pd.HOEmail,pd.HOPhone,                    
0.00 AS cashDiscountAmt,'' AS LOTCODE,                
case when a.rcm ='Y' then 'YES' Else 'NO' End rcm,                                
f.slcode as f_slcode,  --    a.EDUCESS_AMT,a.HSCESS_AMT,                                  
f.slname AS f_slname,isnull(f.add1,'') AS f_add1,isnull(f.add2,'') AS f_add2,isnull(f.add3,'') AS f_add3,isnull(f.city,'') AS f_city,isnull(f.pin,'') AS f_pin,                                  
f.state AS f_stateOld,f.country AS f_country,f.tngst AS f_tngst,f.tngstdt AS f_tngstdt,f.TINNO AS f_TINNO,f.pan as f_pan,                                              
b.PROD_CODE AS PRODUCT_CODE,t.UOM,                
k.NAME,k.BRANCH,k.ADD1,k.ADD2,k.ADD3,
isnull((select top 1 rtrim(ps.name) + ' (' + right('0' + rtrim(ps.gststatecode), 2) + ')' from IG_STATE ps
        where ps.gststatecode = isnull((select top 1 nullif(rtrim(da.gststatecode),'') from ig_deladd da
                                        where da.slcode = a.PARTY_CODE and da.delcode = a.Del_Code), f.gststatecode)),'') AS d_cname,                
isnull(k.IFSCCode,'') as IFSCCode,  isnull(k.acno,'') as acno,                
b.rate,b.QTY,isnull(b.AMOUNT,0.00) as itemTaxableValue,b.AMOUNT as itemValue,b.TOTALAMT AS itemTotalAmt,                
b.CESS_AMT,b.cgstper,isnull(b.cgstamt,0.00) AS cgstamt,b.sgstper,isnull(b.sgstamt,0.00) AS sgstamt,b.igstper,isnull(b.igstamt,0.00) AS igstamt,a.TAX_CODE,b.BED_PER,                
a.CEX_INV_TYPE,a.PAY_MODE,a.DEL_DATE,a.CREDIT_DAY AS crdays,a.CARR_CODE, a.LR_NUMBER AS lrno, a.LRDATE,               
          
f.slname AS consignee_name,          
--f.gstinno AS consignee_gstinno,                                      
--isnull(a.cons_add1,'') AS consignee_add1,isnull(a.cons_add2,'') AS consignee_add2,isnull(a.cons_add3,'') AS consignee_city,isnull(a.cons_add4,'') AS consignee_add4,                
--isnull(fst.gststatecode,0) AS consignee_statecode,                                    
--isnull(fst.NAME,'') AS consignee_statename, '' consignee_pin,f.pan as cosnsignee_Pan,          
          
a.PREP_TIME,a.REM_TIME,a.remarks,a.MATL_VALUE,a.BED_AMT,                 
b.st_per,a.bed_amt,b.bed_per,b.AED_PER,a.AED_AMT,b.SC_PER,a.SC_AMT,a.TAX AS taxAmt,a.TOTALAMT,a.VEHICLENO,a.EDU_CESSAMT,a.LESS_DUTY,a.CESS_AMT,a.roundoff,a.others,                
a.hs_CessAmt,a.TCs_per,a.tcs_amt,a.cgstamt AS headcgstamt,a.sgstamt AS headsgstamt,a.igstamt AS headigstamt,a.Bags_Det,                
a.carr_code, car.name  AS carrier_name,                
(CASE WHEN a.PAY_MODE='D' THEN 'Direct' WHEN a.PAY_MODE='A' THEN 'Demand Acceptence' when a.PAY_MODE='P' THEN 'Demand Payment' END)PayTerm_Desc,              
INVTYPE.invprinthead,INVTYPE.[DESCRIPTION] AS invType_description, a.REM_TIME,l.slname as agent,'' as po_no,'' as po_date,0 as freight,0  as insurance              
,(select max(irn_no) from  IG_WEinvoice einv where einv.divcode=a.divcode and einv.inv_no=a.INVONO and  einv.inv_type=a.inv_type and einv.date=a.INVDT and  isnull(einv.irn_no,'')<>'') irno                              
 ,(select max(ack_no)  ack_no  from  IG_WEinvoice einv where einv.divcode=a.divcode and einv.inv_no=a.INVONO and  einv.inv_type=a.inv_type and einv.date=a.INVDT and  isnull(einv.irn_no,'')<>'') ackno                              
 ,(select max(ack_date) ack_date from  IG_WEinvoice einv where einv.divcode=a.divcode and einv.inv_no=a.INVONO and  einv.inv_type=a.inv_type and einv.date=a.INVDT and  isnull(einv.irn_no,'')<>'') ackdt                              
 ,(select   QrcodeImg from   IG_WEinvoice einv where einv.divcode=a.divcode and einv.inv_no=a.INVONO and  einv.inv_type=a.inv_type ) QrImg,          
                                                                               
case when isnull(a.cons_add1 ,'') <> '' then isnull(a.cons_add1,'') else isnull(f.add1,'') end AS consignee_add1,                                          
case when isnull(a.cons_add2 ,'') <> '' then isnull(a.cons_add2,'')  else isnull(f.add2,'') end AS consignee_add2,                                                      
case when isnull(a.cons_add4 ,'') <> '' then isnull(a.cons_add4,'')  else ISNULL(f.add3,'') end AS consignee_add3, ''consignee_add4,                                                     
case when isnull(a.cons_add3 ,'') <> '' then isnull(a.cons_add3,'')  else isnull(f.city,'') end AS consignee_city,                                          
case when isnull(f.pin,'') <> '' then isnull(f.pin,'')  else  isnull(f.pin,'') end AS consignee_pin,            
case when isnull(f.state ,'') <> '' then isnull((select isnull(dd.name,'') from IG_STATE dd where f.GSTSTATECODE=dd.GSTSTATECODE ),'') else isnull(f.state,'') end AS consignee_statename,          
case when isnull(f.gstinno ,'') <> '' then isnull(f.gstinno ,'')  else f.gstinno  end AS consignee_gstinno,                                          
case when isnull(fst.gststatecode ,'') <> '' then isnull(fst.gststatecode,'')  else isnull(fst.gststatecode,'') end AS consignee_statecode,           
case when isnull(f.pan ,'') <> '' then isnull(f.pan,'')  else  isnull(f.pan,'') end AS cosnsignee_pan,'N'Cancelflg            
            
FROM  -- ig_winvhd a,ig_winvdt m,ig_scraptype c,fa_slmas d,ig_Carrier f, pp_divmas p                                            
ig_winvhd a                                              
INNER JOIN ig_winvdt b ON b.DIVCODE = a.DIVCODE AND b.INV_TYPE = a.INV_TYPE AND b.INVONO = a.INVONO                
INNER JOIN PP_DIVMAS pd ON pd.DIVCODE = a.DIVCODE                
left JOIN IG_INVTYPE INVTYPE ON INVTYPE.DIVCODE=a.DIVCODE AND INVTYPE.INV_TYPE=a.INV_TYPE  AND  INVTYPE.DIVCODE =  pd.divcode                
left join ig_scraptype t ON b.PROD_CODE=t.scrtyp AND b.DIVCODE=t.DIVCODE                   
left JOIN ig_HSNCODE hsn ON hsn.CODE=b.HSN  AND  hsn.CODE = t.hsn                   
INNER JOIN FA_SLMAS f ON f.slcode=a.PARTY_CODE                
LEFT OUTER JOIN FA_SLMAS L ON L.slcode=a.party_CODE                
left JOIN ig_state fst  ON fst.gststatecode=f.gststatecode                 
LEFT OUTER JOIN IG_BANK k ON  k.BANK_CODE = a.BANK                  
left JOIN IG_AREA area ON area.AREA_CODE=a.despatch_to                   
left outer join ig_carrier car on car.carrier_code =a.CARR_CODE                
LEFT OUTER JOIN IG_NOTIFY n ON n.NOTIFY_CODE=a.CEX_INV_TYPE                   
WHERE  a.divcode = @divcode and a.INVONO = @INV_NO and a.INV_TYPE = @INV_TYPE                
END
GO

-- The numbering rows of the current and later financial years (repeatable).
EXEC dbo.KSP_SpinRiseScrapSales_OpenYearNumbering;
GO
PRINT 'Deployment finished. Check that no error is shown above.';
GO
