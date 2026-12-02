/*
    Deploy_Queries_HouseKeeping_28Nov2026
    Queries > Invoice Details, Sales Transaction; House Keeping > Parameter, Processing Date.
    Run on the Scrap Sales database (JAT). Re-runnable.
    First adds the four missing columns to ig_wparam (empty; no data is changed), then creates
    or alters 6 procedures. Same text as the files in the Queries and HouseKeeping folders.
*/

/*
    00_ig_wparam_Add_Columns
    Scrap Sales > House Keeping > Parameter. The ERP 7.4 Parameter and Scrap Invoice screens read
    four columns that some databases (JAT) do not have yet:

        EInvoice_Btn        E-Invoice used (Y / N)
        EInvoice_URL        E-Invoice portal address
        PackCharge_Add_Tax  packing charges added for tax (Y / N)
        PackCharge_Add_Tcs  packing charges added for TCS (Y / N)

    Adds only the missing columns, empty (NULL). No existing data is changed. Re-runnable.
    Run before the Parameter procedures.
*/
IF COL_LENGTH('dbo.ig_wparam', 'EInvoice_Btn') IS NULL
    ALTER TABLE dbo.ig_wparam ADD EInvoice_Btn CHAR(1) NULL;
GO
IF COL_LENGTH('dbo.ig_wparam', 'EInvoice_URL') IS NULL
    ALTER TABLE dbo.ig_wparam ADD EInvoice_URL VARCHAR(100) NULL;
GO
IF COL_LENGTH('dbo.ig_wparam', 'PackCharge_Add_Tax') IS NULL
    ALTER TABLE dbo.ig_wparam ADD PackCharge_Add_Tax CHAR(1) NULL;
GO
IF COL_LENGTH('dbo.ig_wparam', 'PackCharge_Add_Tcs') IS NULL
    ALTER TABLE dbo.ig_wparam ADD PackCharge_Add_Tcs CHAR(1) NULL;
GO

/*
    KSP_SpinRiseScrapSales_Parameter_Get
    Scrap Sales > House Keeping > Parameter (ERP 7.4 Parameter screen). Table dbo.ig_wparam,
    one row for each division. Returns no row when the division has none yet.

    Blank flags are returned as 'N' and blank rounding values as 0, as the ERP 7.4 screen showed them.

    Needs 00_ig_wparam_Add_Columns.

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
        LTRIM(RTRIM(ISNULL(p.EInvoice_URL, '')))                                AS EInvoiceUrl
    FROM dbo.ig_wparam p
    WHERE p.divcode = @DivCode;
END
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

    Needs 00_ig_wparam_Add_Columns.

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
    @EInvoiceUrl       VARCHAR(500) = NULL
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
                 EInvoice_Btn, EInvoice_URL, PackCharge_Add_Tax, PackCharge_Add_Tcs)
            VALUES
                (@DivCode, @InvNoEdit, @AssessableRound, 0, 0, 0, 0, @TaxRound, 0,
                 @InvoiceTotalRound, @TcsRound, 0, 0, 0, 0, 0,
                 @TaxAddForTcs, @CgstRound, @SgstRound, @IgstRound, @TaxIncludesTcs,
                 @EInvoice, @EInvoiceUrl, @PackingForTax, @PackingForTcs);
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
                   EInvoice_Btn = @EInvoice, EInvoice_URL = @EInvoiceUrl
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

/*
    KSP_SpinRiseScrapSales_ProcessingDate_Check
    Scrap Sales > House Keeping > Processing Date (ERP 7.4 Change Processing Date). Nothing is
    saved: as in ERP 7.4 the processing date belongs to the logged-in session. This procedure
    checks the new date and returns its financial year.

    Rules (ERP 7.4):
      - not later than the system date;
      - a transaction year (IG_TRANYEAR) is defined for it. ERP 7.4 looked up the date being
        replaced; here the new date is checked.
      - it falls within a financial year (PP_YEAR), the same rule the login uses.

    Test (read-only):  EXEC dbo.KSP_SpinRiseScrapSales_ProcessingDate_Check '2026-04-01'

    Re-runnable: creates a stub only when the procedure is missing, then ALTERs it.
*/
IF OBJECT_ID('dbo.KSP_SpinRiseScrapSales_ProcessingDate_Check', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_SpinRiseScrapSales_ProcessingDate_Check AS RETURN 0;');
GO

ALTER PROCEDURE dbo.KSP_SpinRiseScrapSales_ProcessingDate_Check
    @ProcessingDate DATE
AS
BEGIN
    SET NOCOUNT ON;

    IF @ProcessingDate IS NULL
        BEGIN RAISERROR('Processing Date is required.', 16, 1); RETURN; END;
    IF @ProcessingDate > CAST(GETDATE() AS DATE)
        BEGIN RAISERROR('Processing Date must be earlier or equal to System Date.', 16, 1); RETURN; END;
    IF NOT EXISTS (SELECT 1 FROM dbo.IG_TRANYEAR
                   WHERE @ProcessingDate BETWEEN CAST(START_DATE AS DATE) AND CAST(END_DATE AS DATE))
        BEGIN RAISERROR('Please define Year Number for this Processing Date.', 16, 1); RETURN; END;
    IF NOT EXISTS (SELECT 1 FROM dbo.PP_YEAR
                   WHERE @ProcessingDate BETWEEN CAST(AYFDATE AS DATE) AND CAST(AYLDATE AS DATE))
        BEGIN RAISERROR('Selected date does not fall within any financial year.', 16, 1); RETURN; END;

    SELECT TOP 1
        @ProcessingDate      AS ProcessingDate,
        CAST(AYFDATE AS DATE) AS YearFrom,
        CAST(AYLDATE AS DATE) AS YearTo
    FROM dbo.PP_YEAR
    WHERE @ProcessingDate BETWEEN CAST(AYFDATE AS DATE) AND CAST(AYLDATE AS DATE)
    ORDER BY AYFDATE DESC;
END
GO

/*
    KSP_SpinRiseScrapSales_Query_InvoiceDetails
    Scrap Sales > Queries > Invoice Details (ERP 7.4 Invoice Details screen): the invoices of one
    invoice type within an invoice number range and a customer range, with the total quantity.

    Only the invoices of the logged-in division and of scrap customers (MasterLen.PTYPE_SCRAP).
    Cancelled invoices are listed and marked.

    Test (read-only):
        EXEC dbo.KSP_SpinRiseScrapSales_Query_InvoiceDetails '01', 'SS', '23000001', '25999999', 'D3A0001', 'D7Z9999'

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
    @ToParty   VARCHAR(20)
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

    SELECT
        RTRIM(h.INVONO)                                          AS InvNo,
        RTRIM(h.INV_TYPE)                                        AS InvType,
        h.INVDT                                                  AS InvDate,
        RTRIM(ISNULL(h.PARTY_CODE, ''))                          AS PartyCode,
        RTRIM(COALESCE(f.slname, h.PARTY_NAME, ''))              AS PartyName,
        ISNULL(q.Qty, 0)                                         AS Qty,
        ISNULL(h.TOTALAMT, 0)                                    AS TotalAmount,
        CAST(CASE WHEN ISNULL(h.cancelled, 'N') = 'Y' THEN 1 ELSE 0 END AS BIT) AS Cancelled
    FROM dbo.ig_winvhd h
    LEFT JOIN dbo.FA_SLMAS f ON f.slcode = h.PARTY_CODE
    OUTER APPLY (SELECT SUM(d.QTY) AS Qty FROM dbo.ig_winvdt d
                 WHERE d.DIVCODE = h.DIVCODE AND d.INV_TYPE = h.INV_TYPE AND d.INVONO = h.INVONO) q
    WHERE h.DIVCODE = @DivCode
      AND h.INV_TYPE = @InvType
      AND h.INVONO BETWEEN @FromInvNo AND @ToInvNo
      AND h.PARTY_CODE BETWEEN @FromParty AND @ToParty
      AND EXISTS (SELECT 1 FROM dbo.MasterLen m
                  WHERE CHARINDEX(',' + LEFT(h.PARTY_CODE, 2) + ',', ',' + REPLACE(ISNULL(m.PTYPE_SCRAP, ''), ' ', '') + ',') > 0)
    ORDER BY h.INVONO;
END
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
        CAST(ISNULL(d.AMOUNT, 0) + ISNULL(d.packchrg_amt, 0) + ISNULL(d.CESS_AMT, 0) AS DECIMAL(15, 2)) AS TaxableValue,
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

/*
    KSP_SpinRiseScrapSales_Query_SalesTransaction
    Scrap Sales > Queries > Sales Transaction (ERP 7.4 "Scrap Invoice List" pivot, which read the
    view Vw_ScrapInvoiceDetails; that view is not on every database).

    One row for each invoice, scrap type and rate between the two invoice dates, with the quantity
    and total amount of its lines added up. (The view merged identical lines and counted their
    amount only once.) The screen groups the rows by invoice, customer or scrap type.

    Only the logged-in division and scrap customers (MasterLen.PTYPE_SCRAP).
    @Status: A = all invoices, N = not cancelled, Y = cancelled.

    Test (read-only):
        EXEC dbo.KSP_SpinRiseScrapSales_Query_SalesTransaction '01', '2025-04-01', '2026-03-31', 'A'

    Re-runnable: creates a stub only when the procedure is missing, then ALTERs it.
*/
IF OBJECT_ID('dbo.KSP_SpinRiseScrapSales_Query_SalesTransaction', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_SpinRiseScrapSales_Query_SalesTransaction AS RETURN 0;');
GO

ALTER PROCEDURE dbo.KSP_SpinRiseScrapSales_Query_SalesTransaction
    @DivCode  VARCHAR(2),
    @FromDate DATE,
    @ToDate   DATE,
    @Status   VARCHAR(5) = 'A'
AS
BEGIN
    SET NOCOUNT ON;

    SET @Status = UPPER(LTRIM(RTRIM(ISNULL(@Status, 'A'))));

    IF @FromDate IS NULL OR @ToDate IS NULL BEGIN RAISERROR('From Date and To Date are required.', 16, 1); RETURN; END;
    IF @FromDate > @ToDate                  BEGIN RAISERROR('From Date should not be greater than To Date.', 16, 1); RETURN; END;
    IF @Status NOT IN ('A', 'N', 'Y')       BEGIN RAISERROR('Select the invoice status.', 16, 1); RETURN; END;

    SELECT
        RTRIM(h.INV_TYPE)                                       AS InvType,
        RTRIM(h.INVONO)                                         AS InvNo,
        h.INVDT                                                 AS InvDate,
        RTRIM(ISNULL(h.PARTY_CODE, ''))                         AS PartyCode,
        RTRIM(COALESCE(f.slname, h.PARTY_NAME, ''))             AS PartyName,
        RTRIM(ISNULL(d.PROD_CODE, ''))                          AS ScrapCode,
        RTRIM(COALESCE(t.scrdesc, MAX(d.PROD_DESC), ''))        AS ScrapName,
        RTRIM(ISNULL(t.uom, ''))                                AS Uom,
        ISNULL(d.RATE, 0)                                       AS Rate,
        SUM(ISNULL(d.QTY, 0))                                   AS Qty,
        SUM(ISNULL(d.TOTALAMT, 0))                              AS TotalAmount,
        CAST(CASE WHEN ISNULL(h.cancelled, 'N') = 'Y' THEN 1 ELSE 0 END AS BIT) AS Cancelled
    FROM dbo.ig_winvhd h
    INNER JOIN dbo.ig_winvdt d ON d.DIVCODE = h.DIVCODE AND d.INV_TYPE = h.INV_TYPE AND d.INVONO = h.INVONO
    LEFT JOIN dbo.ig_scraptype t ON t.divcode = d.DIVCODE AND t.scrtyp = d.PROD_CODE
    LEFT JOIN dbo.FA_SLMAS f ON f.slcode = h.PARTY_CODE
    WHERE h.DIVCODE = @DivCode
      AND h.INVDT >= @FromDate AND h.INVDT < DATEADD(DAY, 1, @ToDate)
      AND (@Status = 'A' OR ISNULL(h.cancelled, 'N') = @Status)
      AND EXISTS (SELECT 1 FROM dbo.MasterLen m
                  WHERE CHARINDEX(',' + LEFT(h.PARTY_CODE, 2) + ',', ',' + REPLACE(ISNULL(m.PTYPE_SCRAP, ''), ' ', '') + ',') > 0)
    GROUP BY h.INV_TYPE, h.INVONO, h.INVDT, h.PARTY_CODE, f.slname, h.PARTY_NAME, h.cancelled,
             d.PROD_CODE, t.scrdesc, t.uom, d.RATE
    ORDER BY h.INVONO, h.INV_TYPE, d.PROD_CODE, d.RATE;
END
GO
