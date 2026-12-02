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
