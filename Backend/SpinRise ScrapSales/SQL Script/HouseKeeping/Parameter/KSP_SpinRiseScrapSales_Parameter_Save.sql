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
