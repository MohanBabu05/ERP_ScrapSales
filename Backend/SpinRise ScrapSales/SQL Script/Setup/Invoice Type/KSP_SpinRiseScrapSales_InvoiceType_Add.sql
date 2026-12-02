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
