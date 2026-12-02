/*
    KSP_SpinRiseScrapSales_InvoiceType_GetList
    Scrap Sales > Setup > Invoice Type (legacy VB6 InvType.frm, ModuleMenu mnucomm, module 15).
    Table dbo.IG_INVTYPE - one set per division; number control in dbo.IG_DOCCONTROL (DOC_TYPE 'I').

    Replaces the VB inline list (select * from ig_invtype where divcode = '<division>') and the
    Transaction head lookup (select tchead from fa_tcmas where tc = <TC_CODE>). @Code narrows to one row.

    Test:  EXEC KSP_SpinRiseScrapSales_InvoiceType_GetList @DivCode = '01'

    Re-runnable: creates a stub only when the procedure is missing, then ALTERs it.
*/
IF OBJECT_ID('dbo.KSP_SpinRiseScrapSales_InvoiceType_GetList', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_SpinRiseScrapSales_InvoiceType_GetList AS RETURN 0;');
GO

ALTER PROCEDURE dbo.KSP_SpinRiseScrapSales_InvoiceType_GetList
    @DivCode VARCHAR(5),
    @Code    VARCHAR(10) = NULL
AS
BEGIN
    SET NOCOUNT ON;

    SET @DivCode = LTRIM(RTRIM(ISNULL(@DivCode, '')));
    SET @Code    = NULLIF(UPPER(LTRIM(RTRIM(@Code))), '');

    SELECT
        RTRIM(t.INV_TYPE) AS Code,
        RTRIM(ISNULL(t.DESCRIPTION, '')) AS Description,
        RTRIM(ISNULL(t.INV_CAT, '')) AS InvCat,
        RTRIM(ISNULL(t.CEX_REF_CY, '')) AS CexRefCy,
        RTRIM(ISNULL(t.CEX_REF_CSY, '')) AS CexRefCsy,
        RTRIM(ISNULL(t.CEX_REF_NCSY, '')) AS CexRefNcsy,
        t.DocNoGrp AS DocNoGrp,
        t.CexNogrp AS CexNoGrp,
        RTRIM(ISNULL(t.DIVGRP, '')) AS DivGrp,
        CAST(ISNULL(t.TC_CODE, 0) AS INT) AS TcCode,
        RTRIM(ISNULL((SELECT TOP 1 c.tchead FROM dbo.fa_tcmas c WHERE c.tc = t.TC_CODE ORDER BY CASE WHEN c.divcode = @DivCode THEN 0 ELSE 1 END), '')) AS TcName,
        RTRIM(ISNULL(t.DECLARATION, '')) AS Declaration,
        RTRIM(ISNULL(t.FINAL_INVOICE, 'N')) AS FinalInvoice,
        RTRIM(ISNULL(t.FA_TRANSFER, 'N')) AS FaTransfer,
        RTRIM(ISNULL(t.DUTY, 'N')) AS Duty,
        RTRIM(ISNULL(t.CESS, 'N')) AS Cess,
        RTRIM(ISNULL(t.TAX, 'N')) AS Tax,
        RTRIM(ISNULL(t.CHARITY, 'N')) AS Charity,
        RTRIM(ISNULL(t.EDUCESS, 'N')) AS EduCess,
        RTRIM(ISNULL(t.hscess, 'N')) AS HsCess,
        RTRIM(ISNULL(t.HandlingCharges, 'N')) AS HandlingCharges,
        RTRIM(ISNULL(t.zero_accept_flg, 'N')) AS ZeroAcceptFlg,
        RTRIM(ISNULL(t.SALE_AC_L, '')) AS SaleAcL,
        RTRIM(ISNULL(t.SALE_AC_IS, '')) AS SaleAcIs,
        RTRIM(ISNULL(t.CGST_AC, '')) AS CgstAc,
        RTRIM(ISNULL(t.SGST_AC, '')) AS SgstAc,
        RTRIM(ISNULL(t.IGST_AC, '')) AS IgstAc,
        RTRIM(ISNULL(t.TCS_AC, '')) AS TcsAc,
        RTRIM(ISNULL(t.EConTCSAC, '')) AS EConTcsAc,
        RTRIM(ISNULL(t.HSonTCSAC, '')) AS HsOnTcsAc,
        RTRIM(ISNULL(t.Packing_Charges_AC, '')) AS PackingChargesAc,
        RTRIM(ISNULL(t.Hand_ACc, '')) AS HandAc,
        RTRIM(ISNULL(t.AdjustmentAC, '')) AS AdjustmentAc,
        RTRIM(ISNULL(t.ITAC, '')) AS ItAc,
        RTRIM(ISNULL(t.ITSCAC, '')) AS ItscAc,
        RTRIM(ISNULL(t.FREIGHT_AC, '')) AS FreightAc,
        RTRIM(ISNULL(t.INS_AC, '')) AS InsAc,
        RTRIM(ISNULL(t.RNDOFF_AC, '')) AS RndoffAc,
        RTRIM(ISNULL(t.OTHERS_AC, '')) AS OthersAc,
        RTRIM(ISNULL(t.TAX_AC, '')) AS TaxAc,
        RTRIM(ISNULL(t.LSC_AC, '')) AS LscAc,
        RTRIM(ISNULL(t.CST_AC, '')) AS CstAc,
        RTRIM(ISNULL(t.CESS_AC_L, '')) AS CessAcL,
        RTRIM(ISNULL(t.CESS_AC_IS, '')) AS CessAcIs,
        RTRIM(ISNULL(t.EDUCess_AC, '')) AS EduCessAc,
        RTRIM(ISNULL(t.HSCess_AC, '')) AS HsCessAc,
        RTRIM(ISNULL(t.BED_AC_L, '')) AS BedAcL,
        RTRIM(ISNULL(t.BED_AC_IS, '')) AS BedAcIs,
        RTRIM(ISNULL(t.AED_AC_L, '')) AS AedAcL,
        RTRIM(ISNULL(t.AED_AC_IS, '')) AS AedAcIs,
        RTRIM(ISNULL(t.CHARITY_AC_L, '')) AS CharityAcL,
        RTRIM(ISNULL(t.CHARITY_AC_IS, '')) AS CharityAcIs,
        RTRIM(ISNULL(t.ARE1_AC, '')) AS Are1Ac,
        RTRIM(ISNULL(t.ARE1RG_AC, '')) AS Are1RgAc,
        RTRIM(ISNULL(t.USER_ID, '')) AS UserId,
        t.ENTDATE AS EntDate
    FROM dbo.IG_INVTYPE t
    WHERE t.DIVCODE = @DivCode
      AND (@Code IS NULL OR t.INV_TYPE = @Code)
    ORDER BY t.INV_TYPE;
END
GO
