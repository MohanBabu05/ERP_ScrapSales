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
