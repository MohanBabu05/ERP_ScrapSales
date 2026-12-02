/*
    KSP_SpinRiseScrapSales_CustomerMaster_Usage
    Scrap Sales > Masters > Customer. Helper of _GetList, _Save and _Delete: finds which records use
    the given customers.

    The caller creates both temp tables and fills #CustCodes:
        CREATE TABLE #CustCodes (slcode VARCHAR(7) COLLATE DATABASE_DEFAULT PRIMARY KEY);
        CREATE TABLE #CustUse   (slcode VARCHAR(7) COLLATE DATABASE_DEFAULT, Reason VARCHAR(60), IsTransaction BIT, Seq INT);

    The ERP 7.4 delete check joined fa_cstrn, IG_RCONTHD and IG_RBOHD in one query, so it only refused a
    delete when all three tables had rows. Here every table is checked on its own. A table or column that
    a database does not have is skipped.

    FA_SLMAS is shared with Financial Accounting, so the account tables are listed even when this database
    holds no scrap customer in them today.

    IsTransaction = 1: sales, despatch, stores or account records (the Customer Name is then locked).
    IsTransaction = 0: other records that still stop a delete (agent mapping, courier register).

    Re-runnable: creates a stub only when the procedure is missing, then ALTERs it.
*/
IF OBJECT_ID('dbo.KSP_SpinRiseScrapSales_CustomerMaster_Usage', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_SpinRiseScrapSales_CustomerMaster_Usage AS RETURN 0;');
GO

ALTER PROCEDURE dbo.KSP_SpinRiseScrapSales_CustomerMaster_Usage
AS
BEGIN
    SET NOCOUNT ON;

    DECLARE @Ref TABLE (Seq INT IDENTITY(1,1), Tbl SYSNAME, Col SYSNAME, Reason VARCHAR(60), IsTransaction BIT);

    INSERT INTO @Ref (Tbl, Col, Reason, IsTransaction) VALUES
        ('ig_winvhd',                 'PARTY_CODE',     'scrap invoices',            1),
        ('ig_winh',                   'PARTY_CODE',     'waste sales records',       1),
        ('IG_GOODSRECPT',             'PARTY_CODE',     'goods receipts',            1),
        ('ig_bohd',                   'CUST_CODE',      'sales orders',              1),
        ('IG_RBOHD',                  'CUST_CODE',      'sales orders',              1),
        ('KNWVG_BOHD',                'CUST_CODE',      'sales orders',              1),
        ('ig_conthd',                 'CUST_CODE',      'sales contracts',           1),
        ('IG_rCONTHD',                'CUST_CODE',      'sales contracts',           1),
        ('KN_CONTHD',                 'CUST_CODE',      'sales contracts',           1),
        ('EX_SALESCONTRACThd',        'CUSTCODE',       'export contracts',          1),
        ('ex_proformainvoicehd',      'consigneecode',  'export records',            1),
        ('EX_invoicepreshiphd',       'CONSIGNEECODE',  'export records',            1),
        ('EX_preshippackhd',          'CONSIGNEECODE',  'export records',            1),
        ('EX_POSTSHIPPACKHD',         'CONSIGNEECODE',  'export records',            1),
        ('EX_shipinstrhd',            'CONSIGNEECODE',  'export records',            1),
        ('EX_INSDETAILS',             'CUSTCODE',       'export records',            1),
        ('ex_lchd',                   'buyercode',      'export records',            1),
        ('ig_invhd',                  'CUST_CODE',      'invoices',                  1),
        ('IG_RINVHD',                 'CUST_CODE',      'invoices',                  1),
        ('IG_PINVHD',                 'CUST_CODE',      'invoices',                  1),
        ('IG_FBINVHD',                'CUST_CODE',      'invoices',                  1),
        ('KN_INVHD',                  'CUST_CODE',      'invoices',                  1),
        ('RM_CINVHD',                 'CUST_CODE',      'invoices',                  1),
        ('IG_SRHD',                   'CUST_CODE',      'sales returns',             1),
        ('ig_Rsrhd',                  'CUST_CODE',      'sales returns',             1),
        ('KN_SalesReturnHD',          'CUST_CODE',      'sales returns',             1),
        ('IG_ORDCANCELhd',            'CUST_CODE',      'order cancellations',       1),
        ('KN_SaleorderCancelHD',      'CUST_CODE',      'order cancellations',       1),
        ('IG_PackingAdvise',          'cust_code',      'despatch packing advices',  1),
        ('IG_PackDetails',            'cust_code',      'packing records',           1),
        ('IG_RPackDetails',           'cust_code',      'packing records',           1),
        ('ig_CsmWohd',                'CustomerID',     'work orders',               1),
        ('KN_CutRollHD',              'Cust_code',      'knitting records',          1),
        ('kn_proghd',                 'kn_cust_code',   'knitting records',          1),
        ('KN_RECEIPTHD',              'kn_cust_code',   'knitting records',          1),
        ('KN_RECEIPTHD',              'slcode',         'knitting records',          1),
        ('KN_RollProductionHD',       'slcode',         'knitting records',          1),
        ('YN_TRNHEAD',                'SLCODE',         'yarn stock records',        1),
        ('yn_trntail1',               'rslcode',        'yarn stock records',        1),
        ('ig_TRNHEAD',                'SLCODE',         'stock records',             1),
        ('RM_ISSH',                   'slcode',         'raw material records',      1),
        ('PO_ORDH',                   'SLCODE',         'purchase orders',           1),
        ('PO_ENQL_DETL',              'slcode',         'purchase enquiries',        1),
        ('FA_CSTRN',                  'SLCODE',         'account transactions',      1),
        ('FA_ARECM',                  'SLCODE',         'receivable entries',        1),
        ('FA_ARCRD',                  'SLCODE',         'receivable entries',        1),
        ('FA_ARCRDL',                 'SLCODE',         'receivable entries',        1),
        ('fa_ReceiptVoucherDetails',  'SLCODE',         'receipt vouchers',          1),
        ('FA_PDC',                    'SLCODE',         'post-dated cheques',        1),
        ('FA_SALES',                  'SLCODE',         'account sales entries',     1),
        ('fa_tcs',                    'SLCODE',         'TCS entries',               1),
        ('IG_ApptoUnAppVoc',          'SLCode',         'voucher adjustments',       1),
        ('FA_APAYM',                    'SLCODE',         'payable entries',             1),
        ('FA_APAYMNEW',                 'SLCODE',         'payable entries',             1),
        ('FA_APDBT',                    'SLCODE',         'payable entries',             1),
        ('FA_APDBTL',                   'SLCODE',         'payable entries',             1),
        ('FA_APDBTSALES',               'SLCODE',         'payable entries',             1),
        ('FA_SALJVD',                   'SLCODE',         'sales journal entries',       1),
        ('FA_SALJVLINE',                'SLCODE',         'sales journal entries',       1),
        ('Fa_ModSales',                 'SLCODE',         'sales journal entries',       1),
        ('FA_ModSALJVLINE',             'SLCODE',         'sales journal entries',       1),
        ('FA_PURHD',                    'SLCODE',         'purchase entries',            1),
        ('FA_PURFRM',                   'SLCODE',         'purchase entries',            1),
        ('FA_modPURHD',                 'SLCODE',         'purchase entries',            1),
        ('FA_modRMPURHD',               'SLCODE',         'purchase entries',            1),
        ('FA_modSerPURHD',              'SLCODE',         'purchase entries',            1),
        ('FA_PaymentRequest',           'Slcode',         'payment requests',            1),
        ('fa_payvoucherdetails',        'SLCODE',         'payment vouchers',            1),
        ('FA_PayVoucherdetailsSL',      'SLCODE',         'payment vouchers',            1),
        ('FA_TDS',                      'SLCODE',         'TDS entries',                 1),
        ('FA_modTds',                   'SLCODE',         'TDS entries',                 1),
        ('FA_tdspayline',               'TSLCODE',        'TDS entries',                 1),
        ('fa_tdsCNo',                   'Slcode',         'TDS entries',                 1),
        ('FA_WCT',                      'SLCODE',         'tax entries',                 1),
        ('FA_MODWCT',                   'SLCODE',         'tax entries',                 1),
        ('FA_SERVICE_TAX',              'SLCODE',         'tax entries',                 1),
        ('FA_FORM_ISSH',                'SLCODE',         'tax form entries',            1),
        ('FA_FORM_RECH',                'SLCODE',         'tax form entries',            1),
        ('FA_DISCOUNT',                 'SLCODE',         'discount entries',            1),
        ('FA_LCDISCOUNT',               'SLCODE',         'discount entries',            1),
        ('FA_SUPADV',                   'slcode',         'advance entries',             1),
        ('fad_asset',                   'SLCODE',         'asset records',               1),
        ('FAD_ASADDN',                  'SLCODE',         'asset records',               1),
        ('FAD_ASRET',                   'slcode',         'asset records',               1),
        ('FAD_ASRET',                   'CUSTCODE',       'asset records',               1),
        ('IG_INVHDRCM',                 'CUST_CODE',      'invoices',                    1),
        ('ig_invhd',                    'KnitCustCode',   'invoices',                    1),
        ('kn_progdt',                   'kn_ojcpartycode', 'knitting records',            1),
        ('IG_YARNRECIPT_HD',            'SLCODE',         'yarn receipts',               1),
        ('IG_PORDH',                    'SLCODE',         'purchase orders',             1),
        ('YN_PORDH',                    'SLCODE',         'purchase orders',             1),
        ('PO_AORDH',                    'SLCODE',         'purchase orders',             1),
        ('PO_QUOTH',                    'SLCODE',         'purchase quotations',         1),
        ('IN_TRNHEAD',                  'SLCODE',         'stores records',              1),
        ('IN_PJH',                      'SLCODE',         'purchase entries',            1),
        ('IN_GPH',                      'PARTYCODE',      'gate passes',                 1),
        ('CN_ORDH',                     'SLCODE',         'cotton records',              1),
        ('CN_PJH',                      'SLCODE',         'cotton records',              1),
        ('cn_trnhead',                  'SLCODE',         'cotton records',              1),
        ('RM_OutpassHd',                'Slcode',         'raw material records',        1),
        ('RM_ISSRTNH',                  'slcode',         'raw material records',        1),
        ('RM_ORDCANCEL',                'SLCODE',         'raw material records',        1),
        ('FA_PartyCertificate',         'Slcode',         'party certificates',          0),
        ('FA_AccountDetail',            'Customer_ID',    'account details',             0),
        ('FA_SLUSERMAS',                'SLCODE',         'user mapping',                0),
        ('FA_SLUserMapDT',              'SLCode',         'user mapping',                0),
        ('IO_materialinward',           'slcode',         'material inward entries',     0),
        ('PO_SUPITEM',                'slcode',         'supplier item records',     0),
        ('QC_AUTOWRAP',               'slcode',         'quality records',           0),
        ('QC_CANSRLYH',               'CUST_CODE',      'quality records',           0),
        ('QC_COMPH',                  'CUST_CODE',      'quality records',           0),
        ('QC_SPGWRAP',                'slcode',         'quality records',           0),
        ('QC_TFTPIH',                 'slcode',         'quality records',           0),
        ('QC_UT5HD',                  'Slcode',         'quality records',           0),
        ('QC_vortexwrap',             'slcode',         'quality records',           0),
        ('IO_Courierinward',          'slcode',         'courier register entries',  0),
        ('IO_Courieroutward',         'slcode',         'courier register entries',  0),
        ('IO_Materialoutward',        'slcode',         'material outward entries',  0),
        ('gifttrans',                 'slcode',         'gift records',              0),
        ('FA_AGENTMAP',               'SLCODE',         'agent mapping',             0),
        ('FA_AGENTMAPNEW',            'SLCODE',         'agent mapping',             0);

    DECLARE @Seq INT = 1, @Max INT, @Tbl SYSNAME, @Col SYSNAME, @Reason VARCHAR(60), @IsTran BIT, @Sql NVARCHAR(1000);
    SELECT @Max = MAX(Seq) FROM @Ref;

    WHILE @Seq <= @Max
    BEGIN
        SELECT @Tbl = Tbl, @Col = Col, @Reason = Reason, @IsTran = IsTransaction FROM @Ref WHERE Seq = @Seq;

        IF OBJECT_ID(N'dbo.' + QUOTENAME(@Tbl), 'U') IS NOT NULL AND COL_LENGTH(N'dbo.' + QUOTENAME(@Tbl), @Col) IS NOT NULL
        BEGIN
            SET @Sql = N'INSERT INTO #CustUse (slcode, Reason, IsTransaction, Seq)
                         SELECT c.slcode, @Reason, @IsTran, @Seq FROM #CustCodes c
                         WHERE EXISTS (SELECT 1 FROM dbo.' + QUOTENAME(@Tbl) + N' t WHERE t.' + QUOTENAME(@Col) + N' = c.slcode);';
            EXEC sp_executesql @Sql, N'@Reason VARCHAR(60), @IsTran BIT, @Seq INT', @Reason, @IsTran, @Seq;
        END;

        SET @Seq += 1;
    END;

    -- Account balances: only a balance with an amount counts.
    IF OBJECT_ID(N'dbo.FA_SLBAL', 'U') IS NOT NULL
        EXEC sp_executesql N'INSERT INTO #CustUse (slcode, Reason, IsTransaction, Seq)
            SELECT c.slcode, ''account balances'', 1, 1000 FROM #CustCodes c
            WHERE EXISTS (SELECT 1 FROM dbo.FA_SLBAL b WHERE b.SLCODE = c.slcode
                          AND (ISNULL(b.DEBIT, 0) <> 0 OR ISNULL(b.CREDIT, 0) <> 0 OR ISNULL(b.PROVISIONS, 0) <> 0));';
END
GO
