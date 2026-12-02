/*
    Deploy_ScrapPartyTypes_28Nov2026
    Masters > Customer (new) and "scrap party types only" (MasterLen.PTYPE_SCRAP) for Setup > Delivery
    Address and the reports. Run on the Scrap Sales database (JAT). Re-runnable.
    Same text as the files in the Master, Setup and Reports folders.
*/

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

/*
    KSP_SpinRiseScrapSales_CustomerMaster_GetList
    Scrap Sales > Masters > Customer (ERP 7.4 Customer screen). Table dbo.FA_SLMAS (sub-ledger master,
    shared with Financial Accounting).

    Customers are the sub-ledgers whose ID starts with one of the scrap party types
    (MasterLen.PTYPE_SCRAP, e.g. D3,D7). Inactive ones are listed too, so they can be activated again.
    @SlCode = NULL returns all of them, else that one.

    Change 28-Nov-2026: the old tax details (TNGST, CST, TIN, ECC, Collectorate, Division, Range)
    are not returned; the screen no longer shows them.

    An old record without a City ID shows the City whose name and state match it, when exactly one does;
    nothing changes until the record is saved. The PIN Code is returned without spaces.

    Test (read-only):  EXEC KSP_SpinRiseScrapSales_CustomerMaster_GetList

    Re-runnable: creates a stub only when the procedure is missing, then ALTERs it.
    Needs KSP_SpinRiseScrapSales_CustomerMaster_Usage.
*/
IF OBJECT_ID('dbo.KSP_SpinRiseScrapSales_CustomerMaster_GetList', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_SpinRiseScrapSales_CustomerMaster_GetList AS RETURN 0;');
GO

ALTER PROCEDURE dbo.KSP_SpinRiseScrapSales_CustomerMaster_GetList
    @SlCode VARCHAR(7) = NULL
AS
BEGIN
    SET NOCOUNT ON;
    SET @SlCode = NULLIF(UPPER(LTRIM(RTRIM(@SlCode))), '');

    DECLARE @Types VARCHAR(200);
    SELECT TOP 1 @Types = ',' + REPLACE(ISNULL(PTYPE_SCRAP, ''), ' ', '') + ',' FROM dbo.MasterLen;

    CREATE TABLE #CustCodes (slcode VARCHAR(7) COLLATE DATABASE_DEFAULT PRIMARY KEY);
    CREATE TABLE #CustUse   (slcode VARCHAR(7) COLLATE DATABASE_DEFAULT, Reason VARCHAR(60), IsTransaction BIT, Seq INT);

    INSERT INTO #CustCodes (slcode)
    SELECT s.slcode FROM dbo.FA_SLMAS s
    WHERE CHARINDEX(',' + LEFT(s.slcode, 2) + ',', @Types) > 0
      AND (@SlCode IS NULL OR s.slcode = @SlCode);

    EXEC dbo.KSP_SpinRiseScrapSales_CustomerMaster_Usage;

    SELECT
        RTRIM(s.slcode)                                     AS SlCode,
        RTRIM(LEFT(s.slcode, 2))                            AS PartyTypeCode,
        RTRIM(ISNULL(pt.prtyhead, ''))                      AS PartyTypeName,
        LTRIM(RTRIM(ISNULL(s.slname, '')))                  AS CustomerName,
        RTRIM(ISNULL(s.abbr, ''))                           AS Abbr,
        RTRIM(ISNULL(s.PARTY_TYPE, ''))                     AS CustomerType,
        RTRIM(ISNULL(ct.DESCRIPTION, ''))                   AS CustomerTypeName,
        RTRIM(ISNULL(s.supptype, ''))                       AS SupplierType,
        RTRIM(ISNULL(s.pan, ''))                            AS Pan,
        RTRIM(ISNULL(s.gstinno, ''))                        AS GstinNo,
        RTRIM(ISNULL(s.gststatecode, ''))                   AS GstStateCode,
        CAST(CASE WHEN ISNULL(s.ISACTIVE, 'N') = 'Y' THEN 1 ELSE 0 END AS BIT) AS Active,
        RTRIM(ISNULL(s.add1, ''))                           AS Add1,
        RTRIM(ISNULL(s.add2, ''))                           AS Add2,
        RTRIM(ISNULL(s.add3, ''))                           AS Add3,
        RTRIM(ISNULL(COALESCE(NULLIF(RTRIM(s.areacode), ''), m.AREA_CODE), '')) AS AreaCode,
        RTRIM(ISNULL(s.city, ''))                           AS City,
        RTRIM(ISNULL(s.state, ''))                          AS StateName,
        RTRIM(ISNULL(s.country, ''))                        AS CountryName,
        REPLACE(RTRIM(ISNULL(s.pin, '')), ' ', '')          AS Pin,
        RTRIM(ISNULL(s.phone1, ''))                         AS Phone1,
        RTRIM(ISNULL(s.phone2, ''))                         AS Phone2,
        RTRIM(ISNULL(s.email, ''))                          AS Email,
        RTRIM(ISNULL(s.email2, ''))                         AS Email2,
        CASE WHEN UPPER(RTRIM(ISNULL(s.webaddr, ''))) = 'WWW.' THEN '' ELSE RTRIM(ISNULL(s.webaddr, '')) END AS WebSite,
        RTRIM(ISNULL(s.telegram, ''))                       AS Telegram,
        RTRIM(ISNULL(s.contper, ''))                        AS ContactPerson,
        RTRIM(ISNULL(s.contdesg, ''))                       AS Designation,
        RTRIM(ISNULL(s.contphone, ''))                      AS ContactPhone,
        RTRIM(ISNULL(s.fax, ''))                            AS Fax,
        RTRIM(ISNULL(s.BRCODE, ''))                         AS Agent1,
        RTRIM(ISNULL(a1.slname, ''))                        AS Agent1Name,
        RTRIM(ISNULL(s.AGENT_CODE, ''))                     AS Agent2,
        RTRIM(ISNULL(a2.slname, ''))                        AS Agent2Name,
        RTRIM(ISNULL(s.CARRIER_CODE, ''))                   AS CarrierCode,
        RTRIM(ISNULL(cr.NAME, ''))                          AS CarrierName,
        RTRIM(ISNULL(s.pay_terms, ''))                      AS PaymentTerms,
        CAST(s.crddays AS INT)                              AS CreditDays,
        s.crlimit                                           AS CreditLimit,
        RTRIM(ISNULL(s.UAM, ''))                            AS UamNo,
        RTRIM(ISNULL(s.TypeofEnterprise, ''))               AS EnterpriseType,
        RTRIM(ISNULL(s.GROUPCODE, ''))                      AS GroupCode,
        CAST(CASE WHEN EXISTS (SELECT 1 FROM #CustUse u WHERE u.slcode = s.slcode AND u.IsTransaction = 1)
                  THEN 1 ELSE 0 END AS BIT)                 AS HasTransactions
    FROM #CustCodes c
    INNER JOIN dbo.FA_SLMAS s ON s.slcode = c.slcode
    OUTER APPLY (SELECT TOP 1 p.prtyhead FROM dbo.FA_PRTY p WHERE p.prtytyp = LEFT(s.slcode, 2)) pt
    LEFT JOIN dbo.IG_CUSTTYPE ct ON ct.CUST_TYPE = s.PARTY_TYPE
    LEFT JOIN dbo.FA_SLMAS a1    ON a1.slcode = NULLIF(RTRIM(s.BRCODE), '')
    LEFT JOIN dbo.FA_SLMAS a2    ON a2.slcode = NULLIF(RTRIM(s.AGENT_CODE), '')
    OUTER APPLY (SELECT TOP 1 x.NAME FROM dbo.ig_carrier x WHERE x.CARRIER_CODE = NULLIF(RTRIM(s.CARRIER_CODE), '')) cr
    OUTER APPLY (SELECT MIN(ar.AREA_CODE) AS AREA_CODE
                 FROM dbo.IG_AREA ar
                 WHERE ISNULL(RTRIM(s.areacode), '') = ''
                   AND LTRIM(RTRIM(ar.NAME)) = LTRIM(RTRIM(s.city))
                   AND ar.STATE_CODE = s.state_code
                   AND ISNULL(ar.active, '') <> 'N'
                 HAVING COUNT(*) = 1) m
    ORDER BY s.slcode;
END
GO

/*
    KSP_SpinRiseScrapSales_CustomerMaster_Lookup
    Dropdown lists of Scrap Sales > Masters > Customer. One list per @Lookup:
      PARTYTYPE : party types of the scrap customers (FA_PRTY, MasterLen.PTYPE_SCRAP)
      CUSTTYPE  : customer types (IG_CUSTTYPE)
      CITY      : cities (IG_AREA) with the state, country and GST State ID the screen fills from them
      AGENT1    : sub-ledgers of MasterLen.Ptype_salesbroker
      AGENT2    : sub-ledgers of MasterLen.Ptype_salesAgent
      CARRIER   : carriers (ig_carrier)
    Every list returns Code, Name (CITY also StateName, CountryName, GstStateCode).

    Test (read-only):  EXEC KSP_SpinRiseScrapSales_CustomerMaster_Lookup 'CITY'

    Re-runnable: creates a stub only when the procedure is missing, then ALTERs it.
*/
IF OBJECT_ID('dbo.KSP_SpinRiseScrapSales_CustomerMaster_Lookup', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_SpinRiseScrapSales_CustomerMaster_Lookup AS RETURN 0;');
GO

ALTER PROCEDURE dbo.KSP_SpinRiseScrapSales_CustomerMaster_Lookup
    @Lookup VARCHAR(10)
AS
BEGIN
    SET NOCOUNT ON;

    DECLARE @Types VARCHAR(200);

    IF @Lookup = 'PARTYTYPE'
    BEGIN
        SELECT TOP 1 @Types = ',' + REPLACE(ISNULL(PTYPE_SCRAP, ''), ' ', '') + ',' FROM dbo.MasterLen;
        SELECT RTRIM(p.prtytyp) AS Code, RTRIM(MAX(p.prtyhead)) AS Name
        FROM dbo.FA_PRTY p
        WHERE CHARINDEX(',' + RTRIM(p.prtytyp) + ',', @Types) > 0
        GROUP BY p.prtytyp ORDER BY p.prtytyp;
        RETURN;
    END;

    IF @Lookup = 'CUSTTYPE'
    BEGIN
        SELECT RTRIM(CUST_TYPE) AS Code, RTRIM(ISNULL(DESCRIPTION, '')) AS Name
        FROM dbo.IG_CUSTTYPE ORDER BY DESCRIPTION;
        RETURN;
    END;

    IF @Lookup = 'CITY'
    BEGIN
        SELECT RTRIM(a.AREA_CODE)                       AS Code,
               UPPER(RTRIM(ISNULL(a.NAME, '')))         AS Name,
               UPPER(RTRIM(ISNULL(s.NAME, '')))         AS StateName,
               UPPER(RTRIM(ISNULL(c.NAME, '')))         AS CountryName,
               CASE WHEN LTRIM(RTRIM(ISNULL(s.gststatecode, ''))) IN ('', '0') THEN ''
                    ELSE RIGHT('00' + LTRIM(RTRIM(s.gststatecode)), 2) END AS GstStateCode
        FROM dbo.IG_AREA a
        LEFT JOIN dbo.IG_STATE   s ON s.STATE_CODE   = a.STATE_CODE
        LEFT JOIN dbo.IG_COUNTRY c ON c.COUNTRY_CODE = a.COUNTRY_CODE
        WHERE ISNULL(a.active, '') <> 'N'
        ORDER BY a.NAME;
        RETURN;
    END;

    IF @Lookup IN ('AGENT1', 'AGENT2')
    BEGIN
        SELECT TOP 1 @Types = ',' + REPLACE(ISNULL(CASE WHEN @Lookup = 'AGENT1' THEN Ptype_salesbroker ELSE Ptype_salesAgent END, ''), ' ', '') + ','
        FROM dbo.MasterLen;
        SELECT RTRIM(slcode) AS Code, RTRIM(ISNULL(slname, '')) AS Name
        FROM dbo.FA_SLMAS
        WHERE CHARINDEX(',' + LEFT(slcode, 2) + ',', @Types) > 0 AND ISNULL(ISACTIVE, 'Y') <> 'N'
        ORDER BY slname;
        RETURN;
    END;

    IF @Lookup = 'CARRIER'
    BEGIN
        SELECT RTRIM(CARRIER_CODE) AS Code, RTRIM(ISNULL(NAME, '')) AS Name
        FROM dbo.ig_carrier WHERE ISNULL(RTRIM(CARRIER_CODE), '') <> '' ORDER BY NAME;
        RETURN;
    END;

    RAISERROR('Unknown lookup.', 16, 1);
END
GO

/*
    KSP_SpinRiseScrapSales_CustomerMaster_Save
    Scrap Sales > Masters > Customer. Table dbo.FA_SLMAS (shared with Financial Accounting).
    One procedure for Add (@IsNew = 1, @SlCode ignored) and Modify (@IsNew = 0).

    ERP 7.4 rules kept:
      - Customer ID = Party Type + first letter of the name + 4-digit number (D3A0001).
      - Party Type, Customer Name, Address 1, City, GST State ID and Supplier Type are required.
      - Registered: GST Number is required, 15 characters, starts with the GST State ID and carries the
        PAN in characters 3 - 12.
      - Customer Name is not repeated in the same party type; GST Number is not repeated.
      - State, Country and GST State ID come from the City.
      - Customer Name is locked once the customer has transactions; Abbreviation and Customer Type are
        locked once filled.
    Checks added: length of every column the database triggers copy to, PAN / PIN / phone / e-mail
    formats, agent / carrier / city / customer type must exist.

    GST Number repeats are checked inside the same party type only: one firm often has a separate ledger
    for each kind of sale. Old values are checked again only when they change, except the format rules.

    Database triggers on FA_SLMAS add a delivery address and an audit log row; the Delivery ID is taken
    under the same lock the Delivery Address screen uses.

    Change 28-Nov-2026: the Old Tax Details are removed from the screen. This procedure no longer
    writes TNGST, CST, TIN, ECC, Collectorate, Division and Range: values already stored stay.

    Returns one row: SlCode = the saved Customer ID.

    Re-runnable: creates a stub only when the procedure is missing, then ALTERs it.
    Needs KSP_SpinRiseScrapSales_CustomerMaster_Usage.
*/
IF OBJECT_ID('dbo.KSP_SpinRiseScrapSales_CustomerMaster_Save', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_SpinRiseScrapSales_CustomerMaster_Save AS RETURN 0;');
GO

ALTER PROCEDURE dbo.KSP_SpinRiseScrapSales_CustomerMaster_Save
    @IsNew         BIT,
    @SlCode        VARCHAR(7)    = NULL,
    @PartyTypeCode VARCHAR(5)    = NULL,     -- used on Add only
    @CustomerName  VARCHAR(200),
    @Abbr          VARCHAR(30)   = NULL,
    @CustomerType  VARCHAR(5)    = NULL,
    @SupplierType  VARCHAR(5),
    @Pan           VARCHAR(30)   = NULL,
    @GstinNo       VARCHAR(30)   = NULL,
    @Active        BIT           = 1,
    @Add1          VARCHAR(200),
    @Add2          VARCHAR(200)  = NULL,
    @Add3          VARCHAR(200)  = NULL,
    @AreaCode      VARCHAR(10),
    @Pin           VARCHAR(30)   = NULL,
    @Phone1        VARCHAR(60)   = NULL,
    @Phone2        VARCHAR(60)   = NULL,
    @Email         VARCHAR(250)  = NULL,
    @Email2        VARCHAR(250)  = NULL,
    @WebSite       VARCHAR(100)  = NULL,
    @Telegram      VARCHAR(60)   = NULL,
    @ContactPerson VARCHAR(60)   = NULL,
    @Designation   VARCHAR(60)   = NULL,
    @ContactPhone  VARCHAR(60)   = NULL,
    @Fax           VARCHAR(60)   = NULL,
    @Agent1        VARCHAR(10)   = NULL,
    @Agent2        VARCHAR(10)   = NULL,
    @CarrierCode   VARCHAR(10)   = NULL,
    @PaymentTerms  VARCHAR(250)  = NULL,
    @CreditDays    INT           = NULL,
    @UserId        VARCHAR(15)   = NULL,
    @Ip            VARCHAR(20)   = NULL,
    @Host          VARCHAR(25)   = NULL
AS
BEGIN
    SET NOCOUNT ON;

    SET @SlCode        = UPPER(LTRIM(RTRIM(ISNULL(@SlCode, ''))));
    SET @PartyTypeCode = UPPER(LTRIM(RTRIM(ISNULL(@PartyTypeCode, ''))));
    SET @CustomerName  = UPPER(LTRIM(RTRIM(ISNULL(@CustomerName, ''))));
    SET @Abbr          = NULLIF(UPPER(LTRIM(RTRIM(@Abbr))), '');
    SET @CustomerType  = NULLIF(UPPER(LTRIM(RTRIM(@CustomerType))), '');
    SET @SupplierType  = UPPER(LTRIM(RTRIM(ISNULL(@SupplierType, ''))));
    SET @Pan           = NULLIF(UPPER(LTRIM(RTRIM(@Pan))), '');
    SET @GstinNo       = NULLIF(UPPER(LTRIM(RTRIM(@GstinNo))), '');
    SET @Add1          = UPPER(LTRIM(RTRIM(ISNULL(@Add1, ''))));
    SET @Add2          = NULLIF(UPPER(LTRIM(RTRIM(@Add2))), '');
    SET @Add3          = NULLIF(UPPER(LTRIM(RTRIM(@Add3))), '');
    SET @AreaCode      = UPPER(LTRIM(RTRIM(ISNULL(@AreaCode, ''))));
    SET @Pin           = NULLIF(UPPER(REPLACE(LTRIM(RTRIM(@Pin)), ' ', '')), '');
    SET @Phone1        = NULLIF(LTRIM(RTRIM(@Phone1)), '');
    SET @Phone2        = NULLIF(LTRIM(RTRIM(@Phone2)), '');
    SET @Email         = NULLIF(LTRIM(RTRIM(@Email)), '');
    SET @Email2        = NULLIF(LTRIM(RTRIM(@Email2)), '');
    SET @WebSite       = NULLIF(NULLIF(LTRIM(RTRIM(@WebSite)), ''), 'WWW.');
    SET @Telegram      = NULLIF(UPPER(LTRIM(RTRIM(@Telegram))), '');
    SET @ContactPerson = NULLIF(UPPER(LTRIM(RTRIM(@ContactPerson))), '');
    SET @Designation   = NULLIF(UPPER(LTRIM(RTRIM(@Designation))), '');
    SET @ContactPhone  = NULLIF(LTRIM(RTRIM(@ContactPhone)), '');
    SET @Fax           = NULLIF(LTRIM(RTRIM(@Fax)), '');
    SET @Agent1        = NULLIF(UPPER(LTRIM(RTRIM(@Agent1))), '');
    SET @Agent2        = NULLIF(UPPER(LTRIM(RTRIM(@Agent2))), '');
    SET @CarrierCode   = NULLIF(UPPER(LTRIM(RTRIM(@CarrierCode))), '');
    SET @PaymentTerms  = NULLIF(UPPER(LTRIM(RTRIM(@PaymentTerms))), '');

    DECLARE @Types VARCHAR(200), @BrokerTypes VARCHAR(200), @AgentTypes VARCHAR(200);
    SELECT TOP 1 @Types       = ',' + REPLACE(ISNULL(PTYPE_SCRAP, ''), ' ', '') + ',',
                 @BrokerTypes = ',' + REPLACE(ISNULL(Ptype_salesbroker, ''), ' ', '') + ',',
                 @AgentTypes  = ',' + REPLACE(ISNULL(Ptype_salesAgent, ''), ' ', '') + ','
    FROM dbo.MasterLen;

    -- FA_SLMAS also holds the ledgers of other modules: without the scrap party types nothing is saved.
    IF REPLACE(ISNULL(@Types, ''), ',', '') = ''
    BEGIN RAISERROR('The scrap party types are not defined (MasterLen PTYPE_SCRAP).', 16, 1); RETURN; END;

    -- The saved record on Modify.
    DECLARE @OldName VARCHAR(250), @OldAbbr VARCHAR(15), @OldCustType VARCHAR(2), @OldGstin VARCHAR(15),
            @OldArea VARCHAR(4), @OldAgent1 VARCHAR(8), @OldAgent2 VARCHAR(8), @OldCarrier VARCHAR(4), @OldActive BIT;

    IF @IsNew = 0
    BEGIN
        IF NOT EXISTS (SELECT 1 FROM dbo.FA_SLMAS WHERE slcode = @SlCode AND CHARINDEX(',' + LEFT(slcode, 2) + ',', @Types) > 0)
        BEGIN RAISERROR('Customer not found.', 16, 1); RETURN; END;

        SELECT @OldName     = UPPER(LTRIM(RTRIM(ISNULL(slname, '')))),
               @OldAbbr     = NULLIF(RTRIM(abbr), ''),
               @OldCustType = NULLIF(RTRIM(PARTY_TYPE), ''),
               @OldGstin    = NULLIF(UPPER(RTRIM(gstinno)), ''),
               @OldArea     = NULLIF(RTRIM(areacode), ''),
               @OldAgent1   = NULLIF(RTRIM(BRCODE), ''),
               @OldAgent2   = NULLIF(RTRIM(AGENT_CODE), ''),
               @OldCarrier  = NULLIF(RTRIM(CARRIER_CODE), ''),
               @OldActive   = CASE WHEN ISNULL(ISACTIVE, 'N') = 'Y' THEN 1 ELSE 0 END
        FROM dbo.FA_SLMAS WHERE slcode = @SlCode;

        SET @PartyTypeCode = LEFT(@SlCode, 2);
        IF @OldAbbr IS NOT NULL     SET @Abbr = @OldAbbr;
        IF @OldCustType IS NOT NULL SET @CustomerType = @OldCustType;
    END
    ELSE
    BEGIN
        IF @PartyTypeCode = ''  BEGIN RAISERROR('Party Type is required.', 16, 1); RETURN; END;
        IF LEN(@PartyTypeCode) <> 2 OR CHARINDEX(',' + @PartyTypeCode + ',', @Types) = 0
           OR NOT EXISTS (SELECT 1 FROM dbo.FA_PRTY WHERE prtytyp = @PartyTypeCode)
                                BEGIN RAISERROR('Invalid Party Type.', 16, 1); RETURN; END;
    END;

    -- Customer
    IF @CustomerName = ''       BEGIN RAISERROR('Customer Name is required.', 16, 1); RETURN; END;
    IF LEN(@CustomerName) > 60  BEGIN RAISERROR('Customer Name cannot exceed 60 characters.', 16, 1); RETURN; END;

    DECLARE @NameChanged BIT = CASE WHEN @IsNew = 1 OR @CustomerName <> @OldName THEN 1 ELSE 0 END;

    IF @NameChanged = 1
    BEGIN
        IF @CustomerName NOT LIKE '[A-Z]%'
            BEGIN RAISERROR('Customer Name must start with a letter.', 16, 1); RETURN; END;
        IF PATINDEX('%[^-A-Z0-9 .,&()/'']%', @CustomerName) > 0
            BEGIN RAISERROR('Customer Name can have only letters, numbers, spaces and . , & ( ) / - ''', 16, 1); RETURN; END;
    END;

    IF @IsNew = 0 AND @NameChanged = 1
    BEGIN
        CREATE TABLE #CustCodes (slcode VARCHAR(7) COLLATE DATABASE_DEFAULT PRIMARY KEY);
        CREATE TABLE #CustUse   (slcode VARCHAR(7) COLLATE DATABASE_DEFAULT, Reason VARCHAR(60), IsTransaction BIT, Seq INT);
        INSERT INTO #CustCodes (slcode) VALUES (@SlCode);
        EXEC dbo.KSP_SpinRiseScrapSales_CustomerMaster_Usage;
        IF EXISTS (SELECT 1 FROM #CustUse WHERE IsTransaction = 1)
            BEGIN RAISERROR('Customer Name cannot be changed because the customer has transactions.', 16, 1); RETURN; END;
    END;

    IF LEN(ISNULL(@Abbr, '')) > 5 AND (@IsNew = 1 OR @OldAbbr IS NULL)
        BEGIN RAISERROR('Abbreviation cannot exceed 5 characters.', 16, 1); RETURN; END;
    IF @Abbr LIKE '%[^A-Z0-9]%' AND (@IsNew = 1 OR @OldAbbr IS NULL)
        BEGIN RAISERROR('Abbreviation can have only letters and numbers, without spaces.', 16, 1); RETURN; END;
    IF @CustomerType IS NOT NULL AND (@IsNew = 1 OR @OldCustType IS NULL)
       AND NOT EXISTS (SELECT 1 FROM dbo.IG_CUSTTYPE WHERE CUST_TYPE = @CustomerType)
        BEGIN RAISERROR('Invalid Customer Type.', 16, 1); RETURN; END;

    -- Address
    IF @Add1 = ''               BEGIN RAISERROR('Address 1 is required.', 16, 1); RETURN; END;
    IF @Add3 IS NOT NULL AND @Add2 IS NULL
                                BEGIN RAISERROR('Enter Address 2 before Address 3.', 16, 1); RETURN; END;
    IF LEN(@Add1) > 50 OR LEN(ISNULL(@Add2, '')) > 50 OR LEN(ISNULL(@Add3, '')) > 50
                                BEGIN RAISERROR('Address lines cannot exceed 50 characters.', 16, 1); RETURN; END;
    IF @AreaCode = ''           BEGIN RAISERROR('City is required.', 16, 1); RETURN; END;

    DECLARE @City VARCHAR(30), @StateName VARCHAR(25), @CountryName VARCHAR(30), @StateCode VARCHAR(3),
            @GstStateCode VARCHAR(2), @CountryCode VARCHAR(10), @AreaActive VARCHAR(1);

    SELECT TOP 1
           @City         = LEFT(UPPER(RTRIM(a.NAME)), 30),
           @StateCode    = RTRIM(a.STATE_CODE),
           @StateName    = LEFT(UPPER(RTRIM(s.NAME)), 25),
           @GstStateCode = CASE WHEN LTRIM(RTRIM(ISNULL(s.gststatecode, ''))) IN ('', '0') THEN NULL
                                ELSE RIGHT('00' + LTRIM(RTRIM(s.gststatecode)), 2) END,
           @CountryCode  = RTRIM(a.COUNTRY_CODE),
           @CountryName  = LEFT(UPPER(RTRIM(c.NAME)), 30),
           @AreaActive   = a.active
    FROM dbo.IG_AREA a
    LEFT JOIN dbo.IG_STATE   s ON s.STATE_CODE   = a.STATE_CODE
    LEFT JOIN dbo.IG_COUNTRY c ON c.COUNTRY_CODE = a.COUNTRY_CODE
    WHERE a.AREA_CODE = @AreaCode;

    IF @City IS NULL            BEGIN RAISERROR('Invalid City.', 16, 1); RETURN; END;
    IF @AreaActive = 'N' AND (@IsNew = 1 OR ISNULL(@OldArea, '') <> @AreaCode)
                                BEGIN RAISERROR('This City is inactive.', 16, 1); RETURN; END;
    IF @StateName IS NULL       BEGIN RAISERROR('The State of this City is not defined. Update the City in its setup.', 16, 1); RETURN; END;
    IF @CountryName IS NULL     BEGIN RAISERROR('The Country of this City is not defined. Update the City in its setup.', 16, 1); RETURN; END;
    IF @GstStateCode IS NULL    BEGIN RAISERROR('The GST State ID of this City''s State is not defined. Update the State in its setup.', 16, 1); RETURN; END;

    IF @CountryCode = 'IND'
    BEGIN
        IF @Pin IS NULL         BEGIN RAISERROR('PIN Code is required.', 16, 1); RETURN; END;
        IF LEN(@Pin) <> 6 OR @Pin LIKE '%[^0-9]%' OR @Pin LIKE '0%'
                                BEGIN RAISERROR('Please enter a valid PIN Code (6 digits).', 16, 1); RETURN; END;
    END
    ELSE IF LEN(ISNULL(@Pin, '')) > 12 OR @Pin LIKE '%[^A-Z0-9-]%'
                                BEGIN RAISERROR('Please enter a valid PIN Code.', 16, 1); RETURN; END;

    -- GST
    IF @SupplierType NOT IN ('R', 'U')
                                BEGIN RAISERROR('Supplier Type is required (Registered or Unregistered).', 16, 1); RETURN; END;
    IF @Pan IS NOT NULL AND (LEN(@Pan) <> 10 OR @Pan NOT LIKE '[A-Z][A-Z][A-Z][A-Z][A-Z][0-9][0-9][0-9][0-9][A-Z]')
                                BEGIN RAISERROR('PAN should be 10 characters: 5 letters, 4 digits and 1 letter.', 16, 1); RETURN; END;

    IF @SupplierType = 'U'
    BEGIN
        IF @GstinNo IS NOT NULL BEGIN RAISERROR('GST Number must be blank for an Unregistered customer.', 16, 1); RETURN; END;
    END
    ELSE
    BEGIN
        IF @GstinNo IS NULL     BEGIN RAISERROR('GST Number is required for a Registered customer.', 16, 1); RETURN; END;
        IF LEN(@GstinNo) <> 15 OR @GstinNo NOT LIKE '[0-9][0-9][A-Z][A-Z][A-Z][A-Z][A-Z][0-9][0-9][0-9][0-9][A-Z][0-9A-Z][0-9A-Z][0-9A-Z]'
            BEGIN RAISERROR('GST Number should be 15 characters: 2 digits, 5 letters, 4 digits, 1 letter and 3 more.', 16, 1); RETURN; END;
        IF @Pan IS NULL         BEGIN RAISERROR('PAN is required for a Registered customer.', 16, 1); RETURN; END;
        IF LEFT(@GstinNo, 2) <> @GstStateCode
            BEGIN RAISERROR('GST Number must start with the GST State ID of the City (%s).', 16, 1, @GstStateCode); RETURN; END;
        IF SUBSTRING(@GstinNo, 3, 10) <> @Pan
            BEGIN RAISERROR('Characters 3 to 12 of the GST Number must be the same as the PAN.', 16, 1); RETURN; END;
    END;

    -- Contact
    IF LEN(ISNULL(@Phone1, '')) > 15 OR @Phone1 LIKE '%[^0-9 +()/,-]%' OR (@Phone1 IS NOT NULL AND LEN(@Phone1) < 6)
                                BEGIN RAISERROR('Please enter a valid Phone 1 (6 to 15 digits).', 16, 1); RETURN; END;
    IF LEN(ISNULL(@Phone2, '')) > 20 OR @Phone2 LIKE '%[^0-9 +()/,-]%' OR (@Phone2 IS NOT NULL AND LEN(@Phone2) < 6)
                                BEGIN RAISERROR('Please enter a valid Phone 2 (6 to 20 digits).', 16, 1); RETURN; END;
    IF LEN(ISNULL(@ContactPhone, '')) > 13 OR @ContactPhone LIKE '%[^0-9 +()/,-]%' OR (@ContactPhone IS NOT NULL AND LEN(@ContactPhone) < 6)
                                BEGIN RAISERROR('Please enter a valid Contact Phone (6 to 13 digits).', 16, 1); RETURN; END;
    IF LEN(ISNULL(@Fax, '')) > 20 OR @Fax LIKE '%[^0-9 +()/,-]%'
                                BEGIN RAISERROR('Please enter a valid Fax.', 16, 1); RETURN; END;
    IF @Email IS NOT NULL AND (LEN(@Email) > 50 OR @Email NOT LIKE '_%@_%.__%' OR @Email LIKE '% %' OR @Email LIKE '%@%@%')
                                BEGIN RAISERROR('Please enter a valid E-Mail 1.', 16, 1); RETURN; END;
    IF @Email2 IS NOT NULL AND (LEN(@Email2) > 50 OR @Email2 NOT LIKE '_%@_%.__%' OR @Email2 LIKE '% %' OR @Email2 LIKE '%@%@%')
                                BEGIN RAISERROR('Please enter a valid E-Mail 2.', 16, 1); RETURN; END;
    IF LEN(ISNULL(@WebSite, '')) > 40 OR @WebSite LIKE '% %' OR (@WebSite IS NOT NULL AND @WebSite NOT LIKE '%_.__%')
                                BEGIN RAISERROR('Please enter a valid Web Site.', 16, 1); RETURN; END;
    IF LEN(ISNULL(@Telegram, '')) > 30 OR LEN(ISNULL(@ContactPerson, '')) > 30 OR LEN(ISNULL(@Designation, '')) > 30
                                BEGIN RAISERROR('Telegram, Contact Person and Designation cannot exceed 30 characters.', 16, 1); RETURN; END;

    -- Trade details
    IF @Agent1 IS NOT NULL AND ISNULL(@OldAgent1, '') <> @Agent1
       AND NOT EXISTS (SELECT 1 FROM dbo.FA_SLMAS WHERE slcode = @Agent1 AND CHARINDEX(',' + LEFT(slcode, 2) + ',', @BrokerTypes) > 0)
                                BEGIN RAISERROR('Invalid Agent 1.', 16, 1); RETURN; END;
    IF @Agent2 IS NOT NULL AND ISNULL(@OldAgent2, '') <> @Agent2
       AND NOT EXISTS (SELECT 1 FROM dbo.FA_SLMAS WHERE slcode = @Agent2 AND CHARINDEX(',' + LEFT(slcode, 2) + ',', @AgentTypes) > 0)
                                BEGIN RAISERROR('Invalid Agent 2.', 16, 1); RETURN; END;
    IF @CarrierCode IS NOT NULL AND ISNULL(@OldCarrier, '') <> @CarrierCode
       AND NOT EXISTS (SELECT 1 FROM dbo.ig_carrier WHERE CARRIER_CODE = @CarrierCode)
                                BEGIN RAISERROR('Invalid Carrier.', 16, 1); RETURN; END;
    IF LEN(ISNULL(@PaymentTerms, '')) > 70
                                BEGIN RAISERROR('Payment Terms cannot exceed 70 characters.', 16, 1); RETURN; END;
    IF @CreditDays IS NOT NULL AND (@CreditDays < 0 OR @CreditDays > 999)
                                BEGIN RAISERROR('Credit Days must be between 0 and 999.', 16, 1); RETURN; END;

    BEGIN TRY
        BEGIN TRANSACTION;

        -- One customer save at a time: the name / GST checks and the new ID cannot be taken twice.
        DECLARE @Lock INT;
        EXEC @Lock = sp_getapplock @Resource = 'SCRAPSALES_CUSTOMER_SAVE', @LockMode = 'Exclusive', @LockOwner = 'Transaction', @LockTimeout = 15000;
        IF @Lock < 0 RAISERROR('Another user is saving now. Please try again.', 16, 1);

        -- Same name in this party type, ignoring spaces, dots, commas and hyphens.
        IF @NameChanged = 1
        BEGIN
            DECLARE @NameKey VARCHAR(100) = REPLACE(REPLACE(REPLACE(REPLACE(@CustomerName, ' ', ''), '.', ''), ',', ''), '-', '');
            DECLARE @Same VARCHAR(7);
            SELECT TOP 1 @Same = slcode FROM dbo.FA_SLMAS
            WHERE LEFT(slcode, 2) = @PartyTypeCode AND slcode <> @SlCode
              AND REPLACE(REPLACE(REPLACE(REPLACE(UPPER(LTRIM(RTRIM(slname))), ' ', ''), '.', ''), ',', ''), '-', '') = @NameKey;
            IF @Same IS NOT NULL RAISERROR('Customer Name already exists as Customer %s.', 16, 1, @Same);
        END;

        IF @GstinNo IS NOT NULL AND (@IsNew = 1 OR ISNULL(@OldGstin, '') <> @GstinNo)
        BEGIN
            DECLARE @SameGst VARCHAR(7);
            SELECT TOP 1 @SameGst = slcode FROM dbo.FA_SLMAS
            WHERE LEFT(slcode, 2) = @PartyTypeCode AND slcode <> @SlCode AND UPPER(RTRIM(gstinno)) = @GstinNo;
            IF @SameGst IS NOT NULL RAISERROR('GST Number already exists for Customer %s.', 16, 1, @SameGst);
        END;

        IF @IsNew = 1
        BEGIN
            DECLARE @Prefix VARCHAR(3) = @PartyTypeCode + LEFT(@CustomerName, 1), @Next INT;

            -- Highest number ever used with this prefix (deleted IDs are in the audit log and are not reused).
            SELECT @Next = ISNULL(MAX(CAST(SUBSTRING(x.slcode, 4, 4) AS INT)), 0) + 1
            FROM (SELECT slcode FROM dbo.FA_SLMAS WHERE slcode LIKE @Prefix + '[0-9][0-9][0-9][0-9]'
                  UNION ALL
                  SELECT SLCODE FROM dbo.FA_SLMAS_AUDITLOG WHERE SLCODE LIKE @Prefix + '[0-9][0-9][0-9][0-9]') x;

            IF @Next > 9999 RAISERROR('No Customer ID is left for names starting with %s.', 16, 1, @Prefix);
            SET @SlCode = @Prefix + RIGHT('000' + CAST(@Next AS VARCHAR(4)), 4);

            -- The delivery address trigger numbers the new address; use the Delivery Address screen's lock.
            EXEC @Lock = sp_getapplock @Resource = 'SCRAPSALES_DELIVERYADDRESS_ID', @LockMode = 'Exclusive', @LockOwner = 'Transaction', @LockTimeout = 15000;
            IF @Lock < 0 RAISERROR('Another user is saving now. Please try again.', 16, 1);

            INSERT INTO dbo.FA_SLMAS
                (slcode, slname, prtytyp, ptype, PARTY_TYPE, abbr, supptype, pan, gstinno, gststatecode, ISACTIVE,
                 add1, add2, add3, areacode, city, state, state_code, country, pin,
                 phone1, phone2, email, email2, webaddr, telegram, contper, contdesg, contphone, fax,
                 BRCODE, AGENT_CODE, CARRIER_CODE, pay_terms, crddays,
                 USERID, mod_date, mod_user, mod_username, ipaddr, hostname, mod_form)
            VALUES
                (@SlCode, @CustomerName, @PartyTypeCode, @PartyTypeCode, @CustomerType, @Abbr, @SupplierType, @Pan, @GstinNo, @GstStateCode, 'Y',
                 @Add1, @Add2, @Add3, @AreaCode, @City, @StateName, @StateCode, @CountryName, @Pin,
                 @Phone1, @Phone2, @Email, @Email2, @WebSite, @Telegram, @ContactPerson, @Designation, @ContactPhone, @Fax,
                 @Agent1, @Agent2, @CarrierCode, @PaymentTerms, @CreditDays,
                 @UserId, GETDATE(), @UserId, @UserId, @Ip, @Host, 'SCRAPCUSTOMER');

            -- After DA999 the trigger cannot number the address: number it here.
            IF EXISTS (SELECT 1 FROM dbo.ig_deladd WHERE slcode = @SlCode AND delcode IS NULL)
            BEGIN
                DECLARE @Del INT;
                SELECT @Del = ISNULL(MAX(CASE WHEN delcode LIKE 'DA%' AND LEN(delcode) > 2
                                                   AND SUBSTRING(delcode, 3, 10) NOT LIKE '%[^0-9]%'
                                              THEN CAST(SUBSTRING(delcode, 3, 10) AS INT) END), 0) + 1
                FROM dbo.ig_deladd;
                UPDATE dbo.ig_deladd
                   SET delcode = 'DA' + CASE WHEN @Del < 1000 THEN RIGHT('000' + CAST(@Del AS VARCHAR(10)), 3)
                                             ELSE CAST(@Del AS VARCHAR(10)) END
                 WHERE slcode = @SlCode AND delcode IS NULL;
            END;
        END
        ELSE
        BEGIN
            -- An unchanged name is not rewritten, and the active flags only when the switch was changed:
            -- Financial Accounting shares this row.
            UPDATE dbo.FA_SLMAS
               SET slname = CASE WHEN @NameChanged = 1 THEN @CustomerName ELSE slname END, PARTY_TYPE = @CustomerType, abbr = @Abbr, supptype = @SupplierType,
                   pan = @Pan, gstinno = @GstinNo, gststatecode = @GstStateCode,
                   ISACTIVE = CASE WHEN @Active = @OldActive THEN ISACTIVE WHEN @Active = 1 THEN 'Y' ELSE 'N' END,
                   active   = CASE WHEN @Active = @OldActive THEN active   WHEN @Active = 1 THEN 'Y' ELSE 'N' END,
                   add1 = @Add1, add2 = @Add2, add3 = @Add3, areacode = @AreaCode, city = @City, state = @StateName,
                   state_code = @StateCode, country = @CountryName, pin = @Pin,
                   phone1 = @Phone1, phone2 = @Phone2, email = @Email, email2 = @Email2, webaddr = @WebSite,
                   telegram = @Telegram, contper = @ContactPerson, contdesg = @Designation, contphone = @ContactPhone, fax = @Fax,
                   BRCODE = @Agent1, AGENT_CODE = @Agent2, CARRIER_CODE = @CarrierCode, pay_terms = @PaymentTerms, crddays = @CreditDays,
                   USERID = @UserId, mod_date = GETDATE(), mod_user = @UserId, mod_username = @UserId,
                   ipaddr = @Ip, hostname = @Host, mod_form = 'SCRAPCUSTOMER'
             WHERE slcode = @SlCode;
        END;

        COMMIT TRANSACTION;
    END TRY
    BEGIN CATCH
        IF @@TRANCOUNT > 0 ROLLBACK TRANSACTION;
        THROW;
    END CATCH;

    SELECT @SlCode AS SlCode;
END
GO

/*
    KSP_SpinRiseScrapSales_CustomerMaster_Delete
    Scrap Sales > Masters > Customer. Table dbo.FA_SLMAS (shared with Financial Accounting).

    Refused while anything uses the customer (see KSP_SpinRiseScrapSales_CustomerMaster_Usage) or one of
    its delivery addresses. Otherwise the customer is deleted together with
      - its delivery addresses (a database trigger creates one for every new customer), and
      - its zero account balance rows.
    The user ID and form name are written to the row first, so the audit log shows who deleted it.

    Returns one row: Status = DELETED / NOTFOUND / BLOCKED, Message for BLOCKED.

    Re-runnable: creates a stub only when the procedure is missing, then ALTERs it.
    Needs KSP_SpinRiseScrapSales_CustomerMaster_Usage.
*/
IF OBJECT_ID('dbo.KSP_SpinRiseScrapSales_CustomerMaster_Delete', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_SpinRiseScrapSales_CustomerMaster_Delete AS RETURN 0;');
GO

ALTER PROCEDURE dbo.KSP_SpinRiseScrapSales_CustomerMaster_Delete
    @SlCode VARCHAR(7),
    @UserId VARCHAR(15) = NULL,
    @Ip     VARCHAR(20) = NULL
AS
BEGIN
    SET NOCOUNT ON;
    SET @SlCode = UPPER(LTRIM(RTRIM(ISNULL(@SlCode, ''))));

    DECLARE @Types VARCHAR(200);
    SELECT TOP 1 @Types = ',' + REPLACE(ISNULL(PTYPE_SCRAP, ''), ' ', '') + ',' FROM dbo.MasterLen;

    IF NOT EXISTS (SELECT 1 FROM dbo.FA_SLMAS WHERE slcode = @SlCode AND CHARINDEX(',' + LEFT(slcode, 2) + ',', @Types) > 0)
    BEGIN
        SELECT 'NOTFOUND' AS Status, CAST(NULL AS VARCHAR(200)) AS Message;
        RETURN;
    END;

    CREATE TABLE #CustCodes (slcode VARCHAR(7) COLLATE DATABASE_DEFAULT PRIMARY KEY);
    CREATE TABLE #CustUse   (slcode VARCHAR(7) COLLATE DATABASE_DEFAULT, Reason VARCHAR(60), IsTransaction BIT, Seq INT);
    INSERT INTO #CustCodes (slcode) VALUES (@SlCode);
    EXEC dbo.KSP_SpinRiseScrapSales_CustomerMaster_Usage;

    DECLARE @Reason VARCHAR(60);
    SELECT TOP 1 @Reason = Reason FROM #CustUse ORDER BY Seq;

    -- Delivery addresses of this customer that another record points at (an ID that another customer
    -- also has is left out: the record may belong to that customer).
    IF @Reason IS NULL
    BEGIN
        CREATE TABLE #Del (delcode VARCHAR(12) COLLATE DATABASE_DEFAULT PRIMARY KEY);
        INSERT INTO #Del (delcode)
        SELECT DISTINCT RTRIM(d.delcode) FROM dbo.ig_deladd d
        WHERE d.slcode = @SlCode AND ISNULL(RTRIM(d.delcode), '') <> ''
          AND NOT EXISTS (SELECT 1 FROM dbo.ig_deladd o WHERE o.delcode = d.delcode AND o.slcode <> d.slcode);

        DECLARE @Ref TABLE (Seq INT IDENTITY(1,1), Tbl SYSNAME, Col SYSNAME);
        INSERT INTO @Ref (Tbl, Col) VALUES
            ('ig_bohd', 'delcode'), ('IG_RBOHD', 'delcode'), ('KNWVG_BOHD', 'delcode'), ('ig_invhd', 'DeliveryID'),
            ('IG_PINVHD', 'delcode'), ('IG_FBINVHD', 'Delcode'), ('IG_PackingAdvise', 'deladd'), ('IG_RPackingAdvise', 'deladd');

        DECLARE @Seq INT = 1, @Max INT, @Tbl SYSNAME, @Col SYSNAME, @Used BIT, @Sql NVARCHAR(1000);
        SELECT @Max = MAX(Seq) FROM @Ref;
        WHILE @Seq <= @Max AND @Reason IS NULL
        BEGIN
            SELECT @Tbl = Tbl, @Col = Col, @Used = 0 FROM @Ref WHERE Seq = @Seq;
            IF OBJECT_ID(N'dbo.' + QUOTENAME(@Tbl), 'U') IS NOT NULL AND COL_LENGTH(N'dbo.' + QUOTENAME(@Tbl), @Col) IS NOT NULL
            BEGIN
                SET @Sql = N'IF EXISTS (SELECT 1 FROM dbo.' + QUOTENAME(@Tbl) + N' t INNER JOIN #Del d ON t.' + QUOTENAME(@Col)
                         + N' = d.delcode) SET @Used = 1;';
                EXEC sp_executesql @Sql, N'@Used BIT OUTPUT', @Used = @Used OUTPUT;
                IF @Used = 1 SET @Reason = 'orders or invoices on its delivery address';
            END;
            SET @Seq += 1;
        END;
    END;

    IF @Reason IS NOT NULL
    BEGIN
        SELECT 'BLOCKED' AS Status,
               CAST('This Customer cannot be deleted because it has ' + @Reason + '. Make it inactive instead.' AS VARCHAR(200)) AS Message;
        RETURN;
    END;

    BEGIN TRY
        BEGIN TRANSACTION;

        UPDATE dbo.FA_SLMAS
           SET USERID = @UserId, mod_user = @UserId, mod_date = GETDATE(), ipaddr = @Ip, mod_form = 'SCRAPCUSTOMER'
         WHERE slcode = @SlCode;

        DELETE FROM dbo.ig_deladd WHERE slcode = @SlCode;

        IF OBJECT_ID(N'dbo.FA_SLBAL', 'U') IS NOT NULL
            DELETE FROM dbo.FA_SLBAL
             WHERE SLCODE = @SlCode AND ISNULL(DEBIT, 0) = 0 AND ISNULL(CREDIT, 0) = 0 AND ISNULL(PROVISIONS, 0) = 0;

        DELETE FROM dbo.FA_SLMAS WHERE slcode = @SlCode;

        COMMIT TRANSACTION;
        SELECT 'DELETED' AS Status, CAST(NULL AS VARCHAR(200)) AS Message;
    END TRY
    BEGIN CATCH
        IF @@TRANCOUNT > 0 ROLLBACK TRANSACTION;
        IF ERROR_NUMBER() = 547
            SELECT 'BLOCKED' AS Status,
                   CAST('This Customer cannot be deleted because other records use it. Make it inactive instead.' AS VARCHAR(200)) AS Message;
        ELSE
            THROW;
    END CATCH;
END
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
        RTRIM(ISNULL(s.slname, ''))   AS Name
    FROM dbo.fa_slmas s
    WHERE ISNULL(s.active, 'Y') = 'Y'
      AND EXISTS (SELECT 1 FROM @Prefix p WHERE s.slcode LIKE p.P + '%')
    ORDER BY s.slname;
END
GO

/*
    KSP_SpinRiseScrapSales_DeliveryAddress_GetList
    Scrap Sales > Setup > Delivery Address (legacy VB6 Deladd.frm, ModuleMenu mnu_DelAdd, module 15).
    Table dbo.ig_deladd - shared by every division (no division column); one customer (slcode)
    has many addresses, each with a Delivery ID (delcode). The key is slcode + delcode, as the
    VB delete used (a few old delcodes repeat across customers).

    Replaces the VB inline list:
      select SLCODE, SLNAME, CNAME, ADD1, ADD2, ADD3, CITY, PIN, delcode, TinNo, CStNo, Phone,
             gstinno, gststatecode, Pan from ig_DELADD order by SLCODE
      select name as statename from ig_state where gststatecode = '<code>'
    @SlCode / @DelCode narrow to one row.

    Test:  EXEC KSP_SpinRiseScrapSales_DeliveryAddress_GetList

    Re-runnable: creates a stub only when the procedure is missing, then ALTERs it.

    Change 27-Nov-2026: PIN is returned without the space older records were saved with.

    Change 28-Nov-2026: only the addresses of scrap customers (MasterLen.PTYPE_SCRAP) are listed;
    ig_deladd also holds the addresses of other modules' customers.

    Change 28-Nov-2026: TIN No. and CST No. are not returned; the screen no longer shows them.
*/
IF OBJECT_ID('dbo.KSP_SpinRiseScrapSales_DeliveryAddress_GetList', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_SpinRiseScrapSales_DeliveryAddress_GetList AS RETURN 0;');
GO

ALTER PROCEDURE dbo.KSP_SpinRiseScrapSales_DeliveryAddress_GetList
    @SlCode  VARCHAR(10) = NULL,
    @DelCode VARCHAR(12) = NULL
AS
BEGIN
    SET NOCOUNT ON;

    SET @SlCode  = NULLIF(UPPER(LTRIM(RTRIM(@SlCode))), '');
    SET @DelCode = NULLIF(UPPER(LTRIM(RTRIM(@DelCode))), '');

    SELECT
        RTRIM(ISNULL(d.slcode, ''))       AS SlCode,
        RTRIM(ISNULL(d.slname, ''))       AS SlName,
        RTRIM(ISNULL(d.delcode, ''))      AS DelCode,
        RTRIM(ISNULL(d.cname, ''))        AS CompanyName,
        RTRIM(ISNULL(d.add1, ''))         AS Add1,
        RTRIM(ISNULL(d.add2, ''))         AS Add2,
        RTRIM(ISNULL(d.add3, ''))         AS Add3,
        RTRIM(ISNULL(d.city, ''))         AS City,
        REPLACE(RTRIM(ISNULL(d.pin, '')), ' ', '') AS Pin,
        RTRIM(ISNULL(d.Phone, ''))        AS Phone,
        RTRIM(ISNULL(d.gststatecode, '')) AS GstStateCode,
        RTRIM(ISNULL(s.StateName, ''))    AS GstStateName,
        RTRIM(ISNULL(d.gstinno, ''))      AS GstinNo,
        RTRIM(ISNULL(d.Pan, ''))          AS Pan
    FROM dbo.ig_deladd d
    OUTER APPLY (SELECT TOP 1 st.NAME AS StateName FROM dbo.IG_STATE st
                 WHERE st.gststatecode = d.gststatecode ORDER BY st.STATE_CODE) s
    WHERE (@SlCode IS NULL OR d.slcode = @SlCode)
      AND (@DelCode IS NULL OR d.delcode = @DelCode)
      AND EXISTS (SELECT 1 FROM dbo.MasterLen m
                  WHERE CHARINDEX(',' + LEFT(d.slcode, 2) + ',', ',' + REPLACE(ISNULL(m.PTYPE_SCRAP, ''), ' ', '') + ',') > 0)
    ORDER BY d.slcode, d.delcode;
END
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
    SET @GstinNo      = UPPER(LTRIM(RTRIM(ISNULL(@GstinNo, ''))));
    SET @Pan          = UPPER(LTRIM(RTRIM(ISNULL(@Pan, ''))));

    IF @IsNew = 0 AND NOT EXISTS (SELECT 1 FROM dbo.ig_deladd WHERE slcode = @SlCode AND delcode = @DelCode)
                                     BEGIN RAISERROR('Delivery Address not found.', 16, 1); RETURN; END;

    DECLARE @SlName VARCHAR(100);
    SELECT @SlName = RTRIM(slname) FROM dbo.fa_slmas WHERE slcode = @SlCode;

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
    IF @GstinNo = ''                 BEGIN RAISERROR('GST Number is required.', 16, 1); RETURN; END;
    IF LEN(@GstinNo) <> 15 OR @GstinNo NOT LIKE '[0-9][0-9][A-Z][A-Z][A-Z][A-Z][A-Z][0-9][0-9][0-9][0-9][A-Z][0-9A-Z][0-9A-Z][0-9A-Z]'
                                     BEGIN RAISERROR('GST Number should be 15 characters: 2 digits, 5 letters, 4 digits, 1 letter and 3 more.', 16, 1); RETURN; END;
    IF @Pan = ''                     BEGIN RAISERROR('PAN is required.', 16, 1); RETURN; END;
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

/*
    KSP_SpinRiseScrapSales_DeliveryAddress_Delete
    Scrap Sales > Setup > Delivery Address (legacy VB6 Deladd.frm, ModuleMenu mnu_DelAdd, module 15).
    Table dbo.ig_deladd - shared by every division; key slcode + delcode.

    Replaces the VB inline Delete:
      delete from ig_deladd where slcode = '<customer>' and Delcode = '<delivery id>'
      on error -> "This Record Cannot be deleted as Dependencies exists"
    ig_deladd has no foreign keys, so the procedure checks the order / invoice headers that carry
    a delcode for the same customer and refuses the delete while any of them use the address:
    ig_bohd, IG_RBOHD (sales orders), IG_PINVHD, IG_FBINVHD (invoices).

    Returns one row: Status = DELETED / NOTFOUND / BLOCKED, Message for BLOCKED.

    Test (deletes a row):  EXEC KSP_SpinRiseScrapSales_DeliveryAddress_Delete @SlCode='D3A0001', @DelCode='DA999'

    Re-runnable: creates a stub only when the procedure is missing, then ALTERs it.

    Change 27-Nov-2026: yarn invoices (ig_invhd.DeliveryID), knitting / weaving sales orders (KNWVG_BOHD) and
    despatch packing advices (IG_PackingAdvise, IG_RPackingAdvise) are checked too: ig_deladd is shared
    with Domestic Sales.

    Change 28-Nov-2026: only an address of a scrap customer (MasterLen.PTYPE_SCRAP) can be deleted.
*/
IF OBJECT_ID('dbo.KSP_SpinRiseScrapSales_DeliveryAddress_Delete', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_SpinRiseScrapSales_DeliveryAddress_Delete AS RETURN 0;');
GO

ALTER PROCEDURE dbo.KSP_SpinRiseScrapSales_DeliveryAddress_Delete
    @SlCode  VARCHAR(10),
    @DelCode VARCHAR(12)
AS
BEGIN
    SET NOCOUNT ON;

    SET @SlCode  = UPPER(LTRIM(RTRIM(ISNULL(@SlCode, ''))));
    SET @DelCode = UPPER(LTRIM(RTRIM(ISNULL(@DelCode, ''))));

    -- Another module's customer is reported as not found.
    IF NOT EXISTS (SELECT 1 FROM dbo.ig_deladd WHERE slcode = @SlCode AND delcode = @DelCode)
       OR NOT EXISTS (SELECT 1 FROM dbo.MasterLen m
                  WHERE CHARINDEX(',' + LEFT(@SlCode, 2) + ',', ',' + REPLACE(ISNULL(m.PTYPE_SCRAP, ''), ' ', '') + ',') > 0)
    BEGIN
        SELECT 'NOTFOUND' AS Status, CAST(NULL AS VARCHAR(200)) AS Message;
        RETURN;
    END;

    DECLARE @Order BIT = 0, @Invoice BIT = 0, @Packing BIT = 0;

    -- Sales orders (yarn, fabric, knitting / weaving).
    IF EXISTS (SELECT 1 FROM dbo.ig_bohd WHERE RTRIM(delcode) = @DelCode)
       OR EXISTS (SELECT 1 FROM dbo.IG_RBOHD WHERE RTRIM(delcode) = @DelCode)
        SET @Order = 1;
    IF @Order = 0 AND OBJECT_ID('dbo.KNWVG_BOHD', 'U') IS NOT NULL
        EXEC sp_executesql N'IF EXISTS (SELECT 1 FROM dbo.KNWVG_BOHD WHERE RTRIM(delcode) = @DelCode) SET @Used = 1;',
             N'@DelCode VARCHAR(12), @Used BIT OUTPUT', @DelCode = @DelCode, @Used = @Order OUTPUT;

    -- Invoices (yarn, proforma, fabric).
    IF EXISTS (SELECT 1 FROM dbo.ig_invhd WHERE RTRIM(DeliveryID) = @DelCode)
       OR EXISTS (SELECT 1 FROM dbo.IG_PINVHD WHERE RTRIM(delcode) = @DelCode)
       OR EXISTS (SELECT 1 FROM dbo.IG_FBINVHD WHERE RTRIM(Delcode) = @DelCode)
        SET @Invoice = 1;

    -- Despatch packing advices.
    IF OBJECT_ID('dbo.IG_PackingAdvise', 'U') IS NOT NULL
        EXEC sp_executesql N'IF EXISTS (SELECT 1 FROM dbo.IG_PackingAdvise WHERE RTRIM(deladd) = @DelCode) SET @Used = 1;',
             N'@DelCode VARCHAR(12), @Used BIT OUTPUT', @DelCode = @DelCode, @Used = @Packing OUTPUT;
    IF @Packing = 0 AND OBJECT_ID('dbo.IG_RPackingAdvise', 'U') IS NOT NULL
        EXEC sp_executesql N'IF EXISTS (SELECT 1 FROM dbo.IG_RPackingAdvise WHERE RTRIM(deladd) = @DelCode) SET @Used = 1;',
             N'@DelCode VARCHAR(12), @Used BIT OUTPUT', @DelCode = @DelCode, @Used = @Packing OUTPUT;

    IF @Order = 1 OR @Invoice = 1 OR @Packing = 1
    BEGIN
        SELECT 'BLOCKED' AS Status,
               CAST(CASE WHEN @Order = 1 THEN 'This Delivery Address cannot be deleted because sales orders use it.'
                         WHEN @Invoice = 1 THEN 'This Delivery Address cannot be deleted because invoices use it.'
                         ELSE 'This Delivery Address cannot be deleted because despatch packing advices use it.' END AS VARCHAR(200)) AS Message;
        RETURN;
    END;

    BEGIN TRY
        DELETE FROM dbo.ig_deladd WHERE slcode = @SlCode AND delcode = @DelCode;
        SELECT 'DELETED' AS Status, CAST(NULL AS VARCHAR(200)) AS Message;
    END TRY
    BEGIN CATCH
        IF ERROR_NUMBER() = 547
            SELECT 'BLOCKED' AS Status,
                   CAST('This Delivery Address cannot be deleted because other records use it.' AS VARCHAR(200)) AS Message;
        ELSE
            THROW;
    END CATCH;
END
GO

/*
    KSP_Set_DelAddr
    Print source of the Delivery Address Setup screen's Print button: Crystal report
    CrystalReportService\Reports\ScrapSales\Setup\DeliveryAddressSetupReport.rpt (the VB designer Cry_Set_DelAddr.Dsr
    that Deladd.frm prints through clsCrystal), parameter @divcode = logged-in division.
    The report is bound to this procedure BY NAME and reads exactly these columns, so the legacy
    name and column list are kept as they are.

    Source: the legacy procedure from the SKS / Kartya databases (missing on JAT, checked 27-Nov-2026).
    On a database that already has the legacy procedure, running this replaces it with the same
    columns.

    Test (read-only):  EXEC dbo.KSP_Set_DelAddr '01'

    Re-runnable: creates a stub only when the procedure is missing, then ALTERs it.

    Change 28-Nov-2026: the list prints only the addresses of scrap customers (MasterLen.PTYPE_SCRAP).
*/
IF OBJECT_ID('dbo.KSP_Set_DelAddr', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_Set_DelAddr AS RETURN 0;');
GO

ALTER PROCEDURE dbo.KSP_Set_DelAddr
    @divcode VARCHAR(2)
AS
BEGIN
    SET NOCOUNT ON;

    -- ig_deladd is shared by every division; @divcode only picks the heading (division name).
    SELECT
        a.SLCODE, a.SLNAME, a.CNAME, a.ADD1, a.ADD2, a.ADD3, a.CITY, a.PIN, a.delcode, a.TINNo, a.CSTNo, a.Phone,
        a.gstinno, a.gststatecode, p.DIV_PRINTNAME, p.DIV_UNITNAME
    FROM dbo.ig_DELADD a
    INNER JOIN dbo.PP_DIVMAS p ON p.DIVCODE = @divcode
    WHERE EXISTS (SELECT 1 FROM dbo.MasterLen m
                  WHERE CHARINDEX(',' + LEFT(a.SLCODE, 2) + ',', ',' + REPLACE(ISNULL(m.PTYPE_SCRAP, ''), ' ', '') + ',') > 0)
    ORDER BY a.SLCODE, a.delcode;
END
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

    SELECT h.INVONO AS InvNo, h.INVDT AS InvDate, h.PARTY_CODE AS PartyCode,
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
    FROM (
        select
        a.inv_type,a.invono,convert(numeric,right(a.invono,6)) as inv_no,a.del_date,a.party_code,d.slname as Cust,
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
        a.tcs_per,div.div_printname,div.div_unitname
    ) x
    ORDER BY x.invono, x.Cust, x.inv_type, x.product, x.prod_code, x.RATE_EX, x.hsn;
END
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
END
GO

/*
    KSP_SpinRiseScrapSales_SalesRate
    Source of the Scrap Sales > Reports > Sales Rate report:
    CrystalReportService\Reports\ScrapSales\Reports\SalesRateReport.rpt

    Rate at which each scrap type was sold to each party, from the party's latest invoice date in
    @FDATE .. @TDATE, for scrap types @FSCRAPTYPE .. @TSCRAPTYPE.
    Same query and columns as the existing ERP 7.4 procedure Ksp_Scrapsales_rate. That procedure
    declared the scrap type range as VARCHAR(5) while scrap type IDs are up to 10 characters
    (ig_scraptype.scrtyp), so the range was cut short; here it is VARCHAR(10).

    Test (read-only):
        EXEC dbo.KSP_SpinRiseScrapSales_SalesRate '01', '2025-04-01', '2026-03-31', '', 'ZZZZZZZZZZ'

    Re-runnable: creates a stub only when the procedure is missing, then ALTERs it.

    Change 28-Nov-2026: only parties of the scrap party types (MasterLen.PTYPE_SCRAP).
*/
IF OBJECT_ID('dbo.KSP_SpinRiseScrapSales_SalesRate', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_SpinRiseScrapSales_SalesRate AS RETURN 0;');
GO

ALTER PROCEDURE dbo.KSP_SpinRiseScrapSales_SalesRate
    @DIVCODE    VARCHAR(2),
    @FDATE      VARCHAR(10),   -- dates as 'yyyy-MM-dd' text: the report's parameters are text and its
    @TDATE      VARCHAR(10),   -- Rep_Title formula reads CDate({?@FDATE})
    @FSCRAPTYPE VARCHAR(10),
    @TSCRAPTYPE VARCHAR(10)
AS
BEGIN
    SET NOCOUNT ON;

    DECLARE @fromDt DATE = CONVERT(DATE, @FDATE), @toDt DATE = CONVERT(DATE, @TDATE);

    IF @fromDt > @toDt
    BEGIN
        RAISERROR('From Date should not be greater than To Date.', 16, 1);
        RETURN;
    END

    SELECT hd.INVDT, dt.PROD_CODE, s.scrdesc, f.slname, dt.RATE, d.DIV_PRINTNAME, d.DIV_UNITNAME, hd.DIVCODE, hd.PARTY_CODE
    FROM dbo.IG_WINVHD hd
    INNER JOIN dbo.IG_WINVDT dt ON hd.INVONO = dt.INVONO AND hd.INV_TYPE = dt.INV_TYPE AND hd.DIVCODE = dt.DIVCODE
    INNER JOIN dbo.ig_scraptype s ON s.scrtyp = dt.PROD_CODE AND s.hsn = dt.HSN AND s.divcode = dt.DIVCODE
    INNER JOIN dbo.FA_SLMAS f ON f.slcode = hd.PARTY_CODE
    LEFT JOIN dbo.PP_DIVMAS d ON d.DIVCODE = hd.DIVCODE
    WHERE hd.INVDT >= @fromDt AND hd.INVDT < DATEADD(DAY, 1, @toDt)
      AND s.scrtyp BETWEEN @FSCRAPTYPE AND @TSCRAPTYPE
      AND hd.DIVCODE = @DIVCODE
      AND EXISTS (SELECT 1 FROM dbo.MasterLen m
                  WHERE CHARINDEX(',' + LEFT(hd.PARTY_CODE, 2) + ',', ',' + REPLACE(ISNULL(m.PTYPE_SCRAP, ''), ' ', '') + ',') > 0)
      AND hd.INVDT = (SELECT MAX(ha.INVDT)
                      FROM dbo.IG_WINVHD ha
                      INNER JOIN dbo.IG_WINVDT da ON ha.INVONO = da.INVONO AND ha.INV_TYPE = da.INV_TYPE AND ha.DIVCODE = da.DIVCODE
                      WHERE ha.PARTY_CODE = hd.PARTY_CODE AND da.DIVCODE = ha.DIVCODE)
    ORDER BY hd.INVDT, f.slname;
END
GO

/*
    KSP_SpinRiseScrapSales_DeliveryChallan
    Source of the Scrap Sales > Reports > Delivery Challan report:
    CrystalReportService\Reports\ScrapSales\Reports\DeliveryChallanReport.rpt

    Same columns and joins as the existing ERP 7.4 procedure Ksp_Delivery_Challan_SS. The old
    procedure read the selected print types (ORIGINAL FOR BUYER, DUPLICATE FOR TRANSPORTER, ...)
    from the shared work table TEMP_SSALESPRINTTYPE, filled per client IP before printing. That
    table is shared by every user, so here the print types are passed in directly:

        @PrintTypes = the selected WVG_PRINTTYPE descriptions, separated by '|'
                      e.g. 'ORIGINAL FOR  BUYER|DUPLICATE FOR TRANSPORTER'

    Each invoice line is returned once per selected print type; PrintHd is the print type
    description and invsno its order in the list (the report groups on invsno, then Inv_No,
    so every copy starts on its own page). An empty @PrintTypes returns one copy with no heading.

    Test (read-only):
        EXEC dbo.KSP_SpinRiseScrapSales_DeliveryChallan '01', '25000001', '25000005', 'SS', 'ORIGINAL FOR  BUYER|EXTRA COPY'

    Re-runnable: creates a stub only when the procedure is missing, then ALTERs it.

    Change 28-Nov-2026: only parties of the scrap party types (MasterLen.PTYPE_SCRAP).
*/
IF OBJECT_ID('dbo.KSP_SpinRiseScrapSales_DeliveryChallan', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_SpinRiseScrapSales_DeliveryChallan AS RETURN 0;');
GO

ALTER PROCEDURE dbo.KSP_SpinRiseScrapSales_DeliveryChallan
    @DIVCODE    VARCHAR(2),
    @FINV_NO    VARCHAR(10),
    @TINV_NO    VARCHAR(10),
    @INV_TYPE   VARCHAR(10),
    @PrintTypes VARCHAR(1000) = ''
AS
BEGIN
    SET NOCOUNT ON;

    -- Selected print types in the order given: '|'-separated list -> rows (SQL 2016 safe, keeps order).
    DECLARE @pt TABLE (invsno NUMERIC(4) NOT NULL, PrintHd VARCHAR(50) NOT NULL);
    DECLARE @list VARCHAR(1000) = ISNULL(@PrintTypes, ''), @pos INT, @item VARCHAR(50), @n INT = 0;

    WHILE LEN(@list) > 0
    BEGIN
        SET @pos = CHARINDEX('|', @list);
        IF @pos = 0 SET @pos = LEN(@list) + 1;
        SET @item = LTRIM(RTRIM(LEFT(@list, @pos - 1)));
        SET @list = STUFF(@list, 1, @pos, '');
        IF @item <> ''
        BEGIN
            SET @n = @n + 1;
            INSERT INTO @pt (invsno, PrintHd) VALUES (@n, @item);
        END
    END

    IF NOT EXISTS (SELECT 1 FROM @pt)
        INSERT INTO @pt (invsno, PrintHd) VALUES (1, '');

    SELECT
        pd.DIVCODE AS p_DIVCODE, pd.DIVNAME AS p_DIVNAME, pd.cinno AS p_cinno, pd.ADD1 AS p_ADD1, pd.ADD2 AS p_ADD2,
        pd.ADD3 AS p_ADD3, pd.CITY AS p_CITY, pd.statename AS p_state,
        pd.PINCODE AS p_PINCODE, pd.PHONE3 AS p_PHONE1, pd.PHONE2 AS p_PHONE2, pd.FAX AS p_FAX, pd.mark_mail AS p_EMAIL,
        pd.WEBADDR AS p_WEBADDR, pd.CGSTDT AS p_CGSTDT, pd.CGST AS p_CGST, pd.RANGE AS p_RANGE, pd.DIVISION AS p_DIVISION,
        pd.COMM_CODE AS p_COMM_CODE, pd.PAN AS p_PAN, pd.TINNO AS p_TINNO, pd.ecc AS p_ecc, pd.DIVNAME, pd.DIV_PRINTNAME,
        pd.DIV_UNITNAME, pd.DIV_LOGO, pd.gstinno AS p_gstinno,
        pd.gststatecode AS p_gststcode, f.gstinno AS f_gstinno, f.gststatecode AS f_gststatecode, pd.COLLECTORATE,
        t.scrdesc AS prod_desc, LEFT(hsn.code, 4) AS hsn, t.hsn AS item_hsn, hsn.DESCRIPTION,
        a.INV_TYPE, a.INVONO AS Inv_No, a.INVDT AS [Date],
        CASE WHEN a.INV_TYPE = 'SC' THEN CONVERT(VARCHAR, 'KT-' + RIGHT(a.INVONO, 3))
             ELSE CONVERT(VARCHAR, CONVERT(NUMERIC, RIGHT(a.INVONO, 5))) END AS inv_noPrefix,
        ISNULL(pd.HODivname, '') AS ho_add1, ISNULL(pd.HOADD1, '') AS ho_add2,
        ISNULL(pd.HOADD2, '') + ',' + ISNULL(pd.HOCity, '') + '-' + ISNULL(pd.HOPin, '') + ',' + ISNULL(pd.HOState, '') AS ho_add3,
        pd.HOEmail, pd.HOPhone,
        0.00 AS cashDiscountAmt, '' AS LOTCODE,
        CASE WHEN a.rcm = 'Y' THEN 'YES' ELSE 'NO' END AS rcm,
        f.slcode AS f_slcode,
        f.slname AS f_slname, ISNULL(f.add1, '') AS f_add1, ISNULL(f.add2, '') AS f_add2, ISNULL(f.add3, '') AS f_add3, ISNULL(f.city, '') AS f_city,
        ISNULL(f.pin, '') AS f_pin, f.state AS f_stateOld, f.country AS f_country, f.tngst AS f_tngst, f.tngstdt AS f_tngstdt, f.TINNO AS f_TINNO, f.pan AS f_pan,
        b.PROD_CODE AS PRODUCT_CODE, t.UOM,
        k.NAME, k.BRANCH, k.ADD1, k.ADD2, k.ADD3, ISNULL(area.NAME, '') AS d_cname,
        ISNULL(k.IFSCCode, '') AS IFSCCode, ISNULL(k.acno, '') AS acno,
        b.rate, b.QTY AS Nett_kgs, 0 AS packs, ISNULL(b.AMOUNT, 0.00) AS itemTaxableValue, b.AMOUNT AS itemValue, a.TOTALAMT AS itemTotalAmt,
        b.CESS_AMT, b.cgstper, ISNULL(b.cgstamt, 0.00) AS cgstamt, b.sgstper, ISNULL(b.sgstamt, 0.00) AS sgstamt, b.igstper,
        ISNULL(b.igstamt, 0.00) AS igstamt, a.TAX_CODE, b.BED_PER,
        a.CEX_INV_TYPE, a.PAY_MODE, a.DEL_DATE, a.CREDIT_DAY AS crdays, a.CARR_CODE, a.LR_NUMBER AS lrno, a.LRDATE,
        f.slname AS consignee_name,
        a.PREP_TIME, a.REM_TIME, a.remarks, a.MATL_VALUE, a.BED_AMT,
        b.st_per, a.bed_amt, b.bed_per, b.AED_PER, a.AED_AMT, b.SC_PER, a.SC_AMT, a.TAX AS taxAmt, a.TOTALAMT, a.VEHICLENO AS VEHICLE_NO,
        a.EDU_CESSAMT, a.LESS_DUTY, a.CESS_AMT, a.roundoff, a.others,
        a.hs_CessAmt, a.TCs_per, a.tcs_amt, a.cgstamt AS headcgstamt, a.sgstamt AS headsgstamt, a.igstamt AS headigstamt, a.Bags_Det,
        a.carr_code, car.name AS carrier_name,
        CASE WHEN a.PAY_MODE = 'D' THEN 'Direct' WHEN a.PAY_MODE = 'A' THEN 'Demand Acceptence' WHEN a.PAY_MODE = 'P' THEN 'Demand Payment' END AS PayTerm_Desc,
        INVTYPE.invprinthead, INVTYPE.[DESCRIPTION] AS invType_description, a.REM_TIME, l.slname AS agent, '' AS po_no,
        '' AS po_date, 0 AS freight, 0 AS insurance,
        (SELECT MAX(irn_no) FROM IG_WEinvoice einv WHERE einv.divcode = a.divcode AND einv.inv_no = a.INVONO
            AND einv.inv_type = a.inv_type AND einv.date = a.INVDT AND ISNULL(einv.irn_no, '') <> '') AS irno,
        (SELECT MAX(ack_no) FROM IG_WEinvoice einv WHERE einv.divcode = a.divcode AND einv.inv_no = a.INVONO
            AND einv.inv_type = a.inv_type AND einv.date = a.INVDT AND ISNULL(einv.irn_no, '') <> '') AS ackno,
        (SELECT MAX(ack_date) FROM IG_WEinvoice einv WHERE einv.divcode = a.divcode AND einv.inv_no = a.INVONO
            AND einv.inv_type = a.inv_type AND einv.date = a.INVDT AND ISNULL(einv.irn_no, '') <> '') AS ackdt,
        (SELECT TOP 1 QrcodeImg FROM IG_WEinvoice einv WHERE einv.divcode = a.divcode AND einv.inv_no = a.INVONO
            AND einv.inv_type = a.inv_type) AS QrImg,
        CASE WHEN ISNULL(a.cons_add1, '') <> '' THEN ISNULL(a.cons_add1, '') ELSE ISNULL(f.add1, '') END AS consignee_add1,
        CASE WHEN ISNULL(a.cons_add2, '') <> '' THEN ISNULL(a.cons_add2, '') ELSE ISNULL(f.add2, '') END AS consignee_add2,
        CASE WHEN ISNULL(a.cons_add4, '') <> '' THEN ISNULL(a.cons_add4, '') ELSE ISNULL(f.add3, '') END AS consignee_add3,
        CASE WHEN ISNULL(a.cons_add3, '') <> '' THEN ISNULL(a.cons_add3, '') ELSE ISNULL(f.city, '') END AS consignee_city,
        ISNULL(f.pin, '') AS consignee_pin,
        CASE WHEN ISNULL(f.state, '') <> '' THEN ISNULL((SELECT ISNULL(dd.name, '') FROM IG_STATE dd WHERE f.GSTSTATECODE = dd.GSTSTATECODE), '')
             ELSE ISNULL(f.state, '') END AS consignee_statename,
        f.gstinno AS consignee_gstinno,
        ISNULL(fst.gststatecode, '') AS consignee_statecode,
        ISNULL(f.pan, '') AS consignee_pan,
        f.phone1 AS fphone, f.email AS femail, cc.PrintHd, cc.invsno
    FROM ig_winvhd a
    INNER JOIN ig_winvdt b ON b.DIVCODE = a.DIVCODE AND b.INV_TYPE = a.INV_TYPE AND b.INVONO = a.INVONO
    INNER JOIN PP_DIVMAS pd ON pd.DIVCODE = a.DIVCODE
    LEFT JOIN IG_INVTYPE INVTYPE ON INVTYPE.DIVCODE = a.DIVCODE AND INVTYPE.INV_TYPE = a.INV_TYPE
    LEFT JOIN ig_scraptype t ON b.PROD_CODE = t.scrtyp AND b.DIVCODE = t.DIVCODE
    LEFT JOIN ig_HSNCODE hsn ON hsn.CODE = b.HSN AND hsn.CODE = t.hsn
    INNER JOIN FA_SLMAS f ON f.slcode = a.PARTY_CODE
    LEFT JOIN FA_SLMAS l ON l.slcode = a.party_CODE
    LEFT JOIN ig_state fst ON fst.gststatecode = f.gststatecode
    LEFT JOIN IG_BANK k ON k.name = a.BANK
    LEFT JOIN IG_AREA area ON area.AREA_CODE = a.despatch_to
    LEFT JOIN ig_carrier car ON car.carrier_code = a.CARR_CODE
    CROSS JOIN @pt cc
    WHERE a.divcode = @DIVCODE
      AND a.INVONO >= @FINV_NO AND a.INVONO <= @TINV_NO
      AND a.INV_TYPE = @INV_TYPE
      AND EXISTS (SELECT 1 FROM dbo.MasterLen m
                  WHERE CHARINDEX(',' + LEFT(a.PARTY_CODE, 2) + ',', ',' + REPLACE(ISNULL(m.PTYPE_SCRAP, ''), ' ', '') + ',') > 0)
    ORDER BY a.INVONO, cc.invsno, b.INVSNO;
END
GO
