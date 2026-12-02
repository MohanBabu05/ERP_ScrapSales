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
