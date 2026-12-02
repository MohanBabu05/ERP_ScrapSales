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
