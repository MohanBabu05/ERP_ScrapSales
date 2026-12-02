/*
    KSP_SpinRiseScrapSales_Customer_Lookup
    Scrap Sales > Setup > Delivery Address - Customer dropdown.

    Replaces the VB "Customer Listing":
      Call GetPartyType("SCRAP", "slcode")   -> MasterLen.PTYPE_SCRAP, e.g. 'D3,D7'
      select slcode, slname, Add1, City from fa_slmas where slcode like 'D3%' or slcode like 'D7%'
    Only active ledgers are listed. When PTYPE_SCRAP is empty no ledger is listed.

    Change 28-Nov-2026: the fallback that listed every 'D' ledger when PTYPE_SCRAP is empty is removed
    (FA_SLMAS also holds the ledgers of other modules).

    Change 29-Nov-2026 (QA): an inactive customer is not listed (either active flag off); the
    Supplier Type is returned, because an Unregistered customer needs no GST Number / PAN.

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
        RTRIM(ISNULL(s.slname, ''))   AS Name,
        CASE WHEN UPPER(ISNULL(s.supptype, 'R')) = 'U' THEN 'U' ELSE 'R' END AS SuppType
    FROM dbo.fa_slmas s
    WHERE ISNULL(s.active, 'Y') = 'Y'
      AND ISNULL(s.isactive, 'Y') <> 'N'
      AND EXISTS (SELECT 1 FROM @Prefix p WHERE s.slcode LIKE p.P + '%')
    ORDER BY s.slname;
END
GO
