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
