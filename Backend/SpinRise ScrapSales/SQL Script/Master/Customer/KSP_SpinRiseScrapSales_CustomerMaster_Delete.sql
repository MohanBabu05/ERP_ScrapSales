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
