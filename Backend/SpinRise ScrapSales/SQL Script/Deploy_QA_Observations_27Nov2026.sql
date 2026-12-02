/*
    Deploy_QA_Observations_27Nov2026
    All procedures changed or added for the QA review of Scrap Sales Setup and Reports.
    Generated from the individual scripts (those remain the source). Run on the application
    database (JAT) as one script. Re-runnable. Changes procedures only, no data;
    data corrections are separate, in "Setup\Data Corrections".

    Contents:
         1. Setup\Delivery Address\KSP_SpinRiseScrapSales_DeliveryAddress_Delete.sql
         2. Setup\Delivery Address\KSP_SpinRiseScrapSales_DeliveryAddress_GetList.sql
         3. Setup\Delivery Address\KSP_SpinRiseScrapSales_DeliveryAddress_Save.sql
         4. Setup\HSN\KSP_SpinRiseScrapSales_Hsn_Delete.sql
         5. Setup\Invoice Group\KSP_SpinRiseScrapSales_InvoiceGroup_Delete.sql
         6. Setup\Invoice Type\KSP_SpinRiseScrapSales_InvoiceType_Add.sql
         7. Setup\Invoice Type\KSP_SpinRiseScrapSales_InvoiceType_Delete.sql
         8. Setup\Invoice Type\KSP_SpinRiseScrapSales_InvoiceType_Update.sql
         9. Setup\Product Type\KSP_SpinRiseScrapSales_ProductType_Delete.sql
        10. Setup\Scrap Rate\KSP_SpinRiseScrapSales_ScrapRate_Delete.sql
        11. Setup\Scrap Rate\KSP_SpinRiseScrapSales_ScrapRate_Save.sql
        12. Setup\Scrap Type\KSP_SpinRiseScrapSales_ScrapType_Add.sql
        13. Setup\Scrap Type\KSP_SpinRiseScrapSales_ScrapType_Delete.sql
        14. Setup\Scrap Type\KSP_SpinRiseScrapSales_ScrapType_GetList.sql
        15. Setup\Scrap Type\KSP_SpinRiseScrapSales_ScrapType_Update.sql
        16. Setup\Tax\KSP_SpinRiseScrapSales_Tax_Delete.sql
        17. Setup\Tax\KSP_SpinRiseScrapSales_Tax_Lookup.sql
        18. Setup\Unit\KSP_SpinRiseScrapSales_Unit_Delete.sql
        19. Reports\Sales Day Book\KSP_SpinRiseScrapSales_SalesDayBook.sql
        20. Reports\Sales Summary\KSP_SpinRiseScrapSales_Report_SalesSummary.sql
*/

PRINT 'KSP_SpinRiseScrapSales_DeliveryAddress_Delete.sql';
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

    IF NOT EXISTS (SELECT 1 FROM dbo.ig_deladd WHERE slcode = @SlCode AND delcode = @DelCode)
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

PRINT 'KSP_SpinRiseScrapSales_DeliveryAddress_GetList.sql';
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
        RTRIM(ISNULL(d.Pan, ''))          AS Pan,
        RTRIM(ISNULL(d.Tinno, ''))        AS TinNo,
        RTRIM(ISNULL(d.Cstno, ''))        AS CstNo
    FROM dbo.ig_deladd d
    OUTER APPLY (SELECT TOP 1 st.NAME AS StateName FROM dbo.IG_STATE st
                 WHERE st.gststatecode = d.gststatecode ORDER BY st.STATE_CODE) s
    WHERE (@SlCode IS NULL OR d.slcode = @SlCode)
      AND (@DelCode IS NULL OR d.delcode = @DelCode)
    ORDER BY d.slcode, d.delcode;
END
GO

PRINT 'KSP_SpinRiseScrapSales_DeliveryAddress_Save.sql';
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
    @TinNo        VARCHAR(30)  = NULL,
    @CstNo        VARCHAR(30)  = NULL,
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
    SET @TinNo        = NULLIF(LTRIM(RTRIM(@TinNo)), '');
    SET @CstNo        = NULLIF(UPPER(LTRIM(RTRIM(@CstNo))), '');

    IF @IsNew = 0 AND NOT EXISTS (SELECT 1 FROM dbo.ig_deladd WHERE slcode = @SlCode AND delcode = @DelCode)
                                     BEGIN RAISERROR('Delivery Address not found.', 16, 1); RETURN; END;

    DECLARE @SlName VARCHAR(100);
    SELECT @SlName = RTRIM(slname) FROM dbo.fa_slmas WHERE slcode = @SlCode;

    IF @SlCode = ''                  BEGIN RAISERROR('Customer is required.', 16, 1); RETURN; END;
    IF @SlName IS NULL               BEGIN RAISERROR('Invalid Customer.', 16, 1); RETURN; END;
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
    IF LEN(ISNULL(@TinNo, '')) > 15 OR LEN(ISNULL(@CstNo, '')) > 15
                                     BEGIN RAISERROR('TIN / CST No. cannot exceed 15 characters.', 16, 1); RETURN; END;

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
                 Tinno, Cstno, Phone, gstinno, gststatecode, Pan)
            VALUES
                (@SlCode, @SlName, @CompanyName, @Add1, @Add2, @Add3, @City, @Pin, @DelCode,
                 @TinNo, @CstNo, @Phone, @GstinNo, @GstStateCode, @Pan);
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
                   Tinno        = @TinNo,
                   Cstno        = @CstNo,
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

PRINT 'KSP_SpinRiseScrapSales_Hsn_Delete.sql';
GO
/*
    KSP_SpinRiseScrapSales_Hsn_Delete
    Scrap Sales > Setup > HSN (legacy VB6 HSN.frm, ModuleMenu mnu_hsn, module 15).
    Table dbo.ig_hsncode - shared by every division (no division column).

    Replaces the VB inline Delete:
      insert into ig_setup_log_sales (..., 'HSN CODE', 'DEL', ...) select ... from ig_HSNCODE where CODE = '<code>'
      delete from ig_HSNCODE where CODE = '<code>'
      on error -> "This product is in use.Cannot delete record."
    ig_hsncode has no foreign keys, so the VB error never fired; the procedure checks the tables
    that store an HSN ID instead and refuses the delete while any of them use it:
      ig_scraptype.HSN (Scrap Type), in_scraptail.hsncode (Scrap invoices),
      IG_PRODUCT.HSN (Sales products), IN_ITEM.hsncode (Stores items).

    Returns one row: Status = DELETED / NOTFOUND / BLOCKED, Message for BLOCKED.

    Test (deletes a row):  EXEC KSP_SpinRiseScrapSales_Hsn_Delete @Code='99999999', @UserId='KSL', @DivCode='01'

    Re-runnable: creates a stub only when the procedure is missing, then ALTERs it.

    Change 27-Nov-2026: refused when scrap sales invoices (ig_winvdt.HSN) use the HSN.
*/
IF OBJECT_ID('dbo.KSP_SpinRiseScrapSales_Hsn_Delete', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_SpinRiseScrapSales_Hsn_Delete AS RETURN 0;');
GO

ALTER PROCEDURE dbo.KSP_SpinRiseScrapSales_Hsn_Delete
    @Code    VARCHAR(20),
    @UserId  VARCHAR(50) = NULL,
    @DivCode VARCHAR(5)  = NULL,
    @Ip      VARCHAR(50) = NULL,
    @Host    VARCHAR(50) = NULL
AS
BEGIN
    SET NOCOUNT ON;

    SET @Code = UPPER(LTRIM(RTRIM(ISNULL(@Code, ''))));

    DECLARE @Description VARCHAR(50);
    DECLARE @Message     VARCHAR(200) = NULL;

    SELECT @Description = RTRIM(ISNULL(description, '')) FROM dbo.ig_hsncode WHERE RTRIM(code) = @Code;

    IF @Description IS NULL
    BEGIN
        SELECT 'NOTFOUND' AS Status, CAST(NULL AS VARCHAR(200)) AS Message;
        RETURN;
    END;

    IF EXISTS (SELECT 1 FROM dbo.ig_scraptype WHERE RTRIM(HSN) = @Code)
        SET @Message = 'This HSN cannot be deleted because Scrap Type records use it.';
    ELSE IF EXISTS (SELECT 1 FROM dbo.ig_winvdt WHERE RTRIM(HSN) = @Code)
         OR EXISTS (SELECT 1 FROM dbo.in_scraptail WHERE RTRIM(hsncode) = @Code)
        SET @Message = 'This HSN cannot be deleted because Scrap invoices use it.';
    ELSE IF EXISTS (SELECT 1 FROM dbo.IG_PRODUCT WHERE RTRIM(HSN) = @Code)
        SET @Message = 'This HSN cannot be deleted because Product records use it.';
    ELSE IF EXISTS (SELECT 1 FROM dbo.IN_ITEM WHERE RTRIM(hsncode) = @Code)
        SET @Message = 'This HSN cannot be deleted because Item Master records use it.';

    IF @Message IS NOT NULL
    BEGIN
        SELECT 'BLOCKED' AS Status, @Message AS Message;
        RETURN;
    END;

    BEGIN TRY
        BEGIN TRANSACTION;

        INSERT INTO dbo.ig_setup_log_sales
            (Divcode, moduleNo, Trans_Module, Trans_Name, Trans_Mod, Trans_Host, Trans_IPADD,
             Trans_UserId, Trans_date, Code, Description)
        VALUES
            (@DivCode, 15, 'SCRAP SALES', 'HSN CODE', 'DEL', LEFT(@Host, 18), LEFT(@Ip, 18),
             LEFT(@UserId, 12), GETDATE(), @Code, @Description);

        DELETE FROM dbo.ig_hsncode WHERE RTRIM(code) = @Code;

        COMMIT TRANSACTION;
        SELECT 'DELETED' AS Status, CAST(NULL AS VARCHAR(200)) AS Message;
    END TRY
    BEGIN CATCH
        IF @@TRANCOUNT > 0 ROLLBACK TRANSACTION;
        IF ERROR_NUMBER() = 547
            SELECT 'BLOCKED' AS Status,
                   CAST('This HSN cannot be deleted because other records use it.' AS VARCHAR(200)) AS Message;
        ELSE
            THROW;
    END CATCH;
END
GO

PRINT 'KSP_SpinRiseScrapSales_InvoiceGroup_Delete.sql';
GO
/*
    KSP_SpinRiseScrapSales_InvoiceGroup_Delete
    Scrap Sales > Setup > Invoice Group (legacy VB6 cexInvType.frm, ModuleMenu mnucex, module 15).
    Table dbo.IG_CEXINVTYPE - one set per division.

    Replaces the VB inline Delete:
      delete from ig_cexinvtype where ... CEX_INVTYPE = '<code>'
      delete from IG_DOCCONTROL where doc_type = 'E' AND doc_ref = '<code>'
    The VB's IG_DOCCONTROL delete had no division filter (it removed every division's number
    control rows for the code); here both deletes are limited to the logged-in division.
    The delete is refused while an Invoice Type of the division refers to the group
    (IG_INVTYPE.CEX_REF_CY / CEX_REF_CSY / CEX_REF_NCSY) or an invoice uses it (ig_invhd.CEX_INV_TYPE).

    Returns one row: Status = DELETED / NOTFOUND / BLOCKED, Message for BLOCKED.

    Test (deletes rows):  EXEC KSP_SpinRiseScrapSales_InvoiceGroup_Delete @DivCode='01', @Code='ZZ'

    Re-runnable: creates a stub only when the procedure is missing, then ALTERs it.

    Change 27-Nov-2026: refused when scrap invoices (ig_winvhd) use the Invoice Group.
*/
IF OBJECT_ID('dbo.KSP_SpinRiseScrapSales_InvoiceGroup_Delete', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_SpinRiseScrapSales_InvoiceGroup_Delete AS RETURN 0;');
GO

ALTER PROCEDURE dbo.KSP_SpinRiseScrapSales_InvoiceGroup_Delete
    @DivCode VARCHAR(5),
    @Code    VARCHAR(10)
AS
BEGIN
    SET NOCOUNT ON;

    SET @DivCode = LTRIM(RTRIM(ISNULL(@DivCode, '')));
    SET @Code    = UPPER(LTRIM(RTRIM(ISNULL(@Code, ''))));

    IF NOT EXISTS (SELECT 1 FROM dbo.IG_CEXINVTYPE WHERE DIVCODE = @DivCode AND CEX_INVTYPE = @Code)
    BEGIN
        SELECT 'NOTFOUND' AS Status, CAST(NULL AS VARCHAR(200)) AS Message;
        RETURN;
    END;

    IF EXISTS (SELECT 1 FROM dbo.IG_INVTYPE
               WHERE DIVCODE = @DivCode AND (CEX_REF_CY = @Code OR CEX_REF_CSY = @Code OR CEX_REF_NCSY = @Code))
    BEGIN
        SELECT 'BLOCKED' AS Status,
               CAST('This Invoice Group cannot be deleted because Invoice Type records use it.' AS VARCHAR(200)) AS Message;
        RETURN;
    END;

    IF EXISTS (SELECT 1 FROM dbo.ig_invhd WHERE DIVCODE = @DivCode AND CEX_INV_TYPE = @Code)
       OR EXISTS (SELECT 1 FROM dbo.ig_winvhd WHERE DIVCODE = @DivCode AND CEX_INV_TYPE = @Code)
    BEGIN
        SELECT 'BLOCKED' AS Status,
               CAST('This Invoice Group cannot be deleted because invoices use it.' AS VARCHAR(200)) AS Message;
        RETURN;
    END;

    BEGIN TRY
        BEGIN TRANSACTION;

        DELETE FROM dbo.IG_CEXINVTYPE WHERE DIVCODE = @DivCode AND CEX_INVTYPE = @Code;
        DELETE FROM dbo.IG_DOCCONTROL WHERE DIVCODE = @DivCode AND DOC_TYPE = 'E' AND DOC_REF = @Code;

        COMMIT TRANSACTION;
        SELECT 'DELETED' AS Status, CAST(NULL AS VARCHAR(200)) AS Message;
    END TRY
    BEGIN CATCH
        IF @@TRANCOUNT > 0 ROLLBACK TRANSACTION;
        IF ERROR_NUMBER() = 547
            SELECT 'BLOCKED' AS Status,
                   CAST('This Invoice Group cannot be deleted because other records use it.' AS VARCHAR(200)) AS Message;
        ELSE
            THROW;
    END CATCH;
END
GO

PRINT 'KSP_SpinRiseScrapSales_InvoiceType_Add.sql';
GO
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

PRINT 'KSP_SpinRiseScrapSales_InvoiceType_Delete.sql';
GO
/*
    KSP_SpinRiseScrapSales_InvoiceType_Delete
    Scrap Sales > Setup > Invoice Type (legacy VB6 InvType.frm, ModuleMenu mnucomm, module 15).
    Table dbo.IG_INVTYPE - one set per division; number control in dbo.IG_DOCCONTROL (DOC_TYPE 'I').

    Replaces the VB inline Delete:
      delete from ig_invtype where inv_type = '<code>' and divcode = '<division>'
      delete from ig_doccontrol where DOC_REF = '<code>' and divcode = '<division>'
    The VB removed every DOC_TYPE for the reference - including the Invoice Group ('E') row when a
    group has the same ID; here only the Invoice Type's own 'I' rows are removed.
    Refused while invoices (ig_invhd) or Contract Types (IG_CONTTYPEL, foreign key) use the type.

    Returns one row: Status = DELETED / NOTFOUND / BLOCKED, Message for BLOCKED.

    Test (deletes rows):  EXEC KSP_SpinRiseScrapSales_InvoiceType_Delete @DivCode='01', @Code='ZZ'

    Re-runnable: creates a stub only when the procedure is missing, then ALTERs it.

    Change 27-Nov-2026: refused when scrap invoices (ig_winvhd) use the Invoice Type, so its numbering is never removed.
*/
IF OBJECT_ID('dbo.KSP_SpinRiseScrapSales_InvoiceType_Delete', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_SpinRiseScrapSales_InvoiceType_Delete AS RETURN 0;');
GO

ALTER PROCEDURE dbo.KSP_SpinRiseScrapSales_InvoiceType_Delete
    @DivCode VARCHAR(5),
    @Code    VARCHAR(10)
AS
BEGIN
    SET NOCOUNT ON;

    SET @DivCode = LTRIM(RTRIM(ISNULL(@DivCode, '')));
    SET @Code    = UPPER(LTRIM(RTRIM(ISNULL(@Code, ''))));

    IF NOT EXISTS (SELECT 1 FROM dbo.IG_INVTYPE WHERE DIVCODE = @DivCode AND INV_TYPE = @Code)
    BEGIN
        SELECT 'NOTFOUND' AS Status, CAST(NULL AS VARCHAR(200)) AS Message;
        RETURN;
    END;

    IF EXISTS (SELECT 1 FROM dbo.ig_invhd WHERE DIVCODE = @DivCode AND INV_TYPE = @Code)
    BEGIN
        SELECT 'BLOCKED' AS Status,
               CAST('This Invoice Type cannot be deleted because invoices use it.' AS VARCHAR(200)) AS Message;
        RETURN;
    END;

    IF EXISTS (SELECT 1 FROM dbo.ig_winvhd WHERE DIVCODE = @DivCode AND INV_TYPE = @Code)
    BEGIN
        SELECT 'BLOCKED' AS Status,
               CAST('This Invoice Type cannot be deleted because scrap invoices use it.' AS VARCHAR(200)) AS Message;
        RETURN;
    END;

    IF EXISTS (SELECT 1 FROM dbo.IG_CONTTYPEL WHERE DIVCODE = @DivCode AND INV_TYPE = @Code)
    BEGIN
        SELECT 'BLOCKED' AS Status,
               CAST('This Invoice Type cannot be deleted because Contract Type records use it.' AS VARCHAR(200)) AS Message;
        RETURN;
    END;

    BEGIN TRY
        BEGIN TRANSACTION;

        DELETE FROM dbo.IG_INVTYPE WHERE DIVCODE = @DivCode AND INV_TYPE = @Code;
        DELETE FROM dbo.IG_DOCCONTROL WHERE DIVCODE = @DivCode AND DOC_TYPE = 'I' AND DOC_REF = @Code;

        COMMIT TRANSACTION;
        SELECT 'DELETED' AS Status, CAST(NULL AS VARCHAR(200)) AS Message;
    END TRY
    BEGIN CATCH
        IF @@TRANCOUNT > 0 ROLLBACK TRANSACTION;
        IF ERROR_NUMBER() = 547
            SELECT 'BLOCKED' AS Status,
                   CAST('This Invoice Type cannot be deleted because other records use it.' AS VARCHAR(200)) AS Message;
        ELSE
            THROW;
    END CATCH;
END
GO

PRINT 'KSP_SpinRiseScrapSales_InvoiceType_Update.sql';
GO
/*
    KSP_SpinRiseScrapSales_InvoiceType_Update
    Scrap Sales > Setup > Invoice Type (legacy VB6 InvType.frm, ModuleMenu mnucomm, module 15).
    Table dbo.IG_INVTYPE - one set per division; number control in dbo.IG_DOCCONTROL (DOC_TYPE 'I').

    Replaces the VB inline Modify: every field except the ID is saved, then
      Update ig_doccontrol set divgrp, cexNogrp, docnogrp where doc_ref = <code> and year_no = <year>
      SELECT DOC_TYPE, MAX(LAST_NO), MAX(CEX_LASTNO) FROM IG_DOCCONTROL WHERE <year> AND DOC_TYPE IN ('B','C','I','E')
             AND <division> AND cexNogrp = <group> AND docnogrp = <group> GROUP BY DOC_TYPE
      UPDATE IG_DOCCONTROL SET LAST_NO, CEX_LASTNO WHERE DOC_TYPE = <each> AND doc_ref = <code> AND <year>
    Same rules as KSP_SpinRiseScrapSales_InvoiceType_Add.

    Test (changes rows):  EXEC KSP_SpinRiseScrapSales_InvoiceType_Update @DivCode='01', @Code='ZZ', ... (as _Add)

    Re-runnable: creates a stub only when the procedure is missing, then ALTERs it.

    Change 27-Nov-2026: TCS A/c is required on a scrap Invoice Type while a current or future Scrap Rate of the
    division carries a TCS %.
*/
IF OBJECT_ID('dbo.KSP_SpinRiseScrapSales_InvoiceType_Update', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_SpinRiseScrapSales_InvoiceType_Update AS RETURN 0;');
GO

ALTER PROCEDURE dbo.KSP_SpinRiseScrapSales_InvoiceType_Update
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

    IF NOT EXISTS (SELECT 1 FROM dbo.IG_INVTYPE WHERE DIVCODE = @DivCode AND INV_TYPE = @Code)
    BEGIN RAISERROR('Invoice Type not found.', 16, 1); RETURN; END;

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

    -- The VB keeps the current year's number control in step with the groups
    -- (VB year: Right(Year(yfdate), 2) - the financial year of today).
    DECLARE @YearNo VARCHAR(2);
    SELECT TOP 1 @YearNo = RTRIM(CAST(YEAR_CODE AS VARCHAR(10)))
    FROM dbo.IG_TRANYEAR
    WHERE DIVCODE = @DivCode AND CAST(GETDATE() AS DATE) BETWEEN START_DATE AND END_DATE;

    BEGIN TRY
        BEGIN TRANSACTION;

        UPDATE dbo.IG_INVTYPE SET
            DESCRIPTION = @Description,
            INV_CAT = @InvCat,
            CEX_REF_CY = @CexRefCy,
            CEX_REF_CSY = @CexRefCsy,
            CEX_REF_NCSY = @CexRefNcsy,
            DocNoGrp = @DocNoGrp,
            CexNogrp = @CexNoGrp,
            DIVGRP = @DivGrp,
            TC_CODE = @TcCode,
            DECLARATION = @Declaration,
            FINAL_INVOICE = @FinalInvoice,
            FA_TRANSFER = @FaTransfer,
            DUTY = @Duty,
            CESS = @Cess,
            TAX = @Tax,
            CHARITY = @Charity,
            EDUCESS = @EduCess,
            hscess = @HsCess,
            HandlingCharges = @HandlingCharges,
            zero_accept_flg = @ZeroAcceptFlg,
            SALE_AC_L = @SaleAcL,
            SALE_AC_IS = @SaleAcIs,
            CGST_AC = @CgstAc,
            SGST_AC = @SgstAc,
            IGST_AC = @IgstAc,
            TCS_AC = @TcsAc,
            EConTCSAC = @EConTcsAc,
            HSonTCSAC = @HsOnTcsAc,
            Packing_Charges_AC = @PackingChargesAc,
            Hand_ACc = @HandAc,
            AdjustmentAC = @AdjustmentAc,
            ITAC = @ItAc,
            ITSCAC = @ItscAc,
            FREIGHT_AC = @FreightAc,
            INS_AC = @InsAc,
            RNDOFF_AC = @RndoffAc,
            OTHERS_AC = @OthersAc,
            TAX_AC = @TaxAc,
            LSC_AC = @LscAc,
            CST_AC = @CstAc,
            CESS_AC_L = @CessAcL,
            CESS_AC_IS = @CessAcIs,
            EDUCess_AC = @EduCessAc,
            HSCess_AC = @HsCessAc,
            BED_AC_L = @BedAcL,
            BED_AC_IS = @BedAcIs,
            AED_AC_L = @AedAcL,
            AED_AC_IS = @AedAcIs,
            CHARITY_AC_L = @CharityAcL,
            CHARITY_AC_IS = @CharityAcIs,
            ARE1_AC = @Are1Ac,
            ARE1RG_AC = @Are1RgAc
        WHERE DIVCODE = @DivCode AND INV_TYPE = @Code;

        IF @YearNo IS NOT NULL
        BEGIN
            UPDATE dbo.IG_DOCCONTROL
               SET DIVGRP = @DivGrp, CexNoGrp = @CexNoGrp, DocNoGrp = @DocNoGrp
             WHERE DIVCODE = @DivCode AND YEAR_NO = @YearNo AND DOC_REF = @Code;

            -- Re-sync this type's last numbers with the highest numbers already issued in the
            -- same Document No. / CEX groups (VB: MAX(LAST_NO), MAX(CEX_LASTNO) per DOC_TYPE B, C, I, E).
            UPDATE d
               SET LAST_NO = g.LastNo, Cex_LastNo = g.CexLastNo
              FROM dbo.IG_DOCCONTROL d
              JOIN (SELECT DOC_TYPE, MAX(ISNULL(LAST_NO, 0)) AS LastNo, MAX(ISNULL(Cex_LastNo, 0)) AS CexLastNo
                      FROM dbo.IG_DOCCONTROL
                     WHERE DIVCODE = @DivCode AND YEAR_NO = @YearNo AND DOC_TYPE IN ('B', 'C', 'I', 'E')
                       AND CexNoGrp = @CexNoGrp AND DocNoGrp = @DocNoGrp
                     GROUP BY DOC_TYPE) g ON g.DOC_TYPE = d.DOC_TYPE
             WHERE d.DIVCODE = @DivCode AND d.YEAR_NO = @YearNo AND d.DOC_REF = @Code;
        END;

        COMMIT TRANSACTION;
    END TRY
    BEGIN CATCH
        IF @@TRANCOUNT > 0 ROLLBACK TRANSACTION;
        THROW;
    END CATCH;
END
GO

PRINT 'KSP_SpinRiseScrapSales_ProductType_Delete.sql';
GO
/*
    KSP_SpinRiseScrapSales_ProductType_Delete
    Scrap Sales > Setup > Product Type (legacy VB6 Producttype.frm, ModuleMenu mnup, module 15).
    Table dbo.ig_producttype - shared by every division (no division column).

    Replaces the VB inline Delete:
      dependency check : select count(distinct PRODUCT_TYPE) from ig_product
                         where divcode = '<division>' and PRODUCT_TYPE = '<code>'
                         -> "This product type Cannot be deleted as dependencies exist."
      delete           : delete from ig_producttype where product_type = '<code>'
    (VB showed the dependency message but then still ran the delete; the intent - refuse the
    delete - is what this procedure does.) A foreign-key error (547) is also returned as BLOCKED.

    Returns one row: Status = DELETED / NOTFOUND / BLOCKED, Message for BLOCKED.

    Test (deletes a row):  EXEC KSP_SpinRiseScrapSales_ProductType_Delete @Code = 'ZZ', @DivCode = '01'

    Re-runnable: creates a stub only when the procedure is missing, then ALTERs it.

    Change 27-Nov-2026: the products of every division are checked (the Product Type table is shared), in the
    yarn, fabric (IG_RPRODUCT) and waste (IG_WPRODUCT) product masters.
*/
IF OBJECT_ID('dbo.KSP_SpinRiseScrapSales_ProductType_Delete', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_SpinRiseScrapSales_ProductType_Delete AS RETURN 0;');
GO

ALTER PROCEDURE dbo.KSP_SpinRiseScrapSales_ProductType_Delete
    @Code    VARCHAR(10),
    @DivCode VARCHAR(5)
AS
BEGIN
    SET NOCOUNT ON;

    SET @Code    = UPPER(LTRIM(RTRIM(ISNULL(@Code, ''))));
    SET @DivCode = LTRIM(RTRIM(ISNULL(@DivCode, '')));

    IF NOT EXISTS (SELECT 1 FROM dbo.ig_producttype WHERE PRODUCT_TYPE = @Code)
    BEGIN
        SELECT 'NOTFOUND' AS Status, CAST(NULL AS VARCHAR(200)) AS Message;
        RETURN;
    END;

    -- ig_producttype is shared by every division, so every division's products are checked.
    DECLARE @Used BIT = 0;
    IF EXISTS (SELECT 1 FROM dbo.ig_product WHERE PRODUCT_TYPE = @Code) SET @Used = 1;
    IF @Used = 0 AND OBJECT_ID('dbo.IG_RPRODUCT', 'U') IS NOT NULL
        EXEC sp_executesql N'IF EXISTS (SELECT 1 FROM dbo.IG_RPRODUCT WHERE PRODUCT_TYPE = @Code) SET @Used = 1;',
             N'@Code VARCHAR(10), @Used BIT OUTPUT', @Code = @Code, @Used = @Used OUTPUT;
    IF @Used = 0 AND OBJECT_ID('dbo.IG_WPRODUCT', 'U') IS NOT NULL
        EXEC sp_executesql N'IF EXISTS (SELECT 1 FROM dbo.IG_WPRODUCT WHERE PRODUCT_TYPE = @Code) SET @Used = 1;',
             N'@Code VARCHAR(10), @Used BIT OUTPUT', @Code = @Code, @Used = @Used OUTPUT;

    IF @Used = 1
    BEGIN
        SELECT 'BLOCKED' AS Status,
               CAST('This Product Type cannot be deleted because Product records use it.' AS VARCHAR(200)) AS Message;
        RETURN;
    END;

    BEGIN TRY
        DELETE FROM dbo.ig_producttype WHERE PRODUCT_TYPE = @Code;
        SELECT 'DELETED' AS Status, CAST(NULL AS VARCHAR(200)) AS Message;
    END TRY
    BEGIN CATCH
        IF ERROR_NUMBER() = 547
            SELECT 'BLOCKED' AS Status,
                   CAST('This Product Type cannot be deleted because other records use it.' AS VARCHAR(200)) AS Message;
        ELSE
            THROW;
    END CATCH;
END
GO

PRINT 'KSP_SpinRiseScrapSales_ScrapRate_Delete.sql';
GO
/*
    KSP_SpinRiseScrapSales_ScrapRate_Delete
    Scrap Sales > Setup > Scrap Rate (legacy VB6 srate.frm, ModuleMenu srrate, module 15).
    Table dbo.IG_SCRAPRATE - one set per division; key divcode + scrtyp + from_yearmon + to_yearmon.

    Replaces the VB inline Delete:
      delete from ig_scraprate where scrtyp = '<type>' and divcode = '<division>'
             and from_yearmon = '<from>' and to_yearmon = '<to>'
      on error -> "This product is in use.Cannot delete record."  (returned here as BLOCKED)

    Returns one row: Status = DELETED / NOTFOUND / BLOCKED, Message for BLOCKED.

    Test (deletes a row):  EXEC KSP_SpinRiseScrapSales_ScrapRate_Delete @DivCode='01', @ScrapType='S00001',
                               @FromYearMon=202704, @ToYearMon=202803

    Re-runnable: creates a stub only when the procedure is missing, then ALTERs it.

    Change 27-Nov-2026: refused when scrap invoices of the division exist for the Scrap Type within the rate's period.
*/
IF OBJECT_ID('dbo.KSP_SpinRiseScrapSales_ScrapRate_Delete', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_SpinRiseScrapSales_ScrapRate_Delete AS RETURN 0;');
GO

ALTER PROCEDURE dbo.KSP_SpinRiseScrapSales_ScrapRate_Delete
    @DivCode     VARCHAR(5),
    @ScrapType   VARCHAR(10),
    @FromYearMon INT,
    @ToYearMon   INT
AS
BEGIN
    SET NOCOUNT ON;

    SET @DivCode   = LTRIM(RTRIM(ISNULL(@DivCode, '')));
    SET @ScrapType = UPPER(LTRIM(RTRIM(ISNULL(@ScrapType, ''))));

    IF NOT EXISTS (SELECT 1 FROM dbo.IG_SCRAPRATE
                   WHERE divcode = @DivCode AND scrtyp = @ScrapType
                     AND from_yearmon = @FromYearMon AND to_yearmon = @ToYearMon)
    BEGIN
        SELECT 'NOTFOUND' AS Status, CAST(NULL AS VARCHAR(200)) AS Message;
        RETURN;
    END;

    IF EXISTS (SELECT 1 FROM dbo.ig_winvhd h
               INNER JOIN dbo.ig_winvdt d ON d.DIVCODE = h.DIVCODE AND d.INV_TYPE = h.INV_TYPE AND d.INVONO = h.INVONO
               WHERE h.DIVCODE = @DivCode AND d.PROD_CODE = @ScrapType
                 AND YEAR(h.INVDT) * 100 + MONTH(h.INVDT) BETWEEN @FromYearMon AND @ToYearMon)
    BEGIN
        SELECT 'BLOCKED' AS Status,
               CAST('This Scrap Rate cannot be deleted because scrap invoices exist in its period.' AS VARCHAR(200)) AS Message;
        RETURN;
    END;

    BEGIN TRY
        DELETE FROM dbo.IG_SCRAPRATE
         WHERE divcode = @DivCode AND scrtyp = @ScrapType
           AND from_yearmon = @FromYearMon AND to_yearmon = @ToYearMon;
        SELECT 'DELETED' AS Status, CAST(NULL AS VARCHAR(200)) AS Message;
    END TRY
    BEGIN CATCH
        IF ERROR_NUMBER() = 547
            SELECT 'BLOCKED' AS Status,
                   CAST('This Scrap Rate cannot be deleted because other records use it.' AS VARCHAR(200)) AS Message;
        ELSE
            THROW;
    END CATCH;
END
GO

PRINT 'KSP_SpinRiseScrapSales_ScrapRate_Save.sql';
GO
/*
    KSP_SpinRiseScrapSales_ScrapRate_Save
    Scrap Sales > Setup > Scrap Rate (legacy VB6 srate.frm, ModuleMenu srrate, module 15).
    Table dbo.IG_SCRAPRATE - one set per division; key divcode + scrtyp + from_yearmon + to_yearmon.
    Needs IG_SCRAPRATE.Gst_ID - run 00_ig_scraprate_Add_Gst_ID.sql first.

    One procedure for Add (@IsNew = 1) and Modify (@IsNew = 0) - both write the same columns.
    Replaces the VB inline save:
      duplicate : select 'X' from IG_SCRAPRATE where SCRTYP, divcode, FROM_YEARMON, TO_YEARMON
                  -> "This record Already Defined"
      add       : insert into IG_SCRAPRATE(divcode, scrtyp, rate, from_yearmon, to_yearmon, st_per, sc_per,
                  bed_per, it_per, itsc_per, TAX_INCL, EDU_CESSPER, cess_per, HSC_CESSPER, TCS_per,
                  ECONTCS_per, HSONTCS_per, Gst_ID)
      modify    : UPDATE IG_SCRAPRATE SET rate, percentages, tax_incl, Gst_ID WHERE divcode, scrtyp,
                  from_yearmon, to_yearmon (the key is locked on Modify)
      GST       : Select st_per, TAX_CODE from IG_TAX where TAX_CODE = '<GST ID>' AND taxstatus = 'Y'
                  -> st_per is copied from the chosen GST ID
    Rules from VB: Scrap Type (of the division), Rate, From / To Year-Month (YYYYMM, 6 digits,
    month 1 - 12) and GST ID are required; To is not before From.

    Test (writes a row):  EXEC KSP_SpinRiseScrapSales_ScrapRate_Save @IsNew=1, @DivCode='01', @ScrapType='S00001',
                              @FromYearMon=202704, @ToYearMon=202803, @Rate=10, @GstId='<tax>', @TaxIncl='N'

    Re-runnable: creates a stub only when the procedure is missing, then ALTERs it.

    Change 27-Nov-2026: a period that overlaps another period of the same Scrap Type is refused (not only the
    identical period); the GST ID must be active and effective today when it is chosen; Modify of an
    old rate with a blank GST ID may keep it blank and keeps its GST %; a TCS % needs a TCS A/c on a
    scrap Invoice Type of the division.
*/
IF OBJECT_ID('dbo.KSP_SpinRiseScrapSales_ScrapRate_Save', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_SpinRiseScrapSales_ScrapRate_Save AS RETURN 0;');
GO

ALTER PROCEDURE dbo.KSP_SpinRiseScrapSales_ScrapRate_Save
    @IsNew       BIT,
    @DivCode     VARCHAR(5),
    @ScrapType   VARCHAR(10),
    @FromYearMon INT,
    @ToYearMon   INT,
    @Rate        DECIMAL(11, 2),
    @GstId       VARCHAR(10),
    @TaxIncl     VARCHAR(5)    = 'N',
    @ScPer       DECIMAL(5, 2) = 0,
    @BedPer      DECIMAL(5, 2) = 0,
    @ItPer       DECIMAL(5, 2) = 0,
    @ItscPer     DECIMAL(5, 2) = 0,
    @EduCessPer  DECIMAL(5, 2) = 0,
    @CessPer     DECIMAL(5, 0) = 0,
    @HscCessPer  DECIMAL(5, 2) = 0,
    @TcsPer      DECIMAL(5, 2) = 0,
    @EConTcsPer  DECIMAL(5, 2) = 0,
    @HsOnTcsPer  DECIMAL(5, 2) = 0,
    @UserId      VARCHAR(5)    = NULL
AS
BEGIN
    SET NOCOUNT ON;

    SET @DivCode   = LTRIM(RTRIM(ISNULL(@DivCode, '')));
    SET @ScrapType = UPPER(LTRIM(RTRIM(ISNULL(@ScrapType, ''))));
    SET @GstId     = UPPER(LTRIM(RTRIM(ISNULL(@GstId, ''))));
    SET @TaxIncl   = UPPER(LTRIM(RTRIM(ISNULL(@TaxIncl, 'N'))));

    DECLARE @Exists BIT = CASE WHEN EXISTS (SELECT 1 FROM dbo.IG_SCRAPRATE
                                            WHERE divcode = @DivCode AND scrtyp = @ScrapType
                                              AND from_yearmon = @FromYearMon AND to_yearmon = @ToYearMon)
                               THEN 1 ELSE 0 END;

    IF @IsNew = 0 AND @Exists = 0  BEGIN RAISERROR('Scrap Rate not found.', 16, 1); RETURN; END;

    IF @ScrapType = ''             BEGIN RAISERROR('Scrap Type is required.', 16, 1); RETURN; END;
    IF NOT EXISTS (SELECT 1 FROM dbo.ig_scraptype WHERE divcode = @DivCode AND scrtyp = @ScrapType)
                                   BEGIN RAISERROR('Invalid Scrap Type.', 16, 1); RETURN; END;
    IF @FromYearMon IS NULL OR @FromYearMon NOT BETWEEN 190001 AND 299912 OR @FromYearMon % 100 NOT BETWEEN 1 AND 12
                                   BEGIN RAISERROR('From Year-Month must be in YYYYMM format.', 16, 1); RETURN; END;
    IF @ToYearMon IS NULL OR @ToYearMon NOT BETWEEN 190001 AND 299912 OR @ToYearMon % 100 NOT BETWEEN 1 AND 12
                                   BEGIN RAISERROR('To Year-Month must be in YYYYMM format.', 16, 1); RETURN; END;
    IF @ToYearMon < @FromYearMon   BEGIN RAISERROR('To Year-Month cannot be before From Year-Month.', 16, 1); RETURN; END;
    IF ISNULL(@Rate, 0) <= 0       BEGIN RAISERROR('Rate is required.', 16, 1); RETURN; END;
    IF @TaxIncl NOT IN ('Y', 'N')  BEGIN RAISERROR('Tax Inclusive is required.', 16, 1); RETURN; END;
    -- The stored GST ID and GST % of the row being modified.
    DECLARE @OldGstId VARCHAR(10), @OldStPer DECIMAL(5, 2);
    IF @IsNew = 0
        SELECT TOP 1 @OldGstId = UPPER(LTRIM(RTRIM(ISNULL(Gst_ID, '')))), @OldStPer = st_per
        FROM dbo.IG_SCRAPRATE
        WHERE divcode = @DivCode AND scrtyp = @ScrapType AND from_yearmon = @FromYearMon AND to_yearmon = @ToYearMon;

    DECLARE @StPer DECIMAL(5, 2);

    IF @GstId = '' AND @IsNew = 0 AND @OldGstId = ''
        SET @StPer = @OldStPer;                      -- old rate without a GST ID: keep its GST %
    ELSE
    BEGIN
        IF @GstId = ''             BEGIN RAISERROR('GST ID is required.', 16, 1); RETURN; END;

        -- Active and effective today; an unchanged GST ID that has since lapsed keeps the stored GST %.
        SELECT @StPer = ST_PER FROM dbo.ig_tax
        WHERE TAX_CODE = @GstId AND ISNULL(TAXSTATUS, 'N') = 'Y'
          AND (efffromdt IS NULL OR efffromdt < DATEADD(DAY, 1, CAST(CAST(GETDATE() AS DATE) AS DATETIME)))
          AND (efftodate IS NULL OR efftodate >= CAST(CAST(GETDATE() AS DATE) AS DATETIME));
        IF @StPer IS NULL AND @IsNew = 0 AND @GstId = @OldGstId SET @StPer = @OldStPer;
        IF @StPer IS NULL          BEGIN RAISERROR('Invalid GST ID. Only an active GST ID effective today can be used.', 16, 1); RETURN; END;
    END;

    IF ISNULL(@TcsPer, 0) > 0
       AND NOT EXISTS (SELECT 1 FROM dbo.IG_INVTYPE t
                       WHERE t.DIVCODE = @DivCode AND LTRIM(RTRIM(ISNULL(t.TCS_AC, ''))) <> ''
                         AND (t.DESCRIPTION LIKE '%SCRAP%'
                              OR EXISTS (SELECT 1 FROM dbo.ig_winvhd h WHERE h.DIVCODE = t.DIVCODE AND h.INV_TYPE = t.INV_TYPE)))
                                   BEGIN RAISERROR('TCS A/c is required for TCS. Set the TCS A/c in the scrap Invoice Type first.', 16, 1); RETURN; END;

    IF ISNULL(@ScPer, 0) < 0 OR ISNULL(@BedPer, 0) < 0 OR ISNULL(@ItPer, 0) < 0 OR ISNULL(@ItscPer, 0) < 0
       OR ISNULL(@EduCessPer, 0) < 0 OR ISNULL(@CessPer, 0) < 0 OR ISNULL(@HscCessPer, 0) < 0
       OR ISNULL(@TcsPer, 0) < 0 OR ISNULL(@EConTcsPer, 0) < 0 OR ISNULL(@HsOnTcsPer, 0) < 0
                                   BEGIN RAISERROR('Percentages cannot be negative.', 16, 1); RETURN; END;

    BEGIN TRY
    BEGIN TRANSACTION;

        DECLARE @Lock INT;
        EXEC @Lock = sp_getapplock @Resource = 'SCRAPSALES_SCRAPRATE', @LockMode = 'Exclusive', @LockOwner = 'Transaction', @LockTimeout = 15000;
        IF @Lock < 0 RAISERROR('Another user is saving now. Please try again.', 16, 1);

    IF @IsNew = 1
    BEGIN
        IF EXISTS (SELECT 1 FROM dbo.IG_SCRAPRATE
                   WHERE divcode = @DivCode AND scrtyp = @ScrapType AND from_yearmon = @FromYearMon AND to_yearmon = @ToYearMon)
            RAISERROR('This Scrap Rate is already defined.', 16, 1);

        DECLARE @OverFrom INT, @OverTo INT;
        SELECT TOP 1 @OverFrom = from_yearmon, @OverTo = to_yearmon
        FROM dbo.IG_SCRAPRATE
        WHERE divcode = @DivCode AND scrtyp = @ScrapType
          AND from_yearmon <= @ToYearMon AND to_yearmon >= @FromYearMon
        ORDER BY from_yearmon;
        IF @OverFrom IS NOT NULL
            RAISERROR('This period overlaps the Scrap Rate %d - %d of the same Scrap Type.', 16, 1, @OverFrom, @OverTo);

        INSERT INTO dbo.IG_SCRAPRATE
            (divcode, scrtyp, rate, from_yearmon, to_yearmon, st_per, sc_per, bed_per, it_per, itsc_per,
             tax_incl, edu_cessper, cess_per, HSC_CESSPER, TCS_per, ECONTCS_per, HSONTCS_per, Gst_ID)
        VALUES
            (@DivCode, @ScrapType, @Rate, @FromYearMon, @ToYearMon, @StPer, ISNULL(@ScPer, 0), ISNULL(@BedPer, 0),
             ISNULL(@ItPer, 0), ISNULL(@ItscPer, 0), @TaxIncl, ISNULL(@EduCessPer, 0), ISNULL(@CessPer, 0),
             ISNULL(@HscCessPer, 0), ISNULL(@TcsPer, 0), ISNULL(@EConTcsPer, 0), ISNULL(@HsOnTcsPer, 0), @GstId);
    END
    ELSE
    BEGIN
        UPDATE dbo.IG_SCRAPRATE
           SET rate        = @Rate,
               st_per      = @StPer,
               sc_per      = ISNULL(@ScPer, 0),
               bed_per     = ISNULL(@BedPer, 0),
               it_per      = ISNULL(@ItPer, 0),
               itsc_per    = ISNULL(@ItscPer, 0),
               tax_incl    = @TaxIncl,
               edu_cessper = ISNULL(@EduCessPer, 0),
               cess_per    = ISNULL(@CessPer, 0),
               HSC_CESSPER = ISNULL(@HscCessPer, 0),
               TCS_per     = ISNULL(@TcsPer, 0),
               ECONTCS_per = ISNULL(@EConTcsPer, 0),
               HSONTCS_per = ISNULL(@HsOnTcsPer, 0),
               Gst_ID      = @GstId
         WHERE divcode = @DivCode AND scrtyp = @ScrapType
           AND from_yearmon = @FromYearMon AND to_yearmon = @ToYearMon;
    END;

    COMMIT TRANSACTION;
    END TRY
    BEGIN CATCH
        IF @@TRANCOUNT > 0 ROLLBACK TRANSACTION;
        THROW;
    END CATCH;
END
GO

PRINT 'KSP_SpinRiseScrapSales_ScrapType_Add.sql';
GO
/*
    KSP_SpinRiseScrapSales_ScrapType_Add
    Scrap Sales > Setup > Scrap Type (legacy VB6 State.frm, ModuleMenu srtype, module 15).
    Table dbo.ig_scraptype - one set per division.

    Replaces the VB inline Add:
      next ID : select ISNULL(max(substring(scrtyp,2,5)),0)+1 from ig_scraptype where divcode = '<division>'
                -> 'S' + 5 digits (S00001, S00002, ...)
      save    : insert into ig_scraptype(divcode, scrtyp, scrdesc, uom, scrate, tax, from_yearmon,
                to_yearmon, hsn) - empty rate / tax / year-months saved as 0, as the VB did
    Rules from VB: Scrap Name ("Enter Scrap Description"), Unit ("Enter Unit") and HSN are required;
    HSN must be 6 or 8 digits and exist in IG_HSNCODE ("Please check the HSN Code. The entered code
    does not exist in the HSN Setup."). The name is unique within the division. A Tax ID must exist
    in ig_tax; From / To Year-Month are YYYYMM (or 0) with To not before From.
    Returns one row: Code = the new Scrap Type ID.

    Test (writes a row):  EXEC KSP_SpinRiseScrapSales_ScrapType_Add @DivCode='01', @Description='TEST SCRAP',
                              @Uom='KGS', @Rate=0, @TaxCode=NULL, @FromYearMon=0, @ToYearMon=0, @Hsn='47071000', @UserId='KSL'

    Re-runnable: creates a stub only when the procedure is missing, then ALTERs it.

    Change 27-Nov-2026: blank From / To Year-Month is saved as blank (NULL), never 0; the Scrap Name is unique
    after ignoring spaces and hyphens; a newly chosen Tax ID must be active and effective today and a
    newly chosen HSN must be active; the ID is numbered under an application lock.
*/
IF OBJECT_ID('dbo.KSP_SpinRiseScrapSales_ScrapType_Add', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_SpinRiseScrapSales_ScrapType_Add AS RETURN 0;');
GO

ALTER PROCEDURE dbo.KSP_SpinRiseScrapSales_ScrapType_Add
    @DivCode     VARCHAR(5),
    @Description VARCHAR(100),
    @Uom         VARCHAR(10),
    @Rate        DECIMAL(13, 2) = 0,
    @TaxCode     VARCHAR(10)    = NULL,
    @FromYearMon INT            = NULL,
    @ToYearMon   INT            = NULL,
    @Hsn         VARCHAR(20),
    @UserId      VARCHAR(5)     = NULL
AS
BEGIN
    SET NOCOUNT ON;

    SET @DivCode     = LTRIM(RTRIM(ISNULL(@DivCode, '')));
    SET @Description = UPPER(LTRIM(RTRIM(ISNULL(@Description, ''))));
    SET @Uom         = UPPER(LTRIM(RTRIM(ISNULL(@Uom, ''))));
    SET @Rate        = ISNULL(@Rate, 0);
    SET @TaxCode     = NULLIF(NULLIF(UPPER(LTRIM(RTRIM(@TaxCode))), ''), '0');
    SET @FromYearMon = NULLIF(@FromYearMon, 0);
    SET @ToYearMon   = NULLIF(@ToYearMon, 0);
    SET @Hsn         = LTRIM(RTRIM(ISNULL(@Hsn, '')));

    IF @DivCode = ''               BEGIN RAISERROR('Division is required.', 16, 1); RETURN; END;
    IF @Description = ''           BEGIN RAISERROR('Scrap Name is required.', 16, 1); RETURN; END;
    IF LEN(@Description) > 50      BEGIN RAISERROR('Scrap Name cannot exceed 50 characters.', 16, 1); RETURN; END;
    IF @Uom = ''                   BEGIN RAISERROR('UOM is required.', 16, 1); RETURN; END;
    IF NOT EXISTS (SELECT 1 FROM dbo.IN_UNIT WHERE UNITCODE = @Uom)
                                   BEGIN RAISERROR('Invalid UOM.', 16, 1); RETURN; END;
    IF @Rate < 0                   BEGIN RAISERROR('Rate cannot be negative.', 16, 1); RETURN; END;
    IF @TaxCode IS NOT NULL AND NOT EXISTS (SELECT 1 FROM dbo.ig_tax
                   WHERE TAX_CODE = @TaxCode AND ISNULL(TAXSTATUS, 'N') = 'Y'
                     AND (efffromdt IS NULL OR efffromdt < DATEADD(DAY, 1, CAST(CAST(GETDATE() AS DATE) AS DATETIME)))
                     AND (efftodate IS NULL OR efftodate >= CAST(CAST(GETDATE() AS DATE) AS DATETIME)))
                                   BEGIN RAISERROR('Invalid Tax ID. Only an active Tax ID effective today can be used.', 16, 1); RETURN; END;
    IF @FromYearMon IS NOT NULL AND (@FromYearMon NOT BETWEEN 190001 AND 299912 OR @FromYearMon % 100 NOT BETWEEN 1 AND 12)
                                   BEGIN RAISERROR('From Year-Month must be in YYYYMM format.', 16, 1); RETURN; END;
    IF @ToYearMon IS NOT NULL AND (@ToYearMon NOT BETWEEN 190001 AND 299912 OR @ToYearMon % 100 NOT BETWEEN 1 AND 12)
                                   BEGIN RAISERROR('To Year-Month must be in YYYYMM format.', 16, 1); RETURN; END;
    IF @ToYearMon < @FromYearMon
                                   BEGIN RAISERROR('To Year-Month cannot be before From Year-Month.', 16, 1); RETURN; END;
    IF @Hsn = ''                   BEGIN RAISERROR('HSN ID is required.', 16, 1); RETURN; END;
    IF LEN(@Hsn) NOT IN (6, 8)     BEGIN RAISERROR('HSN ID should be 6 or 8 digits.', 16, 1); RETURN; END;
    IF NOT EXISTS (SELECT 1 FROM dbo.ig_hsncode WHERE RTRIM(code) = @Hsn)
        BEGIN RAISERROR('Please check the HSN ID. The entered ID does not exist in the HSN Setup.', 16, 1); RETURN; END;
    IF NOT EXISTS (SELECT 1 FROM dbo.ig_hsncode WHERE RTRIM(code) = @Hsn AND ISNULL(Active, 'N') = 'Y')
        BEGIN RAISERROR('The HSN ID is not active in the HSN Setup.', 16, 1); RETURN; END;

    DECLARE @Code VARCHAR(10), @SameAs VARCHAR(10);

    BEGIN TRY
        BEGIN TRANSACTION;

        DECLARE @Lock INT;
        EXEC @Lock = sp_getapplock @Resource = 'SCRAPSALES_SCRAPTYPE_ID', @LockMode = 'Exclusive', @LockOwner = 'Transaction', @LockTimeout = 15000;
        IF @Lock < 0 RAISERROR('Another user is saving now. Please try again.', 16, 1);

        -- Unique name, ignoring spaces and hyphens ("SCRAP- GREEN TAPE" = "SCRAP - GREEN TAPE").
        SELECT TOP 1 @SameAs = scrtyp FROM dbo.ig_scraptype
        WHERE divcode = @DivCode AND REPLACE(REPLACE(UPPER(RTRIM(scrdesc)), ' ', ''), '-', '') = REPLACE(REPLACE(UPPER(RTRIM(@Description)), ' ', ''), '-', '');
        IF @SameAs IS NOT NULL RAISERROR('Scrap Name already exists as Scrap Type %s.', 16, 1, @SameAs);

        -- Same numbering as the VB (S + 5 digits per division); the lock above keeps two saves apart.
        DECLARE @Next INT;
        SELECT @Next = ISNULL(MAX(CASE WHEN SUBSTRING(scrtyp, 2, 5) NOT LIKE '%[^0-9]%' AND LEN(scrtyp) > 1
                                       THEN CAST(SUBSTRING(scrtyp, 2, 5) AS INT) END), 0) + 1
        FROM dbo.ig_scraptype
        WHERE divcode = @DivCode;

        SET @Code = 'S' + RIGHT('00000' + CAST(@Next AS VARCHAR(10)), 5);

        INSERT INTO dbo.ig_scraptype (divcode, scrtyp, scrdesc, uom, scrate, tax, from_yearmon, to_yearmon, HSN)
        VALUES (@DivCode, @Code, @Description, @Uom, @Rate, ISNULL(@TaxCode, '0'), @FromYearMon, @ToYearMon, @Hsn);

        COMMIT TRANSACTION;
    END TRY
    BEGIN CATCH
        IF @@TRANCOUNT > 0 ROLLBACK TRANSACTION;
        THROW;
    END CATCH;

    SELECT @Code AS Code;
END
GO

PRINT 'KSP_SpinRiseScrapSales_ScrapType_Delete.sql';
GO
/*
    KSP_SpinRiseScrapSales_ScrapType_Delete
    Scrap Sales > Setup > Scrap Type (legacy VB6 State.frm, ModuleMenu srtype, module 15).
    Table dbo.ig_scraptype - one set per division.

    Replaces the VB inline Delete:
      delete from ig_scraptype where scrtyp = '<id>' and divcode = '<division>'
      on error -> "This Scrap code cannot be deleted as dependencies exist"
    ig_scraptype has no foreign keys, so the procedure checks the tables that store a Scrap Type
    and refuses the delete while any of them use it: ig_scraprate (Scrap Rate) and IG_WRECDT of the
    division; scrprecpt / stkscrp (scrap receipts and stock - no division column, matched by ID).

    Returns one row: Status = DELETED / NOTFOUND / BLOCKED, Message for BLOCKED.

    Test (deletes a row):  EXEC KSP_SpinRiseScrapSales_ScrapType_Delete @DivCode='01', @Code='S99999'

    Re-runnable: creates a stub only when the procedure is missing, then ALTERs it.

    Change 27-Nov-2026: refused when scrap invoices (ig_winvdt) or stock adjustments (ig_wadustment) use the Scrap Type.
*/
IF OBJECT_ID('dbo.KSP_SpinRiseScrapSales_ScrapType_Delete', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_SpinRiseScrapSales_ScrapType_Delete AS RETURN 0;');
GO

ALTER PROCEDURE dbo.KSP_SpinRiseScrapSales_ScrapType_Delete
    @DivCode VARCHAR(5),
    @Code    VARCHAR(10)
AS
BEGIN
    SET NOCOUNT ON;

    SET @DivCode = LTRIM(RTRIM(ISNULL(@DivCode, '')));
    SET @Code    = UPPER(LTRIM(RTRIM(ISNULL(@Code, ''))));

    DECLARE @Message VARCHAR(200) = NULL;

    IF NOT EXISTS (SELECT 1 FROM dbo.ig_scraptype WHERE divcode = @DivCode AND scrtyp = @Code)
    BEGIN
        SELECT 'NOTFOUND' AS Status, CAST(NULL AS VARCHAR(200)) AS Message;
        RETURN;
    END;

    IF EXISTS (SELECT 1 FROM dbo.ig_scraprate WHERE divcode = @DivCode AND scrtyp = @Code)
        SET @Message = 'This Scrap Type cannot be deleted because Scrap Rate records use it.';
    ELSE IF EXISTS (SELECT 1 FROM dbo.IG_WRECDT WHERE divcode = @DivCode AND scrtyp = @Code)
         OR EXISTS (SELECT 1 FROM dbo.scrprecpt WHERE scrtyp = @Code)
        SET @Message = 'This Scrap Type cannot be deleted because scrap receipts use it.';
    ELSE IF EXISTS (SELECT 1 FROM dbo.ig_winvdt WHERE DIVCODE = @DivCode AND PROD_CODE = @Code)
        SET @Message = 'This Scrap Type cannot be deleted because scrap invoices use it.';
    ELSE IF EXISTS (SELECT 1 FROM dbo.ig_wadustment WHERE divcode = @DivCode AND Scrap = @Code)
        SET @Message = 'This Scrap Type cannot be deleted because scrap stock adjustments use it.';
    ELSE IF EXISTS (SELECT 1 FROM dbo.stkscrp WHERE SCRTYP = @Code)
        SET @Message = 'This Scrap Type cannot be deleted because scrap stock records use it.';

    IF @Message IS NOT NULL
    BEGIN
        SELECT 'BLOCKED' AS Status, @Message AS Message;
        RETURN;
    END;

    BEGIN TRY
        DELETE FROM dbo.ig_scraptype WHERE divcode = @DivCode AND scrtyp = @Code;
        SELECT 'DELETED' AS Status, CAST(NULL AS VARCHAR(200)) AS Message;
    END TRY
    BEGIN CATCH
        IF ERROR_NUMBER() = 547
            SELECT 'BLOCKED' AS Status,
                   CAST('This Scrap Type cannot be deleted because other records use it.' AS VARCHAR(200)) AS Message;
        ELSE
            THROW;
    END CATCH;
END
GO

PRINT 'KSP_SpinRiseScrapSales_ScrapType_GetList.sql';
GO
/*
    KSP_SpinRiseScrapSales_ScrapType_GetList
    Scrap Sales > Setup > Scrap Type (legacy VB6 State.frm, ModuleMenu srtype, module 15).
    Table dbo.ig_scraptype - one set per division.

    Replaces the VB inline list: select * from ig_scraptype where divcode = '<division>'
    with the UOM, Tax and HSN names joined in. @Code narrows to one row. Also feeds the
    Scrap Type dropdown of the Scrap Rate screen.

    Test:  EXEC KSP_SpinRiseScrapSales_ScrapType_GetList @DivCode = '01'

    Re-runnable: creates a stub only when the procedure is missing, then ALTERs it.

    Change 27-Nov-2026: blank (or old 0) From / To Year-Month is returned as blank (NULL).
*/
IF OBJECT_ID('dbo.KSP_SpinRiseScrapSales_ScrapType_GetList', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_SpinRiseScrapSales_ScrapType_GetList AS RETURN 0;');
GO

ALTER PROCEDURE dbo.KSP_SpinRiseScrapSales_ScrapType_GetList
    @DivCode VARCHAR(5),
    @Code    VARCHAR(10) = NULL
AS
BEGIN
    SET NOCOUNT ON;

    SET @DivCode = LTRIM(RTRIM(ISNULL(@DivCode, '')));
    SET @Code    = NULLIF(UPPER(LTRIM(RTRIM(@Code))), '');

    SELECT
        RTRIM(s.scrtyp)                                  AS Code,
        RTRIM(ISNULL(s.scrdesc, ''))                     AS Description,
        RTRIM(ISNULL(s.uom, ''))                         AS Uom,
        RTRIM(ISNULL(u.UNITNAME, ''))                    AS UomName,
        ISNULL(s.scrate, 0)                              AS Rate,
        RTRIM(ISNULL(NULLIF(s.tax, '0'), ''))            AS TaxCode,
        RTRIM(ISNULL(t.DESCRIPTION, ''))                 AS TaxName,
        CAST(NULLIF(s.from_yearmon, 0) AS INT)           AS FromYearMon,
        CAST(NULLIF(s.to_yearmon, 0) AS INT)             AS ToYearMon,
        RTRIM(ISNULL(s.HSN, ''))                         AS Hsn,
        RTRIM(ISNULL(h.description, ''))                 AS HsnName
    FROM dbo.ig_scraptype s
    LEFT JOIN dbo.IN_UNIT u     ON u.UNITCODE = s.uom
    LEFT JOIN dbo.ig_tax t      ON t.TAX_CODE = s.tax
    LEFT JOIN dbo.ig_hsncode h  ON RTRIM(h.code) = RTRIM(s.HSN)
    WHERE s.divcode = @DivCode
      AND (@Code IS NULL OR s.scrtyp = @Code)
    ORDER BY s.scrtyp;
END
GO

PRINT 'KSP_SpinRiseScrapSales_ScrapType_Update.sql';
GO
/*
    KSP_SpinRiseScrapSales_ScrapType_Update
    Scrap Sales > Setup > Scrap Type (legacy VB6 State.frm, ModuleMenu srtype, module 15).
    Table dbo.ig_scraptype - one set per division.

    Replaces the VB inline Modify:
      update ig_scraptype set hsn, scrdesc, uom, scrate, tax, from_yearmon, to_yearmon
      where divcode = '<division>' and scrtyp = '<id>'
    (the VB wrote the From Year-Month into to_yearmon as well; each column gets its own value here).
    Same rules as KSP_SpinRiseScrapSales_ScrapType_Add; the ID is locked.

    Test (changes a row):  EXEC KSP_SpinRiseScrapSales_ScrapType_Update @DivCode='01', @Code='S00001',
                               @Description='SCRAP - CARTON BOX', @Uom='NOS', @Rate=0, @TaxCode=NULL,
                               @FromYearMon=0, @ToYearMon=0, @Hsn='48191010', @UserId='KSL'

    Re-runnable: creates a stub only when the procedure is missing, then ALTERs it.

    Change 27-Nov-2026: blank From / To Year-Month is saved as blank (NULL), never 0; the Scrap Name is unique
    after ignoring spaces and hyphens; a newly chosen Tax ID must be active and effective today and a
    newly chosen HSN must be active.
*/
IF OBJECT_ID('dbo.KSP_SpinRiseScrapSales_ScrapType_Update', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_SpinRiseScrapSales_ScrapType_Update AS RETURN 0;');
GO

ALTER PROCEDURE dbo.KSP_SpinRiseScrapSales_ScrapType_Update
    @DivCode     VARCHAR(5),
    @Code        VARCHAR(10),
    @Description VARCHAR(100),
    @Uom         VARCHAR(10),
    @Rate        DECIMAL(13, 2) = 0,
    @TaxCode     VARCHAR(10)    = NULL,
    @FromYearMon INT            = NULL,
    @ToYearMon   INT            = NULL,
    @Hsn         VARCHAR(20),
    @UserId      VARCHAR(5)     = NULL
AS
BEGIN
    SET NOCOUNT ON;

    SET @DivCode     = LTRIM(RTRIM(ISNULL(@DivCode, '')));
    SET @Code        = UPPER(LTRIM(RTRIM(ISNULL(@Code, ''))));
    SET @Description = UPPER(LTRIM(RTRIM(ISNULL(@Description, ''))));
    SET @Uom         = UPPER(LTRIM(RTRIM(ISNULL(@Uom, ''))));
    SET @Rate        = ISNULL(@Rate, 0);
    SET @TaxCode     = NULLIF(NULLIF(UPPER(LTRIM(RTRIM(@TaxCode))), ''), '0');
    SET @FromYearMon = NULLIF(@FromYearMon, 0);
    SET @ToYearMon   = NULLIF(@ToYearMon, 0);
    SET @Hsn         = LTRIM(RTRIM(ISNULL(@Hsn, '')));

    IF NOT EXISTS (SELECT 1 FROM dbo.ig_scraptype WHERE divcode = @DivCode AND scrtyp = @Code)
    BEGIN RAISERROR('Scrap Type not found.', 16, 1); RETURN; END;

    IF @Description = ''           BEGIN RAISERROR('Scrap Name is required.', 16, 1); RETURN; END;
    IF LEN(@Description) > 50      BEGIN RAISERROR('Scrap Name cannot exceed 50 characters.', 16, 1); RETURN; END;
    IF @Uom = ''                   BEGIN RAISERROR('UOM is required.', 16, 1); RETURN; END;
    IF NOT EXISTS (SELECT 1 FROM dbo.IN_UNIT WHERE UNITCODE = @Uom)
                                   BEGIN RAISERROR('Invalid UOM.', 16, 1); RETURN; END;
    IF @Rate < 0                   BEGIN RAISERROR('Rate cannot be negative.', 16, 1); RETURN; END;
    -- What is stored now: an unchanged Tax ID, HSN or name is accepted as it is.
    DECLARE @OldTax VARCHAR(10), @OldHsn VARCHAR(20), @OldName VARCHAR(50);
    SELECT @OldTax = UPPER(RTRIM(ISNULL(tax, ''))), @OldHsn = RTRIM(ISNULL(HSN, '')), @OldName = scrdesc
    FROM dbo.ig_scraptype WHERE divcode = @DivCode AND scrtyp = @Code;

    IF @TaxCode IS NOT NULL AND @TaxCode <> @OldTax AND NOT EXISTS (SELECT 1 FROM dbo.ig_tax
                   WHERE TAX_CODE = @TaxCode AND ISNULL(TAXSTATUS, 'N') = 'Y'
                     AND (efffromdt IS NULL OR efffromdt < DATEADD(DAY, 1, CAST(CAST(GETDATE() AS DATE) AS DATETIME)))
                     AND (efftodate IS NULL OR efftodate >= CAST(CAST(GETDATE() AS DATE) AS DATETIME)))
                                   BEGIN RAISERROR('Invalid Tax ID. Only an active Tax ID effective today can be used.', 16, 1); RETURN; END;
    IF @FromYearMon IS NOT NULL AND (@FromYearMon NOT BETWEEN 190001 AND 299912 OR @FromYearMon % 100 NOT BETWEEN 1 AND 12)
                                   BEGIN RAISERROR('From Year-Month must be in YYYYMM format.', 16, 1); RETURN; END;
    IF @ToYearMon IS NOT NULL AND (@ToYearMon NOT BETWEEN 190001 AND 299912 OR @ToYearMon % 100 NOT BETWEEN 1 AND 12)
                                   BEGIN RAISERROR('To Year-Month must be in YYYYMM format.', 16, 1); RETURN; END;
    IF @ToYearMon < @FromYearMon
                                   BEGIN RAISERROR('To Year-Month cannot be before From Year-Month.', 16, 1); RETURN; END;
    IF @Hsn = ''                   BEGIN RAISERROR('HSN ID is required.', 16, 1); RETURN; END;
    IF LEN(@Hsn) NOT IN (6, 8)     BEGIN RAISERROR('HSN ID should be 6 or 8 digits.', 16, 1); RETURN; END;
    IF NOT EXISTS (SELECT 1 FROM dbo.ig_hsncode WHERE RTRIM(code) = @Hsn)
        BEGIN RAISERROR('Please check the HSN ID. The entered ID does not exist in the HSN Setup.', 16, 1); RETURN; END;
    IF @Hsn <> @OldHsn AND NOT EXISTS (SELECT 1 FROM dbo.ig_hsncode WHERE RTRIM(code) = @Hsn AND ISNULL(Active, 'N') = 'Y')
        BEGIN RAISERROR('The HSN ID is not active in the HSN Setup.', 16, 1); RETURN; END;

    -- Unique name, ignoring spaces and hyphens; checked when the name is changed.
    DECLARE @SameAs VARCHAR(10);
    IF REPLACE(REPLACE(UPPER(RTRIM(@Description)), ' ', ''), '-', '') <> REPLACE(REPLACE(UPPER(RTRIM(@OldName)), ' ', ''), '-', '')
        SELECT TOP 1 @SameAs = scrtyp FROM dbo.ig_scraptype
        WHERE divcode = @DivCode AND scrtyp <> @Code AND REPLACE(REPLACE(UPPER(RTRIM(scrdesc)), ' ', ''), '-', '') = REPLACE(REPLACE(UPPER(RTRIM(@Description)), ' ', ''), '-', '');
    IF @SameAs IS NOT NULL BEGIN RAISERROR('Scrap Name already exists as Scrap Type %s.', 16, 1, @SameAs); RETURN; END;

    UPDATE dbo.ig_scraptype
       SET scrdesc      = @Description,
           uom          = @Uom,
           scrate       = @Rate,
           tax          = ISNULL(@TaxCode, '0'),
           from_yearmon = @FromYearMon,
           to_yearmon   = @ToYearMon,
           HSN          = @Hsn
     WHERE divcode = @DivCode AND scrtyp = @Code;
END
GO

PRINT 'KSP_SpinRiseScrapSales_Tax_Delete.sql';
GO
/*
    KSP_SpinRiseScrapSales_Tax_Delete
    Scrap Sales > Setup > Tax (legacy VB6 Taxcode.frm, ModuleMenu mnutax, module 15).
    Table dbo.ig_tax - shared by every division (no division column).

    List / Add / Modify reuse Spinrise's Purchase Order Tax Master procedures as they are
    (ksp_PO_GetTaxMasterList, ksp_PO_AddTaxMaster, ksp_PO_UpdateTaxMaster) and the GL dropdown
    reuses ksp_PO_GetGLCodeLookup - same table, same fields, same rules.

    Delete needs one more thing than ksp_PO_DeleteTaxMaster: the Scrap Sales records that carry
    a Tax ID. This procedure refuses the delete while any of these use the Tax ID
        ig_scraptype.tax            (Scrap Type setup)
        ig_scraprate.Gst_ID         (Scrap Rate setup - only when the column exists)
        in_scraphead.TAXCODE, in_scraptail.TAX_CODE (Scrap invoices)
    and otherwise hands over to ksp_PO_DeleteTaxMaster, which checks the Purchase Order tables,
    deletes the row and writes the logpo_setup audit row.

    Returns one row: Status = DELETED / NOTFOUND / BLOCKED, Message for BLOCKED.

    Test (deletes a row):  EXEC KSP_SpinRiseScrapSales_Tax_Delete @Code = 'ZZ', @UserId = 'KSL', @DivCode = '01'

    Re-runnable: creates a stub only when the procedure is missing, then ALTERs it.

    Change 27-Nov-2026: refused when scrap sales invoices (ig_winvhd.Tax_Code) use the Tax.
*/
IF OBJECT_ID('dbo.KSP_SpinRiseScrapSales_Tax_Delete', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_SpinRiseScrapSales_Tax_Delete AS RETURN 0;');
GO

ALTER PROCEDURE dbo.KSP_SpinRiseScrapSales_Tax_Delete
    @Code     VARCHAR(3),
    @UserId   VARCHAR(50) = NULL,
    @UserName VARCHAR(50) = NULL,
    @DivCode  VARCHAR(2)  = NULL,
    @Ip       VARCHAR(50) = NULL,
    @Host     VARCHAR(50) = NULL
AS
BEGIN
    SET NOCOUNT ON;

    SET @Code = UPPER(LTRIM(RTRIM(ISNULL(@Code, ''))));

    DECLARE @Message VARCHAR(200) = NULL;
    DECLARE @GstIdUsed BIT = 0;

    IF NOT EXISTS (SELECT 1 FROM dbo.ig_tax WHERE TAX_CODE = @Code)
    BEGIN
        SELECT 'NOTFOUND' AS Status, CAST(NULL AS VARCHAR(200)) AS Message;
        RETURN;
    END;

    -- ig_scraprate.Gst_ID is missing on some databases (see Setup\Scrap Rate\00_ig_scraprate_Add_Gst_ID.sql).
    IF COL_LENGTH('dbo.ig_scraprate', 'Gst_ID') IS NOT NULL
        EXEC sp_executesql
            N'IF EXISTS (SELECT 1 FROM dbo.ig_scraprate WHERE RTRIM(Gst_ID) = @Code) SET @Used = 1;',
            N'@Code VARCHAR(3), @Used BIT OUTPUT',
            @Code = @Code, @Used = @GstIdUsed OUTPUT;

    IF EXISTS (SELECT 1 FROM dbo.ig_scraptype WHERE RTRIM(tax) = @Code)
        SET @Message = 'This Tax cannot be deleted because Scrap Type records use it.';
    ELSE IF @GstIdUsed = 1
        SET @Message = 'This Tax cannot be deleted because Scrap Rate records use it.';
    ELSE IF EXISTS (SELECT 1 FROM dbo.ig_winvhd WHERE RTRIM(Tax_Code) = @Code)
         OR EXISTS (SELECT 1 FROM dbo.in_scraphead WHERE RTRIM(TAXCODE) = @Code)
         OR EXISTS (SELECT 1 FROM dbo.in_scraptail WHERE RTRIM(TAX_CODE) = @Code)
        SET @Message = 'This Tax cannot be deleted because Scrap invoices use it.';

    IF @Message IS NOT NULL
    BEGIN
        SELECT 'BLOCKED' AS Status, @Message AS Message;
        RETURN;
    END;

    DECLARE @Result TABLE (Status VARCHAR(20));
    INSERT INTO @Result (Status)
    EXEC dbo.ksp_PO_DeleteTaxMaster
        @Code = @Code, @UserId = @UserId, @UserName = @UserName,
        @DivCode = @DivCode, @Ip = @Ip, @Host = @Host;

    SELECT TOP 1
        r.Status,
        CAST(CASE WHEN r.Status = 'BLOCKED'
                  THEN 'This Tax cannot be deleted because Purchase Order records use it.' END AS VARCHAR(200)) AS Message
    FROM @Result r;
END
GO

PRINT 'KSP_SpinRiseScrapSales_Tax_Lookup.sql';
GO
/*
    KSP_SpinRiseScrapSales_Tax_Lookup
    Scrap Sales > Setup - Tax dropdown used by Scrap Type and Scrap Rate.
    Table dbo.ig_tax - shared by every division (no division column).

    Replaces the VB lookups:
      Scrap Type (State.frm) : Ksldesc1.table = "ig_tax"            -> every tax  (@ActiveOnly = 0)
      Scrap Rate (srate.frm) : select TAX_CODE as GST_ID, DESCRIPTION, ST_PER as GST_PER
                               from ig_tax where taxstatus = 'Y' ORDER BY DESCRIPTION  (@ActiveOnly = 1)
    TaxPer is ST_PER: Scrap Rate copies it into GST % when a GST ID is chosen.

    Test:  EXEC KSP_SpinRiseScrapSales_Tax_Lookup @ActiveOnly = 1

    Re-runnable: creates a stub only when the procedure is missing, then ALTERs it.

    Change 27-Nov-2026: @ActiveOnly = 1 (dropdowns) returns only active taxes that are effective today.
*/
IF OBJECT_ID('dbo.KSP_SpinRiseScrapSales_Tax_Lookup', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_SpinRiseScrapSales_Tax_Lookup AS RETURN 0;');
GO

ALTER PROCEDURE dbo.KSP_SpinRiseScrapSales_Tax_Lookup
    @ActiveOnly BIT = 0
AS
BEGIN
    SET NOCOUNT ON;

    SELECT
        RTRIM(t.TAX_CODE)                AS Code,
        RTRIM(ISNULL(t.DESCRIPTION, '')) AS Name,
        ISNULL(t.ST_PER, 0)              AS TaxPer
    FROM dbo.ig_tax t
    WHERE ISNULL(@ActiveOnly, 0) = 0
       OR (ISNULL(t.TAXSTATUS, 'N') = 'Y'
           AND (t.efffromdt IS NULL OR t.efffromdt < DATEADD(DAY, 1, CAST(CAST(GETDATE() AS DATE) AS DATETIME)))
           AND (t.efftodate IS NULL OR t.efftodate >= CAST(CAST(GETDATE() AS DATE) AS DATETIME)))
    ORDER BY t.DESCRIPTION;
END
GO

PRINT 'KSP_SpinRiseScrapSales_Unit_Delete.sql';
GO
/*
    KSP_SpinRiseScrapSales_Unit_Delete
    Scrap Sales > Setup > Unit (legacy VB6 Unit.frm, ModuleMenu mnuUnit, module 15).
    Table dbo.ig_PackType - shared by every division (no division column).

    Replaces the VB inline Delete:  delete from ig_PackType where Pack_type = '<code>'
    VB relied on the database refusing the delete when the unit is referenced (foreign key,
    e.g. ig_ConvertHd). This procedure does the same: it catches the foreign-key error (547)
    and returns BLOCKED with Spinrise's wording "This Unit cannot be deleted because other records use it."

    Returns one row: Status = DELETED / NOTFOUND / BLOCKED, Message for BLOCKED.

    Test (deletes a row):  EXEC KSP_SpinRiseScrapSales_Unit_Delete @Code = 'Z'

    Re-runnable: creates a stub only when the procedure is missing, then ALTERs it.

    Change 27-Nov-2026: refused when products, sales orders, packing advices, packing entries or invoices use the Unit.
*/
IF OBJECT_ID('dbo.KSP_SpinRiseScrapSales_Unit_Delete', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_SpinRiseScrapSales_Unit_Delete AS RETURN 0;');
GO

ALTER PROCEDURE dbo.KSP_SpinRiseScrapSales_Unit_Delete
    @Code VARCHAR(5)
AS
BEGIN
    SET NOCOUNT ON;

    SET @Code = UPPER(LTRIM(RTRIM(ISNULL(@Code, ''))));

    IF NOT EXISTS (SELECT 1 FROM dbo.ig_PackType WHERE PACK_TYPE = @Code)
    BEGIN
        SELECT 'NOTFOUND' AS Status, CAST(NULL AS VARCHAR(200)) AS Message;
        RETURN;
    END;

    -- ig_PackType is shared by every division.
    IF EXISTS (SELECT 1 FROM dbo.ig_product WHERE PACK_TYPE = @Code)
       OR EXISTS (SELECT 1 FROM dbo.ig_bodt WHERE PACK_TYPE = @Code)
       OR EXISTS (SELECT 1 FROM dbo.IG_PackingAdvise WHERE pack_type = @Code)
       OR EXISTS (SELECT 1 FROM dbo.ig_packhd WHERE pack_type = @Code)
       OR EXISTS (SELECT 1 FROM dbo.ig_invdt WHERE Pack_Type = @Code)
    BEGIN
        SELECT 'BLOCKED' AS Status,
               CAST('This Unit cannot be deleted because other records use it.' AS VARCHAR(200)) AS Message;
        RETURN;
    END;

    BEGIN TRY
        DELETE FROM dbo.ig_PackType WHERE PACK_TYPE = @Code;
        SELECT 'DELETED' AS Status, CAST(NULL AS VARCHAR(200)) AS Message;
    END TRY
    BEGIN CATCH
        IF ERROR_NUMBER() = 547
            SELECT 'BLOCKED' AS Status,
                   CAST('This Unit cannot be deleted because other records use it.' AS VARCHAR(200)) AS Message;
        ELSE
            THROW;
    END CATCH;
END
GO

PRINT 'KSP_SpinRiseScrapSales_SalesDayBook.sql';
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

PRINT 'KSP_SpinRiseScrapSales_Report_SalesSummary.sql';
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
      AND (@Status = 'A' OR ISNULL(h.cancelled, 'N') = @Status);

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
