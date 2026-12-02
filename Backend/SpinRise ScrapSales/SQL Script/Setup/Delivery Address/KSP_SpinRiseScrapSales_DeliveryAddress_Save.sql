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

    Change 29-Nov-2026 (QA): GST Number and PAN are required only for a Registered customer. For an
    Unregistered customer they may stay blank (the address the database creates with the customer
    has none); a value that is entered is still checked.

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
    SET @GstinNo      = NULLIF(UPPER(LTRIM(RTRIM(@GstinNo))), '');
    SET @Pan          = NULLIF(UPPER(LTRIM(RTRIM(@Pan))), '');

    IF @IsNew = 0 AND NOT EXISTS (SELECT 1 FROM dbo.ig_deladd WHERE slcode = @SlCode AND delcode = @DelCode)
                                     BEGIN RAISERROR('Delivery Address not found.', 16, 1); RETURN; END;

    DECLARE @SlName VARCHAR(100), @Unregistered BIT;
    SELECT @SlName = RTRIM(slname),
           @Unregistered = CASE WHEN UPPER(ISNULL(supptype, 'R')) = 'U' THEN 1 ELSE 0 END
    FROM dbo.fa_slmas WHERE slcode = @SlCode;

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
    IF @GstinNo IS NULL AND @Unregistered = 0
                                     BEGIN RAISERROR('GST Number is required.', 16, 1); RETURN; END;
    IF LEN(@GstinNo) <> 15 OR @GstinNo NOT LIKE '[0-9][0-9][A-Z][A-Z][A-Z][A-Z][A-Z][0-9][0-9][0-9][0-9][A-Z][0-9A-Z][0-9A-Z][0-9A-Z]'
                                     BEGIN RAISERROR('GST Number should be 15 characters: 2 digits, 5 letters, 4 digits, 1 letter and 3 more.', 16, 1); RETURN; END;
    IF @Pan IS NULL AND @Unregistered = 0
                                     BEGIN RAISERROR('PAN is required.', 16, 1); RETURN; END;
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
