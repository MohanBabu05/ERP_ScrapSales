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
