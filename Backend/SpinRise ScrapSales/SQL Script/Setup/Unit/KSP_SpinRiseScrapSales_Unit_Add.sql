/*
    KSP_SpinRiseScrapSales_Unit_Add
    Scrap Sales > Setup > Unit (legacy VB6 Unit.frm, ModuleMenu mnuUnit, module 15).
    Table dbo.ig_PackType - shared by every division (no division column).

    Replaces the VB inline Add logic:
      duplicate check : select Pack_Type from ig_PackType where Pack_Type = '<code>'  -> "Unit ID already exists."
      save            : recordset AddNew of Pack_Type, Description, user_id, entdate (entdate = today's date)
    Rules kept from VB: code and description are required and stored upper-case;
    code is 1 character (PACK_TYPE CHAR(1)), description at most 25 (DESCRIPTION VARCHAR(25)).
    Messages follow Spinrise's Stores Inventory Setup > Unit wording; the screen shows them as-is.

    Test (writes a row):  EXEC KSP_SpinRiseScrapSales_Unit_Add @Code = 'Z', @Description = 'TEST UNIT', @UserId = 'KSL'

    Re-runnable: creates a stub only when the procedure is missing, then ALTERs it.
*/
IF OBJECT_ID('dbo.KSP_SpinRiseScrapSales_Unit_Add', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_SpinRiseScrapSales_Unit_Add AS RETURN 0;');
GO

ALTER PROCEDURE dbo.KSP_SpinRiseScrapSales_Unit_Add
    @Code        VARCHAR(5),
    @Description VARCHAR(50),
    @UserId      VARCHAR(5) = NULL
AS
BEGIN
    SET NOCOUNT ON;

    SET @Code        = UPPER(LTRIM(RTRIM(ISNULL(@Code, ''))));
    SET @Description = UPPER(LTRIM(RTRIM(ISNULL(@Description, ''))));

    IF @Code = ''
    BEGIN
        RAISERROR('Unit ID is required.', 16, 1);
        RETURN;
    END;

    IF LEN(@Code) > 1
    BEGIN
        RAISERROR('Unit ID cannot exceed 1 character.', 16, 1);
        RETURN;
    END;

    IF @Description = ''
    BEGIN
        RAISERROR('Unit Name is required.', 16, 1);
        RETURN;
    END;

    IF LEN(@Description) > 25
    BEGIN
        RAISERROR('Unit Name cannot exceed 25 characters.', 16, 1);
        RETURN;
    END;

    IF EXISTS (SELECT 1 FROM dbo.ig_PackType WHERE PACK_TYPE = @Code)
    BEGIN
        RAISERROR('Unit ID already exists.', 16, 1);
        RETURN;
    END;

    INSERT INTO dbo.ig_PackType (PACK_TYPE, DESCRIPTION, USER_ID, ENTDATE)
    VALUES (@Code, @Description, @UserId, CAST(GETDATE() AS DATE));
END
GO
