/*
    KSP_SpinRiseScrapSales_Unit_Update
    Scrap Sales > Setup > Unit (legacy VB6 Unit.frm, ModuleMenu mnuUnit, module 15).
    Table dbo.ig_PackType - shared by every division (no division column).

    Replaces the VB inline Modify logic: the unit is picked from the list, the code is locked,
    only Description changes; user_id and entdate (today's date) are refreshed on save.
    Description is required, stored upper-case, at most 25 characters.

    Test (writes a row):  EXEC KSP_SpinRiseScrapSales_Unit_Update @Code = 'Z', @Description = 'TEST UNIT 2', @UserId = 'KSL'

    Re-runnable: creates a stub only when the procedure is missing, then ALTERs it.
*/
IF OBJECT_ID('dbo.KSP_SpinRiseScrapSales_Unit_Update', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_SpinRiseScrapSales_Unit_Update AS RETURN 0;');
GO

ALTER PROCEDURE dbo.KSP_SpinRiseScrapSales_Unit_Update
    @Code        VARCHAR(5),
    @Description VARCHAR(50),
    @UserId      VARCHAR(5) = NULL
AS
BEGIN
    SET NOCOUNT ON;

    SET @Code        = UPPER(LTRIM(RTRIM(ISNULL(@Code, ''))));
    SET @Description = UPPER(LTRIM(RTRIM(ISNULL(@Description, ''))));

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

    IF NOT EXISTS (SELECT 1 FROM dbo.ig_PackType WHERE PACK_TYPE = @Code)
    BEGIN
        RAISERROR('Unit not found.', 16, 1);
        RETURN;
    END;

    UPDATE dbo.ig_PackType
    SET DESCRIPTION = @Description,
        USER_ID     = @UserId,
        ENTDATE     = CAST(GETDATE() AS DATE)
    WHERE PACK_TYPE = @Code;
END
GO
