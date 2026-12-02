/*
    KSP_SpinRiseScrapSales_Hsn_Add
    Scrap Sales > Setup > HSN (legacy VB6 HSN.frm, ModuleMenu mnu_hsn, module 15).
    Table dbo.ig_hsncode - shared by every division (no division column).

    The list reuses Spinrise's ksp_invy_Setup_HsnCode_GetList (same table, returns Code /
    Description / IsActive). Add / Modify / Delete are Scrap Sales' own because the VB form's
    rules differ from the Inventory screen's:
      duplicate check : select CODE from ig_HSNCODE where CODE = '<code>' -> "HSN Code cannot be repeated"
      length          : "HSN Code Should be 6 or 8 digits!"
      description     : required, at most 50 characters
      audit           : insert into ig_setup_log_sales (..., Trans_Name 'HSN CODE', Trans_Mod 'ADD', ...)
    Messages follow Spinrise's Setup wording, with "ID" for "Code".

    Test (writes a row):  EXEC KSP_SpinRiseScrapSales_Hsn_Add @Code='99999999', @Description='TEST HSN',
                              @IsActive=1, @UserId='KSL', @DivCode='01'

    Re-runnable: creates a stub only when the procedure is missing, then ALTERs it.
*/
IF OBJECT_ID('dbo.KSP_SpinRiseScrapSales_Hsn_Add', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_SpinRiseScrapSales_Hsn_Add AS RETURN 0;');
GO

ALTER PROCEDURE dbo.KSP_SpinRiseScrapSales_Hsn_Add
    @Code        VARCHAR(20),
    @Description VARCHAR(100),
    @IsActive    BIT = 1,
    @UserId      VARCHAR(50) = NULL,
    @DivCode     VARCHAR(5)  = NULL,
    @Ip          VARCHAR(50) = NULL,
    @Host        VARCHAR(50) = NULL
AS
BEGIN
    SET NOCOUNT ON;

    SET @Code        = UPPER(LTRIM(RTRIM(ISNULL(@Code, ''))));
    SET @Description = UPPER(LTRIM(RTRIM(ISNULL(@Description, ''))));
    SET @IsActive    = ISNULL(@IsActive, 1);

    IF @Code = ''                                  BEGIN RAISERROR('HSN ID is required.', 16, 1); RETURN; END;
    IF LEN(@Code) NOT IN (6, 8) OR @Code LIKE '%[^0-9]%'
                                                   BEGIN RAISERROR('HSN ID should be 6 or 8 digits.', 16, 1); RETURN; END;
    IF @Description = ''                           BEGIN RAISERROR('HSN Description is required.', 16, 1); RETURN; END;
    IF LEN(@Description) > 50                      BEGIN RAISERROR('HSN Description cannot exceed 50 characters.', 16, 1); RETURN; END;

    IF EXISTS (SELECT 1 FROM dbo.ig_hsncode WHERE RTRIM(code) = @Code)
    BEGIN RAISERROR('HSN ID already exists.', 16, 1); RETURN; END;

    BEGIN TRY
        BEGIN TRANSACTION;

        INSERT INTO dbo.ig_hsncode (code, description, Active, ActiveFlag, user_id, entdate)
        VALUES (@Code, @Description,
                CASE WHEN @IsActive = 1 THEN 'Y' ELSE 'N' END,
                CASE WHEN @IsActive = 1 THEN 'Y' ELSE 'N' END,
                @UserId, GETDATE());

        INSERT INTO dbo.ig_setup_log_sales
            (Divcode, moduleNo, Trans_Module, Trans_Name, Trans_Mod, Trans_Host, Trans_IPADD,
             Trans_UserId, Trans_date, Code, Description)
        VALUES
            (@DivCode, 15, 'SCRAP SALES', 'HSN CODE', 'ADD', LEFT(@Host, 18), LEFT(@Ip, 18),
             LEFT(@UserId, 12), GETDATE(), @Code, @Description);

        COMMIT TRANSACTION;
    END TRY
    BEGIN CATCH
        IF @@TRANCOUNT > 0 ROLLBACK TRANSACTION;
        THROW;
    END CATCH;
END
GO
