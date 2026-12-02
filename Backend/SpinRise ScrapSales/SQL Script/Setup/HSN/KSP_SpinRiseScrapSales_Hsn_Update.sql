/*
    KSP_SpinRiseScrapSales_Hsn_Update
    Scrap Sales > Setup > HSN (legacy VB6 HSN.frm, ModuleMenu mnu_hsn, module 15).
    Table dbo.ig_hsncode - shared by every division (no division column).

    Replaces the VB inline Modify: the grid's DESCRIPTION is saved (the code is the key and
    is locked), then
      insert into ig_setup_log_sales (..., Trans_Name 'HSN CODE', Trans_Mod 'MOD', ...)
    The Active flag is the Spinrise Setup screens' Active checkbox (Active / ActiveFlag 'Y' / 'N').

    Test (changes a row):  EXEC KSP_SpinRiseScrapSales_Hsn_Update @Code='99999999', @Description='TEST HSN 2',
                               @IsActive=1, @UserId='KSL', @DivCode='01'

    Re-runnable: creates a stub only when the procedure is missing, then ALTERs it.
*/
IF OBJECT_ID('dbo.KSP_SpinRiseScrapSales_Hsn_Update', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_SpinRiseScrapSales_Hsn_Update AS RETURN 0;');
GO

ALTER PROCEDURE dbo.KSP_SpinRiseScrapSales_Hsn_Update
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

    IF NOT EXISTS (SELECT 1 FROM dbo.ig_hsncode WHERE RTRIM(code) = @Code)
    BEGIN RAISERROR('HSN not found.', 16, 1); RETURN; END;

    IF @Description = ''           BEGIN RAISERROR('HSN Description is required.', 16, 1); RETURN; END;
    IF LEN(@Description) > 50      BEGIN RAISERROR('HSN Description cannot exceed 50 characters.', 16, 1); RETURN; END;

    BEGIN TRY
        BEGIN TRANSACTION;

        UPDATE dbo.ig_hsncode
           SET description = @Description,
               Active      = CASE WHEN @IsActive = 1 THEN 'Y' ELSE 'N' END,
               ActiveFlag  = CASE WHEN @IsActive = 1 THEN 'Y' ELSE 'N' END
         WHERE RTRIM(code) = @Code;

        INSERT INTO dbo.ig_setup_log_sales
            (Divcode, moduleNo, Trans_Module, Trans_Name, Trans_Mod, Trans_Host, Trans_IPADD,
             Trans_UserId, Trans_date, Code, Description)
        VALUES
            (@DivCode, 15, 'SCRAP SALES', 'HSN CODE', 'MOD', LEFT(@Host, 18), LEFT(@Ip, 18),
             LEFT(@UserId, 12), GETDATE(), @Code, @Description);

        COMMIT TRANSACTION;
    END TRY
    BEGIN CATCH
        IF @@TRANCOUNT > 0 ROLLBACK TRANSACTION;
        THROW;
    END CATCH;
END
GO
