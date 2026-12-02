/*
    Reference copy of the stored procedure used by SpinRiseScrapSales.Infrastructure.Repositories.PasswordRepository.
    Create this on the SQL Server instance - it is not deployed automatically by the app.

    Same as KSP_SpinRiseInvy_Password, but for the SCRAP SALES module (PP_MODULE.MODULENO = 15)
    instead of STORES INVENTORY (3). Returns IsValid = 1 when the decrypted password matches.

    Re-runnable: creates a stub only when the procedure is missing, then ALTERs it.
*/
IF OBJECT_ID('dbo.KSP_SpinRiseScrapSales_Password', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_SpinRiseScrapSales_Password AS RETURN 0;');
GO

ALTER PROCEDURE dbo.KSP_SpinRiseScrapSales_Password
    @Divcode  varchar(5),
    @userID   varchar(50),
    @alevel   varchar(5),
    @password varchar(50)
AS
BEGIN
    SET NOCOUNT ON;

    SELECT
        CASE
            WHEN dbo.DecryptString(Password) = @password THEN 1
            ELSE 0
        END AS IsValid
    FROM pp_passwd
    WHERE DIVCODE   = @Divcode
      AND USER_ID   = @userID
      AND ALEVEL    = @alevel
      AND MODULE    = 15
      AND ACTIVEFLG = 'Y';
END
GO
