/*
    Reference copy of the stored procedure used by SpinRiseScrapSales.Infrastructure.Repositories.UserRepository.
    Create this on the SQL Server instance - it is not deployed automatically by the app.

    Same as KSP_SpinRiseInvy_UserName, but for the SCRAP SALES module (PP_MODULE.MODULENO = 15)
    instead of STORES INVENTORY (3). Returns the active user of the division for Scrap Sales.

    Test:  EXEC KSP_SpinRiseScrapSales_UserName '01', 'Kalsofte'

    Re-runnable: creates a stub only when the procedure is missing, then ALTERs it.
*/
IF OBJECT_ID('dbo.KSP_SpinRiseScrapSales_UserName', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_SpinRiseScrapSales_UserName AS RETURN 0;');
GO

ALTER PROCEDURE dbo.KSP_SpinRiseScrapSales_UserName
    @Divcode  varchar(5),
    @username varchar(50)
AS
BEGIN
    SET NOCOUNT ON;

    SELECT USER_NAME, ALEVEL, USER_ID
    FROM pp_passwd
    WHERE DIVCODE   = @Divcode
      AND USER_NAME = @username
      AND MODULE    = 15
      AND ACTIVEFLG = 'Y';
END
GO
