/*
    Scrap Sales > Transactions - columns the screens need that this database does not have yet.
    Only adds nullable columns; existing rows and the ERP 7.4 screens are not affected.
    (The newer ERP 7.4 Scrap Invoice / OutPass screens use the same column names.)
    Re-runnable. Run it before the other Transactions scripts.
*/
SET NOCOUNT ON;

IF COL_LENGTH('dbo.IG_WINVHD', 'Del_Code')      IS NULL ALTER TABLE dbo.IG_WINVHD ADD Del_Code VARCHAR(12) NULL;
IF COL_LENGTH('dbo.IG_WINVHD', 'TaxableValue')  IS NULL ALTER TABLE dbo.IG_WINVHD ADD TaxableValue DECIMAL(14, 2) NULL;
IF COL_LENGTH('dbo.IG_WINVHD', 'Invoice_No')    IS NULL ALTER TABLE dbo.IG_WINVHD ADD Invoice_No VARCHAR(30) NULL;

IF COL_LENGTH('dbo.IG_WINVDT', 'TaxableValue')  IS NULL ALTER TABLE dbo.IG_WINVDT ADD TaxableValue DECIMAL(14, 2) NULL;
IF COL_LENGTH('dbo.IG_WINVDT', 'GST_ID')        IS NULL ALTER TABLE dbo.IG_WINVDT ADD GST_ID VARCHAR(3) NULL;
-- The rate as entered, for a Tax Inclusive rate (RATE then holds the rate without tax).
IF COL_LENGTH('dbo.IG_WINVDT', 'Incl_Rate')     IS NULL ALTER TABLE dbo.IG_WINVDT ADD Incl_Rate DECIMAL(11, 3) NULL;

IF COL_LENGTH('dbo.ig_woutpasshd', 'Driver_Name') IS NULL ALTER TABLE dbo.ig_woutpasshd ADD Driver_Name VARCHAR(50) NULL;
IF COL_LENGTH('dbo.ig_woutpasshd', 'PhoneNo')     IS NULL ALTER TABLE dbo.ig_woutpasshd ADD PhoneNo VARCHAR(15) NULL;
IF COL_LENGTH('dbo.ig_woutpasshd', 'WbNetWt')     IS NULL ALTER TABLE dbo.ig_woutpasshd ADD WbNetWt DECIMAL(12, 3) NULL;
IF COL_LENGTH('dbo.ig_woutpasshd', 'WBWtDiff')    IS NULL ALTER TABLE dbo.ig_woutpasshd ADD WBWtDiff DECIMAL(12, 3) NULL;

-- House Keeping > Parameter: TCS % for a buyer without PAN (blank = 5).
IF COL_LENGTH('dbo.ig_wparam', 'TcsPer_NoPan')    IS NULL ALTER TABLE dbo.ig_wparam ADD TcsPer_NoPan DECIMAL(5, 2) NULL;

-- When the web application printed the invoice: a printed invoice is cancelled, never deleted.
IF COL_LENGTH('dbo.IG_WINVHD', 'Printed_On')      IS NULL ALTER TABLE dbo.IG_WINVHD ADD Printed_On DATETIME NULL;

-- House Keeping > Parameter (blank = No / No / 1 per cent).
IF COL_LENGTH('dbo.ig_wparam', 'OthersCharge_Add_Tax') IS NULL ALTER TABLE dbo.ig_wparam ADD OthersCharge_Add_Tax CHAR(1) NULL;
IF COL_LENGTH('dbo.ig_wparam', 'ScrapStockCheck')      IS NULL ALTER TABLE dbo.ig_wparam ADD ScrapStockCheck CHAR(1) NULL;
IF COL_LENGTH('dbo.ig_wparam', 'WbTolerancePer')       IS NULL ALTER TABLE dbo.ig_wparam ADD WbTolerancePer DECIMAL(5, 2) NULL;

-- OutPass Vehicle No: 15 characters, as on the invoice.
IF EXISTS (SELECT 1 FROM sys.columns c INNER JOIN sys.types t ON t.user_type_id = c.user_type_id
           WHERE c.object_id = OBJECT_ID('dbo.ig_woutpasshd') AND c.name = 'Vehicle_no' AND t.name = 'varchar'
             AND c.max_length BETWEEN 1 AND 14)
    ALTER TABLE dbo.ig_woutpasshd ALTER COLUMN Vehicle_no VARCHAR(15) NULL;
GO
PRINT 'Transaction columns are present.';
GO
