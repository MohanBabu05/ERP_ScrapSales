 
IF NOT EXISTS
(
    SELECT 1
    FROM sys.columns
    WHERE object_id = OBJECT_ID('ig_WPARAM')
      AND name = 'PackCharge_Add_Tax'
)
BEGIN
    ALTER TABLE ig_WPARAM ADD PackCharge_Add_Tax CHAR(1)
END


IF NOT EXISTS
(
    SELECT 1
    FROM sys.columns
    WHERE object_id = OBJECT_ID('ig_WPARAM')
      AND name = 'PackCharge_Add_Tcs'
)
BEGIN
    ALTER TABLE ig_WPARAM ADD PackCharge_Add_Tcs CHAR(1)
END
go

IF NOT EXISTS (SELECT 1 FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'ig_woutpasshd' AND COLUMN_NAME = 'Driver_Name')
    ALTER TABLE ig_woutpasshd ADD Driver_Name VARCHAR(35)
GO
IF NOT EXISTS (SELECT 1 FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'ig_woutpasshd' AND COLUMN_NAME = 'PhoneNo')
    ALTER TABLE ig_woutpasshd ADD PhoneNo VARCHAR(15)
GO
IF NOT EXISTS (SELECT 1 FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'ig_woutpasshd' AND COLUMN_NAME = 'WbNetWt')
    ALTER TABLE ig_woutpasshd ADD WbNetWt DECIMAL(12,3)
GO
IF NOT EXISTS (SELECT 1 FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'ig_woutpasshd' AND COLUMN_NAME = 'WBWtDiff')
    ALTER TABLE ig_woutpasshd ADD WBWtDiff DECIMAL(12,3)
GO

 IF NOT EXISTS
(
    SELECT 1
    FROM sys.columns
    WHERE object_id = OBJECT_ID('IG_WPARAM')
      AND name = 'EInvoice_Btn'
)
BEGIN
    ALTER TABLE IG_WPARAM ADD EInvoice_Btn CHAR(1)
END

 IF NOT EXISTS (SELECT 1 FROM sys.columns 
               WHERE object_id = OBJECT_ID('ig_winvhd') 
               AND name = 'Del_Code')
BEGIN
    ALTER TABLE ig_winvhd ADD Del_Code VARCHAR(10)
END

IF NOT EXISTS (SELECT 1 FROM sys.columns 
               WHERE object_id = OBJECT_ID('ig_winvhd') 
               AND name = 'TaxableValue')
BEGIN
    ALTER TABLE ig_winvhd ADD TaxableValue NUMERIC(12,3)
END

IF NOT EXISTS (SELECT 1 FROM sys.columns 
               WHERE object_id = OBJECT_ID('ig_winvdt') 
               AND name = 'GST_ID')
BEGIN
    ALTER TABLE ig_winvdt ADD GST_ID VARCHAR(10)
END

IF NOT EXISTS (SELECT 1 FROM sys.columns 
               WHERE object_id = OBJECT_ID('ig_winvdt') 
               AND name = 'TaxableValue')
BEGIN
    ALTER TABLE ig_winvdt ADD TaxableValue NUMERIC(12,3)
END
   	     