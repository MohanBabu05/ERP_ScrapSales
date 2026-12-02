/*
    00_ig_wparam_Add_Columns
    Scrap Sales > House Keeping > Parameter. The ERP 7.4 Parameter and Scrap Invoice screens read
    four columns that some databases (JAT) do not have yet:

        EInvoice_Btn        E-Invoice used (Y / N)
        EInvoice_URL        E-Invoice portal address
        PackCharge_Add_Tax  packing charges added for tax (Y / N)
        PackCharge_Add_Tcs  packing charges added for TCS (Y / N)

    Adds only the missing columns, empty (NULL). No existing data is changed. Re-runnable.
    Run before the Parameter procedures.
*/
IF COL_LENGTH('dbo.ig_wparam', 'EInvoice_Btn') IS NULL
    ALTER TABLE dbo.ig_wparam ADD EInvoice_Btn CHAR(1) NULL;
GO
IF COL_LENGTH('dbo.ig_wparam', 'EInvoice_URL') IS NULL
    ALTER TABLE dbo.ig_wparam ADD EInvoice_URL VARCHAR(100) NULL;
GO
IF COL_LENGTH('dbo.ig_wparam', 'PackCharge_Add_Tax') IS NULL
    ALTER TABLE dbo.ig_wparam ADD PackCharge_Add_Tax CHAR(1) NULL;
GO
IF COL_LENGTH('dbo.ig_wparam', 'PackCharge_Add_Tcs') IS NULL
    ALTER TABLE dbo.ig_wparam ADD PackCharge_Add_Tcs CHAR(1) NULL;
GO
