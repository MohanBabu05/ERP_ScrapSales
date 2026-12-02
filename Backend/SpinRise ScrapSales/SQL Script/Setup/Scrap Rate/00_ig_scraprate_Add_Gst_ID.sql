/*
    00_ig_scraprate_Add_Gst_ID  -  run this BEFORE the other Scrap Rate scripts.
    Scrap Sales > Setup > Scrap Rate (legacy VB6 srate.frm, ModuleMenu srrate, module 15).

    The VB form saves the chosen GST tax in IG_SCRAPRATE.Gst_ID
    (insert into IG_SCRAPRATE(..., Gst_ID) values (..., '<TAX_CODE>')), but this database's
    ig_scraprate has no Gst_ID column (checked on JAT, 26-Nov-2026), so the VB save fails here too.
    This adds the column the VB expects - VARCHAR(3), the width of ig_tax.TAX_CODE, NULL allowed
    so existing rows are untouched. It does nothing when the column already exists.
*/
IF COL_LENGTH('dbo.ig_scraprate', 'Gst_ID') IS NULL
    ALTER TABLE dbo.ig_scraprate ADD Gst_ID VARCHAR(3) NULL;
GO
