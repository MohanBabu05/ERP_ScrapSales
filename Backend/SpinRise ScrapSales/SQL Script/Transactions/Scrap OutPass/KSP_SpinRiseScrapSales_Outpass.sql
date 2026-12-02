/*
    Scrap Sales > Transactions > Scrap OutPass (ERP 7.4 frmOutpass.frm, ModuleMenu mnuoutpass).
    Tables dbo.ig_woutpasshd / ig_woutpassdt.

      KSP_SpinRiseScrapSales_Outpass_Setup      1 areas   2 carriers   3 weighbridge tolerance %
      KSP_SpinRiseScrapSales_Outpass_Invoices   1 invoices of a date that can go on the OutPass
                                                2 their quantities per scrap type
      KSP_SpinRiseScrapSales_Outpass_GetList    OutPasses of a period
      KSP_SpinRiseScrapSales_Outpass_Get        1 header   2 lines
      KSP_SpinRiseScrapSales_Outpass_Save       add or modify
      KSP_SpinRiseScrapSales_Outpass_Delete

    Rules (ERP 7.4)
      The user picks the Invoice Date and its invoices; the lines are the invoices' quantities per
      scrap type and are not edited. Cancelled invoices and invoices already on another OutPass are
      not offered. Carrier and Area are required. OutPass No = last number of the financial year + 1
      (shared with the other OutPass registers when ig_param.outpassDoc_Flg is 'Y'). The OutPass
      date is the processing date and is kept on modify.
      Quantities of different units are never added: the list shows them per unit; total_kgs holds the
      KGS lines only, and the weighbridge difference is taken against it.

    Invoices (@Invoices):  <Invoices><I Type="SS" No="25000051"/>...</Invoices>

    Tests (read-only):
        EXEC dbo.KSP_SpinRiseScrapSales_Outpass_Invoices '01', '2026-02-23'
        EXEC dbo.KSP_SpinRiseScrapSales_Outpass_GetList '01', '2025-04-01', '2026-03-31'

    QA, 30-Nov-2026: invoices are shown by their printed serial; Vehicle No up to 15 characters; the
    weighbridge difference is warned (never refused) beyond Parameter "Weighbridge Tolerance %" (1 when blank).

    Re-runnable. Needs 00_Transaction_Add_Columns and KSFN_SpinRiseScrapSales_PrintedSerial.
*/
SET ANSI_NULLS ON;
SET QUOTED_IDENTIFIER ON;
GO
IF OBJECT_ID('dbo.KSP_SpinRiseScrapSales_Outpass_Setup', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_SpinRiseScrapSales_Outpass_Setup AS RETURN 0;');
GO

ALTER PROCEDURE dbo.KSP_SpinRiseScrapSales_Outpass_Setup
    @DivCode VARCHAR(2) = NULL
AS
BEGIN
    SET NOCOUNT ON;

    SELECT RTRIM(AREA_CODE) AS Code, RTRIM(ISNULL([NAME], '')) AS [Name]
    FROM dbo.ig_area WHERE ISNULL(active, 'Y') <> 'N' ORDER BY [NAME], AREA_CODE;

    SELECT RTRIM(CARRIER_CODE) AS Code, RTRIM(ISNULL([NAME], '')) AS [Name]
    FROM dbo.ig_carrier ORDER BY [NAME], CARRIER_CODE;

    SELECT ISNULL((SELECT TOP 1 WbTolerancePer FROM dbo.ig_wparam WHERE divcode = @DivCode), 1) AS WbTolerancePer;
END
GO

IF OBJECT_ID('dbo.KSP_SpinRiseScrapSales_Outpass_Invoices', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_SpinRiseScrapSales_Outpass_Invoices AS RETURN 0;');
GO

ALTER PROCEDURE dbo.KSP_SpinRiseScrapSales_Outpass_Invoices
    @DivCode VARCHAR(2),
    @InvDate DATE,
    @DocNo   VARCHAR(8) = NULL,      -- Modify: this OutPass's own invoices are offered too
    @DocDate DATE       = NULL
AS
BEGIN
    SET NOCOUNT ON;

    SELECT h.INV_TYPE, h.INVONO, h.INVDT, h.PARTY_CODE, h.PARTY_NAME, h.DESPATCH_TO, h.CARR_CODE, h.VEHICLENO, h.DIVCODE
    INTO #inv
    FROM dbo.IG_WINVHD h
    WHERE h.DIVCODE = @DivCode AND h.INVDT >= @InvDate AND h.INVDT < DATEADD(DAY, 1, @InvDate)
      AND ISNULL(h.cancelled, 'N') <> 'Y'
      AND EXISTS (SELECT 1 FROM dbo.MasterLen m
                  WHERE CHARINDEX(',' + LEFT(h.PARTY_CODE, 2) + ',', ',' + REPLACE(ISNULL(m.PTYPE_SCRAP, ''), ' ', '') + ',') > 0)
      AND NOT EXISTS (SELECT 1 FROM dbo.ig_woutpassdt o
                      WHERE o.divcode = h.DIVCODE AND o.inv_tye = h.INV_TYPE AND o.inv_no = h.INVONO
                        AND NOT (o.doc_no = ISNULL(@DocNo, '') AND o.doc_date = ISNULL(@DocDate, '19000101')));

    SELECT RTRIM(i.INV_TYPE) AS InvType, RTRIM(i.INVONO) AS InvNo,
           dbo.KSFN_SpinRiseScrapSales_PrintedSerial(i.INV_TYPE, i.INVONO, i.INVDT) AS PrintedNo,
           RTRIM(COALESCE(f.slname, i.PARTY_NAME, '')) AS PartyName,
           RTRIM(ISNULL(i.DESPATCH_TO, '')) AS AreaCode, RTRIM(ISNULL(i.CARR_CODE, '')) AS CarrierCode,
           RTRIM(ISNULL(i.VEHICLENO, '')) AS VehicleNo
    FROM #inv i
    LEFT JOIN dbo.FA_SLMAS f ON f.slcode = i.PARTY_CODE
    ORDER BY i.INVONO, i.INV_TYPE;

    SELECT RTRIM(d.INV_TYPE) AS InvType, RTRIM(d.INVONO) AS InvNo, RTRIM(d.PROD_CODE) AS ScrapCode,
           RTRIM(COALESCE(MAX(s.scrdesc), MAX(d.PROD_DESC), '')) AS ScrapName,
           RTRIM(ISNULL(MAX(s.uom), '')) AS Uom, SUM(ISNULL(d.QTY, 0)) AS Qty
    FROM #inv i
    INNER JOIN dbo.IG_WINVDT d ON d.DIVCODE = i.DIVCODE AND d.INV_TYPE = i.INV_TYPE AND d.INVONO = i.INVONO
    LEFT JOIN dbo.ig_scraptype s ON s.divcode = d.DIVCODE AND s.scrtyp = d.PROD_CODE
    GROUP BY d.INV_TYPE, d.INVONO, d.PROD_CODE
    ORDER BY d.INVONO, d.INV_TYPE, d.PROD_CODE;
END
GO

IF OBJECT_ID('dbo.KSP_SpinRiseScrapSales_Outpass_GetList', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_SpinRiseScrapSales_Outpass_GetList AS RETURN 0;');
GO

ALTER PROCEDURE dbo.KSP_SpinRiseScrapSales_Outpass_GetList
    @DivCode  VARCHAR(2),
    @FromDate DATE,
    @ToDate   DATE
AS
BEGIN
    SET NOCOUNT ON;

    SELECT RTRIM(h.doc_no) AS DocNo, h.doc_date AS DocDate, h.inv_date AS InvDate,
           RTRIM(ISNULL(h.dest_place, '')) AS Destination, RTRIM(ISNULL(h.Vehicle_no, '')) AS VehicleNo,
           RTRIM(ISNULL(c.[NAME], h.carrier_code)) AS CarrierName,
           STUFF((SELECT ', ' + CAST(SUM(ISNULL(q.Kgs, 0)) AS VARCHAR(30)) + ' ' + UPPER(RTRIM(ISNULL(q.UOM, '')))
                  FROM dbo.ig_woutpassdt q
                  WHERE q.divcode = h.divcode AND q.doc_no = h.doc_no AND q.doc_date = h.doc_date
                  GROUP BY UPPER(RTRIM(ISNULL(q.UOM, ''))) ORDER BY UPPER(RTRIM(ISNULL(q.UOM, '')))
                  FOR XML PATH('')), 1, 2, '') AS Quantity,
           STUFF((SELECT DISTINCT ', ' + ISNULL(dbo.KSFN_SpinRiseScrapSales_PrintedSerial(d.inv_tye, d.inv_no, n.INVDT),
                                                RTRIM(d.inv_tye) + ' ' + RTRIM(d.inv_no))
                  FROM dbo.ig_woutpassdt d
                  OUTER APPLY (SELECT TOP 1 v.INVDT FROM dbo.IG_WINVHD v
                               WHERE v.DIVCODE = d.divcode AND v.INV_TYPE = d.inv_tye AND v.INVONO = d.inv_no
                               ORDER BY CASE WHEN v.INVDT >= h.inv_date AND v.INVDT < DATEADD(DAY, 1, h.inv_date) THEN 0 ELSE 1 END, v.INVDT DESC) n
                  WHERE d.divcode = h.divcode AND d.doc_no = h.doc_no AND d.doc_date = h.doc_date
                  FOR XML PATH('')), 1, 2, '') AS Invoices
    FROM dbo.ig_woutpasshd h
    LEFT JOIN dbo.ig_carrier c ON c.CARRIER_CODE = h.carrier_code
    WHERE h.divcode = @DivCode AND h.doc_date >= @FromDate AND h.doc_date < DATEADD(DAY, 1, @ToDate)
    ORDER BY h.doc_date DESC, TRY_CAST(h.doc_no AS INT) DESC;
END
GO

IF OBJECT_ID('dbo.KSP_SpinRiseScrapSales_Outpass_Get', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_SpinRiseScrapSales_Outpass_Get AS RETURN 0;');
GO

ALTER PROCEDURE dbo.KSP_SpinRiseScrapSales_Outpass_Get
    @DivCode VARCHAR(2),
    @DocNo   VARCHAR(8),
    @DocDate DATE
AS
BEGIN
    SET NOCOUNT ON;

    SELECT RTRIM(doc_no) AS DocNo, doc_date AS DocDate, inv_date AS InvDate, RTRIM(ISNULL(AREA_CODE, '')) AS AreaCode,
           RTRIM(ISNULL(dest_place, '')) AS Destination, RTRIM(ISNULL(carrier_code, '')) AS CarrierCode,
           RTRIM(ISNULL(Vehicle_no, '')) AS VehicleNo, ISNULL(CONVERT(VARCHAR(5), del_date, 108), '') AS RemovalTime,
           RTRIM(ISNULL(Driver_Name, '')) AS DriverName, RTRIM(ISNULL(PhoneNo, '')) AS PhoneNo,
           WbNetWt
    FROM dbo.ig_woutpasshd
    WHERE divcode = @DivCode AND doc_no = @DocNo AND doc_date = @DocDate;

    SELECT TRY_CAST(d.Sno AS INT) AS Sno, RTRIM(ISNULL(d.inv_tye, '')) AS InvType, RTRIM(ISNULL(d.inv_no, '')) AS InvNo,
           ISNULL(dbo.KSFN_SpinRiseScrapSales_PrintedSerial(d.inv_tye, d.inv_no, n.INVDT), '') AS PrintedNo,
           ISNULL((SELECT TOP 1 RTRIM(f.slname) FROM dbo.IG_WINVHD v INNER JOIN dbo.FA_SLMAS f ON f.slcode = v.PARTY_CODE
                   WHERE v.DIVCODE = d.divcode AND v.INV_TYPE = d.inv_tye AND v.INVONO = d.inv_no), '') AS PartyName,
           RTRIM(ISNULL(d.product_code, '')) AS ScrapCode, RTRIM(ISNULL(s.scrdesc, '')) AS ScrapName,
           RTRIM(ISNULL(d.UOM, '')) AS Uom, ISNULL(d.Kgs, 0) AS Qty
    FROM dbo.ig_woutpassdt d
    INNER JOIN dbo.ig_woutpasshd h ON h.divcode = d.divcode AND h.doc_no = d.doc_no AND h.doc_date = d.doc_date
    OUTER APPLY (SELECT TOP 1 v.INVDT FROM dbo.IG_WINVHD v
                 WHERE v.DIVCODE = d.divcode AND v.INV_TYPE = d.inv_tye AND v.INVONO = d.inv_no
                 ORDER BY CASE WHEN v.INVDT >= h.inv_date AND v.INVDT < DATEADD(DAY, 1, h.inv_date) THEN 0 ELSE 1 END, v.INVDT DESC) n
    LEFT JOIN dbo.ig_scraptype s ON s.divcode = d.divcode AND s.scrtyp = d.product_code
    WHERE d.divcode = @DivCode AND d.doc_no = @DocNo AND d.doc_date = @DocDate
    ORDER BY TRY_CAST(d.Sno AS INT), d.Sno;
END
GO

IF OBJECT_ID('dbo.KSP_SpinRiseScrapSales_Outpass_Save', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_SpinRiseScrapSales_Outpass_Save AS RETURN 0;');
GO

ALTER PROCEDURE dbo.KSP_SpinRiseScrapSales_Outpass_Save
    @IsNew       BIT,
    @DivCode     VARCHAR(2),
    @DocNo       VARCHAR(8)     = NULL,    -- Modify
    @DocDate     DATE,
    @InvDate     DATE           = NULL,
    @AreaCode    VARCHAR(10)    = NULL,
    @CarrierCode VARCHAR(10)    = NULL,
    @VehicleNo   VARCHAR(100)   = NULL,
    @RemovalTime VARCHAR(10)    = NULL,    -- HH:mm
    @DriverName  VARCHAR(100)   = NULL,
    @PhoneNo     VARCHAR(50)    = NULL,
    @WbNetWt     DECIMAL(14, 3) = NULL,
    @Invoices    XML            = NULL,
    @UserId      VARCHAR(5)     = NULL
AS
BEGIN
    SET NOCOUNT ON;
    SET XACT_ABORT ON;

    SET @DocNo       = LTRIM(RTRIM(ISNULL(@DocNo, '')));
    SET @AreaCode    = UPPER(LTRIM(RTRIM(ISNULL(@AreaCode, ''))));
    SET @CarrierCode = UPPER(LTRIM(RTRIM(ISNULL(@CarrierCode, ''))));
    SET @VehicleNo   = NULLIF(UPPER(LTRIM(RTRIM(@VehicleNo))), '');
    SET @RemovalTime = NULLIF(LTRIM(RTRIM(@RemovalTime)), '');
    SET @DriverName  = NULLIF(UPPER(LTRIM(RTRIM(@DriverName))), '');
    SET @PhoneNo     = NULLIF(LTRIM(RTRIM(@PhoneNo)), '');

    DECLARE @Msg NVARCHAR(500);

    BEGIN TRY
        BEGIN TRANSACTION;

        -- The same lock as the invoice save: an invoice cannot be changed while it goes on an OutPass.
        DECLARE @Lock INT, @Resource NVARCHAR(100) = N'SCRAPSALES_INVOICE_' + @DivCode;
        EXEC @Lock = sp_getapplock @Resource = @Resource, @LockMode = 'Exclusive', @LockOwner = 'Transaction', @LockTimeout = 20000;
        IF @Lock < 0 RAISERROR('Another user is saving now. Please try again.', 16, 1);

        IF @IsNew = 0 AND NOT EXISTS (SELECT 1 FROM dbo.ig_woutpasshd WHERE divcode = @DivCode AND doc_no = @DocNo AND doc_date = @DocDate)
            RAISERROR('OutPass not found.', 16, 1);
        IF @DocDate IS NULL      RAISERROR('OutPass Date is required.', 16, 1);
        IF @IsNew = 1 AND @DocDate > CAST(GETDATE() AS DATE) RAISERROR('OutPass Date cannot be later than today.', 16, 1);
        IF @InvDate IS NULL      RAISERROR('Invoice Date is required.', 16, 1);
        IF @InvDate > @DocDate   RAISERROR('Invoice Date cannot be after the OutPass Date.', 16, 1);
        IF @AreaCode = ''        RAISERROR('Area is required.', 16, 1);
        DECLARE @AreaName VARCHAR(35) = (SELECT TOP 1 LEFT(RTRIM([NAME]), 35) FROM dbo.ig_area WHERE AREA_CODE = @AreaCode);
        IF @AreaName IS NULL     RAISERROR('Invalid Area.', 16, 1);
        IF @CarrierCode = ''     RAISERROR('Carrier is required.', 16, 1);
        IF NOT EXISTS (SELECT 1 FROM dbo.ig_carrier WHERE CARRIER_CODE = @CarrierCode) RAISERROR('Invalid Carrier.', 16, 1);
        IF LEN(ISNULL(@VehicleNo, '')) > 15  RAISERROR('Vehicle No cannot exceed 15 characters.', 16, 1);
        IF LEN(ISNULL(@DriverName, '')) > 50 RAISERROR('Driver Name cannot exceed 50 characters.', 16, 1);
        IF LEN(ISNULL(@PhoneNo, '')) > 15 OR @PhoneNo LIKE '%[^0-9 +()/,-]%' RAISERROR('Please enter a valid Phone No.', 16, 1);
        IF @RemovalTime IS NOT NULL AND (@RemovalTime NOT LIKE '[0-2][0-9]:[0-5][0-9]' OR LEFT(@RemovalTime, 2) > '23')
            RAISERROR('Removal Time must be HH:mm.', 16, 1);
        IF @WbNetWt < 0 OR @WbNetWt > 999999.999 RAISERROR('Invalid Weighbridge Net Weight.', 16, 1);

        CREATE TABLE #pick (InvType VARCHAR(5) COLLATE DATABASE_DEFAULT, InvNo VARCHAR(8) COLLATE DATABASE_DEFAULT);
        INSERT INTO #pick (InvType, InvNo)
        SELECT DISTINCT UPPER(LTRIM(RTRIM(n.value('@Type', 'VARCHAR(5)')))), LTRIM(RTRIM(n.value('@No', 'VARCHAR(8)')))
        FROM @Invoices.nodes('/Invoices/I') AS t(n);
        IF NOT EXISTS (SELECT 1 FROM #pick) RAISERROR('Select at least one invoice.', 16, 1);

        DECLARE @Bad VARCHAR(20);
        SELECT TOP 1 @Bad = p.InvType + ' ' + p.InvNo FROM #pick p
        WHERE NOT EXISTS (SELECT 1 FROM dbo.IG_WINVHD h
                          WHERE h.DIVCODE = @DivCode AND h.INV_TYPE = p.InvType AND h.INVONO = p.InvNo
                            AND h.INVDT >= @InvDate AND h.INVDT < DATEADD(DAY, 1, @InvDate) AND ISNULL(h.cancelled, 'N') <> 'Y'
                            AND EXISTS (SELECT 1 FROM dbo.MasterLen m
                                        WHERE CHARINDEX(',' + LEFT(h.PARTY_CODE, 2) + ',', ',' + REPLACE(ISNULL(m.PTYPE_SCRAP, ''), ' ', '') + ',') > 0));
        IF @Bad IS NOT NULL
        BEGIN SET @Msg = CONCAT('Invoice ', @Bad, ' is not an open invoice of the selected Invoice Date.'); RAISERROR(@Msg, 16, 1); END;

        DECLARE @OtherNo VARCHAR(8);
        SELECT TOP 1 @Bad = p.InvType + ' ' + p.InvNo, @OtherNo = o.doc_no
        FROM #pick p
        INNER JOIN dbo.ig_woutpassdt o ON o.divcode = @DivCode AND o.inv_tye = p.InvType AND o.inv_no = p.InvNo
        WHERE NOT (@IsNew = 0 AND o.doc_no = @DocNo AND o.doc_date = @DocDate);
        IF @Bad IS NOT NULL
        BEGIN SET @Msg = CONCAT('Invoice ', @Bad, ' is already on OutPass ', RTRIM(@OtherNo), '.'); RAISERROR(@Msg, 16, 1); END;

        SELECT IDENTITY(INT, 1, 1) AS Sno, d.INV_TYPE AS InvType, d.INVONO AS InvNo, d.PROD_CODE AS ScrapCode,
               ISNULL(MAX(s.uom), '') AS Uom, SUM(ISNULL(d.QTY, 0)) AS Qty
        INTO #line
        FROM #pick p
        INNER JOIN dbo.IG_WINVDT d ON d.DIVCODE = @DivCode AND d.INV_TYPE = p.InvType AND d.INVONO = p.InvNo
        LEFT JOIN dbo.ig_scraptype s ON s.divcode = d.DIVCODE AND s.scrtyp = d.PROD_CODE
        GROUP BY d.INV_TYPE, d.INVONO, d.PROD_CODE
        ORDER BY d.INVONO, d.INV_TYPE, d.PROD_CODE;

        DECLARE @Lines INT = (SELECT COUNT(*) FROM #line),
                @Total DECIMAL(19, 3) = (SELECT ISNULL(SUM(Qty), 0) FROM #line WHERE UPPER(RTRIM(Uom)) IN ('KGS', 'KG'));
        IF @Lines = 0            RAISERROR('The selected invoices have no lines.', 16, 1);
        IF @Lines > 999          RAISERROR('An OutPass can have 999 lines at most.', 16, 1);
        IF @Total > 999999.999 OR EXISTS (SELECT 1 FROM #line WHERE Qty > 999999.999)
                                 RAISERROR('The quantity is too large for one OutPass.', 16, 1);

        IF @IsNew = 1
        BEGIN
            DECLARE @From DATE, @To DATE, @Next BIGINT;
            SELECT TOP 1 @From = START_DATE, @To = END_DATE FROM dbo.IG_TRANYEAR
            WHERE DIVCODE = @DivCode AND @DocDate BETWEEN START_DATE AND END_DATE;
            IF @From IS NULL     RAISERROR('Please define the Year Number for this Processing Date.', 16, 1);

            SELECT @Next = ISNULL(MAX(TRY_CAST(doc_no AS BIGINT)), 0) FROM dbo.ig_woutpasshd
            WHERE divcode = @DivCode AND doc_date BETWEEN @From AND @To;

            -- One number series for every OutPass register of the division.
            IF EXISTS (SELECT 1 FROM dbo.ig_param WHERE divcode = @DivCode AND outpassDoc_Flg = 'Y')
            BEGIN
                DECLARE @Sql NVARCHAR(MAX) = N'';
                SELECT @Sql = @Sql + N' UNION ALL SELECT TRY_CAST(' + QUOTENAME(r.NoColumn) + N' AS BIGINT) AS n FROM dbo.' + QUOTENAME(r.TableName)
                              + N' WHERE divcode = @d AND ' + QUOTENAME(r.DateColumn) + N' BETWEEN @f AND @t'
                FROM (VALUES ('ig_yarnoutpasshd', 'doc_no', 'doc_date'), ('ig_routpasshd', 'doc_no', 'doc_date'),
                             ('io_VehicleOutward', 'docno', 'VehicleOutward_Date'), ('IO_Materialoutward', 'sno', 'Date1'))
                     r (TableName, NoColumn, DateColumn)
                WHERE OBJECT_ID('dbo.' + r.TableName, 'U') IS NOT NULL;

                IF @Sql <> N''
                BEGIN
                    DECLARE @Other BIGINT;
                    SET @Sql = N'SELECT @m = ISNULL(MAX(n), 0) FROM (' + STUFF(@Sql, 1, 11, N'') + N') a';
                    EXEC sp_executesql @Sql, N'@d VARCHAR(2), @f DATE, @t DATE, @m BIGINT OUTPUT', @DivCode, @From, @To, @Other OUTPUT;
                    IF @Other > @Next SET @Next = @Other;
                END;
            END;

            SET @DocNo = CAST(@Next + 1 AS VARCHAR(8));
        END
        ELSE
        BEGIN
            DELETE FROM dbo.ig_woutpassdt WHERE divcode = @DivCode AND doc_no = @DocNo AND doc_date = @DocDate;
        END;

        DECLARE @Removal DATETIME = CASE WHEN @RemovalTime IS NULL THEN NULL
                                         ELSE CAST('18991230 ' + @RemovalTime AS DATETIME) END;
        DECLARE @Diff DECIMAL(14, 3) = CASE WHEN @WbNetWt IS NULL OR @WbNetWt = 0 OR @Total = 0 THEN NULL ELSE @Total - @WbNetWt END;

        IF @IsNew = 1
            INSERT INTO dbo.ig_woutpasshd
                (divcode, doc_no, doc_date, inv_date, dest_place, del_date, Vehicle_no, Noofproducts, packs, total_kgs,
                 carrier_code, user_id, AREA_CODE, Driver_Name, PhoneNo, WbNetWt, WBWtDiff)
            VALUES
                (@DivCode, @DocNo, @DocDate, @InvDate, @AreaName, @Removal, @VehicleNo, @Lines, 0, @Total,
                 @CarrierCode, @UserId, @AreaCode, @DriverName, @PhoneNo, @WbNetWt, @Diff);
        ELSE
            UPDATE dbo.ig_woutpasshd
               SET inv_date = @InvDate, dest_place = @AreaName, del_date = @Removal, Vehicle_no = @VehicleNo,
                   Noofproducts = @Lines, total_kgs = @Total, carrier_code = @CarrierCode, user_id = @UserId,
                   AREA_CODE = @AreaCode, Driver_Name = @DriverName, PhoneNo = @PhoneNo, WbNetWt = @WbNetWt, WBWtDiff = @Diff
             WHERE divcode = @DivCode AND doc_no = @DocNo AND doc_date = @DocDate;

        INSERT INTO dbo.ig_woutpassdt (divcode, doc_no, doc_date, Sno, inv_tye, inv_no, product_code, UOM, Kgs)
        SELECT @DivCode, @DocNo, @DocDate, CAST(Sno AS VARCHAR(3)), InvType, InvNo, ScrapCode, Uom, Qty FROM #line ORDER BY Sno;

        COMMIT TRANSACTION;
    END TRY
    BEGIN CATCH
        IF @@TRANCOUNT > 0 ROLLBACK TRANSACTION;
        THROW;
    END CATCH;

    SELECT @DocNo AS DocNo;
END
GO

IF OBJECT_ID('dbo.KSP_SpinRiseScrapSales_Outpass_Delete', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_SpinRiseScrapSales_Outpass_Delete AS RETURN 0;');
GO

ALTER PROCEDURE dbo.KSP_SpinRiseScrapSales_Outpass_Delete
    @DivCode VARCHAR(2),
    @DocNo   VARCHAR(8),
    @DocDate DATE
AS
BEGIN
    SET NOCOUNT ON;
    SET XACT_ABORT ON;

    BEGIN TRY
        BEGIN TRANSACTION;

        DECLARE @Lock INT, @Resource NVARCHAR(100) = N'SCRAPSALES_INVOICE_' + @DivCode;
        EXEC @Lock = sp_getapplock @Resource = @Resource, @LockMode = 'Exclusive', @LockOwner = 'Transaction', @LockTimeout = 20000;
        IF @Lock < 0 RAISERROR('Another user is saving now. Please try again.', 16, 1);

        IF NOT EXISTS (SELECT 1 FROM dbo.ig_woutpasshd WHERE divcode = @DivCode AND doc_no = @DocNo AND doc_date = @DocDate)
            RAISERROR('OutPass not found.', 16, 1);

        DELETE FROM dbo.ig_woutpassdt WHERE divcode = @DivCode AND doc_no = @DocNo AND doc_date = @DocDate;
        DELETE FROM dbo.ig_woutpasshd WHERE divcode = @DivCode AND doc_no = @DocNo AND doc_date = @DocDate;

        COMMIT TRANSACTION;
    END TRY
    BEGIN CATCH
        IF @@TRANCOUNT > 0 ROLLBACK TRANSACTION;
        THROW;
    END CATCH;

    SELECT @DocNo AS DocNo;
END
GO
