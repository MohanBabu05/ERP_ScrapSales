/*
    KSP_SpinRiseScrapSales_ReceiptRegister
    Source of two Scrap Sales > Reports:
        Datewise        -> CrystalReportService\Reports\ScrapSales\Reports\ReceiptDatewiseReport.rpt
        Departmentwise  -> CrystalReportService\Reports\ScrapSales\Reports\ReceiptDepartmentwiseReport.rpt

    Scrap receipts (ig_wrechd / ig_wrecdt) for the division between @FromDate and @ToDate,
    summed per receipt, department and scrap type. Same query the existing ERP 7.4 receipt
    register used, which first copied these rows into the shared work table scrprecpt and then
    printed that table; here the rows are returned directly, so two users can print at once.

    @FromDept / @ToDept: department range (Departmentwise). Leave both empty for all departments
    (Datewise).

    Test (read-only):
        EXEC dbo.KSP_SpinRiseScrapSales_ReceiptRegister '01', '2026-04-01', '2026-11-27', '', ''

    Re-runnable: creates a stub only when the procedure is missing, then ALTERs it.
*/
IF OBJECT_ID('dbo.KSP_SpinRiseScrapSales_ReceiptRegister', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_SpinRiseScrapSales_ReceiptRegister AS RETURN 0;');
GO

ALTER PROCEDURE dbo.KSP_SpinRiseScrapSales_ReceiptRegister
    @DivCode  VARCHAR(2),
    @FromDate DATE,
    @ToDate   DATE,
    @FromDept VARCHAR(3) = '',
    @ToDept   VARCHAR(3) = ''
AS
BEGIN
    SET NOCOUNT ON;

    IF @FromDate > @ToDate
    BEGIN
        RAISERROR('From Date should not be greater than To Date.', 16, 1);
        RETURN;
    END

    IF ISNULL(@FromDept, '') <> '' AND ISNULL(@ToDept, '') <> '' AND @FromDept > @ToDept
    BEGIN
        RAISERROR('From Department should not be greater than To Department.', 16, 1);
        RETURN;
    END

    SELECT
        a.recptno, a.recptdt, a.depcode, c.depname, b.scrtyp, b.scrdesc, b.uom,
        SUM(b.qty) AS qty
    FROM dbo.ig_wrechd a
    INNER JOIN dbo.ig_wrecdt b ON a.divcode = b.divcode AND a.recptno = b.recptno AND a.recptdt = b.recptdt
    INNER JOIN dbo.in_dep c ON a.divcode = c.divcode AND a.depcode = c.depcode
    WHERE a.divcode = @DivCode
      AND a.recptdt >= @FromDate AND a.recptdt < DATEADD(DAY, 1, @ToDate)
      AND (ISNULL(@FromDept, '') = '' OR a.depcode >= @FromDept)
      AND (ISNULL(@ToDept, '') = '' OR a.depcode <= @ToDept)
    GROUP BY a.recptno, a.recptdt, a.depcode, c.depname, b.scrtyp, b.scrdesc, b.uom
    ORDER BY a.recptdt, a.recptno, a.depcode, b.scrtyp;
END
GO
