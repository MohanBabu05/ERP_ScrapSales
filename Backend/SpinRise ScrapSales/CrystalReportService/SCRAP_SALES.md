# CrystalReportService — Scrap Sales copy

Copy of Spinrise's `Development\Backend\CrystalReportService` (same code, 27-Nov-2026), so the
standalone Scrap Sales app prints its existing `.rpt` files exactly as Spinrise does:

```
React (shared/api/crystalReportApi.ts)
  → Scrap API  POST api/v1/reports/render   (Areas/Common/Controllers/CrystalReportController.cs)
  → CrystalReportService  POST api/report/render  (this project, .NET Framework 4.8, port 5084)
  → Crystal runtime → Reports\ScrapSales\*.rpt → SQL Server (JAT) → PDF
```

The other READMEs in this folder are Spinrise's and apply unchanged.

## Ports

| | Port |
|---|---|
| React (spinrise_web) | 5082 |
| Scrap API | 5083 |
| **Crystal Report Service** | **5084** (Spinrise's own copy uses 5051, so both can run) |

The API finds it through `appsettings.json → CrystalReportService:BaseUrl` (`http://localhost:5084/`).

## Build (verified on this PC, Visual Studio 2022)

This is an old-style ASP.NET Web API project: **`dotnet build` cannot build it**, which is why it is
not in `SpinRise ScrapSales.sln` (it would break the solution build). Open
`CrystalReportService.csproj` in Visual Studio 2022 and Build, or:

```powershell
$msbuild = "C:\Program Files\Microsoft Visual Studio\2022\Community\MSBuild\Current\Bin\MSBuild.exe"
$vstools = "C:\Program Files\Microsoft Visual Studio\2022\Community\MSBuild\Microsoft\VisualStudio\v17.0"
$root    = "D:\My Project\SpinRise Scrap Sales\SpinRise\Development\Backend\SpinRise ScrapSales"
& $msbuild "$root\CrystalReportService\CrystalReportService.csproj" -t:restore "-p:SolutionDir=$root\\"
& $msbuild "$root\CrystalReportService\CrystalReportService.csproj" -p:Configuration=Release "-p:SolutionDir=$root\\" "-p:VSToolsPath=$vstools"
```

(The doubled `\\` matters: a single trailing backslash swallows the closing quote.)
One warning, MSB3247 (System.Runtime.CompilerServices.Unsafe versions), is expected and harmless.

## Run

```powershell
& "C:\Program Files\IIS Express\iisexpress.exe" /path:"D:\My Project\SpinRise Scrap Sales\SpinRise\Development\Backend\SpinRise ScrapSales\CrystalReportService" /port:5084
```

Check: `http://localhost:5084/api/health` → `{"status":"healthy","crystalRuntime":"loaded","crystalVersion":"13.0.4000.0"}`
(this PC has Crystal runtime 13.0.4000.0; `CrystalAssemblyResolver` loads it in place of the 13.0.2000.0 the build references).

## Reports

`Reports\ScrapSales\` has one sub-folder per menu; the user decides which folder each report goes in.

| Folder | Reports |
|---|---|
| `Reports\ScrapSales\Setup\` | the nine Setup listings below, plus `Scrapinvoice.rpt`, `rpt_SalesDaybook.rpt`, `stkrecept.rpt`, `stkscrap.rpt` (from the VB report folder `Legacy Source\...\Report\ScrapSales`) |
| `Reports\ScrapSales\Reports\` | the Reports screen (below) |
| `Reports\ScrapSales\Transactions\` | `ScrapOutPassReport.rpt` |
| Masters, … | to be created as the user directs |

### Setup screens — Print button (27-Nov-2026)

Each VB Setup form prints a Crystal **designer** compiled into the VB project (`Cry_*.Dsr` / `.dsx`):
`clsCrystal.CrystalPrint` re-points the designer's tables and saves it as `ScrapSales.rpt`, then
prints that with `@Divcode = divcode`. The `.dsx` is a 24-byte VB header followed by the complete
Crystal report, so each `.rpt` here is the `.dsx` with that header removed — the VB report as it is.
Every one is a single stored procedure with one division parameter (no subreports, no formulas
except Delivery Address's Title).

Report files are named after the form: `<Form>SetupReport.rpt` (user rule, 27-Nov-2026); the
VB designer each one comes from is in the second column.

| Screen | Report | VB designer | Parameter | Procedure | On JAT |
|---|---|---|---|---|---|
| Unit | `UnitSetupReport.rpt` | `Cry_PackType` | `@Divcode` | `KSP_UnitSetup` | script `SQL Script\Setup\Unit\KSP_UnitSetup.sql` |
| Product Type | `ProductTypeSetupReport.rpt` | `Cry_setup_prductyp` | `@divcode` | `SP_PRODUCT_LIST` | already there |
| Tax | `TaxSetupReport.rpt` | `Cry_setup_tax` | `@divcode` | `Ksp_SetupTax` | already there |
| Invoice Group | `InvoiceGroupSetupReport.rpt` | `Cry_CexInvoiceType_Setup` | `@Divcode` | `Ksp_CexUInvType` | script in `Setup\Invoice Group` |
| Invoice Type | `InvoiceTypeSetupReport.rpt` | `Cry_ScrapInvoiceTyp_Setup` | `@Divcode` | `Ksp_ScrapInvoiceTypSetup` | script in `Setup\Invoice Type` |
| Scrap Type | `ScrapTypeSetupReport.rpt` | `Cry_ScrapType_setup` | `@Divcode` | `Ksp_ScrapTypSetup` | script in `Setup\Scrap Type` |
| Scrap Rate | `ScrapRateSetupReport.rpt` | `Cry_ScrapRate_Setup` | `@Divcode` | `Ksp_ScrapRateSetup` | script in `Setup\Scrap Rate` |
| Delivery Address | `DeliveryAddressSetupReport.rpt` | `Cry_Set_DelAddr` | `@divcode` | `KSP_Set_DelAddr` | script in `Setup\Delivery Address` |
| HSN | `HsnSetupReport.rpt` | `Cry_Hsn_Codes` | `@divcode` | `ksp_HSN_Type` | already there |

The six scripted procedures are the legacy ones from the SKS / Kartya / SCMDemo databases, same
name and columns (the reports are bound to them by name), using `@Divcode` where the old copies
had a literal `'01'`. **Until they are run on a database, Crystal prints that screen's list with
headings but no rows — it raises no error for a missing procedure.** All nine were render-tested:
the three present on JAT against JAT, the other six against SKS.

Screens: `print: { reportPath, divisionParam }` in each Setup page config → toolbar Print →
`renderCrystalReport` → `shared/components/ReportPreviewModal` (copy of Spinrise's; browser PDF viewer).

Other reports the VB forms name (`ScrapSales.rpt`, `ScrapOutpass.rpt`, `scrprecpt.rpt`, `CSTSALES.rpt`, …)
are not in the VB report folder; each one is added when its screen is built.

Each report is wired when its screen is built: the screen calls
`renderCrystalReport({ reportPath: 'ScrapSales/<menu folder>/<file>.rpt', parameters: {...} })`,
e.g. `'ScrapSales/Setup/Scrapinvoice.rpt'` (forward slashes; relative to the service's `Reports` folder).
Legacy reports bound directly to tables with an old saved connection (e.g. `stkscrap.rpt`: "Location
rewrite FAILED … stkscrp") must first be re-pointed to a stored procedure — same treatment as the
Spinrise Store Inventory reports.

### Reports menu — Reports screen (27-Nov-2026)

One screen, `features/scrap-sales/reports/ScrapReportsPage.tsx` (Spinrise PO report design), opened from the
sidebar's **Reports > Reports** (one entry, as PO's Reports menu — `buildMenuTree` option
`singleScreenGroups`). Its "Report Module" dropdown lists the ERP 7.4 Reports menu of this customer, in
order. Receipt Register (Datewise / Departmentwise) is hidden in the ERP 7.4 menu (`s&dmdi.frm`,
`mnuRecReg.Visible = False`), so it is not listed. Check List is not listed either: it is a dot-matrix text
print in ERP 7.4 and is not needed (user, 27-Nov-2026). Filter lists: `GET api/v1/scrap-sales/reports/lookups/*`.
Files in `Reports\ScrapSales\Reports\`; each came from the VB designer's `.dsx` with the 24-byte header removed.

| Dropdown | File | VB designer | Procedure now | Status (rendered on JAT through the API, 27-Nov-2026) |
|---|---|---|---|---|
| Scrap Invoice (tabs **Plain Print** / **Pre Print**, as PO report tabs) | `ScrapInvoiceReport.rpt` (replaced by the user, 27-Nov-2026 21:50; the earlier one is `ScrapInvoiceReportold.rpt`) | `Cry_scrapinvoice_GST_old` | `Ksp_Scrapsales_Invoice_gst`, altered on JAT by the user to return `CancelFlg` | renders. The altered procedure has no script in `SQL Script`; `KSP_SpinRiseScrapSales_Invoice` is deployed but not used |
| Covering Letter | `CoveringLetterReport.rpt` | `Cry_CoveringLetter` | `Ksp_CoveringLetter` | renders |
| Sales Day Book | `SalesDayBookReport.rpt` | `Cry_ScrapSalesDayBook` | `KSP_SpinRiseScrapSales_SalesDayBook` | rebound 27-Nov-2026, renders; each invoice total counted once (7.4 `KSP_Scarp_SalesDaybookCust` counted it once per line) |
| Stock Statement | `StockStatementReport.rpt` | `Cry_StockStatement` | `KSP_SpinRiseScrapSales_StockStatement` | rebound, renders |
| Stock on Date | `StockOnDateReport.rpt` | `Cry_Stockondate` | `KSP_SpinRiseScrapSales_StockOnDate` | rebound from the original with all fields (unit name and heading back), renders |
| Sales Rate | `SalesRateReport.rpt` | `Cry_ScrapSales_Rate` | `KSP_SpinRiseScrapSales_SalesRate` | rebound, renders |
| Delivery Challan | `DeliveryChallanReport.rpt` | `Cry_DeliveryChallan_SS` | `KSP_SpinRiseScrapSales_DeliveryChallan` | rebound, renders (one page per invoice per print copy) |
| (not listed) Receipt Register | `ReceiptDatewiseReport.rpt`, `ReceiptDepartmentwiseReport.rpt` | `Cry_Scrapsales_receipt`, `..Dept` | table `scrprecpt` | kept for customers whose menu shows it; not rebound, not on the screen |

Rebind = `D:\My Project\SpinRise Invy Report\Spinrise\Tools\invy_rpt_rebind_sp.ps1` (RAS), run only after the
procedure is on the database. Pass **every** field the report uses in `-NeedFields` (compare with the
original first): a field the new procedure does not return is silently dropped from the layout. For a
table-bound report use a connected report as `-TemplateRpt` (e.g. `ScrapSales\Reports\StockOnDateReport.rpt`).
Scripts: `SQL Script\Reports\<Report>\`.

Sales Summary (QA review 27-Nov-2026) is not a Crystal report: screen table + Excel, tabs Party-wise /
Scrap Type-wise / Tax-HSN, API `reports/sales-summary[/export]`, procedure
`KSP_SpinRiseScrapSales_Report_SalesSummary`; totals tie to the Sales Day Book.

### Transactions > Scrap OutPass — Print button (29-Nov-2026)

`Transactions\ScrapOutPassReport.rpt` = VB designer `Cry_Waste_Gate_outpass` with the 24-byte header
removed. It is already bound to the procedure `ksp_Scrap_Outpass` (`@Divcode`, `@Docno`, `@Docdt` as
yyyy-MM-dd), which is on JAT, so there is no rebinding and no SQL to deploy.
Screen: `features/scrap-sales/transactions/outpass/OutpassPrint.tsx`.

As ERP 7.4: the print shows the customer's own address, not the invoice's Delivery Address; and the
procedure groups by invoice line quantity, so two lines of one invoice with the same Scrap Type and
the same quantity print once.

The Scrap Invoice print on Transactions uses `Reports\ScrapInvoiceReport.rpt`.

## Merge into Spinrise

Drop this project. Copy `Reports\ScrapSales\` under Spinrise's CrystalReportService `Reports` folder;
Spinrise's `POST api/v1/reports/render` and `shared/api/crystalReportApi.ts` are the same as Scrap's.
