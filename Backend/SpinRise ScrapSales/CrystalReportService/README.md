# CrystalReportService

A **generic** SAP Crystal Reports rendering microservice for SPINRISE ERP.

It executes **existing `.rpt` files** with the Crystal runtime and returns a PDF — the
same document the VB6 application produces. **No report is rewritten, migrated, or
redesigned.** Adding a new report is a *file copy*, not a code change.

```
React → Spinrise .NET 8 API → (HttpClient) → CrystalReportService (.NET Fx 4.8) → Crystal Runtime → existing .rpt → SQL Server → PDF → back to the browser
```

## Why this exists

`CrystalDecisions.*` (the only thing that renders `.rpt` with 100% fidelity) is **.NET
Framework only** — it cannot load in the .NET 8 API. So the Crystal runtime lives in this
one small .NET Framework 4.8 service, and the .NET 8 API calls it over localhost HTTP.

## The whole workflow for any future report

1. Drop `MyReport.rpt` anywhere under the configured **ReportsRoot** (the `Reports_Vb6` tree).
2. `POST /api/v1/reports/render` (Spinrise API) with the report's relative path + parameters.
3. Receive the PDF.

No new endpoint, no new controller, no new C#. **Build once.**

## Projects involved

| Project | Framework | Role |
|---|---|---|
| `CrystalReportService` | .NET Framework 4.8 (ASP.NET Web API 2) | **New.** Loads + renders `.rpt` via the Crystal runtime. |
| `Spinrise.Application/Areas/Reporting` | .NET 8 | `ICrystalReportClient` + request/result DTOs. |
| `Spinrise.Infrastructure/Areas/Reporting` | .NET 8 | `CrystalReportClient` (typed HttpClient). |
| `Spinrise.API/Areas/PurchaseOrder/Reporting/Controllers` | .NET 8 | `ReportsController` → `POST /api/v1/reports/render`. |

## Generic engine (no report-specific code)

`CrystalReportEngine.Render(request)`:
1. `IReportLocator` resolves `ReportPath` → absolute `.rpt` (path-traversal guarded).
2. `IReportConcurrencyGate` (SemaphoreSlim) bounds concurrent renders — guards the Crystal print-job limit.
3. Load the report (temp copy, so the source `.rpt` is never locked).
4. `CrystalLogonApplier` overrides the saved logon on **every table + every subreport**.
5. `CrystalParameterBinder` reads the report's own parameter definitions and binds request values (String/Number/Currency/Date/DateTime/Time/Boolean, nullable/optional, multi-value).
6. `ExportToStream(PortableDocFormat)` → `byte[]`.
7. `finally` → `Close()` + `Dispose()` **always**.

## Configuration (Web.config — nothing hardcoded)

| Key | Meaning |
|---|---|
| `Crystal:ReportsRoot` | Root folder of the `.rpt` tree. |
| `Crystal:Db:Server` / `Database` / `User` / `Password` / `IntegratedSecurity` | Runtime logon that overrides each report's stale saved logon. |
| `Crystal:MaxConcurrentReports` | Semaphore size (print-job-limit guard). |
| `Crystal:ConcurrencyAcquireTimeoutSeconds` | Wait for a slot before `503`. |
| `Crystal:LogFolder` / `TempFolder` | Folders (relative → under app base). |
| `Crystal:DefaultExportFormat` | Fallback export format. |

On the .NET 8 side, `appsettings.json → CrystalReportService:BaseUrl` / `TimeoutSeconds`.

## Build

- **CrystalReportService** → **MSBuild** (Visual Studio Build Tools), *not* `dotnet build`. Requires the .NET 4.8 targeting pack + the SAP Crystal Reports for VS SDK (for the `CrystalDecisions.*` references). NuGet restore pulls Web API / Serilog / MEDI / Newtonsoft.
- **Spinrise.API / Application / Infrastructure** → `dotnet build` as usual.

See `RUNTIME_INSTALLATION.md`, `DEPLOYMENT.md`, `IIS_DEPLOYMENT.md`, `API.md`.

## Error model

Every failure returns `{ "code": "...", "message": "..." }` with the right HTTP status:
`REPORT_NOT_FOUND` (404), `INVALID_REPORT_PATH` (400), `MISSING_PARAMETER` / `INVALID_PARAMETER` (400),
`DB_LOGIN_FAILED` (502), `REPORT_LOAD_FAILED` / `EXPORT_FAILED` / `CRYSTAL_RUNTIME_ERROR` (500),
`SERVICE_BUSY` (503).
