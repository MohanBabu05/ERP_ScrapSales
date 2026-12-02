# Deployment Guide — CrystalReportService

End-to-end steps to get the whole chain live. IIS-specific detail is in `IIS_DEPLOYMENT.md`.

## Topology

```
Windows Server (single host)
├── IIS Site 1  : Spinrise .NET 8 API      → :5001   (existing)
├── IIS Site 2  : CrystalReportService     → :5051   (NEW, localhost-only)
├── ReportsRoot : D:\SpinriseV2\Reports_Vb6 (the .rpt tree)
└── SQL Server  : 172.16.16.52\SQL2016 (JAT etc.)
```

Keep Site 2 **bound to localhost / 127.0.0.1 only** — it must never be reachable from outside
the box. The .NET 8 API is the only caller.

## One-time prerequisites

1. **SAP Crystal Reports 64-bit runtime** on the server — see `RUNTIME_INSTALLATION.md`.
2. **.NET Framework 4.8** (in-box on Windows Server 2019/2022) with IIS ASP.NET 4.8 enabled.
3. **.NET 8 Hosting Bundle** (already present for the existing API).

## Build

```powershell
# Crystal service (needs MSBuild + Crystal SDK):
nuget restore Development\Backend\CrystalReportService\CrystalReportService.csproj
msbuild Development\Backend\CrystalReportService\CrystalReportService.csproj /p:Configuration=Release

# .NET 8 API (as usual):
dotnet publish Development\Backend\Spinrise.API\Spinrise.API.csproj -c Release -o <api-site-path>
```

## Deploy the Crystal service

1. Copy the built output (`bin\`, `Web.config`, `Global.asax`, and the `App_Start`/`Reports`/`Logs`/`Temp` folders) to the Site 2 physical path, e.g. `D:\Kalsofte\Exe\CrystalReportService\`.
2. Copy the `.rpt` tree to `ReportsRoot` (or point `Crystal:ReportsRoot` at the existing `Reports_Vb6`).
3. Edit `Web.config` `appSettings`:
   - `Crystal:ReportsRoot` → the report tree path.
   - `Crystal:Db:*` → real SQL server / credentials.
   - `Crystal:MaxConcurrentReports` → start at 4.
4. See `IIS_DEPLOYMENT.md` for the site + app pool.

## Configure the .NET 8 API

`appsettings.json` already has:
```json
"CrystalReportService": { "BaseUrl": "http://localhost:5051/", "TimeoutSeconds": 120 }
```
Set `BaseUrl` to Site 2's binding. Restart the API app pool.

## Smoke test

```
GET  http://localhost:5051/api/health                         → 200 healthy
POST http://localhost:5051/api/report/render  (see API.md)    → 200 application/pdf
POST http://<api>/api/v1/reports/render        (with JWT)     → 200 application/pdf
```

Open the returned PDF and compare to the VB6 output — they should match.

## Rollback

The Crystal service is additive and isolated. To disable: stop Site 2's app pool. The .NET 8
`/reports/render` endpoint then returns a clean upstream error; nothing else in Spinrise is affected.
