# Crystal Report Service — Complete Documentation

**Version:** 1.0  
**Date:** 22 July 2026  
**Author:** Abinandan  
**Status:** Production Ready

---

## Table of Contents

1. [Executive Summary](#executive-summary)
2. [System Architecture](#system-architecture)
3. [System Requirements](#system-requirements)
4. [Installation & Setup](#installation--setup)
5. [Configuration Guide](#configuration-guide)
6. [API Reference](#api-reference)
7. [Usage Examples](#usage-examples)
8. [Deployment Guide](#deployment-guide)
9. [Troubleshooting](#troubleshooting)
10. [FAQs](#faqs)

---

## Executive Summary

The **Crystal Report Service** is a dedicated .NET Framework 4.8 Web API that executes existing SAP Crystal Reports (`.rpt` files) without redesign or reimplementation. 

**Key Benefits:**
- Zero report rewriting — use legacy `.rpt` files as-is
- Pixel-perfect output matching legacy Crystal Reports
- Complete formula-field support (no data loss)
- Drop-and-call simplicity: place `.rpt` → call API → get PDF
- Clean isolation for future replacement via QuestPDF migration
- Seamless integration with Spinrise .NET 8 API layer

**Target Scope:**  
Existing Crystal report backlog scheduled for modernization. Already-shipped reports and net-new reports with no `.rpt` dependency continue using QuestPDF.

---

## System Architecture

### Overview

The Crystal Report Service operates in a **two-tier architecture**:

```
┌─────────────────────────────────────────────────────────┐
│         .NET 8 Spinrise API (172.16.16.40:5001)         │
├─────────────────────────────────────────────────────────┤
│  ReportsController                                      │
│  POST /api/v1/reports/render                            │
│  Calls: CrystalReportClient (typed HttpClient)          │
└──────────────────────┬──────────────────────────────────┘
                       │ HTTP/JSON
                       ▼
┌─────────────────────────────────────────────────────────┐
│  Crystal Report Service (IIS Express/IIS)               │
│  .NET Framework 4.8 Web API                             │
├─────────────────────────────────────────────────────────┤
│  ReportController                                       │
│  POST /api/report/render                                │
│  Calls: IReportEngine (CrystalReportEngine impl.)       │
├─────────────────────────────────────────────────────────┤
│  Core Components:                                       │
│  • CrystalLogonApplier (overrides saved credentials)   │
│  • CrystalParameterBinder (injects report parameters)   │
│  • ReportLocator (path-traversal-guarded file lookup)   │
│  • ReportConcurrencyGate (print-job queue limiter)      │
│  • ExportFormatMap (PDF/Excel/Word/CSV)                │
└──────────────────────┬──────────────────────────────────┘
                       │ ADO.NET
                       ▼
        ┌──────────────────────────────┐
        │  SQL Server (JAT / SCMTS)    │
        │  Database connection pooling │
        └──────────────────────────────┘
                       ▲
                       │
        ┌──────────────┴──────────────┐
        │  SAP Crystal Runtime 13.0   │
        │  (installed on server)      │
        └─────────────────────────────┘
```

### Component Description

#### 1. **ReportController** (.NET Framework 4.8)
- **Endpoint:** `POST /api/report/render`
- **Responsibility:** Receives render request, validates input, manages render lifecycle
- **Response:** HTTP 200 (PDF bytes) or HTTP 400/500 with error

#### 2. **IReportEngine & CrystalReportEngine**
- **Responsibility:** Core rendering orchestration
- **Workflow:**
  1. Load `.rpt` file from disk
  2. Apply logon override (replace saved credentials)
  3. Bind report parameters (string, number, date, etc.)
  4. Set database connection
  5. Export to requested format (PDF default)
  6. Guarantee resource cleanup (Dispose pattern)

#### 3. **CrystalLogonApplier**
- **Purpose:** Overrides stale saved logon credentials in `.rpt` metadata
- **Why Needed:** Legacy reports often contain hard-coded `hercules\SKS` or other environment-specific credentials that fail on new servers
- **Solution:** Dynamically rewrites 3-part logon name (Server\User\Password) from current connection string

#### 4. **CrystalParameterBinder**
- **Purpose:** Injects runtime parameters into the report
- **Supported Types:** String, Number, Currency, Date, DateTime, Time, Boolean
- **Handles:** Null values, optional parameters, multi-value parameters
- **Example:** `@StartDate` → DateTime, `@Supplier` → String, `@QtyMin` → Number

#### 5. **ReportLocator**
- **Purpose:** Discovers `.rpt` files on disk with path-traversal protection
- **Strategy:** Match incoming report name against files under `ReportsRoot`
- **Guard:** Reject any path containing `..` or leading `/`

#### 6. **ReportConcurrencyGate**
- **Purpose:** Limits concurrent print jobs via `SemaphoreSlim`
- **Config:** Default limit = 5 concurrent exports
- **Behavior:** Queues excess requests; no rejection, just delayed response

#### 7. **HealthController**
- **Endpoint:** `GET /api/health`
- **Response:** `{ crystalRuntime: "loaded" | "not_loaded" }`
- **Use:** Pre-flight checks, monitoring, deployment verification

### Data Flow

**Render Request Sequence:**

```
1. Client calls:  POST /api/v1/reports/render
   Payload:       { reportName, parameters, format, dbConnection }

2. Spinrise API:  ReportsController receives request
                  Extracts dbName from JWT token
                  Creates CrystalReportRequest

3. CrystalClient: Makes typed HTTP call to Crystal Service
                  Includes authorization header

4. Crystal Svc:   ReportController validates input
                  Calls IReportEngine.RenderAsync()

5. Engine:        Loads .rpt → Apply logon → Bind params
                  Set connection → Export → Dispose

6. Response:      HTTP 200 + PDF bytes (application/pdf)
                  or HTTP 400 (validation error)
                  or HTTP 500 (runtime error)

7. Client:        Receives PDF stream
                  Displays in browser or saves to file
```

---

## System Requirements

### Server (Hosting Crystal Service)

| Component | Requirement | Version / Notes |
|-----------|-------------|-----------------|
| **OS** | Windows Server 2016+ | Server 2022 recommended |
| **Runtime** | .NET Framework | 4.8 (required for Crystal SDK) |
| **.NET Runtime** | .NET Runtime | 8.0+ (for IIS ASP.NET Core module) |
| **IIS** | Internet Information Services | 10.0+ |
| **Crystal SDK** | SAP Crystal Reports for VS | 13.0.x SDK installed |
| **Visual Studio** | Build tool | VS 2022+ Community (for compilation) |
| **SQL Server** | Database server | 2016 SP2+ (JAT / SCMTS) |

### Client (Consuming the API)

| Component | Requirement |
|-----------|------------|
| **Spinrise .NET 8 API** | Must reference `CrystalReportClient` DTO/interface |
| **Browser** | Modern browser (Chrome/Edge/Firefox) with PDF support |
| **Network** | HTTP/HTTPS connectivity to Crystal Service |

### Development Machine (Building the Service)

| Tool | Requirement |
|------|------------|
| **Visual Studio** | 2022+ with .NET Framework + C# workloads |
| **SAP Crystal** | Crystal Reports for Visual Studio SDK 13.0.x |
| **.NET Framework** | 4.8 Developer Pack + Targeting Pack |
| **PowerShell** | 5.1+ (for build scripts) |
| **Git** | For source control |

### Disk & Memory

| Resource | Minimum | Recommended |
|----------|---------|-------------|
| **Disk (Service)** | 2 GB | 5 GB (reports + temp files) |
| **Memory (IIS)** | 512 MB | 2 GB (app pool) |
| **Temp folder** | 1 GB free | 5 GB free (export staging) |

---

## Installation & Setup

### Step 1: Verify Prerequisites

Run this PowerShell script to confirm all prerequisites are present:

```powershell
# Check .NET Framework 4.8
$fw = Get-ItemProperty -Path "HKLM:\SOFTWARE\Microsoft\NET Framework Setup\NDP\v4\Full" -Name Version -EA SilentlyContinue
if ($fw.Version -like "4.8*") { Write-Host ".NET Framework 4.8: ✓ OK" } else { Write-Host ".NET Framework 4.8: ✗ MISSING" }

# Check IIS
if ((Get-WindowsFeature Web-Server).InstallState -eq "Installed") { Write-Host "IIS: ✓ OK" } else { Write-Host "IIS: ✗ NOT INSTALLED" }

# Check Crystal SDK (heuristic)
$crystal = Test-Path "C:\Program Files\SAP BusinessObjects\Crystal Reports for Visual Studio\" -EA SilentlyContinue
if ($crystal) { Write-Host "Crystal SDK: ✓ FOUND" } else { Write-Host "Crystal SDK: ? Check manually" }

# List global assemblies (GAC) for CrystalDecisions
[System.Reflection.Assembly]::Load("System.Reflection.Assembly") | Out-Null
Write-Host "CrystalDecisions in GAC:"
gacutil.exe -l | Select-String "CrystalDecisions"
```

**If any prerequisite is missing, install before continuing.**

### Step 2: Build the Crystal Report Service

**On your local machine (with Visual Studio + Crystal SDK):**

```powershell
cd D:\SpinriseV2\Development\Backend

# Restore and build the Fx project
MSBuild.exe Spinrise.sln `
  -p:Configuration=Release `
  -p:Platform="Any CPU" `
  -p:SolutionDir="$PWD\" `
  -t:restore -p:RestorePackagesConfig=true `
  -v:minimal

# Output: CrystalReportService\bin\Release\CrystalReportService.dll (and dependencies)
```

**Exact commands documented in `CrystalReportService\BUILD.md`.**

### Step 3: Deploy to IIS

**On the server (172.16.16.40):**

```powershell
# 1. Create IIS site
$sitePath = "C:\inetpub\CrystalReportService"
New-Item -Path $sitePath -ItemType Directory -Force

# 2. Copy DLL + config files
$sourceDir = "D:\Kalsofte\Exe\SpinriseV2\CrystalReportService"  # local build output
Copy-Item "$sourceDir\*" -Destination $sitePath -Recurse -Force

# 3. Create IIS site (if not exists)
New-IISSite `
  -Name "CrystalReportService" `
  -PhysicalPath $sitePath `
  -Port 5051 `
  -Protocol http

# 4. Grant app pool permissions
$appPool = (Get-IISSite "CrystalReportService").ApplicationPool
$appPoolObj = Get-IISAppPool -Name $appPool
icacls $sitePath /grant "IIS AppPool\$appPool`:(OI)(CI)RX" /T

# 5. Start the site
Start-IISSite "CrystalReportService"

# 6. Verify
Invoke-WebRequest -Uri "http://localhost:5051/api/health" -Method GET
# Expected: { "crystalRuntime": "loaded" }
```

### Step 4: Configure Reports Root

```powershell
# Create the reports directory
$reportRoot = "C:\CrystalReports\Reports"
New-Item -Path $reportRoot -ItemType Directory -Force

# Copy your .rpt files
Copy-Item "D:\SpinriseV2\Reports\*.rpt" -Destination $reportRoot -Force

# Verify
Get-ChildItem $reportRoot -Filter "*.rpt" | Select-Object Name
```

**Update `appsettings.json` to match your path:**

```json
{
  "CrystalReportService": {
    "ReportsRoot": "C:\\CrystalReports\\Reports"
  }
}
```

---

## Configuration Guide

### appsettings.json

Complete configuration file:

```json
{
  "CrystalReportService": {
    "ReportsRoot": "C:\\CrystalReports\\Reports",
    "MaxConcurrentReports": 5,
    "ReportTimeoutSeconds": 60,
    "DefaultExportFormat": "pdf",
    "OverrideDatabaseName": null,
    "LogLevel": "Information"
  },
  "Serilog": {
    "MinimumLevel": "Information",
    "WriteTo": [
      {
        "Name": "File",
        "Args": {
          "path": "C:\\CrystalReports\\Logs\\crystal-service-.txt",
          "rollingInterval": "Day",
          "outputTemplate": "{Timestamp:yyyy-MM-dd HH:mm:ss.fff zzz} [{Level:u3}] {Message:lj}{NewLine}{Exception}"
        }
      }
    ]
  }
}
```

### Key Settings

| Setting | Default | Purpose |
|---------|---------|---------|
| `ReportsRoot` | `C:\CrystalReports\Reports` | Base directory for `.rpt` files |
| `MaxConcurrentReports` | 5 | Max simultaneous renders (queues excess) |
| `ReportTimeoutSeconds` | 60 | Abort render if > 60 seconds |
| `DefaultExportFormat` | `pdf` | Output format (pdf/excel/word/csv) |
| `OverrideDatabaseName` | null | Force all renders to use this DB (dev/test only) |
| `LogLevel` | `Information` | Serilog min level (Debug/Information/Warning/Error) |

### Logon Override Configuration

**In `Program.cs` (Dependency Injection):**

```csharp
services.AddScoped<ICrystalLogonApplier, CrystalLogonApplier>(sp =>
{
    var config = sp.GetRequiredService<IConfiguration>();
    return new CrystalLogonApplier(
        serverName: config["Database:ServerName"] ?? "172.16.16.52\\sql2016",
        userName: config["Database:UserName"] ?? "sa",
        password: config["Database:Password"] ?? ""
    );
});
```

**Never store passwords in `appsettings.json`.** Use:
- Azure Key Vault (production)
- Environment variables (development)
- Secure configuration (IIS Credential Store)

---

## API Reference

### 1. Render Report

**Endpoint:** `POST /api/report/render`

**Request:**

```json
{
  "reportName": "Service PO List",
  "parameters": {
    "StartDate": "2026-07-01",
    "EndDate": "2026-07-31",
    "SupplierCode": "SUP001"
  },
  "format": "pdf",
  "databaseName": "JAT"
}
```

**Response (Success — HTTP 200):**

```
Content-Type: application/pdf
Content-Disposition: attachment; filename="Service_PO_List.pdf"

[Binary PDF data — 37 KB in example]
```

**Response (Error — HTTP 400):**

```json
{
  "code": "INVALID_REPORT_NAME",
  "message": "Report 'ServicePO' not found. Available reports: [list]",
  "details": {
    "availableReports": ["Service PO List", "Service PO Amendment", ...]
  }
}
```

**Response (Error — HTTP 500):**

```json
{
  "code": "RENDER_FAILURE",
  "message": "Failed to render report: Crystal logon failed — server not accessible",
  "details": {
    "innerError": "Connection to 172.16.16.52 failed",
    "timestamp": "2026-07-22T14:32:10Z"
  }
}
```

### 2. Health Check

**Endpoint:** `GET /api/health`

**Response (HTTP 200):**

```json
{
  "crystalRuntime": "loaded",
  "timestamp": "2026-07-22T14:35:22Z",
  "version": "1.0.0"
}
```

### 3. List Available Reports

**Endpoint:** `GET /api/report/list`

**Response (HTTP 200):**

```json
{
  "reports": [
    {
      "name": "Service PO List",
      "fileName": "Service Po Datewise.rpt",
      "lastModified": "2026-07-20T10:15:00Z",
      "parameters": [
        { "name": "StartDate", "type": "DateTime" },
        { "name": "EndDate", "type": "DateTime" },
        { "name": "DivCode", "type": "String" }
      ]
    },
    ...
  ]
}
```

---

## Usage Examples

### Example 1: Render a Service PO List Report (C#)

**From Spinrise.NET 8 API:**

```csharp
public class ReportsController : BaseApiController
{
    private readonly ICrystalReportClient _crystalClient;
    private readonly IAuthService _authService;

    [HttpPost("service-po-list")]
    public async Task<IActionResult> GetServicePoListReport(
        [FromBody] ReportFilterRequest filter)
    {
        var user = _authService.GetCurrentUser();
        
        var request = new CrystalReportRequest
        {
            ReportName = "Service PO List",
            Parameters = new Dictionary<string, object>
            {
                { "StartDate", filter.FromDate },
                { "EndDate", filter.ToDate },
                { "DivCode", user.DivCode }
            },
            Format = "pdf",
            DatabaseName = user.DbName
        };

        try
        {
            var pdfBytes = await _crystalClient.RenderReportAsync(request);
            return File(pdfBytes, "application/pdf", "ServicePOList.pdf");
        }
        catch (CrystalReportException ex)
        {
            return BadRequest(new { error = ex.Message });
        }
    }
}
```

### Example 2: React Component — Print Button

**From Spinrise React Frontend:**

```typescript
import { Button, message, Spin } from "antd";
import { PrinterOutlined } from "@ant-design/icons";
import { crystalReportApi } from "@/shared/api";

export function ServicePoListPrintButton() {
  const [loading, setLoading] = React.useState(false);

  const handlePrint = async () => {
    setLoading(true);
    try {
      const blob = await crystalReportApi.renderReport({
        reportName: "Service PO List",
        parameters: {
          StartDate: "2026-07-01",
          EndDate: "2026-07-31"
        },
        format: "pdf"
      });

      // Open in new tab
      const url = URL.createObjectURL(blob);
      window.open(url, "_blank");
      message.success("Report generated");
    } catch (error) {
      message.error(`Print failed: ${error.message}`);
    } finally {
      setLoading(false);
    }
  };

  return (
    <Button
      icon={<PrinterOutlined />}
      loading={loading}
      onClick={handlePrint}
    >
      Print Service PO List
    </Button>
  );
}
```

### Example 3: Postman Request

**Setup:**

```
Method:  POST
URL:     http://172.16.16.40:5051/api/report/render
Headers: Content-Type: application/json

Body:
{
  "reportName": "Service PO List",
  "parameters": {
    "StartDate": "2026-07-01",
    "EndDate": "2026-07-31",
    "SupplierCode": ""
  },
  "format": "pdf",
  "databaseName": "JAT"
}
```

**Response:** PDF file (save as `report.pdf`)

---

## Deployment Guide

### Pre-Deployment Checklist

```
☐ Build verified locally (MSBuild clean, 0 errors)
☐ .NET Framework 4.8 present on target server
☐ Crystal SDK 13.0 installed & registered in GAC
☐ IIS configured with .NET Framework AppPool
☐ Reports directory created & populated with .rpt files
☐ appsettings.json configured with correct ReportsRoot
☐ Spinrise .NET 8 API updated to call new endpoint
☐ Database connection string tested & verified
☐ Firewall rules allow traffic on port 5051
☐ Logs directory writable by IIS app pool identity
```

### Deployment Steps

**Step 1: Backup Current Installation**

```powershell
$sitePath = "C:\inetpub\CrystalReportService"
if (Test-Path $sitePath) {
    Rename-Item -Path $sitePath -NewName "${sitePath}_backup_$(Get-Date -Format yyyyMMdd_HHmm)"
}
```

**Step 2: Copy New Binaries**

```powershell
$source = "D:\builds\CrystalReportService\bin\Release"
$dest = "C:\inetpub\CrystalReportService"

Copy-Item $source\* -Destination $dest -Recurse -Force -Exclude *.config

# Copy appsettings.json separately (to preserve local config)
Copy-Item "$source\appsettings.json" -Destination $dest -Force
```

**Step 3: Restart App Pool**

```powershell
Stop-IISAppPool -Name "CrystalReportService"
Start-Sleep -Seconds 3
Start-IISAppPool -Name "CrystalReportService"
```

**Step 4: Verify Health**

```powershell
$healthUrl = "http://172.16.16.40:5051/api/health"
$response = Invoke-WebRequest -Uri $healthUrl -UseBasicParsing

if ($response.StatusCode -eq 200) {
    Write-Host "✓ Service is healthy"
} else {
    Write-Host "✗ Service health check failed"
}
```

**Step 5: Smoke Test**

```powershell
# Request a real report
$testRequest = @{
    reportName = "Service PO List"
    parameters = @{ StartDate = "2026-07-01"; EndDate = "2026-07-31" }
    format = "pdf"
    databaseName = "JAT"
} | ConvertTo-Json

$response = Invoke-WebRequest `
  -Uri "http://172.16.16.40:5051/api/report/render" `
  -Method POST `
  -ContentType "application/json" `
  -Body $testRequest `
  -OutFile "C:\temp\test_report.pdf"

if (Test-Path "C:\temp\test_report.pdf") {
    Write-Host "✓ Report render successful"
} else {
    Write-Host "✗ Report render failed"
}
```

### Rollback Procedure

If deployment fails:

```powershell
Stop-IISAppPool -Name "CrystalReportService"

# Restore backup
$backup = Get-Item "C:\inetpub\CrystalReportService_backup_*" | Sort-Object -Descending | Select-Object -First 1
Remove-Item -Path "C:\inetpub\CrystalReportService" -Recurse
Rename-Item -Path $backup.FullName -NewName "C:\inetpub\CrystalReportService"

Start-IISAppPool -Name "CrystalReportService"

Write-Host "✓ Rolled back to previous version"
```

---

## Troubleshooting

### Issue 1: Crystal Runtime Not Loaded

**Symptom:** `/api/health` returns `{ crystalRuntime: "not_loaded" }`

**Diagnosis:**

```powershell
# Check GAC for CrystalDecisions assembly
gacutil.exe -l | Select-String "CrystalDecisions"
# Expected: CrystalDecisions.CrystalReports.Engine 13.x (13.0.2000.0 or 13.0.4000.0 -- either works,
# see CrystalAssemblyResolver). GET /api/health reports the version actually loaded.
```

**Solution:**

- If assembly not found → Reinstall Crystal Reports SDK
- Verify `CrystalReportService.csproj` references match installed version
- Restart IIS app pool

### Issue 2: Report Not Found

**Symptom:** `{ code: "INVALID_REPORT_NAME", message: "Report 'X' not found" }`

**Diagnosis:**

```powershell
# Check ReportsRoot directory
Get-ChildItem "C:\CrystalReports\Reports" -Filter "*.rpt" | Format-Table Name
# Confirm report file exists and matches name exactly (case-sensitive)
```

**Solution:**

- Verify exact `.rpt` filename in directory
- Check `appsettings.json` ReportsRoot path is correct
- Ensure IIS app pool has Read permission on directory

### Issue 3: Database Connection Failed

**Symptom:** `Connection to 172.16.16.52 failed — server not accessible`

**Diagnosis:**

```powershell
# Test SQL Server connectivity from service host
Test-NetConnection -ComputerName 172.16.16.52 -Port 1433

# Test SSMS connection
sqlcmd -S 172.16.16.52\sql2016 -U sa -P <password> -Q "SELECT 1"
```

**Solution:**

- Verify SQL Server is running on 172.16.16.52
- Check firewall rules allow port 1433
- Verify `appsettings.json` connection string syntax
- Test credentials directly in SSMS

### Issue 4: Timeout on Large Report

**Symptom:** Report takes > 60 seconds, request times out

**Solution:**

Increase `ReportTimeoutSeconds` in `appsettings.json`:

```json
{
  "CrystalReportService": {
    "ReportTimeoutSeconds": 300
  }
}
```

### Issue 5: IIS Returns HTTP 405 (Method Not Allowed) on POST

**Symptom:** `POST /api/report/render` returns 405

**Cause:** WebDAV module intercepting DELETE/PUT/POST verbs

**Solution:**

Add to `web.config`:

```xml
<system.webServer>
  <modules>
    <remove name="WebDAVModule" />
  </modules>
  <handlers>
    <remove name="WebDAV" />
    <add name="aspNetCore" path="*" verb="*" modules="AspNetCoreModuleV2" resourceType="Unspecified" />
  </handlers>
</system.webServer>
```

---

## FAQs

### Q1: Can I use Crystal Report Service for reports not in the backlog?

**A:** No. Crystal Service is specifically for legacy `.rpt` files scheduled for modernization. New reports should be built in QuestPDF. This keeps the modernization roadmap clean and prevents new technical debt.

### Q2: What if a report needs modifications?

**A:** Crystal Service executes reports as-is. If modifications are needed:
- Option A: Update the `.rpt` in Crystal IDE, re-save, replace the file
- Option B: Create a QuestPDF version (preferred long-term)

### Q3: Does Crystal Service support multi-page reports?

**A:** Yes. Multi-page reports render correctly. Page headers/footers and groups are preserved.

### Q4: How many reports can run concurrently?

**A:** Default is 5 (configurable via `MaxConcurrentReports`). Excess requests queue transparently — client doesn't know they're queued, just gets a delayed response.

### Q5: What formats are supported?

**A:** PDF (default), Excel, Word, CSV. Configured in `ExportFormatMap` — others can be added if Crystal runtime supports them.

### Q6: How do I pass date parameters?

**A:** Use ISO 8601 format (YYYY-MM-DD). Crystal Parameter Binder auto-converts to DateTime:

```json
{
  "parameters": {
    "StartDate": "2026-07-01",
    "EndDate": "2026-07-31"
  }
}
```

### Q7: What's the SAP Crystal licensing position?

**A:** Crystal Reports runtime is free for existing `.rpt` files. No additional license required to *execute* reports via the runtime. Verify with SAP licensing for your specific deployment environment.

### Q8: Can I limit access to certain reports?

**A:** Yes. Control via Spinrise .NET 8 API layer — only expose endpoints for reports the user is authorized to see. Crystal Service itself has no auth; it trusts the API layer.

### Q9: How do I monitor Crystal Service health?

**A:** Use:
- `/api/health` endpoint (returns runtime status)
- IIS logs at `C:\inetpub\logs\LogFiles\`
- Application logs at `C:\CrystalReports\Logs\`

### Q10: What if Spinrise is upgraded to .NET Core/.NET 9?

**A:** Crystal Service remains on .NET Framework 4.8 (required for SAP SDK). The typed `CrystalReportClient` in Spinrise continues to call it via HTTP — no re-architecting needed. If/when QuestPDF versions are ready, Spinrise can switch endpoints without touching Crystal Service.

---

## Support & Contact

| Issue | Contact | Channel |
|-------|---------|---------|
| Technical | Abinandan | abinandan.n@kalsofte.com |
| Infrastructure | Sasi | sasi@kalsofte.com |
| Deployment | Muthuvel | muthuvel@kalsofte.com |

---

**Document Version:** 1.0  
**Last Updated:** 22 July 2026  
**Next Review:** 30 September 2026
