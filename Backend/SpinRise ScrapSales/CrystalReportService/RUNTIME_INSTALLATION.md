# SAP Crystal Reports Runtime — Installation Guide

The `CrystalReportService` needs the SAP Crystal Reports runtime installed on the machine
where it runs (dev and server). This is what actually executes the `.rpt` files.

## 1. Which package

**"SAP Crystal Reports, version for Visual Studio" (CR for VS)** — the runtime is **free**
to install and distribute for *executing/exporting* existing reports. You do **not** need a
paid Crystal Reports Designer licence just to render `.rpt` files.

- Download: SAP's "Crystal Reports, developer version for Microsoft Visual Studio" page
  (SAP note 2660130 lists current SP downloads).
- Install the **64-bit runtime MSI**: `CRRuntime_64bit_13_0_xx.msi` (latest SP; SP35+ recommended
  for Windows Server 2022 support). Match the bitness to the IIS app pool (this service targets **x64**).

## 2. Dev machine (to build)

To **compile** `CrystalReportService`, install the SDK (not just the runtime):
- **SAP Crystal Reports for Visual Studio** setup (`CRforVS_13_0_xx.exe`) — installs the
  `CrystalDecisions.*` assemblies into the GAC so the project's `<Reference>` entries resolve.
- **.NET Framework 4.8 Developer Pack** (targeting pack).
- **Visual Studio 2022** or **Build Tools for Visual Studio 2022** (MSBuild).

## 3. Server (to run)

Install only the **64-bit runtime MSI** (`CRRuntime_64bit_13_0_xx.msi`). No SDK needed on the server.

## 4. Verify the runtime is present

After deploy, hit the health probe:

```
GET http://localhost:5051/api/health
→ 200 { "status": "healthy", "crystalRuntime": "loaded" }
```

If it returns `503 { "crystalRuntime": "unavailable" }`, the runtime is missing or the wrong
bitness — reinstall the 64-bit MSI and recycle the app pool.

## 5. Print-job limit (only if you hit it)

Under heavy load Crystal may raise *"The maximum report processing jobs limit … has been
reached."* The service already guards this two ways (bounded concurrency + guaranteed
`Dispose`). If you still hit it, raise the registry limit:

```
HKEY_LOCAL_MACHINE\SOFTWARE\SAP BusinessObjects\Suite XI 4.0\Report Application Server\
  InprocServer\PrintJobLimit   (DWORD)  = -1   (unlimited; default is 75)
```

Recycle the app pool after changing it.

## 6. Assembly reference paths (if they don't resolve)

If MSBuild can't find `CrystalDecisions.*`, they are either not installed or in a non-standard
GAC path. Fix the `<HintPath>`/reference entries in `CrystalReportService.csproj` — **no source
code changes**. Typical GAC location: `C:\Windows\Microsoft.NET\assembly\GAC_MSIL\CrystalDecisions.*`.
