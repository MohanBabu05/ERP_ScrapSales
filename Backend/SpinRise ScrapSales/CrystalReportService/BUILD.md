# Build Guide — CrystalReportService (verified 21-Jul-2026)

The project **compiles cleanly on this machine.** Everything it needs is already installed:

| Requirement | Status on this box |
|---|---|
| Visual Studio 2026 (v18) Community | ✅ `C:\Program Files\Microsoft Visual Studio\18\Community` |
| Full MSBuild | ✅ `...\18\Community\MSBuild\Current\Bin\MSBuild.exe` |
| .NET Framework 4.8 targeting pack | ✅ present |
| SAP Crystal Reports runtime + `CrystalDecisions.*` | ✅ in GAC, `13.0.2000.0` (SP19, installed 25-Sep-2026). Any 13.x works at run time — see below |

## Recommended: build in Visual Studio

1. Open `Development\Backend\Spinrise.slnx` in Visual Studio 2026.
2. Right-click **CrystalReportService** → **Build**. VS restores NuGet + resolves `VSToolsPath` automatically.

That's it — VS handles restore and the web-targets path for you.

## Command line (exact verified commands)

MSBuild.exe needs two things set that VS provides automatically: **`SolutionDir`** (so packages.config
restores to `Development\Backend\packages`) and **`VSToolsPath`** (so the web-application targets resolve).

```powershell
$msbuild  = "C:\Program Files\Microsoft Visual Studio\18\Community\MSBuild\Current\Bin\MSBuild.exe"
$vstools  = "C:\Program Files\Microsoft Visual Studio\18\Community\MSBuild\Microsoft\VisualStudio\v18.0"
$slnDir   = "D:\SpinriseV2\Development\Backend\"       # trailing backslash required
$proj     = "D:\SpinriseV2\Development\Backend\CrystalReportService\CrystalReportService.csproj"

# 1. Restore NuGet (packages.config style)
& $msbuild $proj -t:restore -p:RestorePackagesConfig=true -p:SolutionDir=$slnDir

# 2. Build
& $msbuild $proj -p:Configuration=Release -p:SolutionDir=$slnDir -p:VSToolsPath=$vstools
```

Output: `CrystalReportService\bin\CrystalReportService.dll` (+ dependency DLLs).

## NuGet package set (pinned, restored to `Development\Backend\packages\`)

| Package | Version | Note |
|---|---|---|
| Microsoft.AspNet.WebApi(.Core/.WebHost/.Client) | **5.2.9** | Client has no 5.3.0 — whole stack pinned to the consistent 5.2.9 set |
| Newtonsoft.Json | 13.0.3 | |
| Microsoft.Extensions.DependencyInjection(.Abstractions) | 8.0.0 | |
| **Microsoft.Bcl.AsyncInterfaces** | 8.0.0 | required transitively by MEDI 8 on net48 (`IAsyncDisposable`); packages.config needs it listed explicitly |
| Serilog / Serilog.Sinks.File / Serilog.Sinks.Console | 3.1.1 / 5.0.0 / 5.0.1 | Sinks.File reference uses the `net45` lib folder (it has no net471) |

The `CrystalDecisions.*` references are built against `13.0.2000.0` (HintPath `lib\CR_13.0.2000.0\`,
`Private=False`) and load from the host's GAC at run time. Hosts differ (internal server / dev =
`13.0.2000.0`, Cheran = `13.0.4000.0`), so the service carries **no Crystal binding redirect**;
`Infrastructure/CrystalAssemblyResolver.cs` loads whichever 13.x the host has. Never add a Crystal
redirect to `Web.config`: a redirect is unconditional, and the 10-Sep-2026 one to `13.0.4000.0` took every
`13.0.2000.0` host down (root-caused 25-Sep-2026). `GET /api/health` reports the loaded `crystalVersion`.

## If it ever fails to build

| Symptom | Fix |
|---|---|
| `No solution found. Restore against a solution or pass /p:SolutionDir` | Add `-p:SolutionDir="D:\SpinriseV2\Development\Backend\\"` (trailing `\`). |
| `Microsoft.WebApplication.targets was not found` | Add `-p:VSToolsPath="...\Community\MSBuild\Microsoft\VisualStudio\v18.0"`. |
| `Unable to find version 'x' of package …` | The pinned version doesn't exist — pick the nearest real version, update **both** packages.config and the csproj HintPath. |
| `CrystalDecisions… could not be found` (build) | The build uses `lib\CR_13.0.2000.0\` — confirm that folder is present. At run time any installed 13.x is fine; if `/api/health` returns 503 `crystalRuntime unavailable`, the host has no 13.x runtime — install the 64-bit SAP Crystal runtime. |
| `IAsyncDisposable … not referenced` | Microsoft.Bcl.AsyncInterfaces missing — it must be in packages.config + a csproj `<Reference>`. |
