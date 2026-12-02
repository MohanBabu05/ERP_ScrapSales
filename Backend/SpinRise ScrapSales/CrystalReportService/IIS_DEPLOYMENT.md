# IIS Deployment Guide — CrystalReportService

## App pool (critical settings)

Create a dedicated app pool `CrystalReportServicePool`:

| Setting | Value | Why |
|---|---|---|
| .NET CLR version | **v4.0** | .NET Framework 4.8. |
| Managed pipeline | **Integrated** | Web API attribute routing. |
| Enable 32-bit apps | **False** | Service targets x64; must match the 64-bit Crystal runtime. |
| Identity | `ApplicationPoolIdentity` (or a domain acct if using Integrated Security to SQL) | Least privilege. |
| **Recycling → Regular time interval** | **1740 min (29 h)** or off-hours fixed time | Crystal leaks native memory over time; scheduled recycle keeps it healthy. |
| **Recycling → Private memory limit** | **~2 GB** (e.g. `2000000` KB) | Recycle before a leak degrades the box. |
| Idle time-out | 0 (or high) | Avoid cold-start Crystal init on the first request after idle. |
| Load user profile | **True** | Crystal needs a writable temp/user profile. |

## Site

1. Add a Site `CrystalReportService`, app pool `CrystalReportServicePool`, physical path = the deploy folder.
2. **Binding: `http` on `127.0.0.1:5051` only** (localhost). Do **not** add a `*:5051` or public binding.
3. Grant the app pool identity **Modify** on the `Logs\` and `Temp\` folders, and **Read & Execute** on `ReportsRoot`.

## WebDAV (must remove — known Spinrise defect #3)

`Web.config` already removes `WebDAVModule` + the `WebDAV` handler. If a `PUT`/`DELETE`-style
verb ever returns **405**, confirm WebDAV is uninstalled or disabled for this site. (This
service only uses `GET`/`POST`, so it is unlikely to bite here, but the config guards it.)

## Firewall

No inbound rule for 5051 — it is localhost-only. Only the .NET 8 API (same box) calls it.

## Verify

```
GET http://localhost:5051/api/health → 200 { "status": "healthy", "crystalRuntime": "loaded" }
```

If **500.30** → check the Crystal runtime bitness (must be 64-bit) and the app pool is 64-bit.
If **503 unhealthy** → runtime not installed; see `RUNTIME_INSTALLATION.md`.
If **401.3 / access** → grant the app pool identity NTFS rights on `Logs`/`Temp`/`ReportsRoot`.
