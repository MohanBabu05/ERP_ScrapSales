# API Documentation

Two endpoints matter. The **Spinrise .NET 8 endpoint** is what React calls; the **Crystal
service endpoint** is the internal one it forwards to (localhost-only).

---

## 1. Spinrise API — `POST /api/v1/reports/render` (call this from React)

- **Auth:** required (JWT bearer, same as every Spinrise endpoint).
- **Database:** taken from the caller's token server-side; a `database` field in the body is ignored (isolation).

### Request body
```json
{
  "reportPath": "Service Po/Report/Datewise/Periodical Report (SP -KSP_INVY_SERVICEPOREG_DTWISE).rpt",
  "parameters": {
    "@DIVCODE": "01",
    "@FDATE": "2026/04/01",
    "@TDATE": "2026/07/20",
    "@FSUPP": "",
    "@TSUPP": "zzzzzzzzzz"
  },
  "exportFormat": "Pdf"
}
```

> **Date format:** pass `@FDATE`/`@TDATE` exactly as the VB6 screen passes them
> (analysis indicates `yyyy/MM/dd`). Supplier range: for "all suppliers" use the same
> lower/upper sentinels VB6 uses. See `CrystalReport_Analysis.md` §3 (risks R3/R4).

### Responses
| Status | Body | Meaning |
|---|---|---|
| `200` | `application/pdf` (binary) | The rendered report. |
| `400` | `ApiResponse.Fail` | Missing `reportPath`, or an upstream `MISSING_PARAMETER` / `INVALID_PARAMETER` / `INVALID_REPORT_PATH`. |
| `401` | — | No/expired token. |
| `500` | `ApiResponse.Fail` | Upstream load/export/runtime error (message carries the upstream code). |

### React usage (existing Print button — no UI redesign)
```ts
const res = await api.post('/api/v1/reports/render',
  { reportPath, parameters }, { responseType: 'blob' });
const url = URL.createObjectURL(res.data);
window.open(url);            // or trigger a download
```

---

## 2. CrystalReportService — `POST /api/report/render` (internal, localhost)

Identical body shape. Returns the document directly, or a structured error.

### Success
`200 OK`, `Content-Type: application/pdf`, `Content-Disposition: inline; filename="...pdf"`, body = bytes.

### Error body
```json
{ "code": "REPORT_NOT_FOUND", "message": "Report not found: '...'." }
```

| Code | HTTP | Cause |
|---|---|---|
| `INVALID_REPORT_PATH` | 400 | Empty, rooted, non-`.rpt`, or escapes ReportsRoot. |
| `REPORT_NOT_FOUND` | 404 | No such `.rpt` under ReportsRoot. |
| `MISSING_PARAMETER` | 400 | A required report parameter was not supplied and has no default. |
| `INVALID_PARAMETER` | 400 | A value could not be converted to the parameter's type; or bad `ExportFormat`. |
| `DB_LOGIN_FAILED` | 502 | Logon override failed against SQL Server. |
| `REPORT_LOAD_FAILED` | 500 | The `.rpt` could not be loaded. |
| `EXPORT_FAILED` | 500 | Export step failed. |
| `CRYSTAL_RUNTIME_ERROR` | 500 | Unclassified Crystal runtime error. |
| `SERVICE_BUSY` | 503 | No concurrency slot within the timeout — safe to retry. |

### `GET /api/health`
```json
{ "status": "healthy", "crystalRuntime": "loaded", "timeUtc": "2026-07-21T..." }
```

---

## Adding a new report (the whole process)

1. Copy `MyReport.rpt` under `ReportsRoot` (e.g. `Purchase/Report/.../MyReport.rpt`).
2. Call `/api/v1/reports/render` with that relative `reportPath` and the report's parameters.
3. Done — no code change.
