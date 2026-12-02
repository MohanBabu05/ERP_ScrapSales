using System;
using System.IO;
using System.Threading;
using CrystalDecisions.CrystalReports.Engine;
using CrystalDecisions.Shared;
using CrystalReportService.Config;
using CrystalReportService.Helpers;
using CrystalReportService.Models;
using CrystalReportService.Services.Exceptions;
using Serilog;

namespace CrystalReportService.Services
{
    /// <summary>
    /// The generic Crystal rendering engine. Completely report-agnostic:
    ///   1. locate the .rpt            (IReportLocator)
    ///   2. acquire a concurrency slot (IReportConcurrencyGate)
    ///   3. load the report
    ///   4. apply DB logon to all tables + subreports
    ///   5. bind parameters read from the report itself
    ///   6. export to the requested format as a byte[]
    ///   7. ALWAYS Close() + Dispose() the ReportDocument
    /// Adding a new report = drop the .rpt under ReportsRoot. No code change.
    /// </summary>
    public sealed class CrystalReportEngine : IReportEngine
    {
        private readonly CrystalServiceOptions _options;
        private readonly IReportLocator _locator;
        private readonly IReportConcurrencyGate _gate;
        private readonly ILogger _log = Log.ForContext<CrystalReportEngine>();

        public CrystalReportEngine(
            CrystalServiceOptions options,
            IReportLocator locator,
            IReportConcurrencyGate gate)
        {
            _options = options;
            _locator = locator;
            _gate = gate;
        }

        public RenderResult Render(RenderRequest request)
        {
            if (request == null)
                throw CrystalRenderException.InvalidParameter("request", "body was empty.");

            // The catalog this render targets, resolved ONCE here so report lookup and
            // logon can never disagree about which database is in play. Blank means the
            // caller did not override, so the configured default applies -- the same rule
            // CrystalLogonApplier uses, and passing the resolved name to it is a no-op.
            var database = string.IsNullOrWhiteSpace(request.Database)
                ? _options.Db.Database
                : request.Database.Trim();

            var absolutePath = _locator.Resolve(request.ReportPath, database);
            var export = ExportFormatMap.Resolve(
                string.IsNullOrWhiteSpace(request.ExportFormat) ? _options.DefaultExportFormat : request.ExportFormat);

            using (_gate.Acquire())
            {
                // Retries a specific, observed-transient Crystal COM failure class: "Failed to
                // load database information" raised from inside ExportToStream despite Load and
                // Logon having already succeeded on the SAME ReportDocument. Confirmed transient
                // (not a schema/config problem) by repeated pass/fail/pass cycles for the exact
                // same .rpt, minutes apart, with no code or data change in between -- see
                // Logs\crystal-report-service-*.log, e.g. 16-Aug-2026 and 19-Aug-2026. Each retry
                // uses a BRAND NEW ReportDocument (never reused after a failed attempt) since the
                // failure may leave the COM object's internal session state unusable.
                var maxAttempts = Math.Max(1, _options.RenderRetryCount + 1);
                for (var attempt = 1; attempt <= maxAttempts; attempt++)
                {
                    try
                    {
                        return RenderOnce(request, absolutePath, export, database);
                    }
                    catch (CrystalRenderException cre) when (attempt < maxAttempts && IsTransient(cre))
                    {
                        _log.Warning(cre,
                            "Transient Crystal render failure [{Code}] on attempt {Attempt}/{MaxAttempts} for {Report} -- retrying",
                            cre.Code, attempt, maxAttempts, request.ReportPath);
                        Thread.Sleep(_options.RenderRetryDelayMilliseconds);
                    }
                }

                // Unreachable: every loop iteration either returns (success) or lets the final
                // attempt's exception propagate uncaught (the `when` guard is false once
                // attempt == maxAttempts, so the catch clause above simply does not fire for it).
                throw new InvalidOperationException("Render retry loop exited without returning or throwing.");
            }
        }

        /// <summary>One full Load -> Logon -> Bind -> Export attempt against a fresh ReportDocument.</summary>
        private RenderResult RenderOnce(RenderRequest request, string absolutePath, ExportSpec export, string database)
        {
            var report = new ReportDocument();
            try
            {
                // 3. Load
                try { report.Load(absolutePath, OpenReportMethod.OpenReportByTempCopy); }
                catch (Exception ex) { throw CrystalRenderException.ReportLoadFailed(request.ReportPath, ex); }

                // 4. Logon (main + subreports)
                try { CrystalLogonApplier.Apply(report, _options.Db, database); }
                catch (CrystalRenderException) { throw; }
                catch (Exception ex) { throw CrystalRenderException.DatabaseLoginFailed(ex); }

                // 4b. Force a live re-query (30-Aug-2026 investigation, confirmed live
                // against JAT/JatSpinDemo/Sivadharshini). A .rpt saved with "Save Data
                // With Report" carries an embedded snapshot of whatever it last previewed
                // against at design time; ExportToStream() alone re-uses that snapshot and
                // silently ignores the LogOnInfo/Database override, the RecordSelectionFormula
                // override, and bound Parameters -- every report showed whichever company/
                // data was live the last time it was saved in Designer, regardless of which
                // company actually requested it. VerifyDatabase() forces Crystal to
                // re-validate the schema against the CURRENT logon, which triggers a live
                // requery on export instead of replaying the saved snapshot.
                //
                // MUST run before parameter binding, not after: VerifyDatabase() resets the
                // report's ParameterFields' current values, so binding first and verifying
                // second throws ParameterFieldCurrentValueException ("Missing parameter
                // values") on export for every SP-bound report (found empirically -- 6 of 9
                // reports tested failed 500 EXPORT_FAILED until this was reordered).
                //
                // FAILS SOFT, deliberately, unlike every other step here: confirmed
                // 30-Aug-2026 that VerifyDatabase() throws a hard, CONSISTENT (not transient --
                // retried 3x, failed 3x) CrystalDecisions...LogOnException ("Log on failed. No
                // error.") for a report with a stored-procedure-bound SUBREPORT whose Location
                // rewrite CrystalLogonApplier correctly skips (a bare "Name;1" reference, no
                // wrapping Proc()) -- e.g. "Purchase Order List/datewise.rpt" -> subreport
                // "DWAbs.rpt" -> table "KSP_POLIST_DATEWISE;1". ApplyLogOnInfo alone (no
                // Location rewrite) was already enough for this exact report to render SOMETHING
                // pre-this-fix (with saved-data staleness, the very bug this step exists to
                // close) -- turning that into a hard 502 for every caller of this one report
                // would be a worse regression than the staleness it replaces. So: try the live
                // requery: apply it if it works, and if VerifyDatabase() itself fails, log a
                // warning and fall back to the OLD behaviour (skip live-requery, export
                // whatever LogOnInfo + saved/cached data produces) for this render only, rather
                // than aborting it. Every other report tested (8 of 9) verifies cleanly.
                try { report.VerifyDatabase(); }
                catch (Exception ex)
                {
                    _log.Warning(ex,
                        "CrystalReportEngine: VerifyDatabase() failed for {Report} -- falling back to LogOnInfo-only " +
                        "(pre-fix) behaviour for this render. This report may show stale/incorrect-company data until " +
                        "the underlying subreport logon issue is fixed; see the 30-Aug-2026 investigation notes.",
                        request.ReportPath);
                }

                // 5. Parameters (read from the report, supplied from the request)
                CrystalParameterBinder.Bind(report, request.Parameters);

                // 5b. Optional record-selection-formula override -- for the rare
                // report that declares no filtering ParameterFields at all (its
                // selection is a literal value baked into the .rpt). No-op when
                // not supplied; every other report is unaffected.
                if (!string.IsNullOrWhiteSpace(request.RecordSelectionFormula))
                {
                    try { report.RecordSelectionFormula = request.RecordSelectionFormula; }
                    catch (Exception ex) { throw CrystalRenderException.InvalidParameter("recordSelectionFormula", ex.Message); }
                }

                // 5c. Optional formula-field text overrides. Unknown names are skipped with a
                // warning -- a caption must never take the report down.
                if (request.Formulas != null && request.Formulas.Count > 0)
                    ApplyFormulas(report, request.Formulas, request.ReportPath);

                // 6. Export
                byte[] bytes;
                try
                {
                    using (var stream = report.ExportToStream(export.Format))
                    using (var memory = new MemoryStream())
                    {
                        stream.CopyTo(memory);
                        bytes = memory.ToArray();
                    }
                }
                catch (ParameterFieldCurrentValueException ex)
                {
                    // Crystal saying "Missing parameter values" is a 400, not a 500: the caller
                    // omitted a value the report genuinely needs. Classified separately so it
                    // does NOT hit IsTransient()'s retry loop below (it never self-resolves --
                    // see CrystalRenderException.MissingParameterValues) and so the API surfaces
                    // something actionable instead of the generic "Failed to export the report",
                    // which is indistinguishable from the real transient COM class and cannot be
                    // told apart without reading this service's own log on the render host.
                    throw CrystalRenderException.MissingParameterValues(DeclaredParameterNames(report), ex);
                }
                catch (Exception ex) { throw CrystalRenderException.ExportFailed(ex); }

                var fileName = Path.GetFileNameWithoutExtension(absolutePath) + export.Extension;
                _log.Information("Rendered {Report} ({Bytes} bytes, {Format})",
                    request.ReportPath, bytes.Length, export.Format);

                return new RenderResult(bytes, export.ContentType, fileName);
            }
            catch (CrystalRenderException)
            {
                throw; // already typed + logged at the controller boundary
            }
            catch (Exception ex)
            {
                // Anything the Crystal runtime throws that we did not classify above.
                throw CrystalRenderException.RuntimeFailure(ex);
            }
            finally
            {
                // 7. The single most important lines in the whole service:
                //    without them the report-processing job limit is exhausted under load.
                try { report.Close(); } catch { /* best-effort */ }
                try { report.Dispose(); } catch { /* best-effort */ }
            }
        }

        /// <summary>
        /// Which CrystalRenderException codes are worth retrying. EXPORT_FAILED/
        /// REPORT_LOAD_FAILED/DB_LOGIN_FAILED have all been observed as this same transient
        /// COM flakiness (a fresh attempt succeeds with no change in between). Deliberately
        /// excludes the genuinely permanent codes -- REPORT_NOT_FOUND, INVALID_REPORT_PATH,
        /// MISSING_PARAMETER, INVALID_PARAMETER (a retry cannot fix a bad request), and
        /// SERVICE_BUSY (already has its own acquire-timeout backoff via the concurrency gate).
        /// </summary>
        private static bool IsTransient(CrystalRenderException cre) =>
            cre.Code == "EXPORT_FAILED" || cre.Code == "REPORT_LOAD_FAILED" || cre.Code == "DB_LOGIN_FAILED";

        /// <summary>
        /// The report's own non-linked parameter names, for the MISSING_PARAMETER message.
        /// Linked subreport parameters are excluded for the same reason CrystalParameterBinder
        /// skips them -- the engine fills those itself and a caller must never supply them.
        /// Best-effort: diagnostics must never turn into a second failure.
        /// </summary>
        private static string DeclaredParameterNames(ReportDocument report)
        {
            try
            {
                var names = new System.Collections.Generic.List<string>();
                foreach (ParameterFieldDefinition def in report.DataDefinition.ParameterFields)
                {
                    if (!def.IsLinked())
                        names.Add(def.Name);
                }
                return names.Count > 0 ? string.Join(", ", names) : "(none declared)";
            }
            catch
            {
                return "(unavailable)";
            }
        }

        private void ApplyFormulas(ReportDocument report, System.Collections.Generic.IDictionary<string, string> formulas, string reportPath)
        {
            foreach (var kv in formulas)
            {
                var name = (kv.Key ?? string.Empty).Trim().TrimStart('@');
                FormulaFieldDefinition field = null;
                foreach (FormulaFieldDefinition f in report.DataDefinition.FormulaFields)
                {
                    if (string.Equals(f.Name.TrimStart('@'), name, StringComparison.OrdinalIgnoreCase)) { field = f; break; }
                }
                if (field == null)
                {
                    _log.Warning("CrystalReportEngine: formula {Formula} not found in {Report}; ignored.", kv.Key, reportPath);
                    continue;
                }
                try { field.Text = kv.Value ?? string.Empty; }
                catch (Exception ex)
                {
                    _log.Warning(ex, "CrystalReportEngine: could not set formula {Formula} in {Report}; ignored.", kv.Key, reportPath);
                }
            }
        }
    }
}
