using System.Collections.Generic;

namespace CrystalReportService.Models
{
    /// <summary>
    /// Generic render request. Nothing here is report-specific — the same shape
    /// serves every .rpt in the ERP.
    /// </summary>
    public sealed class RenderRequest
    {
        /// <summary>
        /// Path to the .rpt RELATIVE to the configured ReportsRoot, using the
        /// Reports_Vb6 tree, e.g.
        /// "Service Po/Report/Datewise/Periodical Report (SP -KSP_INVY_SERVICEPOREG_DTWISE).rpt".
        /// Forward or back slashes both accepted.
        /// </summary>
        public string ReportPath { get; set; }

        /// <summary>
        /// Crystal parameter name -> value. Names match the report's parameters
        /// (e.g. "@DIVCODE"); with or without the leading '@' is accepted.
        /// A value may be a scalar (string/number/bool/date) or an array for
        /// multi-value parameters. Optional parameters may be omitted.
        /// </summary>
        public Dictionary<string, object> Parameters { get; set; } = new Dictionary<string, object>();

        /// <summary>
        /// Target database to override the report's saved logon. Optional —
        /// falls back to the configured default database.
        /// </summary>
        public string Database { get; set; }

        /// <summary>
        /// Optional raw Crystal record-selection-formula override, applied via
        /// ReportDocument.RecordSelectionFormula before export. Only needed for
        /// reports with ZERO declared ParameterFields whose selection is a
        /// literal hardcoded value baked into the .rpt (CrystalParameterBinder
        /// has nothing to bind for these — there is no {?Param} to receive a
        /// value). When set, this REPLACES the report's saved formula outright;
        /// when omitted/null, the report's own saved formula is left untouched,
        /// so this has zero effect on every other report. Caller is responsible
        /// for building valid Crystal formula syntax (e.g.
        /// "{TABLE.FIELD} = Date(2026,8,13)") — this is a pure passthrough, no
        /// validation or table/field knowledge lives here.
        /// </summary>
        public string RecordSelectionFormula { get; set; }

        /// <summary>
        /// Export format: "Pdf" (default), "Excel", "Word", "Csv". Optional.
        /// </summary>
        public string ExportFormat { get; set; }

        /// <summary>
        /// Optional Crystal formula-field overrides: formula name -> formula text, applied to
        /// the report's named FormulaField after parameters are bound and before export (e.g.
        /// a title or a filter caption). Names are matched case-insensitively, with or without
        /// a leading '@'. A name the report does not declare is ignored with a logged warning;
        /// it never fails the render. Omitted/null leaves every report untouched.
        /// </summary>
        public Dictionary<string, string> Formulas { get; set; }
    }
}
