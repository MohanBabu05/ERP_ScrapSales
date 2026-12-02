using System;
using CrystalDecisions.Shared;
using CrystalReportService.Services.Exceptions;

namespace CrystalReportService.Helpers
{
    /// <summary>
    /// Maps the request's ExportFormat string to Crystal's ExportFormatType plus the
    /// HTTP content-type and file extension. PDF is wired now; Excel/Word/Csv are
    /// listed so adding them later is a data change here, not an architecture change.
    /// </summary>
    public static class ExportFormatMap
    {
        public static ExportSpec Resolve(string format)
        {
            switch ((format ?? "Pdf").Trim().ToLowerInvariant())
            {
                case "pdf":
                    return new ExportSpec(ExportFormatType.PortableDocFormat, "application/pdf", ".pdf");
                case "excel":
                case "xls":
                    return new ExportSpec(ExportFormatType.Excel, "application/vnd.ms-excel", ".xls");
                case "xlsx":
                    return new ExportSpec(ExportFormatType.ExcelWorkbook,
                        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", ".xlsx");
                case "word":
                case "doc":
                    return new ExportSpec(ExportFormatType.WordForWindows, "application/msword", ".doc");
                case "csv":
                    return new ExportSpec(ExportFormatType.CharacterSeparatedValues, "text/csv", ".csv");
                default:
                    throw CrystalRenderException.InvalidParameter("ExportFormat",
                        $"'{format}' is not a supported export format.");
            }
        }
    }

    public sealed class ExportSpec
    {
        public ExportSpec(ExportFormatType format, string contentType, string extension)
        {
            Format = format;
            ContentType = contentType;
            Extension = extension;
        }

        public ExportFormatType Format { get; }
        public string ContentType { get; }
        public string Extension { get; }
    }
}
