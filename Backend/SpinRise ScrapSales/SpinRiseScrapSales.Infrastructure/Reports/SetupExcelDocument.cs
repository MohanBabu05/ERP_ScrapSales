using OfficeOpenXml;
using OfficeOpenXml.Style;

namespace SpinRiseScrapSales.Infrastructure.Reports
{
    // One Excel export for every Scrap Sales Setup master — same layout as Spinrise's
    // StoreSetupExcelDocument (Spinrise.Reports): "<Title> Listing" title row, S.No.,
    // bold header row, auto-fitted columns. Same library and version (EPPlus 4.5.3.3).
    public static class SetupExcelDocument
    {
        public static byte[] Generate(string title, IReadOnlyList<string> headers, IEnumerable<object?[]> rows)
        {
            using var package = new ExcelPackage();
            var sheet = package.Workbook.Worksheets.Add(title);
            var cols = headers.Count + 1;

            sheet.Cells[1, 1].Value = $"{title} Listing";
            using (var titleRange = sheet.Cells[1, 1, 1, cols])
            {
                titleRange.Merge = true;
                titleRange.Style.Font.Bold = true;
                titleRange.Style.Font.Size = 14;
                titleRange.Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;
            }

            const int headerRow = 3;
            sheet.Cells[headerRow, 1].Value = "S.No.";
            for (var c = 0; c < headers.Count; c++)
                sheet.Cells[headerRow, c + 2].Value = headers[c];
            sheet.Cells[headerRow, 1, headerRow, cols].Style.Font.Bold = true;

            var row = headerRow + 1;
            var sno = 1;
            foreach (var cells in rows)
            {
                sheet.Cells[row, 1].Value = sno++;
                for (var c = 0; c < cells.Length; c++)
                    sheet.Cells[row, c + 2].Value = cells[c];
                row++;
            }

            sheet.Cells[sheet.Dimension.Address].AutoFitColumns();
            return package.GetAsByteArray();
        }
    }
}
