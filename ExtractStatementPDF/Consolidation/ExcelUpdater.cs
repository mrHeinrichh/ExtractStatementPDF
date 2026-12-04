using OfficeOpenXml;
using System.Globalization;
using System.Text.RegularExpressions;

namespace ExtractStatementPDF.Consolidation
{
    public class ExcelUpdater
    {
        public const string DefaultWorkbookPath = "G:\\.shortcut-targets-by-id\\1VLaMf4DXM2APBuWDeKAJW_sNUkXgk7tk\\Plastilens\\05 - Testing\\SOA\\SOA Results.xlsx";

        private readonly string _workbookPath;

        public ExcelUpdater(string? workbookPath = null)
        {
            ExcelPackage.License.SetNonCommercialPersonal("Aaron del Rosario");
            _workbookPath = workbookPath ?? DefaultWorkbookPath;
        }

        // Appends one row per statement. Returns true when the workbook had to be
        // created (it did not exist yet, or had no sheet).
        public bool Update(List<ConsolidatedStatement> statements)
        {
            if (statements.Count == 0) return false;

            var fileInfo = new FileInfo(_workbookPath);
            using var package = new ExcelPackage(fileInfo);

            // A missing workbook has no sheet: start one with a header row instead of
            // failing with "Sequence contains no elements".
            var ws = package.Workbook.Worksheets.FirstOrDefault();
            var created = ws == null;

            if (ws == null)
            {
                ws = package.Workbook.Worksheets.Add("SOA Results");
                WriteHeaders(ws);
            }

            var nextRow = GetNextRow(ws);

            foreach (var statement in statements)
            {
                // Rows 2 onwards are data: copy the previous data row's style and its
                // columns 2-3. With only the header row there is nothing to copy yet.
                var hasDataRowAbove = nextRow - 1 >= 2;

                if (hasDataRowAbove) ws.InsertRow(nextRow, 1, 2);

                ws.Cells[nextRow, 1].Value = NormalizeName(statement.Customer);

                if (hasDataRowAbove)
                {
                    ws.Cells[nextRow - 1, 2].Copy(ws.Cells[nextRow, 2]);
                    ws.Cells[nextRow - 1, 3].Copy(ws.Cells[nextRow, 3]);
                }

                ws.Cells[nextRow, 4].Value = ParseDate(statement.Month);
                ws.Cells[nextRow, 5].Value = statement.Period;
                ws.Cells[nextRow, 6].Value = statement.ARStatement.TotalNet();
                ws.Cells[nextRow, 7].Value = statement.RxOfficeStatement.TotalNet();
                ws.Cells[nextRow, 8].Value = statement.NetVariance();
                ws.Cells[nextRow, 9].Value = statement.CumulativeVariance();

                if (created) ws.Cells[nextRow, 4].Style.Numberformat.Format = "mmmm yyyy";

                nextRow++;
            }

            package.Save();
            return created;
        }

        private static void WriteHeaders(ExcelWorksheet ws)
        {
            string[] headers = ["Optical Name", "", "", "Month", "Period", "AR Net", "RxOffice Net", "Net Variance", "Cumulative Variance"];

            for (var column = 1; column <= headers.Length; column++)
            {
                ws.Cells[1, column].Value = headers[column - 1];
            }

            ws.Row(1).Style.Font.Bold = true;
        }

        private string NormalizeName(string input)
        {
            var text = Regex.Replace(input, "([a-z0-9])([A-Z])", "$1 $2");

            return text;
        }

        private DateTime ParseDate(string input)
        {
            if (DateTime.TryParseExact(input, "MMyyyy", CultureInfo.InvariantCulture, DateTimeStyles.None, out var date))
            {
                return date;
            }

            return DateTime.Today;
        }

        private int GetNextRow(ExcelWorksheet ws)
        {
            int nextRow = 1;

            if (ws.Dimension != null)
                nextRow = ws.Dimension.End.Row + 1;

            return nextRow;
        }
    }
}
