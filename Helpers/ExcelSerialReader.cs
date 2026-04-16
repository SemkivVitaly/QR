using System;
using System.Collections.Generic;
using System.IO;
using System.Runtime.InteropServices;
using Excel = Microsoft.Office.Interop.Excel;

namespace QRPrint.Helpers
{
    /// <summary>Чтение серийных номеров из первого столбца листа Excel (сверху вниз).</summary>
    public static class ExcelSerialReader
    {
        /// <summary>Читает непустые значения из столбца A первого листа.</summary>
        public static List<string> ReadSerialsFromFirstColumn(string excelPath)
        {
            if (string.IsNullOrWhiteSpace(excelPath) || !File.Exists(excelPath))
                throw new FileNotFoundException("Файл Excel не найден.", excelPath);

            var result = new List<string>();
            Excel.Application app = null;
            Excel.Workbook workbook = null;
            Excel.Worksheet sheet = null;

            try
            {
                app = new Excel.Application();
                app.Visible = false;
                app.DisplayAlerts = false;

                workbook = app.Workbooks.Open(
                    excelPath,
                    Type.Missing, Type.Missing, Type.Missing, Type.Missing,
                    Type.Missing, Type.Missing, Type.Missing, Type.Missing,
                    Type.Missing, Type.Missing, Type.Missing, Type.Missing,
                    Type.Missing, Type.Missing);

                sheet = (Excel.Worksheet)workbook.Sheets[1];

                var bottom = (Excel.Range)sheet.Cells[sheet.Rows.Count, 1];
                var lastUsed = bottom.End[Excel.XlDirection.xlUp];
                int lastRow = Math.Max(1, lastUsed.Row);

                Marshal.ReleaseComObject(lastUsed);
                Marshal.ReleaseComObject(bottom);

                for (int row = 1; row <= lastRow; row++)
                {
                    var cell = (Excel.Range)sheet.Cells[row, 1];
                    try
                    {
                        object raw = cell.Value2;
                        if (raw == null)
                            continue;

                        string text = raw.ToString().Trim();
                        if (text.Length > 0)
                            result.Add(text);
                    }
                    finally
                    {
                        Marshal.ReleaseComObject(cell);
                    }
                }
            }
            finally
            {
                if (sheet != null)
                    Marshal.ReleaseComObject(sheet);

                if (workbook != null)
                {
                    workbook.Close(false);
                    Marshal.ReleaseComObject(workbook);
                }

                if (app != null)
                {
                    app.Quit();
                    Marshal.ReleaseComObject(app);
                }
            }

            return result;
        }
    }
}
