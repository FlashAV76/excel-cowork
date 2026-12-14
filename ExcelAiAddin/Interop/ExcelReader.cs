using System;
using System.Collections.Generic;
using Excel = Microsoft.Office.Interop.Excel;
using ExcelAiAddin.Utils;

namespace ExcelAiAddin.Interop
{
    public static class ExcelReader
    {
        // No static/global Excel.Application reference: holding one keeps Excel
        // from exiting cleanly (see MS KB "Excel process still runs after
        // quitting"). Fetch the in-process Application on demand instead.
        private static Excel.Application GetApp()
        {
            try { return global::ExcelAiAddin.Globals.ThisAddIn?.Application; }
            catch { return null; }
        }

        public static Dictionary<string, object> ReadRange(string rangeAddress, bool includeFormulas, bool includeStyles)
        {
            var result = new Dictionary<string, object>();
            try
            {
                var app = GetApp();
                var worksheet = (Excel.Worksheet)app.ActiveSheet;
                var range = worksheet.Range[rangeAddress];

                var value = range.Value2;
                result["values"] = ConvertToJaggedArray(value);

                if (includeFormulas)
                    result["formulas"] = ConvertToJaggedArray(range.Formula);

                if (includeStyles)
                    result["styles"] = ExtractStyles(range);

                result["address"] = range.Address;
                result["rowCount"] = range.Rows.Count;
                result["columnCount"] = range.Columns.Count;
            }
            catch (Exception ex)
            {
                LogManager.Error("ReadRange failed", ex);
                result["error"] = ex.Message;
            }
            return result;
        }

        public static Dictionary<string, object> GetFormats(string rangeAddress)
        {
            var result = new Dictionary<string, object>();
            try
            {
                var app = GetApp();
                var worksheet = (Excel.Worksheet)app.ActiveSheet;
                var range = worksheet.Range[rangeAddress];
                result["formats"] = ExtractStyles(range);
            }
            catch (Exception ex)
            {
                LogManager.Error("GetFormats failed", ex);
                result["error"] = ex.Message;
            }
            return result;
        }

        public static Dictionary<string, object> GetFormulas(string rangeAddress)
        {
            var result = new Dictionary<string, object>();
            try
            {
                var app = GetApp();
                var worksheet = (Excel.Worksheet)app.ActiveSheet;
                var range = worksheet.Range[rangeAddress];
                result["formulas"] = ConvertToJaggedArray(range.Formula);
            }
            catch (Exception ex)
            {
                LogManager.Error("GetFormulas failed", ex);
                result["error"] = ex.Message;
            }
            return result;
        }

        private static object[][] ConvertToJaggedArray(object value)
        {
            if (value == null) return new object[][] { };

            if (value is object[,] array2d)
            {
                int rows = array2d.GetLength(0);
                int cols = array2d.GetLength(1);
                var result = new object[rows][];
                for (int i = 0; i < rows; i++)
                {
                    result[i] = new object[cols];
                    for (int j = 0; j < cols; j++)
                        result[i][j] = array2d[i + 1, j + 1] ?? "";
                }
                return result;
            }

            return new object[][] { new object[] { value?.ToString() ?? "" } };
        }

        private static Dictionary<string, object> ExtractStyles(Excel.Range range)
        {
            var styles = new Dictionary<string, object>();
            try
            {
                styles["font"] = new Dictionary<string, object>
                {
                    ["bold"] = range.Font.Bold,
                    ["italic"] = range.Font.Italic,
                    ["size"] = range.Font.Size,
                    ["name"] = range.Font.Name,
                    ["color"] = range.Font.Color?.ToString()
                };
                styles["fill"] = new Dictionary<string, object>
                {
                    ["color"] = range.Interior.Color?.ToString(),
                    ["pattern"] = range.Interior.Pattern?.ToString()
                };
                styles["alignment"] = new Dictionary<string, object>
                {
                    ["horizontal"] = range.HorizontalAlignment?.ToString(),
                    ["vertical"] = range.VerticalAlignment?.ToString(),
                    ["wrapText"] = range.WrapText
                };
                styles["border"] = new Dictionary<string, object>
                {
                    ["weight"] = range.Borders.LineStyle?.ToString()
                };
                styles["numberFormat"] = range.NumberFormat?.ToString();
            }
            catch { }
            return styles;
        }
        public static string CopyRangeAsImage(string rangeAddress, string outputPath)
        {
            return StaHelper.Invoke(() =>
            {
                try
                {
                    var app = GetApp();
                    var ws = (Excel.Worksheet)app.ActiveSheet;
                    var range = ws.Range[rangeAddress];

                    range.CopyPicture(Excel.XlPictureAppearance.xlScreen,
                        Excel.XlCopyPictureFormat.xlBitmap);

                    var img = System.Windows.Forms.Clipboard.GetImage();
                    if (img == null) return "Failed: clipboard image is null";

                    img.Save(outputPath, System.Drawing.Imaging.ImageFormat.Png);
                    return $"ok:{outputPath}";
                }
                catch (Exception ex)
                {
                    LogManager.Error("CopyRangeAsImage failed", ex);
                    return $"error:{ex.Message}";
                }
            });
        }
    }
}
