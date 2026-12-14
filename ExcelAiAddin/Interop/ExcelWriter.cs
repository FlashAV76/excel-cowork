using System;
using System.Collections.Generic;
using Excel = Microsoft.Office.Interop.Excel;
using Office = Microsoft.Office.Core;
using ExcelAiAddin.Utils;

namespace ExcelAiAddin.Interop
{
    public static class ExcelWriter
    {
        // No static/global Excel.Application reference: holding one keeps Excel
        // from exiting cleanly. Fetch the in-process Application on demand.
        private static Excel.Application GetApp()
        {
            try { return global::ExcelAiAddin.Globals.ThisAddIn?.Application; }
            catch { return null; }
        }

        public static void WriteRange(string rangeAddress, object[][] values, bool asFormula = false)
        {
            try
            {
                var app = GetApp();
                var ws = (Excel.Worksheet)app.ActiveSheet;
                var range = ws.Range[rangeAddress];

                int rows = values.Length;
                int cols = values[0].Length;
                var array = new object[rows, cols];
                for (int i = 0; i < rows; i++)
                    for (int j = 0; j < cols; j++)
                        array[i, j] = values[i][j];

                var targetRange = range.Cells.get_Resize(rows, cols);
                if (asFormula)
                    targetRange.Formula = array;
                else
                    targetRange.Value2 = array;
            }
            catch (Exception ex)
            {
                LogManager.Error("WriteRange failed", ex);
                throw;
            }
        }

        public static void ApplyFormat(string rangeAddress, Dictionary<string, object> format)
        {
            try
            {
                var app = GetApp();
                var worksheet = (Excel.Worksheet)app.ActiveSheet;
                var range = worksheet.Range[rangeAddress];
                var font = range.Font;
                var interior = range.Interior;

                if (format.TryGetValue("fontName", out var fn))
                    font.Name = fn.ToString();
                if (format.TryGetValue("fontBold", out var bold))
                    font.Bold = Convert.ToBoolean(bold);
                if (format.TryGetValue("fontItalic", out var italic))
                    font.Italic = Convert.ToBoolean(italic);
                if (format.TryGetValue("fontSize", out var size))
                    font.Size = Convert.ToDouble(size);
                if (format.TryGetValue("fontColor", out var color))
                {
                    var ole = ColorStringToOle(color.ToString());
                    if (ole != null) font.Color = ole;
                }
                if (format.TryGetValue("fontUnderline", out var ul))
                    font.Underline = ParseUnderline(ul);
                if (format.TryGetValue("fontStrikethrough", out var st))
                    font.Strikethrough = Convert.ToBoolean(st);

                if (format.TryGetValue("fillColor", out var fill))
                {
                    var ole = ColorStringToOle(fill.ToString());
                    if (ole != null) interior.Color = ole;
                }
                if (format.TryGetValue("fillPattern", out var pat))
                    interior.Pattern = ParsePattern(pat);
                if (format.TryGetValue("fillPatternColor", out var pc))
                {
                    var ole = ColorStringToOle(pc.ToString());
                    if (ole != null) interior.PatternColor = ole;
                }

                if (format.TryGetValue("horizontalAlignment", out var ha))
                    range.HorizontalAlignment = ParseHAlign(ha);
                if (format.TryGetValue("verticalAlignment", out var va))
                    range.VerticalAlignment = ParseVAlign(va);
                if (format.TryGetValue("wrapText", out var wt))
                    range.WrapText = Convert.ToBoolean(wt);
                if (format.TryGetValue("indentLevel", out var il))
                    range.IndentLevel = Convert.ToInt32(il);

                if (format.TryGetValue("numberFormat", out var nf))
                    range.NumberFormat = nf.ToString();

                if (format.TryGetValue("columnWidth", out var cw))
                    range.ColumnWidth = Convert.ToDouble(cw);
                if (format.TryGetValue("rowHeight", out var rh))
                    range.RowHeight = Convert.ToDouble(rh);

                if (format.TryGetValue("border", out var borderObj))
                    ApplyBorder(range, borderObj);
                if (format.TryGetValue("borders", out var bordersObj))
                    ApplyBorders(range, bordersObj);
                if (format.TryGetValue("borderLineStyle", out var bls))
                    range.Borders.LineStyle = ParseBorderLineStyle(bls);
                if (format.TryGetValue("borderWeight", out var bw))
                    range.Borders.Weight = ParseBorderWeight(bw);
            }
            catch (Exception ex)
            {
                LogManager.Error("ApplyFormat failed", ex);
                throw;
            }
        }

        public static void ClearContents(string rangeAddress)
        {
            var app = GetApp();
            var ws = (Excel.Worksheet)app.ActiveSheet;
            ws.Range[rangeAddress].ClearContents();
        }

        public static void ClearFormats(string rangeAddress)
        {
            var app = GetApp();
            var ws = (Excel.Worksheet)app.ActiveSheet;
            ws.Range[rangeAddress].ClearFormats();
        }

        public static void AutoFit(string rangeAddress)
        {
            var app = GetApp();
            var ws = (Excel.Worksheet)app.ActiveSheet;
            ws.Range[rangeAddress].Columns.AutoFit();
            ws.Range[rangeAddress].Rows.AutoFit();
        }

        public static void MergeCells(string rangeAddress, bool merge)
        {
            var app = GetApp();
            var ws = (Excel.Worksheet)app.ActiveSheet;
            ws.Range[rangeAddress].Merge(merge);
        }

        public static List<Dictionary<string, object>> ExecuteActions(List<Dictionary<string, object>> actions)
        {
            var results = new List<Dictionary<string, object>>();
            foreach (var action in actions)
            {
                if (!action.ContainsKey("type"))
                {
                    results.Add(new Dictionary<string, object> { ["type"] = "unknown", ["status"] = "error", ["error"] = "missing type field" });
                    continue;
                }
                var result = new Dictionary<string, object> { ["type"] = action["type"] };
                try
                {
                    var range = action.ContainsKey("range") ? action["range"]?.ToString() : null;
                    switch (action["type"]?.ToString())
                    {
                        case "setValue":
                        case "write":
                            var val = action.ContainsKey("value") ? action["value"] : null;
                            if (val is object[][] arr)
                                WriteRange(range, arr);
                            else if (val is List<object> list)
                                WriteRange(range, new[] { list.ToArray() });
                            else
                                WriteRange(range, new[] { new[] { val?.ToString() ?? "" } });
                            result["status"] = "ok";
                            break;
                        case "setFormula":
                        case "formula":
                            var fVal = action.ContainsKey("value") ? action["value"] : null;
                            if (fVal is object[][] fArr)
                                WriteRange(range, fArr, true);
                            else if (fVal is List<object> fList)
                                WriteRange(range, new[] { fList.ToArray() }, true);
                            else
                                WriteRange(range, new[] { new[] { fVal?.ToString() ?? "" } }, true);
                            result["status"] = "ok";
                            break;
                        case "apply_format":
                        case "setFormat":
                        case "format":
                            if (action.TryGetValue("format", out var fmt))
                                ApplyFormat(range, fmt as Dictionary<string, object>);
                            result["status"] = "ok";
                            break;
                        case "setFont":
                            if (action.TryGetValue("font", out var font))
                                ApplyFormat(range, font as Dictionary<string, object>);
                            result["status"] = "ok";
                            break;
                        case "setFill":
                        case "setBackground":
                            if (action.TryGetValue("fill", out var fill))
                                ApplyFormat(range, new Dictionary<string, object> { ["fillColor"] = fill });
                            else if (action.TryGetValue("color", out var fc))
                                ApplyFormat(range, new Dictionary<string, object> { ["fillColor"] = fc });
                            result["status"] = "ok";
                            break;
                        case "setBorder":
                        case "border":
                        case "borders":
                            if (action.TryGetValue("border", out var b))
                                ApplyFormat(range, new Dictionary<string, object> { ["border"] = b });
                            else
                            {
                                var borderDict = new Dictionary<string, object>();
                                if (action.TryGetValue("style", out var bs)) borderDict["lineStyle"] = bs;
                                if (action.TryGetValue("weight", out var bw)) borderDict["weight"] = bw;
                                if (action.TryGetValue("color", out var bc)) borderDict["color"] = bc;
                                if (borderDict.Count > 0)
                                    ApplyFormat(range, new Dictionary<string, object> { ["border"] = borderDict });
                            }
                            result["status"] = "ok";
                            break;
                        case "clearContents":
                            ClearContents(range);
                            result["status"] = "ok";
                            break;
                        case "clearFormats":
                            ClearFormats(range);
                            result["status"] = "ok";
                            break;
                        case "autoFit":
                        case "autoFitColumns":
                            AutoFit(range);
                            result["status"] = "ok";
                            break;
                        case "mergeCells":
                            MergeCells(range, true);
                            result["status"] = "ok";
                            break;
                        case "unmergeCells":
                            MergeCells(range, false);
                            result["status"] = "ok";
                            break;
                        default:
                            result["status"] = "skipped";
                            result["message"] = $"Unknown action type: {action["type"]}";
                            break;
                    }
                }
                catch (Exception ex)
                {
                    result["status"] = "error";
                    result["message"] = ex.Message;
                }
                results.Add(result);
            }
            return results;
        }

        // ---- helpers ----

        private static object ColorStringToOle(string color)
        {
            if (string.IsNullOrEmpty(color)) return null;
            var s = color.Trim();

            // Already a numeric OLE color value (get_formats returns these, e.g.
            // "0", "16777215"). Passing the raw string to Excel's Color property
            // throws DISP_E_TYPEMISMATCH.
            if (int.TryParse(s, out var num)) return num;

            // "#RRGGBB" or "RRGGBB".
            var hex = s.StartsWith("#") ? s.TrimStart('#') : s;
            if (hex.Length == 6 && int.TryParse(hex,
                System.Globalization.NumberStyles.HexNumber, null, out var rgb))
            {
                var r = (rgb >> 16) & 0xFF;
                var g = (rgb >> 8) & 0xFF;
                var b = rgb & 0xFF;
                return (b << 16) | (g << 8) | r; // Excel uses BGR
            }

            // Named colors (BGR to match Excel's color order).
            switch (s.ToLowerInvariant())
            {
                case "black": return 0x000000;
                case "white": return 0xFFFFFF;
                case "red": return 0x0000FF;
                case "green": return 0x008000;
                case "blue": return 0xFF0000;
                case "yellow": return 0x00FFFF;
                case "cyan": return 0xFFFF00;
                case "magenta": return 0xFF00FF;
                case "orange": return 0x00A5FF;
                case "gray": case "grey": return 0x808080;
                case "lightgray": case "lightgrey": return 0xD3D3D3;
                case "darkgray": case "darkgrey": return 0xA9A9A9;
                case "brown": return 0x2A2AA5;
                case "pink": return 0xCBC0FF;
                case "purple": return 0x800080;
                case "lime": return 0x00FF00;
                case "transparent": case "none": return 0;
            }
            return null;
        }

        private static object ParseUnderline(object value)
        {
            if (value is bool b) return b ? Excel.XlUnderlineStyle.xlUnderlineStyleSingle : Excel.XlUnderlineStyle.xlUnderlineStyleNone;
            var s = value?.ToString()?.ToLower();
            switch (s)
            {
                case "single": case "true": return Excel.XlUnderlineStyle.xlUnderlineStyleSingle;
                case "double": return Excel.XlUnderlineStyle.xlUnderlineStyleDouble;
                case "none": case "false": return Excel.XlUnderlineStyle.xlUnderlineStyleNone;
                default: return Excel.XlUnderlineStyle.xlUnderlineStyleSingle;
            }
        }

        private static object ParsePattern(object value)
        {
            var s = value?.ToString()?.ToLower();
            switch (s)
            {
                case "solid": return Excel.XlPattern.xlPatternSolid;
                case "none": return Excel.XlPattern.xlPatternNone;
                case "gray50": case "gray50%": return Excel.XlPattern.xlPatternGray50;
                case "gray25": case "gray25%": return Excel.XlPattern.xlPatternGray25;
                case "gray75": case "gray75%": return Excel.XlPattern.xlPatternGray75;
                default: return Excel.XlPattern.xlPatternSolid;
            }
        }

        private static object ParseHAlign(object value)
        {
            switch (value?.ToString()?.ToLower())
            {
                case "left": return Excel.XlHAlign.xlHAlignLeft;
                case "center": return Excel.XlHAlign.xlHAlignCenter;
                case "right": return Excel.XlHAlign.xlHAlignRight;
                case "fill": return Excel.XlHAlign.xlHAlignFill;
                case "justify": return Excel.XlHAlign.xlHAlignJustify;
                default: return Excel.XlHAlign.xlHAlignGeneral;
            }
        }

        private static object ParseVAlign(object value)
        {
            switch (value?.ToString()?.ToLower())
            {
                case "top": return Excel.XlVAlign.xlVAlignTop;
                case "center": case "middle": return Excel.XlVAlign.xlVAlignCenter;
                case "bottom": return Excel.XlVAlign.xlVAlignBottom;
                case "justify": return Excel.XlVAlign.xlVAlignJustify;
                default: return Excel.XlVAlign.xlVAlignBottom;
            }
        }

        private static void ApplyBorder(Excel.Range range, object borderObj)
        {
            if (borderObj is Dictionary<string, object> border)
            {
                if (border.TryGetValue("lineStyle", out var ls) ||
                    border.TryGetValue("style", out ls) ||
                    border.TryGetValue("linestyle", out ls))
                    range.Borders.LineStyle = ParseBorderLineStyle(ls);
                if (border.TryGetValue("weight", out var w))
                    range.Borders.Weight = ParseBorderWeight(w);
                if (border.TryGetValue("color", out var c))
                {
                    var ole = ColorStringToOle(c.ToString());
                    if (ole != null) range.Borders.Color = ole;
                }
            }
        }

        private static void ApplyBorders(Excel.Range range, object bordersObj)
        {
            if (bordersObj is List<object> list)
            {
                foreach (var item in list)
                {
                    if (item is Dictionary<string, object> b)
                    {
                        var idx = Excel.XlBordersIndex.xlEdgeLeft;
                        if (b.TryGetValue("type", out var t))
                        {
                            switch (t?.ToString()?.ToLower())
                            {
                                case "edgeleft": idx = Excel.XlBordersIndex.xlEdgeLeft; break;
                                case "edgeright": idx = Excel.XlBordersIndex.xlEdgeRight; break;
                                case "edgetop": idx = Excel.XlBordersIndex.xlEdgeTop; break;
                                case "edgebottom": idx = Excel.XlBordersIndex.xlEdgeBottom; break;
                                case "insidehorizontal": idx = Excel.XlBordersIndex.xlInsideHorizontal; break;
                                case "insidevertical": idx = Excel.XlBordersIndex.xlInsideVertical; break;
                            }
                        }
                        var br = range.Borders[idx];
                        if (b.TryGetValue("style", out var s) || b.TryGetValue("lineStyle", out s))
                            br.LineStyle = ParseBorderLineStyle(s);
                        if (b.TryGetValue("weight", out var w))
                            br.Weight = ParseBorderWeight(w);
                        if (b.TryGetValue("color", out var c))
                        {
                            var ole = ColorStringToOle(c.ToString());
                            if (ole != null) br.Color = ole;
                        }
                    }
                }
            }
        }

        private static object ParseBorderWeight(object value)
        {
            if (value == null) return Excel.XlBorderWeight.xlThin;
            if (value is int i) return ParseBorderWeight(i);
            if (value is double d) return ParseBorderWeight((int)d);
            var s = value.ToString().ToLower().Trim();
            switch (s)
            {
                case "thin": case "light": case "1": return Excel.XlBorderWeight.xlThin;
                case "medium": case "normal": case "2": return Excel.XlBorderWeight.xlMedium;
                case "thick": case "bold": case "3": return Excel.XlBorderWeight.xlThick;
                case "0": case "none": return Excel.XlBorderWeight.xlThin;
                default: return Excel.XlBorderWeight.xlThin;
            }
        }

        private static object ParseBorderWeight(int value)
        {
            switch (value)
            {
                case 0: case 1: return Excel.XlBorderWeight.xlThin;
                case 2: return Excel.XlBorderWeight.xlMedium;
                case 3: return Excel.XlBorderWeight.xlThick;
                default: return Excel.XlBorderWeight.xlThin;
            }
        }

        private static object ParseBorderLineStyle(object value)
        {
            if (value == null) return Excel.XlLineStyle.xlLineStyleNone;
            if (value is double d) return d == 0 ? Excel.XlLineStyle.xlLineStyleNone : Excel.XlLineStyle.xlContinuous;
            if (value is int i) return i == 0 ? Excel.XlLineStyle.xlLineStyleNone : Excel.XlLineStyle.xlContinuous;
            var s = value.ToString().ToLower();
            switch (s)
            {
                case "continuous": case "solid": case "thin": case "1":
                    return Excel.XlLineStyle.xlContinuous;
                case "dash": case "dashed": return Excel.XlLineStyle.xlDash;
                case "dot": case "dotted": return Excel.XlLineStyle.xlDot;
                case "dashdot": return Excel.XlLineStyle.xlDashDot;
                case "none": case "0": return Excel.XlLineStyle.xlLineStyleNone;
                default: return Excel.XlLineStyle.xlContinuous;
            }
        }

        public static string CreateChart(string rangeAddress, Excel.XlChartType chartType,
            string title, int left, int top, int width, int height)
        {
            string result = null;
            var app = GetApp();
            Utils.StaHelper.Invoke(() =>
            {
                try
                {
                    var ws = (Excel.Worksheet)app.ActiveSheet;
                    var range = ws.Range[rangeAddress];

                    var charts = ws.ChartObjects();
                    var chartObj = charts.Add(left, top, width, height);
                    var chart = chartObj.Chart;

                    chart.ChartType = chartType;
                    chart.SetSourceData(range);

                    if (!string.IsNullOrEmpty(title))
                    {
                        chart.HasTitle = true;
                        chart.ChartTitle.Text = title;
                    }

                    chart.HasLegend = chartType != Excel.XlChartType.xlPie &&
                                      chartType != Excel.XlChartType.xlDoughnut &&
                                      chartType != Excel.XlChartType.xlXYScatter;

                    result = $"ok:chart created at ({left},{top}) size {width}x{height}";
                }
                catch (Exception ex)
                {
                    LogManager.Error("CreateChart failed", ex);
                    result = $"error:{ex.Message}";
                }
            });
            return result;
        }

        public static string CreatePieChart(string rangeAddress, string title,
            bool has3D, int left, int top, int width, int height)
        {
            var chartType = has3D ? Excel.XlChartType.xlPie : Excel.XlChartType.xlPie;
            return CreateChart(rangeAddress, chartType, title, left, top, width, height);
        }

        public static string CreateBarChart(string rangeAddress, string title,
            bool stacked, bool horizontal, int left, int top, int width, int height)
        {
            Excel.XlChartType chartType;
            if (horizontal)
                chartType = stacked ? Excel.XlChartType.xlBarStacked : Excel.XlChartType.xlBarClustered;
            else
                chartType = stacked ? Excel.XlChartType.xlColumnStacked : Excel.XlChartType.xlColumnClustered;
            return CreateChart(rangeAddress, chartType, title, left, top, width, height);
        }

        public static string CreateLineChart(string rangeAddress, string title,
            bool stacked, int left, int top, int width, int height)
        {
            var chartType = stacked ? Excel.XlChartType.xlLineStacked : Excel.XlChartType.xlLine;
            return CreateChart(rangeAddress, chartType, title, left, top, width, height);
        }

        public static string CreateScatterChart(string xRange, string yRange, string title,
            bool showLine, int left, int top, int width, int height)
        {
            try
            {
                var app = GetApp();
                var ws = (Excel.Worksheet)app.ActiveSheet;
                var xData = ws.Range[xRange];
                var yData = ws.Range[yRange];

                var charts = ws.ChartObjects();
                var chartObj = charts.Add(left, top, width, height);
                var chart = chartObj.Chart;

                chart.ChartType = showLine ? Excel.XlChartType.xlXYScatterLines : Excel.XlChartType.xlXYScatter;
                chart.SeriesCollection().Add(yData);
                chart.SeriesCollection(1).XValues = xData;

                if (!string.IsNullOrEmpty(title))
                {
                    chart.HasTitle = true;
                    chart.ChartTitle.Text = title;
                }

                chart.HasLegend = false;

                return $"ok:scatter chart created at ({left},{top}) size {width}x{height}";
            }
            catch (Exception ex)
            {
                LogManager.Error("CreateScatterChart failed", ex);
                return $"error:{ex.Message}";
            }
        }

        public static string CreateAreaChart(string rangeAddress, string title,
            bool stacked, int left, int top, int width, int height)
        {
            var chartType = stacked ? Excel.XlChartType.xlAreaStacked : Excel.XlChartType.xlArea;
            return CreateChart(rangeAddress, chartType, title, left, top, width, height);
        }

        public static string CreateDoughnutChart(string rangeAddress, string title,
            int left, int top, int width, int height)
        {
            return CreateChart(rangeAddress, Excel.XlChartType.xlDoughnut, title, left, top, width, height);
        }

        public static string CreateRadarChart(string rangeAddress, string title,
            bool filled, int left, int top, int width, int height)
        {
            var chartType = filled ? Excel.XlChartType.xlRadarFilled : Excel.XlChartType.xlRadar;
            return CreateChart(rangeAddress, chartType, title, left, top, width, height);
        }

        public static string CreateBubbleChart(string xRange, string yRange, string sizeRange,
            string title, int left, int top, int width, int height)
        {
            try
            {
                var app = GetApp();
                var ws = (Excel.Worksheet)app.ActiveSheet;
                var xData = ws.Range[xRange];
                var yData = ws.Range[yRange];
                var sizeData = ws.Range[sizeRange];

                var charts = ws.ChartObjects();
                var chartObj = charts.Add(left, top, width, height);
                var chart = chartObj.Chart;

                chart.ChartType = Excel.XlChartType.xlBubble;
                chart.SeriesCollection().Add(yData);
                chart.SeriesCollection(1).XValues = xData;
                chart.SeriesCollection(1).BubbleSizes = sizeData;

                if (!string.IsNullOrEmpty(title))
                {
                    chart.HasTitle = true;
                    chart.ChartTitle.Text = title;
                }

                chart.HasLegend = false;

                return $"ok:bubble chart created at ({left},{top}) size {width}x{height}";
            }
            catch (Exception ex)
            {
                LogManager.Error("CreateBubbleChart failed", ex);
                return $"error:{ex.Message}";
            }
        }

        public static string InsertShape(string shapeType, string rangeAddress, string text,
            int left, int top, int width, int height, string fillColor, string lineColor)
        {
            string result = null;
            var app = GetApp();
            Utils.StaHelper.Invoke(() =>
            {
                try
                {
                    var ws = (Excel.Worksheet)app.ActiveSheet;
                    var shapeTypeEnum = ParseShapeType(shapeType);

                    if (shapeTypeEnum == Office.MsoAutoShapeType.msoShapeRectangle && shapeType?.ToLower() == "textbox")
                    {
                        var tb = ws.Shapes.AddTextbox(Office.MsoTextOrientation.msoTextOrientationHorizontal,
                            left, top, width, height);
                        tb.TextFrame.Characters().Text = text ?? "";
                        tb.Fill.ForeColor.RGB = ParseColor(fillColor, 0xFFFFFF);
                        tb.Line.ForeColor.RGB = ParseColor(lineColor, 0xCCCCCC);
                        result = $"ok:textbox inserted at ({left},{top})";
                        return;
                    }

                    var shape = ws.Shapes.AddShape(shapeTypeEnum, left, top, width, height);
                    if (!string.IsNullOrEmpty(text))
                        shape.TextFrame.Characters().Text = text;
                    if (!string.IsNullOrEmpty(fillColor))
                        shape.Fill.ForeColor.RGB = ParseColor(fillColor, -1);
                    if (!string.IsNullOrEmpty(lineColor))
                        shape.Line.ForeColor.RGB = ParseColor(lineColor, -1);

                    result = $"ok:{shapeType} inserted at ({left},{top}) size {width}x{height}";
                }
                catch (Exception ex)
                {
                    LogManager.Error("InsertShape failed", ex);
                    result = $"error:{ex.Message}";
                }
            });
            return result;
        }

        public static string InsertHyperlink(string rangeAddress, string url, string displayText, string tooltip)
        {
            string result = null;
            var app = GetApp();
            Utils.StaHelper.Invoke(() =>
            {
                try
                {
                    var ws = (Excel.Worksheet)app.ActiveSheet;
                    var range = ws.Range[rangeAddress];

                    if (!string.IsNullOrEmpty(displayText))
                        range.Value2 = displayText;

                    ws.Hyperlinks.Add(range, url, "", tooltip ?? url, "");
                    result = $"ok:hyperlink added to {rangeAddress}";
                }
                catch (Exception ex)
                {
                    LogManager.Error("InsertHyperlink failed", ex);
                    result = $"error:{ex.Message}";
                }
            });
            return result;
        }

        public static string AddComment(string rangeAddress, string text)
        {
            string result = null;
            var app = GetApp();
            Utils.StaHelper.Invoke(() =>
            {
                try
                {
                    var ws = (Excel.Worksheet)app.ActiveSheet;
                    var range = ws.Range[rangeAddress];
                    range.AddComment(text);
                    try
                    {
                        var font = range.Comment.Shape.TextFrame.Characters().Font;
                        font.Name = "Yu Gothic";
                        font.Size = 9;
                    }
                    catch { }
                    result = $"ok:comment added to {rangeAddress}";
                }
                catch (Exception ex)
                {
                    LogManager.Error("AddComment failed", ex);
                    result = $"error:{ex.Message}";
                }
            });
            return result;
        }

        public static string ClearComments(string rangeAddress)
        {
            string result = null;
            var app = GetApp();
            Utils.StaHelper.Invoke(() =>
            {
                try
                {
                    var ws = (Excel.Worksheet)app.ActiveSheet;
                    ws.Range[rangeAddress].ClearComments();
                    result = $"ok:comments cleared on {rangeAddress}";
                }
                catch (Exception ex)
                {
                    LogManager.Error("ClearComments failed", ex);
                    result = $"error:{ex.Message}";
                }
            });
            return result;
        }

        private static Office.MsoAutoShapeType ParseShapeType(string type)
        {
            switch (type?.ToLower().Trim())
            {
                case "rectangle": case "rect": return Office.MsoAutoShapeType.msoShapeRectangle;
                case "rounded rectangle": case "roundrect": return Office.MsoAutoShapeType.msoShapeRoundedRectangle;
                case "oval": case "circle": case "ellipse": return Office.MsoAutoShapeType.msoShapeOval;
                case "arrow": case "rightarrow": return Office.MsoAutoShapeType.msoShapeRightArrow;
                case "leftarrow": return Office.MsoAutoShapeType.msoShapeLeftArrow;
                case "uparrow": return Office.MsoAutoShapeType.msoShapeUpArrow;
                case "downarrow": return Office.MsoAutoShapeType.msoShapeDownArrow;
                case "doublearrow": case "leftrightarrow": return Office.MsoAutoShapeType.msoShapeLeftRightArrow;
                case "textbox": return Office.MsoAutoShapeType.msoShapeRectangle;
                case "heart": return Office.MsoAutoShapeType.msoShapeHeart;
                case "star": case "5pointstar": return Office.MsoAutoShapeType.msoShape5pointStar;
                case "callout": case "roundedcallout": return Office.MsoAutoShapeType.msoShapeRoundedRectangularCallout;
                case "cube": return Office.MsoAutoShapeType.msoShapeCube;
                case "diamond": return Office.MsoAutoShapeType.msoShapeDiamond;
                case "hexagon": return Office.MsoAutoShapeType.msoShapeHexagon;
                case "pentagon": return Office.MsoAutoShapeType.msoShapePentagon;
                case "octagon": return Office.MsoAutoShapeType.msoShapeOctagon;
                case "sun": return Office.MsoAutoShapeType.msoShapeSun;
                case "moon": return Office.MsoAutoShapeType.msoShapeMoon;
                case "cloud": return Office.MsoAutoShapeType.msoShapeCloud;
                case "lightning": case "lightningbolt": return Office.MsoAutoShapeType.msoShapeLightningBolt;
                case "smiley": case "smileyface": return Office.MsoAutoShapeType.msoShapeSmileyFace;
                default: return Office.MsoAutoShapeType.msoShapeRectangle;
            }
        }

        private static int ParseColor(string color, int defaultRgb)
        {
            if (string.IsNullOrEmpty(color)) return defaultRgb;
            try
            {
                if (color.StartsWith("#"))
                {
                    var hex = color.TrimStart('#');
                    if (hex.Length == 6 && int.TryParse(hex,
                        System.Globalization.NumberStyles.HexNumber, null, out var rgb))
                    {
                        int r = (rgb >> 16) & 0xFF;
                        int g = (rgb >> 8) & 0xFF;
                        int b = rgb & 0xFF;
                        return (b << 16) | (g << 8) | r;
                    }
                }
            }
            catch { }
            return defaultRgb;
        }
    }
}
