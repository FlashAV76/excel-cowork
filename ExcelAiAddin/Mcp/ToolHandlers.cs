using System;
using System.Collections.Generic;
using ExcelAiAddin.Interop;
using ExcelAiAddin.Utils;

namespace ExcelAiAddin.Mcp
{
    public class ToolHandlers
    {
        private readonly Dictionary<string, Func<Dictionary<string, object>, JsonRpcResponse>> _tools;

        public ToolHandlers()
        {
            _tools = new Dictionary<string, Func<Dictionary<string, object>, JsonRpcResponse>>
            {
                { "read_range", HandleReadRange },
                { "write_range", HandleWriteRange },
                { "get_formats", HandleGetFormats },
                { "apply_format", HandleApplyFormat },
                { "get_formulas", HandleGetFormulas },
                { "execute_actions", HandleExecuteActions },
                { "undo", HandleUndo },
                { "get_range_image", HandleGetRangeImage },
                { "create_bar_chart", HandleCreateBarChart },
                { "create_line_chart", HandleCreateLineChart },
                { "create_pie_chart", HandleCreatePieChart },
                { "create_scatter_chart", HandleCreateScatterChart },
                { "create_area_chart", HandleCreateAreaChart },
                { "create_doughnut_chart", HandleCreateDoughnutChart },
                { "create_radar_chart", HandleCreateRadarChart },
                { "create_bubble_chart", HandleCreateBubbleChart },
                { "insert_shape", HandleInsertShape },
                { "insert_hyperlink", HandleInsertHyperlink },
                { "add_comment", HandleAddComment },
                { "clear_comments", HandleClearComments }
            };
        }

        public List<McpTool> GetToolsList()
        {
            return new List<McpTool>
            {
                new McpTool
                {
                    name = "read_range",
                    description = "Read values from a specified range in Excel",
                    inputSchema = new
                    {
                        type = "object",
                        properties = new
                        {
                            range = new { type = "string", description = "Range address (e.g. A1:B10)" },
                            includeFormulas = new { type = "boolean", @default = false },
                            includeStyles = new { type = "boolean", @default = false }
                        },
                        required = new[] { "range" }
                    }
                },
                new McpTool
                {
                    name = "write_range",
                    description = "Write values or formulas to a specified range in Excel",
                    inputSchema = new
                    {
                        type = "object",
                        properties = new
                        {
                            range = new { type = "string", description = "Range address" },
                            values = new
                            {
                                type = "array",
                                items = new
                                {
                                    type = "array",
                                    items = new { type = "string" }
                                },
                                description = "2D array of values or formulas (prefix with =) to write"
                            },
                            asFormula = new { type = "boolean", description = "If true, write as formulas instead of values (default false)" }
                        },
                        required = new[] { "range", "values" }
                    }
                },
                new McpTool
                {
                    name = "get_formats",
                    description = "Get format/style information from a range",
                    inputSchema = new
                    {
                        type = "object",
                        properties = new
                        {
                            range = new { type = "string", description = "Range address" }
                        },
                        required = new[] { "range" }
                    }
                },
                new McpTool
                {
                    name = "apply_format",
                    description = "Apply format/style to a range. Supports font, fill, alignment, border, column width, row height, etc.",
                    inputSchema = new
                    {
                        type = "object",
                        properties = new
                        {
                            range = new { type = "string", description = "Range address (e.g. A1:B10 or Sheet1!A1:B10)" },
                            format = new
                            {
                                type = "object",
                                description = "Formatting properties to apply",
                                properties = new
                                {
                                    fontName = new { type = "string", description = "Font family name e.g. Arial" },
                                    fontBold = new { type = "boolean" },
                                    fontItalic = new { type = "boolean" },
                                    fontSize = new { type = "number" },
                                    fontColor = new { type = "string", description = "Font color as hex #RRGGBB" },
                                    fontUnderline = new { type = "string", description = "single, double, or none" },
                                    fontStrikethrough = new { type = "boolean" },
                                    fillColor = new { type = "string", description = "Background color as hex #RRGGBB" },
                                    fillPattern = new { type = "string", description = "solid, none, gray50%, gray25%" },
                                    horizontalAlignment = new { type = "string", description = "left, center, right, fill, justify" },
                                    verticalAlignment = new { type = "string", description = "top, middle, bottom, justify" },
                                    wrapText = new { type = "boolean" },
                                    indentLevel = new { type = "number" },
                                    numberFormat = new { type = "string", description = "Excel number format string e.g. #,##0.00" },
                                    columnWidth = new { type = "number" },
                                    rowHeight = new { type = "number" },
                                    border = new
                                    {
                                        type = "object",
                                        description = "Border settings applied to all edges",
                                        properties = new
                                        {
                                            lineStyle = new { type = "string", description = "continuous, dash, dot, dashdot, none" },
                                            weight = new { type = "number", description = "Border weight 1-3" },
                                            color = new { type = "string", description = "Border color as hex #RRGGBB" }
                                        }
                                    }
                                }
                            }
                        },
                        required = new[] { "range", "format" }
                    }
                },
                new McpTool
                {
                    name = "get_formulas",
                    description = "Get formulas from a range",
                    inputSchema = new
                    {
                        type = "object",
                        properties = new
                        {
                            range = new { type = "string" }
                        },
                        required = new[] { "range" }
                    }
                },
                new McpTool
                {
                    name = "create_bar_chart",
                    description = "Create a clustered or stacked bar/column chart",
                    inputSchema = new
                    {
                        type = "object",
                        properties = new
                        {
                            range = new { type = "string", description = "Data range (e.g. A1:B10)" },
                            title = new { type = "string" },
                            stacked = new { type = "boolean", description = "stacked (default false)" },
                            horizontal = new { type = "boolean", description = "horizontal bar (default false = vertical column)" },
                            left = new { type = "number" },
                            top = new { type = "number" },
                            width = new { type = "number", description = "default 400" },
                            height = new { type = "number", description = "default 300" }
                        },
                        required = new[] { "range" }
                    }
                },
                new McpTool
                {
                    name = "create_line_chart",
                    description = "Create a line chart",
                    inputSchema = new
                    {
                        type = "object",
                        properties = new
                        {
                            range = new { type = "string", description = "Data range" },
                            title = new { type = "string" },
                            stacked = new { type = "boolean" },
                            left = new { type = "number" },
                            top = new { type = "number" },
                            width = new { type = "number" },
                            height = new { type = "number" }
                        },
                        required = new[] { "range" }
                    }
                },
                new McpTool
                {
                    name = "create_pie_chart",
                    description = "Create a pie chart (single data series)",
                    inputSchema = new
                    {
                        type = "object",
                        properties = new
                        {
                            range = new { type = "string", description = "Data range (one row or one column)" },
                            title = new { type = "string" },
                            has3D = new { type = "boolean" },
                            left = new { type = "number" },
                            top = new { type = "number" },
                            width = new { type = "number" },
                            height = new { type = "number" }
                        },
                        required = new[] { "range" }
                    }
                },
                new McpTool
                {
                    name = "create_scatter_chart",
                    description = "Create a scatter chart from X and Y data ranges",
                    inputSchema = new
                    {
                        type = "object",
                        properties = new
                        {
                            xRange = new { type = "string", description = "X data range" },
                            yRange = new { type = "string", description = "Y data range" },
                            title = new { type = "string" },
                            showLine = new { type = "boolean", description = "connect points with line" },
                            left = new { type = "number" },
                            top = new { type = "number" },
                            width = new { type = "number" },
                            height = new { type = "number" }
                        },
                        required = new[] { "xRange", "yRange" }
                    }
                },
                new McpTool
                {
                    name = "create_area_chart",
                    description = "Create an area chart",
                    inputSchema = new
                    {
                        type = "object",
                        properties = new
                        {
                            range = new { type = "string" },
                            title = new { type = "string" },
                            stacked = new { type = "boolean" },
                            left = new { type = "number" },
                            top = new { type = "number" },
                            width = new { type = "number" },
                            height = new { type = "number" }
                        },
                        required = new[] { "range" }
                    }
                },
                new McpTool
                {
                    name = "create_doughnut_chart",
                    description = "Create a doughnut chart (single data series)",
                    inputSchema = new
                    {
                        type = "object",
                        properties = new
                        {
                            range = new { type = "string" },
                            title = new { type = "string" },
                            left = new { type = "number" },
                            top = new { type = "number" },
                            width = new { type = "number" },
                            height = new { type = "number" }
                        },
                        required = new[] { "range" }
                    }
                },
                new McpTool
                {
                    name = "create_radar_chart",
                    description = "Create a radar chart",
                    inputSchema = new
                    {
                        type = "object",
                        properties = new
                        {
                            range = new { type = "string" },
                            title = new { type = "string" },
                            filled = new { type = "boolean" },
                            left = new { type = "number" },
                            top = new { type = "number" },
                            width = new { type = "number" },
                            height = new { type = "number" }
                        },
                        required = new[] { "range" }
                    }
                },
                new McpTool
                {
                    name = "insert_hyperlink",
                    description = "Insert a hyperlink into a cell",
                    inputSchema = new
                    {
                        type = "object",
                        properties = new
                        {
                            range = new { type = "string", description = "Cell address (e.g. A1)" },
                            url = new { type = "string", description = "Hyperlink URL" },
                            displayText = new { type = "string", description = "Display text (optional, uses URL if empty)" },
                            tooltip = new { type = "string", description = "Tooltip text (optional)" }
                        },
                        required = new[] { "range", "url" }
                    }
                },
                new McpTool
                {
                    name = "add_comment",
                    description = "Add a comment/note to a cell",
                    inputSchema = new
                    {
                        type = "object",
                        properties = new
                        {
                            range = new { type = "string", description = "Cell address" },
                            text = new { type = "string", description = "Comment text" }
                        },
                        required = new[] { "range", "text" }
                    }
                },
                new McpTool
                {
                    name = "clear_comments",
                    description = "Clear all comments from a range",
                    inputSchema = new
                    {
                        type = "object",
                        properties = new
                        {
                            range = new { type = "string", description = "Range address" }
                        },
                        required = new[] { "range" }
                    }
                },
                new McpTool
                {
                    name = "insert_shape",
                    description = "Insert a shape (rectangle, oval, arrow, line, textbox, callout, star, etc.) into the active sheet",
                    inputSchema = new
                    {
                        type = "object",
                        properties = new
                        {
                            shapeType = new { type = "string", description = "Shape type: rectangle, oval, arrow, line, textbox, callout, diamond, cube, star, lightning, etc." },
                            range = new { type = "string", description = "Position near this range (alternative to left/top)" },
                            text = new { type = "string", description = "Text to display in the shape (for textbox, callout)" },
                            left = new { type = "number", description = "Left position in points" },
                            top = new { type = "number", description = "Top position in points" },
                            width = new { type = "number", description = "Width in points (default 100)" },
                            height = new { type = "number", description = "Height in points (default 100)" },
                            fillColor = new { type = "string", description = "Fill color as hex #RRGGBB" },
                            lineColor = new { type = "string", description = "Line/border color as hex #RRGGBB" }
                        },
                        required = new[] { "shapeType" }
                    }
                },
                new McpTool
                {
                    name = "create_bubble_chart",
                    description = "Create a bubble chart from X, Y, and size data ranges",
                    inputSchema = new
                    {
                        type = "object",
                        properties = new
                        {
                            xRange = new { type = "string", description = "X data range" },
                            yRange = new { type = "string", description = "Y data range" },
                            sizeRange = new { type = "string", description = "Bubble size data range" },
                            title = new { type = "string" },
                            left = new { type = "number" },
                            top = new { type = "number" },
                            width = new { type = "number" },
                            height = new { type = "number" }
                        },
                        required = new[] { "xRange", "yRange", "sizeRange" }
                    }
                },
                new McpTool
                {
                    name = "get_range_image",
                    description = "Render a range as a PNG image and save to a temp file. Returns the file path.",
                    inputSchema = new
                    {
                        type = "object",
                        properties = new
                        {
                            range = new { type = "string", description = "Range address" }
                        },
                        required = new[] { "range" }
                    }
                },
                new McpTool
                {
                    name = "undo",
                    description = "Undo the last Excel modification made by MCP tools",
                    inputSchema = new { type = "object", properties = new { }, required = new string[] { } }
                },
                new McpTool
                {
                    name = "execute_actions",
                    description = "Execute multiple actions in batch. Action types: setValue, apply_format/setFormat, setFont, setFill, setBorder, clearContents, clearFormats, autoFit, mergeCells, unmergeCells",
                    inputSchema = new
                    {
                        type = "object",
                        properties = new
                        {
                            actions = new
                            {
                                type = "array",
                                items = new
                                {
                                    type = "object",
                                    properties = new
                                    {
                                        type = new { type = "string", description = "Action type: setValue, apply_format, setFont, setFill, setBorder, clearContents, clearFormats, autoFit, mergeCells, unmergeCells" },
                                        range = new { type = "string" },
                                        value = new { type = "string" },
                                        format = new { type = "object" },
                                        font = new { type = "object" },
                                        fill = new { type = "string" },
                                        color = new { type = "string" },
                                        border = new { type = "object" },
                                        style = new { type = "string" }
                                    },
                                    required = new[] { "type", "range" }
                                }
                            }
                        },
                        required = new[] { "actions" }
                    }
                }
            };
        }

        public JsonRpcResponse HandleRequest(string requestJson)
        {
            JsonRpcRequest request;
            try
            {
                request = Protocol.ParseRequest(requestJson);
            }
            catch (Exception)
            {
                return JsonRpcResponse.Fail(null, Protocol.ParseError, "Parse error");
            }

            if (request == null || string.IsNullOrEmpty(request.method))
            {
                return JsonRpcResponse.Fail(request?.id, Protocol.InvalidRequest, "Invalid request");
            }

            if (request.method == "notifications/initialized" ||
                request.method == "notifications/cancelled" ||
                request.method == "notifications/progress" ||
                request.method == "$/cancelRequest")
            {
                return null;
            }

            if (request.method == "initialize")
            {
                Protocol.TryGetParam(request.@params, "protocolVersion", out string clientVersion);
                return JsonRpcResponse.Success(request.id, new
                {
                    protocolVersion = clientVersion ?? "2024-11-05",
                    capabilities = new { tools = new { } },
                    serverInfo = new { name = "ExcelAiAddin", version = "1.0" }
                });
            }

            if (request.method == "tools/list")
            {
                return JsonRpcResponse.Success(request.id,
                    new { tools = GetToolsList() });
            }

            if (request.method == "tools/call")
            {
                string toolName = null;
                Dictionary<string, object> arguments = null;
                if (request.@params != null)
                {
                    Protocol.TryGetParam(request.@params, "name", out toolName);
                    if (request.@params.ContainsKey("arguments"))
                    {
                        try
                        {
                            arguments = Protocol.Serializer.Deserialize<Dictionary<string, object>>(
                                Protocol.Serializer.Serialize(request.@params["arguments"]));
                        }
                        catch
                        {
                            arguments = null;
                        }
                    }
                }

                if (string.IsNullOrEmpty(toolName) || !_tools.ContainsKey(toolName))
                {
                    return JsonRpcResponse.Fail(request.id, Protocol.MethodNotFound,
                        $"Tool not found: {toolName}");
                }

                try
                {
                    var result = _tools[toolName](arguments ?? new Dictionary<string, object>());
                    result.id = request.id;
                    return result;
                }
                catch (Exception ex)
                {
                    LogManager.Error($"Tool {toolName} failed", ex);
                    return JsonRpcResponse.Fail(request.id, Protocol.InternalError, ex.Message);
                }
            }

            if (request.id == null)
                return null;

            return JsonRpcResponse.Fail(request.id, Protocol.MethodNotFound,
                $"Method not found: {request.method}");
        }

        private JsonRpcResponse HandleReadRange(Dictionary<string, object> args)
        {
            if (!Protocol.TryGetParam(args, "range", out string range) || string.IsNullOrEmpty(range))
                return JsonRpcResponse.Fail(null, Protocol.InvalidParams, "range is required");

            Protocol.TryGetParam(args, "includeFormulas", out bool includeFormulas);
            Protocol.TryGetParam(args, "includeStyles", out bool includeStyles);

            var result = ExcelReader.ReadRange(range, includeFormulas, includeStyles);

            return JsonRpcResponse.Success(null, new McpToolResult
            {
                content = new List<McpContent>
                {
                    new McpContent { type = "text", text = Protocol.Serializer.Serialize(result) }
                }
            });
        }

        private JsonRpcResponse HandleWriteRange(Dictionary<string, object> args)
        {
            if (!Protocol.TryGetParam(args, "range", out string range) || string.IsNullOrEmpty(range))
                return JsonRpcResponse.Fail(null, Protocol.InvalidParams, "range is required");

            if (!args.ContainsKey("values"))
                return JsonRpcResponse.Fail(null, Protocol.InvalidParams, "values is required");

            Protocol.TryGetParam(args, "asFormula", out bool asFormula);
            var valuesJson = Protocol.Serializer.Serialize(args["values"]);
            var values = Protocol.Serializer.Deserialize<object[][]>(valuesJson);
            ExcelWriter.WriteRange(range, values, asFormula);

            return JsonRpcResponse.Success(null, new McpToolResult
            {
                content = new List<McpContent>
                {
                    new McpContent { type = "text", text = "Write successful" }
                }
            });
        }

        private JsonRpcResponse HandleGetFormats(Dictionary<string, object> args)
        {
            if (!Protocol.TryGetParam(args, "range", out string range) || string.IsNullOrEmpty(range))
                return JsonRpcResponse.Fail(null, Protocol.InvalidParams, "range is required");

            var result = ExcelReader.GetFormats(range);

            return JsonRpcResponse.Success(null, new McpToolResult
            {
                content = new List<McpContent>
                {
                    new McpContent { type = "text", text = Protocol.Serializer.Serialize(result) }
                }
            });
        }

        private JsonRpcResponse HandleApplyFormat(Dictionary<string, object> args)
        {
            if (!Protocol.TryGetParam(args, "range", out string range) || string.IsNullOrEmpty(range))
                return JsonRpcResponse.Fail(null, Protocol.InvalidParams, "range is required");

            if (!args.ContainsKey("format"))
                return JsonRpcResponse.Fail(null, Protocol.InvalidParams, "format is required");

            var formatJson = Protocol.Serializer.Serialize(args["format"]);
            var format = Protocol.Serializer.Deserialize<Dictionary<string, object>>(formatJson);
            ExcelWriter.ApplyFormat(range, format);

            return JsonRpcResponse.Success(null, new McpToolResult
            {
                content = new List<McpContent>
                {
                    new McpContent { type = "text", text = "Format applied" }
                }
            });
        }

        private JsonRpcResponse HandleGetFormulas(Dictionary<string, object> args)
        {
            if (!Protocol.TryGetParam(args, "range", out string range) || string.IsNullOrEmpty(range))
                return JsonRpcResponse.Fail(null, Protocol.InvalidParams, "range is required");

            var result = ExcelReader.GetFormulas(range);

            return JsonRpcResponse.Success(null, new McpToolResult
            {
                content = new List<McpContent>
                {
                    new McpContent { type = "text", text = Protocol.Serializer.Serialize(result) }
                }
            });
        }

        private JsonRpcResponse HandleCreateBarChart(Dictionary<string, object> args)
        {
            Protocol.TryGetParam(args, "range", out string range);
            Protocol.TryGetParam(args, "title", out string title);
            Protocol.TryGetParam(args, "stacked", out bool stacked);
            Protocol.TryGetParam(args, "horizontal", out bool horizontal);
            Protocol.TryGetParam(args, "left", out int left);
            Protocol.TryGetParam(args, "top", out int top);
            Protocol.TryGetParam(args, "width", out int width);
            Protocol.TryGetParam(args, "height", out int height);
            if (width <= 0) width = 400; if (height <= 0) height = 300;
            var result = ExcelWriter.CreateBarChart(range, title, stacked, horizontal, left, top, width, height);
            return JsonRpcResponse.Success(null, new McpToolResult { content = new List<McpContent> { new McpContent { type = "text", text = result } } });
        }

        private JsonRpcResponse HandleCreateLineChart(Dictionary<string, object> args)
        {
            Protocol.TryGetParam(args, "range", out string range);
            Protocol.TryGetParam(args, "title", out string title);
            Protocol.TryGetParam(args, "stacked", out bool stacked);
            Protocol.TryGetParam(args, "left", out int left);
            Protocol.TryGetParam(args, "top", out int top);
            Protocol.TryGetParam(args, "width", out int width);
            Protocol.TryGetParam(args, "height", out int height);
            if (width <= 0) width = 400; if (height <= 0) height = 300;
            var result = ExcelWriter.CreateLineChart(range, title, stacked, left, top, width, height);
            return JsonRpcResponse.Success(null, new McpToolResult { content = new List<McpContent> { new McpContent { type = "text", text = result } } });
        }

        private JsonRpcResponse HandleCreatePieChart(Dictionary<string, object> args)
        {
            Protocol.TryGetParam(args, "range", out string range);
            Protocol.TryGetParam(args, "title", out string title);
            Protocol.TryGetParam(args, "has3D", out bool has3D);
            Protocol.TryGetParam(args, "left", out int left);
            Protocol.TryGetParam(args, "top", out int top);
            Protocol.TryGetParam(args, "width", out int width);
            Protocol.TryGetParam(args, "height", out int height);
            if (width <= 0) width = 400; if (height <= 0) height = 300;
            var result = ExcelWriter.CreatePieChart(range, title, has3D, left, top, width, height);
            return JsonRpcResponse.Success(null, new McpToolResult { content = new List<McpContent> { new McpContent { type = "text", text = result } } });
        }

        private JsonRpcResponse HandleCreateScatterChart(Dictionary<string, object> args)
        {
            Protocol.TryGetParam(args, "xRange", out string xRange);
            Protocol.TryGetParam(args, "yRange", out string yRange);
            Protocol.TryGetParam(args, "title", out string title);
            Protocol.TryGetParam(args, "showLine", out bool showLine);
            Protocol.TryGetParam(args, "left", out int left);
            Protocol.TryGetParam(args, "top", out int top);
            Protocol.TryGetParam(args, "width", out int width);
            Protocol.TryGetParam(args, "height", out int height);
            if (width <= 0) width = 400; if (height <= 0) height = 300;
            var result = ExcelWriter.CreateScatterChart(xRange, yRange, title, showLine, left, top, width, height);
            return JsonRpcResponse.Success(null, new McpToolResult { content = new List<McpContent> { new McpContent { type = "text", text = result } } });
        }

        private JsonRpcResponse HandleCreateAreaChart(Dictionary<string, object> args)
        {
            Protocol.TryGetParam(args, "range", out string range);
            Protocol.TryGetParam(args, "title", out string title);
            Protocol.TryGetParam(args, "stacked", out bool stacked);
            Protocol.TryGetParam(args, "left", out int left);
            Protocol.TryGetParam(args, "top", out int top);
            Protocol.TryGetParam(args, "width", out int width);
            Protocol.TryGetParam(args, "height", out int height);
            if (width <= 0) width = 400; if (height <= 0) height = 300;
            var result = ExcelWriter.CreateAreaChart(range, title, stacked, left, top, width, height);
            return JsonRpcResponse.Success(null, new McpToolResult { content = new List<McpContent> { new McpContent { type = "text", text = result } } });
        }

        private JsonRpcResponse HandleCreateDoughnutChart(Dictionary<string, object> args)
        {
            Protocol.TryGetParam(args, "range", out string range);
            Protocol.TryGetParam(args, "title", out string title);
            Protocol.TryGetParam(args, "left", out int left);
            Protocol.TryGetParam(args, "top", out int top);
            Protocol.TryGetParam(args, "width", out int width);
            Protocol.TryGetParam(args, "height", out int height);
            if (width <= 0) width = 400; if (height <= 0) height = 300;
            var result = ExcelWriter.CreateDoughnutChart(range, title, left, top, width, height);
            return JsonRpcResponse.Success(null, new McpToolResult { content = new List<McpContent> { new McpContent { type = "text", text = result } } });
        }

        private JsonRpcResponse HandleCreateRadarChart(Dictionary<string, object> args)
        {
            Protocol.TryGetParam(args, "range", out string range);
            Protocol.TryGetParam(args, "title", out string title);
            Protocol.TryGetParam(args, "filled", out bool filled);
            Protocol.TryGetParam(args, "left", out int left);
            Protocol.TryGetParam(args, "top", out int top);
            Protocol.TryGetParam(args, "width", out int width);
            Protocol.TryGetParam(args, "height", out int height);
            if (width <= 0) width = 400; if (height <= 0) height = 300;
            var result = ExcelWriter.CreateRadarChart(range, title, filled, left, top, width, height);
            return JsonRpcResponse.Success(null, new McpToolResult { content = new List<McpContent> { new McpContent { type = "text", text = result } } });
        }

        private JsonRpcResponse HandleInsertHyperlink(Dictionary<string, object> args)
        {
            if (!Protocol.TryGetParam(args, "range", out string range) || string.IsNullOrEmpty(range))
                return JsonRpcResponse.Fail(null, Protocol.InvalidParams, "range is required");
            if (!Protocol.TryGetParam(args, "url", out string url) || string.IsNullOrEmpty(url))
                return JsonRpcResponse.Fail(null, Protocol.InvalidParams, "url is required");

            Protocol.TryGetParam(args, "displayText", out string displayText);
            Protocol.TryGetParam(args, "tooltip", out string tooltip);

            var result = ExcelWriter.InsertHyperlink(range, url, displayText, tooltip);
            return JsonRpcResponse.Success(null, new McpToolResult
            {
                content = new List<McpContent>
                {
                    new McpContent { type = "text", text = result }
                }
            });
        }

        private JsonRpcResponse HandleAddComment(Dictionary<string, object> args)
        {
            if (!Protocol.TryGetParam(args, "range", out string range) || string.IsNullOrEmpty(range))
                return JsonRpcResponse.Fail(null, Protocol.InvalidParams, "range is required");
            if (!Protocol.TryGetParam(args, "text", out string text) || string.IsNullOrEmpty(text))
                return JsonRpcResponse.Fail(null, Protocol.InvalidParams, "text is required");

            var result = ExcelWriter.AddComment(range, text);
            return JsonRpcResponse.Success(null, new McpToolResult
            {
                content = new List<McpContent> { new McpContent { type = "text", text = result } }
            });
        }

        private JsonRpcResponse HandleClearComments(Dictionary<string, object> args)
        {
            if (!Protocol.TryGetParam(args, "range", out string range) || string.IsNullOrEmpty(range))
                return JsonRpcResponse.Fail(null, Protocol.InvalidParams, "range is required");

            var result = ExcelWriter.ClearComments(range);
            return JsonRpcResponse.Success(null, new McpToolResult
            {
                content = new List<McpContent> { new McpContent { type = "text", text = result } }
            });
        }

        private JsonRpcResponse HandleInsertShape(Dictionary<string, object> args)
        {
            if (!Protocol.TryGetParam(args, "shapeType", out string shapeType) || string.IsNullOrEmpty(shapeType))
                return JsonRpcResponse.Fail(null, Protocol.InvalidParams, "shapeType is required");

            Protocol.TryGetParam(args, "range", out string range);
            Protocol.TryGetParam(args, "text", out string text);
            Protocol.TryGetParam(args, "left", out int left);
            Protocol.TryGetParam(args, "top", out int top);
            Protocol.TryGetParam(args, "width", out int width);
            Protocol.TryGetParam(args, "height", out int height);
            Protocol.TryGetParam(args, "fillColor", out string fillColor);
            Protocol.TryGetParam(args, "lineColor", out string lineColor);

            if (width <= 0) width = 100;
            if (height <= 0) height = 100;

            var result = ExcelWriter.InsertShape(shapeType, range, text, left, top, width, height, fillColor, lineColor);

            return JsonRpcResponse.Success(null, new McpToolResult
            {
                content = new List<McpContent>
                {
                    new McpContent { type = "text", text = result }
                }
            });
        }

        private JsonRpcResponse HandleCreateBubbleChart(Dictionary<string, object> args)
        {
            Protocol.TryGetParam(args, "xRange", out string xRange);
            Protocol.TryGetParam(args, "yRange", out string yRange);
            Protocol.TryGetParam(args, "sizeRange", out string sizeRange);
            Protocol.TryGetParam(args, "title", out string title);
            Protocol.TryGetParam(args, "left", out int left);
            Protocol.TryGetParam(args, "top", out int top);
            Protocol.TryGetParam(args, "width", out int width);
            Protocol.TryGetParam(args, "height", out int height);
            if (width <= 0) width = 400; if (height <= 0) height = 300;
            var result = ExcelWriter.CreateBubbleChart(xRange, yRange, sizeRange, title, left, top, width, height);
            return JsonRpcResponse.Success(null, new McpToolResult { content = new List<McpContent> { new McpContent { type = "text", text = result } } });
        }

        private JsonRpcResponse HandleGetRangeImage(Dictionary<string, object> args)
        {
            if (!Protocol.TryGetParam(args, "range", out string range) || string.IsNullOrEmpty(range))
                return JsonRpcResponse.Fail(null, Protocol.InvalidParams, "range is required");

            var tempDir = System.IO.Path.GetTempPath();
            var filePath = System.IO.Path.Combine(tempDir, $"excel_range_{DateTime.Now:yyyyMMdd_HHmmss}.png");
            var result = ExcelReader.CopyRangeAsImage(range, filePath);

            if (result.StartsWith("ok:"))
            {
                try
                {
                    var bytes = System.IO.File.ReadAllBytes(filePath);
                    var base64 = System.Convert.ToBase64String(bytes);
                    return JsonRpcResponse.Success(null, new McpToolResult
                    {
                        content = new List<McpContent>
                        {
                            new McpContent { type = "image", data = base64, mimeType = "image/png" },
                            new McpContent { type = "text", text = $"Image saved to: {filePath}" }
                        }
                    });
                }
                catch { }
            }

            return JsonRpcResponse.Success(null, new McpToolResult
            {
                content = new List<McpContent>
                {
                    new McpContent { type = "text", text = result }
                }
            });
        }

        private JsonRpcResponse HandleUndo(Dictionary<string, object> args)
        {
            var result = Interop.UndoManager.Undo();
            return JsonRpcResponse.Success(null, new McpToolResult
            {
                content = new List<McpContent>
                {
                    new McpContent { type = "text", text = result }
                }
            });
        }

        private JsonRpcResponse HandleExecuteActions(Dictionary<string, object> args)
        {
            if (!args.ContainsKey("actions"))
                return JsonRpcResponse.Fail(null, Protocol.InvalidParams, "actions is required");

            var actionsJson = Protocol.Serializer.Serialize(args["actions"]);
            var actions = Protocol.Serializer.Deserialize<List<Dictionary<string, object>>>(actionsJson);
            var results = ExcelWriter.ExecuteActions(actions);

            return JsonRpcResponse.Success(null, new McpToolResult
            {
                content = new List<McpContent>
                {
                    new McpContent { type = "text", text = Protocol.Serializer.Serialize(results) }
                }
            });
        }
    }
}
