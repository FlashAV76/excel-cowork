using System;
using System.Collections.Generic;
using System.Web.Script.Serialization;

namespace ExcelAiAddin.Mcp
{
    public class JsonRpcRequest
    {
        public string jsonrpc { get; set; } = "2.0";
        public object id { get; set; }
        public string method { get; set; }
        public Dictionary<string, object> @params { get; set; }
    }

    public class JsonRpcResponse
    {
        public string jsonrpc { get; set; } = "2.0";
        public object id { get; set; }
        public object result { get; set; }
        public JsonRpcError error { get; set; }

        [ScriptIgnore]
        public bool IsError => error != null;

        public static JsonRpcResponse Success(object id, object result)
        {
            return new JsonRpcResponse { id = id, result = result };
        }

        public static JsonRpcResponse Fail(object id, int code, string message)
        {
            return new JsonRpcResponse
            {
                id = id,
                error = new JsonRpcError { code = code, message = message }
            };
        }

        public string ToJson()
        {
            var json = Protocol.Serializer.Serialize(this);
            if (error == null)
                json = json.Replace(",\"error\":null", "").Replace("\"error\":null,", "");
            return json;
        }
    }

    public class JsonRpcError
    {
        public int code { get; set; }
        public string message { get; set; }
    }

    public static class Protocol
    {
        public static readonly JavaScriptSerializer Serializer = new JavaScriptSerializer();

        public const int ParseError = -32700;
        public const int InvalidRequest = -32600;
        public const int MethodNotFound = -32601;
        public const int InvalidParams = -32602;
        public const int InternalError = -32603;

        public static JsonRpcRequest ParseRequest(string json)
        {
            return Serializer.Deserialize<JsonRpcRequest>(json);
        }

        public static bool TryGetParam<T>(Dictionary<string, object> args, string key, out T value)
        {
            value = default;
            if (args == null || !args.ContainsKey(key)) return false;
            try
            {
                var val = args[key];
                if (val == null) return false;
                value = (T)Convert.ChangeType(val, typeof(T));
                return true;
            }
            catch
            {
                try
                {
                    var json = Serializer.Serialize(args[key]);
                    value = Serializer.Deserialize<T>(json);
                    return true;
                }
                catch
                {
                    return false;
                }
            }
        }
    }

    public class McpTool
    {
        public string name { get; set; }
        public string description { get; set; }
        public object inputSchema { get; set; }
    }

    public class McpToolResult
    {
        public List<McpContent> content { get; set; } = new List<McpContent>();
    }

    public class McpContent
    {
        public string type { get; set; } = "text";
        public string text { get; set; }
        public string data { get; set; }
        public string mimeType { get; set; }
    }
}
