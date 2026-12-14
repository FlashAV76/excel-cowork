using System;
using System.IO;
using System.Net;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using ExcelAiAddin.Utils;

namespace ExcelAiAddin.Mcp
{
    public class ExcelMcpServer
    {
        private readonly int _port;
        private HttpListener _listener;
        private CancellationTokenSource _cts;
        private ToolHandlers _toolHandlers;

        public ExcelMcpServer(int port)
        {
            _port = port;
            _toolHandlers = new ToolHandlers();
        }

        public bool Start()
        {
            try
            {
                _cts = new CancellationTokenSource();
                _listener = new HttpListener();
                _listener.Prefixes.Add($"http://localhost:{_port}/");
                _listener.Start();
                LogManager.Info($"MCP Server listening on http://localhost:{_port}/");
                Task.Run(() => ListenLoop(_cts.Token));
                return true;
            }
            catch (HttpListenerException)
            {
                if (PingServer())
                {
                    LogManager.Info($"MCP Server port {_port} occupied by another Excel instance, skipping");
                    return false;
                }
                LogManager.Error($"MCP Server port {_port} occupied by unknown process");
                return false;
            }
            catch (Exception ex)
            {
                LogManager.Error("MCP Server start failed", ex);
                return false;
            }
        }

        private bool PingServer()
        {
            try
            {
                var url = $"http://localhost:{_port}/mcp/ping";
                var request = System.Net.WebRequest.Create(url) as System.Net.HttpWebRequest;
                request.Timeout = 2000;
                using (var resp = request.GetResponse())
                using (var reader = new StreamReader(resp.GetResponseStream()))
                {
                    var body = reader.ReadToEnd();
                    return body.Contains("ExcelAiAddin");
                }
            }
            catch
            {
                return false;
            }
        }

        public void Stop()
        {
            LogManager.Info("MCP Server stopping");
            _cts?.Cancel();
            _listener?.Stop();
            _listener?.Close();
        }

        private async Task ListenLoop(CancellationToken token)
        {
            while (!token.IsCancellationRequested)
            {
                try
                {
                    var context = await _listener.GetContextAsync();
                    ProcessRequest(context);
                }
                catch (HttpListenerException) when (token.IsCancellationRequested)
                {
                    break;
                }
                catch (Exception ex)
                {
                    LogManager.Error("MCP Server listen error", ex);
                }
            }
        }

        private void ProcessRequest(HttpListenerContext context)
        {
            var response = context.Response;
            try
            {
                var request = context.Request;

                if (request.HttpMethod == "GET" && request.Url.AbsolutePath == "/mcp/ping")
                {
                    WriteJsonResponse(response, 200, "{\"status\":\"pong\",\"product\":\"ExcelAiAddin\"}");
                    return;
                }

                if (request.HttpMethod == "GET" && request.Url.AbsolutePath == "/")
                {
                    WriteJsonResponse(response, 200, "{\"status\":\"Excel MCP Server running\"}");
                    return;
                }

                if (request.HttpMethod == "POST" && request.Url.AbsolutePath == "/mcp")
                {
                    string body;
                    using (var reader = new StreamReader(request.InputStream, Encoding.UTF8))
                    {
                        body = reader.ReadToEnd();
                    }

                    var rpcResponse = _toolHandlers.HandleRequest(body);
                    if (rpcResponse != null)
                    {
                        var json = rpcResponse.ToJson();
                        WriteJsonResponse(response, 200, json);
                    }
                    else
                    {
                        response.StatusCode = 202;
                        response.OutputStream.Close();
                    }
                    return;
                }

                WriteJsonResponse(response, 404, "{\"error\":\"Not found\"}");
            }
            catch (Exception ex)
            {
                LogManager.Error("MCP Server request handling error", ex);
                try
                {
                    WriteJsonResponse(response, 500,
                        "{\"jsonrpc\":\"2.0\",\"error\":{\"code\":-32603,\"message\":\"Internal error\"}}");
                }
                catch { }
            }
        }

        private void WriteJsonResponse(HttpListenerResponse response, int statusCode, string body)
        {
            response.StatusCode = statusCode;
            response.ContentType = "application/json";
            response.Headers.Add("Access-Control-Allow-Origin", "*");
            var buffer = Encoding.UTF8.GetBytes(body);
            response.ContentLength64 = buffer.Length;
            response.OutputStream.Write(buffer, 0, buffer.Length);
            response.OutputStream.Close();
        }
    }
}
