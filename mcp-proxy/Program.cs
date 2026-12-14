using System;
using System.IO;
using System.Net;
using System.Text;

namespace ExcelAiMcpProxy
{
    class Program
    {
        static void Main()
        {
            Console.InputEncoding = Encoding.UTF8;
            Console.OutputEncoding = Encoding.UTF8;

            string line;
            while ((line = Console.ReadLine()) != null)
            {
                try
                {
                    var request = WebRequest.Create("http://localhost:52000/mcp");
                    request.Method = "POST";
                    request.ContentType = "application/json";
                    request.Timeout = 15000;

                    var body = Encoding.UTF8.GetBytes(line);
                    request.ContentLength = body.Length;
                    using (var stream = request.GetRequestStream())
                        stream.Write(body, 0, body.Length);

                    using (var response = request.GetResponse())
                    using (var reader = new StreamReader(response.GetResponseStream(), Encoding.UTF8))
                    {
                        var json = reader.ReadToEnd();
                        Console.WriteLine(json);
                    }
                }
                catch (Exception ex)
                {
                    var err = $"{{\"jsonrpc\":\"2.0\",\"id\":null,\"error\":{{\"code\":-32603,\"message\":\"{ex.Message.Replace("\"", "\\\"")}\"}}}}";
                    Console.WriteLine(err);
                }
            }
        }
    }
}
