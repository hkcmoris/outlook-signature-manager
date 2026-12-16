// .NET Framework adapter for HTTP.sys and the private Node admin worker.
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Net;
using System.Net.Http;
using System.Net.Http.Headers;
using System.ServiceProcess;
using System.Text.RegularExpressions;
using System.Threading.Tasks;

internal sealed class OutlookAdminService : ServiceBase
{
    private const int MaxBody = 512 * 1024;
    private static readonly Regex ReadRoute = new Regex(
        @"^/(?:assets/[a-zA-Z0-9_-]+\.(?:css|js)|auth/(?:login|session|callback)|api/v1/dashboard)?\z");
    private static readonly Regex WriteRoute = new Regex(
        @"^/(?:auth/logout|api/v1/(?:campaign/(?:assign|restore|end)|accounts/ondrej\.moravec(?:@|%40)hagemann\.cz/" +
        @"(?:resolve|versions(?:/[0-9a-f]{8}-(?:[0-9a-f]{4}-){3}[0-9a-f]{12}/verify)?)))\z");
    private static readonly Regex Home = new Regex(@"^/(?:\?auth=(?:failed|denied|logout|expired))?\z");
    private static readonly string[] RequestHeaders = {
        "Cookie", "Origin", "X-Signature-Admin", "Sec-Fetch-Site"
    };
    private static readonly string[] ResponseHeaders = {
        "Set-Cookie", "Content-Security-Policy", "Permissions-Policy", "Strict-Transport-Security",
        "Cross-Origin-Resource-Policy", "Cross-Origin-Opener-Policy", "Cross-Origin-Embedder-Policy",
        "Pragma", "Vary"
    };
    private readonly HttpListener listener = new HttpListener { IgnoreWriteExceptions = true };
    private readonly Process worker = new Process();
    private readonly HttpClient client = new HttpClient(new HttpClientHandler {
        UseProxy = false, AllowAutoRedirect = false, UseCookies = false
    }) { Timeout = TimeSpan.FromSeconds(25), MaxResponseContentBufferSize = 16 * 1024 * 1024 };
    private volatile bool stopping;

    public static void Main() { Run(new OutlookAdminService()); }
    private OutlookAdminService() { ServiceName = "HagemannOutlookAdmin"; }

    protected override void OnStart(string[] args)
    {
        string root = AppDomain.CurrentDomain.BaseDirectory;
        if (!File.Exists(Path.Combine(root, "admin.env"))) throw new FileNotFoundException("Missing admin configuration");
        var start = new ProcessStartInfo(@"C:\Program Files\nodejs\node.exe",
            "--env-file=admin.env service/apps/server/dist/admin.mjs") {
            WorkingDirectory = root, UseShellExecute = false, CreateNoWindow = true,
            RedirectStandardInput = true, RedirectStandardOutput = true, RedirectStandardError = true
        };
        start.EnvironmentVariables["LOCALAPPDATA"] = @"C:\ProgramData\HagemannOutlookPilot\data";
        start.EnvironmentVariables["PORT"] = "0";
        start.EnvironmentVariables["LOG_LEVEL"] = "silent";
        start.EnvironmentVariables.Remove("NODE_OPTIONS");
        start.EnvironmentVariables.Remove("PF_EXCHANGE_CLEARED");
        worker.StartInfo = start;
        worker.EnableRaisingEvents = true;
        worker.Exited += delegate { if (!stopping) Environment.Exit(1); };
        worker.Start();
        try {
            worker.BeginErrorReadLine();
            var ready = worker.StandardOutput.ReadLineAsync();
            int port;
            if (!ready.Wait(12000) || !Int32.TryParse(ready.Result, out port) || port < 1 || port > 65535)
                throw new InvalidOperationException("Node failed to bind loopback");
            client.BaseAddress = new Uri("http://127.0.0.1:" + port + "/");
            listener.Prefixes.Add("https://win-abra.hgmann.local:3189/");
            listener.Prefixes.Add("https://outlook.hgmann.local:3189/");
            listener.Start();
            listener.BeginGetContext(Accept, null);
        } catch { OnStop(); throw; }
    }

    private static bool SafeText(string value)
    {
        if (value.Length > 8192) return false;
        foreach (char c in value) if (c < ' ' || c > '~') return false;
        return true;
    }

    private static bool Allowed(string method, string raw)
    {
        if (String.IsNullOrEmpty(raw) || !SafeText(raw) || raw.IndexOfAny(new [] {'\\', '#', ' '}) >= 0)
            return false;
        if (method == "POST") return WriteRoute.IsMatch(raw);
        if (method != "GET" && method != "HEAD") return false;
        return ReadRoute.IsMatch(raw) || Home.IsMatch(raw) || raw.StartsWith("/auth/callback?", StringComparison.Ordinal);
    }

    private static bool AllowedLocation(string value)
    {
        if (!SafeText(value) || value.Contains("\\")) return false;
        if (Home.IsMatch(value)) return true;
        Uri uri;
        if (!Uri.TryCreate(value, UriKind.Absolute, out uri) || uri.Scheme != "https" ||
            !uri.IsDefaultPort || uri.UserInfo != "" || uri.Fragment != "") return false;
        return (uri.Host == "outlook.hgmann.local" && Home.IsMatch(uri.PathAndQuery)) ||
            (uri.Host == "login.microsoftonline.com" &&
             uri.AbsolutePath.EndsWith("/oauth2/v2.0/authorize", StringComparison.Ordinal));
    }

    private static async Task<int> CopyBody(HttpListenerRequest request, HttpRequestMessage message)
    {
        if (request.HttpMethod != "POST") return request.HasEntityBody ? 400 : 0;
        if (request.ContentLength64 > MaxBody) return 413;
        if (!request.HasEntityBody && request.RawUrl == "/auth/logout") return 0;
        MediaTypeHeaderValue type;
        if (request.Headers["Content-Encoding"] != null ||
            !MediaTypeHeaderValue.TryParse(request.ContentType, out type) ||
            !String.Equals(type.MediaType, "application/json", StringComparison.OrdinalIgnoreCase)) return 415;
        using (var buffer = new MemoryStream()) {
            byte[] chunk = new byte[8192];
            int read;
            while ((read = await request.InputStream.ReadAsync(chunk, 0, chunk.Length)) > 0) {
                if (buffer.Length + read > MaxBody) return 413;
                buffer.Write(chunk, 0, read);
            }
            message.Content = new ByteArrayContent(buffer.ToArray());
            message.Content.Headers.ContentType = new MediaTypeHeaderValue("application/json");
        }
        return 0;
    }

    private async Task Forward(HttpListenerRequest request, HttpListenerResponse response)
    {
        response.Headers["Cache-Control"] = "no-store";
        response.Headers["X-Content-Type-Options"] = "nosniff";
        response.Headers["X-Frame-Options"] = "DENY";
        response.Headers["Referrer-Policy"] = "no-referrer";
        var ip = request.RemoteEndPoint.Address;
        string source = ip.IsIPv4MappedToIPv6 ? ip.MapToIPv4().ToString() : ip.ToString();
        if (!request.IsSecureConnection || (source != "192.168.1.13" && source != "192.168.1.112")) {
            response.StatusCode = 403;
            return;
        }
        if (!Allowed(request.HttpMethod, request.RawUrl)) { response.StatusCode = 404; return; }
        var address = new Uri(client.BaseAddress, request.RawUrl);
        if (address.Authority != client.BaseAddress.Authority || address.Scheme != "http" || worker.HasExited) {
            response.StatusCode = 503;
            return;
        }
        using (var message = new HttpRequestMessage(new HttpMethod(request.HttpMethod), address)) {
            foreach (string name in RequestHeaders) {
                string value = request.Headers[name];
                if (value == null) continue;
                if (!SafeText(value) || !message.Headers.TryAddWithoutValidation(name, value)) {
                    response.StatusCode = 400;
                    return;
                }
            }
            int error = await CopyBody(request, message);
            if (error != 0) { response.StatusCode = error; return; }
            using (var reply = await client.SendAsync(message)) {
                string signIn = null;
                response.StatusCode = (int)reply.StatusCode;
                if (response.StatusCode >= 300 && response.StatusCode < 400) {
                    Uri location = reply.Headers.Location;
                    if (location == null || !AllowedLocation(location.OriginalString)) {
                        response.StatusCode = 502;
                        return;
                    }
                    if (location.IsAbsoluteUri && location.Host == "login.microsoftonline.com") {
                        if (request.RawUrl != "/auth/login") { response.StatusCode = 502; return; }
                        // ARR rewrites external Location headers to the internal IIS hostname.
                        // Keep its settings intact for all sites and navigate from a no-store page.
                        signIn = WebUtility.HtmlEncode(location.OriginalString);
                        response.StatusCode = 200;
                    } else {
                        response.RedirectLocation = location.OriginalString;
                    }
                }
                foreach (string name in ResponseHeaders) {
                    IEnumerable<string> values;
                    if (reply.Headers.TryGetValues(name, out values)) {
                        // Keep individual Set-Cookie fields intact, including commas in Expires.
                        foreach (string value in values) {
                            if (!SafeText(value)) throw new InvalidDataException();
                            response.AppendHeader(name, value);
                        }
                    }
                }
                if (reply.Content.Headers.ContentType != null)
                    response.ContentType = reply.Content.Headers.ContentType.ToString();
                var bytes = await reply.Content.ReadAsByteArrayAsync();
                if (signIn != null) {
                    response.ContentType = "text/html; charset=utf-8";
                    bytes = System.Text.Encoding.UTF8.GetBytes(
                        "<!doctype html><html lang=\"cs\"><meta charset=\"utf-8\">" +
                        "<meta http-equiv=\"refresh\" content=\"0;url=" + signIn + "\">" +
                        "<title>Microsoft 365 | HAGEMANN</title>" +
                        "<a href=\"" + signIn + "\">Pokra&#269;ovat na Microsoft 365</a></html>");
                }
                if (request.HttpMethod == "HEAD") {
                    response.ContentLength64 = reply.Content.Headers.ContentLength ?? 0;
                } else if (response.StatusCode != 204) {
                    response.ContentLength64 = bytes.Length;
                    if (bytes.Length > 0) await response.OutputStream.WriteAsync(bytes, 0, bytes.Length);
                }
            }
        }
    }

    private async void Accept(IAsyncResult result)
    {
        HttpListenerContext context;
        try {
            context = listener.EndGetContext(result);
            listener.BeginGetContext(Accept, null);
        } catch { if (!stopping) Environment.Exit(1); return; }
        try { await Forward(context.Request, context.Response); }
        catch {
            // Never log a request, callback URL, header, response body or exception payload.
            try { context.Response.StatusCode = 503; } catch { }
        } finally {
            try { context.Response.Close(); } catch { }
        }
    }

    protected override void OnStop()
    {
        stopping = true;
        listener.Close();
        client.Dispose();
        if (!worker.HasExited) {
            worker.StandardInput.Close();
            if (!worker.WaitForExit(5000)) worker.Kill();
        }
        worker.Dispose();
    }
}
