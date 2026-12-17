// Windows Service Control Manager and HTTP.sys adapter for the Node application.
// Compiled with the .NET Framework installed on WIN-ABRA. No certificate export.
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Net;
using System.Net.Http;
using System.ServiceProcess;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;

internal sealed class OutlookPilotService : ServiceBase
{
    private readonly HttpListener listener = new HttpListener();
    private readonly Process worker = new Process();
    private readonly HttpClient client = new HttpClient(new HttpClientHandler {
        UseProxy = false, AllowAutoRedirect = false, UseCookies = false
    }) { Timeout = TimeSpan.FromSeconds(4), MaxResponseContentBufferSize = 524288 };
    private volatile bool stopping;
    private long htmlLoads, scriptLoads, accepted, denied, skipped, failed;
    private long appliedNew, appliedReply, eventUnauthorized;
    private long probeAuto, probeManual;
    private readonly SortedDictionary<string, long> failures = new SortedDictionary<string, long>(StringComparer.Ordinal);
    private static readonly Regex diagnostic = new Regex(
        @"\A/api/v1/signature\?event=(applied-new|applied-reply|compose|format|type|sender|sso|fetch|response|changed|write|timeout|sso-130[0-9]{2}|write-[0-9]{1,5})\z");

    public static void Main() { Run(new OutlookPilotService()); }
    private OutlookPilotService() { ServiceName = "HagemannOutlookPilot"; }

    // Failure reports are unauthenticated hints. Bound their cardinality and
    // keep the authenticated success counters independent of that limit.
    private void CountFailure(string name)
    {
        lock (failures) {
            long count;
            if (!failures.TryGetValue(name, out count) && failures.Count >= 32) return;
            failures[name] = count + 1;
        }
    }

    private void CountApplied(string name, int status)
    {
        if (status == 401) Interlocked.Increment(ref eventUnauthorized);
        else if (status == 204) {
            if (name == "applied-new") Interlocked.Increment(ref appliedNew);
            if (name == "applied-reply") Interlocked.Increment(ref appliedReply);
        }
    }

    // Only the verified Node response may mark a forms request. Keep the
    // marker inside the service and ignore missing, repeated or unknown values.
    private void CountProbe(HttpResponseMessage reply)
    {
        IEnumerable<string> values;
        if (!reply.Headers.TryGetValues("X-Hagemann-Probe", out values)) return;
        switch (String.Join(",", values)) {
            case "auto": Interlocked.Increment(ref probeAuto); break;
            case "manual": Interlocked.Increment(ref probeManual); break;
        }
    }

    private byte[] Counters()
    {
        var stats = new StringBuilder();
        stats.AppendFormat("HTML={0} JS={1} Signature={2} Denied={3} Skipped={4} Failed={5}",
            htmlLoads, scriptLoads, accepted, denied, skipped, failed);
        stats.AppendFormat(" applied-new={0} applied-reply={1} event-unauthorized={2}",
            appliedNew, appliedReply, eventUnauthorized);
        lock (failures) {
            foreach (var item in failures) stats.AppendFormat(" {0}={1}", item.Key, item.Value);
        }
        return Encoding.ASCII.GetBytes(stats.ToString());
    }

    protected override void OnStart(string[] args)
    {
        string root = AppDomain.CurrentDomain.BaseDirectory;
        string config = Path.Combine(root, "pilot.env");
        var start = new ProcessStartInfo(@"C:\Program Files\nodejs\node.exe",
            "--env-file=pilot.env service/apps/server/dist/server.mjs") {
            WorkingDirectory = root, UseShellExecute = false, CreateNoWindow = true,
            RedirectStandardInput = true, RedirectStandardOutput = true
        };
        if (!File.Exists(config)) throw new FileNotFoundException("Missing pilot configuration");
        start.EnvironmentVariables["LOCALAPPDATA"] = Path.GetFullPath(Path.Combine(root, "..", "data"));
        start.EnvironmentVariables["PORT"] = "0";
        start.EnvironmentVariables["LOG_LEVEL"] = "silent";
        start.EnvironmentVariables.Remove("NODE_OPTIONS");
        start.EnvironmentVariables.Remove("PF_EXCHANGE_CLEARED");
        start.EnvironmentVariables.Remove("PF_FORMS_EXCHANGE_CLEARED");
        start.EnvironmentVariables.Remove("ADDIN_PROBE_OID");
        worker.StartInfo = start;
        worker.EnableRaisingEvents = true;
        worker.Exited += delegate { if (!stopping) Environment.Exit(1); };
        worker.Start();
        try {
            var ready = worker.StandardOutput.ReadLineAsync();
            int port;
            if (!ready.Wait(12000) || !Int32.TryParse(ready.Result, out port) || port < 1 || port > 65535)
                throw new InvalidOperationException("Node failed to bind loopback");
            client.BaseAddress = new Uri("http://127.0.0.1:" + port + "/");
            listener.Prefixes.Add("https://win-abra.hgmann.local:3187/");
            // Some ARR installations preserve the browser's original Host.
            listener.Prefixes.Add("https://outlook.hgmann.local:3187/");
            listener.Start();
            listener.BeginGetContext(Accept, null);
        } catch { OnStop(); throw; }
    }

    private async void Accept(IAsyncResult result)
    {
        HttpListenerContext context;
        try {
            context = listener.EndGetContext(result);
            listener.BeginGetContext(Accept, null);
        } catch { if (!stopping) Environment.Exit(1); return; }
        using (var response = context.Response) {
            try {
                var request = context.Request;
                response.Headers["Cache-Control"] = "no-store";
                response.Headers["X-Content-Type-Options"] = "nosniff";
                var remote = request.RemoteEndPoint.Address;
                string source = remote.IsIPv4MappedToIPv6 ? remote.MapToIPv4().ToString() : remote.ToString();
                if (source != "192.168.1.13" && source != "192.168.1.112") {
                    response.StatusCode = 403;
                    return;
                }
                // Service-local counters for distinguishing Outlook's own signature
                // from an actual authenticated fetch. No request data is retained.
                if (source == "192.168.1.112" && request.HttpMethod == "GET" &&
                    request.RawUrl == "/pilot-counters") {
                    var stats = Counters();
                    response.Headers["X-Hagemann-Probe-Auto"] = Interlocked.Read(ref probeAuto).ToString(CultureInfo.InvariantCulture);
                    response.Headers["X-Hagemann-Probe-Manual"] = Interlocked.Read(ref probeManual).ToString(CultureInfo.InvariantCulture);
                    response.ContentType = "text/plain";
                    response.ContentLength64 = stats.Length;
                    response.OutputStream.Write(stats, 0, stats.Length);
                    return;
                }
                if ((request.HttpMethod != "GET" && request.HttpMethod != "HEAD") ||
                    request.HasEntityBody || request.Url.AbsolutePath.Length < 2 ||
                    request.Url.AbsolutePath.IndexOfAny(new [] {'\\', '%', ':'}) != -1 ||
                    request.Url.AbsolutePath.Contains("//") || worker.HasExited) {
                    response.StatusCode = 400;
                    return;
                }
                var address = new Uri(client.BaseAddress, request.Url.PathAndQuery);
                if (address.Authority != client.BaseAddress.Authority || address.Scheme != "http") {
                    response.StatusCode = 400;
                    return;
                }
                string eventName = null;
                if (address.AbsolutePath == "/api/v1/signature" && request.QueryString.GetValues("event") != null) {
                    // Reject extra, duplicate, encoded or unrecognized parameters.
                    var match = diagnostic.Match(request.RawUrl);
                    if (source != "192.168.1.13" || request.HttpMethod != "GET" || !match.Success) {
                        response.StatusCode = 400;
                        return;
                    }
                    eventName = match.Groups[1].Value;
                    if (eventName != "applied-new" && eventName != "applied-reply") {
                        CountFailure(eventName);
                        response.StatusCode = 204;
                        return;
                    }
                    // Only Node can validate the Office access token and acknowledge
                    // an applied event. Never count that 204 as a skipped signature.
                }
                using (var message = new HttpRequestMessage(new HttpMethod(request.HttpMethod), address)) {
                    string auth = request.Headers["Authorization"];
                    if (auth != null && address.AbsolutePath == "/api/v1/signature")
                        message.Headers.TryAddWithoutValidation("Authorization", auth);
                    using (var reply = await client.SendAsync(message)) {
                        response.StatusCode = (int)reply.StatusCode;
                        if (source == "192.168.1.13" && request.HttpMethod == "GET") {
                            switch (address.AbsolutePath) {
                                case "/addin/runtime.html": Interlocked.Increment(ref htmlLoads); break;
                                case "/addin/runtime.js": Interlocked.Increment(ref scriptLoads); break;
                                case "/api/v1/signature":
                                    if (eventName != null) {
                                        CountApplied(eventName, response.StatusCode);
                                        break;
                                    }
                                    switch (response.StatusCode) {
                                        case 200:
                                            Interlocked.Increment(ref accepted);
                                            CountProbe(reply);
                                            break;
                                        case 401: Interlocked.Increment(ref denied); break;
                                        case 204:
                                            Interlocked.Increment(ref skipped);
                                            CountProbe(reply);
                                            break;
                                        default: Interlocked.Increment(ref failed); break;
                                    }
                                    break;
                            }
                        }
                        if (reply.Content.Headers.ContentType != null)
                            response.ContentType = reply.Content.Headers.ContentType.ToString();
                        var bytes = await reply.Content.ReadAsByteArrayAsync();
                        response.ContentLength64 = reply.Content.Headers.ContentLength ?? bytes.Length;
                        if (request.HttpMethod == "GET" && bytes.Length > 0)
                            await response.OutputStream.WriteAsync(bytes, 0, bytes.Length);
                    }
                }
            } catch {
                try { response.StatusCode = 503; } catch { }
            }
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
