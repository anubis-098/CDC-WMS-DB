// CJ WMS Excel Agent - core: settings, logging and the sync run.
// Written for the C# 5 compiler that ships with .NET Framework 4.x (see build.ps1).
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Net;
using System.Net.Http;
using System.Net.Http.Headers;
using System.Security.Authentication;
using System.Security.Cryptography;
using System.Text;
using System.Threading;
using System.Web.Script.Serialization;

namespace CjWmsAgent
{
    public static class AppPaths
    {
        public static readonly string Folder = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "CJWmsAgent");
        public static readonly string Config = Path.Combine(Folder, "config.json");
        public static readonly string State = Path.Combine(Folder, "state.json");
        public static readonly string Log = Path.Combine(Folder, "agent.log");
        public static readonly string Work = Path.Combine(Folder, "work");
    }

    public class AgentConfig
    {
        public string ServerUrl { get; set; }
        public string SourceFolder { get; set; }
        public int IntervalMinutes { get; set; }
        public int StableSeconds { get; set; }
        public string ProtectedApiKey { get; set; }

        public AgentConfig()
        {
            ServerUrl = "";
            SourceFolder = "";
            IntervalMinutes = 30;
            StableSeconds = 20;
            ProtectedApiKey = "";
        }

        public bool IsComplete
        {
            get { return ServerUrl.Length > 0 && SourceFolder.Length > 0 && ProtectedApiKey.Length > 0; }
        }

        static readonly byte[] Entropy = Encoding.UTF8.GetBytes("CJWmsAgent/api-key");

        // DPAPI: only this Windows account on this computer can read the key back.
        public void SetApiKey(string key)
        {
            byte[] data = ProtectedData.Protect(Encoding.UTF8.GetBytes(key.Trim()), Entropy, DataProtectionScope.CurrentUser);
            ProtectedApiKey = Convert.ToBase64String(data);
        }

        public string GetApiKey()
        {
            if (ProtectedApiKey.Length == 0) throw new AgentException("No agent key saved. Open Settings and enter the key.");
            try
            {
                byte[] data = ProtectedData.Unprotect(Convert.FromBase64String(ProtectedApiKey), Entropy, DataProtectionScope.CurrentUser);
                return Encoding.UTF8.GetString(data);
            }
            catch (CryptographicException)
            {
                throw new AgentException("The saved key belongs to another Windows user. Enter the key again in Settings.");
            }
        }

        public static string NormalizeServerUrl(string text)
        {
            string url = (text ?? "").Trim().TrimEnd('/');
            if (url.Length == 0) return "";
            if (!url.StartsWith("http://", StringComparison.OrdinalIgnoreCase) && !url.StartsWith("https://", StringComparison.OrdinalIgnoreCase))
                url = "https://" + url;
            Uri parsed;
            if (!Uri.TryCreate(url, UriKind.Absolute, out parsed)) throw new AgentException("Server address is not valid: " + text);
            return url;
        }
    }

    public class AgentException : Exception
    {
        public AgentException(string message) : base(message) { }
    }

    public static class Json
    {
        static readonly JavaScriptSerializer Serializer = new JavaScriptSerializer();

        public static string Write(object value) { return Serializer.Serialize(value); }

        public static T Read<T>(string text) { return Serializer.Deserialize<T>(text); }

        public static T ReadFile<T>(string path) where T : class, new()
        {
            if (!File.Exists(path)) return new T();
            try { return Read<T>(File.ReadAllText(path, Encoding.UTF8)) ?? new T(); }
            catch (Exception) { return new T(); }
        }

        public static void WriteFile(string path, object value)
        {
            Directory.CreateDirectory(Path.GetDirectoryName(path));
            string temporary = path + ".tmp";
            File.WriteAllText(temporary, Write(value), new UTF8Encoding(false));
            if (File.Exists(path)) File.Replace(temporary, path, null);
            else File.Move(temporary, path);
        }

        public static string Detail(string body)
        {
            try
            {
                var parsed = Read<Dictionary<string, object>>(body);
                object detail;
                if (parsed != null && parsed.TryGetValue("detail", out detail) && detail != null) return detail.ToString();
            }
            catch (Exception) { }
            return body.Length > 300 ? body.Substring(0, 300) : body;
        }
    }

    public static class ConfigStore
    {
        public static AgentConfig Load() { return Json.ReadFile<AgentConfig>(AppPaths.Config); }
        public static void Save(AgentConfig config) { Json.WriteFile(AppPaths.Config, config); }
    }

    public class UploadState
    {
        public string FileName { get; set; }
        public string Hash { get; set; }
        public string UploadedAt { get; set; }
    }

    public static class AgentLog
    {
        static readonly object Gate = new object();

        public static void Write(string message)
        {
            lock (Gate)
            {
                try
                {
                    Directory.CreateDirectory(AppPaths.Folder);
                    if (File.Exists(AppPaths.Log) && new FileInfo(AppPaths.Log).Length > 1024 * 1024)
                    {
                        string old = AppPaths.Log + ".old";
                        if (File.Exists(old)) File.Delete(old);
                        File.Move(AppPaths.Log, old);
                    }
                    File.AppendAllText(AppPaths.Log, DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss") + "  " + message + "\r\n", new UTF8Encoding(false));
                }
                catch (IOException) { }
            }
        }
    }

    public class SyncResult
    {
        public string Status;     // uploaded | unchanged | waiting | busy | error
        public string Message;
        public string FileName;
        public bool IsError { get { return Status == "error"; } }
    }

    public class HttpResult
    {
        public int Status;
        public string Body;
    }

    public static class SyncEngine
    {
        const string XlsxType = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";

        static HttpClient CreateClient(AgentConfig config)
        {
            // Certificates are checked only by Windows' normal rules; there is no custom validation.
            ServicePointManager.SecurityProtocol |= SecurityProtocolType.Tls12;
            var client = new HttpClient();
            client.Timeout = TimeSpan.FromMinutes(5);
            client.DefaultRequestHeaders.Add("X-Agent-Key", config.GetApiKey());
            return client;
        }

        static bool IsCertificateProblem(Exception error)
        {
            for (var current = error; current != null; current = current.InnerException)
                if (current is AuthenticationException) return true;
            return false;
        }

        static string Innermost(Exception error)
        {
            while (error.InnerException != null) error = error.InnerException;
            return error.Message;
        }

        static HttpResult Send(HttpClient client, HttpMethod method, string url, HttpContent content)
        {
            HttpResponseMessage response;
            try
            {
                var request = new HttpRequestMessage(method, url);
                request.Content = content;
                response = client.SendAsync(request).Result;
            }
            catch (AggregateException error)
            {
                if (error.Flatten().InnerExceptions.Any(IsCertificateProblem))
                    throw new AgentException("Windows does not trust the HTTPS certificate of " + url +
                        ". Install the server's root certificate in Local Computer > Trusted Root Certification Authorities, " +
                        "and make sure the server certificate contains the address used here.");
                throw new AgentException("Could not reach " + url + ": " + Innermost(error));
            }
            using (response)
            {
                return new HttpResult { Status = (int)response.StatusCode, Body = response.Content.ReadAsStringAsync().Result };
            }
        }

        // Returns false when the server refused the agent key, so a wrong key never looks like "no change".
        static bool Heartbeat(HttpClient client, AgentConfig config, string status, string message, string fileName, bool uploaded)
        {
            var payload = new Dictionary<string, object> {
                { "status", status }, { "message", message ?? "" }, { "filename", fileName },
                { "hostname", Environment.MachineName }, { "uploaded", uploaded }
            };
            try
            {
                var result = Send(client, HttpMethod.Post, config.ServerUrl + "/api/file-server/agent-heartbeat",
                    new StringContent(Json.Write(payload), new UTF8Encoding(false), "application/json"));
                if (result.Status != 200) AgentLog.Write("Heartbeat not accepted (HTTP " + result.Status + "): " + Json.Detail(result.Body));
                return result.Status != 401;
            }
            catch (AgentException error)
            {
                AgentLog.Write("Heartbeat failed: " + error.Message);
                return true;
            }
        }

        const string KeyRefused = "Server refused the agent key (wrong key, or this computer's IP is not in AGENT_ALLOWED_IPS).";

        static FileInfo FindLatestWorkbook(string folder)
        {
            if (!Directory.Exists(folder)) throw new AgentException("Excel folder not found: " + folder);
            return new DirectoryInfo(folder).GetFiles("*.xlsx")
                .Where(file => !file.Name.StartsWith("~$") && file.Extension.Equals(".xlsx", StringComparison.OrdinalIgnoreCase))
                .OrderByDescending(file => file.LastWriteTimeUtc).ThenByDescending(file => file.Name)
                .FirstOrDefault();
        }

        // FileShare.ReadWrite lets us read a workbook that Excel still has open.
        static void CopyShared(string source, string destination)
        {
            using (var reader = new FileStream(source, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete))
            using (var writer = new FileStream(destination, FileMode.Create, FileAccess.Write))
            {
                reader.CopyTo(writer);
            }
        }

        static string Sha256(string path)
        {
            using (var sha = SHA256.Create())
            using (var stream = File.OpenRead(path))
            {
                return BitConverter.ToString(sha.ComputeHash(stream)).Replace("-", "");
            }
        }

        static HttpResult Upload(HttpClient client, AgentConfig config, string path, string fileName)
        {
            using (var stream = File.OpenRead(path))
            using (var form = new MultipartFormDataContent())
            {
                var file = new StreamContent(stream);
                file.Headers.ContentType = MediaTypeHeaderValue.Parse(XlsxType);
                // The multipart file name must be ASCII; the real (often Thai) name goes in a UTF-8 field.
                form.Add(file, "file", "upload.xlsx");
                form.Add(new StringContent(fileName, new UTF8Encoding(false)), "filename");
                return Send(client, HttpMethod.Post, config.ServerUrl + "/api/file-server/upload", form);
            }
        }

        public static SyncResult RunOnce(AgentConfig config, bool force)
        {
            // One run at a time across the tray app and any scheduled "--once" run.
            using (var mutex = new Mutex(false, @"Global\CJWmsExcelAgentRun"))
            {
                bool owned = false;
                try
                {
                    try { owned = mutex.WaitOne(0); }
                    catch (AbandonedMutexException) { owned = true; }
                    if (!owned) return new SyncResult { Status = "busy", Message = "Another run is in progress" };
                    return RunLocked(config, force);
                }
                finally
                {
                    if (owned) mutex.ReleaseMutex();
                }
            }
        }

        static SyncResult RunLocked(AgentConfig config, bool force)
        {
            HttpClient client = null;
            FileInfo latest = null;
            try
            {
                client = CreateClient(config);
                latest = FindLatestWorkbook(config.SourceFolder);
                if (latest == null) throw new AgentException("No .xlsx files in " + config.SourceFolder);

                // Wait until the file stops changing so a workbook that is still being saved is not sent half-written.
                Thread.Sleep(TimeSpan.FromSeconds(Math.Max(0, config.StableSeconds)));
                var after = new FileInfo(latest.FullName);
                if (!after.Exists || after.Length != latest.Length || after.LastWriteTimeUtc != latest.LastWriteTimeUtc)
                {
                    AgentLog.Write(latest.Name + " is still being written; will try next run.");
                    if (!Heartbeat(client, config, "waiting", "File is still being written", latest.Name, false)) throw new AgentException(KeyRefused);
                    return new SyncResult { Status = "waiting", Message = "File is still being written", FileName = latest.Name };
                }

                Directory.CreateDirectory(AppPaths.Work);
                string copy = Path.Combine(AppPaths.Work, "upload.xlsx");
                try
                {
                    CopyShared(latest.FullName, copy);
                    string hash = Sha256(copy);
                    var state = Json.ReadFile<UploadState>(AppPaths.State);
                    if (!force && state.Hash == hash && state.FileName == latest.Name)
                    {
                        string message = "No change since " + state.UploadedAt;
                        AgentLog.Write("No change in " + latest.Name + ".");
                        if (!Heartbeat(client, config, "unchanged", message, latest.Name, false)) throw new AgentException(KeyRefused);
                        return new SyncResult { Status = "unchanged", Message = message, FileName = latest.Name };
                    }

                    var result = Upload(client, config, copy, latest.Name);
                    if (result.Status != 200)
                        throw new AgentException("Server refused the upload (HTTP " + result.Status + "): " + Json.Detail(result.Body));

                    string now = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss");
                    Json.WriteFile(AppPaths.State, new UploadState { FileName = latest.Name, Hash = hash, UploadedAt = now });
                    AgentLog.Write("Uploaded " + latest.Name + " (" + Math.Round(latest.Length / 1024.0) + " KB).");
                    Heartbeat(client, config, "uploaded", "Uploaded " + latest.Name, latest.Name, true);
                    return new SyncResult { Status = "uploaded", Message = "Uploaded at " + now, FileName = latest.Name };
                }
                finally
                {
                    try { File.Delete(copy); } catch (IOException) { }
                }
            }
            catch (Exception error)
            {
                string message = error is AgentException ? error.Message : error.GetType().Name + ": " + error.Message;
                AgentLog.Write("ERROR: " + message);
                string fileName = latest != null ? latest.Name : null;
                if (client != null) Heartbeat(client, config, "error", message, fileName, false);  // best effort
                return new SyncResult { Status = "error", Message = message, FileName = fileName };
            }
            finally
            {
                if (client != null) client.Dispose();
            }
        }

        // Used by the Settings window: checks the address, the certificate and the key.
        public static string TestConnection(AgentConfig config)
        {
            using (var client = CreateClient(config))
            {
                var health = Send(client, HttpMethod.Get, config.ServerUrl + "/api/health", null);
                if (health.Status != 200) return "Server answered HTTP " + health.Status + ". Check the address and port.";
                var beat = Send(client, HttpMethod.Post, config.ServerUrl + "/api/file-server/agent-heartbeat",
                    new StringContent(Json.Write(new Dictionary<string, object> {
                        { "status", "test" }, { "message", "Connection test" }, { "hostname", Environment.MachineName }
                    }), new UTF8Encoding(false), "application/json"));
                if (beat.Status == 401) return "Server reached, but it refused the agent key (wrong key, or this computer's IP is not in AGENT_ALLOWED_IPS).";
                if (beat.Status != 200) return "Server reached, but the agent check failed (HTTP " + beat.Status + "): " + Json.Detail(beat.Body);
                return "OK: server reached and agent key accepted.";
            }
        }

    }
}
