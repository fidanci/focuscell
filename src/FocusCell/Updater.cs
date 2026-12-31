using System;
using System.IO;
using System.Net;
using System.Reflection;
using System.Runtime.Serialization;
using System.Runtime.Serialization.Json;
using System.Security.Cryptography;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using ExcelDna.Integration;
using Microsoft.Win32;

namespace FocusCell
{
    /// <summary>
    /// Keeps the installed add-in up to date from GitHub Releases.
    ///
    /// Once a day, on a background thread, it asks GitHub for the latest release. If that release is
    /// newer, it downloads the add-in for this Excel's bitness and its signature. The signature must
    /// verify against a key built into this file (see tools/Publish-Release.ps1), over the version,
    /// the file name and the file's bytes, so a changed file, an older version or the other bitness's
    /// file is refused. A verified file replaces the installed one in place; Excel loads it the next
    /// time it starts. Any failure leaves the installed add-in as it is and is tried again next day.
    /// The ribbon's Check for Updates button runs the same check at once (<see cref="CheckNow"/>).
    /// </summary>
    internal static class Updater
    {
        private const string Repository = "fidanci/focuscell";
        private const int MaxDownloadBytes = 20 * 1024 * 1024;
        private const int TimeoutMs = 30000;
        private static readonly TimeSpan CheckInterval = TimeSpan.FromHours(24);

        // Public keys of the release signing key. To change keys, ship a release that lists both the
        // old and the new key, sign later releases with the new key, then remove the old one.
        private static readonly string[] PublicKeys =
        {
            "<RSAKeyValue><Modulus>nHKVuNJtqUJvmfZwXqrS/e8Hdzk0Lhq0cuseVnBmvkSL8uhmx6CUbNwH5UlQtT2LBjeCjgPSwkVhZ45aIQvl8Oc05YQlqMB2biQHvP98sukSDwBoY4/StM2HBKJoUuorNTZoz/zx+2+BVZSC8Av2vBkNVHaE09XfoV2S8YN8ZqRd/3t82BZP7dHgN6cxntBgQgDWdVehX6XeGrx8CaF+rU9uD05mCzSZzotQ0GbcgeMXXXNNWzPQpQGRuUhCYfOB2P5D1zMEFnWZdU3jBsvxbQhdkkD41w9+T4zXPtrJRqpfdKOyhXVyJIxuXYfg+48qhH5r7jiT3VLuGcDfy1d0CGWNGj6z8GZzWVC0q0Csq2GanzYoGayphZdXJvYZuuyK5qSpuGdk9X0OwiGzyWwQb+8OgNK1LfkndVUciF+0kKwAAFF/4666vvbvxpQ0Cp6oKZP5guySvlwgxI4DDT8/ngDqiniPibcdr1r4sPxqlHAoeSi08DCmCHj79vJvLh5J</Modulus><Exponent>AQAB</Exponent></RSAKeyValue>",
        };

        private static readonly Regex TagPattern = new Regex(@"^v(0|[1-9]\d{0,4})\.(0|[1-9]\d{0,4})\.(0|[1-9]\d{0,4})$");

        private static string ApiUrl = "https://api.github.com/repos/" + Repository + "/releases/latest";
        private static string DownloadBase = "https://github.com/" + Repository + "/releases/download/";
        private static string[] Keys = PublicKeys;

        /// <summary>Version of an update that has been installed and takes effect when Excel restarts.</summary>
        public static string PendingVersion { get; private set; }

        /// <summary>What a check found.</summary>
        public enum Result { UpToDate, Installed, Failed }

        private static string _xll;
        private static int _checking; // 1 while a check runs

        public static Version CurrentVersion => Assembly.GetExecutingAssembly().GetName().Version;

        public static void Start()
        {
            _xll = ExcelDnaUtil.XllPath;
            DeleteQuietly(_xll + ".old");
            DeleteQuietly(_xll + ".new");
#if DEBUG
            UseDevServer();
#endif
            if (!Settings.AutoUpdate || DateTime.UtcNow - Settings.LastUpdateCheck < CheckInterval) return;
            Begin(null);
        }

        /// <summary>
        /// Checks now, whatever the setting and the day, and hands the result to
        /// <paramref name="done"/> on Excel's thread. Does nothing while a check is already running.
        /// </summary>
        public static void CheckNow(Action<Result> done)
        {
            if (PendingVersion != null) done(Result.Installed);
            else Begin(done);
        }

        private static void Begin(Action<Result> done)
        {
            if (_xll == null || Interlocked.CompareExchange(ref _checking, 1, 0) != 0) return;
            var thread = new Thread(() =>
            {
                Result result = Run(_xll);
                Volatile.Write(ref _checking, 0);
                ExcelAsyncUtil.QueueAsMacro(() =>
                {
                    Ribbon.Invalidate();
                    done?.Invoke(result);
                });
            }) { IsBackground = true, Priority = ThreadPriority.BelowNormal, Name = "FocusCell update" };
            thread.Start();
        }

        private static Result Run(string xll)
        {
            try
            {
                Settings.SetLastUpdateCheck(DateTime.UtcNow);
                // Inside Excel, .NET does not know the add-in's target framework and offers only SSL 3
                // and TLS 1.0, which GitHub refuses. Add TLS 1.2, keeping what the process already allows.
                ServicePointManager.SecurityProtocol |= SecurityProtocolType.Tls12;
                string version = LatestVersion();
                if (version == null) return Result.Failed;
                if (new Version(version) <= CurrentVersion) return Result.UpToDate;

                string asset = Environment.Is64BitProcess ? "FocusCell64.xll" : "FocusCell32.xll";
                string url = DownloadBase + "v" + version + "/" + asset;
                byte[] file = Download(url, MaxDownloadBytes);
                byte[] signature = Convert.FromBase64String(Encoding.ASCII.GetString(Download(url + ".sig", 4096)).Trim());
                if (!Verify(version, asset, file, signature))
                {
                    Log.Write("update: signature check failed for " + version);
                    return Result.Failed;
                }

                if (!Install(xll, file)) return Result.Failed;
                PendingVersion = version;
                Log.Write("update: installed " + version);
                return Result.Installed;
            }
            catch (Exception ex)
            {
                // Offline, blocked by a proxy, a read-only folder: try again on a later day.
                Log.Write("update: " + ex.GetType().Name + ": " + ex.Message);
                return Result.Failed;
            }
        }

        private static string LatestVersion()
        {
            Release release;
            using (var stream = new MemoryStream(Download(ApiUrl, 1024 * 1024)))
                release = (Release)new DataContractJsonSerializer(typeof(Release)).ReadObject(stream);
            var match = TagPattern.Match(release?.TagName ?? string.Empty);
            return match.Success ? match.Value.Substring(1) : null;
        }

        /// <summary>The signed bytes: UTF-8 "FocusCell|version|asset|" followed by the file.</summary>
        internal static bool Verify(string version, string asset, byte[] file, byte[] signature)
        {
            byte[] prefix = Encoding.UTF8.GetBytes("FocusCell|" + version + "|" + asset + "|");
            byte[] payload = new byte[prefix.Length + file.Length];
            Buffer.BlockCopy(prefix, 0, payload, 0, prefix.Length);
            Buffer.BlockCopy(file, 0, payload, prefix.Length, file.Length);

            foreach (string key in Keys)
            {
                using (var rsa = new RSACng())
                {
                    rsa.FromXmlString(key);
                    if (rsa.VerifyData(payload, signature, HashAlgorithmName.SHA256, RSASignaturePadding.Pss)) return true;
                }
            }
            return false;
        }

        /// <summary>
        /// Puts the new file in place of the running one. Windows allows replacing a loaded DLL because
        /// File.Replace renames it to the backup name first; the backup is deleted at the next start.
        /// False if another Excel is installing at the same time.
        /// </summary>
        private static bool Install(string xll, byte[] file)
        {
            using (var mutex = new Mutex(false, @"Local\FocusCellUpdate"))
            {
                if (!mutex.WaitOne(0)) return false; // another Excel is updating
                try
                {
                    string staged = xll + ".new";
                    string backup = xll + ".old";
                    File.WriteAllBytes(staged, file);
                    if (File.Exists(backup)) File.Delete(backup); // fails if another Excel still runs it: retry later
                    File.Replace(staged, xll, backup);
                    return true;
                }
                finally
                {
                    mutex.ReleaseMutex();
                }
            }
        }

        private static byte[] Download(string url, int maxBytes)
        {
            var request = (HttpWebRequest)WebRequest.Create(url);
            request.UserAgent = "FocusCell/" + CurrentVersion;
            request.Accept = url == ApiUrl ? "application/vnd.github+json" : "application/octet-stream";
            request.Timeout = TimeoutMs;
            request.ReadWriteTimeout = TimeoutMs;
            request.AutomaticDecompression = DecompressionMethods.GZip | DecompressionMethods.Deflate;

            using (var response = (HttpWebResponse)request.GetResponse())
            using (var stream = response.GetResponseStream())
            using (var buffer = new MemoryStream())
            {
                if (response.ContentLength > maxBytes) throw new InvalidDataException("download too large");
                var chunk = new byte[81920];
                int read;
                while ((read = stream.Read(chunk, 0, chunk.Length)) > 0)
                {
                    if (buffer.Length + read > maxBytes) throw new InvalidDataException("download too large");
                    buffer.Write(chunk, 0, read);
                }
                return buffer.ToArray();
            }
        }

        private static void DeleteQuietly(string path)
        {
            try { if (File.Exists(path)) File.Delete(path); }
            catch (IOException) { }
            catch (UnauthorizedAccessException) { }
        }

#if DEBUG
        /// <summary>Dev builds only: test against a local server and a test key instead of GitHub.</summary>
        private static void UseDevServer()
        {
            using (var key = Registry.CurrentUser.OpenSubKey(@"Software\FocusCell\Dev"))
            {
                if (!(key?.GetValue("UpdateServer") is string server) || !(key.GetValue("UpdateKey") is string publicKey)) return;
                ApiUrl = server + "/latest";
                DownloadBase = server + "/download/";
                Keys = new[] { publicKey };
            }
        }
#endif

        [DataContract]
        private sealed class Release
        {
            [DataMember(Name = "tag_name")] public string TagName { get; set; }
        }
    }
}
