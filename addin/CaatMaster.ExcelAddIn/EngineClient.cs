using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Text;
using System.Threading;
using System.Threading.Tasks;

namespace CaatMaster.ExcelAddIn
{
    public class EngineException : Exception
    {
        public int Code { get; }
        public EngineException(string message, int code = 0) : base(message) { Code = code; }
    }

    /// <summary>
    /// Starts the CaatMaster engine as a child process and talks JSON-RPC 2.0
    /// to it, one JSON object per line over stdin/stdout. No network ports, so
    /// no firewall prompts. stderr goes to engine.log.
    ///
    /// Engine command, in order of preference:
    ///   1. CAATMASTER_ENGINE_CMD environment variable (developer override),
    ///      e.g. "C:\Python312\python.exe -m caatmaster_engine_host", with
    ///      CAATMASTER_ENGINE_CWD as the working folder;
    ///   2. engine\caatmaster-engine.exe next to the .xll (installed builds).
    /// </summary>
    public sealed class EngineClient : IDisposable
    {
        private static readonly UTF8Encoding Utf8NoBom = new UTF8Encoding(false);
        private readonly object _startGate = new object();
        private readonly object _writeGate = new object();
        private readonly ConcurrentDictionary<long, TaskCompletionSource<object>> _pending =
            new ConcurrentDictionary<long, TaskCompletionSource<object>>();
        private Process _process;
        private Stream _stdin;
        private long _nextId;
        private TaskCompletionSource<Dictionary<string, object>> _ready;

        public Dictionary<string, object> ReadyInfo { get; private set; }
        public bool IsRunning => _process != null && !_process.HasExited;

        public TimeSpan StartupTimeout { get; set; } = TimeSpan.FromSeconds(90);
        public TimeSpan CallTimeout { get; set; } = TimeSpan.FromMinutes(30);

        public void EnsureStarted()
        {
            lock (_startGate)
            {
                if (IsRunning) return;
                Start();
            }
        }

        private void Start()
        {
            var psi = BuildStartInfo();
            Log.Info($"Starting engine: {psi.FileName} {psi.Arguments} (cwd {psi.WorkingDirectory})");
            _ready = new TaskCompletionSource<Dictionary<string, object>>(TaskCreationOptions.RunContinuationsAsynchronously);
            var p = new Process { StartInfo = psi, EnableRaisingEvents = true };
            p.ErrorDataReceived += (s, e) => { if (e.Data != null) Log.Engine(e.Data); };
            p.Exited += (s, e) => FailAll(new EngineException("The CaatMaster engine stopped unexpectedly. See engine.log."));
            if (!p.Start()) throw new EngineException("Could not start the CaatMaster engine.");
            p.BeginErrorReadLine();
            _process = p;
            _stdin = p.StandardInput.BaseStream;

            var reader = new Thread(() => ReadLoop(p)) { IsBackground = true, Name = "CaatMaster engine reader" };
            reader.Start();

            if (!_ready.Task.Wait(StartupTimeout))
            {
                Stop();
                throw new EngineException("The CaatMaster engine did not start in time. See engine.log.");
            }
            ReadyInfo = _ready.Task.Result;
            Log.Info("Engine ready: " + Json.Serialize(ReadyInfo));
        }

        private static ProcessStartInfo BuildStartInfo()
        {
            var psi = new ProcessStartInfo
            {
                UseShellExecute = false,
                CreateNoWindow = true,
                RedirectStandardInput = true,
                RedirectStandardOutput = true,
                RedirectStandardError = true,
                StandardOutputEncoding = Encoding.UTF8,
                StandardErrorEncoding = Encoding.UTF8,
            };
            psi.EnvironmentVariables["PYTHONIOENCODING"] = "utf-8";
            psi.EnvironmentVariables["PYTHONUTF8"] = "1";

            var cmd = Environment.GetEnvironmentVariable("CAATMASTER_ENGINE_CMD");
            if (!string.IsNullOrWhiteSpace(cmd))
            {
                SplitCommand(cmd.Trim(), out var file, out var args);
                psi.FileName = file;
                psi.Arguments = args;
                psi.WorkingDirectory = Environment.GetEnvironmentVariable("CAATMASTER_ENGINE_CWD") ?? Environment.CurrentDirectory;
                return psi;
            }

            var xllDir = Path.GetDirectoryName(AddInPaths.XllPath) ?? ".";
            var exe = Path.Combine(xllDir, "engine", "caatmaster-engine.exe");
            if (!File.Exists(exe))
                throw new EngineException($"CaatMaster engine not found at {exe}. Reinstall CaatMaster, or set CAATMASTER_ENGINE_CMD for development.");
            psi.FileName = exe;
            psi.Arguments = "";
            psi.WorkingDirectory = Path.GetDirectoryName(exe);
            return psi;
        }

        internal static void SplitCommand(string cmd, out string file, out string args)
        {
            if (cmd.StartsWith("\""))
            {
                var end = cmd.IndexOf('"', 1);
                file = cmd.Substring(1, end - 1);
                args = cmd.Substring(end + 1).Trim();
            }
            else
            {
                var space = cmd.IndexOf(' ');
                file = space < 0 ? cmd : cmd.Substring(0, space);
                args = space < 0 ? "" : cmd.Substring(space + 1).Trim();
            }
        }

        private void ReadLoop(Process p)
        {
            try
            {
                string line;
                while ((line = p.StandardOutput.ReadLine()) != null)
                {
                    if (line.Length == 0) continue;
                    Dictionary<string, object> msg;
                    try { msg = Json.Obj(Json.Parse(line)); }
                    catch (Exception ex) { Log.Error("Bad message from engine: " + line, ex); continue; }
                    if (msg == null) continue;

                    if (Json.Get(msg, "method") is string method && method == "ready")
                    {
                        _ready?.TrySetResult(Json.Obj(Json.Get(msg, "params")) ?? new Dictionary<string, object>());
                        continue;
                    }
                    var idObj = Json.Get(msg, "id");
                    if (idObj == null)
                    {
                        // An error the engine could not tie to a request (e.g. unparseable input).
                        Log.Error("Engine message without id: " + line);
                        continue;
                    }
                    var id = Convert.ToInt64(idObj);
                    if (!_pending.TryRemove(id, out var tcs)) continue;

                    if (Json.Obj(Json.Get(msg, "error")) is Dictionary<string, object> err)
                        tcs.TrySetException(new EngineException(Json.Str(err, "message", "Engine error"), Json.Int(err, "code")));
                    else
                        tcs.TrySetResult(Json.Get(msg, "result"));
                }
            }
            catch (Exception ex)
            {
                Log.Error("Engine reader stopped", ex);
            }
            FailAll(new EngineException("The CaatMaster engine stopped. See engine.log."));
        }

        private void FailAll(Exception ex)
        {
            _ready?.TrySetException(ex);
            foreach (var key in _pending.Keys)
            {
                if (_pending.TryRemove(key, out var tcs)) tcs.TrySetException(ex);
            }
        }

        /// <summary>Call a method; result is the parsed JSON "result" value.</summary>
        public Task<object> CallAsync(string method, Dictionary<string, object> parameters = null)
        {
            EnsureStarted();
            var id = Interlocked.Increment(ref _nextId);
            var tcs = new TaskCompletionSource<object>(TaskCreationOptions.RunContinuationsAsynchronously);
            _pending[id] = tcs;

            var request = new Dictionary<string, object>
            {
                ["jsonrpc"] = "2.0",
                ["id"] = id,
                ["method"] = method,
                ["params"] = parameters ?? new Dictionary<string, object>(),
            };
            var bytes = Utf8NoBom.GetBytes(Json.Serialize(request) + "\n");
            lock (_writeGate)
            {
                _stdin.Write(bytes, 0, bytes.Length);
                _stdin.Flush();
            }

            var timeout = CallTimeout;
            Task.Delay(timeout).ContinueWith(_ =>
            {
                if (_pending.TryRemove(id, out var late))
                    late.TrySetException(new EngineException($"'{method}' did not finish within {timeout.TotalMinutes:0} minutes."));
            });
            return tcs.Task;
        }

        public async Task<Dictionary<string, object>> CallObjectAsync(string method, Dictionary<string, object> parameters = null) =>
            Json.Obj(await CallAsync(method, parameters).ConfigureAwait(false));

        public void Stop()
        {
            try
            {
                if (IsRunning)
                {
                    try
                    {
                        var bytes = Utf8NoBom.GetBytes("{\"jsonrpc\":\"2.0\",\"id\":0,\"method\":\"shutdown\"}\n");
                        _stdin.Write(bytes, 0, bytes.Length);
                        _stdin.Flush();
                    }
                    catch { /* already gone */ }
                    if (!_process.WaitForExit(3000)) _process.Kill();
                }
            }
            catch (Exception ex)
            {
                Log.Error("Stopping engine", ex);
            }
            _process = null;
        }

        public void Dispose() => Stop();
    }
}
