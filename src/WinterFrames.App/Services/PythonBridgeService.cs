using System.Diagnostics;
using System.IO;
using System.Text;
using System.Text.Json;

namespace WinterFrames.App.Services;

public sealed class PythonBridgeService
{
    public string RepoRoot { get; }
    public string WorkerScriptPath { get; }
    public string DefaultModelDir { get; }

    private string? _cachedMlPythonExe;
    private string? _cachedExcelPythonExe;

    public PythonBridgeService()
    {
        RepoRoot = FindRepoRoot();
        WorkerScriptPath = Path.Combine(RepoRoot, "python", "worker.py");
        DefaultModelDir = Path.Combine(RepoRoot, "models", "dinov2-large-reg");
    }

    public void ClearPythonCache()
    {
        _cachedMlPythonExe = null;
        _cachedExcelPythonExe = null;
    }

    private static string FindRepoRoot()
    {
        var dir = new DirectoryInfo(AppContext.BaseDirectory);
        for (int i = 0; i < 6 && dir != null; i++)
        {
            if (File.Exists(Path.Combine(dir.FullName, "python", "worker.py")))
                return dir.FullName;
            dir = dir.Parent;
        }
        return AppContext.BaseDirectory;
    }

    private void DiscoverPythonEnvironments()
    {
        if (!string.IsNullOrWhiteSpace(_cachedMlPythonExe) && !string.IsNullOrWhiteSpace(_cachedExcelPythonExe))
            return;

        var candidates = new List<string>
        {
            Path.Combine(RepoRoot, ".venv", "Scripts", "python.exe"),
            Path.Combine(RepoRoot, "venv", "Scripts", "python.exe"),
            Path.Combine(RepoRoot, ".venv", "bin", "python"),
            "python",
            "py"
        };

        // Discover side-by-side Windows Python versions (e.g. 3.13, 3.12, 3.11) via py launcher
        foreach (var ver in new[] { "-3.13", "-3.12", "-3.11", "-3.10" })
        {
            try
            {
                var psiVer = new ProcessStartInfo
                {
                    FileName = "py",
                    Arguments = $"{ver} -c \"import sys; print(sys.executable)\"",
                    RedirectStandardOutput = true,
                    RedirectStandardError = true,
                    UseShellExecute = false,
                    CreateNoWindow = true,
                };
                using var pv = Process.Start(psiVer);
                if (pv != null && pv.WaitForExit(3000) && pv.ExitCode == 0)
                {
                    var exePath = pv.StandardOutput.ReadToEnd().Trim();
                    if (!string.IsNullOrWhiteSpace(exePath) && File.Exists(exePath))
                        candidates.Add(exePath);
                }
            }
            catch { }
        }

        // Also check common Conda / user Python locations on Windows
        var userProfile = Environment.GetFolderPath(Environment.SpecialFolder.UserProfile);
        if (!string.IsNullOrWhiteSpace(userProfile))
        {
            var condaBases = new[]
            {
                Path.Combine(userProfile, "miniconda3"),
                Path.Combine(userProfile, "anaconda3"),
                Path.Combine(userProfile, "miniforge3"),
            };
            foreach (var cb in condaBases)
            {
                var basePy = Path.Combine(cb, "python.exe");
                if (File.Exists(basePy)) candidates.Add(basePy);
                var envsDir = Path.Combine(cb, "envs");
                if (Directory.Exists(envsDir))
                {
                    foreach (var envDir in Directory.EnumerateDirectories(envsDir))
                    {
                        var envPy = Path.Combine(envDir, "python.exe");
                        if (File.Exists(envPy)) candidates.Add(envPy);
                    }
                }
            }
        }

        string? bestMl = null;
        int bestMlScore = -1;
        string? bestExcel = null;
        int bestExcelScore = -1;

        const string probeScript =
            "import importlib.util as u\n" +
            "has_pil = bool(u.find_spec('PIL'))\n" +
            "has_np = bool(u.find_spec('numpy'))\n" +
            "has_st = bool(u.find_spec('safetensors'))\n" +
            "has_ox = bool(u.find_spec('openpyxl'))\n" +
            "has_com = bool(u.find_spec('win32com'))\n" +
            "has_torch = bool(u.find_spec('torch'))\n" +
            "cuda = 0\n" +
            "if has_torch:\n" +
            " try:\n" +
            "  import torch\n" +
            "  cuda = 100 if torch.cuda.is_available() else 0\n" +
            " except Exception:\n" +
            "  pass\n" +
            "ml = 1 + (10 if (has_np and has_pil) else 0) + (10 if has_st else 0) + (20 if has_torch else 0) + cuda\n" +
            "ex = 1 + (20 if has_pil else 0) + (40 if has_com else 0) + (30 if has_ox else 0) + (5 if has_np else 0)\n" +
            "print(f'SCORES:{ml},{ex}')";

        foreach (var cand in candidates.Distinct(StringComparer.OrdinalIgnoreCase))
        {
            if (Path.IsPathRooted(cand) && !File.Exists(cand))
                continue;

            try
            {
                var psi = new ProcessStartInfo
                {
                    FileName = cand,
                    Arguments = $"-c \"{probeScript.Replace("\"", "\\\"")}\"",
                    RedirectStandardOutput = true,
                    RedirectStandardError = true,
                    UseShellExecute = false,
                    CreateNoWindow = true,
                };
                using var p = Process.Start(psi);
                if (p != null && p.WaitForExit(6000))
                {
                    var stdout = p.StandardOutput.ReadToEnd();
                    var idx = stdout.IndexOf("SCORES:", StringComparison.Ordinal);
                    if (idx >= 0)
                    {
                        var pairStr = stdout[(idx + 7)..].Trim().Split('\r', '\n', ' ')[0];
                        var parts = pairStr.Split(',');
                        if (parts.Length == 2
                            && int.TryParse(parts[0], out int mlScore)
                            && int.TryParse(parts[1], out int exScore))
                        {
                            if (mlScore > bestMlScore)
                            {
                                bestMlScore = mlScore;
                                bestMl = cand;
                            }
                            if (exScore > bestExcelScore)
                            {
                                bestExcelScore = exScore;
                                bestExcel = cand;
                            }
                            if (bestMlScore >= 141 && bestExcelScore >= 91)
                                break;
                        }
                    }
                }
            }
            catch
            {
                // try next
            }
        }

        _cachedMlPythonExe = bestMl;
        _cachedExcelPythonExe = bestExcel ?? bestMl;
    }

    public string? FindPythonExecutable()
    {
        DiscoverPythonEnvironments();
        return _cachedMlPythonExe;
    }

    public string? FindExcelPythonExecutable()
    {
        DiscoverPythonEnvironments();
        return _cachedExcelPythonExe ?? _cachedMlPythonExe;
    }

    public Task<string?> FindPythonExecutableAsync() => Task.Run(FindPythonExecutable);

    public Task<JsonElement> RunCommandAsync(
        string command,
        object? requestPayload,
        Action<int, string>? onProgress = null,
        Action<string, string>? onLog = null,
        string? extraArgs = null,
        CancellationToken ct = default)
    {
        // Always execute process startup & stream reading on a thread-pool thread so the WPF UI NEVER freezes!
        return Task.Run(async () =>
        {
            var isExcelCmd = string.Equals(command, "scan", StringComparison.OrdinalIgnoreCase)
                             || string.Equals(command, "generate", StringComparison.OrdinalIgnoreCase);
            var pythonExe = (isExcelCmd ? FindExcelPythonExecutable() : FindPythonExecutable())
                ?? throw new InvalidOperationException("Python was not found. Please install Python 3.10+ or run setup_python.bat.");

            if (!File.Exists(WorkerScriptPath))
                throw new FileNotFoundException($"Python worker script not found at: {WorkerScriptPath}");

            string? tempReqFile = null;
            try
            {
                var sbArgs = new StringBuilder();
                sbArgs.Append($"-u \"{WorkerScriptPath}\" {command}");

                if (requestPayload != null)
                {
                    tempReqFile = Path.Combine(Path.GetTempPath(), $"wf_req_{Guid.NewGuid():N}.json");
                    var json = JsonSerializer.Serialize(requestPayload, new JsonSerializerOptions
                    {
                        WriteIndented = false,
                    });
                    await File.WriteAllTextAsync(tempReqFile, json, new UTF8Encoding(false), ct).ConfigureAwait(false);
                    sbArgs.Append($" --request \"{tempReqFile}\"");
                }

                if (!string.IsNullOrWhiteSpace(extraArgs))
                    sbArgs.Append($" {extraArgs}");

                var psi = new ProcessStartInfo
                {
                    FileName = pythonExe,
                    Arguments = sbArgs.ToString(),
                    WorkingDirectory = Path.GetDirectoryName(WorkerScriptPath) ?? RepoRoot,
                    RedirectStandardOutput = true,
                    RedirectStandardError = true,
                    StandardOutputEncoding = Encoding.UTF8,
                    StandardErrorEncoding = Encoding.UTF8,
                    UseShellExecute = false,
                    CreateNoWindow = true,
                };
                psi.Environment["PYTHONUTF8"] = "1";
                psi.Environment["PYTHONIOENCODING"] = "utf-8";

                using var proc = new Process { StartInfo = psi };
                proc.Start();

                using var reg = ct.Register(() =>
                {
                    try { if (!proc.HasExited) proc.Kill(entireProcessTree: true); } catch { }
                });

                JsonElement? resultData = null;
                string? errorMessage = null;
                var stderrLines = new List<string>();

                var stderrTask = Task.Run(async () =>
                {
                    string? errLine;
                    while ((errLine = await proc.StandardError.ReadLineAsync(ct).ConfigureAwait(false)) != null)
                    {
                        if (!string.IsNullOrWhiteSpace(errLine))
                            stderrLines.Add(errLine);
                    }
                }, ct);

                string? line;
                while ((line = await proc.StandardOutput.ReadLineAsync(ct).ConfigureAwait(false)) != null)
                {
                    if (string.IsNullOrWhiteSpace(line)) continue;

                    if (!line.TrimStart().StartsWith("{"))
                    {
                        onLog?.Invoke("info", line);
                        continue;
                    }

                    try
                    {
                        using var doc = JsonDocument.Parse(line);
                        var root = doc.RootElement;
                        var type = root.TryGetProperty("type", out var tProp) ? tProp.GetString() : "";

                        if (type == "progress")
                        {
                            int pct = root.TryGetProperty("percent", out var pProp) ? pProp.GetInt32() : 0;
                            string msg = root.TryGetProperty("message", out var mProp) ? (mProp.GetString() ?? "") : "";
                            onProgress?.Invoke(pct, msg);
                        }
                        else if (type == "log")
                        {
                            string lvl = root.TryGetProperty("level", out var lProp) ? (lProp.GetString() ?? "info") : "info";
                            string msg = root.TryGetProperty("message", out var mProp) ? (mProp.GetString() ?? "") : "";
                            onLog?.Invoke(lvl, msg);
                        }
                        else if (type == "result" && root.TryGetProperty("data", out var dProp))
                        {
                            resultData = dProp.Clone();
                        }
                        else if (type == "error")
                        {
                            errorMessage = root.TryGetProperty("message", out var eProp) ? eProp.GetString() : "Unknown Python error";
                            if (root.TryGetProperty("traceback", out var tbProp))
                                onLog?.Invoke("error", tbProp.GetString() ?? "");
                        }
                    }
                    catch
                    {
                        onLog?.Invoke("info", line);
                    }
                }

                await stderrTask.ConfigureAwait(false);
                await proc.WaitForExitAsync(ct).ConfigureAwait(false);

                if (errorMessage != null)
                    throw new InvalidOperationException(errorMessage);

                if (proc.ExitCode != 0)
                {
                    var err = stderrLines.Count > 0 ? string.Join("\n", stderrLines.TakeLast(10)) : $"Exit code {proc.ExitCode}";
                    throw new InvalidOperationException($"Python worker failed: {err}");
                }

                if (resultData is null)
                    throw new InvalidOperationException("Python worker did not return a result payload.");

                return resultData.Value;
            }
            finally
            {
                if (tempReqFile != null && File.Exists(tempReqFile))
                {
                    try { File.Delete(tempReqFile); } catch { }
                }
            }
        }, ct);
    }
}
