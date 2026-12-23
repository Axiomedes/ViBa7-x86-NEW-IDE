using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading;
using System.Threading.Tasks;

namespace ViBa7.ProjectModel.Compilation;

/// <summary>
/// Arquitectura de destino soportada por el compilador nativo ViBa7 (vb7c.exe).
/// </summary>
public enum Vb7cTargetArchitecture
{
    Win32,
    Win64,
    Both
}

/// <summary>
/// Tipo de binario PE emitido por vb7c.exe.
/// </summary>
public enum Vb7cOutputMode
{
    Gui,
    Console,
    Dll,
    Ocx
}

/// <summary>
/// Nivel de optimización soportado por vb7c.exe.
/// </summary>
public enum Vb7cOptimizationLevel
{
    None,
    Speed,
    Size
}

/// <summary>
/// Nivel de severidad de una línea de salida emitida por vb7c.exe.
/// </summary>
public enum Vb7cMessageSeverity
{
    Command,
    Info,
    Success,
    Warning,
    Error
}

/// <summary>
/// Línea individual de diagnóstico o progreso recibida en tiempo real desde vb7c.exe.
/// </summary>
public sealed record Vb7cOutputLine(
    DateTime Timestamp,
    Vb7cMessageSeverity Severity,
    string Text,
    bool IsStdErr = false);

/// <summary>
/// Opciones de invocación para el compilador ViBa7 (vb7c.exe).
/// </summary>
public sealed record Vb7cCompileOptions
{
    public required string ProjectPath { get; init; }
    public string? OutputPath { get; init; }
    public Vb7cTargetArchitecture Target { get; init; } = Vb7cTargetArchitecture.Win64;
    public Vb7cOutputMode Mode { get; init; } = Vb7cOutputMode.Gui;
    public Vb7cOptimizationLevel Optimization { get; init; } = Vb7cOptimizationLevel.None;
    public bool DebugSymbols { get; init; }
    public bool Verbose { get; init; } = true;
    public bool CheckOnly { get; init; }
    public bool EmitIr { get; init; }
    public bool EmitLlvm { get; init; }
    public IReadOnlyList<string> Defines { get; init; } = Array.Empty<string>();
    public string? CompilerExecutablePath { get; init; }
}

/// <summary>
/// Resultado de una ejecución individual (win32 o win64) de vb7c.exe.
/// </summary>
public sealed record Vb7cCompileResult(
    bool Success,
    int ExitCode,
    Vb7cTargetArchitecture Target,
    string OutputPath,
    long OutputSizeBytes,
    TimeSpan Duration,
    string CommandLine,
    IReadOnlyList<Vb7cOutputLine> Lines,
    bool WasCancelled = false,
    Exception? Error = null)
{
    public int ErrorCount => Lines.Count(l => l.Severity == Vb7cMessageSeverity.Error);
    public int WarningCount => Lines.Count(l => l.Severity == Vb7cMessageSeverity.Warning);
}

/// <summary>
/// Orquestador del compilador nativo dual-target ViBa7 (vb7c.exe) para compilación Win32 (PE32) y Win64 (PE32+).
/// </summary>
public sealed class Vb7cCompilerService
{
    /// <summary>
    /// Resuelve la ubicación de vb7c.exe distribuido junto al IDE (carpeta Tools\vb7c.exe).
    /// </summary>
    public static string? ResolveCompilerPath(string? explicitPath = null)
    {
        if (!string.IsNullOrWhiteSpace(explicitPath) && File.Exists(explicitPath))
        {
            return Path.GetFullPath(explicitPath);
        }

        string baseDir = AppContext.BaseDirectory;
        var candidates = new List<string>
        {
            Path.Combine(baseDir, "Tools", "vb7c.exe"),
            Path.Combine(baseDir, "vb7c.exe")
        };

        // Fallback para entornos de desarrollo / pruebas unitarias (búsqueda ascendente hasta la raíz del repo)
        string? probe = baseDir.TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar);
        for (int i = 0; i < 8 && !string.IsNullOrEmpty(probe); i++)
        {
            candidates.Add(Path.Combine(probe, "src", "ViBa7.IDE", "Tools", "vb7c.exe"));
            candidates.Add(Path.Combine(probe, "Tools", "vb7c.exe"));
            probe = Directory.GetParent(probe)?.FullName;
        }

        foreach (string candidate in candidates)
        {
            if (File.Exists(candidate))
            {
                return Path.GetFullPath(candidate);
            }
        }

        return null;
    }

    /// <summary>
    /// Convierte el tipo de proyecto VB6 (.vbp Type=...) al modo de salida por defecto de vb7c.exe.
    /// </summary>
    public static Vb7cOutputMode InferOutputMode(string? vbpProjectType)
    {
        if (string.IsNullOrWhiteSpace(vbpProjectType))
            return Vb7cOutputMode.Gui;

        return vbpProjectType.Trim().ToUpperInvariant() switch
        {
            "OLEDLL" or "DLL" => Vb7cOutputMode.Dll,
            "CONTROL" or "OCX" => Vb7cOutputMode.Ocx,
            "CONSOLE" => Vb7cOutputMode.Console,
            _ => Vb7cOutputMode.Gui
        };
    }

    /// <summary>
    /// Devuelve la extensión de archivo apropiada para el modo de salida elegido.
    /// </summary>
    public static string GetExpectedExtension(Vb7cOutputMode mode) => mode switch
    {
        Vb7cOutputMode.Dll => ".dll",
        Vb7cOutputMode.Ocx => ".ocx",
        _ => ".exe"
    };

    /// <summary>
    /// Calcula la ruta de salida específica por arquitectura cuando el usuario selecciona compilar x32 y x64 a la vez.
    /// </summary>
    public static string ResolveTargetOutputPath(string baseOutputPath, Vb7cTargetArchitecture singleTarget, bool appendArchSuffix)
    {
        if (!appendArchSuffix)
            return baseOutputPath;

        string dir = Path.GetDirectoryName(baseOutputPath) ?? string.Empty;
        string nameNoExt = Path.GetFileNameWithoutExtension(baseOutputPath);
        string ext = Path.GetExtension(baseOutputPath);
        string suffix = singleTarget == Vb7cTargetArchitecture.Win32 ? "_x86" : "_x64";

        // Evitar duplicar sufijo si ya lo incluye
        if (nameNoExt.EndsWith("_x86", StringComparison.OrdinalIgnoreCase) ||
            nameNoExt.EndsWith("_x64", StringComparison.OrdinalIgnoreCase))
        {
            nameNoExt = nameNoExt[..^4];
        }

        return Path.Combine(dir, $"{nameNoExt}{suffix}{ext}");
    }

    /// <summary>
    /// Construye la lista exacta de argumentos CLI para vb7c.exe.
    /// </summary>
    public static IReadOnlyList<string> BuildArguments(Vb7cCompileOptions options, Vb7cTargetArchitecture concreteTarget, string? concreteOutputPath)
    {
        var args = new List<string>
        {
            options.CheckOnly ? "check" : "build",
            "--project",
            options.ProjectPath,
            "--target",
            concreteTarget == Vb7cTargetArchitecture.Win32 ? "win32" : "win64",
            "--mode",
            options.Mode switch
            {
                Vb7cOutputMode.Console => "console",
                Vb7cOutputMode.Dll => "dll",
                Vb7cOutputMode.Ocx => "ocx",
                _ => "gui"
            },
            "--optimize",
            options.Optimization switch
            {
                Vb7cOptimizationLevel.Speed => "speed",
                Vb7cOptimizationLevel.Size => "size",
                _ => "none"
            }
        };

        if (!options.CheckOnly && !string.IsNullOrWhiteSpace(concreteOutputPath))
        {
            args.Add("--out");
            args.Add(concreteOutputPath);
        }

        if (options.DebugSymbols)
        {
            args.Add("--debug");
        }

        if (options.Verbose)
        {
            args.Add("--verbose");
        }

        if (options.EmitIr)
        {
            args.Add("--emit-ir");
        }

        if (options.EmitLlvm)
        {
            args.Add("--emit-llvm");
        }

        if (options.Defines != null)
        {
            foreach (string def in options.Defines)
            {
                string trimmed = def?.Trim() ?? string.Empty;
                if (!string.IsNullOrEmpty(trimmed))
                {
                    args.Add("--define");
                    args.Add(trimmed);
                }
            }
        }

        return args;
    }

    /// <summary>
    /// Consulta la versión y targets soportados de vb7c.exe.
    /// </summary>
    public async Task<string?> GetCompilerVersionAsync(string? explicitCompilerPath = null, CancellationToken cancellationToken = default)
    {
        string? exePath = ResolveCompilerPath(explicitCompilerPath);
        if (string.IsNullOrEmpty(exePath))
            return null;

        try
        {
            using var proc = new Process
            {
                StartInfo = new ProcessStartInfo
                {
                    FileName = exePath,
                    Arguments = "version",
                    UseShellExecute = false,
                    CreateNoWindow = true,
                    RedirectStandardOutput = true,
                    RedirectStandardError = true,
                    StandardOutputEncoding = Encoding.UTF8,
                    StandardErrorEncoding = Encoding.UTF8
                }
            };

            if (!proc.Start())
                return null;

            string stdout = await proc.StandardOutput.ReadToEndAsync(cancellationToken).ConfigureAwait(false);
            await proc.WaitForExitAsync(cancellationToken).ConfigureAwait(false);
            string firstLine = stdout.Split(new[] { '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries).FirstOrDefault() ?? string.Empty;
            return string.IsNullOrWhiteSpace(firstLine) ? null : firstLine.Trim();
        }
        catch
        {
            return null;
        }
    }

    /// <summary>
    /// Ejecuta la compilación para una o ambas arquitecturas (Win32 / Win64), transmitiendo cada línea
    /// de salida del compilador en tiempo real.
    /// </summary>
    public async Task<IReadOnlyList<Vb7cCompileResult>> CompileAsync(
        Vb7cCompileOptions options,
        Action<Vb7cOutputLine>? onOutput = null,
        Action<int, int, Vb7cTargetArchitecture>? onStageChanged = null,
        CancellationToken cancellationToken = default)
    {
        if (options == null) throw new ArgumentNullException(nameof(options));

        var targets = options.Target == Vb7cTargetArchitecture.Both
            ? new[] { Vb7cTargetArchitecture.Win32, Vb7cTargetArchitecture.Win64 }
            : new[] { options.Target };

        bool appendSuffix = options.Target == Vb7cTargetArchitecture.Both;
        var results = new List<Vb7cCompileResult>(targets.Length);

        for (int i = 0; i < targets.Length; i++)
        {
            var currentTarget = targets[i];
            onStageChanged?.Invoke(i + 1, targets.Length, currentTarget);

            string concreteOut = string.IsNullOrWhiteSpace(options.OutputPath)
                ? string.Empty
                : ResolveTargetOutputPath(options.OutputPath, currentTarget, appendSuffix);

            var singleResult = await RunSingleTargetAsync(options, currentTarget, concreteOut, onOutput, cancellationToken).ConfigureAwait(false);
            results.Add(singleResult);

            if (singleResult.WasCancelled)
                break;
        }

        return results;
    }

    private static async Task<Vb7cCompileResult> RunSingleTargetAsync(
        Vb7cCompileOptions options,
        Vb7cTargetArchitecture concreteTarget,
        string concreteOutputPath,
        Action<Vb7cOutputLine>? onOutput,
        CancellationToken cancellationToken)
    {
        var sw = Stopwatch.StartNew();
        var lines = new List<Vb7cOutputLine>();
        var sync = new object();

        void Emit(Vb7cMessageSeverity severity, string text, bool isStdErr = false)
        {
            var line = new Vb7cOutputLine(DateTime.Now, severity, text, isStdErr);
            lock (sync)
            {
                lines.Add(line);
            }
            onOutput?.Invoke(line);
        }

        string? compilerPath = ResolveCompilerPath(options.CompilerExecutablePath);
        if (string.IsNullOrEmpty(compilerPath))
        {
            Emit(Vb7cMessageSeverity.Error, "No se encontró el compilador 'vb7c.exe' en la carpeta Tools del IDE.", isStdErr: true);
            return new Vb7cCompileResult(
                Success: false,
                ExitCode: -1,
                Target: concreteTarget,
                OutputPath: concreteOutputPath,
                OutputSizeBytes: 0,
                Duration: sw.Elapsed,
                CommandLine: string.Empty,
                Lines: lines);
        }

        if (string.IsNullOrWhiteSpace(options.ProjectPath) || !File.Exists(options.ProjectPath))
        {
            Emit(Vb7cMessageSeverity.Error, $"El archivo de proyecto no existe en disco: '{options.ProjectPath}'. Guarde el proyecto antes de compilar.", isStdErr: true);
            return new Vb7cCompileResult(
                Success: false,
                ExitCode: -2,
                Target: concreteTarget,
                OutputPath: concreteOutputPath,
                OutputSizeBytes: 0,
                Duration: sw.Elapsed,
                CommandLine: string.Empty,
                Lines: lines);
        }

        if (!options.CheckOnly && !string.IsNullOrWhiteSpace(concreteOutputPath))
        {
            string? outDir = Path.GetDirectoryName(concreteOutputPath);
            if (!string.IsNullOrEmpty(outDir) && !Directory.Exists(outDir))
            {
                Directory.CreateDirectory(outDir);
            }
        }

        var args = BuildArguments(options, concreteTarget, concreteOutputPath);
        string displayCmd = $"vb7c.exe {string.Join(" ", args.Select(FormatArgForDisplay))}";
        Emit(Vb7cMessageSeverity.Command, $"> {displayCmd}");

        var psi = new ProcessStartInfo
        {
            FileName = compilerPath,
            WorkingDirectory = Path.GetDirectoryName(options.ProjectPath) ?? Environment.CurrentDirectory,
            UseShellExecute = false,
            CreateNoWindow = true,
            RedirectStandardOutput = true,
            RedirectStandardError = true,
            StandardOutputEncoding = Encoding.UTF8,
            StandardErrorEncoding = Encoding.UTF8
        };

        foreach (string a in args)
        {
            psi.ArgumentList.Add(a);
        }

        using var proc = new Process { StartInfo = psi, EnableRaisingEvents = true };
        var stdoutTcs = new TaskCompletionSource<bool>(TaskCreationOptions.RunContinuationsAsynchronously);
        var stderrTcs = new TaskCompletionSource<bool>(TaskCreationOptions.RunContinuationsAsynchronously);

        proc.OutputDataReceived += (_, e) =>
        {
            if (e.Data == null)
            {
                stdoutTcs.TrySetResult(true);
                return;
            }
            Emit(ClassifyLine(e.Data, isStdErr: false), e.Data, isStdErr: false);
        };

        proc.ErrorDataReceived += (_, e) =>
        {
            if (e.Data == null)
            {
                stderrTcs.TrySetResult(true);
                return;
            }
            Emit(ClassifyLine(e.Data, isStdErr: true), e.Data, isStdErr: true);
        };

        try
        {
            if (!proc.Start())
            {
                Emit(Vb7cMessageSeverity.Error, "No se pudo iniciar el proceso vb7c.exe.", isStdErr: true);
                return new Vb7cCompileResult(false, -1, concreteTarget, concreteOutputPath, 0, sw.Elapsed, displayCmd, lines);
            }

            proc.BeginOutputReadLine();
            proc.BeginErrorReadLine();

            using var reg = cancellationToken.Register(() =>
            {
                try
                {
                    if (!proc.HasExited)
                    {
                        proc.Kill(entireProcessTree: true);
                    }
                }
                catch { }
            });

            await proc.WaitForExitAsync(cancellationToken).ConfigureAwait(false);
            await Task.WhenAll(stdoutTcs.Task, stderrTcs.Task).ConfigureAwait(false);

            sw.Stop();
            int exitCode = proc.ExitCode;
            long sizeBytes = 0;
            if (!options.CheckOnly && !string.IsNullOrWhiteSpace(concreteOutputPath) && File.Exists(concreteOutputPath))
            {
                sizeBytes = new FileInfo(concreteOutputPath).Length;
            }

            bool ok = exitCode == 0 && (options.CheckOnly || string.IsNullOrWhiteSpace(concreteOutputPath) || File.Exists(concreteOutputPath));
            return new Vb7cCompileResult(ok, exitCode, concreteTarget, concreteOutputPath, sizeBytes, sw.Elapsed, displayCmd, lines);
        }
        catch (OperationCanceledException)
        {
            sw.Stop();
            Emit(Vb7cMessageSeverity.Warning, "Compilación cancelada por el usuario.");
            return new Vb7cCompileResult(false, -3, concreteTarget, concreteOutputPath, 0, sw.Elapsed, displayCmd, lines, WasCancelled: true);
        }
        catch (Exception ex)
        {
            sw.Stop();
            Emit(Vb7cMessageSeverity.Error, $"Excepción al ejecutar vb7c.exe: {ex.Message}", isStdErr: true);
            return new Vb7cCompileResult(false, -1, concreteTarget, concreteOutputPath, 0, sw.Elapsed, displayCmd, lines, Error: ex);
        }
    }

    public static Vb7cMessageSeverity ClassifyLine(string text, bool isStdErr)
    {
        if (string.IsNullOrWhiteSpace(text))
            return Vb7cMessageSeverity.Info;

        string t = text.Trim();
        if (t.StartsWith("[SUCCESS]", StringComparison.OrdinalIgnoreCase) ||
            t.Contains("successfully compiled", StringComparison.OrdinalIgnoreCase) ||
            t.Contains("Check passed", StringComparison.OrdinalIgnoreCase))
        {
            return Vb7cMessageSeverity.Success;
        }

        if (t.StartsWith("[WARN", StringComparison.OrdinalIgnoreCase) ||
            t.StartsWith("warning:", StringComparison.OrdinalIgnoreCase) ||
            t.Contains(" warning:", StringComparison.OrdinalIgnoreCase))
        {
            return Vb7cMessageSeverity.Warning;
        }

        if (isStdErr ||
            t.StartsWith("[VB7C_", StringComparison.OrdinalIgnoreCase) ||
            t.StartsWith("[ERROR", StringComparison.OrdinalIgnoreCase) ||
            t.StartsWith("error:", StringComparison.OrdinalIgnoreCase) ||
            t.Contains(" error:", StringComparison.OrdinalIgnoreCase) ||
            t.Contains("failed", StringComparison.OrdinalIgnoreCase))
        {
            return Vb7cMessageSeverity.Error;
        }

        return Vb7cMessageSeverity.Info;
    }

    private static string FormatArgForDisplay(string arg)
    {
        if (string.IsNullOrEmpty(arg)) return "\"\"";
        return arg.Contains(' ') ? $"\"{arg}\"" : arg;
    }
}
