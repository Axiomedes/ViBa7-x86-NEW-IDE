using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Documents;
using System.Windows.Media;
using System.Windows.Threading;
using ViBa7.ProjectModel.Compilation;

namespace ViBa7.IDE.Dialogs;

/// <summary>
/// Ventana de progreso de compilación que ejecuta vb7c.exe de forma asíncrona y muestra en tiempo real
/// todos los mensajes, advertencias y errores retornados por el compilador.
/// </summary>
public partial class CompileProgressDialog : Window
{
    private readonly Vb7cCompileOptions _options;
    private readonly string _projectDisplayName;
    private readonly Vb7cCompilerService _compilerService = new();
    private readonly CancellationTokenSource _cts = new();
    private readonly Stopwatch _stopwatch = new();
    private readonly DispatcherTimer _elapsedTimer;
    private readonly StringBuilder _plainLog = new();

    private bool _isRunning;
    private string? _primaryOutputFile;

    public IReadOnlyList<Vb7cCompileResult> Results { get; private set; } = Array.Empty<Vb7cCompileResult>();
    public bool AllSucceeded => Results.Count > 0 && Results.All(r => r.Success);

    public CompileProgressDialog(Vb7cCompileOptions options, string projectDisplayName)
    {
        InitializeComponent();
        _options = options ?? throw new ArgumentNullException(nameof(options));
        _projectDisplayName = string.IsNullOrWhiteSpace(projectDisplayName) ? "Proyecto1" : projectDisplayName;

        string targetLabel = options.Target switch
        {
            Vb7cTargetArchitecture.Win32 => "Windows x32 (PE32)",
            Vb7cTargetArchitecture.Win64 => "Windows x64 (PE32+)",
            _ => "Dual (x32 PE32 + x64 PE32+)"
        };

        string actionVerb = options.CheckOnly ? "Verificando" : "Compilando";
        TxtTitle.Text = $"{actionVerb} '{_projectDisplayName}' — {targetLabel}";
        TxtSubtitle.Text = options.ProjectPath;

        _elapsedTimer = new DispatcherTimer { Interval = TimeSpan.FromMilliseconds(100) };
        _elapsedTimer.Tick += (_, _) => TxtElapsed.Text = $"{_stopwatch.Elapsed:mm\\:ss\\.f}";

        Loaded += OnDialogLoaded;
    }

    private async void OnDialogLoaded(object sender, RoutedEventArgs e)
    {
        Loaded -= OnDialogLoaded;
        await RunCompilationAsync();
    }

    private async Task RunCompilationAsync()
    {
        _isRunning = true;
        _stopwatch.Restart();
        _elapsedTimer.Start();

        try
        {
            var results = await _compilerService.CompileAsync(
                _options,
                onOutput: line => Dispatcher.BeginInvoke(() => AppendConsoleLine(line)),
                onStageChanged: (stageIndex, stageCount, currentTarget) => Dispatcher.BeginInvoke(() =>
                {
                    string arch = currentTarget == Vb7cTargetArchitecture.Win32 ? "win32 (x86 / PE32)" : "win64 (x64 / PE32+)";
                    TxtProgressDetail.Text = stageCount > 1
                        ? $"Paso {stageIndex} de {stageCount}: ejecutando vb7c.exe para {arch}..."
                        : $"Ejecutando vb7c.exe para {arch}...";

                    if (stageCount > 1)
                    {
                        BuildProgressBar.IsIndeterminate = false;
                        BuildProgressBar.Value = ((stageIndex - 1) * 100.0) / stageCount;
                    }
                    else
                    {
                        BuildProgressBar.IsIndeterminate = true;
                    }

                    AppendSeparator($"=== Destino {stageIndex}/{stageCount}: {arch} ===");
                }),
                cancellationToken: _cts.Token);

            Results = results;
            FinalizeUi(results);
        }
        catch (Exception ex)
        {
            AppendConsoleLine(new Vb7cOutputLine(DateTime.Now, Vb7cMessageSeverity.Error, $"Error inesperado del orquestador: {ex.Message}", true));
            FinalizeUi(Array.Empty<Vb7cCompileResult>());
        }
        finally
        {
            _isRunning = false;
            _stopwatch.Stop();
            _elapsedTimer.Stop();
            TxtElapsed.Text = $"{_stopwatch.Elapsed:mm\\:ss\\.f}";
        }
    }

    private void FinalizeUi(IReadOnlyList<Vb7cCompileResult> results)
    {
        BuildProgressBar.IsIndeterminate = false;
        BuildProgressBar.Value = 100;
        BtnCancelBuild.IsEnabled = false;
        BtnClose.IsEnabled = true;

        bool anyCancelled = results.Any(r => r.WasCancelled);
        bool allOk = results.Count > 0 && results.All(r => r.Success);

        _primaryOutputFile = results.FirstOrDefault(r => r.Success && !string.IsNullOrWhiteSpace(r.OutputPath) && File.Exists(r.OutputPath))?.OutputPath;
        BtnOpenFolder.IsEnabled = !string.IsNullOrEmpty(_primaryOutputFile);

        if (anyCancelled)
        {
            SetStatusBadge("CANCELADO", "#B06000", "#FEF7E0");
            TxtProgressDetail.Text = "La compilación fue cancelada por el usuario.";
        }
        else if (allOk)
        {
            SetStatusBadge("EXITOSO", "#137333", "#E6F4EA");
            if (_options.CheckOnly)
            {
                TxtProgressDetail.Text = $"Verificación completada sin errores en {_stopwatch.Elapsed.TotalSeconds:F2} s.";
            }
            else
            {
                string summary = string.Join(" | ", results.Select(r =>
                    $"{(r.Target == Vb7cTargetArchitecture.Win32 ? "x32" : "x64")}: {Path.GetFileName(r.OutputPath)} ({r.OutputSizeBytes:N0} bytes)"));
                TxtProgressDetail.Text = $"Compilación completada: {summary}";
            }
        }
        else
        {
            int totalErrors = results.Sum(r => r.ErrorCount);
            int totalWarnings = results.Sum(r => r.WarningCount);
            SetStatusBadge("CON ERRORES", "#C5221F", "#FCE8E6");
            TxtProgressDetail.Text = $"La compilación finalizó con errores (Errores: {Math.Max(1, totalErrors)}, Advertencias: {totalWarnings}).";
        }
    }

    private void SetStatusBadge(string text, string fgHex, string bgHex)
    {
        var fg = (SolidColorBrush)new BrushConverter().ConvertFromString(fgHex)!;
        var bg = (SolidColorBrush)new BrushConverter().ConvertFromString(bgHex)!;
        TxtStatusBadge.Text = text;
        TxtStatusBadge.Foreground = fg;
        BadgeStatus.BorderBrush = fg;
        BadgeStatus.Background = bg;
    }

    private void AppendSeparator(string heading)
    {
        if (_plainLog.Length > 0)
        {
            _plainLog.AppendLine();
        }
        _plainLog.AppendLine(heading);

        var p = new Paragraph { Margin = new Thickness(0, 6, 0, 2) };
        p.Inlines.Add(new Run(heading)
        {
            Foreground = new SolidColorBrush(Color.FromRgb(100, 181, 246)),
            FontWeight = FontWeights.SemiBold
        });
        RtbConsole.Document.Blocks.Add(p);
        RtbConsole.ScrollToEnd();
    }

    private void AppendConsoleLine(Vb7cOutputLine line)
    {
        _plainLog.AppendLine(line.Text);

        var brush = line.Severity switch
        {
            Vb7cMessageSeverity.Command => new SolidColorBrush(Color.FromRgb(156, 220, 254)),
            Vb7cMessageSeverity.Success => new SolidColorBrush(Color.FromRgb(106, 212, 128)),
            Vb7cMessageSeverity.Warning => new SolidColorBrush(Color.FromRgb(255, 209, 102)),
            Vb7cMessageSeverity.Error => new SolidColorBrush(Color.FromRgb(244, 135, 113)),
            _ => new SolidColorBrush(Color.FromRgb(220, 220, 220))
        };

        var p = new Paragraph { Margin = new Thickness(0, 1, 0, 1) };
        p.Inlines.Add(new Run(line.Text) { Foreground = brush });
        RtbConsole.Document.Blocks.Add(p);
        RtbConsole.ScrollToEnd();
    }

    private void BtnCancelBuild_Click(object sender, RoutedEventArgs e)
    {
        if (!_isRunning) return;
        BtnCancelBuild.IsEnabled = false;
        TxtProgressDetail.Text = "Cancelando proceso vb7c.exe...";
        try { _cts.Cancel(); } catch { }
    }

    private void BtnCopyLog_Click(object sender, RoutedEventArgs e)
    {
        try
        {
            Clipboard.SetText(_plainLog.ToString());
            TxtProgressDetail.Text = "Salida del compilador copiada al portapapeles.";
        }
        catch { }
    }

    private void BtnOpenFolder_Click(object sender, RoutedEventArgs e)
    {
        if (string.IsNullOrEmpty(_primaryOutputFile) || !File.Exists(_primaryOutputFile))
            return;

        try
        {
            Process.Start(new ProcessStartInfo
            {
                FileName = "explorer.exe",
                Arguments = $"/select,\"{_primaryOutputFile}\"",
                UseShellExecute = true
            });
        }
        catch { }
    }

    private void BtnClose_Click(object sender, RoutedEventArgs e)
    {
        DialogResult = AllSucceeded;
        Close();
    }

    private void Window_Closing(object sender, CancelEventArgs e)
    {
        if (_isRunning)
        {
            e.Cancel = true;
            BtnCancelBuild_Click(sender, new RoutedEventArgs());
        }
        else
        {
            _cts.Dispose();
        }
    }
}
