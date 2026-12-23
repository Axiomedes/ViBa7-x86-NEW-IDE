using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using Microsoft.Win32;
using ViBa7.ProjectModel.Compilation;
using ViBa7.ProjectModel.Vbp;

namespace ViBa7.IDE.Dialogs;

/// <summary>
/// Ventana de opciones de compilación para el compilador nativo dual-target ViBa7 (vb7c.exe: x32 PE32 / x64 PE32+).
/// </summary>
public partial class MakeProjectExeDialog : Window
{
    private readonly VB6Project _project;
    private readonly Vb7cCompilerService _compilerService = new();
    private bool _isInitializing = true;

    /// <summary>
    /// Resultados detallados devueltos por vb7c.exe (1 elemento para x32 o x64, 2 elementos para compilación dual).
    /// </summary>
    public IReadOnlyList<Vb7cCompileResult> Vb7cResults { get; private set; } = Array.Empty<Vb7cCompileResult>();

    /// <summary>
    /// Compatibilidad con código llamador existente.
    /// </summary>
    public CompileResult? CompileResult { get; private set; }

    public MakeProjectExeDialog(
        VB6Project project,
        Vb7cTargetArchitecture? initialTarget = null,
        bool checkOnly = false)
    {
        InitializeComponent();
        _project = project ?? throw new ArgumentNullException(nameof(project));

        string projName = !string.IsNullOrWhiteSpace(_project.Name) ? _project.Name : "Proyecto1";
        TxtHeaderProject.Text = $"Compilar '{projName}' con ViBa7 (vb7c)";

        // Inferir modo de salida según Type= del .vbp
        var inferredMode = Vb7cCompilerService.InferOutputMode(_project.ProjectType);
        CmbOutputMode.SelectedIndex = inferredMode switch
        {
            Vb7cOutputMode.Console => 1,
            Vb7cOutputMode.Dll => 2,
            Vb7cOutputMode.Ocx => 3,
            _ => 0
        };

        string baseDir = !string.IsNullOrWhiteSpace(_project.ProjectDirectory)
            ? _project.ProjectDirectory
            : (!string.IsNullOrWhiteSpace(_project.ProjectFilePath) ? Path.GetDirectoryName(_project.ProjectFilePath) ?? "" : Environment.CurrentDirectory);

        string expectedExt = Vb7cCompilerService.GetExpectedExtension(inferredMode);
        string rawName = !string.IsNullOrWhiteSpace(_project.ExeName32)
            ? _project.ExeName32
            : $"{projName}{expectedExt}";

        if (!Path.HasExtension(rawName) || !string.Equals(Path.GetExtension(rawName), expectedExt, StringComparison.OrdinalIgnoreCase))
        {
            rawName = Path.HasExtension(rawName)
                ? Path.ChangeExtension(rawName, expectedExt)
                : rawName + expectedExt;
        }

        TxtOutputPath.Text = Path.Combine(baseDir, rawName);

        // Cargar metadatos del proyecto
        TxtTitle.Text = !string.IsNullOrWhiteSpace(_project.Title) ? _project.Title : projName;
        TxtMajor.Text = _project.MajorVer.ToString();
        TxtMinor.Text = _project.MinorVer.ToString();
        TxtRevision.Text = _project.RevisionVer.ToString();
        ChkAutoIncrement.IsChecked = _project.AutoIncrementVer;
        TxtDescription.Text = _project.FileDescription;
        TxtCompany.Text = _project.CompanyName;
        TxtCopyright.Text = _project.LegalCopyright;

        if (initialTarget.HasValue)
        {
            switch (initialTarget.Value)
            {
                case Vb7cTargetArchitecture.Win32:
                    RbTargetWin32.IsChecked = true;
                    break;
                case Vb7cTargetArchitecture.Both:
                    RbTargetBoth.IsChecked = true;
                    break;
                default:
                    RbTargetWin64.IsChecked = true;
                    break;
            }
        }
        if (checkOnly)
        {
            ChkCheckOnly.IsChecked = true;
        }

        _isInitializing = false;
        UpdateDynamicUiState();

        Loaded += async (_, _) => await DetectCompilerAsync();
    }

    private async System.Threading.Tasks.Task DetectCompilerAsync()
    {
        string? exePath = Vb7cCompilerService.ResolveCompilerPath();
        if (string.IsNullOrEmpty(exePath))
        {
            TxtCompilerInfo.Text = "No se encontró Tools\\vb7c.exe junto al IDE.";
            TxtCompilerBadge.Text = "NO ENCONTRADO";
            TxtCompilerBadge.Foreground = new SolidColorBrush(Color.FromRgb(197, 34, 31));
            BadgeCompiler.BorderBrush = new SolidColorBrush(Color.FromRgb(197, 34, 31));
            BadgeCompiler.Background = new SolidColorBrush(Color.FromRgb(252, 232, 230));
            BtnGenerate.IsEnabled = false;
            return;
        }

        string? ver = await _compilerService.GetCompilerVersionAsync(exePath);
        TxtCompilerInfo.Text = !string.IsNullOrWhiteSpace(ver)
            ? ver
            : $"Compilador detectado: {exePath}";
        TxtCompilerBadge.Text = "vb7c LISTO";
    }

    private Vb7cTargetArchitecture GetSelectedTarget()
    {
        if (RbTargetWin32.IsChecked == true) return Vb7cTargetArchitecture.Win32;
        if (RbTargetBoth.IsChecked == true) return Vb7cTargetArchitecture.Both;
        return Vb7cTargetArchitecture.Win64;
    }

    private Vb7cOutputMode GetSelectedMode()
    {
        string tag = (CmbOutputMode.SelectedItem as ComboBoxItem)?.Tag?.ToString() ?? "gui";
        return tag switch
        {
            "console" => Vb7cOutputMode.Console,
            "dll" => Vb7cOutputMode.Dll,
            "ocx" => Vb7cOutputMode.Ocx,
            _ => Vb7cOutputMode.Gui
        };
    }

    private Vb7cOptimizationLevel GetSelectedOptimization()
    {
        string tag = (CmbOptimize.SelectedItem as ComboBoxItem)?.Tag?.ToString() ?? "none";
        return tag switch
        {
            "speed" => Vb7cOptimizationLevel.Speed,
            "size" => Vb7cOptimizationLevel.Size,
            _ => Vb7cOptimizationLevel.None
        };
    }

    private void TargetOrMode_Changed(object sender, RoutedEventArgs e)
    {
        if (_isInitializing) return;

        // Ajustar extensión de la ruta de salida cuando cambia el tipo de binario
        var mode = GetSelectedMode();
        string expectedExt = Vb7cCompilerService.GetExpectedExtension(mode);
        string currentPath = TxtOutputPath.Text.Trim();
        if (!string.IsNullOrWhiteSpace(currentPath))
        {
            string currentExt = Path.GetExtension(currentPath);
            if (!string.Equals(currentExt, expectedExt, StringComparison.OrdinalIgnoreCase))
            {
                TxtOutputPath.Text = Path.ChangeExtension(currentPath, expectedExt);
            }
        }

        UpdateDynamicUiState();
    }

    private void TxtOutputPath_TextChanged(object sender, TextChangedEventArgs e)
    {
        if (_isInitializing) return;
        UpdateDynamicUiState();
    }

    private void UpdateDynamicUiState()
    {
        var target = GetSelectedTarget();
        bool checkOnly = ChkCheckOnly.IsChecked == true;

        TxtOutputPath.IsEnabled = !checkOnly;
        BtnBrowse.IsEnabled = !checkOnly;
        BtnGenerate.Content = checkOnly ? "Verificar..." : "Compilar...";

        TxtFooterArchBadge.Text = target switch
        {
            Vb7cTargetArchitecture.Win32 => "x32 / PE32",
            Vb7cTargetArchitecture.Win64 => "x64 / PE32+",
            _ => "x32 + x64"
        };

        if (target == Vb7cTargetArchitecture.Both && !checkOnly && !string.IsNullOrWhiteSpace(TxtOutputPath.Text))
        {
            string baseOut = TxtOutputPath.Text.Trim();
            string out32 = Path.GetFileName(Vb7cCompilerService.ResolveTargetOutputPath(baseOut, Vb7cTargetArchitecture.Win32, true));
            string out64 = Path.GetFileName(Vb7cCompilerService.ResolveTargetOutputPath(baseOut, Vb7cTargetArchitecture.Win64, true));
            TxtDualPreview.Text = $"Se generarán 2 binarios: {out32} (32 bits) y {out64} (64 bits)";
            TxtDualPreview.Visibility = Visibility.Visible;
        }
        else
        {
            TxtDualPreview.Visibility = Visibility.Collapsed;
        }

        var ocxReport = Vb7cCompilerService.AnalyzeProjectOcxCompatibility(_project, target);
        if (ocxReport.HasExternalOcx)
        {
            bool isCritical = ocxReport.HasX86OcxOnWin64;
            var fg = new SolidColorBrush(isCritical ? Color.FromRgb(197, 34, 31) : Color.FromRgb(176, 96, 0));
            var bg = new SolidColorBrush(isCritical ? Color.FromRgb(252, 232, 230) : Color.FromRgb(255, 248, 225));
            BorderOcxWarning.Background = bg;
            BorderOcxWarning.BorderBrush = fg;
            TxtOcxWarningTitle.Foreground = fg;
            TxtOcxWarningTitle.Text = ocxReport.Title;
            TxtOcxWarningBody.Text = ocxReport.Message;
            BorderOcxWarning.Visibility = Visibility.Visible;
        }
        else
        {
            BorderOcxWarning.Visibility = Visibility.Collapsed;
        }
    }

    private void BtnBrowse_Click(object sender, RoutedEventArgs e)
    {
        var mode = GetSelectedMode();
        string ext = Vb7cCompilerService.GetExpectedExtension(mode);
        string filter = mode switch
        {
            Vb7cOutputMode.Dll => "Bibliotecas Dinámicas (*.dll)|*.dll|Todos los archivos (*.*)|*.*",
            Vb7cOutputMode.Ocx => "Controles ActiveX (*.ocx)|*.ocx|Todos los archivos (*.*)|*.*",
            _ => "Archivos Ejecutables (*.exe)|*.exe|Todos los archivos (*.*)|*.*"
        };

        var sfd = new SaveFileDialog
        {
            Title = "Seleccionar ubicación del binario de destino",
            Filter = filter,
            DefaultExt = ext
        };

        try
        {
            if (!string.IsNullOrWhiteSpace(TxtOutputPath.Text))
            {
                string? dir = Path.GetDirectoryName(TxtOutputPath.Text);
                if (!string.IsNullOrEmpty(dir) && Directory.Exists(dir))
                {
                    sfd.InitialDirectory = dir;
                }
                sfd.FileName = Path.GetFileName(TxtOutputPath.Text);
            }
        }
        catch { }

        if (sfd.ShowDialog(this) == true)
        {
            TxtOutputPath.Text = sfd.FileName;
        }
    }

    private void BtnGenerate_Click(object sender, RoutedEventArgs e)
    {
        if (string.IsNullOrWhiteSpace(_project.ProjectFilePath) || !File.Exists(_project.ProjectFilePath))
        {
            MessageBox.Show(
                "El proyecto actual aún no tiene un archivo .vbp guardado en disco.\n\nGuarde el proyecto primero antes de compilar con vb7c.exe.",
                "Proyecto sin guardar",
                MessageBoxButton.OK,
                MessageBoxImage.Warning);
            return;
        }

        bool checkOnly = ChkCheckOnly.IsChecked == true;
        var mode = GetSelectedMode();
        string expectedExt = Vb7cCompilerService.GetExpectedExtension(mode);
        string outputPath = TxtOutputPath.Text.Trim();

        if (!checkOnly)
        {
            if (string.IsNullOrWhiteSpace(outputPath))
            {
                MessageBox.Show("Por favor especifique la ruta de destino del binario.", "Ruta no válida", MessageBoxButton.OK, MessageBoxImage.Warning);
                TxtOutputPath.Focus();
                return;
            }

            if (!outputPath.EndsWith(expectedExt, StringComparison.OrdinalIgnoreCase))
            {
                outputPath = Path.HasExtension(outputPath)
                    ? Path.ChangeExtension(outputPath, expectedExt)
                    : outputPath + expectedExt;
                TxtOutputPath.Text = outputPath;
            }
        }

        // Actualizar metadatos de versión en memoria
        int.TryParse(TxtMajor.Text.Trim(), out int major);
        int.TryParse(TxtMinor.Text.Trim(), out int minor);
        int.TryParse(TxtRevision.Text.Trim(), out int revision);

        if (ChkAutoIncrement.IsChecked == true && !checkOnly)
        {
            revision++;
            TxtRevision.Text = revision.ToString();
        }

        _project.MajorVer = Math.Max(0, major);
        _project.MinorVer = Math.Max(0, minor);
        _project.RevisionVer = Math.Max(0, revision);
        _project.AutoIncrementVer = ChkAutoIncrement.IsChecked == true;
        _project.Title = TxtTitle.Text.Trim();
        _project.FileDescription = TxtDescription.Text.Trim();
        _project.CompanyName = TxtCompany.Text.Trim();
        _project.LegalCopyright = TxtCopyright.Text.Trim();
        if (!checkOnly && !string.IsNullOrWhiteSpace(outputPath))
        {
            _project.ExeName32 = Path.GetFileName(outputPath);
        }

        if (!checkOnly)
        {
            _project.SaveMetadataToVbpFile();
        }

        var defines = (TxtDefines.Text ?? string.Empty)
            .Split(new[] { ';', ',' }, StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries)
            .ToArray();

        var compileOptions = new Vb7cCompileOptions
        {
            ProjectPath = _project.ProjectFilePath,
            OutputPath = checkOnly ? null : outputPath,
            Target = GetSelectedTarget(),
            Mode = mode,
            Optimization = GetSelectedOptimization(),
            DebugSymbols = ChkDebugSymbols.IsChecked == true,
            Verbose = ChkVerbose.IsChecked == true,
            CheckOnly = checkOnly,
            EmitIr = ChkEmitIr.IsChecked == true,
            EmitLlvm = ChkEmitLlvm.IsChecked == true,
            Defines = defines
        };

        string displayName = !string.IsNullOrWhiteSpace(_project.Name) ? _project.Name : "Proyecto1";
        var progressDlg = new CompileProgressDialog(compileOptions, displayName)
        {
            Owner = this
        };

        bool? ok = progressDlg.ShowDialog();
        Vb7cResults = progressDlg.Results;

        if (ok == true && progressDlg.AllSucceeded)
        {
            var first = progressDlg.Results.First();
            CompileResult = new CompileResult(
                Success: true,
                OutputExePath: first.OutputPath,
                OutputSizeBytes: progressDlg.Results.Sum(r => r.OutputSizeBytes),
                Messages: progressDlg.Results.SelectMany(r => r.Lines.Select(l => l.Text)).ToList());

            DialogResult = true;
            Close();
        }
    }

    private void BtnCancel_Click(object sender, RoutedEventArgs e)
    {
        DialogResult = false;
        Close();
    }
}
