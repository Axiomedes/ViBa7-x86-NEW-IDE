using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Threading.Tasks;
using System.Text;
using ViBa7.ProjectModel.Compilation;
using Xunit;

namespace ViBa7.Tests;

public class Vb7cCompilerServiceTests
{
    static Vb7cCompilerServiceTests()
    {
        Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);
    }
    [Fact]
    public void BuildArguments_GeneratesExpectedCliFlagsForWin32AndWin64()
    {
        var opts = new Vb7cCompileOptions
        {
            ProjectPath = @"C:\Demo\App.vbp",
            OutputPath = @"C:\Demo\App.exe",
            Target = Vb7cTargetArchitecture.Both,
            Mode = Vb7cOutputMode.Console,
            Optimization = Vb7cOptimizationLevel.Speed,
            DebugSymbols = true,
            Verbose = true,
            CheckOnly = false,
            Defines = new[] { "DEBUG=1", "APP_VER=2" }
        };

        var args32 = Vb7cCompilerService.BuildArguments(opts, Vb7cTargetArchitecture.Win32, @"C:\Demo\App_x86.exe");
        Assert.Equal("build", args32[0]);
        Assert.Contains("--target", args32);
        Assert.Contains("win32", args32);
        Assert.Contains("--mode", args32);
        Assert.Contains("console", args32);
        Assert.Contains("--optimize", args32);
        Assert.Contains("speed", args32);
        Assert.Contains("--out", args32);
        Assert.Contains(@"C:\Demo\App_x86.exe", args32);
        Assert.Contains("--debug", args32);
        Assert.Contains("--verbose", args32);
        Assert.Contains("DEBUG=1", args32);
        Assert.Contains("APP_VER=2", args32);

        var checkOpts = opts with { CheckOnly = true };
        var argsCheck = Vb7cCompilerService.BuildArguments(checkOpts, Vb7cTargetArchitecture.Win64, null);
        Assert.Equal("check", argsCheck[0]);
        Assert.Contains("win64", argsCheck);
        Assert.DoesNotContain("--out", argsCheck);
    }

    [Fact]
    public void ResolveTargetOutputPath_AppendsArchSuffixWithoutDuplication()
    {
        string out32 = Vb7cCompilerService.ResolveTargetOutputPath(@"C:\Out\MiApp.exe", Vb7cTargetArchitecture.Win32, true);
        string out64 = Vb7cCompilerService.ResolveTargetOutputPath(@"C:\Out\MiApp.exe", Vb7cTargetArchitecture.Win64, true);
        string outNoDup = Vb7cCompilerService.ResolveTargetOutputPath(@"C:\Out\MiApp_x86.exe", Vb7cTargetArchitecture.Win64, true);

        Assert.Equal(@"C:\Out\MiApp_x86.exe", out32);
        Assert.Equal(@"C:\Out\MiApp_x64.exe", out64);
        Assert.Equal(@"C:\Out\MiApp_x64.exe", outNoDup);
    }

    [Fact]
    public async Task CompileAsync_BothTargets_EmitsValidPe32AndPe32PlusBinariesWithStreamedOutput()
    {
        if (!OperatingSystem.IsWindows()) return;

        string? compilerPath = Vb7cCompilerService.ResolveCompilerPath();
        Assert.False(string.IsNullOrEmpty(compilerPath), "vb7c.exe debe estar disponible en src\\ViBa7.IDE\\Tools\\vb7c.exe.");

        string tempDir = Path.Combine(Path.GetTempPath(), "ViBa7_Vb7cTests_" + Guid.NewGuid().ToString("N")[..8]);
        Directory.CreateDirectory(tempDir);

        try
        {
            string basPath = Path.Combine(tempDir, "ModMain.bas");
            string vbpPath = Path.Combine(tempDir, "DualTest.vbp");
            string outBase = Path.Combine(tempDir, "DualTest.exe");

            File.WriteAllText(basPath, "Attribute VB_Name = \"ModMain\"\r\nSub Main()\r\n    Dim total As Long\r\n    total = 10 + 32\r\nEnd Sub\r\n");
            File.WriteAllText(vbpPath, "Type=Exe\r\nModule=ModMain; ModMain.bas\r\nStartup=\"Sub Main\"\r\nName=\"DualTest\"\r\nExeName32=\"DualTest.exe\"\r\n");

            var streamedLines = new List<Vb7cOutputLine>();
            var service = new Vb7cCompilerService();
            var results = await service.CompileAsync(
                new Vb7cCompileOptions
                {
                    ProjectPath = vbpPath,
                    OutputPath = outBase,
                    Target = Vb7cTargetArchitecture.Both,
                    Mode = Vb7cOutputMode.Gui,
                    Optimization = Vb7cOptimizationLevel.None,
                    Verbose = true,
                    CompilerExecutablePath = compilerPath
                },
                onOutput: line => streamedLines.Add(line));

            Assert.Equal(2, results.Count);
            Assert.NotEmpty(streamedLines);

            var res32 = results.Single(r => r.Target == Vb7cTargetArchitecture.Win32);
            var res64 = results.Single(r => r.Target == Vb7cTargetArchitecture.Win64);

            Assert.True(res32.Success, "La compilación Win32 debe completarse con éxito.");
            Assert.True(res64.Success, "La compilación Win64 debe completarse con éxito.");
            Assert.True(File.Exists(res32.OutputPath));
            Assert.True(File.Exists(res64.OutputPath));
            Assert.True(res32.OutputSizeBytes > 1024);
            Assert.True(res64.OutputSizeBytes > 1024);

            // Verificar cabecera PE real: 0x014C (i386 PE32) y 0x8664 (AMD64 PE32+)
            Assert.Equal((ushort)0x014C, ReadPeMachine(res32.OutputPath));
            Assert.Equal((ushort)0x8664, ReadPeMachine(res64.OutputPath));
            Assert.Contains(streamedLines, l => l.Severity == Vb7cMessageSeverity.Success);
        }
        finally
        {
            try { Directory.Delete(tempDir, recursive: true); } catch { }
        }
    }

    [Fact]
    public async Task CompileAsync_InvalidCode_ReturnsCompilerErrorsInStream()
    {
        if (!OperatingSystem.IsWindows()) return;

        string? compilerPath = Vb7cCompilerService.ResolveCompilerPath();
        if (string.IsNullOrEmpty(compilerPath)) return;

        string tempDir = Path.Combine(Path.GetTempPath(), "ViBa7_Vb7cErr_" + Guid.NewGuid().ToString("N")[..8]);
        Directory.CreateDirectory(tempDir);

        try
        {
            string basPath = Path.Combine(tempDir, "BadMod.bas");
            string vbpPath = Path.Combine(tempDir, "BadApp.vbp");
            File.WriteAllText(basPath, "Attribute VB_Name = \"BadMod\"\r\nSub Main()\r\n    Dim x As Long\r\n    x = \r\nEnd Sub\r\n");
            File.WriteAllText(vbpPath, "Type=Exe\r\nModule=BadMod; BadMod.bas\r\nStartup=\"Sub Main\"\r\nName=\"BadApp\"\r\n");

            var service = new Vb7cCompilerService();
            var results = await service.CompileAsync(new Vb7cCompileOptions
            {
                ProjectPath = vbpPath,
                Target = Vb7cTargetArchitecture.Win64,
                CheckOnly = true,
                CompilerExecutablePath = compilerPath
            });

            Assert.Single(results);
            Assert.False(results[0].Success);
            Assert.NotEqual(0, results[0].ExitCode);
            Assert.True(results[0].ErrorCount > 0, "Debe reportar al menos una línea clasificada como Error.");
        }
        finally
        {
            try { Directory.Delete(tempDir, recursive: true); } catch { }
        }
    }

    [Fact]
    public async Task CompileAsync_StandardExeFormTemplate_BothTargets_Succeeds()
    {
        if (!OperatingSystem.IsWindows()) return;

        string? compilerPath = Vb7cCompilerService.ResolveCompilerPath();
        Assert.False(string.IsNullOrEmpty(compilerPath), "vb7c.exe debe estar disponible en src\\ViBa7.IDE\\Tools\\vb7c.exe.");

        string tempDir = Path.Combine(Path.GetTempPath(), "ViBa7_Vb7cForm_" + Guid.NewGuid().ToString("N")[..8]);
        Directory.CreateDirectory(tempDir);

        try
        {
            string frmPath = Path.Combine(tempDir, "Form1.frm");
            string vbpPath = Path.Combine(tempDir, "Proyecto1.vbp");
            string outBase = Path.Combine(tempDir, "Proyecto1.exe");

            string frmContent =
                "VERSION 5.00\r\n" +
                "Object = \"{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0\"; \"MSCOMCTL.OCX\"\r\n" +
                "Begin VB.Form Form1 \r\n" +
                "   Caption         =   \"Aplicación ViBa7\"\r\n" +
                "   ClientHeight    =   4500\r\n" +
                "   ClientLeft      =   60\r\n" +
                "   ClientTop       =   450\r\n" +
                "   ClientWidth     =   6800\r\n" +
                "   StartUpPosition =   3  'Windows Default\r\n" +
                "   BeginProperty Font \r\n" +
                "      Name            =   \"MS Sans Serif\"\r\n" +
                "      Size            =   8.25\r\n" +
                "      Charset         =   0\r\n" +
                "      Weight          =   400\r\n" +
                "      Underline       =   0   'False\r\n" +
                "      Italic          =   0   'False\r\n" +
                "      Strikethrough   =   0   'False\r\n" +
                "   EndProperty\r\n" +
                "   Begin VB.CommandButton Command1 \r\n" +
                "      Caption         =   \"Aceptar\"\r\n" +
                "      Height          =   495\r\n" +
                "      Left            =   2400\r\n" +
                "      Top             =   1800\r\n" +
                "      Width           =   1815\r\n" +
                "   End\r\n" +
                "End\r\n" +
                "Attribute VB_Name = \"Form1\"\r\n" +
                "Attribute VB_PredeclaredId = True\r\n" +
                "Option Explicit\r\n" +
                "\r\n" +
                "Private Sub Form_Load()\r\n" +
                "    Caption = \"Cargado\"\r\n" +
                "End Sub\r\n" +
                "\r\n" +
                "Private Sub Command1_Click()\r\n" +
                "    Command1.Caption = \"Listo\"\r\n" +
                "End Sub\r\n";

            File.WriteAllText(frmPath, frmContent, System.Text.Encoding.GetEncoding(1252));
            File.WriteAllText(
                vbpPath,
                "Type=Exe\r\nForm=Form1.frm\r\nStartup=\"Form1\"\r\nName=\"Proyecto1\"\r\nTitle=\"Proyecto1\"\r\nExeName32=\"Proyecto1.exe\"\r\n",
                System.Text.Encoding.GetEncoding(1252));

            var service = new Vb7cCompilerService();
            var results = await service.CompileAsync(new Vb7cCompileOptions
            {
                ProjectPath = vbpPath,
                OutputPath = outBase,
                Target = Vb7cTargetArchitecture.Both,
                Mode = Vb7cOutputMode.Gui,
                Optimization = Vb7cOptimizationLevel.Speed,
                CompilerExecutablePath = compilerPath
            });

            Assert.Equal(2, results.Count);
            var res32 = results.Single(r => r.Target == Vb7cTargetArchitecture.Win32);
            var res64 = results.Single(r => r.Target == Vb7cTargetArchitecture.Win64);
            Assert.True(res32.Success, string.Join("\n", res32.Lines.Select(l => l.Text)));
            Assert.True(res64.Success, string.Join("\n", res64.Lines.Select(l => l.Text)));
            Assert.Equal((ushort)0x014C, ReadPeMachine(res32.OutputPath));
            Assert.Equal((ushort)0x8664, ReadPeMachine(res64.OutputPath));
        }
        finally
        {
            try { Directory.Delete(tempDir, recursive: true); } catch { }
        }
    }

    [Fact]
    public async Task CompileAsync_ActiveXDllTemplate_BothTargets_Succeeds()
    {
        if (!OperatingSystem.IsWindows()) return;

        string? compilerPath = Vb7cCompilerService.ResolveCompilerPath();
        Assert.False(string.IsNullOrEmpty(compilerPath));

        string tempDir = Path.Combine(Path.GetTempPath(), "ViBa7_Vb7cDll_" + Guid.NewGuid().ToString("N")[..8]);
        Directory.CreateDirectory(tempDir);

        try
        {
            string clsPath = Path.Combine(tempDir, "Class1.cls");
            string vbpPath = Path.Combine(tempDir, "MiLib.vbp");
            string outBase = Path.Combine(tempDir, "MiLib.dll");

            File.WriteAllText(
                clsPath,
                "VERSION 1.0 CLASS\r\nBEGIN\r\n  MultiUse = -1  'True\r\nEND\r\n" +
                "Attribute VB_Name = \"Class1\"\r\nOption Explicit\r\n\r\n" +
                "Private Sub Class_Initialize()\r\nEnd Sub\r\n",
                System.Text.Encoding.GetEncoding(1252));
            File.WriteAllText(
                vbpPath,
                "Type=OleDll\r\nClass=Class1; Class1.cls\r\nStartup=\"(None)\"\r\nName=\"MiLib\"\r\nExeName32=\"MiLib.dll\"\r\n",
                System.Text.Encoding.GetEncoding(1252));

            var service = new Vb7cCompilerService();
            var results = await service.CompileAsync(new Vb7cCompileOptions
            {
                ProjectPath = vbpPath,
                OutputPath = outBase,
                Target = Vb7cTargetArchitecture.Both,
                Mode = Vb7cOutputMode.Dll,
                Optimization = Vb7cOptimizationLevel.None,
                CompilerExecutablePath = compilerPath
            });

            Assert.Equal(2, results.Count);
            var res32 = results.Single(r => r.Target == Vb7cTargetArchitecture.Win32);
            var res64 = results.Single(r => r.Target == Vb7cTargetArchitecture.Win64);
            Assert.True(res32.Success, string.Join("\n", res32.Lines.Select(l => l.Text)));
            Assert.True(res64.Success, string.Join("\n", res64.Lines.Select(l => l.Text)));
            Assert.Equal((ushort)0x014C, ReadPeMachine(res32.OutputPath));
            Assert.Equal((ushort)0x8664, ReadPeMachine(res64.OutputPath));
        }
        finally
        {
            try { Directory.Delete(tempDir, recursive: true); } catch { }
        }
    }

    [Fact]
    public async Task CompileAsync_ActiveXControlTemplate_BothTargets_Succeeds()
    {
        if (!OperatingSystem.IsWindows()) return;

        string? compilerPath = Vb7cCompilerService.ResolveCompilerPath();
        Assert.False(string.IsNullOrEmpty(compilerPath));

        string tempDir = Path.Combine(Path.GetTempPath(), "ViBa7_Vb7cOcx_" + Guid.NewGuid().ToString("N")[..8]);
        Directory.CreateDirectory(tempDir);

        try
        {
            string ctlPath = Path.Combine(tempDir, "UserControl1.ctl");
            string vbpPath = Path.Combine(tempDir, "MiControl.vbp");
            string outBase = Path.Combine(tempDir, "MiControl.ocx");

            File.WriteAllText(
                ctlPath,
                "VERSION 5.00\r\nBegin VB.UserControl UserControl1 \r\n   ClientHeight    =   3600\r\n   ClientWidth     =   4800\r\nEnd\r\n" +
                "Attribute VB_Name = \"UserControl1\"\r\n\r\nPrivate Sub UserControl_Initialize()\r\nEnd Sub\r\n",
                System.Text.Encoding.GetEncoding(1252));
            File.WriteAllText(
                vbpPath,
                "Type=Control\r\nUserControl=UserControl1.ctl\r\nStartup=\"(None)\"\r\nName=\"MiControl\"\r\nExeName32=\"MiControl.ocx\"\r\n",
                System.Text.Encoding.GetEncoding(1252));

            var service = new Vb7cCompilerService();
            var results = await service.CompileAsync(new Vb7cCompileOptions
            {
                ProjectPath = vbpPath,
                OutputPath = outBase,
                Target = Vb7cTargetArchitecture.Both,
                Mode = Vb7cOutputMode.Ocx,
                Optimization = Vb7cOptimizationLevel.None,
                CompilerExecutablePath = compilerPath
            });

            Assert.Equal(2, results.Count);
            var res32 = results.Single(r => r.Target == Vb7cTargetArchitecture.Win32);
            var res64 = results.Single(r => r.Target == Vb7cTargetArchitecture.Win64);
            Assert.True(res32.Success, string.Join("\n", res32.Lines.Select(l => l.Text)));
            Assert.True(res64.Success, string.Join("\n", res64.Lines.Select(l => l.Text)));
            Assert.Equal((ushort)0x014C, ReadPeMachine(res32.OutputPath));
            Assert.Equal((ushort)0x8664, ReadPeMachine(res64.OutputPath));
        }
        finally
        {
            try { Directory.Delete(tempDir, recursive: true); } catch { }
        }
    }

    [Fact]
    public void DetectPeArchitecture_IdentifiesWin32AndWin64Binaries()
    {
        string tempDir = Path.Combine(Path.GetTempPath(), "ViBa7_PeArch_" + Guid.NewGuid().ToString("N")[..8]);
        Directory.CreateDirectory(tempDir);

        try
        {
            string pe32Path = Path.Combine(tempDir, "fake32.ocx");
            string pe64Path = Path.Combine(tempDir, "fake64.ocx");
            string badPath = Path.Combine(tempDir, "notpe.bin");

            WriteMinimalPe(pe32Path, 0x014C);
            WriteMinimalPe(pe64Path, 0x8664);
            File.WriteAllBytes(badPath, new byte[] { 1, 2, 3, 4 });

            Assert.Equal(PeMachineArchitecture.X86, Vb7cCompilerService.DetectPeArchitecture(pe32Path));
            Assert.Equal(PeMachineArchitecture.X64, Vb7cCompilerService.DetectPeArchitecture(pe64Path));
            Assert.Equal(PeMachineArchitecture.Unknown, Vb7cCompilerService.DetectPeArchitecture(badPath));
            Assert.Equal(PeMachineArchitecture.Unknown, Vb7cCompilerService.DetectPeArchitecture(Path.Combine(tempDir, "missing.ocx")));
        }
        finally
        {
            try { Directory.Delete(tempDir, recursive: true); } catch { }
        }
    }

    [Fact]
    public void AnalyzeProjectOcxCompatibility_WarnsOnX86OcxForWin64Target()
    {
        string tempDir = Path.Combine(Path.GetTempPath(), "ViBa7_OcxCompat_" + Guid.NewGuid().ToString("N")[..8]);
        Directory.CreateDirectory(tempDir);

        try
        {
            string ocx32 = Path.Combine(tempDir, "Legacy32.ocx");
            WriteMinimalPe(ocx32, 0x014C);

            var projNoOcx = new ViBa7.ProjectModel.Vbp.VB6Project { Name = "CleanProj" };
            var cleanReport = Vb7cCompilerService.AnalyzeProjectOcxCompatibility(projNoOcx, Vb7cTargetArchitecture.Win64);
            Assert.False(cleanReport.HasExternalOcx);
            Assert.False(cleanReport.HasX86OcxOnWin64);

            var projWithOcx = new ViBa7.ProjectModel.Vbp.VB6Project
            {
                Name = "OcxProj",
                ProjectFilePath = Path.Combine(tempDir, "OcxProj.vbp")
            };
            projWithOcx.Items.Add(new ViBa7.ProjectModel.Vbp.ProjectItem
            {
                Type = ViBa7.ProjectModel.Vbp.ProjectItemType.ActiveXControl,
                Name = "Legacy32",
                RelativePath = "Legacy32.ocx",
                AbsolutePath = ocx32,
                FileExists = true
            });

            var report64 = Vb7cCompilerService.AnalyzeProjectOcxCompatibility(projWithOcx, Vb7cTargetArchitecture.Win64);
            Assert.True(report64.HasExternalOcx);
            Assert.True(report64.HasX86OcxOnWin64);
            Assert.Contains("Legacy32.ocx [x86 (32-bit)]", report64.DetectedOcxEntries);
            Assert.Contains("VB7C_OCX_001", report64.Message);

            var report32 = Vb7cCompilerService.AnalyzeProjectOcxCompatibility(projWithOcx, Vb7cTargetArchitecture.Win32);
            Assert.True(report32.HasExternalOcx);
            Assert.False(report32.HasX86OcxOnWin64);
            Assert.Contains("Track B", report32.Message);
        }
        finally
        {
            try { Directory.Delete(tempDir, recursive: true); } catch { }
        }
    }

    [Fact]
    public void SaveMetadataToVbpFile_PersistsVersionTitleAndCompanyInWindows1252()
    {
        string tempDir = Path.Combine(Path.GetTempPath(), "ViBa7_VbpMeta_" + Guid.NewGuid().ToString("N")[..8]);
        Directory.CreateDirectory(tempDir);

        try
        {
            string vbpPath = Path.Combine(tempDir, "MetaTest.vbp");
            string initial =
                "Type=Exe\r\n" +
                "Form=Form1.frm\r\n" +
                "Name=\"MetaTest\"\r\n" +
                "Title=\"OldTitle\"\r\n" +
                "MajorVer=1\r\n" +
                "MinorVer=0\r\n" +
                "RevisionVer=0\r\n" +
                "AutoIncrementVer=0\r\n";
            File.WriteAllText(vbpPath, initial, Encoding.GetEncoding(1252));

            var proj = ViBa7.ProjectModel.Vbp.VbpParser.Parse(vbpPath);
            proj.Title = "Aplicación ViBa7";
            proj.ExeName32 = "MiApp.exe";
            proj.MajorVer = 2;
            proj.MinorVer = 3;
            proj.RevisionVer = 15;
            proj.AutoIncrementVer = true;
            proj.CompanyName = "Axiomedes S.A.";
            proj.FileDescription = "Descripción técnica";
            proj.LegalCopyright = "© 2026 Axiomedes";

            Assert.True(proj.SaveMetadataToVbpFile());

            var reloaded = ViBa7.ProjectModel.Vbp.VbpParser.Parse(vbpPath);
            Assert.Equal("Aplicación ViBa7", reloaded.Title);
            Assert.Equal("MiApp.exe", reloaded.ExeName32);
            Assert.Equal(2, reloaded.MajorVer);
            Assert.Equal(3, reloaded.MinorVer);
            Assert.Equal(15, reloaded.RevisionVer);
            Assert.True(reloaded.AutoIncrementVer);
            Assert.Equal("Axiomedes S.A.", reloaded.CompanyName);
            Assert.Equal("Descripción técnica", reloaded.FileDescription);
            Assert.Equal("© 2026 Axiomedes", reloaded.LegalCopyright);
        }
        finally
        {
            try { Directory.Delete(tempDir, recursive: true); } catch { }
        }
    }

    private static void WriteMinimalPe(string path, ushort machine)
    {
        byte[] data = new byte[0x100];
        data[0] = (byte)'M';
        data[1] = (byte)'Z';
        BitConverter.GetBytes(0x80).CopyTo(data, 0x3C);
        data[0x80] = (byte)'P';
        data[0x81] = (byte)'E';
        data[0x82] = 0;
        data[0x83] = 0;
        BitConverter.GetBytes(machine).CopyTo(data, 0x84);
        File.WriteAllBytes(path, data);
    }

    private static ushort ReadPeMachine(string exePath)
    {
        byte[] bytes = File.ReadAllBytes(exePath);
        Assert.True(bytes.Length > 0x40);
        Assert.Equal((byte)'M', bytes[0]);
        Assert.Equal((byte)'Z', bytes[1]);
        int peOffset = BitConverter.ToInt32(bytes, 0x3C);
        Assert.Equal((byte)'P', bytes[peOffset]);
        Assert.Equal((byte)'E', bytes[peOffset + 1]);
        return BitConverter.ToUInt16(bytes, peOffset + 4);
    }
}
