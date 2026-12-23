using System;
using System.IO;
using System.Linq;
using System.Text;
using ViBa7.ProjectModel.ActiveX;
using ViBa7.ProjectModel.Designers;
using ViBa7.ProjectModel.IntelliSense;
using ViBa7.ProjectModel.Navigation;
using ViBa7.ProjectModel.Vbp;
using Xunit;

namespace ViBa7.Tests;

public class IdeEnhancementsTests
{
    static IdeEnhancementsTests()
    {
        Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);
    }

    [Fact]
    public void RemoveControl_WhenLastInstanceDeleted_PrunesAllUnusedObjectDeclarations()
    {
        string frmHeader =
            "VERSION 5.00\r\n" +
            "Object = \"{D6F84FAD-7A19-4C81-9F60-2E31D944625A}#4.0#0\"; \"axLabelPlusX.ocx\"\r\n" +
            "Begin VB.Form Form1 \r\n" +
            "   Caption = \"Form1\"\r\n" +
            "   ClientHeight = 3195\r\n" +
            "   ClientLeft = 60\r\n" +
            "   ClientTop = 345\r\n" +
            "   ClientWidth = 4680\r\n" +
            "   Begin AXLPCTRL.axLabelPlus lblPlus1 \r\n" +
            "      Height = 495\r\n" +
            "      Left = 240\r\n" +
            "      Top = 240\r\n" +
            "      Width = 1455\r\n" +
            "   End\r\n" +
            "   Begin VB.CommandButton Command1 \r\n" +
            "      Caption = \"Aceptar\"\r\n" +
            "      Height = 375\r\n" +
            "      Left = 240\r\n" +
            "      Top = 960\r\n" +
            "      Width = 1215\r\n" +
            "   End\r\n" +
            "End\r\n";

        var model = FormDesignParser.Parse(frmHeader);
        Assert.Single(model.ObjectDeclarations);

        var axCtrl = model.FindControl("lblPlus1");
        Assert.NotNull(axCtrl);

        // Al eliminar la única instancia de axLabelPlus, no quedan controles externos en el form
        bool removed = model.RemoveControl(axCtrl!);
        Assert.True(removed);
        Assert.Empty(model.ObjectDeclarations);

        string serialized = FormDesignSerializer.Serialize(model);
        Assert.DoesNotContain("Object =", serialized, StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain("axLabelPlusX.ocx", serialized, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("Begin VB.CommandButton Command1", serialized);
    }

    [Fact]
    public void Serialize_WithMultipleOcxDeclarations_PrunesOnlyUnusedOcxAndKeepsActiveOcx()
    {
        // Registrar dos librerías OCX sintéticas en el catálogo para verificar el filtrado selectivo
        var usedLib = new OcxLibraryInfo
        {
            LibraryName = "XtremeSuiteControls",
            Guid = "{A8E5842E-102B-4289-9D57-3B3F5B5E15D3}",
            MajorVersion = 18,
            MinorVersion = 0,
            FilePath = @"C:\FakeOcx\Codejock.Controls.v18.0.1.ocx",
            Controls = [new OcxControlInfo { Name = "PushButton", Clsid = "{11111111-1111-1111-1111-111111111111}" }]
        };

        var unusedLib = new OcxLibraryInfo
        {
            LibraryName = "AXLPCTRL",
            Guid = "{D6F84FAD-7A19-4C81-9F60-2E31D944625A}",
            MajorVersion = 4,
            MinorVersion = 0,
            FilePath = @"C:\FakeOcx\axLabelPlusX.ocx",
            Controls = [new OcxControlInfo { Name = "axLabelPlus", Clsid = "{22222222-2222-2222-2222-222222222222}" }]
        };

        VbControlMemberCatalog.RegisterOcxLibrary(usedLib);
        VbControlMemberCatalog.RegisterOcxLibrary(unusedLib);

        try
        {
            string frmHeader =
                "VERSION 5.00\r\n" +
                "Object = \"{D6F84FAD-7A19-4C81-9F60-2E31D944625A}#4.0#0\"; \"axLabelPlusX.ocx\"\r\n" +
                "Object = \"{A8E5842E-102B-4289-9D57-3B3F5B5E15D3}#18.0#0\"; \"Codejock.Controls.v18.0.1.ocx\"\r\n" +
                "Begin VB.Form Form1 \r\n" +
                "   Caption = \"Form1\"\r\n" +
                "   ClientHeight = 3195\r\n" +
                "   ClientWidth = 4680\r\n" +
                "   Begin XtremeSuiteControls.PushButton PushButton1 \r\n" +
                "      Height = 495\r\n" +
                "      Left = 240\r\n" +
                "      Top = 240\r\n" +
                "      Width = 1455\r\n" +
                "   End\r\n" +
                "End\r\n";

            var model = FormDesignParser.Parse(frmHeader);
            Assert.Equal(2, model.ObjectDeclarations.Count);

            string serialized = FormDesignSerializer.Serialize(model);
            Assert.DoesNotContain("axLabelPlusX.ocx", serialized, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("Codejock.Controls.v18.0.1.ocx", serialized, StringComparison.OrdinalIgnoreCase);
            Assert.Single(model.ObjectDeclarations);
        }
        finally
        {
            VbControlMemberCatalog.UnregisterOcxLibrary(usedLib.Guid);
            VbControlMemberCatalog.UnregisterOcxLibrary(unusedLib.Guid);
        }
    }

    [Fact]
    public void VB6Project_RemoveProjectItemAndReference_UpdatesMemoryAndPersistsVbp()
    {
        string tempDir = Path.Combine(Path.GetTempPath(), "ViBa7_RemoveItems_" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(tempDir);

        try
        {
            File.WriteAllText(Path.Combine(tempDir, "Form1.frm"), "VERSION 5.00\r\nBegin VB.Form Form1\r\nEnd\r\n", Encoding.GetEncoding(1252));
            File.WriteAllText(Path.Combine(tempDir, "Form2.frm"), "VERSION 5.00\r\nBegin VB.Form Form2\r\nEnd\r\n", Encoding.GetEncoding(1252));
            File.WriteAllText(Path.Combine(tempDir, "ModUtils.bas"), "Attribute VB_Name = \"ModUtils\"\r\n", Encoding.GetEncoding(1252));
            File.WriteAllText(Path.Combine(tempDir, "ClsCustomer.cls"), "Attribute VB_Name = \"ClsCustomer\"\r\n", Encoding.GetEncoding(1252));

            string vbpPath = Path.Combine(tempDir, "AppTest.vbp");
            string vbpContent =
                "Type=Exe\r\n" +
                "Reference=*\\G{00020430-0000-0000-C000-000000000046}#2.0#0#C:\\Windows\\System32\\stdole2.tlb#OLE Automation\r\n" +
                "Reference=*\\G{EF53050B-882E-4776-B643-EDA472E8E3F2}#2.7#0#C:\\Program Files\\Common Files\\System\\ado\\msado15.dll#Microsoft ActiveX Data Objects 2.7 Library\r\n" +
                "Object={831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0; MSCOMCTL.OCX\r\n" +
                "Form=Form1.frm\r\n" +
                "Form=Form2.frm\r\n" +
                "Module=ModUtils; ModUtils.bas\r\n" +
                "Class=ClsCustomer; ClsCustomer.cls\r\n" +
                "Startup=\"Form1\"\r\n" +
                "Name=\"AppTest\"\r\n";

            File.WriteAllText(vbpPath, vbpContent, Encoding.GetEncoding(1252));

            var project = VbpParser.Parse(vbpPath);
            Assert.Equal(2, project.Forms.Count());
            Assert.Single(project.Modules);
            Assert.Single(project.Classes);
            Assert.Single(project.ActiveXControls);
            Assert.Equal(2, project.References.Count);

            // 1. Eliminar Form1 (que era Startup) -> debe reasignar Startup a Form2
            var form1 = project.Forms.First(f => f.Name == "Form1");
            Assert.True(project.RemoveProjectItem(form1));
            Assert.Single(project.Forms);
            Assert.Equal("Form2", project.Startup);

            // 2. Eliminar Módulo y Clase
            var mod = project.Modules.First();
            var cls = project.Classes.First();
            Assert.True(project.RemoveProjectItem(mod));
            Assert.True(project.RemoveProjectItem(cls));
            Assert.Empty(project.Modules);
            Assert.Empty(project.Classes);

            // 3. Eliminar Componente ActiveX y Referencia ADO
            var ocx = project.ActiveXControls.First();
            Assert.True(project.RemoveProjectItem(ocx));
            Assert.Empty(project.ActiveXControls);

            var adoRef = project.References.First(r => r.Description.Contains("ActiveX Data Objects"));
            Assert.True(project.RemoveProjectReference(adoRef));
            Assert.Single(project.References);

            // 4. Re-parsear el .vbp desde disco para confirmar persistencia limpia
            var reloaded = VbpParser.Parse(vbpPath);
            Assert.Single(reloaded.Forms);
            Assert.Equal("Form2", reloaded.Forms.First().Name);
            Assert.Equal("Form2", reloaded.Startup);
            Assert.Empty(reloaded.Modules);
            Assert.Empty(reloaded.Classes);
            Assert.Empty(reloaded.ActiveXControls);
            Assert.Single(reloaded.References);
        }
        finally
        {
            try { Directory.Delete(tempDir, recursive: true); } catch { }
        }
    }

    [Fact]
    public void CodeMapAnalyzer_ClassifiesProceduresAndMapsScrollCoordinatesAccurately()
    {
        string vbCode =
            "Option Explicit\r\n" +
            "' Comentario principal\r\n" +
            "Private mCount As Long\r\n" +
            "\r\n" +
            "Private Sub Form_Load()\r\n" +
            "    mCount = 10\r\n" +
            "    MsgBox \"Hola CodeMap\"\r\n" +
            "End Sub\r\n" +
            "\r\n" +
            "Public Function CalcularTotal(ByVal x As Double) As Double\r\n" +
            "    If x > 0 Then\r\n" +
            "        CalcularTotal = x * 2\r\n" +
            "    End If\r\n" +
            "End Function\r\n";

        var lines = CodeMapAnalyzer.AnalyzeLines(vbCode);
        Assert.Equal(15, lines.Count);
        Assert.Equal(CodeMapLineKind.Declaration, lines[0].Kind);
        Assert.Equal(CodeMapLineKind.Comment, lines[1].Kind);
        Assert.Equal(CodeMapLineKind.ProcedureHeader, lines[4].Kind);
        Assert.Equal("Sub Form_Load", lines[4].ProcedureTitle);
        Assert.Equal(CodeMapLineKind.ProcedureEnd, lines[7].Kind);
        Assert.Equal(CodeMapLineKind.ProcedureHeader, lines[9].Kind);
        Assert.Equal("Fn CalcularTotal", lines[9].ProcedureTitle);

        // Verificar mapeo proporcional de clic en Y -> línea superior del editor
        double topAtStart = CodeMapAnalyzer.MapYToTopLine(y: 0, canvasHeight: 400, totalLines: 200, visibleLinesCount: 40, rowStepPixels: 2.0, mapScrollTopPixels: 0);
        Assert.Equal(1.0, topAtStart);

        double topAtMid = CodeMapAnalyzer.MapYToTopLine(y: 200, canvasHeight: 400, totalLines: 200, visibleLinesCount: 40, rowStepPixels: 2.0, mapScrollTopPixels: 0);
        Assert.InRange(topAtMid, 80.0, 82.0);
    }
}
