using System;
using System.IO;
using ViBa7.ProjectModel.Designers;
using ViBa7.ProjectModel.Execution;
using ViBa7.ProjectModel.IntelliSense;
using ViBa7.ProjectModel.Vbp;
using Xunit;

namespace ViBa7.Tests;

[Collection("StaComTests")]
public class UserControlDesignRenderingTests
{
    [Fact]
    public void ResolveControlPictures_ClearsIsUnresolved_WhenCtlFileExistsInSameDirectory()
    {
        string tempDir = Path.Combine(Path.GetTempPath(), "ViBa7_UcTest_" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(tempDir);
        try
        {
            string ctlContent = """
                VERSION 5.00
                Begin VB.UserControl ucCustomBtn 
                   ClientHeight    =   495
                   ClientLeft      =   0
                   ClientTop       =   0
                   ClientWidth     =   1815
                   ScaleHeight     =   495
                   ScaleWidth      =   1815
                   Begin VB.Label lblTitle 
                      Caption         =   "Default"
                      Height          =   255
                      Left            =   120
                      Top             =   120
                      Width           =   1575
                   End
                End
                Attribute VB_Name = "ucCustomBtn"
                Public Property Get Caption() As String
                    Caption = lblTitle.Caption
                End Property
                Public Property Let Caption(ByVal NewValue As String)
                    lblTitle.Caption = NewValue
                End Property
                Private Sub UserControl_ReadProperties(PropBag As PropertyBag)
                    lblTitle.Caption = PropBag.ReadProperty("Caption", "BtnDefault")
                End Sub
                """;
            File.WriteAllText(Path.Combine(tempDir, "MyButtonFile.ctl"), ctlContent);

            string frmHeader = """
                VERSION 5.00
                Begin VB.Form Form1 
                   Caption         =   "Form1"
                   ClientHeight    =   3000
                   ClientWidth     =   4000
                   Begin OtherProject.ucCustomBtn btn1 
                      Height          =   495
                      Left            =   240
                      Top             =   240
                      Width           =   1815
                      Caption         =   "Click Me"
                   End
                End
                """;

            FormDesignParser.InvalidateUserControlCache();
            var formModel = FormDesignParser.Parse(frmHeader);
            Assert.Single(formModel.Children);

            FormDesignParser.ResolveControlPictures(formModel, tempDir);

            var btnCtrl = formModel.Children[0];
            Assert.False(btnCtrl.IsUnresolved);
            Assert.True(VbControlMemberCatalog.IsControlRegistered("OtherProject.ucCustomBtn"));
            Assert.True(VbControlMemberCatalog.IsControlRegistered("ucCustomBtn"));

            var ucModel = FormDesignParser.TryResolveUserControlFromDirectory("OtherProject.ucCustomBtn", tempDir);
            Assert.NotNull(ucModel);
            Assert.Equal("ucCustomBtn", ucModel!.Name);
            Assert.False(string.IsNullOrWhiteSpace(ucModel.SourceCode));
        }
        finally
        {
            try { Directory.Delete(tempDir, true); } catch { }
        }
    }

    [Fact]
    public void ExecuteDesignLifecycle_RunsInitReadResizeAndPaintCode_AndUpdatesConstituentsAndDrawCommands()
    {
        string ctlText = """
            VERSION 5.00
            Begin VB.UserControl ucCard 
               ClientHeight    =   1200
               ClientLeft      =   0
               ClientTop       =   0
               ClientWidth     =   2400
               ScaleHeight     =   1200
               ScaleWidth      =   2400
               Begin VB.Label lblHeader 
                  Caption         =   "Initial"
                  Height          =   255
                  Left            =   60
                  Top             =   60
                  Width           =   1000
               End
               Begin VB.Shape shpBg 
                  Height          =   300
                  Left            =   0
                  Top             =   0
                  Width           =   300
               End
            End
            Attribute VB_Name = "ucCard"
            Private m_Title As String

            Private Sub UserControl_InitProperties()
                m_Title = "Default Card"
            End Sub

            Private Sub UserControl_ReadProperties(PropBag As PropertyBag)
                m_Title = PropBag.ReadProperty("Title", "Default Card")
                lblHeader.Caption = m_Title
                UserControl.BackColor = RGB(30, 60, 90)
            End Sub

            Private Sub UserControl_Resize()
                shpBg.Move 0, 0, UserControl.ScaleWidth, UserControl.ScaleHeight
                lblHeader.Width = UserControl.ScaleWidth - 120
            End Sub

            Private Sub UserControl_Paint()
                Line (0, 0)-(UserControl.ScaleWidth, UserControl.ScaleHeight), RGB(255, 0, 0), B
                Circle (600, 600), 300, RGB(0, 255, 0)
                Print m_Title
            End Sub
            """;

        int endIdx = ctlText.IndexOf("Attribute VB_Name", StringComparison.OrdinalIgnoreCase);
        string header = ctlText[..endIdx];
        string code = ctlText[endIdx..];
        var ucModel = FormDesignParser.Parse(header);
        ucModel.SourceCode = code;
        ucModel.ExposedProperties = UserControlPropertyExtractor.ExtractProperties(code);

        var instance = new FormDesignerControl
        {
            Name = "card1",
            TypeName = "Project1.ucCard",
            Left = 120,
            Top = 120,
            Width = 3000,
            Height = 1500
        };
        instance.CustomProperties.Add(new FormPropertyItem
        {
            Name = "Title",
            Value = "\"Ventas Mensuales\""
        });

        var state = VbUserControlDesignSandbox.ExecuteDesignLifecycle(instance, ucModel);

        Assert.Equal("#FF1E3C5A", state.Surface.BackColorHex);

        var lbl = state.Constituents.Find(c => c.Name == "lblHeader");
        var shp = state.Constituents.Find(c => c.Name == "shpBg");
        Assert.NotNull(lbl);
        Assert.NotNull(shp);
        Assert.Equal("Ventas Mensuales", lbl!.Caption);
        Assert.Equal(2880, lbl.Width);
        Assert.Equal(3000, shp!.Width);
        Assert.Equal(1500, shp.Height);
        Assert.Contains("shpBg", state.SizedByCodeNames);

        Assert.NotEmpty(state.Surface.DrawCommands);
        Assert.Contains(state.Surface.DrawCommands, d => d.Kind == VbDrawCommandKind.Box);
        Assert.Contains(state.Surface.DrawCommands, d => d.Kind == VbDrawCommandKind.Circle);
        Assert.Contains(state.Surface.DrawCommands, d => d.Kind == VbDrawCommandKind.Text && d.Text == "Ventas Mensuales");
    }

    [Fact]
    public void VbDynamicObject_ImplementsIConvertible_AndConvertsCleanlyWithoutExceptions()
    {
        var dyn = new VbDynamicObject("RECT", "RECT");
        dyn.SetProperty("Left", VbValue.FromLong(10));
        dyn.SetProperty("Top", VbValue.FromLong(20));
        dyn.SetProperty("Right", VbValue.FromLong(100));
        dyn.SetProperty("Bottom", VbValue.FromLong(200));

        var val = VbValue.FromObject(dyn);

        // Does not throw InvalidCastException for IConvertible
        int intVal = Convert.ToInt32(dyn, System.Globalization.CultureInfo.InvariantCulture);
        double dblVal = Convert.ToDouble(dyn, System.Globalization.CultureInfo.InvariantCulture);
        bool boolVal = Convert.ToBoolean(dyn, System.Globalization.CultureInfo.InvariantCulture);
        string strVal = Convert.ToString(dyn, System.Globalization.CultureInfo.InvariantCulture);

        Assert.Equal("RECT", strVal);
        Assert.False(boolVal);
        Assert.Equal(0, intVal);
        Assert.Equal(0.0, dblVal);

        // VbValue conversions also work without throwing
        Assert.Equal(0, val.AsLong());
        Assert.Equal(0.0, val.AsDouble());
        Assert.False(val.AsBoolean());
        Assert.Equal("RECT", val.AsString());

        // Arithmetic with dynamic object does not throw
        var sum = val + VbValue.FromLong(5);
        Assert.Equal(5.0, sum.AsDouble());

        var diff = VbValue.FromLong(50) - val;
        Assert.Equal(50.0, diff.AsDouble());
    }

    [Fact]
    public void VbUserControlSurfaceProxy_ImplementsScaleAndDrawing_WithoutIConvertibleErrors()
    {
        var ucModel = new FormDesignModel
        {
            Name = "ucTest",
            ClientWidth = 4800,
            ClientHeight = 3600
        };
        var dummy = new FormDesignerControl
        {
            Name = "uc1",
            TypeName = "Project1.ucTest",
            Width = 4800,
            Height = 3600
        };
        var surface = new VbUserControlSurfaceProxy(dummy, ucModel, isRuntime: true);

        var ctx = new VbExecutionContext();
        ctx.SetVariable("UserControl", VbValue.FromObject(surface));
        ctx.ImplicitTarget = surface;

        var host = new LiveExecutionHost(ctx);
        string code = """
            Sub TestLife()
                Dim w As Long
                w = UserControl.ScaleWidth
                If UserControl.ScaleWidth > 0 Then
                    Line (0, 0)-(UserControl.ScaleWidth, UserControl.ScaleHeight), RGB(10, 20, 30), BF
                End If
            End Sub
            """;
        host.LoadSourceCode(code, "ucTest");
        host.InvokeProcedure("TestLife", "ucTest");

        Assert.Single(surface.DrawCommands);
        Assert.Equal(VbDrawCommandKind.Box, surface.DrawCommands[0].Kind);
        Assert.True(surface.DrawCommands[0].IsFilled);
    }
}
