using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using ViBa7.ActiveXHost;
using ViBa7.ProjectModel.Designers;
using ViBa7.ProjectModel.Execution;
using ViBa7.ProjectModel.Resources;
using Xunit;

namespace ViBa7.Tests;

[CollectionDefinition("StaComTests", DisableParallelization = true)]
public class StaComTestCollection { }

[Collection("StaComTests")]
public class PhaseABGdiPlusAndUserControlTests
{
    private const string ServtecRoot = @"D:\VisualBasic\SERVTEC DEV\SERVTEC V3.G V3.2.20251020 - DEV";

    private sealed class StaWorkItem
    {
        public required Action Action { get; init; }
        public Exception? Exception { get; set; }
        public ManualResetEventSlim Completed { get; } = new(false);
    }

    private static readonly BlockingCollection<StaWorkItem> s_staQueue = new();
    private static readonly Thread s_persistentStaThread = CreatePersistentStaThread();

    private static Thread CreatePersistentStaThread()
    {
        var thread = new Thread(() =>
        {
            foreach (var item in s_staQueue.GetConsumingEnumerable())
            {
                try
                {
                    item.Action();
                    GC.Collect();
                    GC.WaitForPendingFinalizers();
                    GC.Collect();
                }
                catch (Exception ex)
                {
                    item.Exception = ex;
                }
                finally
                {
                    item.Completed.Set();
                }
            }
        })
        {
            Name = "ViBa7Tests_PersistentSTA",
            IsBackground = true
        };
        thread.SetApartmentState(ApartmentState.STA);
        thread.Start();
        return thread;
    }

    private static FormDesignModel LoadFormOrCtlFromFile(string fullPath)
    {
        var doc = ViBa7.ProjectModel.Documents.SafeFileStorage.LoadDocument(fullPath);
        var model = FormDesignParser.Parse(doc.Header ?? string.Empty);
        model.SourceFilePath = fullPath;
        model.SourceCode = !string.IsNullOrWhiteSpace(doc.Code) ? doc.Code : doc.Text;
        string? dir = Path.GetDirectoryName(fullPath);
        if (!string.IsNullOrEmpty(dir))
        {
            FormDesignParser.ResolveControlPictures(model, dir);
        }
        if (model.IsUserControl && !string.IsNullOrWhiteSpace(model.SourceCode))
        {
            model.ExposedProperties = UserControlPropertyExtractor.ExtractProperties(model.SourceCode);
        }
        return model;
    }

    private static void RunInSta(Action testAction)
    {
        _ = s_persistentStaThread;
        var item = new StaWorkItem { Action = testAction };
        s_staQueue.Add(item);
        Assert.True(item.Completed.Wait(TimeSpan.FromSeconds(30)), "La prueba STA superó el límite de tiempo (posible bloqueo GDI+/COM).");
        item.Completed.Dispose();
        if (item.Exception != null)
        {
            throw new AggregateException("Excepción dentro del hilo STA", item.Exception);
        }
    }

    [Fact]
    public void GdiBackedSurface_CreatesValidDibAndDisarmsLaVolpeManageGdiToken()
    {
        if (!OperatingSystem.IsWindows()) return;

        RunInSta(() =>
        {
            using var surface = new GdiBackedSurface(120, 80, windowless: true);
            Assert.NotEqual(IntPtr.Zero, surface.Hdc);
            Assert.NotEqual(IntPtr.Zero, surface.ContainerHwnd);
            Assert.Equal(IntPtr.Zero, surface.Hwnd);

            // Ejecutar la lógica exacta de ManageGDIToken (búsqueda de ventana hija Static "GDI+Safe Patch")
            const string vbCode = """
                Private Declare Function GetParent Lib "user32.dll" (ByVal hwnd As Long) As Long
                Private Declare Function GetWindow Lib "user32.dll" (ByVal hwnd As Long, ByVal wCmd As Long) As Long
                Private Declare Function FindWindowEx Lib "user32.dll" Alias "FindWindowExA" (ByVal hWnd1 As Long, ByVal hWnd2 As Long, ByVal lpsz1 As String, ByVal lpsz2 As String) As Long
                Private Const GW_OWNER As Long = 4

                Public Function CheckSafePatch(ByVal projectHwnd As Long) As Long
                    Dim h As Long
                    Do
                        h = GetParent(projectHwnd)
                        If Not h = 0& Then projectHwnd = h
                    Loop Until h = 0&
                    Do
                        h = GetWindow(projectHwnd, GW_OWNER)
                        If Not h = 0& Then projectHwnd = h
                    Loop Until h = 0&
                    CheckSafePatch = FindWindowEx(projectHwnd, 0&, "Static", "GDI+Safe Patch")
                End Function
                """;

            var host = new LiveExecutionHost();
            host.LoadSourceCode(vbCode, "ModTest");
            var (handled, res) = host.InvokeProcedureWithResult(
                "CheckSafePatch",
                "ModTest",
                VbValue.FromLong((int)surface.ContainerHwnd));

            Assert.True(handled);
            Assert.NotEqual(0, res.AsLong());
        });
    }

    [Fact]
    public void VbNativeDeclareDispatcher_ExecutesRealGdiPlusArcsAndUnicodeStrPtr()
    {
        if (!OperatingSystem.IsWindows() || IntPtr.Size != 4) return;

        RunInSta(() =>
        {
            const string ctlSource = """
                VERSION 5.00
                Begin VB.UserControl ucGdiPlusMini
                   BackStyle       =   0  'Transparent
                   ClientHeight    =   1500
                   ClientWidth     =   1500
                   ScaleHeight     =   100
                   ScaleMode       =   3  'Pixel
                   ScaleWidth      =   100
                   Windowless      =   -1  'True
                End
                Attribute VB_Name = "ucGdiPlusMini"
                Option Explicit

                Private Type RECTF
                    Left As Single
                    Top As Single
                    Width As Single
                    Height As Single
                End Type

                Private Declare Function GdipCreateFromHDC Lib "gdiplus" (ByVal hdc As Long, ByRef graphics As Long) As Long
                Private Declare Function GdipDeleteGraphics Lib "gdiplus" (ByVal graphics As Long) As Long
                Private Declare Function GdipSetSmoothingMode Lib "gdiplus" (ByVal graphics As Long, ByVal mode As Long) As Long
                Private Declare Function GdipCreatePen1 Lib "gdiplus" (ByVal color As Long, ByVal width As Single, ByVal unit As Long, ByRef pen As Long) As Long
                Private Declare Function GdipDeletePen Lib "gdiplus" (ByVal pen As Long) As Long
                Private Declare Function GdipDrawArc Lib "gdiplus" (ByVal graphics As Long, ByVal pen As Long, ByVal x As Single, ByVal y As Single, ByVal w As Single, ByVal h As Single, ByVal startAngle As Single, ByVal sweepAngle As Single) As Long

                Private Sub UserControl_Paint()
                    Dim hGraphics As Long
                    Dim hPen As Long
                    If GdipCreateFromHDC(UserControl.hdc, hGraphics) = 0 Then
                        GdipSetSmoothingMode hGraphics, 4
                        GdipCreatePen1 &HFF0078D7, 8!, 2, hPen
                        GdipDrawArc hGraphics, hPen, 12!, 12!, 76!, 76!, -90!, 270!
                        GdipDeletePen hPen
                        GdipDeleteGraphics hGraphics
                    End If
                End Sub
                """;

            var ucModel = FormDesignParser.Parse(ctlSource);
            ucModel.SourceCode = ctlSource;

            var instCtrl = new FormDesignerControl
            {
                Name = "ucMini1",
                TypeName = "Project1.ucGdiPlusMini",
                Width = 1500,
                Height = 1500
            };

            var state = VbUserControlDesignSandbox.ExecuteDesignLifecycle(instCtrl, ucModel);
            Assert.True(state.Surface.HasRenderedBitmap);
            Assert.NotNull(state.Surface.RenderedBgraPixels);

            byte[] px = state.Surface.RenderedBgraPixels!;
            int transparentPixels = 0;
            int drawnOpaqueOrBlendedPixels = 0;
            for (int i = 0; i < px.Length; i += 4)
            {
                byte a = px[i + 3];
                if (a == 0) transparentPixels++;
                else drawnOpaqueOrBlendedPixels++;
            }

            // En un arco circular sobre superficie BackStyle=0, tanto píxeles dibujados como píxeles transparentes deben existir
            Assert.True(drawnOpaqueOrBlendedPixels > 100, $"Se esperaban >100 píxeles GDI+ dibujados, obtenidos: {drawnOpaqueOrBlendedPixels}");
            Assert.True(transparentPixels > 500, $"Se esperaban >500 píxeles de fondo transparente, obtenidos: {transparentPixels}");
        });
    }

    [Fact]
    public void VbUserControlInstance_IsolatesMultipleInstancesAndExecutesInternalValidators()
    {
        if (!OperatingSystem.IsWindows()) return;

        RunInSta(() =>
        {
            const string ctlCode = """
                VERSION 5.00
                Begin VB.UserControl ucIconValidator
                   ClientHeight    =   900
                   ClientWidth     =   1800
                   ScaleMode       =   3  'Pixel
                End
                Attribute VB_Name = "ucIconValidator"
                Option Explicit

                Private m_IconCharCode As String
                Private m_BorderWidth As Long
                Private m_InitCount As Long

                Public Property Get InitCount() As Long
                    InitCount = m_InitCount
                End Property

                Public Property Get IconCharCode() As String
                    IconCharCode = m_IconCharCode
                End Property

                Public Property Let IconCharCode(ByVal NewVal As String)
                    Dim clean As String
                    clean = UCase$(Trim$(NewVal))
                    If Left$(clean, 2) = "&H" Then clean = Mid$(clean, 3)
                    If Len(clean) = 4 Then
                        m_IconCharCode = "&H" & clean
                    Else
                        m_IconCharCode = "&HEEF2"
                    End If
                    PropertyChanged "IconCharCode"
                End Property

                Public Property Get BorderWidth() As Long
                    BorderWidth = m_BorderWidth
                End Property

                Public Property Let BorderWidth(ByVal NewVal As Long)
                    If NewVal < 1 Then
                        m_BorderWidth = 1
                    ElseIf NewVal > 20 Then
                        m_BorderWidth = 20
                    Else
                        m_BorderWidth = NewVal
                    End If
                    PropertyChanged "BorderWidth"
                End Property

                Private Sub UserControl_InitProperties()
                    m_InitCount = m_InitCount + 1
                    m_IconCharCode = "&HEEF2"
                    m_BorderWidth = 2
                End Sub

                Private Sub UserControl_ReadProperties(PropBag As PropertyBag)
                    m_IconCharCode = PropBag.ReadProperty("IconCharCode", "&HEEF2")
                    m_BorderWidth = PropBag.ReadProperty("BorderWidth", 2)
                End Sub
                """;

            var ucModel = FormDesignParser.Parse(ctlCode);
            ucModel.SourceCode = ctlCode;

            var ctrl1 = new FormDesignerControl
            {
                Name = "ucIcon1",
                TypeName = "Project1.ucIconValidator",
                Width = 1800,
                Height = 900
            };
            ctrl1.SetCustomProperty("IconCharCode", "\"&HF001\"");
            ctrl1.SetCustomProperty("BorderWidth", "5");

            var ctrl2 = new FormDesignerControl
            {
                Name = "ucIcon2",
                TypeName = "Project1.ucIconValidator",
                Width = 1800,
                Height = 900
            };
            ctrl2.SetCustomProperty("IconCharCode", "\"&HF099\"");
            ctrl2.SetCustomProperty("BorderWidth", "12");

            var inst1 = VbUserControlDesignSandbox.GetOrCreateDesignInstance(ctrl1, ucModel);
            var inst2 = VbUserControlDesignSandbox.GetOrCreateDesignInstance(ctrl2, ucModel);

            // Ciclo de vida estricto: al cargarse desde propiedades persistidas usa ReadProperties y NO dispara InitProperties
            Assert.Equal(0, inst1.GetProperty("InitCount").AsLong());
            Assert.Equal("&HF001", inst1.GetProperty("IconCharCode").AsString());
            Assert.Equal(5, inst1.GetProperty("BorderWidth").AsLong());

            Assert.Equal("&HF099", inst2.GetProperty("IconCharCode").AsString());
            Assert.Equal(12, inst2.GetProperty("BorderWidth").AsLong());

            // Editar propiedades en caliente en ctrl1: debe ejecutar validadores de Property Let sin tocar inst2
            ctrl1.SetCustomProperty("IconCharCode", "abcd");
            ctrl1.SetCustomProperty("BorderWidth", "999");
            inst1.SyncFromDesignerControl();

            Assert.Equal("&HABCD", ctrl1.GetCustomProperty("IconCharCode"));
            Assert.Equal("20", ctrl1.GetCustomProperty("BorderWidth"));
            Assert.Equal("&HF099", inst2.GetProperty("IconCharCode").AsString());
            Assert.Equal(12, inst2.GetProperty("BorderWidth").AsLong());

            // Código inválido se normaliza al fallback del validador interno
            ctrl1.SetCustomProperty("IconCharCode", "ZZ");
            inst1.SyncFromDesignerControl();
            Assert.Equal("&HEEF2", ctrl1.GetCustomProperty("IconCharCode"));
        });
    }

    [Fact]
    public void VbAmbientProvider_And_OleDesignClientSite_CloneFontAndExposeCodePageAndUIDead()
    {
        // 1. Verificar VbAmbientProvider (.ctl en Diseño, F5 y Break Mode)
        var baseFont = new FormFontDescription { Name = "Tahoma", Size = 9.0, Weight = 400 };
        var ambient = new VbAmbientProvider(
            isUserMode: false,
            displayName: "axCtrl1",
            backColor: 0xFFFFFF,
            foreColor: 0x112233,
            containerFont: baseFont);

        Assert.False(ambient.GetProperty("UserMode").AsBoolean());
        Assert.True(ambient.GetProperty("UIDead").AsBoolean()); // True en Modo Diseño
        Assert.True(ambient.GetProperty("CodePage").AsLong() > 0);

        // Clonación de StdFont en cada lectura (-703)
        var f1 = Assert.IsType<VbDynamicObject>(ambient.GetProperty("Font").RawValue);
        var f2 = Assert.IsType<VbDynamicObject>(ambient.GetProperty("Font").RawValue);
        Assert.NotSame(f1, f2);
        f1.SetProperty("Size", VbValue.FromDouble(22.0));
        Assert.Equal(9.0, f2.GetProperty("Size").AsDouble());

        // Paso a Runtime (F5) y Break Mode
        ambient.UserMode = true;
        Assert.False(ambient.GetProperty("UIDead").AsBoolean());
        ambient.IsBreakMode = true;
        Assert.True(ambient.GetProperty("UIDead").AsBoolean());

        // 2. Verificar OleDesignClientSite (OCX COM DISPIDs)
        using var ax = new DynamicActiveXControl("{00000000-0000-0000-0000-000000000000}")
        {
            IsDesignMode = true,
            AmbientBackColorOle = 0xFFFFFF
        };
        ax.ApplyProperties(new Dictionary<string, string> { ["BackColor"] = "&H0000FF&" });

        // El BackColor propio del control NO debe sobrescribir AmbientBackColorOle del contenedor
        Assert.Equal(0xFFFFFF, ax.AmbientBackColorOle);

        var site = new OleDesignClientSite(ax);
        var cpProp = typeof(OleDesignClientSite).GetProperty(nameof(OleDesignClientSite.CodePage))!;
        var dispAttr = cpProp.GetCustomAttribute<DispIdAttribute>();
        Assert.NotNull(dispAttr);
        Assert.Equal(-725, dispAttr!.Value);
        Assert.True(site.CodePage > 0);
        Assert.False(site.UIDead); // En modo diseño UIDead es False; UserMode=False + FreezeEvents gobiernan el modo diseño

        ax.IsDesignMode = false;
        Assert.False(site.UIDead);
        ax.IsBreakMode = true;
        Assert.True(site.UIDead);
    }

    [Fact]
    public void FrxResourceFile_UnwrapsVb6SafeArrayByteArrayAndPreservesCleanCaption()
    {
        // Construir bloque canónico VB6 SafeArray de Byte() UTF-16LE para "SERVTEC V3.G"
        byte[] payloadUtf16 = Encoding.Unicode.GetBytes("SERVTEC V3.G");
        byte[] safeArrayGuid =
        [
            0x00, 0x74, 0xE8, 0xB1, 0xF9, 0x01, 0xD0, 0x11,
            0xB3, 0xDE, 0x00, 0xA0, 0xC9, 0x0F, 0x27, 0x31
        ];

        using var ms = new MemoryStream();
        using (var bw = new BinaryWriter(ms))
        {
            uint blockLen = (uint)(28 + payloadUtf16.Length);
            bw.Write(blockLen);
            bw.Write(safeArrayGuid);
            bw.Write((ushort)0x0011); // VT_UI1 (Byte)
            bw.Write((ushort)1);      // cDims = 1
            bw.Write((uint)payloadUtf16.Length);
            bw.Write(0);              // lLbound = 0
            bw.Write(payloadUtf16);
        }

        byte[] frxBytes = ms.ToArray();
        byte[]? rawBlock = FrxResourceFile.ReadRawBlock(frxBytes, 0);
        Assert.NotNull(rawBlock);

        bool unwrapped = FrxResourceFile.TryUnwrapVbSafeArrayBlock(rawBlock, out byte[] cleanBytes, out ushort vt, out int lb);
        Assert.True(unwrapped);
        Assert.Equal(0x0011, vt);
        Assert.Equal(0, lb);
        Assert.Equal(payloadUtf16, cleanBytes);

        Assert.True(FrxResourceFile.TryDecodeUtf16ByteArrayProperty(cleanBytes, out string decoded));
        Assert.Equal("SERVTEC V3.G", decoded);
    }

    [Fact]
    public void ServtecTestbench_UcProgressCircular_And_AxButton_RenderRealGdiPlusAndGdiPixels()
    {
        if (!OperatingSystem.IsWindows() || IntPtr.Size != 4) return;
        string ucProgPath = Path.Combine(ServtecRoot, "UCONTROLS", "ucProgressCircular.ctl");
        string axBtnPath = Path.Combine(ServtecRoot, "UCONTROLS", "axButton.ctl");
        if (!File.Exists(ucProgPath) || !File.Exists(axBtnPath))
            return; // Omitir limpiamente si el banco externo no está montado

        RunInSta(() =>
        {
            // 1. Probar ucProgressCircular.ctl (GDI+ puro + ManageGDIToken + SafeRange + StdFont Ambient)
            var ucProgModel = LoadFormOrCtlFromFile(ucProgPath);
            var progCtrl = new FormDesignerControl
            {
                Name = "ucProgress1",
                TypeName = "ServTecnico.ucProgressCircular",
                Width = 2205,
                Height = 2130
            };
            progCtrl.SetCustomProperty("Value", "75");
            progCtrl.SetCustomProperty("PB_Border", "-1  'True");

            var progInst = VbUserControlDesignSandbox.GetOrCreateDesignInstance(
                progCtrl,
                ucProgModel,
                containerBackColorHex: "#FFFFFFFF");

            Assert.True(progInst.Surface.HasRenderedBitmap, "ucProgressCircular debe renderizar píxeles GDI+ reales sobre GdiBackedSurface.");
            Assert.Equal(75.0, progInst.GetProperty("Value").AsDouble());

            // Ráfaga de mutaciones de propiedades GDI+ (incluyendo validadores internos SafeRange 1..100 y 0..100)
            for (int v = 10; v <= 90; v += 20)
            {
                progCtrl.SetCustomProperty("Value", v.ToString());
                progCtrl.SetCustomProperty("PB_BorderWidth", "0");          // SafeRange(0, 1, 100) -> 1
                progCtrl.SetCustomProperty("CenterColor1Opacity", "350");   // SafeRange(350, 0, 100) -> 100
                progInst.SyncFromDesignerControl();
                Assert.Equal("1", progCtrl.GetCustomProperty("PB_BorderWidth"));
                Assert.Equal("100", progCtrl.GetCustomProperty("CenterColor1Opacity"));
                Assert.True(progInst.Surface.HasRenderedBitmap);
            }

            // 2. Probar axButton.ctl (AutoRedraw = True + GDI clásico FillRect/LineTo/SetPixelV/DrawTextA + ScaleX Himetric)
            var axBtnModel = LoadFormOrCtlFromFile(axBtnPath);
            var btnCtrl = new FormDesignerControl
            {
                Name = "axBtnAceptar",
                TypeName = "ServTecnico.axButton",
                Width = 2400,
                Height = 600,
                Caption = "Aceptar"
            };
            btnCtrl.SetCustomProperty("Caption", "\"Aceptar\"");
            btnCtrl.SetCustomProperty("ButtonType", "3");

            var btnState = VbUserControlDesignSandbox.ExecuteDesignLifecycle(btnCtrl, axBtnModel);
            Assert.True(btnState.Surface.HasRenderedBitmap, "axButton (AutoRedraw=True) debe conservar y extraer su bitmap GDI de 32-bpp.");
        });
    }

    [Fact]
    public void ServtecTestbench_FMDImain_UnwrapsAxLabelPlusFrxAndHandlesRapidMutationsWithoutHang()
    {
        if (!OperatingSystem.IsWindows() || IntPtr.Size != 4) return;
        string frmPath = Path.Combine(ServtecRoot, "FORMS", "FMDImain.frm");
        if (!File.Exists(frmPath))
            return;

        RunInSta(() =>
        {
            var model = LoadFormOrCtlFromFile(frmPath);
            var axLabels = model.GetAllControls()
                .Where(c => c.TypeName.Contains("axLabelPlus", StringComparison.OrdinalIgnoreCase))
                .ToList();

            Assert.NotEmpty(axLabels);

            // Verificar que los controles axLabelPlus con Caption1 en .frx hayan desenvuelto el SafeArray sin contaminar ActiveXStateBlob
            var withCaptionBytes = axLabels.FirstOrDefault(c => c.BinaryProperties.ContainsKey("Caption1"));
            Assert.NotNull(withCaptionBytes);
            Assert.Null(withCaptionBytes!.ActiveXStateBlob);
            Assert.False(
                FrxResourceFile.TryUnwrapVbSafeArrayBlock(withCaptionBytes.BinaryProperties["Caption1"], out _, out _, out _),
                "BinaryProperties['Caption1'] ya debe contener el Byte() puro sin la cabecera GUID de 28 bytes.");

            string? decodedCap1 = withCaptionBytes.GetCustomProperty("Caption1");
            Assert.False(string.IsNullOrWhiteSpace(decodedCap1));
            Assert.DoesNotContain(".frx", decodedCap1!, StringComparison.OrdinalIgnoreCase);

            // Verificar coerción booleana de comentarios .frm ('True / 'False)
            Assert.Equal(true, DynamicActiveXControl.ConvertPropertyStringToOcxType("Border", "-1  'True"));
            Assert.Equal(false, DynamicActiveXControl.ConvertPropertyStringToOcxType("HotLine", "0  'False"));

            // Si axLabelPlusX.ocx está registrado en COM x86 en este equipo, someterlo a prueba de estrés en modo Diseño
            if (ActiveXHostFactory.TryResolveClsid(withCaptionBytes.TypeName, out string clsid) &&
                ActiveXHostFactory.IsControlRegistered(clsid, out _))
            {
                using var host = ActiveXHostFactory.TryCreateHost(withCaptionBytes);
                if (host != null && host.AxControl.GetActiveXObject() != null)
                {
                    for (int i = 0; i < 15; i++)
                    {
                        host.SetLiveProperty("Caption1", $"Prueba GDI+ #{i}");
                        host.SetLiveProperty("BackColor", (uint)(0x203040 + i * 0x050505));
                        host.SyncFromDesignerModel(); // No debe re-invocar las otras ~35 propiedades sin cambios
                    }
                    Assert.False(host.AxControl.HasInitializationError);
                }
            }
        });
    }

    [Fact]
    public void ActiveXRuntimeHost_AppliesIconFontAndExposesOleContainerSiteWithoutClientSiteErrors()
    {
        if (!OperatingSystem.IsWindows() || IntPtr.Size != 4) return;
        string frmPath = Path.Combine(ServtecRoot, "FORMS", "FMDImain.frm");
        if (!File.Exists(frmPath))
            return;

        RunInSta(() =>
        {
            var model = LoadFormOrCtlFromFile(frmPath);
            var axBtn = model.GetAllControls()
                .FirstOrDefault(c => c.TypeName.Contains("axLabelPlus", StringComparison.OrdinalIgnoreCase) &&
                                     c.FontProperties.ContainsKey("IconFont"));
            Assert.NotNull(axBtn);
            Assert.Equal("IcoFont", axBtn!.FontProperties["IconFont"].Name, ignoreCase: true);

            if (!ActiveXHostFactory.TryResolveClsid(axBtn.TypeName, out string clsid) ||
                !ActiveXHostFactory.IsControlRegistered(clsid, out _))
            {
                return;
            }

            using var rtHost = ActiveXHostFactory.TryCreateRuntimeHost(axBtn);
            Assert.NotNull(rtHost);
            Assert.NotNull(rtHost!.AxControl.ContainerObject);
            Assert.NotNull(rtHost.AxControl.Extender.Parent);
            Assert.NotNull(rtHost.AxControl.Extender.Container);

            // Verificar que IOleClientSite::GetContainer retorna S_OK y un IOleContainer válido
            var oleSite = (ViBa7.ActiveXHost.Native.IOleClientSite)rtHost.AxControl.GetType()
                .GetField("_oleClientSite", BindingFlags.NonPublic | BindingFlags.Instance)!
                .GetValue(rtHost.AxControl)!;
            int hrContainer = oleSite.GetContainer(out IntPtr pContainer);
            Assert.Equal(0, hrContainer);
            Assert.NotEqual(IntPtr.Zero, pContainer);
            Marshal.Release(pContainer);

            // Inicializar control en modo ejecución (UserMode = True) y verificar que recibió IconFont ("IcoFont") y no falló
            Assert.True(rtHost.EnsureControlCreatedEarly());
            Assert.False(rtHost.AxControl.HasInitializationError);

            object? iconFontObj = rtHost.AxControl.GetPropertyValue("IconFont");
            Assert.NotNull(iconFontObj);
            object? fontName = DynamicActiveXControl.InvokeComDispatchMember(iconFontObj!, "Name");
            Assert.Equal("IcoFont", fontName?.ToString(), ignoreCase: true);
            if (Marshal.IsComObject(iconFontObj!))
            {
                Marshal.ReleaseComObject(iconFontObj);
            }

            // Verificar persistencia segura (sin Error 440 en VbPropertyBag.Write)
            Assert.True(rtHost.AxControl.SavePersistenceState(clearDirty: false));
        });
    }
}
