using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using ViBa7.ProjectModel.Designers;

namespace ViBa7.ProjectModel.Execution;

public enum VbDrawCommandKind
{
    Line,
    Box,
    Circle,
    Point,
    Text
}

public class VbCapturedDrawCommand
{
    public VbDrawCommandKind Kind { get; init; }
    public double X1 { get; init; }
    public double Y1 { get; init; }
    public double X2 { get; init; }
    public double Y2 { get; init; }
    public double CenterX { get; init; }
    public double CenterY { get; init; }
    public double RadiusX { get; init; }
    public double RadiusY { get; init; }
    public string StrokeColorHex { get; init; } = "#FF000000";
    public string ForeColorHex
    {
        get => StrokeColorHex;
        init => StrokeColorHex = value;
    }
    public string? FillColorHex { get; init; }
    public bool IsFilled { get; init; }
    public double StrokeWidth { get; init; } = 1.0;
    public int DrawStyle { get; init; }
    public string? Text { get; init; }
    public string FontName { get; init; } = "Segoe UI";
    public double FontSize { get; init; } = 8.25;
    public bool FontBold { get; init; }
    public bool FontItalic { get; init; }
    public int HorizontalAlign { get; init; } // 0=Left, 1=Center, 2=Right
    public int VerticalAlign { get; init; }   // 0=Top, 1=Center, 2=Bottom
    public bool UseBounds { get; init; }
}

public class VbUserControlRenderState
{
    public VbUserControlSurfaceProxy Surface { get; init; } = null!;
    public List<FormDesignerControl> Constituents { get; init; } = [];
    public HashSet<string> SizedByCodeNames { get; init; } = new(StringComparer.OrdinalIgnoreCase);
    public Dictionary<string, List<VbCapturedDrawCommand>> ConstituentDrawCommands { get; init; } = new(StringComparer.OrdinalIgnoreCase);
    public string? InferredCaption { get; init; }
}

/// <summary>
/// Proxy de superficie para `UserControl` y `Me` durante la ejecución de código `.ctl`
/// (tanto en vista de diseño como en ejecución en vivo).
/// Captura cambios de propiedades visuales, primitivas gráficas de VB6 (Line, Circle, PSet, Print, Cls)
/// y llamadas Win32 GDI (FillRect, RoundRect, DrawText, LineTo, etc.).
/// </summary>
public class VbUserControlSurfaceProxy : ILiveControl, IDisposable
{
    private readonly record struct VirtualBrush(string ColorHex);
    private readonly record struct VirtualPen(string ColorHex, double Width, int Style);

    private readonly Dictionary<int, object> _gdiObjects = new();
    private int _nextGdiHandle = 1000;
    private VirtualBrush _selectedBrush = new("#FFF0F0F0");
    private VirtualPen _selectedPen = new("#FF000000", 1.0, 0);
    private double _gdiCurrentX;
    private double _gdiCurrentY;
    private string _gdiTextColorHex = "#FF000000";
    private bool _disposed;

    public string Name { get; }
    public string TypeName => "UserControl";

    public GdiBackedSurface GdiSurface { get; }
    public bool Windowless { get; }
    public byte[]? RenderedBgraPixels { get; private set; }
    public int RenderedPixelWidth { get; private set; }
    public int RenderedPixelHeight { get; private set; }
    public bool HasRenderedBitmap => RenderedBgraPixels is { Length: > 0 } && RenderedPixelWidth > 0 && RenderedPixelHeight > 0;

    public int WidthTwips { get; set; }
    public int HeightTwips { get; set; }
    public int ScaleMode { get; set; } = 1; // 1 = vbTwips, 3 = vbPixels
    public double CustomScaleWidth { get; set; }
    public double CustomScaleHeight { get; set; }

    public string BackColorHex { get; set; }
    public string ForeColorHex { get; set; }
    public string FillColorHex { get; set; }
    public int FillStyle { get; set; } = 1; // 0 = Solid, 1 = Transparent
    public int DrawWidth { get; set; } = 1;
    public int DrawStyle { get; set; }
    public int BorderStyle { get; set; }
    public int BackStyle { get; set; } = 1; // 0 = Transparent, 1 = Opaque
    public string? MaskColorHex { get; set; }
    public bool Enabled { get; set; } = true;
    public bool AutoRedraw { get; set; }

    public string FontName { get; set; } = "Segoe UI";
    public double FontSize { get; set; } = 8.25;
    public bool FontBold { get; set; }
    public bool FontItalic { get; set; }
    public bool FontUnderline { get; set; }
    public bool FontStrikethrough { get; set; }
    public int FontCharset { get; set; }

    public double CurrentX { get; set; }
    public double CurrentY { get; set; }

    public VbDynamicObject FontObject { get; }
    public VbAmbientProvider AmbientProvider { get; }
    public ILiveControl AmbientObject => AmbientProvider;
    public VbDynamicObject ExtenderObject { get; }

    public List<VbCapturedDrawCommand> DrawCommands { get; } = [];
    public Action? OnRefreshRequested { get; set; }
    public Action<string>? OnPropertyChanged { get; set; }

    public double TwipsPerPixelX => 1440.0 / GdiBackedSurface.SystemDpiX;
    public double TwipsPerPixelY => 1440.0 / GdiBackedSurface.SystemDpiY;
    public double WidthPixels => Math.Max(1.0, WidthTwips / TwipsPerPixelX);
    public double HeightPixels => Math.Max(1.0, HeightTwips / TwipsPerPixelY);

    public double ScaleWidth
    {
        get
        {
            if (ScaleMode == 3) return WidthPixels;
            if (ScaleMode == 0 && CustomScaleWidth > 0) return CustomScaleWidth;
            return WidthTwips;
        }
    }

    public double ScaleHeight
    {
        get
        {
            if (ScaleMode == 3) return HeightPixels;
            if (ScaleMode == 0 && CustomScaleHeight > 0) return CustomScaleHeight;
            return HeightTwips;
        }
    }

    public VbUserControlSurfaceProxy(
        FormDesignerControl instanceCtrl,
        FormDesignModel ucModel,
        bool isRuntime = false,
        string? containerBackColorHex = null,
        string? containerForeColorHex = null,
        FormFontDescription? containerFont = null,
        IntPtr explicitContainerHwnd = default)
    {
        Name = string.IsNullOrWhiteSpace(ucModel.Name) ? "UserControl" : ucModel.Name;
        WidthTwips = instanceCtrl.Width > 0 ? instanceCtrl.Width : Math.Max(150, ucModel.ClientWidth);
        HeightTwips = instanceCtrl.Height > 0 ? instanceCtrl.Height : Math.Max(150, ucModel.ClientHeight);
        ScaleMode = (ucModel.ScaleMode.HasValue && ucModel.ScaleMode.Value != 0) ? ucModel.ScaleMode.Value : 1;

        bool isWindowless = false;
        var wlProp = ucModel.CustomProperties.FirstOrDefault(p => p.Name.Equals("Windowless", StringComparison.OrdinalIgnoreCase));
        if (wlProp != null)
        {
            string wv = wlProp.Value.Split('\'')[0].Trim();
            isWindowless = wv.Equals("-1", StringComparison.Ordinal) || wv.Equals("True", StringComparison.OrdinalIgnoreCase);
        }
        Windowless = isWindowless;

        BackColorHex = instanceCtrl.BackColorHex ?? ucModel.BackColorHex ?? "#FFF0F0F0";
        ForeColorHex = instanceCtrl.ForeColorHex ?? ucModel.ForeColorHex ?? "#FF000000";
        FillColorHex = ucModel.FillColorHex ?? "#FF000000";
        FillStyle = ucModel.FillStyle ?? 1;
        DrawWidth = Math.Max(1, ucModel.DrawWidth ?? 1);
        BorderStyle = instanceCtrl.BorderStyle ?? ucModel.BorderStyle ?? 0;
        BackStyle = instanceCtrl.GetCustomPropertyInt("BackStyle") ?? ucModel.BackStyle ?? 1;
        MaskColorHex = ucModel.MaskColorHex;
        AutoRedraw = ucModel.AutoRedraw;

        var effFont = instanceCtrl.Font ?? ucModel.Font ?? containerFont;
        FontName = !string.IsNullOrWhiteSpace(effFont?.Name) ? effFont.Name : "MS Sans Serif";
        FontSize = effFont != null && effFont.Size > 0 ? effFont.Size : 8.25;
        FontBold = effFont?.IsBold ?? false;
        FontItalic = effFont?.Italic ?? false;
        FontUnderline = effFont?.Underline ?? false;
        FontStrikethrough = effFont?.Strikethrough ?? false;
        FontCharset = effFont?.Charset ?? 0;
        _gdiTextColorHex = ForeColorHex;

        FontObject = VbAmbientProvider.CreateStdFontObject(effFont, "Font");
        SyncFontObject();

        // El Ambient hereda estrictamente del contenedor (Form o ParentControl), nunca del propio BackColor del control
        string effAmbientBackHex = containerBackColorHex
            ?? instanceCtrl.ParentControl?.BackColorHex
            ?? "#FFF0F0F0";
        string effAmbientForeHex = containerForeColorHex
            ?? instanceCtrl.ParentControl?.ForeColorHex
            ?? "#FF000000";
        var effAmbientFont = containerFont ?? instanceCtrl.ParentControl?.Font ?? effFont;
        string displayName = instanceCtrl.Index.HasValue
            ? $"{instanceCtrl.Name}({instanceCtrl.Index.Value})"
            : instanceCtrl.Name;

        AmbientProvider = new VbAmbientProvider(
            isUserMode: isRuntime,
            displayName: displayName,
            backColor: HexToVbColor(effAmbientBackHex),
            foreColor: HexToVbColor(effAmbientForeHex),
            containerFont: effAmbientFont,
            scaleUnits: ScaleMode == 3 ? "Pixel" : "Twip");

        ExtenderObject = new VbDynamicObject("Extender", "VBControlExtender");
        ExtenderObject.SetProperty("Name", VbValue.FromString(instanceCtrl.Name));
        ExtenderObject.SetProperty("Width", VbValue.FromLong(WidthTwips));
        ExtenderObject.SetProperty("Height", VbValue.FromLong(HeightTwips));
        ExtenderObject.SetProperty("Left", VbValue.FromLong(instanceCtrl.Left));
        ExtenderObject.SetProperty("Top", VbValue.FromLong(instanceCtrl.Top));
        ExtenderObject.SetProperty("Visible", VbValue.FromBoolean(instanceCtrl.Visible));
        ExtenderObject.SetProperty("Enabled", VbValue.FromBoolean(instanceCtrl.Enabled));
        ExtenderObject.SetProperty("Tag", VbValue.FromString(instanceCtrl.GetCustomPropertyString("Tag") ?? string.Empty));
        ExtenderObject.SetProperty("ToolTipText", VbValue.FromString(instanceCtrl.GetCustomPropertyString("ToolTipText") ?? string.Empty));

        int initW = Math.Max(1, (int)Math.Round(WidthPixels));
        int initH = Math.Max(1, (int)Math.Round(HeightPixels));
        GdiSurface = new GdiBackedSurface(initW, initH, Windowless, explicitContainerHwnd);
        PrepareSurfaceForPaint();
    }

    public void PrepareSurfaceForPaint()
    {
        if (_disposed) return;
        PullFromFontObject();
        int w = Math.Max(1, (int)Math.Round(WidthPixels));
        int h = Math.Max(1, (int)Math.Round(HeightPixels));
        GdiSurface.EnsureSize(w, h);
        GdiSurface.SyncFont(FontName, FontSize, FontBold, FontItalic, FontUnderline, FontStrikethrough, FontCharset);
        GdiSurface.SyncForeColor(HexToVbColor(ForeColorHex));
        int? maskVb = !string.IsNullOrWhiteSpace(MaskColorHex) ? HexToVbColor(MaskColorHex) : null;
        GdiSurface.Clear(HexToVbColor(BackColorHex), AmbientProvider.BackColor, BackStyle == 0, maskVb);
    }

    public bool CaptureRenderedSurface()
    {
        if (_disposed) return false;
        if (GdiSurface.TryExtractBgraPixels(out var bgra, out int w, out int h))
        {
            RenderedBgraPixels = bgra;
            RenderedPixelWidth = w;
            RenderedPixelHeight = h;
            return true;
        }
        RenderedBgraPixels = null;
        RenderedPixelWidth = 0;
        RenderedPixelHeight = 0;
        return false;
    }

    public void Dispose()
    {
        if (_disposed) return;
        _disposed = true;
        GdiSurface.Dispose();
    }

    private void SyncFontObject()
    {
        FontObject.SetProperty("Name", VbValue.FromString(FontName));
        FontObject.SetProperty("Size", VbValue.FromDouble(FontSize));
        FontObject.SetProperty("Bold", VbValue.FromBoolean(FontBold));
        FontObject.SetProperty("Italic", VbValue.FromBoolean(FontItalic));
        FontObject.SetProperty("Underline", VbValue.FromBoolean(FontUnderline));
        FontObject.SetProperty("Strikethrough", VbValue.FromBoolean(FontStrikethrough));
        FontObject.SetProperty("Weight", VbValue.FromInteger((short)(FontBold ? 700 : 400)));
        FontObject.SetProperty("Charset", VbValue.FromInteger((short)FontCharset));
    }

    private void PullFromFontObject()
    {
        var n = FontObject.GetProperty("Name");
        if (!n.IsEmpty && !string.IsNullOrWhiteSpace(n.AsString())) FontName = n.AsString();
        var s = FontObject.GetProperty("Size");
        if (!s.IsEmpty && s.AsDouble() > 0) FontSize = s.AsDouble();
        var b = FontObject.GetProperty("Bold");
        if (!b.IsEmpty) FontBold = b.AsBoolean();
        var i = FontObject.GetProperty("Italic");
        if (!i.IsEmpty) FontItalic = i.AsBoolean();
        var u = FontObject.GetProperty("Underline");
        if (!u.IsEmpty) FontUnderline = u.AsBoolean();
        var st = FontObject.GetProperty("Strikethrough");
        if (!st.IsEmpty) FontStrikethrough = st.AsBoolean();
        var cs = FontObject.GetProperty("Charset");
        if (!cs.IsEmpty) FontCharset = cs.AsLong();
    }

    public double ConvertScaleUnits(double value, int fromScale, int toScale, bool isX)
    {
        if (fromScale == toScale) return value;

        // 1. Convertir origen a píxeles (base 96 DPI: 15 twips/px, 2540 himetric/in)
        double px = fromScale switch
        {
            0 => isX
                ? (CustomScaleWidth > 0 ? (value / CustomScaleWidth) * WidthPixels : value / FormDesignerControl.TwipsPerPixel)
                : (CustomScaleHeight > 0 ? (value / CustomScaleHeight) * HeightPixels : value / FormDesignerControl.TwipsPerPixel),
            1 => value / FormDesignerControl.TwipsPerPixel, // vbTwips
            2 => value * (96.0 / 72.0),                     // vbPoints
            3 => value,                                     // vbPixels
            4 => value * (isX ? 8.0 : 16.0),                // vbCharacters
            5 => value * 96.0,                              // vbInches
            6 => value * (96.0 / 25.4),                     // vbMillimeters
            7 => value * (96.0 / 2.54),                     // vbCentimeters
            8 => value * (96.0 / 2540.0),                   // vbHimetric (StdPicture.Width/Height)
            _ => value / FormDesignerControl.TwipsPerPixel
        };

        // 2. Convertir píxeles a destino
        return toScale switch
        {
            0 => isX
                ? (CustomScaleWidth > 0 ? (px / WidthPixels) * CustomScaleWidth : px * FormDesignerControl.TwipsPerPixel)
                : (CustomScaleHeight > 0 ? (px / HeightPixels) * CustomScaleHeight : px * FormDesignerControl.TwipsPerPixel),
            1 => px * FormDesignerControl.TwipsPerPixel,
            2 => px * (72.0 / 96.0),
            3 => px,
            4 => px / (isX ? 8.0 : 16.0),
            5 => px / 96.0,
            6 => px * (25.4 / 96.0),
            7 => px * (2.54 / 96.0),
            8 => px * (2540.0 / 96.0),
            _ => px * FormDesignerControl.TwipsPerPixel
        };
    }

    public double ToPixelsX(double coord)
    {
        if (ScaleMode == 3) return coord;
        if (ScaleMode == 2) return coord * (96.0 / 72.0);
        if (ScaleMode == 0 && CustomScaleWidth > 0) return (coord / CustomScaleWidth) * WidthPixels;
        return coord / FormDesignerControl.TwipsPerPixel;
    }

    public double ToPixelsY(double coord)
    {
        if (ScaleMode == 3) return coord;
        if (ScaleMode == 2) return coord * (96.0 / 72.0);
        if (ScaleMode == 0 && CustomScaleHeight > 0) return (coord / CustomScaleHeight) * HeightPixels;
        return coord / FormDesignerControl.TwipsPerPixel;
    }

    public static bool IsSurfacePropertyName(string propName)
    {
        return propName.ToUpperInvariant() switch
        {
            "WIDTH" or "HEIGHT" or "SCALEWIDTH" or "SCALEHEIGHT" or "SCALEMODE" or
            "BACKCOLOR" or "FORECOLOR" or "FILLCOLOR" or "FILLSTYLE" or
            "DRAWWIDTH" or "DRAWSTYLE" or "BORDERSTYLE" or "BACKSTYLE" or
            "MASKCOLOR" or "ENABLED" or "AUTOREDRAW" or
            "FONT" or "FONTNAME" or "FONTSIZE" or "FONTBOLD" or "FONTITALIC" or "FONTUNDERLINE" or "FONTSTRIKETHRU" or
            "CURRENTX" or "CURRENTY" or "HDC" or "HWND" or "CONTAINERHWND" or "AMBIENT" or "EXTENDER" => true,
            _ => false
        };
    }

    public VbValue GetProperty(string propertyName)
    {
        PullFromFontObject();
        switch (propertyName.ToUpperInvariant())
        {
            case "NAME": return VbValue.FromString(Name);
            case "WIDTH": return VbValue.FromLong(WidthTwips);
            case "HEIGHT": return VbValue.FromLong(HeightTwips);
            case "SCALEWIDTH": return VbValue.FromDouble(ScaleWidth);
            case "SCALEHEIGHT": return VbValue.FromDouble(ScaleHeight);
            case "SCALEMODE": return VbValue.FromLong(ScaleMode);
            case "BACKCOLOR": return VbValue.FromLong(HexToVbColor(BackColorHex));
            case "FORECOLOR": return VbValue.FromLong(HexToVbColor(ForeColorHex));
            case "FILLCOLOR": return VbValue.FromLong(HexToVbColor(FillColorHex));
            case "FILLSTYLE": return VbValue.FromLong(FillStyle);
            case "DRAWWIDTH": return VbValue.FromLong(DrawWidth);
            case "DRAWSTYLE": return VbValue.FromLong(DrawStyle);
            case "BORDERSTYLE": return VbValue.FromLong(BorderStyle);
            case "BACKSTYLE": return VbValue.FromLong(BackStyle);
            case "MASKCOLOR": return VbValue.FromLong(HexToVbColor(MaskColorHex ?? "#FFC0C0C0"));
            case "ENABLED": return VbValue.FromBoolean(Enabled);
            case "AUTOREDRAW": return VbValue.FromBoolean(AutoRedraw);
            case "FONT": return VbValue.FromObject(FontObject);
            case "FONTNAME": return VbValue.FromString(FontName);
            case "FONTSIZE": return VbValue.FromDouble(FontSize);
            case "FONTBOLD": return VbValue.FromBoolean(FontBold);
            case "FONTITALIC": return VbValue.FromBoolean(FontItalic);
            case "CURRENTX": return VbValue.FromDouble(CurrentX);
            case "CURRENTY": return VbValue.FromDouble(CurrentY);
            case "HDC": return VbValue.FromLong(GdiSurface.Hdc != IntPtr.Zero ? (int)GdiSurface.Hdc : 101);
            case "HWND": return VbValue.FromLong(Windowless ? 0 : (GdiSurface.Hwnd != IntPtr.Zero ? (int)GdiSurface.Hwnd : 202));
            case "CONTAINERHWND": return VbValue.FromLong((int)GdiSurface.ContainerHwnd);
            case "AMBIENT": return VbValue.FromObject(AmbientProvider);
            case "EXTENDER": return VbValue.FromObject(ExtenderObject);
            case "TWIPSPERPIXELX": return VbValue.FromLong((int)FormDesignerControl.TwipsPerPixel);
            case "TWIPSPERPIXELY": return VbValue.FromLong((int)FormDesignerControl.TwipsPerPixel);
            default: return VbValue.Empty;
        }
    }

    public void SetProperty(string propertyName, VbValue value)
    {
        switch (propertyName.ToUpperInvariant())
        {
            case "WIDTH":
                WidthTwips = Math.Max(15, value.AsLong());
                break;
            case "HEIGHT":
                HeightTwips = Math.Max(15, value.AsLong());
                break;
            case "SCALEMODE":
                ScaleMode = value.AsLong();
                break;
            case "SCALEWIDTH":
                ScaleMode = 0;
                CustomScaleWidth = Math.Max(1.0, value.AsDouble());
                break;
            case "SCALEHEIGHT":
                ScaleMode = 0;
                CustomScaleHeight = Math.Max(1.0, value.AsDouble());
                break;
            case "BACKCOLOR":
                BackColorHex = VbColorToHex(value, BackColorHex);
                break;
            case "FORECOLOR":
                ForeColorHex = VbColorToHex(value, ForeColorHex);
                _gdiTextColorHex = ForeColorHex;
                break;
            case "FILLCOLOR":
                FillColorHex = VbColorToHex(value, FillColorHex);
                break;
            case "FILLSTYLE":
                FillStyle = value.AsLong();
                break;
            case "DRAWWIDTH":
                DrawWidth = Math.Max(1, value.AsLong());
                break;
            case "DRAWSTYLE":
                DrawStyle = value.AsLong();
                break;
            case "BORDERSTYLE":
                BorderStyle = value.AsLong();
                break;
            case "BACKSTYLE":
                BackStyle = value.AsLong();
                break;
            case "MASKCOLOR":
                MaskColorHex = VbColorToHex(value, MaskColorHex ?? "#FFC0C0C0");
                break;
            case "ENABLED":
                Enabled = value.AsBoolean();
                break;
            case "AUTOREDRAW":
                AutoRedraw = value.AsBoolean();
                break;
            case "FONT":
                if (value.RawValue is VbDynamicObject dynFont)
                {
                    var fn = dynFont.GetProperty("Name");
                    if (!fn.IsEmpty && !string.IsNullOrWhiteSpace(fn.AsString())) FontName = fn.AsString();
                    var fs = dynFont.GetProperty("Size");
                    if (!fs.IsEmpty && fs.AsDouble() > 0) FontSize = fs.AsDouble();
                    var fb = dynFont.GetProperty("Bold");
                    if (!fb.IsEmpty) FontBold = fb.AsBoolean();
                    var fi = dynFont.GetProperty("Italic");
                    if (!fi.IsEmpty) FontItalic = fi.AsBoolean();
                    SyncFontObject();
                }
                break;
            case "FONTNAME":
                FontName = value.AsString();
                SyncFontObject();
                break;
            case "FONTSIZE":
                if (value.AsDouble() > 0) FontSize = value.AsDouble();
                SyncFontObject();
                break;
            case "FONTBOLD":
                FontBold = value.AsBoolean();
                SyncFontObject();
                break;
            case "FONTITALIC":
                FontItalic = value.AsBoolean();
                SyncFontObject();
                break;
            case "CURRENTX":
                CurrentX = value.AsDouble();
                break;
            case "CURRENTY":
                CurrentY = value.AsDouble();
                break;
        }
    }

    public VbValue InvokeMethod(string methodName, VbValue[] args)
    {
        PullFromFontObject();
        string upper = methodName.Trim().ToUpperInvariant();
        switch (upper)
        {
            case "__HASSURFACEPROPERTY":
                return args.Length > 0 ? VbValue.FromBoolean(IsSurfacePropertyName(args[0].AsString())) : VbValue.False;

            case "CLS":
                DrawCommands.Clear();
                CurrentX = 0;
                CurrentY = 0;
                PrepareSurfaceForPaint();
                return VbValue.FromLong(0);

            case "SIZE":
                if (args.Length >= 1 && !args[0].IsEmpty) WidthTwips = Math.Max(15, args[0].AsLong());
                if (args.Length >= 2 && !args[1].IsEmpty) HeightTwips = Math.Max(15, args[1].AsLong());
                GdiSurface.EnsureSize(Math.Max(1, (int)Math.Round(WidthPixels)), Math.Max(1, (int)Math.Round(HeightPixels)));
                return VbValue.FromLong(0);

            case "REFRESH" or "REDRAW":
                OnRefreshRequested?.Invoke();
                return VbValue.FromLong(0);

            case "CANPROPERTYCHANGE":
                return VbValue.True;

            case "PROPERTYCHANGED":
                if (args.Length >= 1)
                {
                    OnPropertyChanged?.Invoke(args[0].AsString());
                }
                return VbValue.FromLong(0);

            case "TEXTWIDTH":
                if (args.Length >= 1)
                {
                    GdiSurface.SyncFont(FontName, FontSize, FontBold, FontItalic, FontUnderline, FontStrikethrough, FontCharset);
                    var (pxW, _) = GdiSurface.MeasureTextPixels(args[0].AsString());
                    return VbValue.FromDouble(ConvertScaleUnits(pxW, 3, ScaleMode, isX: true));
                }
                return VbValue.FromDouble(0);

            case "TEXTHEIGHT":
                {
                    string sample = args.Length >= 1 ? args[0].AsString() : "Ag";
                    GdiSurface.SyncFont(FontName, FontSize, FontBold, FontItalic, FontUnderline, FontStrikethrough, FontCharset);
                    var (_, pxH) = GdiSurface.MeasureTextPixels(sample);
                    return VbValue.FromDouble(ConvertScaleUnits(pxH, 3, ScaleMode, isX: false));
                }

            case "SCALEX":
                if (args.Length >= 1)
                {
                    int fromScale = args.Length >= 2 && !args[1].IsEmpty ? args[1].AsLong() : ScaleMode;
                    int toScale = args.Length >= 3 && !args[2].IsEmpty ? args[2].AsLong() : ScaleMode;
                    return VbValue.FromDouble(ConvertScaleUnits(args[0].AsDouble(), fromScale, toScale, isX: true));
                }
                return VbValue.FromDouble(0);

            case "SCALEY":
                if (args.Length >= 1)
                {
                    int fromScale = args.Length >= 2 && !args[1].IsEmpty ? args[1].AsLong() : ScaleMode;
                    int toScale = args.Length >= 3 && !args[2].IsEmpty ? args[2].AsLong() : ScaleMode;
                    return VbValue.FromDouble(ConvertScaleUnits(args[0].AsDouble(), fromScale, toScale, isX: false));
                }
                return VbValue.FromDouble(0);

            case "__VBLINE":
                if (args.Length >= 6)
                {
                    double x1 = ToPixelsX(args[0].AsDouble());
                    double y1 = ToPixelsY(args[1].AsDouble());
                    double x2 = ToPixelsX(args[2].AsDouble());
                    double y2 = ToPixelsY(args[3].AsDouble());
                    string strokeHex = !args[4].IsEmpty ? VbColorToHex(args[4], ForeColorHex) : ForeColorHex;
                    string flags = args[5].AsString().ToUpperInvariant();

                    CurrentX = args[2].AsDouble();
                    CurrentY = args[3].AsDouble();

                    if (flags is "B" or "BF")
                    {
                        bool filled = flags == "BF" || FillStyle == 0;
                        string? fillHex = flags == "BF" ? strokeHex : (FillStyle == 0 ? FillColorHex : null);
                        GdiSurface.DrawVbLineOrBox(
                            (int)Math.Round(x1),
                            (int)Math.Round(y1),
                            (int)Math.Round(x2),
                            (int)Math.Round(y2),
                            HexToVbColor(strokeHex),
                            fillHex != null ? HexToVbColor(fillHex) : null,
                            isBox: true,
                            isFilled: filled,
                            penWidth: Math.Max(1, DrawWidth));
                        DrawCommands.Add(new VbCapturedDrawCommand
                        {
                            Kind = VbDrawCommandKind.Box,
                            X1 = Math.Min(x1, x2),
                            Y1 = Math.Min(y1, y2),
                            X2 = Math.Max(x1, x2),
                            Y2 = Math.Max(y1, y2),
                            StrokeColorHex = strokeHex,
                            FillColorHex = fillHex,
                            IsFilled = filled,
                            StrokeWidth = Math.Max(1.0, DrawWidth),
                            DrawStyle = DrawStyle
                        });
                    }
                    else
                    {
                        GdiSurface.DrawVbLineOrBox(
                            (int)Math.Round(x1),
                            (int)Math.Round(y1),
                            (int)Math.Round(x2),
                            (int)Math.Round(y2),
                            HexToVbColor(strokeHex),
                            fillColorVb: null,
                            isBox: false,
                            isFilled: false,
                            penWidth: Math.Max(1, DrawWidth));
                        DrawCommands.Add(new VbCapturedDrawCommand
                        {
                            Kind = VbDrawCommandKind.Line,
                            X1 = x1,
                            Y1 = y1,
                            X2 = x2,
                            Y2 = y2,
                            StrokeColorHex = strokeHex,
                            StrokeWidth = Math.Max(1.0, DrawWidth),
                            DrawStyle = DrawStyle
                        });
                    }
                }
                return VbValue.FromLong(0);

            case "__VBCIRCLE":
                if (args.Length >= 4)
                {
                    double cx = ToPixelsX(args[0].AsDouble());
                    double cy = ToPixelsY(args[1].AsDouble());
                    double r = Math.Abs(ToPixelsX(args[2].AsDouble()));
                    string strokeHex = !args[3].IsEmpty ? VbColorToHex(args[3], ForeColorHex) : ForeColorHex;
                    GdiSurface.DrawVbCircle(
                        (int)Math.Round(cx),
                        (int)Math.Round(cy),
                        Math.Max(1, (int)Math.Round(r)),
                        HexToVbColor(strokeHex),
                        FillStyle == 0 ? HexToVbColor(FillColorHex) : null,
                        FillStyle == 0,
                        Math.Max(1, DrawWidth));
                    DrawCommands.Add(new VbCapturedDrawCommand
                    {
                        Kind = VbDrawCommandKind.Circle,
                        CenterX = cx,
                        CenterY = cy,
                        RadiusX = r,
                        RadiusY = r,
                        StrokeColorHex = strokeHex,
                        FillColorHex = FillStyle == 0 ? FillColorHex : null,
                        IsFilled = FillStyle == 0,
                        StrokeWidth = Math.Max(1.0, DrawWidth),
                        DrawStyle = DrawStyle
                    });
                }
                return VbValue.FromLong(0);

            case "__VBPSET":
                if (args.Length >= 3)
                {
                    double px = ToPixelsX(args[0].AsDouble());
                    double py = ToPixelsY(args[1].AsDouble());
                    string strokeHex = !args[2].IsEmpty ? VbColorToHex(args[2], ForeColorHex) : ForeColorHex;
                    CurrentX = args[0].AsDouble();
                    CurrentY = args[1].AsDouble();
                    GdiSurface.DrawVbPixel((int)Math.Round(px), (int)Math.Round(py), HexToVbColor(strokeHex));
                    DrawCommands.Add(new VbCapturedDrawCommand
                    {
                        Kind = VbDrawCommandKind.Point,
                        X1 = px,
                        Y1 = py,
                        StrokeColorHex = strokeHex,
                        StrokeWidth = Math.Max(1.0, DrawWidth)
                    });
                }
                return VbValue.FromLong(0);

            case "__VBPRINT":
                if (args.Length >= 1)
                {
                    string txt = args[0].AsString();
                    bool trailingSemi = args.Length >= 2 && args[1].AsBoolean();
                    double px = ToPixelsX(CurrentX);
                    double py = ToPixelsY(CurrentY);
                    DrawCommands.Add(new VbCapturedDrawCommand
                    {
                        Kind = VbDrawCommandKind.Text,
                        X1 = px,
                        Y1 = py,
                        Text = txt,
                        ForeColorHex = ForeColorHex,
                        FontName = FontName,
                        FontSize = FontSize,
                        FontBold = FontBold,
                        FontItalic = FontItalic
                    });
                    double lineHeightPx = FontSize * 1.45;
                    if (trailingSemi)
                    {
                        double advPx = txt.Length * (FontSize * 0.6);
                        CurrentX += ScaleMode == 3 ? advPx : advPx * FormDesignerControl.TwipsPerPixel;
                    }
                    else
                    {
                        CurrentX = 0;
                        CurrentY += ScaleMode == 3 ? lineHeightPx : lineHeightPx * FormDesignerControl.TwipsPerPixel;
                    }
                }
                return VbValue.FromLong(0);

            default:
                if (TryEmulateWin32Gdi(upper, args, out var gdiRes))
                {
                    return gdiRes;
                }
                return VbValue.Empty;
        }
    }

    private bool TryEmulateWin32Gdi(string upperName, VbValue[] args, out VbValue result)
    {
        result = VbValue.Empty;
        switch (upperName)
        {
            case "OLETRANSLATECOLOR":
                if (args.Length >= 3)
                {
                    string hex = VbColorToHex(args[0], "#FFF0F0F0");
                    int bgr = HexToVbColor(hex);
                    args[2] = VbValue.FromLong(bgr);
                    result = VbValue.FromLong(0);
                    return true;
                }
                break;

            case "GETSYSCOLOR":
                if (args.Length >= 1)
                {
                    int sysIdx = args[0].AsLong() & 0xFF;
                    string hex = VbColorToHex(VbValue.FromLong(unchecked((int)0x80000000) | sysIdx), "#FFF0F0F0");
                    result = VbValue.FromLong(HexToVbColor(hex));
                    return true;
                }
                break;

            case "SETRECT":
                if (args.Length >= 5 && args[0].RawValue is ILiveControl rcSet)
                {
                    rcSet.SetProperty("Left", args[1]);
                    rcSet.SetProperty("Top", args[2]);
                    rcSet.SetProperty("Right", args[3]);
                    rcSet.SetProperty("Bottom", args[4]);
                    result = VbValue.FromLong(1);
                    return true;
                }
                break;

            case "GETCLIENTRECT":
                if (args.Length >= 2 && args[1].RawValue is ILiveControl rcClient)
                {
                    rcClient.SetProperty("Left", VbValue.FromLong(0));
                    rcClient.SetProperty("Top", VbValue.FromLong(0));
                    rcClient.SetProperty("Right", VbValue.FromLong((int)Math.Round(WidthPixels)));
                    rcClient.SetProperty("Bottom", VbValue.FromLong((int)Math.Round(HeightPixels)));
                    result = VbValue.FromLong(1);
                    return true;
                }
                break;

            case "INFLATERECT":
                if (args.Length >= 3 && args[0].RawValue is ILiveControl rcInf)
                {
                    int dx = args[1].AsLong();
                    int dy = args[2].AsLong();
                    rcInf.SetProperty("Left", VbValue.FromLong(rcInf.GetProperty("Left").AsLong() - dx));
                    rcInf.SetProperty("Top", VbValue.FromLong(rcInf.GetProperty("Top").AsLong() - dy));
                    rcInf.SetProperty("Right", VbValue.FromLong(rcInf.GetProperty("Right").AsLong() + dx));
                    rcInf.SetProperty("Bottom", VbValue.FromLong(rcInf.GetProperty("Bottom").AsLong() + dy));
                    result = VbValue.FromLong(1);
                    return true;
                }
                break;

            case "OFFSETRECT":
                if (args.Length >= 3 && args[0].RawValue is ILiveControl rcOff)
                {
                    int dx = args[1].AsLong();
                    int dy = args[2].AsLong();
                    rcOff.SetProperty("Left", VbValue.FromLong(rcOff.GetProperty("Left").AsLong() + dx));
                    rcOff.SetProperty("Top", VbValue.FromLong(rcOff.GetProperty("Top").AsLong() + dy));
                    rcOff.SetProperty("Right", VbValue.FromLong(rcOff.GetProperty("Right").AsLong() + dx));
                    rcOff.SetProperty("Bottom", VbValue.FromLong(rcOff.GetProperty("Bottom").AsLong() + dy));
                    result = VbValue.FromLong(1);
                    return true;
                }
                break;

            case "CREATESOLIDBRUSH":
                if (args.Length >= 1)
                {
                    int h = _nextGdiHandle++;
                    _gdiObjects[h] = new VirtualBrush(VbColorToHex(args[0], "#FFF0F0F0"));
                    result = VbValue.FromLong(h);
                    return true;
                }
                break;

            case "CREATEPEN":
                if (args.Length >= 3)
                {
                    int h = _nextGdiHandle++;
                    _gdiObjects[h] = new VirtualPen(VbColorToHex(args[2], "#FF000000"), Math.Max(1.0, args[1].AsDouble()), args[0].AsLong());
                    result = VbValue.FromLong(h);
                    return true;
                }
                break;

            case "SELECTOBJECT":
                if (args.Length >= 2)
                {
                    int h = args[1].AsLong();
                    if (_gdiObjects.TryGetValue(h, out var obj))
                    {
                        if (obj is VirtualBrush b) _selectedBrush = b;
                        else if (obj is VirtualPen p) _selectedPen = p;
                    }
                    result = VbValue.FromLong(h);
                    return true;
                }
                break;

            case "DELETEOBJECT" or "RELEASEDC" or "SETBKMODE":
                result = VbValue.FromLong(1);
                return true;

            case "SETTEXTCOLOR":
                if (args.Length >= 2)
                {
                    _gdiTextColorHex = VbColorToHex(args[1], ForeColorHex);
                    result = VbValue.FromLong(0);
                    return true;
                }
                break;

            case "SETBKCOLOR":
                if (args.Length >= 2)
                {
                    BackColorHex = VbColorToHex(args[1], BackColorHex);
                    result = VbValue.FromLong(0);
                    return true;
                }
                break;

            case "FILLRECT":
                if (args.Length >= 3 && args[1].RawValue is ILiveControl rcFill)
                {
                    int hBrush = args[2].AsLong();
                    string fillHex = _gdiObjects.TryGetValue(hBrush, out var bObj) && bObj is VirtualBrush vb
                        ? vb.ColorHex
                        : _selectedBrush.ColorHex;
                    DrawCommands.Add(new VbCapturedDrawCommand
                    {
                        Kind = VbDrawCommandKind.Box,
                        X1 = rcFill.GetProperty("Left").AsDouble(),
                        Y1 = rcFill.GetProperty("Top").AsDouble(),
                        X2 = rcFill.GetProperty("Right").AsDouble(),
                        Y2 = rcFill.GetProperty("Bottom").AsDouble(),
                        StrokeColorHex = fillHex,
                        FillColorHex = fillHex,
                        IsFilled = true,
                        StrokeWidth = 0
                    });
                    result = VbValue.FromLong(1);
                    return true;
                }
                break;

            case "FRAMERECT":
                if (args.Length >= 3 && args[1].RawValue is ILiveControl rcFrame)
                {
                    int hBrush = args[2].AsLong();
                    string strokeHex = _gdiObjects.TryGetValue(hBrush, out var bObj) && bObj is VirtualBrush vb
                        ? vb.ColorHex
                        : _selectedPen.ColorHex;
                    DrawCommands.Add(new VbCapturedDrawCommand
                    {
                        Kind = VbDrawCommandKind.Box,
                        X1 = rcFrame.GetProperty("Left").AsDouble(),
                        Y1 = rcFrame.GetProperty("Top").AsDouble(),
                        X2 = rcFrame.GetProperty("Right").AsDouble(),
                        Y2 = rcFrame.GetProperty("Bottom").AsDouble(),
                        StrokeColorHex = strokeHex,
                        IsFilled = false,
                        StrokeWidth = 1.0
                    });
                    result = VbValue.FromLong(1);
                    return true;
                }
                break;

            case "RECTANGLE":
                if (args.Length >= 5)
                {
                    DrawCommands.Add(new VbCapturedDrawCommand
                    {
                        Kind = VbDrawCommandKind.Box,
                        X1 = args[1].AsDouble(),
                        Y1 = args[2].AsDouble(),
                        X2 = args[3].AsDouble(),
                        Y2 = args[4].AsDouble(),
                        StrokeColorHex = _selectedPen.ColorHex,
                        FillColorHex = _selectedBrush.ColorHex,
                        IsFilled = true,
                        StrokeWidth = _selectedPen.Width
                    });
                    result = VbValue.FromLong(1);
                    return true;
                }
                break;

            case "ROUNDRECT":
                if (args.Length >= 7)
                {
                    DrawCommands.Add(new VbCapturedDrawCommand
                    {
                        Kind = VbDrawCommandKind.Box,
                        X1 = args[1].AsDouble(),
                        Y1 = args[2].AsDouble(),
                        X2 = args[3].AsDouble(),
                        Y2 = args[4].AsDouble(),
                        RadiusX = args[5].AsDouble() / 2.0,
                        RadiusY = args[6].AsDouble() / 2.0,
                        StrokeColorHex = _selectedPen.ColorHex,
                        FillColorHex = _selectedBrush.ColorHex,
                        IsFilled = true,
                        StrokeWidth = _selectedPen.Width
                    });
                    result = VbValue.FromLong(1);
                    return true;
                }
                break;

            case "ELLIPSE":
                if (args.Length >= 5)
                {
                    double x1 = args[1].AsDouble();
                    double y1 = args[2].AsDouble();
                    double x2 = args[3].AsDouble();
                    double y2 = args[4].AsDouble();
                    DrawCommands.Add(new VbCapturedDrawCommand
                    {
                        Kind = VbDrawCommandKind.Circle,
                        CenterX = (x1 + x2) / 2.0,
                        CenterY = (y1 + y2) / 2.0,
                        RadiusX = Math.Abs(x2 - x1) / 2.0,
                        RadiusY = Math.Abs(y2 - y1) / 2.0,
                        StrokeColorHex = _selectedPen.ColorHex,
                        FillColorHex = _selectedBrush.ColorHex,
                        IsFilled = true,
                        StrokeWidth = _selectedPen.Width
                    });
                    result = VbValue.FromLong(1);
                    return true;
                }
                break;

            case "MOVETOEX":
                if (args.Length >= 3)
                {
                    _gdiCurrentX = args[1].AsDouble();
                    _gdiCurrentY = args[2].AsDouble();
                    result = VbValue.FromLong(1);
                    return true;
                }
                break;

            case "LINETO":
                if (args.Length >= 3)
                {
                    double nx = args[1].AsDouble();
                    double ny = args[2].AsDouble();
                    DrawCommands.Add(new VbCapturedDrawCommand
                    {
                        Kind = VbDrawCommandKind.Line,
                        X1 = _gdiCurrentX,
                        Y1 = _gdiCurrentY,
                        X2 = nx,
                        Y2 = ny,
                        StrokeColorHex = _selectedPen.ColorHex,
                        StrokeWidth = _selectedPen.Width,
                        DrawStyle = _selectedPen.Style
                    });
                    _gdiCurrentX = nx;
                    _gdiCurrentY = ny;
                    result = VbValue.FromLong(1);
                    return true;
                }
                break;

            case "DRAWTEXT" or "DRAWTEXTA" or "DRAWTEXTW":
                if (args.Length >= 5 && args[3].RawValue is ILiveControl rcText)
                {
                    string txt = args[1].AsString();
                    int flags = args[4].AsLong();
                    int hAlign = (flags & 0x02) != 0 ? 2 : ((flags & 0x01) != 0 ? 1 : 0);
                    int vAlign = (flags & 0x08) != 0 ? 2 : ((flags & 0x04) != 0 ? 1 : 0);
                    DrawCommands.Add(new VbCapturedDrawCommand
                    {
                        Kind = VbDrawCommandKind.Text,
                        X1 = rcText.GetProperty("Left").AsDouble(),
                        Y1 = rcText.GetProperty("Top").AsDouble(),
                        X2 = rcText.GetProperty("Right").AsDouble(),
                        Y2 = rcText.GetProperty("Bottom").AsDouble(),
                        Text = txt,
                        ForeColorHex = _gdiTextColorHex,
                        FontName = FontName,
                        FontSize = FontSize,
                        FontBold = FontBold,
                        FontItalic = FontItalic,
                        HorizontalAlign = hAlign,
                        VerticalAlign = vAlign,
                        UseBounds = true
                    });
                    result = VbValue.FromLong((int)(FontSize * 1.5));
                    return true;
                }
                break;

            case "TEXTOUT" or "TEXTOUTA" or "TEXTOUTW":
                if (args.Length >= 4)
                {
                    DrawCommands.Add(new VbCapturedDrawCommand
                    {
                        Kind = VbDrawCommandKind.Text,
                        X1 = args[1].AsDouble(),
                        Y1 = args[2].AsDouble(),
                        Text = args[3].AsString(),
                        ForeColorHex = _gdiTextColorHex,
                        FontName = FontName,
                        FontSize = FontSize,
                        FontBold = FontBold,
                        FontItalic = FontItalic
                    });
                    result = VbValue.FromLong(1);
                    return true;
                }
                break;

            case "DRAWEDGE":
                if (args.Length >= 2 && args[1].RawValue is ILiveControl rcEdge)
                {
                    DrawCommands.Add(new VbCapturedDrawCommand
                    {
                        Kind = VbDrawCommandKind.Box,
                        X1 = rcEdge.GetProperty("Left").AsDouble(),
                        Y1 = rcEdge.GetProperty("Top").AsDouble(),
                        X2 = rcEdge.GetProperty("Right").AsDouble(),
                        Y2 = rcEdge.GetProperty("Bottom").AsDouble(),
                        StrokeColorHex = "#FF808080",
                        IsFilled = false,
                        StrokeWidth = 1.0
                    });
                    result = VbValue.FromLong(1);
                    return true;
                }
                break;
        }
        return false;
    }

    public static string VbColorToHex(VbValue val, string fallback = "#FFF0F0F0")
    {
        if (val.IsEmpty || val.IsNull) return fallback;
        if (val.VarType == VbVarType.String)
        {
            string s = val.AsString().Trim();
            if (s.StartsWith('#')) return s;
            var parsed = ParseVb6ColorString(s);
            if (!string.IsNullOrEmpty(parsed)) return parsed;
        }
        int raw = val.AsLong();
        if ((raw & 0x80000000) != 0)
        {
            string sysHex = $"&H{(uint)raw:X8}&";
            return ParseVb6ColorString(sysHex) ?? fallback;
        }
        byte r = (byte)(raw & 0xFF);
        byte g = (byte)((raw >> 8) & 0xFF);
        byte b = (byte)((raw >> 16) & 0xFF);
        return $"#FF{r:X2}{g:X2}{b:X2}";
    }

    public static string? ParseVb6ColorString(string? rawColor)
    {
        if (string.IsNullOrWhiteSpace(rawColor)) return null;
        string c = rawColor.Trim();
        if (c.StartsWith('#')) return c;
        if (c.StartsWith("&H", StringComparison.OrdinalIgnoreCase))
        {
            string hex = c[2..].TrimEnd('&');
            if (uint.TryParse(hex, NumberStyles.HexNumber, CultureInfo.InvariantCulture, out uint val))
            {
                if ((val & 0x80000000u) != 0)
                {
                    return (val & 0xFF) switch
                    {
                        0x05 => "#FFFFFFFF", // Window
                        0x08 => "#FF000000", // WindowText
                        0x0D => "#FF0078D7", // Highlight
                        0x0E => "#FFFFFFFF", // HighlightText
                        0x0F => "#FFF0F0F0", // ButtonFace
                        0x10 => "#FFA0A0A0", // ButtonShadow
                        0x11 => "#FF6D6D6D", // GrayText
                        0x12 => "#FF000000", // ButtonText
                        0x14 => "#FFFFFFFF", // ButtonHighlight
                        0x15 => "#FF696969", // 3DDKShadow
                        0x16 => "#FFE3E3E3", // 3DLight
                        0x18 => "#FFFFFFE1", // InfoBackground
                        _ => "#FFF0F0F0"
                    };
                }
                byte r = (byte)(val & 0xFF);
                byte g = (byte)((val >> 8) & 0xFF);
                byte b = (byte)((val >> 16) & 0xFF);
                return $"#FF{r:X2}{g:X2}{b:X2}";
            }
        }
        if (int.TryParse(c, NumberStyles.Integer, CultureInfo.InvariantCulture, out int decVal))
        {
            byte r = (byte)(decVal & 0xFF);
            byte g = (byte)((decVal >> 8) & 0xFF);
            byte b = (byte)((decVal >> 16) & 0xFF);
            return $"#FF{r:X2}{g:X2}{b:X2}";
        }
        return null;
    }

    public static int HexToVbColor(string? hex)
    {
        if (string.IsNullOrWhiteSpace(hex)) return 0xF0F0F0;
        string parsed = ParseVb6ColorString(hex) ?? hex;
        string clean = parsed.TrimStart('#');
        if (clean.Length == 8) clean = clean[2..];
        if (clean.Length == 6 &&
            byte.TryParse(clean[0..2], NumberStyles.HexNumber, CultureInfo.InvariantCulture, out byte r) &&
            byte.TryParse(clean[2..4], NumberStyles.HexNumber, CultureInfo.InvariantCulture, out byte g) &&
            byte.TryParse(clean[4..6], NumberStyles.HexNumber, CultureInfo.InvariantCulture, out byte b))
        {
            return (b << 16) | (g << 8) | r;
        }
        return 0xF0F0F0;
    }
}

/// <summary>
/// Proxy en tiempo de diseño para controles constituyentes de un UserControl.
/// </summary>
public class VbDesignTimeControlProxy : ILiveControl
{
    private readonly FormDesignerControl _ctrl;
    private readonly VbUserControlSurfaceProxy _surface;
    public VbDynamicObject FontObject { get; }
    public bool WasMovedOrSizedByCode { get; private set; }
    public List<VbCapturedDrawCommand> DrawCommands { get; } = [];

    public string Name => _ctrl.Name;
    public string TypeName => _ctrl.DisplayType;

    public VbDesignTimeControlProxy(FormDesignerControl ctrl, VbUserControlSurfaceProxy surface)
    {
        _ctrl = ctrl;
        _surface = surface;
        _ctrl.Font ??= new FormFontDescription();
        FontObject = new VbDynamicObject("Font", "StdFont");
        FontObject.SetProperty("Name", VbValue.FromString(_ctrl.Font.Name));
        FontObject.SetProperty("Size", VbValue.FromDouble(_ctrl.Font.Size));
        FontObject.SetProperty("Bold", VbValue.FromBoolean(_ctrl.Font.IsBold));
        FontObject.SetProperty("Italic", VbValue.FromBoolean(_ctrl.Font.Italic));
        FontObject.SetProperty("Underline", VbValue.FromBoolean(_ctrl.Font.Underline));
    }

    private int ToTwips(double unitValue)
    {
        if (_surface.ScaleMode == 3)
            return (int)Math.Round(unitValue * FormDesignerControl.TwipsPerPixel);
        return (int)Math.Round(unitValue);
    }

    private double FromTwips(int twipsValue)
    {
        if (_surface.ScaleMode == 3)
            return twipsValue / FormDesignerControl.TwipsPerPixel;
        return twipsValue;
    }

    private void PullFont()
    {
        _ctrl.Font ??= new FormFontDescription();
        var n = FontObject.GetProperty("Name");
        if (!n.IsEmpty && !string.IsNullOrWhiteSpace(n.AsString())) _ctrl.Font.Name = n.AsString();
        var s = FontObject.GetProperty("Size");
        if (!s.IsEmpty && s.AsDouble() > 0) _ctrl.Font.Size = s.AsDouble();
        var b = FontObject.GetProperty("Bold");
        if (!b.IsEmpty) _ctrl.Font.Weight = b.AsBoolean() ? 700 : 400;
        var i = FontObject.GetProperty("Italic");
        if (!i.IsEmpty) _ctrl.Font.Italic = i.AsBoolean();
        var u = FontObject.GetProperty("Underline");
        if (!u.IsEmpty) _ctrl.Font.Underline = u.AsBoolean();
    }

    public VbValue GetProperty(string propertyName)
    {
        PullFont();
        switch (propertyName.ToUpperInvariant())
        {
            case "NAME": return VbValue.FromString(_ctrl.Name);
            case "CAPTION": return VbValue.FromString(_ctrl.Caption ?? string.Empty);
            case "TEXT": return VbValue.FromString(_ctrl.Text ?? _ctrl.Caption ?? string.Empty);
            case "VALUE": return VbValue.FromLong(_ctrl.GetCustomPropertyInt("Value") ?? (_ctrl.Checked ? 1 : 0));
            case "ENABLED": return VbValue.FromBoolean(_ctrl.Enabled);
            case "VISIBLE": return VbValue.FromBoolean(_ctrl.Visible);
            case "LEFT": return VbValue.FromDouble(FromTwips(_ctrl.Left));
            case "TOP": return VbValue.FromDouble(FromTwips(_ctrl.Top));
            case "WIDTH": return VbValue.FromDouble(FromTwips(_ctrl.Width));
            case "HEIGHT": return VbValue.FromDouble(FromTwips(_ctrl.Height));
            case "SCALEWIDTH": return VbValue.FromDouble(FromTwips(_ctrl.Width));
            case "SCALEHEIGHT": return VbValue.FromDouble(FromTwips(_ctrl.Height));
            case "X1": return VbValue.FromDouble(FromTwips(_ctrl.GetCustomPropertyInt("X1") ?? _ctrl.Left));
            case "Y1": return VbValue.FromDouble(FromTwips(_ctrl.GetCustomPropertyInt("Y1") ?? _ctrl.Top));
            case "X2": return VbValue.FromDouble(FromTwips(_ctrl.GetCustomPropertyInt("X2") ?? (_ctrl.Left + _ctrl.Width)));
            case "Y2": return VbValue.FromDouble(FromTwips(_ctrl.GetCustomPropertyInt("Y2") ?? (_ctrl.Top + _ctrl.Height)));
            case "BACKCOLOR": return VbValue.FromLong(VbUserControlSurfaceProxy.HexToVbColor(_ctrl.BackColorHex));
            case "FORECOLOR": return VbValue.FromLong(VbUserControlSurfaceProxy.HexToVbColor(_ctrl.ForeColorHex ?? "#FF000000"));
            case "FILLCOLOR":
                {
                    var fc = _ctrl.GetCustomProperty("FillColor");
                    return !string.IsNullOrWhiteSpace(fc)
                        ? VbValue.FromLong(VbUserControlSurfaceProxy.HexToVbColor(fc))
                        : VbValue.FromLong(0);
                }
            case "BORDERCOLOR":
                {
                    var bc = _ctrl.GetCustomProperty("BorderColor");
                    return !string.IsNullOrWhiteSpace(bc)
                        ? VbValue.FromLong(VbUserControlSurfaceProxy.HexToVbColor(bc))
                        : VbValue.FromLong(0);
                }
            case "FILLSTYLE": return VbValue.FromLong(_ctrl.GetCustomPropertyInt("FillStyle") ?? 1);
            case "BORDERWIDTH": return VbValue.FromLong(_ctrl.GetCustomPropertyInt("BorderWidth") ?? 1);
            case "BORDERSTYLE": return VbValue.FromLong(_ctrl.BorderStyle ?? _ctrl.GetCustomPropertyInt("BorderStyle") ?? 1);
            case "BACKSTYLE": return VbValue.FromLong(_ctrl.GetCustomPropertyInt("BackStyle") ?? 1);
            case "APPEARANCE": return VbValue.FromLong(_ctrl.GetCustomPropertyInt("Appearance") ?? 1);
            case "SHAPE": return VbValue.FromLong(_ctrl.GetCustomPropertyInt("Shape") ?? 0);
            case "ALIGNMENT": return VbValue.FromLong(_ctrl.Alignment ?? 0);
            case "STYLE": return VbValue.FromLong(_ctrl.Style);
            case "FONT": return VbValue.FromObject(FontObject);
            case "FONTNAME": return VbValue.FromString(_ctrl.Font?.Name ?? "MS Sans Serif");
            case "FONTSIZE": return VbValue.FromDouble(_ctrl.Font?.Size ?? 8.25);
            case "FONTBOLD": return VbValue.FromBoolean(_ctrl.Font?.IsBold ?? false);
            case "FONTITALIC": return VbValue.FromBoolean(_ctrl.Font?.Italic ?? false);
            case "FONTUNDERLINE": return VbValue.FromBoolean(_ctrl.Font?.Underline ?? false);
            case "TAG": return VbValue.FromString(_ctrl.GetCustomPropertyString("Tag") ?? string.Empty);
            case "TOOLTIPTEXT": return VbValue.FromString(_ctrl.GetCustomPropertyString("ToolTipText") ?? string.Empty);
            default:
                {
                    var customRaw = _ctrl.GetCustomProperty(propertyName);
                    return customRaw != null ? VbValue.FromString(customRaw) : VbValue.Empty;
                }
        }
    }

    public void SetProperty(string propertyName, VbValue value)
    {
        _ctrl.Font ??= new FormFontDescription();
        switch (propertyName.ToUpperInvariant())
        {
            case "CAPTION":
                _ctrl.Caption = value.AsString();
                break;
            case "TEXT":
                _ctrl.Text = value.AsString();
                if (string.IsNullOrEmpty(_ctrl.Caption)) _ctrl.Caption = value.AsString();
                break;
            case "VALUE":
                _ctrl.SetCustomProperty("Value", value.AsLong().ToString(CultureInfo.InvariantCulture));
                _ctrl.Checked = value.AsLong() != 0;
                break;
            case "ENABLED":
                _ctrl.Enabled = value.AsBoolean();
                break;
            case "VISIBLE":
                _ctrl.Visible = value.AsBoolean();
                break;
            case "LEFT":
                _ctrl.Left = ToTwips(value.AsDouble());
                WasMovedOrSizedByCode = true;
                break;
            case "TOP":
                _ctrl.Top = ToTwips(value.AsDouble());
                WasMovedOrSizedByCode = true;
                break;
            case "WIDTH":
                _ctrl.Width = Math.Max(0, ToTwips(value.AsDouble()));
                WasMovedOrSizedByCode = true;
                break;
            case "HEIGHT":
                _ctrl.Height = Math.Max(0, ToTwips(value.AsDouble()));
                WasMovedOrSizedByCode = true;
                break;
            case "X1":
                _ctrl.SetCustomProperty("X1", ToTwips(value.AsDouble()).ToString(CultureInfo.InvariantCulture));
                UpdateLineBounds();
                WasMovedOrSizedByCode = true;
                break;
            case "Y1":
                _ctrl.SetCustomProperty("Y1", ToTwips(value.AsDouble()).ToString(CultureInfo.InvariantCulture));
                UpdateLineBounds();
                WasMovedOrSizedByCode = true;
                break;
            case "X2":
                _ctrl.SetCustomProperty("X2", ToTwips(value.AsDouble()).ToString(CultureInfo.InvariantCulture));
                UpdateLineBounds();
                WasMovedOrSizedByCode = true;
                break;
            case "Y2":
                _ctrl.SetCustomProperty("Y2", ToTwips(value.AsDouble()).ToString(CultureInfo.InvariantCulture));
                UpdateLineBounds();
                WasMovedOrSizedByCode = true;
                break;
            case "BACKCOLOR":
                _ctrl.BackColorHex = VbUserControlSurfaceProxy.VbColorToHex(value, _ctrl.BackColorHex ?? "#FFF0F0F0");
                break;
            case "FORECOLOR":
                _ctrl.ForeColorHex = VbUserControlSurfaceProxy.VbColorToHex(value, _ctrl.ForeColorHex ?? "#FF000000");
                break;
            case "FILLCOLOR":
                _ctrl.SetCustomProperty("FillColor", VbUserControlSurfaceProxy.VbColorToHex(value, "#FF000000"));
                break;
            case "BORDERCOLOR":
                _ctrl.SetCustomProperty("BorderColor", VbUserControlSurfaceProxy.VbColorToHex(value, "#FF000000"));
                break;
            case "FILLSTYLE":
                _ctrl.SetCustomProperty("FillStyle", value.AsLong().ToString(CultureInfo.InvariantCulture));
                break;
            case "BORDERWIDTH":
                _ctrl.SetCustomProperty("BorderWidth", Math.Max(1, value.AsLong()).ToString(CultureInfo.InvariantCulture));
                break;
            case "BORDERSTYLE":
                _ctrl.BorderStyle = value.AsLong();
                _ctrl.SetCustomProperty("BorderStyle", value.AsLong().ToString(CultureInfo.InvariantCulture));
                break;
            case "BACKSTYLE":
                _ctrl.SetCustomProperty("BackStyle", value.AsLong().ToString(CultureInfo.InvariantCulture));
                break;
            case "APPEARANCE":
                _ctrl.SetCustomProperty("Appearance", value.AsLong().ToString(CultureInfo.InvariantCulture));
                break;
            case "SHAPE":
                _ctrl.SetCustomProperty("Shape", value.AsLong().ToString(CultureInfo.InvariantCulture));
                break;
            case "ALIGNMENT":
                _ctrl.Alignment = value.AsLong();
                break;
            case "STYLE":
                _ctrl.Style = value.AsLong();
                break;
            case "FONTNAME":
                _ctrl.Font.Name = value.AsString();
                FontObject.SetProperty("Name", value);
                break;
            case "FONTSIZE":
                if (value.AsDouble() > 0) _ctrl.Font.Size = value.AsDouble();
                FontObject.SetProperty("Size", value);
                break;
            case "FONTBOLD":
                _ctrl.Font.Weight = value.AsBoolean() ? 700 : 400;
                FontObject.SetProperty("Bold", value);
                break;
            case "FONTITALIC":
                _ctrl.Font.Italic = value.AsBoolean();
                FontObject.SetProperty("Italic", value);
                break;
            case "FONTUNDERLINE":
                _ctrl.Font.Underline = value.AsBoolean();
                FontObject.SetProperty("Underline", value);
                break;
            case "TAG":
                _ctrl.SetCustomProperty("Tag", value.AsString());
                break;
            default:
                _ctrl.SetCustomProperty(propertyName, value.AsString());
                break;
        }
    }

    private void UpdateLineBounds()
    {
        int? x1 = _ctrl.GetCustomPropertyInt("X1");
        int? y1 = _ctrl.GetCustomPropertyInt("Y1");
        int? x2 = _ctrl.GetCustomPropertyInt("X2");
        int? y2 = _ctrl.GetCustomPropertyInt("Y2");
        if (x1.HasValue && y1.HasValue && x2.HasValue && y2.HasValue)
        {
            _ctrl.Left = Math.Min(x1.Value, x2.Value);
            _ctrl.Top = Math.Min(y1.Value, y2.Value);
            _ctrl.Width = Math.Max(15, Math.Abs(x2.Value - x1.Value));
            _ctrl.Height = Math.Max(15, Math.Abs(y2.Value - y1.Value));
        }
    }

    public VbValue InvokeMethod(string methodName, VbValue[] args)
    {
        PullFont();
        switch (methodName.Trim().ToUpperInvariant())
        {
            case "MOVE":
                if (args.Length >= 1 && !args[0].IsEmpty) _ctrl.Left = ToTwips(args[0].AsDouble());
                if (args.Length >= 2 && !args[1].IsEmpty) _ctrl.Top = ToTwips(args[1].AsDouble());
                if (args.Length >= 3 && !args[2].IsEmpty) _ctrl.Width = Math.Max(0, ToTwips(args[2].AsDouble()));
                if (args.Length >= 4 && !args[3].IsEmpty) _ctrl.Height = Math.Max(0, ToTwips(args[3].AsDouble()));
                WasMovedOrSizedByCode = true;
                return VbValue.FromLong(0);
            case "REFRESH" or "SETFOCUS" or "ZORDER" or "CLS" or "ADDITEM" or "CLEAR":
                return VbValue.FromLong(0);
            default:
                return VbValue.Empty;
        }
    }
}

/// <summary>
/// Ejecuta de manera segura (Sandbox) el ciclo de vida de un UserControl no compilado (.ctl)
/// para obtener el estado real de sus controles constituyentes y las primitivas dibujadas por código.
/// </summary>
public static class VbUserControlDesignSandbox
{
    private static readonly System.Runtime.CompilerServices.ConditionalWeakTable<FormDesignerControl, VbUserControlInstance> s_designInstances = new();
    private static readonly object s_cacheLock = new();

    public static VbUserControlInstance GetOrCreateDesignInstance(
        FormDesignerControl instanceCtrl,
        FormDesignModel ucModel,
        bool isRuntime = false,
        string? containerBackColorHex = null,
        string? containerForeColorHex = null,
        FormFontDescription? containerFont = null)
    {
        if (isRuntime)
        {
            var rtInstance = new VbUserControlInstance(
                instanceCtrl,
                ucModel,
                isRuntime: true,
                containerBackColorHex,
                containerForeColorHex,
                containerFont);
            rtInstance.InitializeLifecycle();
            return rtInstance;
        }

        string expectedSig = VbUserControlInstance.ComputeSourceSignature(ucModel);
        lock (s_cacheLock)
        {
            if (s_designInstances.TryGetValue(instanceCtrl, out var cached))
            {
                if (cached.LoadedSourceSignature == expectedSig)
                {
                    if (!string.IsNullOrWhiteSpace(containerBackColorHex))
                    {
                        cached.Ambient.BackColor = VbUserControlSurfaceProxy.HexToVbColor(containerBackColorHex);
                    }
                    if (!string.IsNullOrWhiteSpace(containerForeColorHex))
                    {
                        cached.Ambient.ForeColor = VbUserControlSurfaceProxy.HexToVbColor(containerForeColorHex);
                    }
                    if (containerFont != null)
                    {
                        cached.Ambient.UpdateContainerFont(containerFont);
                    }
                    cached.SyncFromDesignerControl();
                    return cached;
                }

                s_designInstances.Remove(instanceCtrl);
                cached.Dispose();
            }

            var fresh = new VbUserControlInstance(
                instanceCtrl,
                ucModel,
                isRuntime: false,
                containerBackColorHex,
                containerForeColorHex,
                containerFont);
            fresh.InitializeLifecycle(isNewToolboxInstance: false);
            s_designInstances.Add(instanceCtrl, fresh);
            return fresh;
        }
    }

    public static VbUserControlRenderState ExecuteDesignLifecycle(
        FormDesignerControl instanceCtrl,
        FormDesignModel ucModel,
        bool isRuntime = false,
        string? containerBackColorHex = null,
        string? containerForeColorHex = null,
        FormFontDescription? containerFont = null)
    {
        var instance = GetOrCreateDesignInstance(
            instanceCtrl,
            ucModel,
            isRuntime,
            containerBackColorHex,
            containerForeColorHex,
            containerFont);
        return instance.BuildRenderState();
    }

    private static void RegisterConstituentProxiesRecursive(
        IEnumerable<FormDesignerControl> controls,
        VbUserControlSurfaceProxy surface,
        VbExecutionContext context,
        List<VbDesignTimeControlProxy> allProxies)
    {
        foreach (var ctrl in controls)
        {
            var proxy = new VbDesignTimeControlProxy(ctrl, surface);
            allProxies.Add(proxy);

            if (ctrl.Index.HasValue)
            {
                if (!context.ModuleVariables.TryGetValue(ctrl.Name, out var existing) ||
                    existing.RawValue is not LiveControlArray arr)
                {
                    arr = new LiveControlArray(ctrl.Name);
                    context.ModuleVariables[ctrl.Name] = VbValue.FromObject(arr);
                }
                arr.Add(ctrl.Index.Value, proxy);
            }
            else
            {
                context.ModuleVariables[ctrl.Name] = VbValue.FromObject(proxy);
            }

            if (ctrl.Children.Count > 0)
            {
                RegisterConstituentProxiesRecursive(ctrl.Children, surface, context, allProxies);
            }
        }
    }

    private static LivePropertyBag BuildPropertyBag(
        FormDesignerControl instanceCtrl,
        FormDesignModel ucModel,
        VbExecutionContext context)
    {
        var propBag = new LivePropertyBag();

        foreach (var exp in ucModel.ExposedProperties)
        {
            if (!string.IsNullOrWhiteSpace(exp.DefaultValue))
            {
                propBag.Values[exp.Name] = ParsePropertyStringToVbValue(exp.DefaultValue, context);
            }
        }

        foreach (var cp in instanceCtrl.CustomProperties)
        {
            if (cp.IsBeginProperty) continue;
            propBag.Values[cp.Name] = ParsePropertyStringToVbValue(cp.Value, context);
        }

        if (!string.IsNullOrWhiteSpace(instanceCtrl.Caption) && !propBag.Values.ContainsKey("Caption"))
        {
            propBag.Values["Caption"] = VbValue.FromString(instanceCtrl.Caption);
        }
        if (!string.IsNullOrWhiteSpace(instanceCtrl.Text) && !propBag.Values.ContainsKey("Text"))
        {
            propBag.Values["Text"] = VbValue.FromString(instanceCtrl.Text);
        }
        if (!string.IsNullOrWhiteSpace(instanceCtrl.BackColorHex) && !propBag.Values.ContainsKey("BackColor"))
        {
            propBag.Values["BackColor"] = VbValue.FromLong(VbUserControlSurfaceProxy.HexToVbColor(instanceCtrl.BackColorHex));
        }
        if (!string.IsNullOrWhiteSpace(instanceCtrl.ForeColorHex) && !propBag.Values.ContainsKey("ForeColor"))
        {
            propBag.Values["ForeColor"] = VbValue.FromLong(VbUserControlSurfaceProxy.HexToVbColor(instanceCtrl.ForeColorHex));
        }

        return propBag;
    }

    public static VbValue ParsePropertyStringToVbValue(string rawVal, VbExecutionContext? context = null)
    {
        if (string.IsNullOrWhiteSpace(rawVal)) return VbValue.Empty;
        string v = rawVal.Trim();

        // Si no es cadena entre comillas, recortar comentario en línea de .frm (ej. `-1  'True`, `0  'False`, `3  'Pixel`)
        if (!v.StartsWith('"'))
        {
            int quoteComment = v.IndexOf('\'');
            if (quoteComment > 0)
            {
                string commentText = v[(quoteComment + 1)..].Trim();
                string beforeComment = v[..quoteComment].Trim();
                if (commentText.Equals("True", StringComparison.OrdinalIgnoreCase) && beforeComment is "-1" or "1")
                    return VbValue.True;
                if (commentText.Equals("False", StringComparison.OrdinalIgnoreCase) && beforeComment == "0")
                    return VbValue.False;
                v = beforeComment;
            }
        }

        if (v.Length >= 2 && v.StartsWith('"') && v.EndsWith('"'))
        {
            return VbValue.FromString(v[1..^1].Replace("\"\"", "\""));
        }
        if (v.Equals("True", StringComparison.OrdinalIgnoreCase))
        {
            return VbValue.True;
        }
        if (v.Equals("False", StringComparison.OrdinalIgnoreCase))
        {
            return VbValue.False;
        }
        if (v.StartsWith("&H", StringComparison.OrdinalIgnoreCase))
        {
            string hex = v[2..].TrimEnd('&');
            if (uint.TryParse(hex, NumberStyles.HexNumber, CultureInfo.InvariantCulture, out uint uVal))
            {
                return VbValue.FromLong(unchecked((int)uVal));
            }
        }
        if (int.TryParse(v, NumberStyles.Integer, CultureInfo.InvariantCulture, out int iVal))
        {
            return VbValue.FromLong(iVal);
        }
        if (double.TryParse(v, NumberStyles.Any, CultureInfo.InvariantCulture, out double dVal))
        {
            return VbValue.FromDouble(dVal);
        }
        if (context != null)
        {
            var eval = VbExpressionEvaluator.Evaluate(v, context);
            if (!eval.IsEmpty) return eval;
        }
        return VbValue.FromString(v);
    }

    private static void ApplyCustomPropertiesDirectToConstituents(
        FormDesignerControl instanceCtrl,
        List<FormDesignerControl> constituents)
    {
        string? customCaption = instanceCtrl.GetCustomPropertyString("Caption")
            ?? (!string.IsNullOrWhiteSpace(instanceCtrl.Caption) ? instanceCtrl.Caption : null);

        if (!string.IsNullOrWhiteSpace(customCaption) && constituents.Count > 0)
        {
            var primary = constituents.FirstOrDefault(c => c.DisplayType is "Label" or "CommandButton" or "CheckBox" or "OptionButton");
            if (primary != null)
            {
                primary.Caption = customCaption;
            }
        }
    }

    private static string? InferInstanceCaption(
        FormDesignerControl instanceCtrl,
        FormDesignModel ucModel,
        VbExecutionContext? context)
    {
        string? cap = instanceCtrl.GetCustomPropertyString("Caption");
        if (!string.IsNullOrWhiteSpace(cap)) return cap;

        string? txt = instanceCtrl.GetCustomPropertyString("Text");
        if (!string.IsNullOrWhiteSpace(txt)) return txt;

        if (!string.IsNullOrWhiteSpace(instanceCtrl.Caption))
            return instanceCtrl.Caption;
        if (!string.IsNullOrWhiteSpace(instanceCtrl.Text))
            return instanceCtrl.Text;

        if (context != null)
        {
            foreach (var key in new[] { "m_Caption", "m_Text", "m_sCaption", "m_strCaption", "Caption", "Text" })
            {
                if (context.ModuleVariables.TryGetValue(key, out var mv) && !mv.IsEmpty && !string.IsNullOrWhiteSpace(mv.AsString()))
                {
                    return mv.AsString();
                }
            }
        }

        var capProp = ucModel.ExposedProperties.FirstOrDefault(p =>
            p.Name.Equals("Caption", StringComparison.OrdinalIgnoreCase) ||
            p.Name.Equals("Text", StringComparison.OrdinalIgnoreCase));
        if (capProp != null && !string.IsNullOrWhiteSpace(capProp.DefaultValue))
        {
            return capProp.DefaultValue.Trim('"');
        }

        return null;
    }
}

/// <summary>
/// Emulación de PropertyBag de VB6 para UserControl_ReadProperties y UserControl_WriteProperties.
/// </summary>
public class LivePropertyBag : ILiveControl
{
    public string Name => "PropBag";
    public string TypeName => "PropertyBag";
    public Dictionary<string, VbValue> Values { get; } = new(StringComparer.OrdinalIgnoreCase);

    public VbValue GetProperty(string propertyName) =>
        Values.TryGetValue(propertyName, out var v) ? v : VbValue.Empty;

    public void SetProperty(string propertyName, VbValue value) =>
        Values[propertyName] = value;

    public VbValue InvokeMethod(string methodName, VbValue[] args)
    {
        if (methodName.Equals("ReadProperty", StringComparison.OrdinalIgnoreCase) && args.Length >= 1)
        {
            string propName = args[0].AsString();
            VbValue fallback = args.Length >= 2 ? args[1] : VbValue.Empty;
            if (Values.TryGetValue(propName, out var val) && !val.IsEmpty)
            {
                return VbPropertyBagRuntime.CoerceToDefaultType(val, fallback);
            }
            return VbPropertyBagRuntime.CoerceToDefaultType(fallback, fallback);
        }

        if (methodName.Equals("WriteProperty", StringComparison.OrdinalIgnoreCase) && args.Length >= 2)
        {
            string propName = args[0].AsString();
            Values[propName] = args[1];
            return VbValue.Empty;
        }

        return VbValue.Empty;
    }
}
