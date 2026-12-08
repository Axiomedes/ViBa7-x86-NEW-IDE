using System;
using System.Collections.Concurrent;
using System.Runtime.InteropServices;

namespace ViBa7.ProjectModel.Execution;

/// <summary>
/// Superficie gráfica Win32 real respaldada por un DIBSection BGRA de 32-bpp, un HDC compatible
/// y un HWND auxiliar opcional, además de protección de token GDI+ a nivel de proceso.
/// Permite que controles UserControl (.ctl) ejecuten APIs reales de GDI (gdi32/user32) y GDI+ (gdiplus.dll)
/// tanto en vista de diseño como en ejecución en vivo (F5).
/// </summary>
public sealed unsafe class GdiBackedSurface : IDisposable
{
    private const int WS_POPUP = unchecked((int)0x80000000);
    private const int WS_CHILD = 0x40000000;
    private const int DIB_RGB_COLORS = 0;
    private const int TRANSPARENT = 1;
    private const int PS_SOLID = 0;
    private const int NULL_BRUSH = 5;
    private const uint TransparentSentinelAlpha = 0x01000000u;

    private static readonly object s_gdiPlusLock = new();
    private static IntPtr s_gdiPlusToken;
    private static bool s_gdiPlusInitialized;
    private static double s_systemDpiX;
    private static double s_systemDpiY;

    public static double SystemDpiX
    {
        get
        {
            EnsureSystemDpiQueried();
            return s_systemDpiX;
        }
    }

    public static double SystemDpiY
    {
        get
        {
            EnsureSystemDpiQueried();
            return s_systemDpiY;
        }
    }

    private static void EnsureSystemDpiQueried()
    {
        if (s_systemDpiX > 0 && s_systemDpiY > 0) return;
        double dx = 96.0, dy = 96.0;
        if (OperatingSystem.IsWindows())
        {
            IntPtr hdc = GetDC(IntPtr.Zero);
            if (hdc != IntPtr.Zero)
            {
                try
                {
                    int lx = GetDeviceCaps(hdc, 88); // LOGPIXELSX
                    int ly = GetDeviceCaps(hdc, 90); // LOGPIXELSY
                    if (lx >= 72) dx = lx;
                    if (ly >= 72) dy = ly;
                }
                finally
                {
                    ReleaseDC(IntPtr.Zero, hdc);
                }
            }
        }
        s_systemDpiX = dx;
        s_systemDpiY = dy;
    }

    [ThreadStatic]
    private static IntPtr t_parkingContainerHwnd;

    private static readonly ConcurrentDictionary<IntPtr, IntPtr> s_safePatchByParent = new();

    private IntPtr _hdc;
    private IntPtr _dibBitmap;
    private IntPtr _oldBitmap;
    private IntPtr _bitsPtr;
    private IntPtr _hFont;
    private IntPtr _oldFont;
    private IntPtr _hwnd;
    private IntPtr _containerHwnd;

    private int _widthPx;
    private int _heightPx;
    private uint _initialPixelValue;
    private bool _isTransparentSurface;
    private uint? _maskColorRgb;
    private bool _disposed;

    public IntPtr Hdc => _hdc;
    public IntPtr Hwnd => _hwnd;
    public IntPtr ContainerHwnd => _containerHwnd;
    public int WidthPixels => _widthPx;
    public int HeightPixels => _heightPx;
    public bool Windowless { get; }

    public GdiBackedSurface(
        int widthPixels,
        int heightPixels,
        bool windowless = false,
        IntPtr explicitContainerHwnd = default)
    {
        EnsureProcessGdiPlus();

        Windowless = windowless;
        _containerHwnd = explicitContainerHwnd != IntPtr.Zero
            ? explicitContainerHwnd
            : EnsureThreadParkingContainerHwnd();

        EnsureGdiSafePatchChild(_containerHwnd);

        int w = Math.Clamp(widthPixels, 1, 4096);
        int h = Math.Clamp(heightPixels, 1, 4096);

        if (!windowless && OperatingSystem.IsWindows())
        {
            _hwnd = CreateWindowExW(
                0,
                "STATIC",
                string.Empty,
                WS_CHILD,
                0,
                0,
                w,
                h,
                _containerHwnd,
                IntPtr.Zero,
                GetModuleHandleW(null),
                IntPtr.Zero);
        }

        AllocateDib(w, h);
    }

    /// <summary>
    /// Inicializa un token global de GDI+ para el proceso de ViBa7 de modo que GDI+ permanezca vivo
    /// durante toda la sesión del IDE sin depender de thunks ASM en controles de usuario u OCX.
    /// </summary>
    public static void EnsureProcessGdiPlus()
    {
        if (!OperatingSystem.IsWindows() || s_gdiPlusInitialized)
            return;

        lock (s_gdiPlusLock)
        {
            if (s_gdiPlusInitialized)
                return;

            try
            {
                var input = new GdiplusStartupInputNative
                {
                    GdiplusVersion = 1,
                    DebugEventCallback = IntPtr.Zero,
                    SuppressBackgroundThread = 0,
                    SuppressExternalCodecs = 0
                };
                if (GdiplusStartup(out s_gdiPlusToken, ref input, IntPtr.Zero) == 0 && s_gdiPlusToken != IntPtr.Zero)
                {
                    s_gdiPlusInitialized = true;
                }
            }
            catch
            {
                // Si gdiplus.dll no está disponible, degradación limpia.
            }
        }
    }

    /// <summary>
    /// Garantiza que la ventana raíz de cualquier contenedor de controles posea la ventana hija marcador
    /// "Static" / "GDI+Safe Patch" reconocida por rutinas ManageGDIToken (LaVolpe / Leandro Ascierto),
    /// evitando la inyección de código máquina RWX y llamadas prematuras a GdiplusShutdown.
    /// </summary>
    public static IntPtr EnsureGdiSafePatchChild(IntPtr anyHwndInHierarchy)
    {
        if (!OperatingSystem.IsWindows() || anyHwndInHierarchy == IntPtr.Zero)
            return IntPtr.Zero;

        EnsureProcessGdiPlus();

        IntPtr root = ResolveRootOwnerOrParent(anyHwndInHierarchy);
        if (root == IntPtr.Zero)
            return IntPtr.Zero;

        if (s_safePatchByParent.TryGetValue(root, out IntPtr cached) && cached != IntPtr.Zero && IsWindow(cached))
            return cached;

        IntPtr existing = FindWindowExW(root, IntPtr.Zero, "Static", "GDI+Safe Patch");
        if (existing != IntPtr.Zero)
        {
            s_safePatchByParent[root] = existing;
            return existing;
        }

        IntPtr created = CreateWindowExW(
            0,
            "STATIC",
            "GDI+Safe Patch",
            WS_CHILD,
            0,
            0,
            1,
            1,
            root,
            IntPtr.Zero,
            GetModuleHandleW(null),
            IntPtr.Zero);

        if (created != IntPtr.Zero)
        {
            s_safePatchByParent[root] = created;
        }

        return created;
    }

    public static IntPtr EnsureThreadParkingContainerHwnd()
    {
        if (!OperatingSystem.IsWindows())
            return IntPtr.Zero;

        if (t_parkingContainerHwnd != IntPtr.Zero && IsWindow(t_parkingContainerHwnd))
            return t_parkingContainerHwnd;

        t_parkingContainerHwnd = CreateWindowExW(
            0,
            "STATIC",
            "ViBa7_UC_ParkingHost",
            WS_POPUP,
            -32000,
            -32000,
            400,
            400,
            IntPtr.Zero,
            IntPtr.Zero,
            GetModuleHandleW(null),
            IntPtr.Zero);

        if (t_parkingContainerHwnd != IntPtr.Zero)
        {
            EnsureGdiSafePatchChild(t_parkingContainerHwnd);
        }

        return t_parkingContainerHwnd;
    }

    private static IntPtr ResolveRootOwnerOrParent(IntPtr hwnd)
    {
        const uint GW_OWNER = 4;
        IntPtr current = hwnd;
        int guard = 0;
        while (guard++ < 32)
        {
            IntPtr parent = GetParent(current);
            if (parent == IntPtr.Zero) break;
            current = parent;
        }
        guard = 0;
        while (guard++ < 32)
        {
            IntPtr owner = GetWindow(current, GW_OWNER);
            if (owner == IntPtr.Zero) break;
            current = owner;
        }
        return current;
    }

    public void EnsureSize(int widthPixels, int heightPixels)
    {
        int w = Math.Clamp(widthPixels, 1, 4096);
        int h = Math.Clamp(heightPixels, 1, 4096);

        if (_hwnd != IntPtr.Zero && OperatingSystem.IsWindows())
        {
            MoveWindow(_hwnd, 0, 0, w, h, false);
        }

        if (w == _widthPx && h == _heightPx && _hdc != IntPtr.Zero && _bitsPtr != IntPtr.Zero)
            return;

        AllocateDib(w, h);
    }

    private void AllocateDib(int widthPx, int heightPx)
    {
        if (!OperatingSystem.IsWindows())
            return;

        ReleaseDibOnly();

        _widthPx = widthPx;
        _heightPx = heightPx;

        _hdc = CreateCompatibleDC(IntPtr.Zero);
        if (_hdc == IntPtr.Zero)
            return;

        var bmi = new BITMAPINFOHEADER_NATIVE
        {
            biSize = (uint) sizeof(BITMAPINFOHEADER_NATIVE),
            biWidth = widthPx,
            biHeight = -heightPx, // Top-down DIB
            biPlanes = 1,
            biBitCount = 32,
            biCompression = 0,
            biSizeImage = (uint)(widthPx * heightPx * 4)
        };

        _dibBitmap = CreateDIBSection(_hdc, ref bmi, DIB_RGB_COLORS, out _bitsPtr, IntPtr.Zero, 0);
        if (_dibBitmap != IntPtr.Zero)
        {
            _oldBitmap = SelectObject(_hdc, _dibBitmap);
        }

        SetBkMode(_hdc, TRANSPARENT);
    }

    /// <summary>
    /// Prepara el buffer de píxeles antes de ejecutar UserControl_Paint / Redraw.
    /// Para controles transparentes (BackStyle=0), rellena con el RGB de fondo del contenedor y alfa centinela (0x01)
    /// para que el suavizado (anti-aliasing) de GDI+ mezcle sin halo contra el contenedor pero los píxeles no tocados
    /// permanezcan 100% transparentes al componer en WPF.
    /// </summary>
    public void Clear(int backColorVb, int containerBackColorVb, bool transparentBackStyle, int? maskColorVb = null)
    {
        if (_bitsPtr == IntPtr.Zero || _widthPx <= 0 || _heightPx <= 0)
            return;

        _isTransparentSurface = transparentBackStyle;
        _maskColorRgb = maskColorVb.HasValue ? VbColorToBgraRgb(maskColorVb.Value) : null;

        uint baseRgb = VbColorToBgraRgb(transparentBackStyle ? containerBackColorVb : backColorVb);
        _initialPixelValue = transparentBackStyle
            ? (TransparentSentinelAlpha | baseRgb)
            : (0xFF000000u | baseRgb);

        int totalPixels = _widthPx * _heightPx;
        var span = new Span<uint>((void*)_bitsPtr, totalPixels);
        span.Fill(_initialPixelValue);

        if (_hdc != IntPtr.Zero)
        {
            int colorRef = ResolveVbColorToColorRef(transparentBackStyle ? containerBackColorVb : backColorVb);
            SetBkColor(_hdc, colorRef);
        }
    }

    public void SyncFont(string fontName, double fontSizePoints, bool bold, bool italic, bool underline = false, bool strikethrough = false, int charset = 1)
    {
        if (!OperatingSystem.IsWindows() || _hdc == IntPtr.Zero)
            return;

        int logPixelsY = GetDeviceCaps(_hdc, 90); // LOGPIXELSY
        if (logPixelsY <= 0) logPixelsY = 96;
        int height = -(int)Math.Round(fontSizePoints * logPixelsY / 72.0);

        IntPtr newFont = CreateFontW(
            height,
            0,
            0,
            0,
            bold ? 700 : 400,
            italic ? 1u : 0u,
            underline ? 1u : 0u,
            strikethrough ? 1u : 0u,
            (uint)(charset <= 0 ? 1 : charset),
            0,
            0,
            5, // CLEARTYPE_QUALITY
            0,
            string.IsNullOrWhiteSpace(fontName) ? "Segoe UI" : fontName);

        if (newFont != IntPtr.Zero)
        {
            IntPtr prev = SelectObject(_hdc, newFont);
            if (_oldFont == IntPtr.Zero)
                _oldFont = prev;
            if (_hFont != IntPtr.Zero)
                DeleteObject(_hFont);
            _hFont = newFont;
        }
    }

    public void SyncForeColor(int vbColor)
    {
        if (!OperatingSystem.IsWindows() || _hdc == IntPtr.Zero)
            return;
        SetTextColor(_hdc, ResolveVbColorToColorRef(vbColor));
    }

    public (double WidthPx, double HeightPx) MeasureTextPixels(string text)
    {
        if (!OperatingSystem.IsWindows() || _hdc == IntPtr.Zero)
            return (text.Length * 7.0, 14.0);

        string sample = string.IsNullOrEmpty(text) ? "Ag" : text;
        if (GetTextExtentPoint32W(_hdc, sample, sample.Length, out SIZE_NATIVE sz))
        {
            return (string.IsNullOrEmpty(text) ? 0.0 : sz.cx, sz.cy);
        }
        return (text.Length * 7.0, 14.0);
    }

    public void DrawVbLineOrBox(int x1, int y1, int x2, int y2, int strokeColorVb, int? fillColorVb, bool isBox, bool isFilled, int penWidth)
    {
        if (!OperatingSystem.IsWindows() || _hdc == IntPtr.Zero)
            return;

        int strokeCr = ResolveVbColorToColorRef(strokeColorVb);
        IntPtr pen = CreatePen(PS_SOLID, Math.Max(1, penWidth), strokeCr);
        IntPtr oldPen = SelectObject(_hdc, pen);

        if (isBox)
        {
            IntPtr brush = isFilled && fillColorVb.HasValue
                ? CreateSolidBrush(ResolveVbColorToColorRef(fillColorVb.Value))
                : GetStockObject(NULL_BRUSH);
            IntPtr oldBrush = SelectObject(_hdc, brush);
            Rectangle(_hdc, Math.Min(x1, x2), Math.Min(y1, y2), Math.Max(x1, x2) + 1, Math.Max(y1, y2) + 1);
            SelectObject(_hdc, oldBrush);
            if (isFilled && fillColorVb.HasValue && brush != IntPtr.Zero)
                DeleteObject(brush);
        }
        else
        {
            MoveToEx(_hdc, x1, y1, IntPtr.Zero);
            LineTo(_hdc, x2, y2);
        }

        SelectObject(_hdc, oldPen);
        if (pen != IntPtr.Zero) DeleteObject(pen);
    }

    public void DrawVbCircle(int cx, int cy, int radius, int strokeColorVb, int? fillColorVb, bool isFilled, int penWidth)
    {
        if (!OperatingSystem.IsWindows() || _hdc == IntPtr.Zero)
            return;

        IntPtr pen = CreatePen(PS_SOLID, Math.Max(1, penWidth), ResolveVbColorToColorRef(strokeColorVb));
        IntPtr brush = isFilled && fillColorVb.HasValue
            ? CreateSolidBrush(ResolveVbColorToColorRef(fillColorVb.Value))
            : GetStockObject(NULL_BRUSH);

        IntPtr oldPen = SelectObject(_hdc, pen);
        IntPtr oldBrush = SelectObject(_hdc, brush);
        Ellipse(_hdc, cx - radius, cy - radius, cx + radius, cy + radius);
        SelectObject(_hdc, oldBrush);
        SelectObject(_hdc, oldPen);

        if (isFilled && fillColorVb.HasValue && brush != IntPtr.Zero)
            DeleteObject(brush);
        if (pen != IntPtr.Zero)
            DeleteObject(pen);
    }

    public void DrawVbPixel(int x, int y, int colorVb)
    {
        if (!OperatingSystem.IsWindows() || _hdc == IntPtr.Zero)
            return;
        SetPixelV(_hdc, x, y, ResolveVbColorToColorRef(colorVb));
    }

    public void DrawVbText(int x, int y, string text, int foreColorVb)
    {
        if (!OperatingSystem.IsWindows() || _hdc == IntPtr.Zero || string.IsNullOrEmpty(text))
            return;
        SetTextColor(_hdc, ResolveVbColorToColorRef(foreColorVb));
        ExtTextOutW(_hdc, x, y, 0, IntPtr.Zero, text, (uint)text.Length, IntPtr.Zero);
    }

    /// <summary>
    /// Extrae el buffer BGRA32 listo para WPF (PixelFormats.Bgra32), indicando si algún píxel
    /// fue dibujado sobre la superficie por GDI o GDI+.
    /// </summary>
    public bool TryExtractBgraPixels(out byte[] bgraPixels, out int widthPx, out int heightPx)
    {
        widthPx = _widthPx;
        heightPx = _heightPx;
        bgraPixels = [];

        if (_bitsPtr == IntPtr.Zero || _widthPx <= 0 || _heightPx <= 0)
            return false;

        if (OperatingSystem.IsWindows())
        {
            GdiFlush();
        }

        int totalPixels = _widthPx * _heightPx;
        var src = new ReadOnlySpan<uint>((void*)_bitsPtr, totalPixels);

        bool anyTouched = false;
        for (int i = 0; i < totalPixels; i++)
        {
            if (src[i] != _initialPixelValue)
            {
                anyTouched = true;
                break;
            }
        }

        if (!anyTouched)
            return false;

        bgraPixels = new byte[totalPixels * 4];
        fixed (byte* dstBytes = bgraPixels)
        {
            var dst = new Span<uint>(dstBytes, totalPixels);
            for (int i = 0; i < totalPixels; i++)
            {
                uint px = src[i];
                if (_isTransparentSurface)
                {
                    if (px == _initialPixelValue)
                    {
                        dst[i] = 0x00000000u;
                        continue;
                    }

                    uint rgb = px & 0x00FFFFFFu;
                    if (_maskColorRgb.HasValue && rgb == _maskColorRgb.Value)
                    {
                        dst[i] = 0x00000000u;
                        continue;
                    }

                    uint alpha = px & 0xFF000000u;
                    dst[i] = alpha == 0 ? (0xFF000000u | rgb) : px;
                }
                else
                {
                    uint alpha = px & 0xFF000000u;
                    dst[i] = alpha == 0 ? (0xFF000000u | (px & 0x00FFFFFFu)) : px;
                }
            }
        }

        return true;
    }

    public static int ResolveVbColorToColorRef(int vbColor)
    {
        if ((vbColor & unchecked((int)0x80000000)) != 0 && OperatingSystem.IsWindows())
        {
            return GetSysColor(vbColor & 0xFF);
        }
        return vbColor & 0x00FFFFFF;
    }

    public static uint VbColorToBgraRgb(int vbColor)
    {
        int cr = ResolveVbColorToColorRef(vbColor);
        uint r = (uint)(cr & 0xFF);
        uint g = (uint)((cr >> 8) & 0xFF);
        uint b = (uint)((cr >> 16) & 0xFF);
        return (r << 16) | (g << 8) | b;
    }

    private void ReleaseDibOnly()
    {
        if (!OperatingSystem.IsWindows())
            return;

        if (_hdc != IntPtr.Zero)
        {
            if (_oldFont != IntPtr.Zero)
            {
                SelectObject(_hdc, _oldFont);
                _oldFont = IntPtr.Zero;
            }
            if (_oldBitmap != IntPtr.Zero)
            {
                SelectObject(_hdc, _oldBitmap);
                _oldBitmap = IntPtr.Zero;
            }
            DeleteDC(_hdc);
            _hdc = IntPtr.Zero;
        }

        if (_hFont != IntPtr.Zero)
        {
            DeleteObject(_hFont);
            _hFont = IntPtr.Zero;
        }

        if (_dibBitmap != IntPtr.Zero)
        {
            DeleteObject(_dibBitmap);
            _dibBitmap = IntPtr.Zero;
        }

        _bitsPtr = IntPtr.Zero;
    }

    ~GdiBackedSurface()
    {
        Dispose(disposing: false);
    }

    public void Dispose()
    {
        Dispose(disposing: true);
        GC.SuppressFinalize(this);
    }

    private void Dispose(bool disposing)
    {
        if (_disposed) return;
        _disposed = true;

        ReleaseDibOnly();

        // DestroyWindow solo es válido en el hilo creador (disposing == true), nunca desde el hilo finalizador GC
        if (disposing && _hwnd != IntPtr.Zero && OperatingSystem.IsWindows())
        {
            if (IsWindow(_hwnd))
            {
                DestroyWindow(_hwnd);
            }
            _hwnd = IntPtr.Zero;
        }
    }

    #region Win32 / GDI / GDI+ P/Invoke

    [StructLayout(LayoutKind.Sequential)]
    private struct GdiplusStartupInputNative
    {
        public uint GdiplusVersion;
        public IntPtr DebugEventCallback;
        public int SuppressBackgroundThread;
        public int SuppressExternalCodecs;
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct BITMAPINFOHEADER_NATIVE
    {
        public uint biSize;
        public int biWidth;
        public int biHeight;
        public ushort biPlanes;
        public ushort biBitCount;
        public uint biCompression;
        public uint biSizeImage;
        public int biXPelsPerMeter;
        public int biYPelsPerMeter;
        public uint biClrUsed;
        public uint biClrImportant;
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct SIZE_NATIVE
    {
        public int cx;
        public int cy;
    }

    [DllImport("gdiplus.dll")]
    private static extern int GdiplusStartup(out IntPtr token, ref GdiplusStartupInputNative input, IntPtr output);

    [DllImport("gdi32.dll")]
    private static extern IntPtr CreateCompatibleDC(IntPtr hdc);

    [DllImport("gdi32.dll")]
    private static extern bool DeleteDC(IntPtr hdc);

    [DllImport("gdi32.dll")]
    private static extern IntPtr CreateDIBSection(
        IntPtr hdc,
        ref BITMAPINFOHEADER_NATIVE pbmi,
        uint usage,
        out IntPtr ppvBits,
        IntPtr hSection,
        uint offset);

    [DllImport("gdi32.dll")]
    private static extern IntPtr SelectObject(IntPtr hdc, IntPtr h);

    [DllImport("gdi32.dll")]
    private static extern bool DeleteObject(IntPtr ho);

    [DllImport("gdi32.dll")]
    private static extern IntPtr GetStockObject(int i);

    [DllImport("gdi32.dll")]
    private static extern int SetBkMode(IntPtr hdc, int mode);

    [DllImport("gdi32.dll")]
    private static extern int SetBkColor(IntPtr hdc, int color);

    [DllImport("gdi32.dll")]
    private static extern int SetTextColor(IntPtr hdc, int color);

    [DllImport("gdi32.dll")]
    private static extern int GetDeviceCaps(IntPtr hdc, int index);

    [DllImport("gdi32.dll", CharSet = CharSet.Unicode)]
    private static extern IntPtr CreateFontW(
        int cHeight,
        int cWidth,
        int cEscapement,
        int cOrientation,
        int cWeight,
        uint bItalic,
        uint bUnderline,
        uint bStrikeOut,
        uint iCharSet,
        uint iOutPrecision,
        uint iClipPrecision,
        uint iQuality,
        uint iPitchAndFamily,
        string pszFaceName);

    [DllImport("gdi32.dll", CharSet = CharSet.Unicode)]
    private static extern bool GetTextExtentPoint32W(IntPtr hdc, string lpString, int c, out SIZE_NATIVE psizl);

    [DllImport("gdi32.dll", CharSet = CharSet.Unicode)]
    private static extern bool ExtTextOutW(IntPtr hdc, int x, int y, uint options, IntPtr lprect, string lpString, uint c, IntPtr lpDx);

    [DllImport("gdi32.dll")]
    private static extern IntPtr CreatePen(int iStyle, int cWidth, int color);

    [DllImport("gdi32.dll")]
    private static extern IntPtr CreateSolidBrush(int color);

    [DllImport("gdi32.dll")]
    private static extern bool MoveToEx(IntPtr hdc, int x, int y, IntPtr lppt);

    [DllImport("gdi32.dll")]
    private static extern bool LineTo(IntPtr hdc, int x, int y);

    [DllImport("gdi32.dll")]
    private static extern bool Rectangle(IntPtr hdc, int left, int top, int right, int bottom);

    [DllImport("gdi32.dll")]
    private static extern bool Ellipse(IntPtr hdc, int left, int top, int right, int bottom);

    [DllImport("gdi32.dll")]
    private static extern bool SetPixelV(IntPtr hdc, int x, int y, int color);

    [DllImport("gdi32.dll")]
    private static extern bool GdiFlush();

    [DllImport("user32.dll")]
    private static extern int GetSysColor(int nIndex);

    [DllImport("user32.dll")]
    private static extern IntPtr GetDC(IntPtr hWnd);

    [DllImport("user32.dll")]
    private static extern int ReleaseDC(IntPtr hWnd, IntPtr hDC);

    [DllImport("user32.dll", CharSet = CharSet.Unicode)]
    private static extern IntPtr CreateWindowExW(
        int dwExStyle,
        string lpClassName,
        string lpWindowName,
        int dwStyle,
        int x,
        int y,
        int nWidth,
        int nHeight,
        IntPtr hWndParent,
        IntPtr hMenu,
        IntPtr hInstance,
        IntPtr lpParam);

    [DllImport("user32.dll")]
    private static extern bool DestroyWindow(IntPtr hWnd);

    [DllImport("user32.dll")]
    private static extern bool MoveWindow(IntPtr hWnd, int x, int y, int nWidth, int nHeight, bool bRepaint);

    [DllImport("user32.dll")]
    private static extern bool IsWindow(IntPtr hWnd);

    [DllImport("user32.dll")]
    private static extern IntPtr GetParent(IntPtr hWnd);

    [DllImport("user32.dll")]
    private static extern IntPtr GetWindow(IntPtr hWnd, uint uCmd);

    [DllImport("user32.dll", CharSet = CharSet.Unicode)]
    private static extern IntPtr FindWindowExW(IntPtr hWndParent, IntPtr hWndChildAfter, string? lpszClass, string? lpszWindow);

    [DllImport("kernel32.dll", CharSet = CharSet.Unicode)]
    private static extern IntPtr GetModuleHandleW(string? lpModuleName);

    #endregion
}
