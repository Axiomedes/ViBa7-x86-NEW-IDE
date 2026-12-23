using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Threading;
using ICSharpCode.AvalonEdit;
using ViBa7.ProjectModel.Navigation;

namespace ViBa7.IDE.Editor;

/// <summary>
/// Panel / Ventana CodeMap que proyecta una vista panorámica completa del código del formulario o módulo
/// en uso para navegación ultrarrápida, manteniendo sincronización bidireccional de scroll en tiempo real
/// con el editor de código AvalonEdit.
/// </summary>
public partial class CodeMapPanel : UserControl
{
    private EditorTabItem? _attachedTab;
    private TextEditor? _attachedEditor;
    private bool _isSyncingScroll;
    private bool _isFloatingMode;
    private readonly DispatcherTimer _parseDebounceTimer;

    public event Action? RequestClose;
    public event Action? RequestToggleFloat;

    public bool IsFloatingMode
    {
        get => _isFloatingMode;
        set
        {
            _isFloatingMode = value;
            TxtFloatGlyph.Text = value ? "↙" : "❐";
            BtnFloatToggle.ToolTip = value
                ? "Reacoplar Ventana CodeMap al panel principal"
                : "Desacoplar CodeMap en una ventana flotante independiente";
        }
    }

    public CodeMapPanel()
    {
        InitializeComponent();

        _parseDebounceTimer = new DispatcherTimer(DispatcherPriority.Background)
        {
            Interval = TimeSpan.FromMilliseconds(90)
        };
        _parseDebounceTimer.Tick += (_, _) =>
        {
            _parseDebounceTimer.Stop();
            RebuildCodeLines();
        };

        MapCanvas.ViewportScrollRequested += OnMapViewportScrollRequested;
        MapCanvas.LineJumpRequested += OnMapLineJumpRequested;
        MapCanvas.WheelDeltaRequested += OnMapWheelDeltaRequested;
    }

    /// <summary>
    /// Enlaza CodeMap a la pestaña activa del IDE (formulario, control de usuario, módulo o clase).
    /// </summary>
    public void AttachToTab(EditorTabItem? tab)
    {
        if (ReferenceEquals(_attachedTab, tab))
        {
            RefreshViewportFromEditor();
            return;
        }

        DetachCurrentTab();

        _attachedTab = tab;
        _attachedEditor = tab?.Editor;

        if (_attachedTab == null || _attachedEditor == null)
        {
            EmptyStateOverlay.Visibility = Visibility.Visible;
            MapCanvas.SetDocumentLines([], 1);
            TxtActiveScope.Text = "Sin documento";
            TxtLineSummary.Text = "0 lín.";
            return;
        }

        EmptyStateOverlay.Visibility = Visibility.Collapsed;

        _attachedEditor.TextChanged += AttachedEditor_TextChanged;
        _attachedEditor.TextArea.TextView.ScrollOffsetChanged += TextView_ScrollOffsetChanged;
        _attachedEditor.TextArea.TextView.VisualLinesChanged += TextView_VisualLinesChanged;
        _attachedEditor.TextArea.Caret.PositionChanged += Caret_PositionChanged;
        _attachedEditor.SizeChanged += AttachedEditor_SizeChanged;
        _attachedTab.ViewModeChanged += AttachedTab_ViewModeChanged;

        RebuildCodeLines();
        RefreshViewportFromEditor();
    }

    public void DetachCurrentTab()
    {
        _parseDebounceTimer.Stop();

        if (_attachedEditor != null)
        {
            _attachedEditor.TextChanged -= AttachedEditor_TextChanged;
            _attachedEditor.TextArea.TextView.ScrollOffsetChanged -= TextView_ScrollOffsetChanged;
            _attachedEditor.TextArea.TextView.VisualLinesChanged -= TextView_VisualLinesChanged;
            _attachedEditor.TextArea.Caret.PositionChanged -= Caret_PositionChanged;
            _attachedEditor.SizeChanged -= AttachedEditor_SizeChanged;
        }

        if (_attachedTab != null)
        {
            _attachedTab.ViewModeChanged -= AttachedTab_ViewModeChanged;
        }

        _attachedEditor = null;
        _attachedTab = null;
    }

    private void AttachedTab_ViewModeChanged(bool isDesigner)
    {
        Dispatcher.BeginInvoke(RefreshViewportFromEditor, DispatcherPriority.Loaded);
    }

    private void AttachedEditor_SizeChanged(object sender, SizeChangedEventArgs e)
    {
        RefreshViewportFromEditor();
    }

    private void AttachedEditor_TextChanged(object? sender, EventArgs e)
    {
        _parseDebounceTimer.Stop();
        _parseDebounceTimer.Start();
    }

    private void TextView_ScrollOffsetChanged(object? sender, EventArgs e)
    {
        if (_isSyncingScroll) return;
        RefreshViewportFromEditor();
    }

    private void TextView_VisualLinesChanged(object? sender, EventArgs e)
    {
        if (_isSyncingScroll) return;
        RefreshViewportFromEditor();
    }

    private void Caret_PositionChanged(object? sender, EventArgs e)
    {
        if (_attachedEditor?.Document == null) return;
        int caretLine = _attachedEditor.TextArea.Caret.Line;
        MapCanvas.SetActiveCaretLine(caretLine);
        UpdateScopeFooter(caretLine);
    }

    private void RebuildCodeLines()
    {
        if (_attachedEditor?.Document == null)
        {
            EmptyStateOverlay.Visibility = Visibility.Visible;
            MapCanvas.SetDocumentLines([], 1);
            return;
        }

        string fullText = _attachedEditor.Text ?? string.Empty;
        var parsedLines = CodeMapAnalyzer.AnalyzeLines(fullText);
        int caretLine = _attachedEditor.TextArea.Caret.Line;

        EmptyStateOverlay.Visibility = parsedLines.Count == 0 ? Visibility.Visible : Visibility.Collapsed;
        MapCanvas.SetDocumentLines(parsedLines, caretLine);
        TxtLineSummary.Text = $"{Math.Max(1, _attachedEditor.Document.LineCount)} lín.";
        UpdateScopeFooter(caretLine);
        RefreshViewportFromEditor();
    }

    private void UpdateScopeFooter(int caretLine)
    {
        if (_attachedTab == null)
        {
            TxtActiveScope.Text = "Sin documento";
            return;
        }

        string? proc = MapCanvas.FindEnclosingProcedureName(caretLine);
        TxtActiveScope.Text = !string.IsNullOrEmpty(proc)
            ? proc
            : _attachedTab.TitleWithoutExtension;
    }

    public void RefreshViewportFromEditor()
    {
        if (_attachedEditor?.Document == null) return;

        int totalLines = Math.Max(1, _attachedEditor.Document.LineCount);
        var textView = _attachedEditor.TextArea.TextView;
        double lineHeight = textView.DefaultLineHeight > 1.0 ? textView.DefaultLineHeight : 16.0;
        double viewportHeightPx = textView.ActualHeight > 1.0 ? textView.ActualHeight : (_attachedEditor.ActualHeight > 1.0 ? _attachedEditor.ActualHeight : 300.0);

        double firstVisibleLine;
        double visibleLineCount;

        if (_attachedTab?.IsDesignerActive == true)
        {
            int caretLine = Math.Clamp(_attachedEditor.TextArea.Caret.Line, 1, totalLines);
            visibleLineCount = Math.Max(10.0, viewportHeightPx / lineHeight);
            firstVisibleLine = Math.Clamp(caretLine - (visibleLineCount * 0.3), 1.0, Math.Max(1.0, totalLines - visibleLineCount + 1.0));
        }
        else if (textView.VisualLinesValid && textView.VisualLines.Count > 0)
        {
            firstVisibleLine = textView.VisualLines[0].FirstDocumentLine.LineNumber;
            int lastLine = textView.VisualLines[^1].LastDocumentLine.LineNumber;
            visibleLineCount = Math.Max(1.0, lastLine - firstVisibleLine + 1.0);
        }
        else
        {
            firstVisibleLine = Math.Clamp((textView.ScrollOffset.Y / lineHeight) + 1.0, 1.0, totalLines);
            visibleLineCount = Math.Max(5.0, viewportHeightPx / lineHeight);
        }

        MapCanvas.UpdateEditorViewport(firstVisibleLine, visibleLineCount, totalLines);
    }

    /// <summary>
    /// Desplaza el editor de código en tiempo real cuando el usuario arrastra el lente o hace scroll en CodeMap.
    /// </summary>
    private void OnMapViewportScrollRequested(double targetTopLine)
    {
        if (_attachedTab == null || _attachedEditor?.Document == null) return;

        if (_attachedTab.IsDesignerActive)
        {
            _attachedTab.SwitchToCodeView();
        }

        _isSyncingScroll = true;
        try
        {
            int totalLines = Math.Max(1, _attachedEditor.Document.LineCount);
            var textView = _attachedEditor.TextArea.TextView;
            double lineHeight = textView.DefaultLineHeight > 1.0 ? textView.DefaultLineHeight : 16.0;
            double viewportHeightPx = textView.ActualHeight > 1.0 ? textView.ActualHeight : Math.Max(120.0, _attachedEditor.ActualHeight);
            double visibleLines = Math.Max(1.0, viewportHeightPx / lineHeight);

            double clampedTopLine = Math.Clamp(targetTopLine, 1.0, Math.Max(1.0, totalLines - visibleLines + 2.0));
            double targetOffsetPx = Math.Max(0.0, (clampedTopLine - 1.0) * lineHeight);

            _attachedEditor.ScrollToVerticalOffset(targetOffsetPx);
            MapCanvas.UpdateEditorViewport(clampedTopLine, visibleLines, totalLines);
        }
        finally
        {
            _isSyncingScroll = false;
        }
    }

    private void OnMapLineJumpRequested(int targetLine, bool moveCaret)
    {
        if (_attachedTab == null || _attachedEditor?.Document == null) return;

        if (_attachedTab.IsDesignerActive)
        {
            _attachedTab.SwitchToCodeView();
        }

        int totalLines = Math.Max(1, _attachedEditor.Document.LineCount);
        int clampedLine = Math.Clamp(targetLine, 1, totalLines);

        if (moveCaret)
        {
            var docLine = _attachedEditor.Document.GetLineByNumber(clampedLine);
            _attachedEditor.CaretOffset = docLine.Offset;
            MapCanvas.SetActiveCaretLine(clampedLine);
            UpdateScopeFooter(clampedLine);
        }

        var textView = _attachedEditor.TextArea.TextView;
        double lineHeight = textView.DefaultLineHeight > 1.0 ? textView.DefaultLineHeight : 16.0;
        double viewportHeightPx = textView.ActualHeight > 1.0 ? textView.ActualHeight : Math.Max(120.0, _attachedEditor.ActualHeight);
        double visibleLines = Math.Max(1.0, viewportHeightPx / lineHeight);

        OnMapViewportScrollRequested(clampedLine - (visibleLines * 0.35));
    }

    private void OnMapWheelDeltaRequested(int mouseWheelDelta)
    {
        if (_attachedTab == null || _attachedEditor?.Document == null) return;

        if (_attachedTab.IsDesignerActive)
        {
            _attachedTab.SwitchToCodeView();
        }

        var textView = _attachedEditor.TextArea.TextView;
        double lineHeight = textView.DefaultLineHeight > 1.0 ? textView.DefaultLineHeight : 16.0;
        // Desplazar 5 líneas por notch de rueda del ratón con reflejo instantáneo en el editor
        double deltaPixels = -(mouseWheelDelta / 120.0) * (lineHeight * 5.0);
        double nextOffset = Math.Max(0.0, _attachedEditor.VerticalOffset + deltaPixels);

        _isSyncingScroll = true;
        try
        {
            _attachedEditor.ScrollToVerticalOffset(nextOffset);
        }
        finally
        {
            _isSyncingScroll = false;
        }

        RefreshViewportFromEditor();
    }

    private void BtnFloatToggle_Click(object sender, RoutedEventArgs e)
    {
        RequestToggleFloat?.Invoke();
    }

    private void BtnCloseCodeMap_Click(object sender, RoutedEventArgs e)
    {
        RequestClose?.Invoke();
    }
}

/// <summary>
/// Superficie gráfica de alto rendimiento (DrawingContext directo) para renderizar todas las líneas
/// del formulario o módulo, encabezados de procedimientos y el lente interactivo sincronizado.
/// </summary>
public sealed class CodeMapCanvas : FrameworkElement
{
    private static readonly Brush CanvasBgBrush = CreateFrozenBrush(249, 251, 253);
    private static readonly Brush LeftBorderBrush = CreateFrozenBrush(220, 228, 238);
    private static readonly Brush KeywordBrush = CreateFrozenBrush(0, 92, 197);
    private static readonly Brush CommentBrush = CreateFrozenBrush(22, 130, 56);
    private static readonly Brush StringBrush = CreateFrozenBrush(179, 43, 32);
    private static readonly Brush IdentifierBrush = CreateFrozenBrush(95, 110, 128);
    private static readonly Brush TypeBrush = CreateFrozenBrush(36, 130, 156);
    private static readonly Brush ProcBrush = CreateFrozenBrush(110, 44, 145);
    private static readonly Brush ProcBandBrush = CreateFrozenBrush(236, 243, 252, 195);
    private static readonly Pen ProcSeparatorPen = CreateFrozenPen(196, 212, 232, 1.0);
    private static readonly Brush CaretLineBrush = CreateFrozenBrush(255, 193, 7, 110);
    private static readonly Pen CaretMarkerPen = CreateFrozenPen(217, 119, 6, 1.6);
    private static readonly Brush ViewportFillBrush = CreateFrozenBrush(0, 120, 212, 36);
    private static readonly Brush ViewportHoverFillBrush = CreateFrozenBrush(0, 120, 212, 54);
    private static readonly Pen ViewportBorderPen = CreateFrozenPen(0, 120, 212, 1.2);
    private static readonly Typeface LabelTypeface = new(new FontFamily("Segoe UI"), FontStyles.Normal, FontWeights.SemiBold, FontStretches.Normal);
    private static readonly Brush LabelTextBrush = CreateFrozenBrush(24, 58, 98);

    private List<CodeMapLineInfo> _lines = [];
    private int _activeCaretLine = 1;
    private double _editorFirstVisibleLine = 1.0;
    private double _editorVisibleLineCount = 30.0;
    private int _editorTotalLines = 1;

    private bool _isDraggingLens;
    private bool _isHoveringLens;
    private double _dragLineOffsetFromLensTop;
    private int _hoveredLine = -1;

    private readonly ToolTip _hoverTip;

    public event Action<double>? ViewportScrollRequested;
    public event Action<int, bool>? LineJumpRequested;
    public event Action<int>? WheelDeltaRequested;

    public CodeMapCanvas()
    {
        ClipToBounds = true;
        Focusable = false;
        _hoverTip = new ToolTip
        {
            Placement = PlacementMode.Left,
            HorizontalOffset = -6,
            FontFamily = new FontFamily("Consolas"),
            FontSize = 11
        };
    }

    public void SetDocumentLines(List<CodeMapLineInfo> lines, int caretLine)
    {
        _lines = lines ?? [];
        _activeCaretLine = Math.Max(1, caretLine);
        _editorTotalLines = Math.Max(1, _lines.Count);
        InvalidateVisual();
    }

    public void SetActiveCaretLine(int caretLine)
    {
        int clamped = Math.Max(1, caretLine);
        if (_activeCaretLine != clamped)
        {
            _activeCaretLine = clamped;
            InvalidateVisual();
        }
    }

    public void UpdateEditorViewport(double firstVisibleLine, double visibleLineCount, int totalLines)
    {
        _editorTotalLines = Math.Max(1, Math.Max(totalLines, _lines.Count));
        _editorVisibleLineCount = Math.Max(1.0, visibleLineCount);
        _editorFirstVisibleLine = Math.Clamp(firstVisibleLine, 1.0, _editorTotalLines);
        InvalidateVisual();
    }

    public string? FindEnclosingProcedureName(int lineNumber)
    {
        if (_lines.Count == 0) return null;
        int maxIdx = Math.Min(_lines.Count - 1, Math.Max(0, lineNumber - 1));
        for (int i = maxIdx; i >= 0; i--)
        {
            if (_lines[i].Kind == CodeMapLineKind.ProcedureEnd && i < maxIdx)
            {
                break;
            }
            if (_lines[i].Kind == CodeMapLineKind.ProcedureHeader && !string.IsNullOrEmpty(_lines[i].ProcedureTitle))
            {
                return _lines[i].ProcedureTitle;
            }
        }
        return null;
    }

    private void ComputeLayoutMetrics(out double rowStep, out double mapScrollTop, out Rect lensRect)
    {
        double w = Math.Max(20.0, ActualWidth);
        double h = Math.Max(20.0, ActualHeight);
        int total = Math.Max(1, _editorTotalLines);

        // Si el código completo cabe con escala cómoda (<= ~3.2px por línea), mostrar el 100% del archivo a vista completa;
        // si el archivo es muy largo (miles de líneas), mantener un paso mínimo legible (1.6px/línea) y desplazar suavemente el minimapa en proporción al scroll del editor.
        double fitStep = (h - 8.0) / total;
        rowStep = Math.Clamp(fitStep, 1.5, 3.6);

        double totalMapHeight = total * rowStep;
        if (totalMapHeight <= h)
        {
            mapScrollTop = 0.0;
        }
        else
        {
            double maxEditorTop = Math.Max(1.0, total - _editorVisibleLineCount);
            double scrollRatio = Math.Clamp((_editorFirstVisibleLine - 1.0) / maxEditorTop, 0.0, 1.0);
            mapScrollTop = scrollRatio * (totalMapHeight - h);
        }

        double lensTop = ((_editorFirstVisibleLine - 1.0) * rowStep) - mapScrollTop;
        double lensHeight = Math.Max(14.0, _editorVisibleLineCount * rowStep);
        if (lensTop + lensHeight > h)
        {
            lensHeight = Math.Max(10.0, Math.Min(lensHeight, h));
            lensTop = Math.Clamp(lensTop, 0.0, Math.Max(0.0, h - lensHeight));
        }

        lensRect = new Rect(1.0, Math.Max(0.0, lensTop), Math.Max(8.0, w - 2.0), lensHeight);
    }

    protected override void OnRender(DrawingContext dc)
    {
        double w = ActualWidth;
        double h = ActualHeight;
        if (w <= 2 || h <= 2) return;

        dc.DrawRectangle(CanvasBgBrush, null, new Rect(0, 0, w, h));
        dc.DrawRectangle(LeftBorderBrush, null, new Rect(0, 0, 1, h));

        if (_lines.Count == 0) return;

        ComputeLayoutMetrics(out double rowStep, out double mapScrollTop, out Rect lensRect);

        double barHeight = Math.Max(1.0, rowStep * 0.62);
        double charPixelWidth = Math.Clamp((w - 14.0) / 88.0, 0.9, 1.85);
        double leftPad = 6.0;
        double dpi = VisualTreeHelper.GetDpi(this).PixelsPerDip;

        int firstDrawIdx = Math.Max(0, (int)Math.Floor(mapScrollTop / rowStep) - 1);
        int lastDrawIdx = Math.Min(_lines.Count - 1, (int)Math.Ceiling((mapScrollTop + h) / rowStep) + 1);
        double lastLabelBottomY = -20.0;

        for (int idx = firstDrawIdx; idx <= lastDrawIdx; idx++)
        {
            var line = _lines[idx];
            double y = (idx * rowStep) - mapScrollTop + 2.0;

            if (line.Kind == CodeMapLineKind.ProcedureHeader)
            {
                dc.DrawLine(ProcSeparatorPen, new Point(2, y), new Point(w - 2, y));

                // Mostrar etiqueta compacta del nombre del procedimiento cuando haya espacio vertical sin solapamiento
                if (!string.IsNullOrEmpty(line.ProcedureTitle) && y - lastLabelBottomY >= 12.5 && rowStep >= 1.8)
                {
                    dc.DrawRectangle(ProcBandBrush, null, new Rect(2, y + 0.5, w - 4, 11.5));
                    var ft = new FormattedText(
                        line.ProcedureTitle,
                        CultureInfo.InvariantCulture,
                        FlowDirection.LeftToRight,
                        LabelTypeface,
                        8.5,
                        LabelTextBrush,
                        dpi)
                    {
                        MaxTextWidth = Math.Max(16, w - 10),
                        MaxLineCount = 1,
                        Trimming = TextTrimming.CharacterEllipsis
                    };
                    dc.DrawText(ft, new Point(5, y + 0.5));
                    lastLabelBottomY = y + 12.0;
                    continue;
                }
            }

            if (line.LineNumber == _activeCaretLine)
            {
                dc.DrawRectangle(CaretLineBrush, null, new Rect(1, y - 0.5, w - 2, Math.Max(2.2, rowStep)));
                dc.DrawLine(CaretMarkerPen, new Point(2, y + (barHeight * 0.5)), new Point(5, y + (barHeight * 0.5)));
            }

            if (line.Segments.Count == 0) continue;

            foreach (var seg in line.Segments)
            {
                double x = leftPad + (seg.StartCol * charPixelWidth);
                if (x >= w - 4) break;

                double segW = Math.Max(1.5, Math.Min((w - 3) - x, seg.Length * charPixelWidth));
                Brush segBrush = seg.ColorKind switch
                {
                    CodeMapTokenColor.Keyword => KeywordBrush,
                    CodeMapTokenColor.Comment => CommentBrush,
                    CodeMapTokenColor.StringLiteral => StringBrush,
                    CodeMapTokenColor.ProcedureName => ProcBrush,
                    CodeMapTokenColor.TypeOrDirective => TypeBrush,
                    _ => IdentifierBrush
                };

                double segH = line.Kind == CodeMapLineKind.ProcedureHeader ? Math.Max(1.6, barHeight * 1.25) : barHeight;
                dc.DrawRectangle(segBrush, null, new Rect(x, y, segW, segH));
            }
        }

        // Dibujar el lente interactivo de la ventana visible del editor
        dc.DrawRoundedRectangle(
            _isDraggingLens || _isHoveringLens ? ViewportHoverFillBrush : ViewportFillBrush,
            ViewportBorderPen,
            lensRect,
            2.0,
            2.0);
    }

    protected override void OnMouseLeftButtonDown(MouseButtonEventArgs e)
    {
        base.OnMouseLeftButtonDown(e);
        if (_lines.Count == 0) return;

        Point pt = e.GetPosition(this);
        ComputeLayoutMetrics(out double rowStep, out double mapScrollTop, out Rect lensRect);

        CaptureMouse();
        _isDraggingLens = true;

        if (lensRect.Contains(pt))
        {
            // El usuario tomó el lente directamente: conservar su desplazamiento relativo dentro del lente
            double pointerDocLine = ((pt.Y + mapScrollTop) / rowStep) + 1.0;
            _dragLineOffsetFromLensTop = pointerDocLine - _editorFirstVisibleLine;
        }
        else
        {
            // Clic fuera del lente: centrar inmediatamente el viewport en ese punto y posicionar el cursor si fue clic directo
            _dragLineOffsetFromLensTop = _editorVisibleLineCount * 0.5;
            int clickedLine = Math.Clamp((int)Math.Round(((pt.Y + mapScrollTop) / rowStep) + 1.0), 1, _editorTotalLines);
            LineJumpRequested?.Invoke(clickedLine, true);
        }

        InvalidateVisual();
        e.Handled = true;
    }

    protected override void OnMouseMove(MouseEventArgs e)
    {
        base.OnMouseMove(e);
        if (_lines.Count == 0) return;

        Point pt = e.GetPosition(this);
        ComputeLayoutMetrics(out double rowStep, out double mapScrollTop, out Rect lensRect);

        if (_isDraggingLens && e.LeftButton == MouseButtonState.Pressed)
        {
            double pointerDocLine = ((pt.Y + mapScrollTop) / rowStep) + 1.0;
            double desiredTopLine = pointerDocLine - _dragLineOffsetFromLensTop;
            ViewportScrollRequested?.Invoke(desiredTopLine);
            e.Handled = true;
            return;
        }

        bool nowHoveringLens = lensRect.Contains(pt);
        if (nowHoveringLens != _isHoveringLens)
        {
            _isHoveringLens = nowHoveringLens;
            InvalidateVisual();
        }

        int lineUnderMouse = Math.Clamp((int)Math.Floor(((pt.Y + mapScrollTop) / rowStep) + 1.0), 1, _lines.Count);
        if (lineUnderMouse != _hoveredLine)
        {
            _hoveredLine = lineUnderMouse;
            UpdateHoverPreview(lineUnderMouse);
        }
    }

    protected override void OnMouseLeftButtonUp(MouseButtonEventArgs e)
    {
        base.OnMouseLeftButtonUp(e);
        if (_isDraggingLens)
        {
            _isDraggingLens = false;
            ReleaseMouseCapture();
            InvalidateVisual();
            e.Handled = true;
        }
    }

    protected override void OnMouseLeave(MouseEventArgs e)
    {
        base.OnMouseLeave(e);
        _hoveredLine = -1;
        _hoverTip.IsOpen = false;
        if (_isHoveringLens && !_isDraggingLens)
        {
            _isHoveringLens = false;
            InvalidateVisual();
        }
    }

    protected override void OnMouseWheel(MouseWheelEventArgs e)
    {
        base.OnMouseWheel(e);
        if (_lines.Count == 0) return;
        WheelDeltaRequested?.Invoke(e.Delta);
        e.Handled = true;
    }

    private void UpdateHoverPreview(int centerLine)
    {
        if (_lines.Count == 0 || centerLine < 1 || centerLine > _lines.Count)
        {
            _hoverTip.IsOpen = false;
            return;
        }

        int start = Math.Max(1, centerLine - 2);
        int end = Math.Min(_lines.Count, centerLine + 2);
        string? proc = FindEnclosingProcedureName(centerLine);

        var previewLines = new List<string>();
        if (!string.IsNullOrEmpty(proc))
        {
            previewLines.Add($"[{proc}] — Línea {centerLine}");
        }
        else
        {
            previewLines.Add($"Línea {centerLine}");
        }

        for (int ln = start; ln <= end; ln++)
        {
            string marker = ln == centerLine ? "▶ " : "  ";
            string text = _lines[ln - 1].RawPreview;
            previewLines.Add($"{marker}{ln,4}: {text}");
        }

        _hoverTip.PlacementTarget = this;
        _hoverTip.Content = string.Join(Environment.NewLine, previewLines);
        _hoverTip.IsOpen = true;
    }

    private static SolidColorBrush CreateFrozenBrush(byte r, byte g, byte b, byte a = 255)
    {
        var brush = new SolidColorBrush(Color.FromArgb(a, r, g, b));
        brush.Freeze();
        return brush;
    }

    private static Pen CreateFrozenPen(byte r, byte g, byte b, double thickness)
    {
        var pen = new Pen(CreateFrozenBrush(r, g, b), thickness);
        pen.Freeze();
        return pen;
    }
}
