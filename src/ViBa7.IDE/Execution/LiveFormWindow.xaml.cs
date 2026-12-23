using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using System.Windows.Threading;
using ViBa7.ActiveXHost;
using ViBa7.IDE.Designer;
using ViBa7.ProjectModel.Designers;
using ViBa7.ProjectModel.Execution;

namespace ViBa7.IDE.Execution;

/// <summary>
/// Ventana anfitriona para la ejecución interactiva en caliente (Hot-Run) de formularios VB6.
/// Instancia controles WPF dinámicos y ActiveXRuntimeHost (HwndHost), enlaza eventos en vivo con el motor de ejecución
/// y mantiene sincronizada la interfaz visual con las sentencias del script.
/// </summary>
public partial class LiveFormWindow : Window
{
    private static readonly List<LiveFormWindow> _openLiveWindows = new();
    private readonly FormDesignModel _model;
    private readonly LiveExecutionHost _host;
    private readonly LiveFormProxy _formProxy;
    private readonly List<DispatcherTimer> _activeTimers = new();
    private readonly List<DispatcherTimer> _pausedTimers = new();
    private readonly List<IDisposable> _disposableRuntimeHosts = new();
    private readonly Dictionary<string, DispatcherTimer> _controlTimers = new(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<FormDesignerControl, VbUserControlInstance> _userControlInstances = new();
    private readonly Func<string, FormDesignModel?>? _userControlResolver;

    public static IReadOnlyList<LiveFormWindow> OpenLiveWindows
    {
        get
        {
            lock (_openLiveWindows)
            {
                return _openLiveWindows.ToList();
            }
        }
    }

    public static void PauseAllActiveForms()
    {
        List<LiveFormWindow> windows;
        lock (_openLiveWindows)
        {
            windows = _openLiveWindows.ToList();
        }

        foreach (var win in windows)
        {
            try
            {
                if (win.Dispatcher.CheckAccess())
                {
                    win.PauseProcessesInternal();
                }
                else
                {
                    win.Dispatcher.Invoke(() => win.PauseProcessesInternal());
                }
            }
            catch { }
        }
    }

    public static void ResumeAllActiveForms()
    {
        List<LiveFormWindow> windows;
        lock (_openLiveWindows)
        {
            windows = _openLiveWindows.ToList();
        }

        foreach (var win in windows)
        {
            try
            {
                if (win.Dispatcher.CheckAccess())
                {
                    win.ResumeProcessesInternal();
                }
                else
                {
                    win.Dispatcher.Invoke(() => win.ResumeProcessesInternal());
                }
            }
            catch { }
        }
    }

    private void PauseProcessesInternal()
    {
        // 1. Pausar todos los temporizadores activos para congelar procesos periódicos
        foreach (var timer in _activeTimers)
        {
            if (timer.IsEnabled)
            {
                timer.Stop();
                if (!_pausedTimers.Contains(timer))
                {
                    _pausedTimers.Add(timer);
                }
            }
        }

        // 2. Deshabilitar interactividad del árbol visual WPF y activar Ambient.UIDead = True
        IsEnabled = false;
        foreach (var ucInst in _userControlInstances.Values)
        {
            ucInst.Ambient.IsBreakMode = true;
            ucInst.NotifyAmbientChanged("UIDead");
        }

        // 3. Deshabilitar la ventana Win32 nativa y sus controles hijos ActiveX
        var helper = new System.Windows.Interop.WindowInteropHelper(this);
        if (helper.Handle != IntPtr.Zero)
        {
            ViBa7.ActiveXHost.Native.Ole32Interop.EnableWindow(helper.Handle, false);
        }
    }

    private void ResumeProcessesInternal()
    {
        // 1. Re-habilitar la ventana Win32 nativa
        var helper = new System.Windows.Interop.WindowInteropHelper(this);
        if (helper.Handle != IntPtr.Zero)
        {
            ViBa7.ActiveXHost.Native.Ole32Interop.EnableWindow(helper.Handle, true);
        }

        // 2. Re-habilitar interactividad WPF y restaurar Ambient.UIDead = False
        IsEnabled = true;
        foreach (var ucInst in _userControlInstances.Values)
        {
            ucInst.Ambient.IsBreakMode = false;
            ucInst.NotifyAmbientChanged("UIDead");
        }

        // 3. Reanudar temporizadores que estaban previamente activos
        foreach (var timer in _pausedTimers)
        {
            timer.Start();
        }
        _pausedTimers.Clear();
    }

    public LiveFormProxy FormProxy => _formProxy;

    public LiveFormWindow(
        FormDesignModel model,
        LiveExecutionHost host,
        string? sourceCode = null,
        Func<string, FormDesignModel?>? userControlResolver = null)
    {
        InitializeComponent();

        _model = model ?? throw new ArgumentNullException(nameof(model));
        _host = host ?? throw new ArgumentNullException(nameof(host));
        _userControlResolver = userControlResolver;
        _formProxy = new LiveFormProxy(_model, this);

        lock (_openLiveWindows)
        {
            _openLiveWindows.Add(this);
        }

        if (_model.IsUserControl)
        {
            Title = $"[Contenedor de Prueba de UserControl: {_model.Name}]";
            Width = Math.Max(340, _model.ClientWidthPixels + 50);
            Height = Math.Max(260, _model.ClientHeightPixels + 70);
            var testBg = new SolidColorBrush(Color.FromRgb(128, 128, 128));
            Background = testBg;
            FormCanvas.Background = testBg;
        }
        else
        {
            Title = string.IsNullOrEmpty(_model.Caption) ? _model.Name : _model.Caption;
            Width = Math.Max(200, _model.ClientWidthPixels);
            Height = Math.Max(150, _model.ClientHeightPixels);

            if (!string.IsNullOrWhiteSpace(_model.BackColorHex))
            {
                var brush = VbColorHelper.ToBrush(_model.BackColorHex, SystemColors.ControlBrush);
                Background = brush;
                FormCanvas.Background = brush;
            }
        }

        if (sourceCode != null)
        {
            _host.LoadSourceCode(sourceCode, _model.Name);
        }

        SourceInitialized += (_, _) =>
        {
            var helper = new System.Windows.Interop.WindowInteropHelper(this);
            if (helper.Handle != IntPtr.Zero)
            {
                GdiBackedSurface.EnsureGdiSafePatchChild(helper.Handle);
            }
        };

        BuildControls();
        WireEvents();
    }

    private void BuildControls()
    {
        // 1. Registrar el formulario y la variable Me en el contexto
        _host.Context.ActiveForms[_model.Name] = _formProxy;
        _host.Context.SetVariable(_model.Name, VbValue.FromObject(_formProxy));
        _host.Context.SetVariable("Me", VbValue.FromObject(_formProxy));

        // 2. Construir menús de formulario si existen
        BuildMenus();

        // 3. Normalizar jerarquía del modelo para asegurar que ningún control hijo permanezca en la raíz
        NormalizeModelHierarchy();

        // 4. Si se está ejecutando directamente un UserControl en modo Test Container:
        if (_model.IsUserControl)
        {
            var ucBorder = new Border
            {
                Width = _model.ClientWidthPixels,
                Height = _model.ClientHeightPixels,
                Background = VbColorHelper.ToBrush(_model.BackColorHex, SystemColors.ControlBrush),
                BorderBrush = new SolidColorBrush(Color.FromRgb(64, 64, 64)),
                BorderThickness = new Thickness(1),
                ClipToBounds = true
            };
            Canvas.SetLeft(ucBorder, 20);
            Canvas.SetTop(ucBorder, 20);

            var ucRootGrid = new Grid { ClipToBounds = true, Background = Brushes.Transparent };
            var surfaceImage = new Image
            {
                Stretch = Stretch.Fill,
                SnapsToDevicePixels = true,
                IsHitTestVisible = false
            };
            RenderOptions.SetBitmapScalingMode(surfaceImage, BitmapScalingMode.NearestNeighbor);
            var drawCanvas = new Canvas { ClipToBounds = true, Background = Brushes.Transparent, IsHitTestVisible = false };
            var innerCanvas = new Canvas { ClipToBounds = true, Background = Brushes.Transparent };
            ucRootGrid.Children.Add(surfaceImage);
            ucRootGrid.Children.Add(drawCanvas);
            ucRootGrid.Children.Add(innerCanvas);
            ucBorder.Child = ucRootGrid;
            FormCanvas.Children.Add(ucBorder);

            var dummyInstance = new FormDesignerControl
            {
                Name = _model.Name,
                TypeName = "VB.UserControl",
                Width = _model.ClientWidth,
                Height = _model.ClientHeight,
                BackColorHex = _model.BackColorHex,
                ForeColorHex = _model.ForeColorHex,
                Font = _model.Font
            };
            var surface = new VbUserControlSurfaceProxy(dummyInstance, _model, isRuntime: true);
            _disposableRuntimeHosts.Add(surface);
            _host.Context.SetVariable("UserControl", VbValue.FromObject(surface));
            _host.Context.SetVariable("Me", VbValue.FromObject(surface));
            _host.Context.ImplicitTarget = surface;
            _host.Context.SetVariable("Ambient", VbValue.FromObject(surface.AmbientProvider));
            _host.Context.SetVariable("Extender", VbValue.FromObject(surface.ExtenderObject));

            bool isTestPainting = false;
            surface.OnRefreshRequested = () =>
            {
                if (isTestPainting) return;
                isTestPainting = true;
                try
                {
                    if (!surface.AutoRedraw)
                    {
                        surface.DrawCommands.Clear();
                        surface.PrepareSurfaceForPaint();
                    }
                    if (_host.HasProcedure("UserControl_Paint", _model.Name))
                    {
                        _host.InvokeProcedure("UserControl_Paint", _model.Name);
                    }
                    surface.CaptureRenderedSurface();

                    if (surface.BackStyle == 0) ucBorder.Background = Brushes.Transparent;
                    else if (!string.IsNullOrWhiteSpace(surface.BackColorHex))
                        ucBorder.Background = VbColorHelper.ToBrush(surface.BackColorHex, SystemColors.ControlBrush);

                    surfaceImage.Source = ControlVisualRenderer.CreateSurfaceBitmapSource(surface);
                    drawCanvas.Children.Clear();
                    if (!surface.HasRenderedBitmap && surface.DrawCommands.Count > 0)
                        ControlVisualRenderer.RenderCapturedDrawCommands(drawCanvas, surface.DrawCommands);
                }
                finally
                {
                    isTestPainting = false;
                }
            };

            foreach (var ctrl in _model.Children)
            {
                if (ctrl.TypeName.Equals("VB.Menu", StringComparison.OrdinalIgnoreCase)) continue;
                BuildControlRecursive(ctrl, innerCanvas);
            }
            return;
        }

        // 4.5 Imagen de fondo del formulario (Form.Picture)
        if (_model.PictureData is { Length: > 0 })
        {
            var bgBmp = VbImageHelper.LoadBitmapFromBytes(_model.PictureData);
            if (bgBmp != null)
            {
                var bgImg = new Image
                {
                    Source = bgBmp,
                    Stretch = Stretch.None,
                    IsHitTestVisible = false,
                    SnapsToDevicePixels = true
                };
                Canvas.SetLeft(bgImg, 0);
                Canvas.SetTop(bgImg, 0);
                Panel.SetZIndex(bgImg, -1);
                FormCanvas.Children.Add(bgImg);
            }
        }

        // 5. Construir controles jerárquicamente a partir de los controles de primer nivel
        foreach (var ctrl in _model.Children)
        {
            if (ctrl.TypeName.Equals("VB.Menu", StringComparison.OrdinalIgnoreCase))
            {
                continue; // Ya procesado en BuildMenus
            }

            if (ctrl.ParentControl != null)
            {
                continue; // Los controles anidados solo se construyen dentro de su contenedor padre
            }

            BuildControlRecursive(ctrl, FormCanvas);
        }
    }

    private void NormalizeModelHierarchy()
    {
        var allControls = _model.GetAllControls();
        foreach (var ctrl in allControls)
        {
            if (ctrl.ParentControl != null)
            {
                _model.Children.Remove(ctrl);
                if (!ctrl.ParentControl.Children.Contains(ctrl))
                {
                    ctrl.ParentControl.Children.Add(ctrl);
                }
            }
        }
    }

    private void BuildControlRecursive(FormDesignerControl ctrl, Canvas parentCanvas)
    {
        var visual = CreateLiveControlVisual(ctrl);
        if (visual != null)
        {
            Canvas.SetLeft(visual, ctrl.LeftPixels);
            Canvas.SetTop(visual, ctrl.TopPixels);
            visual.Width = ctrl.WidthPixels;
            visual.Height = ctrl.HeightPixels;

            parentCanvas.Children.Add(visual);

            var proxy = new LiveControlProxy(ctrl, visual, userControlInstance: _userControlInstances.GetValueOrDefault(ctrl));
            RegisterControlWithContext(ctrl, proxy);

            // Si es un contenedor, obtener su lienzo interno para añadir sus hijos
            Canvas? innerCanvas = GetContainerInnerCanvas(visual);
            if (innerCanvas != null)
            {
                foreach (var child in ctrl.Children)
                {
                    if (child.TypeName.Equals("VB.Menu", StringComparison.OrdinalIgnoreCase))
                    {
                        continue;
                    }

                    BuildControlRecursive(child, innerCanvas);
                }
            }
        }
        else
        {
            // Para controles sin representación visual en runtime (ej. Timer)
            var dummyVisual = new FrameworkElement { Name = ctrl.Name };
            _controlTimers.TryGetValue(ctrl.Name, out var timer);
            var proxy = new LiveControlProxy(ctrl, dummyVisual, timer);
            RegisterControlWithContext(ctrl, proxy);
        }
    }

    private void RegisterControlWithContext(FormDesignerControl ctrl, LiveControlProxy proxy)
    {
        if (ctrl.Index.HasValue)
        {
            _formProxy.RegisterControl(proxy, ctrl.Index.Value);
            var existingVar = _host.Context.GetVariable(ctrl.Name);
            if (existingVar.RawValue is LiveControlArray arrProxy)
            {
                arrProxy.Add(ctrl.Index.Value, proxy);
            }
            else
            {
                var newArr = new LiveControlArray(ctrl.Name);
                if (existingVar.RawValue is ILiveControl prevCtrl && existingVar.RawValue is not LiveControlArray)
                {
                    newArr.Add(0, prevCtrl);
                }
                newArr.Add(ctrl.Index.Value, proxy);
                _host.Context.SetVariable(ctrl.Name, VbValue.FromObject(newArr));
            }
            _host.Context.SetVariable($"{ctrl.Name}({ctrl.Index.Value})", VbValue.FromObject(proxy));
        }
        else
        {
            _formProxy.RegisterControl(proxy);
            _host.Context.SetVariable(ctrl.Name, VbValue.FromObject(proxy));
        }
    }

    private static Canvas? GetContainerInnerCanvas(FrameworkElement visual)
    {
        if (visual is GroupBox gb && gb.Content is Canvas c1)
        {
            return c1;
        }
        if (visual is Border b)
        {
            if (b.Child is Canvas c2)
            {
                return c2;
            }
            if (b.Child is Grid g && g.Tag is Canvas hostedCanvas)
            {
                return hostedCanvas;
            }
        }
        if (visual is Canvas c3)
        {
            return c3;
        }
        return null;
    }

    private void BuildMenus()
    {
        var menuControls = _model.GetAllControls()
            .FindAll(c => c.TypeName.Equals("VB.Menu", StringComparison.OrdinalIgnoreCase));

        if (menuControls.Count == 0) return;

        FormMenuBar.Visibility = Visibility.Visible;
        FormMenuBar.Items.Clear();

        var topLevelMenus = menuControls.FindAll(c => c.ParentControl == null);
        foreach (var topMenu in topLevelMenus)
        {
            var menuItem = CreateMenuItemHierarchy(topMenu, menuControls);
            FormMenuBar.Items.Add(menuItem);
        }
    }

    private MenuItem CreateMenuItemHierarchy(FormDesignerControl menuCtrl, List<FormDesignerControl> allMenus)
    {
        var item = new MenuItem
        {
            Header = menuCtrl.Caption,
            IsEnabled = menuCtrl.Enabled,
            IsChecked = menuCtrl.Checked
        };

        if (!string.IsNullOrEmpty(menuCtrl.Shortcut))
        {
            item.InputGestureText = menuCtrl.Shortcut;
        }

        string ctrlName = menuCtrl.Name;
        item.Click += (s, e) => _host.InvokeProcedure($"{ctrlName}_Click", _model.Name);

        var children = allMenus.FindAll(c => c.ParentControl == menuCtrl);
        foreach (var child in children)
        {
            item.Items.Add(CreateMenuItemHierarchy(child, allMenus));
        }

        return item;
    }

    private FrameworkElement? CreateLiveControlVisual(
        FormDesignerControl ctrl,
        string? targetModuleName = null,
        string? parentControlPrefix = null)
    {
        // 1. Si es un UserControl registrado o resuelto, componerlo en vivo a partir de su definición .ctl
        var fallbackUcModel = ControlVisualRenderer.UserControlModelResolver?.Invoke(ctrl.TypeName);
        if (fallbackUcModel != null && _userControlResolver == null)
        {
            ctrl.IsUnresolved = false;
            return CreateLiveUserControlVisual(ctrl, fallbackUcModel);
        }
        if (_userControlResolver != null)

        {
            string shortName = ctrl.TypeName.Contains('.')
                ? ctrl.TypeName.Substring(ctrl.TypeName.LastIndexOf('.') + 1)
                : ctrl.TypeName;
            string normTypeName = ctrl.TypeName.ToUpperInvariant();
            var ucModel = _userControlResolver(ctrl.TypeName)
                       ?? _userControlResolver(shortName)
                       ?? _userControlResolver(normTypeName);
            if (ucModel != null)
            {
                return CreateLiveUserControlVisual(ctrl, ucModel);
            }
        }

        string normType = ctrl.TypeName.ToUpperInvariant();
        if (normType.StartsWith("VB.", StringComparison.OrdinalIgnoreCase))
        {
            normType = normType[3..];
        }

        string ctrlName = ctrl.Name;
        string modName = targetModuleName ?? _model.Name;

        void DispatchEvent(string eventName)
        {
            try
            {
                if (ctrl.Index.HasValue)
                {
                    _host.InvokeProcedure($"{ctrlName}_{eventName}", modName, VbValue.FromLong(ctrl.Index.Value));
                }
                else
                {
                    _host.InvokeProcedure($"{ctrlName}_{eventName}", modName);
                }

                if (!string.IsNullOrEmpty(parentControlPrefix))
                {
                    if (ctrl.Index.HasValue)
                    {
                        _host.InvokeProcedure($"{parentControlPrefix}_{ctrlName}_{eventName}", _model.Name, VbValue.FromLong(ctrl.Index.Value));
                    }
                    else
                    {
                        _host.InvokeProcedure($"{parentControlPrefix}_{ctrlName}_{eventName}", _model.Name);
                    }
                }
            }
            catch (Exception ex)
            {
                _host.Context.WriteDebugPrint($"[Error al ejecutar {ctrlName}_{eventName}]: {ex.Message}");
            }
        }

        switch (normType)
        {
            case "COMMANDBUTTON":
                var btn = new Button
                {
                    IsEnabled = ctrl.Enabled,
                    Visibility = ctrl.Visible ? Visibility.Visible : Visibility.Hidden,
                    Background = VbColorHelper.ToBrush(ctrl.BackColorHex, SystemColors.ControlBrush),
                    Foreground = VbColorHelper.ToBrush(ctrl.ForeColorHex, SystemColors.ControlTextBrush)
                };

                var liveBmp = VbImageHelper.LoadBitmapFromBytes(ctrl.PictureData);
                if (liveBmp != null && (ctrl.Style == 1 || !string.IsNullOrEmpty(ctrl.Picture) || ctrl.PictureData != null))
                {
                    var liveImg = new System.Windows.Controls.Image
                    {
                        Source = liveBmp,
                        Stretch = Stretch.None,
                        Width = liveBmp.PixelWidth,
                        Height = liveBmp.PixelHeight,
                        SnapsToDevicePixels = true,
                        VerticalAlignment = VerticalAlignment.Center,
                        HorizontalAlignment = HorizontalAlignment.Center
                    };

                    string cap = string.IsNullOrEmpty(ctrl.Caption) ? ctrl.Name : ctrl.Caption;
                    var txtBlock = new TextBlock
                    {
                        Text = cap,
                        VerticalAlignment = VerticalAlignment.Center,
                        HorizontalAlignment = HorizontalAlignment.Center
                    };

                    if (string.IsNullOrEmpty(ctrl.Caption))
                    {
                        btn.Content = liveImg;
                    }
                    else
                    {
                        switch (ctrl.PictureAlignment)
                        {
                            case PictureAlignment.Bottom:
                                var spBottom = new StackPanel { Orientation = Orientation.Vertical, HorizontalAlignment = HorizontalAlignment.Center, VerticalAlignment = VerticalAlignment.Center };
                                spBottom.Children.Add(txtBlock);
                                liveImg.Margin = new Thickness(0, 2, 0, 0);
                                spBottom.Children.Add(liveImg);
                                btn.Content = spBottom;
                                break;
                            case PictureAlignment.Left:
                                var spLeft = new StackPanel { Orientation = Orientation.Horizontal, HorizontalAlignment = HorizontalAlignment.Center, VerticalAlignment = VerticalAlignment.Center };
                                liveImg.Margin = new Thickness(0, 0, 4, 0);
                                spLeft.Children.Add(liveImg);
                                spLeft.Children.Add(txtBlock);
                                btn.Content = spLeft;
                                break;
                            case PictureAlignment.Right:
                                var spRight = new StackPanel { Orientation = Orientation.Horizontal, HorizontalAlignment = HorizontalAlignment.Center, VerticalAlignment = VerticalAlignment.Center };
                                spRight.Children.Add(txtBlock);
                                liveImg.Margin = new Thickness(4, 0, 0, 0);
                                spRight.Children.Add(liveImg);
                                btn.Content = spRight;
                                break;
                            case PictureAlignment.Center:
                                var gridCenter = new Grid { HorizontalAlignment = HorizontalAlignment.Center, VerticalAlignment = VerticalAlignment.Center };
                                gridCenter.Children.Add(liveImg);
                                gridCenter.Children.Add(txtBlock);
                                btn.Content = gridCenter;
                                break;
                            case PictureAlignment.Top:
                            default:
                                var spTop = new StackPanel { Orientation = Orientation.Vertical, HorizontalAlignment = HorizontalAlignment.Center, VerticalAlignment = VerticalAlignment.Center };
                                liveImg.Margin = new Thickness(0, 0, 0, 2);
                                spTop.Children.Add(liveImg);
                                spTop.Children.Add(txtBlock);
                                btn.Content = spTop;
                                break;
                        }
                    }
                }
                else
                {
                    btn.Content = string.IsNullOrEmpty(ctrl.Caption) ? ctrl.Name : ctrl.Caption;
                }

                btn.Click += (s, e) => DispatchEvent("Click");
                return btn;

            case "TEXTBOX":
                var tb = new TextBox
                {
                    Text = ctrl.Text,
                    IsEnabled = ctrl.Enabled,
                    Visibility = ctrl.Visible ? Visibility.Visible : Visibility.Hidden,
                    Background = VbColorHelper.ToBrush(ctrl.BackColorHex, SystemColors.WindowBrush),
                    Foreground = VbColorHelper.ToBrush(ctrl.ForeColorHex, SystemColors.WindowTextBrush)
                };
                if (ctrl.MultiLine == true)
                {
                    tb.AcceptsReturn = true;
                    tb.TextWrapping = TextWrapping.Wrap;
                    tb.VerticalScrollBarVisibility = ScrollBarVisibility.Auto;
                }
                tb.TextChanged += (s, e) => DispatchEvent("Change");
                return tb;

            case "LABEL":
                var lbl = new TextBlock
                {
                    Text = string.IsNullOrEmpty(ctrl.Caption) ? ctrl.Name : ctrl.Caption,
                    IsEnabled = ctrl.Enabled,
                    Visibility = ctrl.Visible ? Visibility.Visible : Visibility.Hidden,
                    Foreground = VbColorHelper.ToBrush(ctrl.ForeColorHex, SystemColors.ControlTextBrush),
                    VerticalAlignment = VerticalAlignment.Center
                };
                lbl.MouseDown += (s, e) => DispatchEvent("Click");
                return lbl;

            case "CHECKBOX":
                var chk = new CheckBox
                {
                    Content = string.IsNullOrEmpty(ctrl.Caption) ? ctrl.Name : ctrl.Caption,
                    IsEnabled = ctrl.Enabled,
                    Visibility = ctrl.Visible ? Visibility.Visible : Visibility.Hidden,
                    Foreground = VbColorHelper.ToBrush(ctrl.ForeColorHex, SystemColors.ControlTextBrush)
                };
                chk.Click += (s, e) => DispatchEvent("Click");
                return chk;

            case "OPTIONBUTTON":
                var rad = new RadioButton
                {
                    Content = string.IsNullOrEmpty(ctrl.Caption) ? ctrl.Name : ctrl.Caption,
                    IsEnabled = ctrl.Enabled,
                    Visibility = ctrl.Visible ? Visibility.Visible : Visibility.Hidden,
                    Foreground = VbColorHelper.ToBrush(ctrl.ForeColorHex, SystemColors.ControlTextBrush)
                };
                rad.Click += (s, e) => DispatchEvent("Click");
                return rad;

            case "LISTBOX":
                var lb = new ListBox
                {
                    IsEnabled = ctrl.Enabled,
                    Visibility = ctrl.Visible ? Visibility.Visible : Visibility.Hidden
                };
                lb.SelectionChanged += (s, e) => DispatchEvent("Click");
                lb.MouseDoubleClick += (s, e) => DispatchEvent("DblClick");
                return lb;

            case "COMBOBOX":
                var cb = new ComboBox
                {
                    IsEnabled = ctrl.Enabled,
                    Visibility = ctrl.Visible ? Visibility.Visible : Visibility.Hidden,
                    IsEditable = true
                };
                cb.SelectionChanged += (s, e) => DispatchEvent("Click");
                return cb;

            case "FRAME":
                var gb = new GroupBox
                {
                    Header = string.IsNullOrEmpty(ctrl.Caption) ? ctrl.Name : ctrl.Caption,
                    IsEnabled = ctrl.Enabled,
                    Visibility = ctrl.Visible ? Visibility.Visible : Visibility.Hidden,
                    BorderBrush = new SolidColorBrush(Color.FromRgb(208, 206, 191)),
                    BorderThickness = new Thickness(1),
                    Background = VbColorHelper.ToBrush(ctrl.BackColorHex, Brushes.Transparent),
                    Padding = new Thickness(2)
                };
                var frameCanvas = new Canvas
                {
                    ClipToBounds = true,
                    Background = Brushes.Transparent
                };
                gb.Content = frameCanvas;
                return gb;

            case "PICTUREBOX":
                var picBorder = new Border
                {
                    Background = VbColorHelper.ToBrush(ctrl.BackColorHex, Brushes.White),
                    BorderBrush = new SolidColorBrush(Color.FromRgb(128, 128, 128)),
                    BorderThickness = new Thickness(ctrl.BorderStyle == 0 ? 0 : 1),
                    ClipToBounds = true
                };
                var picCanvas = new Canvas
                {
                    ClipToBounds = true,
                    Background = Brushes.Transparent
                };

                var livePicBmp = VbImageHelper.LoadBitmapFromBytes(ctrl.PictureData);
                if (livePicBmp != null)
                {
                    if (ctrl.AutoSize)
                    {
                        ctrl.Width = (int)(livePicBmp.PixelWidth * FormDesignerControl.TwipsPerPixel);
                        ctrl.Height = (int)(livePicBmp.PixelHeight * FormDesignerControl.TwipsPerPixel);
                    }

                    var imgElem = new System.Windows.Controls.Image
                    {
                        Source = livePicBmp,
                        Stretch = Stretch.None,
                        HorizontalAlignment = HorizontalAlignment.Left,
                        VerticalAlignment = VerticalAlignment.Top
                    };
                    Canvas.SetLeft(imgElem, 0);
                    Canvas.SetTop(imgElem, 0);
                    picCanvas.Children.Add(imgElem);
                }

                picBorder.Child = picCanvas;
                picBorder.MouseDown += (s, e) => DispatchEvent("Click");
                return picBorder;

            case "TIMER":
                int intervalMs = ctrl.Interval;
                if (intervalMs <= 0)
                {
                    var intervalProp = ctrl.CustomProperties.Find(p => p.Name.Equals("Interval", StringComparison.OrdinalIgnoreCase));
                    if (intervalProp != null && int.TryParse(intervalProp.Value, out int iv) && iv > 0)
                    {
                        intervalMs = iv;
                    }
                }

                var timer = new DispatcherTimer
                {
                    Interval = TimeSpan.FromMilliseconds(Math.Max(1, intervalMs > 0 ? intervalMs : 1)),
                    IsEnabled = ctrl.Enabled && intervalMs > 0
                };
                timer.Tick += (s, e) =>
                {
                    if (ctrl.Enabled && ctrl.Interval > 0)
                    {
                        DispatchEvent("Timer");
                    }
                };
                _activeTimers.Add(timer);
                _controlTimers[ctrl.Name] = timer;
                if (ctrl.Enabled && intervalMs > 0)
                {
                    timer.Start();
                }

                // Un Timer no es visible en tiempo de ejecución en VB6
                return null;

            default:
                // Para controles OCX ActiveX (alojados interactivamente en ActiveXRuntimeHost con UserMode = True) y otros controles gráficos
                var genericVisual = ControlVisualRenderer.CreateRuntimeVisual(ctrl);
                if (genericVisual != null)
                {
                    if (genericVisual is IDisposable dispHost)
                    {
                        _disposableRuntimeHosts.Add(dispHost);
                    }
                    else if (genericVisual is Grid containerGrid && containerGrid.Children.Count > 0 && containerGrid.Children[0] is IDisposable childDisp)
                    {
                        _disposableRuntimeHosts.Add(childDisp);
                    }

                    ActiveXRuntimeHost? axRtHost = genericVisual as ActiveXRuntimeHost
                        ?? (genericVisual is Grid g && g.Children.Count > 0 ? g.Children[0] as ActiveXRuntimeHost : null);

                    if (axRtHost != null)
                    {
                        axRtHost.RuntimeExtenderBoundsChanged += host =>
                        {
                            Dispatcher.Invoke(() =>
                            {
                                Canvas.SetLeft(genericVisual, host.AxControl.Extender.Left / FormDesignModel.TwipsPerPixel);
                                Canvas.SetTop(genericVisual, host.AxControl.Extender.Top / FormDesignModel.TwipsPerPixel);
                                genericVisual.Width = Math.Max(16, host.AxControl.Extender.Width / FormDesignModel.TwipsPerPixel);
                                genericVisual.Height = Math.Max(16, host.AxControl.Extender.Height / FormDesignModel.TwipsPerPixel);
                            });
                        };

                        // Fase 4: Enlazar eventos COM en vivo (IConnectionPoint / ActiveXEventSink)
                        axRtHost.ComEventFired += invocation =>
                        {
                            Dispatcher.Invoke(() =>
                            {
                                try
                                {
                                    var procArgs = new VbValue[invocation.Arguments.Length];
                                    for (int i = 0; i < invocation.Arguments.Length; i++)
                                    {
                                        var arg = invocation.Arguments[i];
                                        if (arg.RawValue != null && Marshal.IsComObject(arg.RawValue))
                                        {
                                            procArgs[i] = LiveControlProxy.ConvertComResultToVbValue(arg.RawValue, $"Arg{i}", Dispatcher);
                                        }
                                        else
                                        {
                                            procArgs[i] = arg;
                                        }
                                    }

                                    string procName = $"{ctrlName}_{invocation.EventName}";
                                    _host.InvokeProcedure(procName, modName, procArgs);

                                    if (!string.IsNullOrEmpty(parentControlPrefix))
                                    {
                                        _host.InvokeProcedure($"{parentControlPrefix}_{ctrlName}_{invocation.EventName}", _model.Name, procArgs);
                                    }

                                    // Propagar parámetros ByRef modificados de vuelta al OCX nativo
                                    for (int i = 0; i < invocation.Arguments.Length; i++)
                                    {
                                        if (invocation.IsByRef[i])
                                        {
                                            invocation.UpdateArgumentValue(i, procArgs[i]);
                                        }
                                    }
                                }
                                catch (Exception ex)
                                {
                                    _host.Context.WriteDebugPrint($"[Error al ejecutar {ctrlName}_{invocation.EventName}]: {ex.Message}");
                                }
                            });
                        };

                        // Fallback reactivo si el control es sin ventana o si el usuario hace clic sobre el contenedor
                        axRtHost.PreviewMouseLeftButtonDown += (s, e) =>
                        {
                            if (ctrl.Enabled && (axRtHost.AxControl.IsWindowless || e.OriginalSource == axRtHost))
                            {
                                DispatchEvent(e.ClickCount == 2 ? "DblClick" : "Click");
                            }
                        };
                    }
                    else
                    {
                        genericVisual.MouseLeftButtonDown += (s, e) =>
                        {
                            if (ctrl.Enabled)
                            {
                                if (e.ClickCount == 2)
                                {
                                    DispatchEvent("DblClick");
                                }
                                else
                                {
                                    DispatchEvent("Click");
                                }
                            }
                        };
                    }

                    genericVisual.IsEnabled = ctrl.Enabled;
                    genericVisual.Visibility = ctrl.Visible ? Visibility.Visible : Visibility.Hidden;
                }
                return genericVisual;
        }
    }

    private FrameworkElement CreateLiveUserControlVisual(FormDesignerControl ctrl, FormDesignModel ucModel)
    {
        string? containerBackHex = ctrl.ParentControl?.BackColorHex ?? _model.BackColorHex;
        string? containerForeHex = ctrl.ParentControl?.ForeColorHex ?? _model.ForeColorHex;
        var containerFont = ctrl.ParentControl?.Font ?? _model.Font;

        var ucInstance = new VbUserControlInstance(
            ctrl,
            ucModel,
            isRuntime: true,
            containerBackColorHex: containerBackHex,
            containerForeColorHex: containerForeHex,
            containerFont: containerFont);

        _userControlInstances[ctrl] = ucInstance;
        _disposableRuntimeHosts.Add(ucInstance);

        var ucBorder = new Border
        {
            Background = ucInstance.Surface.BackStyle == 0
                ? Brushes.Transparent
                : VbColorHelper.ToBrush(ctrl.BackColorHex ?? ucModel.BackColorHex, SystemColors.ControlBrush),
            BorderBrush = new SolidColorBrush(Color.FromRgb(140, 140, 140)),
            BorderThickness = new Thickness((ctrl.BorderStyle ?? ucInstance.Surface.BorderStyle) == 0 ? 0 : 1),
            ClipToBounds = true,
            Visibility = ctrl.Visible ? Visibility.Visible : Visibility.Hidden,
            IsEnabled = ctrl.Enabled
        };

        var ucRootGrid = new Grid
        {
            ClipToBounds = true,
            Background = Brushes.Transparent
        };

        var surfaceImage = new Image
        {
            Stretch = Stretch.Fill,
            SnapsToDevicePixels = true,
            IsHitTestVisible = false
        };
        RenderOptions.SetBitmapScalingMode(surfaceImage, BitmapScalingMode.NearestNeighbor);

        var drawCmdCanvas = new Canvas
        {
            ClipToBounds = true,
            Background = Brushes.Transparent,
            IsHitTestVisible = false
        };

        var constituentsCanvas = new Canvas
        {
            ClipToBounds = true,
            Background = Brushes.Transparent
        };

        var hostedChildrenCanvas = new Canvas
        {
            ClipToBounds = true,
            Background = Brushes.Transparent
        };

        ucRootGrid.Tag = hostedChildrenCanvas; // Devuelto por GetContainerInnerCanvas para hijos contenedores sin duplicación
        ucRootGrid.Children.Add(surfaceImage);
        ucRootGrid.Children.Add(drawCmdCanvas);
        ucRootGrid.Children.Add(constituentsCanvas);
        ucRootGrid.Children.Add(hostedChildrenCanvas);
        ucBorder.Child = ucRootGrid;

        // Enrutar Debug.Print y RaiseEvent desde el contexto aislado de esta instancia hacia el formulario padre
        ucInstance.Context.OnDebugPrint += msg => _host.Context.WriteDebugPrint(msg);
        ucInstance.Context.OnRaiseEvent += (eventName, eventArgs, _, _) =>
        {
            Dispatcher.Invoke(() =>
            {
                try
                {
                    VbValue[] finalArgs;
                    if (ctrl.Index.HasValue)
                    {
                        finalArgs = new VbValue[eventArgs.Length + 1];
                        finalArgs[0] = VbValue.FromLong(ctrl.Index.Value);
                        Array.Copy(eventArgs, 0, finalArgs, 1, eventArgs.Length);
                    }
                    else
                    {
                        finalArgs = eventArgs;
                    }
                    _host.InvokeProcedure($"{ctrl.Name}_{eventName}", _model.Name, finalArgs);
                }
                catch (Exception ex)
                {
                    _host.Context.WriteDebugPrint($"[Error en evento {ctrl.Name}_{eventName}]: {ex.Message}");
                }
            });
        };

        // Construir controles constituyentes dentro del contexto aislado de ucInstance (incluyendo Timers privados)
        foreach (var child in ucInstance.Constituents)
        {
            if (child.TypeName.Equals("VB.Menu", StringComparison.OrdinalIgnoreCase))
                continue;

            string childNormType = child.TypeName.StartsWith("VB.", StringComparison.OrdinalIgnoreCase)
                ? child.TypeName[3..].ToUpperInvariant()
                : child.TypeName.ToUpperInvariant();

            if (childNormType == "TIMER")
            {
                int iv = child.Interval > 0 ? child.Interval : (child.GetCustomPropertyInt("Interval") ?? 0);
                var ucTimer = new DispatcherTimer
                {
                    Interval = TimeSpan.FromMilliseconds(Math.Max(1, iv > 0 ? iv : 50)),
                    IsEnabled = child.Enabled && iv > 0
                };
                string timerName = child.Name;
                ucTimer.Tick += (_, _) =>
                {
                    if (child.Enabled && child.Interval > 0)
                    {
                        ucInstance.Host.InvokeProcedure($"{timerName}_Timer", ucInstance.ContainerName);
                    }
                };
                _activeTimers.Add(ucTimer);
                var timerDummy = new FrameworkElement { Name = child.Name };
                var timerProxy = new LiveControlProxy(child, timerDummy, ucTimer);
                ucInstance.RegisterRuntimeConstituentProxy(child, timerProxy);
                continue;
            }

            var childVisual = CreateConstituentControlVisualForInstance(child, ucInstance);
            if (childVisual != null)
            {
                Canvas.SetLeft(childVisual, child.LeftPixels);
                Canvas.SetTop(childVisual, child.TopPixels);
                childVisual.Width = child.WidthPixels;
                childVisual.Height = child.HeightPixels;
                constituentsCanvas.Children.Add(childVisual);

                var childProxy = new LiveControlProxy(child, childVisual);
                ucInstance.RegisterRuntimeConstituentProxy(child, childProxy);
            }
        }

        void SyncSurfaceVisuals()
        {
            if (ucInstance.Surface.BackStyle == 0)
            {
                ucBorder.Background = Brushes.Transparent;
            }
            else if (!string.IsNullOrWhiteSpace(ucInstance.Surface.BackColorHex))
            {
                ucBorder.Background = VbColorHelper.ToBrush(ucInstance.Surface.BackColorHex, SystemColors.ControlBrush);
            }

            surfaceImage.Source = ControlVisualRenderer.CreateSurfaceBitmapSource(ucInstance.Surface);
            drawCmdCanvas.Children.Clear();
            if (!ucInstance.Surface.HasRenderedBitmap && ucInstance.Surface.DrawCommands.Count > 0)
            {
                ControlVisualRenderer.RenderCapturedDrawCommands(drawCmdCanvas, ucInstance.Surface.DrawCommands);
            }
        }

        ucInstance.SurfaceVisualUpdated = () =>
        {
            if (Dispatcher.CheckAccess()) SyncSurfaceVisuals();
            else Dispatcher.Invoke(SyncSurfaceVisuals);
        };

        try
        {
            ucInstance.InitializeLifecycle(isNewToolboxInstance: false, registerDefaultConstituents: false);
            SyncSurfaceVisuals();
        }
        catch (Exception ex)
        {
            _host.Context.WriteDebugPrint($"[Error al inicializar UserControl {ctrl.Name}]: {ex.Message}");
        }

        // Eventos interactivos de ratón hacia el UserControl (con coordenadas en ScaleMode del UserControl)
        ucBorder.MouseLeftButtonDown += (_, e) =>
        {
            if (!ctrl.Enabled) return;
            var pos = e.GetPosition(ucBorder);
            double sx = ucInstance.Surface.ConvertScaleUnits(pos.X, 3, ucInstance.Surface.ScaleMode, isX: true);
            double sy = ucInstance.Surface.ConvertScaleUnits(pos.Y, 3, ucInstance.Surface.ScaleMode, isX: false);
            ucInstance.Host.InvokeProcedure("UserControl_MouseDown", ucInstance.ContainerName, VbValue.FromInteger(1), VbValue.FromInteger(0), VbValue.FromSingle((float)sx), VbValue.FromSingle((float)sy));
            if (e.ClickCount == 2)
            {
                ucInstance.Host.InvokeProcedure("UserControl_DblClick", ucInstance.ContainerName);
                if (!ucInstance.Host.HasProcedure("UserControl_DblClick", ucInstance.ContainerName))
                {
                    if (ctrl.Index.HasValue) _host.InvokeProcedure($"{ctrl.Name}_DblClick", _model.Name, VbValue.FromLong(ctrl.Index.Value));
                    else _host.InvokeProcedure($"{ctrl.Name}_DblClick", _model.Name);
                }
            }
            else
            {
                ucInstance.Host.InvokeProcedure("UserControl_Click", ucInstance.ContainerName);
                if (!ucInstance.Host.HasProcedure("UserControl_Click", ucInstance.ContainerName))
                {
                    if (ctrl.Index.HasValue) _host.InvokeProcedure($"{ctrl.Name}_Click", _model.Name, VbValue.FromLong(ctrl.Index.Value));
                    else _host.InvokeProcedure($"{ctrl.Name}_Click", _model.Name);
                }
            }
        };

        ucBorder.MouseLeftButtonUp += (_, e) =>
        {
            if (!ctrl.Enabled) return;
            var pos = e.GetPosition(ucBorder);
            double sx = ucInstance.Surface.ConvertScaleUnits(pos.X, 3, ucInstance.Surface.ScaleMode, isX: true);
            double sy = ucInstance.Surface.ConvertScaleUnits(pos.Y, 3, ucInstance.Surface.ScaleMode, isX: false);
            ucInstance.Host.InvokeProcedure("UserControl_MouseUp", ucInstance.ContainerName, VbValue.FromInteger(1), VbValue.FromInteger(0), VbValue.FromSingle((float)sx), VbValue.FromSingle((float)sy));
        };

        ucBorder.MouseMove += (_, e) =>
        {
            if (!ctrl.Enabled) return;
            var pos = e.GetPosition(ucBorder);
            int btn = e.LeftButton == System.Windows.Input.MouseButtonState.Pressed ? 1 : 0;
            double sx = ucInstance.Surface.ConvertScaleUnits(pos.X, 3, ucInstance.Surface.ScaleMode, isX: true);
            double sy = ucInstance.Surface.ConvertScaleUnits(pos.Y, 3, ucInstance.Surface.ScaleMode, isX: false);
            ucInstance.Host.InvokeProcedure("UserControl_MouseMove", ucInstance.ContainerName, VbValue.FromInteger((short)btn), VbValue.FromInteger(0), VbValue.FromSingle((float)sx), VbValue.FromSingle((float)sy));
        };

        return ucBorder;
    }

    private FrameworkElement? CreateConstituentControlVisualForInstance(FormDesignerControl child, VbUserControlInstance ownerInstance)
    {
        var visual = CreateLiveControlVisual(child, ownerInstance.ContainerName, null);
        if (visual is Button btn)
        {
            btn.Click += (_, _) => ownerInstance.Host.InvokeProcedure($"{child.Name}_Click", ownerInstance.ContainerName);
        }
        else if (visual is TextBox tb)
        {
            tb.TextChanged += (_, _) => ownerInstance.Host.InvokeProcedure($"{child.Name}_Change", ownerInstance.ContainerName);
        }
        else if (visual is CheckBox chk)
        {
            chk.Click += (_, _) => ownerInstance.Host.InvokeProcedure($"{child.Name}_Click", ownerInstance.ContainerName);
        }
        else if (visual is RadioButton rad)
        {
            rad.Click += (_, _) => ownerInstance.Host.InvokeProcedure($"{child.Name}_Click", ownerInstance.ContainerName);
        }
        else if (visual != null)
        {
            visual.MouseLeftButtonDown += (_, _) => ownerInstance.Host.InvokeProcedure($"{child.Name}_Click", ownerInstance.ContainerName);
        }
        return visual;
    }

    private void WireEvents()
    {
        // Enlazar despachador global de RaiseEvent desde UserControls hacia el formulario
        _host.Context.OnRaiseEvent += (eventName, eventArgs, containerName, activeInstanceName) =>
        {
            Dispatcher.Invoke(() =>
            {
                try
                {
                    string targetInstance = !string.IsNullOrEmpty(activeInstanceName)
                        ? activeInstanceName
                        : _model.GetAllControls().FirstOrDefault(c => c.TypeName.Equals(containerName, StringComparison.OrdinalIgnoreCase))?.Name ?? string.Empty;

                    if (string.IsNullOrEmpty(targetInstance))
                    {
                        targetInstance = containerName ?? string.Empty;
                    }

                    var ctrl = _model.GetAllControls().Find(c => c.Name.Equals(targetInstance, StringComparison.OrdinalIgnoreCase));
                    VbValue[] finalArgs;
                    if (ctrl?.Index.HasValue == true)
                    {
                        finalArgs = new VbValue[eventArgs.Length + 1];
                        finalArgs[0] = VbValue.FromLong(ctrl.Index.Value);
                        Array.Copy(eventArgs, 0, finalArgs, 1, eventArgs.Length);
                    }
                    else
                    {
                        finalArgs = eventArgs;
                    }

                    string procName = $"{targetInstance}_{eventName}";
                    _host.InvokeProcedure(procName, _model.Name, finalArgs);
                }
                catch (Exception ex)
                {
                    _host.Context.WriteDebugPrint($"[Error al despachar RaiseEvent {eventName}]: {ex.Message}");
                }
            });
        };

        Loaded += (s, e) =>
        {
            if (_model.IsUserControl)
            {
                try
                {
                    _host.InvokeProcedure("UserControl_Initialize", _model.Name);
                    _host.InvokeProcedure("UserControl_InitProperties", _model.Name);
                    _host.InvokeProcedure("UserControl_Resize", _model.Name);
                    _host.InvokeProcedure("UserControl_Show", _model.Name);
                    _host.InvokeProcedure("UserControl_Paint", _model.Name);
                    if (_host.Context.GetVariable("UserControl").RawValue is VbUserControlSurfaceProxy surf)
                    {
                        surf.OnRefreshRequested?.Invoke();
                    }
                }
                catch (Exception ex)
                {
                    _host.Context.WriteDebugPrint($"[Error en UserControl en Contenedor de Pruebas]: {ex.Message}");
                }
            }
            else
            {
                if (_host.HasProcedure("MDIForm_Load", _model.Name))
                {
                    _host.InvokeProcedure("MDIForm_Load", _model.Name);
                }
                else
                {
                    _host.InvokeProcedure("Form_Load", _model.Name);
                }
            }
        };

        FormCanvas.MouseDown += (s, e) =>
        {
            if (_model.IsUserControl)
            {
                _host.InvokeProcedure("UserControl_Click", _model.Name);
            }
            else
            {
                _host.InvokeProcedure("Form_Click", _model.Name);
            }
        };

        SizeChanged += (s, e) =>
        {
            if (_model.IsUserControl)
            {
                _host.InvokeProcedure("UserControl_Resize", _model.Name);
            }
            else
            {
                _host.InvokeProcedure("Form_Resize", _model.Name);
            }
        };

        Closing += (s, e) =>
        {
            if (_model.IsUserControl)
            {
                _host.InvokeProcedure("UserControl_Hide", _model.Name);
                _host.InvokeProcedure("UserControl_Terminate", _model.Name);
            }
            else
            {
                foreach (var ucInst in _userControlInstances.Values)
                {
                    ucInst.Terminate();
                }
                _host.InvokeProcedure("Form_Unload", _model.Name, VbValue.FromLong(0));
            }

            // Liberar ActiveXRuntimeHost ANTES de que WPF destruya el HWND nativo de la ventana y sus hijos Win32
            // (previene crashes en controles GDI+ como AlphaImgCtl / axLabelPlus durante UserControl_Terminate).
            foreach (var timer in _activeTimers)
            {
                timer.Stop();
            }
            _activeTimers.Clear();

            foreach (var disp in _disposableRuntimeHosts)
            {
                try { disp.Dispose(); } catch { }
            }
            _disposableRuntimeHosts.Clear();
        };

        Closed += (s, e) =>
        {
            lock (_openLiveWindows)
            {
                _openLiveWindows.Remove(this);
            }

            foreach (var timer in _activeTimers)
            {
                timer.Stop();
            }
            _activeTimers.Clear();

            foreach (var disp in _disposableRuntimeHosts)
            {
                try { disp.Dispose(); } catch { }
            }
            _disposableRuntimeHosts.Clear();

            _host.Context.ActiveForms.Remove(_model.Name);
            _host.Context.State = ExecutionState.Stopped;
        };
    }
}
