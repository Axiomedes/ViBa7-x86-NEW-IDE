using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using ViBa7.ProjectModel.Designers;

namespace ViBa7.ProjectModel.Execution;

/// <summary>
/// Instancia aislada de ejecución para un UserControl (.ctl) en modo Diseño o Tiempo de Ejecución (F5).
/// Garantiza que cada instancia en un formulario posea su propio VbExecutionContext, variables privadas m_*,
/// superficie GdiBackedSurface (HDC/HWND reales de 32-bpp), Ambient, Extender y controles constituyentes,
/// respetando estrictamente la máquina de estados del ciclo de vida de VB6.
/// </summary>
public sealed class VbUserControlInstance : ILiveControl, IDisposable
{
    private readonly FormDesignerControl _instanceCtrl;
    private readonly FormDesignModel _ucModel;
    private readonly List<FormDesignerControl> _clonedConstituents;
    private readonly List<VbDesignTimeControlProxy> _designConstituentProxies = [];
    private readonly Dictionary<string, string> _lastCustomPropSnapshot = new(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<string, string> _lastFontPropSnapshot = new(StringComparer.OrdinalIgnoreCase);

    private string _loadedSourceSignature = string.Empty;
    private int _lastWidthTwips;
    private int _lastHeightTwips;
    private string? _lastCaption;
    private string? _lastText;
    private string? _lastBackColorHex;
    private string? _lastForeColorHex;
    private bool _isPainting;
    private bool _isInitialized;
    private bool _disposed;

    public string Name => _instanceCtrl.Name;
    public string TypeName => _instanceCtrl.TypeName;
    public string ContainerName { get; }
    public bool IsRuntime { get; }

    public VbExecutionContext Context { get; }
    public LiveExecutionHost Host { get; }
    public VbUserControlSurfaceProxy Surface { get; }
    public VbAmbientProvider Ambient => Surface.AmbientProvider;
    public IReadOnlyList<FormDesignerControl> Constituents => _clonedConstituents;

    /// <summary>
    /// Se dispara cada vez que la superficie gráfica GDI/GDI+ se repinta (ej. tras Refresh o Timer).
    /// </summary>
    public Action? SurfaceVisualUpdated { get; set; }

    public VbUserControlInstance(
        FormDesignerControl instanceCtrl,
        FormDesignModel ucModel,
        bool isRuntime = false,
        string? containerBackColorHex = null,
        string? containerForeColorHex = null,
        FormFontDescription? containerFont = null,
        IntPtr explicitContainerHwnd = default)
    {
        _instanceCtrl = instanceCtrl ?? throw new ArgumentNullException(nameof(instanceCtrl));
        _ucModel = ucModel ?? throw new ArgumentNullException(nameof(ucModel));
        IsRuntime = isRuntime;
        ContainerName = string.IsNullOrWhiteSpace(ucModel.Name) ? "UserControl" : ucModel.Name;

        Surface = new VbUserControlSurfaceProxy(
            instanceCtrl,
            ucModel,
            isRuntime,
            containerBackColorHex,
            containerForeColorHex,
            containerFont,
            explicitContainerHwnd);

        _clonedConstituents = ucModel.Children.Select(c => c.Clone()).ToList();

        Context = new VbExecutionContext
        {
            GlobalErrorMode = OnErrorHandling.ResumeNext,
            ImplicitTarget = Surface,
            ActiveControlInstanceName = instanceCtrl.Name
        };

        Host = new LiveExecutionHost(Context);

        Context.ModuleVariables["UserControl"] = VbValue.FromObject(Surface);
        Context.ModuleVariables["Me"] = VbValue.FromObject(Surface);
        Context.ModuleVariables["Ambient"] = VbValue.FromObject(Surface.AmbientProvider);
        Context.ModuleVariables["Extender"] = VbValue.FromObject(Surface.ExtenderObject);

        Surface.OnRefreshRequested = HandleRefreshRequested;
    }

    public string LoadedSourceSignature => _loadedSourceSignature;

    /// <summary>
    /// Registra controles constituyentes vivos externos (ej. controles WPF/Timers creados por LiveFormWindow en F5).
    /// Si no se suministran, se registran proxies autónomos de constituyentes.
    /// </summary>
    public void RegisterRuntimeConstituentProxy(FormDesignerControl childModel, ILiveControl liveProxy)
    {
        if (childModel.Index.HasValue)
        {
            if (!Context.ModuleVariables.TryGetValue(childModel.Name, out var existing) ||
                existing.RawValue is not LiveControlArray arr)
            {
                arr = new LiveControlArray(childModel.Name);
                Context.ModuleVariables[childModel.Name] = VbValue.FromObject(arr);
            }
            arr.Add(childModel.Index.Value, liveProxy);
        }
        else
        {
            Context.ModuleVariables[childModel.Name] = VbValue.FromObject(liveProxy);
        }
    }

    /// <summary>
    /// Ejecuta la secuencia inicial del ciclo de vida de VB6:
    /// Initialize -> (InitProperties para controles nuevos | ReadProperties(PropBag) para controles persistidos) -> Resize -> Show -> Paint.
    /// </summary>
    public void InitializeLifecycle(bool isNewToolboxInstance = false, bool registerDefaultConstituents = true)
    {
        if (_isInitialized || _disposed)
            return;

        _isInitialized = true;
        _loadedSourceSignature = ComputeSourceSignature(_ucModel);

        if (registerDefaultConstituents)
        {
            RegisterDesignConstituentsRecursive(_clonedConstituents);
        }

        if (string.IsNullOrWhiteSpace(_ucModel.SourceCode))
        {
            ApplyCustomPropertiesDirectToConstituents();
            CaptureControlSnapshot();
            return;
        }

        try
        {
            Host.LoadSourceCode(_ucModel.SourceCode, ContainerName, _ucModel.SourceFilePath);

            // Reasegurar referencias intrínsecas por si alguna línea Dim homónima intentó tocarlas
            Context.ModuleVariables["UserControl"] = VbValue.FromObject(Surface);
            Context.ModuleVariables["Me"] = VbValue.FromObject(Surface);
            Context.ModuleVariables["Ambient"] = VbValue.FromObject(Surface.AmbientProvider);
            Context.ModuleVariables["Extender"] = VbValue.FromObject(Surface.ExtenderObject);

            Surface.PrepareSurfaceForPaint();

            // 1. UserControl_Initialize
            Host.InvokeProcedure("UserControl_Initialize", ContainerName);

            // 2. Bifurcación estricta VB6: InitProperties (instancia recién soltada) vs ReadProperties (instancia cargada)
            bool hasPersistedData = !isNewToolboxInstance;

            if (!hasPersistedData)
            {
                Host.InvokeProcedure("UserControl_InitProperties", ContainerName);
            }
            else if (Host.HasProcedure("UserControl_ReadProperties", ContainerName))
            {
                var readKeys = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                var propBag = BuildTrackingPropertyBag(readKeys);
                Context.ModuleVariables["PropBag"] = VbValue.FromObject(propBag);
                Host.InvokeProcedure("UserControl_ReadProperties", ContainerName, VbValue.FromObject(propBag));

                // Aplicar únicamente propiedades explícitas del .frm que el autor del .ctl no haya leído en ReadProperties
                ApplyUnreadPersistedProperties(readKeys);
            }
            else
            {
                Host.InvokeProcedure("UserControl_InitProperties", ContainerName);
                ApplyUnreadPersistedProperties(new HashSet<string>(StringComparer.OrdinalIgnoreCase));
            }

            // 3. UserControl_Resize
            Host.InvokeProcedure("UserControl_Resize", ContainerName);

            // 4. UserControl_Show
            Host.InvokeProcedure("UserControl_Show", ContainerName);

            // 5. Captura y UserControl_Paint final (respetando AutoRedraw)
            ExecutePaintPass(clearBeforePaint: !Surface.AutoRedraw && !Surface.GdiSurface.TryExtractBgraPixels(out _, out _, out _));
        }
        catch
        {
            // Sandbox resiliente: conservar píxeles y estado alcanzados hasta el punto del fallo
            Surface.CaptureRenderedSurface();
        }

        CaptureControlSnapshot();
    }

    /// <summary>
    /// Sincroniza en caliente los cambios efectuados sobre el FormDesignerControl (edición en PropertyGrid o redimensionado)
    /// ejecutando `Property Let` / `Property Set` con sus validadores internos sin reiniciar el UserControl.
    /// </summary>
    public void SyncFromDesignerControl()
    {
        if (_disposed) return;

        if (!_isInitialized)
        {
            InitializeLifecycle();
            return;
        }

        bool needsRepaint = false;

        // 1. Detectar cambios de geometría -> UserControl_Resize
        int curW = _instanceCtrl.Width > 0 ? _instanceCtrl.Width : Surface.WidthTwips;
        int curH = _instanceCtrl.Height > 0 ? _instanceCtrl.Height : Surface.HeightTwips;
        if (curW != _lastWidthTwips || curH != _lastHeightTwips)
        {
            NotifyResize(curW, curH);
            needsRepaint = true;
        }

        // 2. Detectar cambios en propiedades estándar
        if (!string.Equals(_instanceCtrl.BackColorHex, _lastBackColorHex, StringComparison.OrdinalIgnoreCase) &&
            !string.IsNullOrWhiteSpace(_instanceCtrl.BackColorHex))
        {
            int vbBack = VbUserControlSurfaceProxy.HexToVbColor(_instanceCtrl.BackColorHex);
            Surface.BackColorHex = _instanceCtrl.BackColorHex;
            Host.InvokePropertyLetOrSet("BackColor", ContainerName, VbValue.FromLong(vbBack));
            needsRepaint = true;
        }

        if (!string.Equals(_instanceCtrl.ForeColorHex, _lastForeColorHex, StringComparison.OrdinalIgnoreCase) &&
            !string.IsNullOrWhiteSpace(_instanceCtrl.ForeColorHex))
        {
            int vbFore = VbUserControlSurfaceProxy.HexToVbColor(_instanceCtrl.ForeColorHex);
            Surface.ForeColorHex = _instanceCtrl.ForeColorHex;
            Host.InvokePropertyLetOrSet("ForeColor", ContainerName, VbValue.FromLong(vbFore));
            needsRepaint = true;
        }

        if (!string.Equals(_instanceCtrl.Caption, _lastCaption, StringComparison.Ordinal) &&
            !string.IsNullOrEmpty(_instanceCtrl.Caption))
        {
            Host.InvokePropertyLetOrSet("Caption", ContainerName, VbValue.FromString(_instanceCtrl.Caption));
            needsRepaint = true;
        }

        if (!string.Equals(_instanceCtrl.Text, _lastText, StringComparison.Ordinal) &&
            !string.IsNullOrEmpty(_instanceCtrl.Text))
        {
            Host.InvokePropertyLetOrSet("Text", ContainerName, VbValue.FromString(_instanceCtrl.Text));
            needsRepaint = true;
        }

        // 3. Detectar cambios en sub-objetos StdFont (IconFont, Caption1_Font, Font, etc.)
        foreach (var kvp in _instanceCtrl.FontProperties)
        {
            string sig = FormatFontSignature(kvp.Value);
            if (!_lastFontPropSnapshot.TryGetValue(kvp.Key, out string? prevSig) || prevSig != sig)
            {
                var stdFont = VbAmbientProvider.CreateStdFontObject(kvp.Value, kvp.Key);
                Host.InvokePropertySet(kvp.Key, ContainerName, VbValue.FromObject(stdFont));
                needsRepaint = true;
            }
        }

        // 4. Detectar cambios en CustomProperties y ejecutar Property Let + lectura de vuelta del valor validado
        foreach (var cp in _instanceCtrl.CustomProperties)
        {
            if (cp.IsBeginProperty) continue;
            if (!_lastCustomPropSnapshot.TryGetValue(cp.Name, out string? prevVal) ||
                !string.Equals(prevVal, cp.Value, StringComparison.Ordinal))
            {
                var parsedVal = VbUserControlDesignSandbox.ParsePropertyStringToVbValue(cp.Value, Context);
                if (Host.InvokePropertyLetOrSet(cp.Name, ContainerName, parsedVal))
                {
                    // Leer de vuelta Property Get para reflejar validadores internos (ej. IconCharCode, SafeRange)
                    var (got, validated) = Host.InvokePropertyGet(cp.Name, ContainerName);
                    if (got && !validated.IsEmpty && validated.VarType != VbVarType.Object)
                    {
                        cp.Value = FormatValidatedVbValueForControl(validated, cp.Value);
                    }
                }
                else if (VbUserControlSurfaceProxy.IsSurfacePropertyName(cp.Name))
                {
                    Surface.SetProperty(cp.Name, parsedVal);
                }
                needsRepaint = true;
            }
        }

        if (needsRepaint || !Surface.HasRenderedBitmap)
        {
            Repaint();
        }

        CaptureControlSnapshot();
    }

    public void NotifyResize(int widthTwips, int heightTwips)
    {
        if (_disposed) return;
        Surface.WidthTwips = Math.Max(15, widthTwips);
        Surface.HeightTwips = Math.Max(15, heightTwips);
        Surface.ExtenderObject.SetProperty("Width", VbValue.FromLong(Surface.WidthTwips));
        Surface.ExtenderObject.SetProperty("Height", VbValue.FromLong(Surface.HeightTwips));
        Surface.PrepareSurfaceForPaint();
        Host.InvokeProcedure("UserControl_Resize", ContainerName);
    }

    public void NotifyAmbientChanged(string propertyName)
    {
        if (_disposed) return;
        Host.InvokeProcedure("UserControl_AmbientChanged", ContainerName, VbValue.FromString(propertyName));
        Repaint();
    }

    public void Repaint()
    {
        if (_disposed) return;
        ExecutePaintPass(clearBeforePaint: !Surface.AutoRedraw);
    }

    private void HandleRefreshRequested()
    {
        if (_disposed || _isPainting) return;

        if (Host.HasProcedure("UserControl_Paint", ContainerName))
        {
            ExecutePaintPass(clearBeforePaint: !Surface.AutoRedraw);
        }
        else
        {
            Surface.CaptureRenderedSurface();
            SurfaceVisualUpdated?.Invoke();
        }
    }

    private void ExecutePaintPass(bool clearBeforePaint)
    {
        if (_disposed || _isPainting) return;

        _isPainting = true;
        try
        {
            if (clearBeforePaint)
            {
                Surface.DrawCommands.Clear();
                Surface.PrepareSurfaceForPaint();
            }

            if (Host.HasProcedure("UserControl_Paint", ContainerName))
            {
                Host.InvokeProcedure("UserControl_Paint", ContainerName);
            }

            Surface.CaptureRenderedSurface();
            SurfaceVisualUpdated?.Invoke();
        }
        finally
        {
            _isPainting = false;
        }
    }

    public VbPropertyBagRuntime WritePropertiesToBag()
    {
        var bag = new VbPropertyBagRuntime();
        if (!_disposed && Host.HasProcedure("UserControl_WriteProperties", ContainerName))
        {
            Host.InvokeProcedure("UserControl_WriteProperties", ContainerName, VbValue.FromObject(bag));
        }
        return bag;
    }

    public VbUserControlRenderState BuildRenderState()
    {
        var sizedNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var constituentDraws = new Dictionary<string, List<VbCapturedDrawCommand>>(StringComparer.OrdinalIgnoreCase);

        foreach (var proxy in _designConstituentProxies)
        {
            _ = proxy.GetProperty("Name");
            if (proxy.WasMovedOrSizedByCode)
            {
                sizedNames.Add(proxy.Name);
            }
            if (proxy.DrawCommands.Count > 0)
            {
                constituentDraws[proxy.Name] = proxy.DrawCommands;
            }
        }

        return new VbUserControlRenderState
        {
            Surface = Surface,
            Constituents = _clonedConstituents,
            SizedByCodeNames = sizedNames,
            ConstituentDrawCommands = constituentDraws,
            InferredCaption = InferCaption()
        };
    }

    #region ILiveControl (Acceso externo desde el formulario padre: uc1.Prop = x, uc1.Metodo)

    public VbValue GetProperty(string propertyName)
    {
        if (string.IsNullOrWhiteSpace(propertyName)) return VbValue.Empty;

        // 1. Propiedades del Extender gestionadas por el contenedor
        switch (propertyName.ToUpperInvariant())
        {
            case "NAME":
                return VbValue.FromString(_instanceCtrl.Name);
            case "INDEX":
                return VbValue.FromLong(_instanceCtrl.Index ?? 0);
            case "LEFT":
                return Surface.ExtenderObject.GetProperty("Left");
            case "TOP":
                return Surface.ExtenderObject.GetProperty("Top");
            case "WIDTH":
                return VbValue.FromLong(Surface.WidthTwips);
            case "HEIGHT":
                return VbValue.FromLong(Surface.HeightTwips);
            case "VISIBLE":
                return Surface.ExtenderObject.GetProperty("Visible");
            case "TAG":
                return Surface.ExtenderObject.GetProperty("Tag");
            case "TOOLTIPTEXT":
                return Surface.ExtenderObject.GetProperty("ToolTipText");
        }

        // 2. Public Property Get definida en el código del .ctl
        var (handled, res) = Host.InvokePropertyGet(propertyName, ContainerName);
        if (handled)
        {
            return res;
        }

        // 3. Propiedades de superficie expuestas o variables públicas de módulo
        if (Context.ModuleVariables.TryGetValue(propertyName, out var modVar) && !modVar.IsEmpty)
        {
            return modVar;
        }

        return Surface.GetProperty(propertyName);
    }

    public void SetProperty(string propertyName, VbValue value)
    {
        if (string.IsNullOrWhiteSpace(propertyName) || _disposed) return;

        switch (propertyName.ToUpperInvariant())
        {
            case "LEFT":
                _instanceCtrl.Left = (int)Math.Round(value.AsDouble());
                Surface.ExtenderObject.SetProperty("Left", VbValue.FromLong(_instanceCtrl.Left));
                return;
            case "TOP":
                _instanceCtrl.Top = (int)Math.Round(value.AsDouble());
                Surface.ExtenderObject.SetProperty("Top", VbValue.FromLong(_instanceCtrl.Top));
                return;
            case "WIDTH":
                _instanceCtrl.Width = Math.Max(15, (int)Math.Round(value.AsDouble()));
                NotifyResize(_instanceCtrl.Width, Surface.HeightTwips);
                Repaint();
                return;
            case "HEIGHT":
                _instanceCtrl.Height = Math.Max(15, (int)Math.Round(value.AsDouble()));
                NotifyResize(Surface.WidthTwips, _instanceCtrl.Height);
                Repaint();
                return;
            case "VISIBLE":
                _instanceCtrl.Visible = value.AsBoolean();
                Surface.ExtenderObject.SetProperty("Visible", VbValue.FromBoolean(_instanceCtrl.Visible));
                return;
            case "TAG":
                _instanceCtrl.SetCustomProperty("Tag", value.AsString());
                Surface.ExtenderObject.SetProperty("Tag", VbValue.FromString(value.AsString()));
                return;
            case "TOOLTIPTEXT":
                _instanceCtrl.SetCustomProperty("ToolTipText", value.AsString());
                Surface.ExtenderObject.SetProperty("ToolTipText", VbValue.FromString(value.AsString()));
                return;
        }

        if (Host.InvokePropertyLetOrSet(propertyName, ContainerName, value))
        {
            // Asegurar captura de superficie incluso si el Property Let dibujó directo sin llamar a UserControl_Paint
            if (Surface.AutoRedraw)
            {
                Surface.CaptureRenderedSurface();
                SurfaceVisualUpdated?.Invoke();
            }
            return;
        }

        Surface.SetProperty(propertyName, value);
    }

    public VbValue InvokeMethod(string methodName, VbValue[] args)
    {
        if (string.IsNullOrWhiteSpace(methodName) || _disposed) return VbValue.Empty;

        if (Host.HasProcedure(methodName, ContainerName))
        {
            var (_, res) = Host.InvokeProcedureWithResult(methodName, ContainerName, args);
            if (Surface.AutoRedraw)
            {
                Surface.CaptureRenderedSurface();
                SurfaceVisualUpdated?.Invoke();
            }
            return res;
        }

        if (methodName.Equals("Refresh", StringComparison.OrdinalIgnoreCase))
        {
            Repaint();
            return VbValue.Empty;
        }

        return Surface.InvokeMethod(methodName, args);
    }

    #endregion

    public void Terminate()
    {
        if (_disposed) return;
        try
        {
            if (_isInitialized && !string.IsNullOrWhiteSpace(_ucModel.SourceCode))
            {
                Host.InvokeProcedure("UserControl_Hide", ContainerName);
                Host.InvokeProcedure("UserControl_Terminate", ContainerName);
            }
        }
        catch
        {
        }
    }

    public void Dispose()
    {
        if (_disposed) return;
        Terminate();
        _disposed = true;
        Context.FlushAndReleasePinnedMemory();
        Surface.Dispose();
    }

    #region Helpers Internos

    private void RegisterDesignConstituentsRecursive(IEnumerable<FormDesignerControl> controls)
    {
        foreach (var ctrl in controls)
        {
            var proxy = new VbDesignTimeControlProxy(ctrl, Surface);
            _designConstituentProxies.Add(proxy);
            RegisterRuntimeConstituentProxy(ctrl, proxy);

            if (ctrl.Children.Count > 0)
            {
                RegisterDesignConstituentsRecursive(ctrl.Children);
            }
        }
    }

    private TrackingPropertyBag BuildTrackingPropertyBag(HashSet<string> readKeys)
    {
        var bag = new TrackingPropertyBag(readKeys);

        foreach (var exp in _ucModel.ExposedProperties)
        {
            if (!string.IsNullOrWhiteSpace(exp.DefaultValue))
            {
                bag.Inner.SetPropertyDirect(exp.Name, VbUserControlDesignSandbox.ParsePropertyStringToVbValue(exp.DefaultValue, Context));
            }
        }

        foreach (var cp in _instanceCtrl.CustomProperties)
        {
            if (cp.IsBeginProperty) continue;
            bag.Inner.SetPropertyDirect(cp.Name, VbUserControlDesignSandbox.ParsePropertyStringToVbValue(cp.Value, Context));
        }

        foreach (var fp in _instanceCtrl.FontProperties)
        {
            bag.Inner.SetPropertyDirect(fp.Key, VbValue.FromObject(VbAmbientProvider.CreateStdFontObject(fp.Value, fp.Key)));
        }

        if (_instanceCtrl.Font != null && !bag.Inner.Properties.ContainsKey("Font"))
        {
            bag.Inner.SetPropertyDirect("Font", VbValue.FromObject(VbAmbientProvider.CreateStdFontObject(_instanceCtrl.Font, "Font")));
        }

        foreach (var bp in _instanceCtrl.BinaryProperties)
        {
            bag.Inner.SetPropertyDirect(bp.Key, VbValue.FromObject(VbArray.FromByteArray(bp.Value)));
        }

        if (!string.IsNullOrWhiteSpace(_instanceCtrl.Caption) && !bag.Inner.Properties.ContainsKey("Caption"))
        {
            bag.Inner.SetPropertyDirect("Caption", VbValue.FromString(_instanceCtrl.Caption));
        }
        if (!string.IsNullOrWhiteSpace(_instanceCtrl.Text) && !bag.Inner.Properties.ContainsKey("Text"))
        {
            bag.Inner.SetPropertyDirect("Text", VbValue.FromString(_instanceCtrl.Text));
        }
        if (!string.IsNullOrWhiteSpace(_instanceCtrl.BackColorHex) && !bag.Inner.Properties.ContainsKey("BackColor"))
        {
            bag.Inner.SetPropertyDirect("BackColor", VbValue.FromLong(VbUserControlSurfaceProxy.HexToVbColor(_instanceCtrl.BackColorHex)));
        }
        if (!string.IsNullOrWhiteSpace(_instanceCtrl.ForeColorHex) && !bag.Inner.Properties.ContainsKey("ForeColor"))
        {
            bag.Inner.SetPropertyDirect("ForeColor", VbValue.FromLong(VbUserControlSurfaceProxy.HexToVbColor(_instanceCtrl.ForeColorHex)));
        }

        return bag;
    }

    private void ApplyUnreadPersistedProperties(HashSet<string> readKeys)
    {
        foreach (var fp in _instanceCtrl.FontProperties)
        {
            if (readKeys.Contains(fp.Key)) continue;
            Host.InvokePropertySet(fp.Key, ContainerName, VbValue.FromObject(VbAmbientProvider.CreateStdFontObject(fp.Value, fp.Key)));
        }

        foreach (var cp in _instanceCtrl.CustomProperties)
        {
            if (cp.IsBeginProperty || readKeys.Contains(cp.Name)) continue;
            var propVal = VbUserControlDesignSandbox.ParsePropertyStringToVbValue(cp.Value, Context);
            Host.InvokePropertyLetOrSet(cp.Name, ContainerName, propVal);
        }

        if (!string.IsNullOrWhiteSpace(_instanceCtrl.Caption) && !readKeys.Contains("Caption"))
        {
            Host.InvokePropertyLetOrSet("Caption", ContainerName, VbValue.FromString(_instanceCtrl.Caption));
        }
        if (!string.IsNullOrWhiteSpace(_instanceCtrl.Text) && !readKeys.Contains("Text"))
        {
            Host.InvokePropertyLetOrSet("Text", ContainerName, VbValue.FromString(_instanceCtrl.Text));
        }
    }

    private void ApplyCustomPropertiesDirectToConstituents()
    {
        string? customCaption = _instanceCtrl.GetCustomPropertyString("Caption")
            ?? (!string.IsNullOrWhiteSpace(_instanceCtrl.Caption) ? _instanceCtrl.Caption : null);

        if (!string.IsNullOrWhiteSpace(customCaption) && _clonedConstituents.Count > 0)
        {
            var primary = _clonedConstituents.FirstOrDefault(c => c.DisplayType is "Label" or "CommandButton" or "CheckBox" or "OptionButton");
            if (primary != null)
            {
                primary.Caption = customCaption;
            }
        }
    }

    private string? InferCaption()
    {
        string? cap = _instanceCtrl.GetCustomPropertyString("Caption") ?? _instanceCtrl.GetCustomPropertyString("Caption1");
        if (!string.IsNullOrWhiteSpace(cap)) return cap;

        string? txt = _instanceCtrl.GetCustomPropertyString("Text");
        if (!string.IsNullOrWhiteSpace(txt)) return txt;

        if (!string.IsNullOrWhiteSpace(_instanceCtrl.Caption)) return _instanceCtrl.Caption;
        if (!string.IsNullOrWhiteSpace(_instanceCtrl.Text)) return _instanceCtrl.Text;

        foreach (var key in new[] { "m_Caption", "m_Caption1", "m_Text", "m_sCaption", "m_strCaption", "elTex", "Caption", "Text" })
        {
            if (Context.ModuleVariables.TryGetValue(key, out var mv) && !mv.IsEmpty && !string.IsNullOrWhiteSpace(mv.AsString()))
            {
                return mv.AsString();
            }
        }

        var capProp = _ucModel.ExposedProperties.FirstOrDefault(p =>
            p.Name.Equals("Caption", StringComparison.OrdinalIgnoreCase) ||
            p.Name.Equals("Text", StringComparison.OrdinalIgnoreCase));
        if (capProp != null && !string.IsNullOrWhiteSpace(capProp.DefaultValue))
        {
            return capProp.DefaultValue.Trim('"');
        }

        return null;
    }

    private void CaptureControlSnapshot()
    {
        _lastWidthTwips = _instanceCtrl.Width > 0 ? _instanceCtrl.Width : Surface.WidthTwips;
        _lastHeightTwips = _instanceCtrl.Height > 0 ? _instanceCtrl.Height : Surface.HeightTwips;
        _lastCaption = _instanceCtrl.Caption;
        _lastText = _instanceCtrl.Text;
        _lastBackColorHex = _instanceCtrl.BackColorHex;
        _lastForeColorHex = _instanceCtrl.ForeColorHex;

        _lastCustomPropSnapshot.Clear();
        foreach (var cp in _instanceCtrl.CustomProperties)
        {
            if (!cp.IsBeginProperty)
            {
                _lastCustomPropSnapshot[cp.Name] = cp.Value;
            }
        }

        _lastFontPropSnapshot.Clear();
        foreach (var fp in _instanceCtrl.FontProperties)
        {
            _lastFontPropSnapshot[fp.Key] = FormatFontSignature(fp.Value);
        }
    }

    private static string FormatFontSignature(FormFontDescription f) =>
        $"{f.Name}|{f.Size.ToString(CultureInfo.InvariantCulture)}|{f.Weight}|{f.Italic}|{f.Underline}|{f.Strikethrough}|{f.Charset}";

    private static string FormatValidatedVbValueForControl(VbValue validated, string previousRaw)
    {
        if (validated.VarType == VbVarType.Boolean)
        {
            return validated.AsBoolean() ? "-1" : "0";
        }
        if (previousRaw.TrimStart().StartsWith("&H", StringComparison.OrdinalIgnoreCase) &&
            validated.VarType is VbVarType.Long or VbVarType.Integer)
        {
            return $"&H{(uint)validated.AsLong():X}&";
        }
        return validated.AsString();
    }

    public static string ComputeSourceSignature(FormDesignModel ucModel) =>
        $"{ucModel.Name}|{ucModel.ClientWidth}x{ucModel.ClientHeight}|{ucModel.SourceCode?.Length ?? 0}|{ucModel.SourceCode?.GetHashCode() ?? 0}";

    private sealed class TrackingPropertyBag : ILiveControl
    {
        private readonly HashSet<string> _readKeys;
        public VbPropertyBagRuntime Inner { get; } = new();

        public string Name => "PropBag";
        public string TypeName => "PropertyBag";

        public TrackingPropertyBag(HashSet<string> readKeys)
        {
            _readKeys = readKeys;
        }

        public VbValue GetProperty(string propertyName) => Inner.GetProperty(propertyName);
        public void SetProperty(string propertyName, VbValue value) => Inner.SetProperty(propertyName, value);

        public VbValue InvokeMethod(string methodName, VbValue[] args)
        {
            if (methodName.Equals("ReadProperty", StringComparison.OrdinalIgnoreCase) && args.Length > 0)
            {
                _readKeys.Add(args[0].AsString());
            }
            return Inner.InvokeMethod(methodName, args);
        }
    }

    #endregion
}
