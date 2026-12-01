using System;
using System.Collections.Generic;

namespace ViBa7.ProjectModel.Execution;

public enum ExecutionState
{
    Stopped,
    Running,
    Paused
}

public enum StepMode
{
    None,
    StepInto,
    StepOver
}

public enum VbLanguageDialect
{
    Vb6Classic = 0,    // VB6 SP6 Estricto (100% retrocompatible)
    Vb7Office = 1,     // VB7 / VBA7 (LongPtr, LongLong, PtrSafe, #If Win64)
    ViBaModern = 2     // ViBa7 Moderno (Try/Catch, Async/Await, tipos explícitos)
}

public enum OnErrorHandling
{
    Standard,
    ResumeNext,
    GoToLabel
}

public class VbErrObject
{
    public int Number { get; set; }
    public string Description { get; set; } = string.Empty;
    public string Source { get; set; } = string.Empty;

    public void Clear()
    {
        Number = 0;
        Description = string.Empty;
        Source = string.Empty;
    }

    public void Raise(int number, string? source = null, string? description = null)
    {
        Number = number;
        Source = source ?? "VB7-x64 Live Runtime";
        Description = description ?? $"Error en tiempo de ejecución {number}";
    }
}

public interface ILiveControl
{
    string Name { get; }
    string TypeName { get; }
    VbValue GetProperty(string propertyName);
    void SetProperty(string propertyName, VbValue value);
    void SetIndexedProperty(string propertyName, VbValue[] indices, VbValue value)
    {
        SetProperty(propertyName, value);
    }
    VbValue InvokeMethod(string methodName, VbValue[] args);
}

public interface ILiveControlArray : ILiveControl
{
    int Count { get; }
    int LBound { get; }
    int UBound { get; }
    ILiveControl? GetItem(int index);
    IReadOnlyCollection<ILiveControl> Items { get; }
}

public class LiveControlArray : ILiveControlArray
{
    private readonly string _name;
    private readonly SortedDictionary<int, ILiveControl> _items = new();

    public string Name => _name;
    public string TypeName => "ControlArray";
    public int Count => _items.Count;
    public int LBound => _items.Count > 0 ? _items.Keys.First() : 0;
    public int UBound => _items.Count > 0 ? _items.Keys.Last() : 0;
    public IReadOnlyCollection<ILiveControl> Items => _items.Values;

    public LiveControlArray(string name)
    {
        _name = name;
    }

    public void Add(int index, ILiveControl control)
    {
        _items[index] = control;
    }

    public ILiveControl? GetItem(int index)
    {
        return _items.TryGetValue(index, out var ctrl) ? ctrl : null;
    }

    public VbValue GetProperty(string propertyName)
    {
        switch (propertyName.ToUpperInvariant())
        {
            case "COUNT":
                return VbValue.FromLong(Count);
            case "LBOUND":
                return VbValue.FromLong(LBound);
            case "UBOUND":
                return VbValue.FromLong(UBound);
            case "NAME":
                return VbValue.FromString(_name);
            default:
                return VbValue.Empty;
        }
    }

    public void SetProperty(string propertyName, VbValue value)
    {
    }

    public VbValue InvokeMethod(string methodName, VbValue[] args)
    {
        if ((string.IsNullOrEmpty(methodName) || methodName.Equals("Item", StringComparison.OrdinalIgnoreCase)) && args.Length > 0)
        {
            int idx = (int)args[0].AsLong();
            var item = GetItem(idx);
            return item != null ? VbValue.FromObject(item) : VbValue.Empty;
        }
        return VbValue.Empty;
    }
}

public interface ILiveForm : ILiveControl
{
    IReadOnlyDictionary<string, ILiveControl> Controls { get; }
    ILiveControl? FindControl(string name);
}

public class StackFrame
{
    public string ProcedureName { get; }
    public string? ModuleOrFormName { get; }
    public Dictionary<string, VbValue> LocalVariables { get; } = new(StringComparer.OrdinalIgnoreCase);
    public OnErrorHandling ErrorMode { get; set; } = OnErrorHandling.Standard;
    public string? ErrorHandlerLabel { get; set; }
    public int CurrentLineNumber { get; set; }

    public StackFrame(string procedureName, string? moduleOrFormName = null)
    {
        ProcedureName = procedureName;
        ModuleOrFormName = moduleOrFormName;
    }
}

/// <summary>
/// Contexto completo de ejecución en tiempo real (Live Execution Context).
/// Mantiene la pila de llamadas, variables locales y globales, referencias a formularios vivos,
/// eventos de depuración y estado de la máquina de ejecución.
/// </summary>
public class VbExecutionContext
{
    public ExecutionState State { get; set; } = ExecutionState.Running;
    public StepMode CurrentStepMode { get; set; } = StepMode.None;
    public OnErrorHandling GlobalErrorMode { get; set; } = OnErrorHandling.Standard;
    public VbLanguageDialect Dialect { get; set; } = VbLanguageDialect.Vb6Classic;

    public string? PausedFilePath { get; set; }
    public int PausedLineNumber { get; set; }
    public int StepOverFrameDepth { get; set; }

    /// <summary>
    /// Hook que se ejecuta cuando el depurador pausa la ejecución (Breakpoint o Paso a Paso).
    /// Permite a la interfaz bombear mensajes de forma modal o pausar de manera cooperativa.
    /// Retorna false si la ejecución fue abortada / detenida por el usuario.
    /// </summary>
    public Func<bool>? PauseHook { get; set; }

    public Stack<StackFrame> CallStack { get; } = new();
    public Stack<VbValue> WithStack { get; } = new();
    public ILiveControl? ImplicitTarget { get; set; }
    public VbNativeDeclareDispatcher NativeDeclares { get; } = new();
    public Func<string, VbValue[], (bool Handled, VbValue Result)>? ProcedureInvoker { get; set; }
    public Func<string, IList<VbArgumentBinding>, (bool Handled, VbValue Result)>? BoundProcedureInvoker { get; set; }
    public Func<string, VbValue, bool>? PropertyLetInvoker { get; set; }
    public Dictionary<string, VbValue> ModuleVariables { get; } = new(StringComparer.OrdinalIgnoreCase);
    public Dictionary<string, VbValue> StaticVariables { get; } = new(StringComparer.OrdinalIgnoreCase);
    public Dictionary<string, ILiveForm> ActiveForms { get; } = new(StringComparer.OrdinalIgnoreCase);

    public VbErrObject Err { get; } = new();
    public VbDynamicObject App { get; } = CreateDefaultAppObject();

    private readonly List<IntPtr> _pinnedBstrs = [];
    private readonly List<(IntPtr Ptr, Action? WriteBack)> _pinnedBuffers = [];

    private static VbDynamicObject CreateDefaultAppObject()
    {
        var app = new VbDynamicObject("App", "App");
        int hInst = 0x00400000;
        if (OperatingSystem.IsWindows())
        {
            try
            {
                hInst = (int)System.Diagnostics.Process.GetCurrentProcess().MainModule!.BaseAddress;
            }
            catch
            {
                hInst = 0x00400000;
            }
        }
        app.SetProperty("hInstance", VbValue.FromLong(hInst));
        app.SetProperty("Path", VbValue.FromString(Environment.CurrentDirectory));
        app.SetProperty("Title", VbValue.FromString("ViBa7"));
        app.SetProperty("EXEName", VbValue.FromString("ViBa7"));
        app.SetProperty("Major", VbValue.FromLong(1));
        app.SetProperty("Minor", VbValue.FromLong(0));
        app.SetProperty("Revision", VbValue.FromLong(0));
        app.SetProperty("LogMode", VbValue.FromLong(1));
        return app;
    }

    public int PinStringBstr(string? text)
    {
        if (text == null) return 0;
        IntPtr bstr = System.Runtime.InteropServices.Marshal.StringToBSTR(text);
        _pinnedBstrs.Add(bstr);
        return (int)bstr;
    }

    public unsafe int PinVariableOrArray(VbArgumentBinding binding)
    {
        if (binding.TargetArray != null)
        {
            var arr = binding.TargetArray;
            int startIdx = binding.ArrayElementIndex;
            byte[] bytes = arr.ToNativeBytes(startIdx, NativeDeclares.UdtRegistry);
            IntPtr mem = System.Runtime.InteropServices.Marshal.AllocHGlobal(bytes.Length);
            System.Runtime.InteropServices.Marshal.Copy(bytes, 0, mem, bytes.Length);
            int len = bytes.Length;
            _pinnedBuffers.Add((mem, () =>
            {
                var span = new ReadOnlySpan<byte>((void*)mem, len);
                arr.ReadFromNativeBytes(startIdx, span, NativeDeclares.UdtRegistry);
            }));
            return (int)mem;
        }

        if (binding.Value.RawValue is VbDynamicObject udtObj &&
            NativeDeclares.UdtRegistry.TryGetLayout(udtObj.TypeName, out var layout) &&
            layout != null)
        {
            byte[] bytes = new byte[layout.TotalSize];
            layout.WriteToSpan(udtObj, bytes, NativeDeclares.UdtRegistry);
            IntPtr mem = System.Runtime.InteropServices.Marshal.AllocHGlobal(bytes.Length);
            System.Runtime.InteropServices.Marshal.Copy(bytes, 0, mem, bytes.Length);
            int len = bytes.Length;
            _pinnedBuffers.Add((mem, () =>
            {
                var span = new ReadOnlySpan<byte>((void*)mem, len);
                layout.ReadFromSpan(udtObj, span, NativeDeclares.UdtRegistry);
            }));
            return (int)mem;
        }

        IntPtr scalarMem = System.Runtime.InteropServices.Marshal.AllocHGlobal(8);
        *(int*)scalarMem = binding.Value.AsLong();
        string? varName = binding.VariableName;
        _pinnedBuffers.Add((scalarMem, () =>
        {
            if (!string.IsNullOrEmpty(varName))
            {
                SetVariable(varName, VbValue.FromLong(*(int*)scalarMem));
            }
        }));
        return (int)scalarMem;
    }

    public void FlushAndReleasePinnedMemory()
    {
        foreach (var (ptr, wb) in _pinnedBuffers)
        {
            try { wb?.Invoke(); } catch { }
            if (ptr != IntPtr.Zero)
            {
                System.Runtime.InteropServices.Marshal.FreeHGlobal(ptr);
            }
        }
        _pinnedBuffers.Clear();

        foreach (var bstr in _pinnedBstrs)
        {
            if (bstr != IntPtr.Zero)
            {
                System.Runtime.InteropServices.Marshal.FreeBSTR(bstr);
            }
        }
        _pinnedBstrs.Clear();
    }

    public HashSet<(string FilePath, int LineNumber)> Breakpoints { get; } = [];

    // Interacción con UI y consola
    public event Action<string>? OnDebugPrint;
    public event Action<ExecutionState>? OnStateChanged;
    public event Action<string, int>? OnBreakpointHit;

    public Func<string, int, string, int>? MsgBoxHandler { get; set; }
    public Func<string, string, string, string>? InputBoxHandler { get; set; }
    public Action? DoEventsHandler { get; set; }

    /// <summary>
    /// Nombre de la instancia del control o UserControl activo que originó la llamada actual.
    /// </summary>
    public string? ActiveControlInstanceName { get; set; }

    /// <summary>
    /// Evento disparado cuando se ejecuta la sentencia RaiseEvent en código VB6.
    /// Parámetros: (string eventName, VbValue[] args, string? containerName, string? activeInstanceName).
    /// </summary>
    public event Action<string, VbValue[], string?, string?>? OnRaiseEvent;

    public void RaiseEvent(string eventName, VbValue[] args)
    {
        string? container = CurrentFrame?.ModuleOrFormName;
        OnRaiseEvent?.Invoke(eventName, args, container, ActiveControlInstanceName);
    }

    public void DoEvents()
    {
        DoEventsHandler?.Invoke();
    }

    public static string GetStaticVarKey(string? procedureName, string varName)
        => $"{procedureName ?? ""}.{varName}";

    public StackFrame? CurrentFrame => CallStack.Count > 0 ? CallStack.Peek() : null;

    public void PushFrame(string procedureName, string? moduleOrFormName = null)
    {
        CallStack.Push(new StackFrame(procedureName, moduleOrFormName));
    }

    public void PopFrame()
    {
        if (CallStack.Count > 0)
        {
            CallStack.Pop();
        }
    }

    public VbValue GetVariable(string name)
    {
        if (name.Equals("Err", StringComparison.OrdinalIgnoreCase))
        {
            return VbValue.FromObject(Err);
        }
        if (name.Equals("App", StringComparison.OrdinalIgnoreCase))
        {
            return VbValue.FromObject(App);
        }

        // 1. Variable local en el marco actual
        if (CurrentFrame != null && CurrentFrame.LocalVariables.TryGetValue(name, out var localVal))
        {
            return localVal;
        }

        // 2. Variable estática del procedimiento actual
        if (CurrentFrame != null && StaticVariables.TryGetValue(GetStaticVarKey(CurrentFrame.ProcedureName, name), out var staticVal))
        {
            return staticVal;
        }

        // 3. Control en el formulario activo del marco actual
        if (CurrentFrame?.ModuleOrFormName != null &&
            ActiveForms.TryGetValue(CurrentFrame.ModuleOrFormName, out var currentForm))
        {
            var ctrl = currentForm.FindControl(name);
            if (ctrl != null) return VbValue.FromObject(ctrl);
        }

        // 4. Formulario activo con ese nombre
        if (ActiveForms.TryGetValue(name, out var form))
        {
            return VbValue.FromObject(form);
        }

        // 5. Variable a nivel de módulo o global
        if (ModuleVariables.TryGetValue(name, out var modVal))
        {
            return modVal;
        }

        // 6. Constantes intrínsecas de VB6 (vbInformation, vbOKOnly, vbCrLf, etc.)
        if (VbConstants.TryGetConstant(name, out var constVal))
        {
            return constVal;
        }

        if (ImplicitTarget != null)
        {
            var implicitProp = ImplicitTarget.GetProperty(name);
            if (!implicitProp.IsEmpty)
            {
                return implicitProp;
            }
        }

        return VbValue.Empty;
    }

    public void SetVariable(string name, VbValue value)
    {
        // Si ya existe como local en el marco actual, actualiza
        if (CurrentFrame != null && CurrentFrame.LocalVariables.ContainsKey(name))
        {
            CurrentFrame.LocalVariables[name] = value;
            return;
        }

        // Si ya existe como variable estática del procedimiento actual
        if (CurrentFrame != null)
        {
            string staticKey = GetStaticVarKey(CurrentFrame.ProcedureName, name);
            if (StaticVariables.ContainsKey(staticKey))
            {
                StaticVariables[staticKey] = value;
                return;
            }
        }

        // Si ya existe como variable de módulo
        if (ModuleVariables.ContainsKey(name))
        {
            ModuleVariables[name] = value;
            return;
        }

        // Por defecto en VB6, las variables nuevas se crean como locales
        if (CurrentFrame != null)
        {
            CurrentFrame.LocalVariables[name] = value;
        }
        else
        {
            ModuleVariables[name] = value;
        }
    }

    public void WriteDebugPrint(string text)
    {
        OnDebugPrint?.Invoke(text);
    }

    public void TriggerBreakpoint(string filePath, int lineNumber)
    {
        PausedFilePath = filePath;
        PausedLineNumber = lineNumber;
        State = ExecutionState.Paused;
        OnStateChanged?.Invoke(State);
        OnBreakpointHit?.Invoke(filePath, lineNumber);

        if (PauseHook != null)
        {
            bool continueExecution = PauseHook.Invoke();
            if (!continueExecution)
            {
                State = ExecutionState.Stopped;
            }
        }
    }

    /// <summary>
    /// Comprueba si existe un punto de interrupción activo para el archivo/contenedor y línea indicados.
    /// Soporta coincidencia por ruta completa, nombre de archivo o nombre de módulo sin extensión.
    /// </summary>
    public bool HasBreakpoint(string? sourceFile, int lineNumber)
    {
        if (string.IsNullOrWhiteSpace(sourceFile) || lineNumber <= 0) return false;

        if (Navigation.BreakpointManager.Instance.HasBreakpoint(sourceFile, lineNumber)) return true;
        if (Breakpoints.Contains((sourceFile, lineNumber))) return true;

        string srcName = System.IO.Path.GetFileName(sourceFile);
        string srcNameWithoutExt = System.IO.Path.GetFileNameWithoutExtension(sourceFile);

        foreach (var bp in Breakpoints)
        {
            if (bp.LineNumber == lineNumber)
            {
                if (string.Equals(bp.FilePath, sourceFile, StringComparison.OrdinalIgnoreCase)) return true;
                if (string.Equals(System.IO.Path.GetFileName(bp.FilePath), srcName, StringComparison.OrdinalIgnoreCase)) return true;
                if (string.Equals(System.IO.Path.GetFileNameWithoutExtension(bp.FilePath), srcNameWithoutExt, StringComparison.OrdinalIgnoreCase)) return true;
            }
        }

        foreach (var bp in Navigation.BreakpointManager.Instance.GetAllBreakpoints())
        {
            if (bp.Line == lineNumber)
            {
                if (string.Equals(bp.FilePath, sourceFile, StringComparison.OrdinalIgnoreCase)) return true;
                if (string.Equals(System.IO.Path.GetFileName(bp.FilePath), srcName, StringComparison.OrdinalIgnoreCase)) return true;
                if (string.Equals(System.IO.Path.GetFileNameWithoutExtension(bp.FilePath), srcNameWithoutExt, StringComparison.OrdinalIgnoreCase)) return true;
            }
        }

        return false;
    }

    public void Clear()
    {
        FlushAndReleasePinnedMemory();
        CallStack.Clear();
        WithStack.Clear();
        ModuleVariables.Clear();
        StaticVariables.Clear();
        ActiveForms.Clear();
        Err.Clear();
        State = ExecutionState.Stopped;
        CurrentStepMode = StepMode.None;
        PausedFilePath = null;
        PausedLineNumber = 0;
        StepOverFrameDepth = 0;
    }
}

/// <summary>
/// Objeto dinámico ligero que emula estructuras Type...End Type (ej. RECT, POINTAPI)
/// u objetos auxiliares (Font, Ambient, Extender) en tiempo de diseño/ejecución.
/// </summary>
public class VbDynamicObject : ILiveControl, IConvertible
{
    private readonly Dictionary<string, VbValue> _props = new(StringComparer.OrdinalIgnoreCase);

    public string Name { get; }
    public string TypeName { get; }

    public VbDynamicObject(string name = "DynamicObject", string typeName = "Object")
    {
        Name = name;
        TypeName = typeName;
    }

    public VbValue GetProperty(string propertyName)
    {
        return _props.TryGetValue(propertyName, out var val) ? val : VbValue.Empty;
    }

    public void SetProperty(string propertyName, VbValue value)
    {
        _props[propertyName] = value;
    }

    public VbValue InvokeMethod(string methodName, VbValue[] args)
    {
        return GetProperty(methodName);
    }

    private VbValue GetDefaultValue()
    {
        if (_props.TryGetValue("Value", out var v) && !v.IsEmpty) return v;
        if (_props.TryGetValue("Text", out var t) && !t.IsEmpty) return t;
        if (_props.TryGetValue("Caption", out var c) && !c.IsEmpty) return c;
        return VbValue.Empty;
    }

    public TypeCode GetTypeCode() => TypeCode.Object;
    public bool ToBoolean(IFormatProvider? provider) => GetDefaultValue().AsBoolean();
    public byte ToByte(IFormatProvider? provider) => (byte)ToInt32(provider);
    public char ToChar(IFormatProvider? provider)
    {
        string s = ToString(provider);
        return s.Length > 0 ? s[0] : '\0';
    }
    public DateTime ToDateTime(IFormatProvider? provider) => GetDefaultValue().AsDate();
    public decimal ToDecimal(IFormatProvider? provider) => (decimal)ToDouble(provider);
    public double ToDouble(IFormatProvider? provider) => GetDefaultValue().AsDouble();
    public short ToInt16(IFormatProvider? provider) => (short)ToInt32(provider);
    public int ToInt32(IFormatProvider? provider) => GetDefaultValue().AsLong();
    public long ToInt64(IFormatProvider? provider) => (long)GetDefaultValue().AsDouble();
    public sbyte ToSByte(IFormatProvider? provider) => (sbyte)ToInt32(provider);
    public float ToSingle(IFormatProvider? provider) => (float)ToDouble(provider);
    public ushort ToUInt16(IFormatProvider? provider) => (ushort)ToInt32(provider);
    public uint ToUInt32(IFormatProvider? provider) => (uint)ToInt32(provider);
    public ulong ToUInt64(IFormatProvider? provider) => (ulong)ToInt64(provider);
    public string ToString(IFormatProvider? provider)
    {
        var def = GetDefaultValue();
        return def.IsEmpty ? Name : def.AsString();
    }
    public object ToType(Type conversionType, IFormatProvider? provider)
    {
        if (conversionType == typeof(string)) return ToString(provider);
        if (conversionType == typeof(int)) return ToInt32(provider);
        if (conversionType == typeof(double)) return ToDouble(provider);
        if (conversionType == typeof(bool)) return ToBoolean(provider);
        if (conversionType == typeof(long)) return ToInt64(provider);
        if (conversionType.IsInstanceOfType(this)) return this;
        return Convert.ChangeType(ToString(provider), conversionType, provider);
    }
}
