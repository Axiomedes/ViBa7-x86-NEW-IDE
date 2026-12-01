using System;
using System.Buffers.Binary;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;

namespace ViBa7.ProjectModel.Execution;

/// <summary>
/// Envuelve un valor pasado explícitamente con el modificador `ByVal` en el sitio de llamada
/// (por ejemplo: `CreateWindowExA ..., ByVal 0&` sobre un parámetro `ByRef lpParam As Any`).
/// </summary>
public sealed record VbCallSiteByVal(VbValue Value);

/// <summary>
/// Describe el origen modificable (L-value) de un argumento pasado a una función o Declare ByRef
/// para permitir escritura de vuelta en variables escalares, propiedades UDT o rebanadas de VbArray.
/// </summary>
public sealed class VbArgumentBinding
{
    public VbValue Value { get; set; }
    public bool WasModified { get; set; }
    public bool ForceByVal { get; init; }
    public string? VariableName { get; init; }
    public VbArray? TargetArray { get; init; }
    public int ArrayElementIndex { get; init; }
    public ILiveControl? TargetObject { get; init; }
    public string? TargetPropertyName { get; init; }
}

public sealed record VbUdtField(
    string Name,
    string TypeName,
    int Offset,
    int Size,
    bool IsFixedArray = false,
    int ElementCount = 1,
    int ElementSize = 0);

public sealed class VbUdtLayout
{
    public string Name { get; }
    public IReadOnlyList<VbUdtField> Fields { get; }
    public int TotalSize { get; }
    public int Alignment { get; }

    public VbUdtLayout(string name, List<VbUdtField> fields, int totalSize, int alignment)
    {
        Name = name;
        Fields = fields;
        TotalSize = Math.Max(4, totalSize);
        Alignment = Math.Max(1, alignment);
    }

    public void WriteToSpan(VbDynamicObject obj, Span<byte> buffer, VbUdtRegistry registry)
    {
        buffer.Clear();
        foreach (var f in Fields)
        {
            if (f.Offset + f.Size > buffer.Length) continue;
            var propVal = obj.GetProperty(f.Name);
            WriteSingleValue(propVal, f.TypeName, buffer.Slice(f.Offset, f.Size), registry);
        }
    }

    public void ReadFromSpan(VbDynamicObject obj, ReadOnlySpan<byte> buffer, VbUdtRegistry registry)
    {
        foreach (var f in Fields)
        {
            if (f.Offset + f.Size > buffer.Length) continue;
            var existing = obj.GetProperty(f.Name);
            var updated = ReadSingleValue(existing, f.TypeName, buffer.Slice(f.Offset, f.Size), registry);
            obj.SetProperty(f.Name, updated);
        }
    }

    private static void WriteSingleValue(VbValue val, string typeName, Span<byte> dest, VbUdtRegistry registry)
    {
        switch (typeName.ToUpperInvariant())
        {
            case "BYTE":
                dest[0] = unchecked((byte)val.AsLong());
                break;
            case "INTEGER":
                BinaryPrimitives.WriteInt16LittleEndian(dest, unchecked((short)val.AsLong()));
                break;
            case "BOOLEAN":
                BinaryPrimitives.WriteInt16LittleEndian(dest, val.AsBoolean() ? (short)-1 : (short)0);
                break;
            case "SINGLE":
                BinaryPrimitives.WriteSingleLittleEndian(dest, (float)val.AsDouble());
                break;
            case "DOUBLE" or "DATE":
                BinaryPrimitives.WriteDoubleLittleEndian(dest, val.AsDouble());
                break;
            default:
                if (registry.TryGetLayout(typeName, out var nested) && nested != null)
                {
                    if (val.RawValue is VbDynamicObject nestedObj)
                    {
                        nested.WriteToSpan(nestedObj, dest, registry);
                    }
                }
                else if (dest.Length >= 4)
                {
                    BinaryPrimitives.WriteInt32LittleEndian(dest, val.AsLong());
                }
                break;
        }
    }

    private static VbValue ReadSingleValue(VbValue existing, string typeName, ReadOnlySpan<byte> src, VbUdtRegistry registry)
    {
        switch (typeName.ToUpperInvariant())
        {
            case "BYTE":
                return VbValue.FromLong(src[0]);
            case "INTEGER":
                return VbValue.FromInteger(BinaryPrimitives.ReadInt16LittleEndian(src));
            case "BOOLEAN":
                return VbValue.FromBoolean(BinaryPrimitives.ReadInt16LittleEndian(src) != 0);
            case "SINGLE":
                return VbValue.FromSingle(BinaryPrimitives.ReadSingleLittleEndian(src));
            case "DOUBLE":
                return VbValue.FromDouble(BinaryPrimitives.ReadDoubleLittleEndian(src));
            default:
                if (registry.TryGetLayout(typeName, out var nested) && nested != null)
                {
                    var nestedObj = existing.RawValue as VbDynamicObject ?? new VbDynamicObject(typeName, typeName);
                    nested.ReadFromSpan(nestedObj, src, registry);
                    return VbValue.FromObject(nestedObj);
                }
                return src.Length >= 4
                    ? VbValue.FromLong(BinaryPrimitives.ReadInt32LittleEndian(src))
                    : VbValue.FromLong(0);
        }
    }
}

/// <summary>
/// Registro de estructuras `Type ... End Type` con cálculo exacto de offsets y alineación ABI Win32 x86.
/// </summary>
public sealed class VbUdtRegistry
{
    private readonly Dictionary<string, List<(string FieldName, string TypeName, int ArrayCount)>> _rawDefs =
        new(StringComparer.OrdinalIgnoreCase);

    private readonly Dictionary<string, VbUdtLayout> _compiled =
        new(StringComparer.OrdinalIgnoreCase);

    public VbUdtRegistry()
    {
        RegisterBuiltInWin32Types();
    }

    private void RegisterBuiltInWin32Types()
    {
        RegisterType("RECT", [("Left", "Long", 1), ("Top", "Long", 1), ("Right", "Long", 1), ("Bottom", "Long", 1)]);
        RegisterType("RectL", [("Left", "Long", 1), ("Top", "Long", 1), ("Width", "Long", 1), ("Height", "Long", 1)]);
        RegisterType("RECTF", [("Left", "Single", 1), ("Top", "Single", 1), ("Width", "Single", 1), ("Height", "Single", 1)]);
        RegisterType("POINTAPI", [("x", "Long", 1), ("y", "Long", 1)]);
        RegisterType("POINTL", [("x", "Long", 1), ("y", "Long", 1)]);
        RegisterType("POINTF", [("x", "Single", 1), ("y", "Single", 1)]);
        RegisterType("SIZE", [("cx", "Long", 1), ("cy", "Long", 1)]);
        RegisterType("GdiplusStartupInput", [
            ("GdiplusVersion", "Long", 1),
            ("DebugEventCallback", "Long", 1),
            ("SuppressBackgroundThread", "Long", 1),
            ("SuppressExternalCodecs", "Long", 1)
        ]);
        RegisterType("BITMAPINFOHEADER", [
            ("biSize", "Long", 1),
            ("biWidth", "Long", 1),
            ("biHeight", "Long", 1),
            ("biPlanes", "Integer", 1),
            ("biBitCount", "Integer", 1),
            ("biCompression", "Long", 1),
            ("biSizeImage", "Long", 1),
            ("biXPelsPerMeter", "Long", 1),
            ("biYPelsPerMeter", "Long", 1),
            ("biClrUsed", "Long", 1),
            ("biClrImportant", "Long", 1)
        ]);
        RegisterType("RGBTRIPLE", [("rgbBlue", "Byte", 1), ("rgbGreen", "Byte", 1), ("rgbRed", "Byte", 1)]);
        RegisterType("RGBQUAD", [("rgbBlue", "Byte", 1), ("rgbGreen", "Byte", 1), ("rgbRed", "Byte", 1), ("rgbReserved", "Byte", 1)]);
        RegisterType("BITMAPINFO", [("bmiHeader", "BITMAPINFOHEADER", 1), ("bmiColors", "RGBQUAD", 1)]);
    }

    public void RegisterType(string typeName, List<(string FieldName, string TypeName, int ArrayCount)> fields)
    {
        if (string.IsNullOrWhiteSpace(typeName)) return;
        _rawDefs[typeName.Trim()] = fields;
        _compiled.Clear(); // Invalidar caché por si existen tipos anidados dependientes
    }

    public bool IsKnownUdt(string typeName) =>
        !string.IsNullOrWhiteSpace(typeName) && _rawDefs.ContainsKey(typeName.Trim());

    public VbDynamicObject CreateInstance(string varName, string typeName)
    {
        var obj = new VbDynamicObject(varName, typeName);
        if (TryGetLayout(typeName, out var layout) && layout != null)
        {
            foreach (var f in layout.Fields)
            {
                if (IsKnownUdt(f.TypeName))
                {
                    obj.SetProperty(f.Name, VbValue.FromObject(CreateInstance(f.Name, f.TypeName)));
                }
                else
                {
                    obj.SetProperty(f.Name, VbArray.CreateDefaultElement(f.TypeName));
                }
            }
        }
        return obj;
    }

    public bool TryGetLayout(string typeName, out VbUdtLayout? layout)
    {
        layout = null;
        if (string.IsNullOrWhiteSpace(typeName)) return false;
        string key = typeName.Trim();

        if (_compiled.TryGetValue(key, out layout))
            return true;

        if (!_rawDefs.TryGetValue(key, out var rawFields))
            return false;

        int offset = 0;
        int maxAlign = 1;
        var builtFields = new List<VbUdtField>(rawFields.Count);

        foreach (var (fName, fType, arrCount) in rawFields)
        {
            var (elemSize, elemAlign) = GetScalarOrNestedMetrics(fType);
            maxAlign = Math.Max(maxAlign, elemAlign);
            offset = AlignUp(offset, elemAlign);

            int count = Math.Max(1, arrCount);
            int totalFieldSize = elemSize * count;

            builtFields.Add(new VbUdtField(
                fName,
                fType,
                offset,
                totalFieldSize,
                IsFixedArray: count > 1,
                ElementCount: count,
                ElementSize: elemSize));

            offset += totalFieldSize;
        }

        int finalSize = AlignUp(offset, maxAlign);
        layout = new VbUdtLayout(key, builtFields, finalSize, maxAlign);
        _compiled[key] = layout;
        return true;
    }

    private (int Size, int Align) GetScalarOrNestedMetrics(string typeName)
    {
        switch (typeName.ToUpperInvariant())
        {
            case "BYTE":
                return (1, 1);
            case "INTEGER" or "BOOLEAN":
                return (2, 2);
            case "LONG" or "SINGLE" or "OLE_COLOR" or "STRING" or "ANY":
                return (4, 4);
            case "DOUBLE" or "CURRENCY" or "DATE":
                return (8, 4); // Alineación VB6 Win32 x86 pack=4
            default:
                if (!typeName.Equals("Object", StringComparison.OrdinalIgnoreCase) &&
                    TryGetLayout(typeName, out var nested) &&
                    nested != null)
                {
                    return (nested.TotalSize, nested.Alignment);
                }
                return (4, 4);
        }
    }

    private static int AlignUp(int value, int align) =>
        align <= 1 ? value : ((value + align - 1) / align) * align;
}

public sealed record VbDeclareParameter(
    string Name,
    string TypeName,
    bool IsByVal,
    bool IsOptional,
    bool IsArray,
    string? DefaultValueExpr);

public sealed record VbDeclareSignature(
    string Name,
    string LibraryName,
    string EntryPoint,
    bool IsFunction,
    string ReturnTypeName,
    IReadOnlyList<VbDeclareParameter> Parameters);

/// <summary>
/// Despachador dinámico clean-room para sentencias `Declare Sub / Function` de VB6 sobre x86 Win32,
/// permitiendo invocar nativamente `gdiplus.dll`, `gdi32.dll`, `user32.dll`, `kernel32.dll`, `oleaut32.dll`, `msimg32.dll`, etc.
/// </summary>
public sealed unsafe class VbNativeDeclareDispatcher
{
    private static readonly ConcurrentDictionary<string, IntPtr> s_loadedLibraries = new(StringComparer.OrdinalIgnoreCase);
    private static readonly ConcurrentDictionary<(IntPtr Lib, string Entry), IntPtr> s_resolvedExports = new();

    private static readonly Regex s_declareRegex = new(
        @"^(?:(?:Public|Private)\s+)?Declare\s+(?:PtrSafe\s+)?(Function|Sub)\s+([a-zA-Z0-9_]+)\s+Lib\s+""([^""]+)""(?:\s+Alias\s+""([^""]+)"")?\s*(?:\((.*?)\))?(?:\s+As\s+([a-zA-Z0-9_]+(?:\(\))?))?\s*$",
        RegexOptions.IgnoreCase | RegexOptions.Compiled);

    private readonly Dictionary<string, VbDeclareSignature> _declares = new(StringComparer.OrdinalIgnoreCase);
    public VbUdtRegistry UdtRegistry { get; } = new();

    public bool HasDeclare(string name) => _declares.ContainsKey(name);

    public void Clear()
    {
        _declares.Clear();
    }

    public bool TryRegisterDeclare(string rawHeaderLine)
    {
        string clean = StripInlineComment(rawHeaderLine).Trim();
        var m = s_declareRegex.Match(clean);
        if (!m.Success) return false;

        bool isFunc = m.Groups[1].Value.Equals("Function", StringComparison.OrdinalIgnoreCase);
        string name = m.Groups[2].Value.Trim();
        string lib = m.Groups[3].Value.Trim();
        string entry = m.Groups[4].Success && !string.IsNullOrWhiteSpace(m.Groups[4].Value)
            ? m.Groups[4].Value.Trim()
            : name;
        string rawParams = m.Groups[5].Success ? m.Groups[5].Value : string.Empty;
        string retType = isFunc && m.Groups[6].Success ? m.Groups[6].Value.Trim() : "Void";

        var parameters = ParseDeclareParameters(rawParams);
        var sig = new VbDeclareSignature(name, lib, entry, isFunc, retType, parameters);
        _declares[name] = sig;
        return true;
    }

    private static List<VbDeclareParameter> ParseDeclareParameters(string rawParams)
    {
        var list = new List<VbDeclareParameter>();
        if (string.IsNullOrWhiteSpace(rawParams)) return list;

        foreach (var part in rawParams.Split(','))
        {
            string p = part.Trim();
            if (string.IsNullOrEmpty(p)) continue;

            bool isOptional = false;
            bool isByVal = false; // En VB6, el modo por defecto si se omite es ByRef

            while (true)
            {
                if (p.StartsWith("Optional ", StringComparison.OrdinalIgnoreCase))
                {
                    isOptional = true;
                    p = p["Optional ".Length..].TrimStart();
                    continue;
                }
                if (p.StartsWith("ByVal ", StringComparison.OrdinalIgnoreCase))
                {
                    isByVal = true;
                    p = p["ByVal ".Length..].TrimStart();
                    continue;
                }
                if (p.StartsWith("ByRef ", StringComparison.OrdinalIgnoreCase))
                {
                    isByVal = false;
                    p = p["ByRef ".Length..].TrimStart();
                    continue;
                }
                break;
            }

            string? defaultExpr = null;
            int eqIdx = p.IndexOf('=');
            if (eqIdx > 0)
            {
                defaultExpr = p[(eqIdx + 1)..].Trim();
                p = p[..eqIdx].Trim();
            }

            string typeName = "Variant";
            int asIdx = p.IndexOf(" As ", StringComparison.OrdinalIgnoreCase);
            string paramName;
            if (asIdx > 0)
            {
                paramName = p[..asIdx].Trim();
                typeName = p[(asIdx + 4)..].Trim();
            }
            else
            {
                paramName = p.Trim();
            }

            bool isArray = paramName.EndsWith("()", StringComparison.Ordinal);
            if (isArray)
            {
                paramName = paramName[..^2].Trim();
            }

            list.Add(new VbDeclareParameter(paramName, typeName, isByVal, isOptional, isArray, defaultExpr));
        }

        return list;
    }

    public bool TryInvoke(
        string name,
        IList<VbArgumentBinding> bindings,
        VbExecutionContext context,
        out VbValue returnValue)
    {
        returnValue = VbValue.Empty;
        if (!_declares.TryGetValue(name, out var sig))
            return false;

        if (!OperatingSystem.IsWindows())
            return false;

        // Protección anti-subclase ASM / anti-cierre GDI+ desde código interpretado
        if (IsProtectedSetWindowLongWndProc(sig, bindings, out returnValue))
            return true;

        if (sig.EntryPoint.Equals("GdiplusShutdown", StringComparison.OrdinalIgnoreCase))
        {
            returnValue = VbValue.FromLong(0);
            return true;
        }

        if (!TryResolveFunctionPointer(sig.LibraryName, sig.EntryPoint, out IntPtr fnPtr) || fnPtr == IntPtr.Zero)
        {
            return false;
        }

        var allocations = new List<IntPtr>();
        var writeBacks = new List<Action>();

        try
        {
            var stackWords = new List<int>(sig.Parameters.Count + 2);

            for (int i = 0; i < sig.Parameters.Count; i++)
            {
                var param = sig.Parameters[i];
                VbArgumentBinding binding;
                if (i < bindings.Count && (!bindings[i].Value.IsEmpty || bindings[i].TargetArray != null || bindings[i].VariableName != null))
                {
                    binding = bindings[i];
                }
                else if (param.IsOptional && !string.IsNullOrWhiteSpace(param.DefaultValueExpr))
                {
                    binding = new VbArgumentBinding
                    {
                        Value = VbExpressionEvaluator.Evaluate(param.DefaultValueExpr, context)
                    };
                }
                else
                {
                    binding = new VbArgumentBinding { Value = VbValue.FromLong(0) };
                }

                VbValue rawVal = binding.Value;
                bool effectiveByVal = param.IsByVal || binding.ForceByVal;
                if (rawVal.RawValue is VbCallSiteByVal explicitByVal)
                {
                    rawVal = explicitByVal.Value;
                    effectiveByVal = true;
                }

                MarshalArgumentToStack(
                    param,
                    binding,
                    rawVal,
                    effectiveByVal,
                    stackWords,
                    allocations,
                    writeBacks);
            }

            if (IntPtr.Size != 4)
            {
                // El puente stdcall directo por palabras de 32 bits opera bajo arquitectura x86 (estándar VB6 / ViBa7-x86)
                return false;
            }

            returnValue = InvokeStdcallX86(fnPtr, stackWords, sig.IsFunction, sig.ReturnTypeName);

            foreach (var wb in writeBacks)
            {
                wb();
            }

            return true;
        }
        finally
        {
            foreach (var ptr in allocations)
            {
                if (ptr != IntPtr.Zero)
                {
                    Marshal.FreeHGlobal(ptr);
                }
            }
        }
    }

    private static bool IsProtectedSetWindowLongWndProc(
        VbDeclareSignature sig,
        IList<VbArgumentBinding> bindings,
        out VbValue safeReturn)
    {
        safeReturn = VbValue.Empty;
        if ((sig.EntryPoint.Equals("SetWindowLongA", StringComparison.OrdinalIgnoreCase) ||
             sig.EntryPoint.Equals("SetWindowLongW", StringComparison.OrdinalIgnoreCase) ||
             sig.Name.Equals("SetWindowLong", StringComparison.OrdinalIgnoreCase)) &&
            bindings.Count >= 2 &&
            bindings[1].Value.AsLong() == -4) // GWL_WNDPROC
        {
            // Impedir que un UserControl interpretado reemplace el WndProc nativo con un thunk ASM o AddressOf virtual
            safeReturn = VbValue.FromLong(0x7FFE0000);
            return true;
        }

        if (sig.EntryPoint.Equals("CallWindowProcA", StringComparison.OrdinalIgnoreCase) ||
            sig.EntryPoint.Equals("CallWindowProcW", StringComparison.OrdinalIgnoreCase))
        {
            safeReturn = VbValue.FromLong(0);
            return true;
        }

        return false;
    }

    private void MarshalArgumentToStack(
        VbDeclareParameter param,
        VbArgumentBinding binding,
        VbValue val,
        bool effectiveByVal,
        List<int> stackWords,
        List<IntPtr> allocations,
        List<Action> writeBacks)
    {
        string typeUpper = param.TypeName.ToUpperInvariant();

        // 1. Arreglo o elemento de arreglo pasado ByRef (ej. pColors(0), m_PF_Colors(0), bColors(0))
        if (!effectiveByVal && (binding.TargetArray != null || val.RawValue is VbArray))
        {
            var arr = binding.TargetArray ?? (VbArray)val.RawValue!;
            int startIdx = binding.TargetArray != null ? binding.ArrayElementIndex : arr.LBound;
            byte[] nativeBytes = arr.ToNativeBytes(startIdx, UdtRegistry);
            IntPtr mem = Marshal.AllocHGlobal(nativeBytes.Length);
            allocations.Add(mem);
            Marshal.Copy(nativeBytes, 0, mem, nativeBytes.Length);
            stackWords.Add((int)mem);

            int capturedLen = nativeBytes.Length;
            writeBacks.Add(() =>
            {
                var backSpan = new ReadOnlySpan<byte>((void*)mem, capturedLen);
                arr.ReadFromNativeBytes(startIdx, backSpan, UdtRegistry);
            });
            return;
        }

        // 2. Estructura UDT (RECT, RECTF, RectL, POINTAPI, GdiplusStartupInput, BITMAPINFO...)
        if (UdtRegistry.TryGetLayout(param.TypeName, out var udtLayout) && udtLayout != null)
        {
            var udtObj = val.RawValue as VbDynamicObject ?? UdtRegistry.CreateInstance(param.Name, param.TypeName);
            byte[] buf = new byte[udtLayout.TotalSize];
            udtLayout.WriteToSpan(udtObj, buf, UdtRegistry);

            IntPtr mem = Marshal.AllocHGlobal(buf.Length);
            allocations.Add(mem);
            Marshal.Copy(buf, 0, mem, buf.Length);
            stackWords.Add((int)mem);

            if (!effectiveByVal)
            {
                int capturedLen = buf.Length;
                writeBacks.Add(() =>
                {
                    var backSpan = new ReadOnlySpan<byte>((void*)mem, capturedLen);
                    udtLayout.ReadFromSpan(udtObj, backSpan, UdtRegistry);
                    binding.Value = VbValue.FromObject(udtObj);
                    binding.WasModified = true;
                });
            }
            return;
        }

        // 3. Si es `As Any` y el argumento en tiempo de ejecución es un VbDynamicObject con layout conocido
        if (typeUpper == "ANY" && !effectiveByVal && val.RawValue is VbDynamicObject anyObj &&
            UdtRegistry.TryGetLayout(anyObj.TypeName, out var anyLayout) && anyLayout != null)
        {
            byte[] buf = new byte[anyLayout.TotalSize];
            anyLayout.WriteToSpan(anyObj, buf, UdtRegistry);
            IntPtr mem = Marshal.AllocHGlobal(buf.Length);
            allocations.Add(mem);
            Marshal.Copy(buf, 0, mem, buf.Length);
            stackWords.Add((int)mem);

            int capturedLen = buf.Length;
            writeBacks.Add(() =>
            {
                var backSpan = new ReadOnlySpan<byte>((void*)mem, capturedLen);
                anyLayout.ReadFromSpan(anyObj, backSpan, UdtRegistry);
                binding.Value = VbValue.FromObject(anyObj);
                binding.WasModified = true;
            });
            return;
        }

        // 4. Cadenas (VB6 convierte String a LPSTR ANSI en llamadas Declare estándar; StrPtr pasa Long directamente)
        if (typeUpper == "STRING")
        {
            if (val.IsEmpty || val.IsNull || (val.VarType == VbVarType.Long && val.AsLong() == 0))
            {
                if (effectiveByVal)
                {
                    stackWords.Add(0);
                }
                else
                {
                    IntPtr ptrCell = Marshal.AllocHGlobal(4);
                    allocations.Add(ptrCell);
                    *(int*)ptrCell = 0;
                    stackWords.Add((int)ptrCell);
                }
                return;
            }

            string s = val.AsString();
            Encoding ansi = Encoding.Latin1;
            byte[] strBytes = ansi.GetBytes(s);
            IntPtr ansiMem = Marshal.AllocHGlobal(strBytes.Length + 2);
            allocations.Add(ansiMem);
            Marshal.Copy(strBytes, 0, ansiMem, strBytes.Length);
            *((byte*)ansiMem + strBytes.Length) = 0;
            *((byte*)ansiMem + strBytes.Length + 1) = 0;

            if (effectiveByVal)
            {
                stackWords.Add((int)ansiMem);
                if (binding.VariableName != null || binding.TargetObject != null)
                {
                    int maxLen = strBytes.Length;
                    writeBacks.Add(() =>
                    {
                        string updated = Marshal.PtrToStringAnsi(ansiMem, maxLen) ?? string.Empty;
                        int nul = updated.IndexOf('\0');
                        if (nul >= 0 && s.IndexOf('\0') < 0) updated = updated[..nul];
                        if (updated != s)
                        {
                            binding.Value = VbValue.FromString(updated);
                            binding.WasModified = true;
                        }
                    });
                }
            }
            else
            {
                IntPtr ptrCell = Marshal.AllocHGlobal(4);
                allocations.Add(ptrCell);
                *(int*)ptrCell = (int)ansiMem;
                stackWords.Add((int)ptrCell);
            }
            return;
        }

        // 5. Escalares ByVal
        if (effectiveByVal)
        {
            switch (typeUpper)
            {
                case "SINGLE":
                    stackWords.Add(BitConverter.SingleToInt32Bits((float)val.AsDouble()));
                    break;
                case "DOUBLE" or "DATE":
                    {
                        long bits = BitConverter.DoubleToInt64Bits(val.AsDouble());
                        stackWords.Add(unchecked((int)(bits & 0xFFFFFFFF)));
                        stackWords.Add(unchecked((int)((bits >> 32) & 0xFFFFFFFF)));
                    }
                    break;
                case "BOOLEAN":
                    stackWords.Add(val.AsBoolean() ? -1 : 0);
                    break;
                case "INTEGER":
                    stackWords.Add(unchecked((short)val.AsLong()));
                    break;
                case "BYTE":
                    stackWords.Add(unchecked((byte)val.AsLong()));
                    break;
                default:
                    stackWords.Add(val.AsLong());
                    break;
            }
            return;
        }

        // 6. Escalares ByRef (puntero a buffer temporal con write-back al argumento original)
        IntPtr scalarMem = Marshal.AllocHGlobal(8);
        allocations.Add(scalarMem);
        *(long*)scalarMem = 0;

        switch (typeUpper)
        {
            case "BYTE":
                *(byte*)scalarMem = unchecked((byte)val.AsLong());
                writeBacks.Add(() => { binding.Value = VbValue.FromLong(*(byte*)scalarMem); binding.WasModified = true; });
                break;
            case "INTEGER":
                *(short*)scalarMem = unchecked((short)val.AsLong());
                writeBacks.Add(() => { binding.Value = VbValue.FromInteger(*(short*)scalarMem); binding.WasModified = true; });
                break;
            case "BOOLEAN":
                *(short*)scalarMem = val.AsBoolean() ? (short)-1 : (short)0;
                writeBacks.Add(() => { binding.Value = VbValue.FromBoolean(*(short*)scalarMem != 0); binding.WasModified = true; });
                break;
            case "SINGLE":
                *(float*)scalarMem = (float)val.AsDouble();
                writeBacks.Add(() => { binding.Value = VbValue.FromSingle(*(float*)scalarMem); binding.WasModified = true; });
                break;
            case "DOUBLE" or "DATE":
                *(double*)scalarMem = val.AsDouble();
                writeBacks.Add(() => { binding.Value = VbValue.FromDouble(*(double*)scalarMem); binding.WasModified = true; });
                break;
            default:
                *(int*)scalarMem = val.AsLong();
                writeBacks.Add(() => { binding.Value = VbValue.FromLong(*(int*)scalarMem); binding.WasModified = true; });
                break;
        }

        stackWords.Add((int)scalarMem);
    }

    private static VbValue InvokeStdcallX86(IntPtr fnPtr, List<int> a, bool isFunction, string returnType)
    {
        string retUpper = returnType.ToUpperInvariant();

        if (!isFunction || retUpper == "VOID")
        {
            InvokeStdcallIntX86(fnPtr, a);
            return VbValue.Empty;
        }

        if (retUpper == "SINGLE")
        {
            float fRes = InvokeStdcallFloatX86(fnPtr, a);
            return VbValue.FromSingle(fRes);
        }

        if (retUpper == "DOUBLE")
        {
            double dRes = InvokeStdcallDoubleX86(fnPtr, a);
            return VbValue.FromDouble(dRes);
        }

        int raw = InvokeStdcallIntX86(fnPtr, a);
        return retUpper switch
        {
            "BOOLEAN" => VbValue.FromBoolean(unchecked((short)raw) != 0),
            "INTEGER" => VbValue.FromInteger(unchecked((short)raw)),
            "BYTE" => VbValue.FromLong(raw & 0xFF),
            _ => VbValue.FromLong(raw)
        };
    }

    private static int InvokeStdcallIntX86(IntPtr fn, List<int> a)
    {
        return a.Count switch
        {
            0 => ((delegate* unmanaged[Stdcall]<int>)fn)(),
            1 => ((delegate* unmanaged[Stdcall]<int, int>)fn)(a[0]),
            2 => ((delegate* unmanaged[Stdcall]<int, int, int>)fn)(a[0], a[1]),
            3 => ((delegate* unmanaged[Stdcall]<int, int, int, int>)fn)(a[0], a[1], a[2]),
            4 => ((delegate* unmanaged[Stdcall]<int, int, int, int, int>)fn)(a[0], a[1], a[2], a[3]),
            5 => ((delegate* unmanaged[Stdcall]<int, int, int, int, int, int>)fn)(a[0], a[1], a[2], a[3], a[4]),
            6 => ((delegate* unmanaged[Stdcall]<int, int, int, int, int, int, int>)fn)(a[0], a[1], a[2], a[3], a[4], a[5]),
            7 => ((delegate* unmanaged[Stdcall]<int, int, int, int, int, int, int, int>)fn)(a[0], a[1], a[2], a[3], a[4], a[5], a[6]),
            8 => ((delegate* unmanaged[Stdcall]<int, int, int, int, int, int, int, int, int>)fn)(a[0], a[1], a[2], a[3], a[4], a[5], a[6], a[7]),
            9 => ((delegate* unmanaged[Stdcall]<int, int, int, int, int, int, int, int, int, int>)fn)(a[0], a[1], a[2], a[3], a[4], a[5], a[6], a[7], a[8]),
            10 => ((delegate* unmanaged[Stdcall]<int, int, int, int, int, int, int, int, int, int, int>)fn)(a[0], a[1], a[2], a[3], a[4], a[5], a[6], a[7], a[8], a[9]),
            11 => ((delegate* unmanaged[Stdcall]<int, int, int, int, int, int, int, int, int, int, int, int>)fn)(a[0], a[1], a[2], a[3], a[4], a[5], a[6], a[7], a[8], a[9], a[10]),
            12 => ((delegate* unmanaged[Stdcall]<int, int, int, int, int, int, int, int, int, int, int, int, int>)fn)(a[0], a[1], a[2], a[3], a[4], a[5], a[6], a[7], a[8], a[9], a[10], a[11]),
            13 => ((delegate* unmanaged[Stdcall]<int, int, int, int, int, int, int, int, int, int, int, int, int, int>)fn)(a[0], a[1], a[2], a[3], a[4], a[5], a[6], a[7], a[8], a[9], a[10], a[11], a[12]),
            14 => ((delegate* unmanaged[Stdcall]<int, int, int, int, int, int, int, int, int, int, int, int, int, int, int>)fn)(a[0], a[1], a[2], a[3], a[4], a[5], a[6], a[7], a[8], a[9], a[10], a[11], a[12], a[13]),
            _ => throw new NotSupportedException($"Declare stdcall con {a.Count} slots excede el límite soportado.")
        };
    }

    private static float InvokeStdcallFloatX86(IntPtr fn, List<int> a)
    {
        return a.Count switch
        {
            0 => ((delegate* unmanaged[Stdcall]<float>)fn)(),
            1 => ((delegate* unmanaged[Stdcall]<int, float>)fn)(a[0]),
            2 => ((delegate* unmanaged[Stdcall]<int, int, float>)fn)(a[0], a[1]),
            3 => ((delegate* unmanaged[Stdcall]<int, int, int, float>)fn)(a[0], a[1], a[2]),
            4 => ((delegate* unmanaged[Stdcall]<int, int, int, int, float>)fn)(a[0], a[1], a[2], a[3]),
            5 => ((delegate* unmanaged[Stdcall]<int, int, int, int, int, float>)fn)(a[0], a[1], a[2], a[3], a[4]),
            6 => ((delegate* unmanaged[Stdcall]<int, int, int, int, int, int, float>)fn)(a[0], a[1], a[2], a[3], a[4], a[5]),
            _ => InvokeStdcallIntX86(fn, a)
        };
    }

    private static double InvokeStdcallDoubleX86(IntPtr fn, List<int> a)
    {
        return a.Count switch
        {
            0 => ((delegate* unmanaged[Stdcall]<double>)fn)(),
            1 => ((delegate* unmanaged[Stdcall]<int, double>)fn)(a[0]),
            2 => ((delegate* unmanaged[Stdcall]<int, int, double>)fn)(a[0], a[1]),
            3 => ((delegate* unmanaged[Stdcall]<int, int, int, double>)fn)(a[0], a[1], a[2]),
            4 => ((delegate* unmanaged[Stdcall]<int, int, int, int, double>)fn)(a[0], a[1], a[2], a[3]),
            _ => InvokeStdcallIntX86(fn, a)
        };
    }

    private static bool TryResolveFunctionPointer(string libraryName, string entryPoint, out IntPtr fnPtr)
    {
        fnPtr = IntPtr.Zero;
        string normalizedLib = libraryName.Trim();
        if (!normalizedLib.Contains('.', StringComparison.Ordinal))
        {
            normalizedLib += ".dll";
        }

        IntPtr libHandle = s_loadedLibraries.GetOrAdd(normalizedLib, static lib =>
        {
            if (NativeLibrary.TryLoad(lib, out IntPtr h))
                return h;
            return IntPtr.Zero;
        });

        if (libHandle == IntPtr.Zero)
            return false;

        fnPtr = s_resolvedExports.GetOrAdd((libHandle, entryPoint), static key =>
        {
            if (NativeLibrary.TryGetExport(key.Lib, key.Entry, out IntPtr export))
                return export;
            // En VB6 clásico, si no existe el nombre exacto se busca el sufijo ANSI 'A'
            if (!key.Entry.EndsWith('A') && !key.Entry.EndsWith('W') &&
                NativeLibrary.TryGetExport(key.Lib, key.Entry + "A", out export))
            {
                return export;
            }
            return IntPtr.Zero;
        });

        return fnPtr != IntPtr.Zero;
    }

    private static string StripInlineComment(string line)
    {
        bool inQuotes = false;
        for (int i = 0; i < line.Length; i++)
        {
            if (line[i] == '"') inQuotes = !inQuotes;
            else if (line[i] == '\'' && !inQuotes) return line[..i];
        }
        return line;
    }
}
