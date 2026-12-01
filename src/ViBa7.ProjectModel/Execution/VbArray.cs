using System;
using System.Buffers.Binary;
using System.Collections.Generic;

namespace ViBa7.ProjectModel.Execution;

/// <summary>
/// Representa un arreglo tipado de Visual Basic 6.0 (estático o dinámico con ReDim / ReDim Preserve),
/// soportando límites inferiores arbitrarios (LBound .. UBound) y marshaling binario nativo para APIs Win32/GDI+.
/// </summary>
public sealed class VbArray
{
    private VbValue[] _elements;

    public string ElementTypeName { get; }
    public int LBound { get; private set; }
    public int UBound { get; private set; }
    public bool IsAllocated { get; private set; }
    public int Length => IsAllocated ? _elements.Length : 0;

    public VbArray(string elementTypeName = "Variant")
    {
        ElementTypeName = string.IsNullOrWhiteSpace(elementTypeName) ? "Variant" : elementTypeName.Trim();
        _elements = [];
        LBound = 0;
        UBound = -1;
        IsAllocated = false;
    }

    public VbArray(string elementTypeName, int lBound, int uBound, Func<VbValue>? elementFactory = null)
    {
        ElementTypeName = string.IsNullOrWhiteSpace(elementTypeName) ? "Variant" : elementTypeName.Trim();
        _elements = [];
        Resize(lBound, uBound, preserve: false, elementFactory);
    }

    public void Resize(int lBound, int uBound, bool preserve, Func<VbValue>? elementFactory = null)
    {
        if (uBound < lBound)
        {
            _elements = [];
            LBound = lBound;
            UBound = uBound;
            IsAllocated = false;
            return;
        }

        int newLen = uBound - lBound + 1;
        var next = new VbValue[newLen];

        for (int i = 0; i < newLen; i++)
        {
            int logicalIdx = lBound + i;
            if (preserve && IsAllocated && logicalIdx >= LBound && logicalIdx <= UBound)
            {
                next[i] = _elements[logicalIdx - LBound];
            }
            else
            {
                next[i] = elementFactory != null ? elementFactory() : CreateDefaultElement(ElementTypeName);
            }
        }

        _elements = next;
        LBound = lBound;
        UBound = uBound;
        IsAllocated = true;
    }

    public VbValue GetElement(int index)
    {
        if (!IsAllocated || index < LBound || index > UBound)
            return CreateDefaultElement(ElementTypeName);
        return _elements[index - LBound];
    }

    public void SetElement(int index, VbValue value)
    {
        if (!IsAllocated)
        {
            if (index < 0) return;
            Resize(0, index, preserve: false);
        }
        if (index < LBound || index > UBound)
            return;
        _elements[index - LBound] = CoerceElement(value, ElementTypeName);
    }

    public VbArray Clone()
    {
        var copy = new VbArray(ElementTypeName);
        if (IsAllocated)
        {
            copy._elements = (VbValue[])_elements.Clone();
            copy.LBound = LBound;
            copy.UBound = UBound;
            copy.IsAllocated = true;
        }
        return copy;
    }

    public static VbArray FromByteArray(byte[] bytes)
    {
        var arr = new VbArray("Byte");
        if (bytes.Length == 0) return arr;
        arr.Resize(0, bytes.Length - 1, preserve: false);
        for (int i = 0; i < bytes.Length; i++)
        {
            arr._elements[i] = VbValue.FromLong(bytes[i]);
        }
        return arr;
    }

    public byte[] ToByteArray()
    {
        if (!IsAllocated || _elements.Length == 0) return [];
        if (ElementTypeName.Equals("Byte", StringComparison.OrdinalIgnoreCase))
        {
            var res = new byte[_elements.Length];
            for (int i = 0; i < _elements.Length; i++)
            {
                res[i] = unchecked((byte)_elements[i].AsLong());
            }
            return res;
        }
        return ToNativeBytes(LBound, null);
    }

    public int GetNativeElementSize(VbUdtRegistry? udtRegistry)
    {
        switch (ElementTypeName.ToUpperInvariant())
        {
            case "BYTE":
                return 1;
            case "INTEGER" or "BOOLEAN":
                return 2;
            case "LONG" or "SINGLE" or "OLE_COLOR":
                return 4;
            case "DOUBLE" or "CURRENCY" or "DATE":
                return 8;
            default:
                if (udtRegistry != null && udtRegistry.TryGetLayout(ElementTypeName, out var layout) && layout != null)
                {
                    return Math.Max(1, layout.TotalSize);
                }
                return 4;
        }
    }

    public byte[] ToNativeBytes(int startIndex, VbUdtRegistry? udtRegistry)
    {
        if (!IsAllocated || startIndex > UBound) return new byte[4];
        int clampedStart = Math.Max(LBound, startIndex);
        int count = UBound - clampedStart + 1;
        int elemSize = GetNativeElementSize(udtRegistry);
        byte[] buffer = new byte[Math.Max(4, count * elemSize)];

        string upper = ElementTypeName.ToUpperInvariant();
        for (int i = 0; i < count; i++)
        {
            var elem = _elements[clampedStart - LBound + i];
            int offset = i * elemSize;
            switch (upper)
            {
                case "BYTE":
                    buffer[offset] = unchecked((byte)elem.AsLong());
                    break;
                case "INTEGER":
                    BinaryPrimitives.WriteInt16LittleEndian(buffer.AsSpan(offset, 2), unchecked((short)elem.AsLong()));
                    break;
                case "BOOLEAN":
                    BinaryPrimitives.WriteInt16LittleEndian(buffer.AsSpan(offset, 2), elem.AsBoolean() ? (short)-1 : (short)0);
                    break;
                case "SINGLE":
                    BinaryPrimitives.WriteSingleLittleEndian(buffer.AsSpan(offset, 4), (float)elem.AsDouble());
                    break;
                case "DOUBLE":
                    BinaryPrimitives.WriteDoubleLittleEndian(buffer.AsSpan(offset, 8), elem.AsDouble());
                    break;
                default:
                    if (udtRegistry != null &&
                        udtRegistry.TryGetLayout(ElementTypeName, out var layout) &&
                        layout != null &&
                        elem.RawValue is VbDynamicObject udtObj)
                    {
                        layout.WriteToSpan(udtObj, buffer.AsSpan(offset, elemSize), udtRegistry);
                    }
                    else
                    {
                        BinaryPrimitives.WriteInt32LittleEndian(buffer.AsSpan(offset, 4), elem.AsLong());
                    }
                    break;
            }
        }

        return buffer;
    }

    public void ReadFromNativeBytes(int startIndex, ReadOnlySpan<byte> buffer, VbUdtRegistry? udtRegistry)
    {
        if (!IsAllocated || startIndex > UBound) return;
        int clampedStart = Math.Max(LBound, startIndex);
        int count = UBound - clampedStart + 1;
        int elemSize = GetNativeElementSize(udtRegistry);
        string upper = ElementTypeName.ToUpperInvariant();

        for (int i = 0; i < count; i++)
        {
            int offset = i * elemSize;
            if (offset + elemSize > buffer.Length) break;

            int idx = clampedStart - LBound + i;
            switch (upper)
            {
                case "BYTE":
                    _elements[idx] = VbValue.FromLong(buffer[offset]);
                    break;
                case "INTEGER":
                    _elements[idx] = VbValue.FromInteger(BinaryPrimitives.ReadInt16LittleEndian(buffer.Slice(offset, 2)));
                    break;
                case "BOOLEAN":
                    _elements[idx] = VbValue.FromBoolean(BinaryPrimitives.ReadInt16LittleEndian(buffer.Slice(offset, 2)) != 0);
                    break;
                case "SINGLE":
                    _elements[idx] = VbValue.FromSingle(BinaryPrimitives.ReadSingleLittleEndian(buffer.Slice(offset, 4)));
                    break;
                case "DOUBLE":
                    _elements[idx] = VbValue.FromDouble(BinaryPrimitives.ReadDoubleLittleEndian(buffer.Slice(offset, 8)));
                    break;
                default:
                    if (udtRegistry != null &&
                        udtRegistry.TryGetLayout(ElementTypeName, out var layout) &&
                        layout != null)
                    {
                        var udtObj = _elements[idx].RawValue as VbDynamicObject ?? new VbDynamicObject(ElementTypeName, ElementTypeName);
                        layout.ReadFromSpan(udtObj, buffer.Slice(offset, elemSize), udtRegistry);
                        _elements[idx] = VbValue.FromObject(udtObj);
                    }
                    else
                    {
                        _elements[idx] = VbValue.FromLong(BinaryPrimitives.ReadInt32LittleEndian(buffer.Slice(offset, 4)));
                    }
                    break;
            }
        }
    }

    public static VbValue CreateDefaultElement(string typeName)
    {
        return typeName.ToUpperInvariant() switch
        {
            "BYTE" or "LONG" or "OLE_COLOR" => VbValue.FromLong(0),
            "INTEGER" => VbValue.FromInteger(0),
            "SINGLE" => VbValue.FromSingle(0f),
            "DOUBLE" => VbValue.FromDouble(0.0),
            "BOOLEAN" => VbValue.False,
            "STRING" => VbValue.FromString(string.Empty),
            "OBJECT" or "STDFONT" or "STDPICTURE" or "IPICTUREDISP" or "IFONTDISP" => VbValue.Nothing,
            "VARIANT" or "" => VbValue.Empty,
            _ => VbValue.FromObject(new VbDynamicObject(typeName, typeName))
        };
    }

    private static VbValue CoerceElement(VbValue value, string typeName)
    {
        return typeName.ToUpperInvariant() switch
        {
            "BYTE" => VbValue.FromLong(Math.Clamp(value.AsLong(), 0, 255)),
            "INTEGER" => VbValue.FromInteger(unchecked((short)value.AsLong())),
            "LONG" or "OLE_COLOR" => VbValue.FromLong(value.AsLong()),
            "SINGLE" => VbValue.FromSingle((float)value.AsDouble()),
            "DOUBLE" => VbValue.FromDouble(value.AsDouble()),
            "BOOLEAN" => VbValue.FromBoolean(value.AsBoolean()),
            "STRING" => VbValue.FromString(value.AsString()),
            _ => value
        };
    }
}
