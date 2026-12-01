using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Text;

namespace ViBa7.ProjectModel.Execution;

/// <summary>
/// Objeto PropertyBag ejecutable en tiempo de diseño y ejecución para UserControls (.ctl) y componentes ActiveX.
/// Implementa ILiveControl para permitir llamadas directas a PropBag.ReadProperty y PropBag.WriteProperty en código VB6,
/// realizando coerción fiel al tipo del valor por defecto (Boolean, Long/OLE_COLOR, Single, Double, StdFont, Byte()).
/// </summary>
public sealed class VbPropertyBagRuntime : ILiveControl
{
    private readonly Dictionary<string, VbValue> _properties = new(StringComparer.OrdinalIgnoreCase);

    public string Name => "PropBag";
    public string TypeName => "PropertyBag";
    public int Count => _properties.Count;

    public IReadOnlyDictionary<string, VbValue> Properties => _properties;

    public VbPropertyBagRuntime(IDictionary<string, string>? initialStringProperties = null)
    {
        if (initialStringProperties != null)
        {
            foreach (var kvp in initialStringProperties)
            {
                _properties[kvp.Key] = VbUserControlDesignSandbox.ParsePropertyStringToVbValue(kvp.Value);
            }
        }
    }

    public void SetPropertyDirect(string name, VbValue value)
    {
        if (!string.IsNullOrWhiteSpace(name))
        {
            _properties[name] = value;
        }
    }

    public VbValue ReadProperty(string name, VbValue? defaultValue = null)
    {
        VbValue fallback = CloneIfStdFont(defaultValue ?? VbValue.Empty);
        if (string.IsNullOrWhiteSpace(name))
            return fallback;

        if (!_properties.TryGetValue(name, out var stored) || stored.IsEmpty)
            return fallback;

        return CoerceToDefaultType(stored, fallback);
    }

    public void WriteProperty(string name, VbValue value, VbValue? defaultValue = null)
    {
        if (string.IsNullOrWhiteSpace(name)) return;
        _properties[name] = value;
    }

    public VbValue GetProperty(string propertyName)
    {
        switch (propertyName.ToUpperInvariant())
        {
            case "COUNT":
                return VbValue.FromLong(_properties.Count);

            case "CONTENTS":
                return VbValue.FromObject(SerializeToBytes());

            default:
                return _properties.TryGetValue(propertyName, out var val) ? val : VbValue.Empty;
        }
    }

    public void SetProperty(string propertyName, VbValue value)
    {
        switch (propertyName.ToUpperInvariant())
        {
            case "CONTENTS":
                if (value.RawValue is byte[] bytes)
                {
                    DeserializeFromBytes(bytes);
                }
                else if (value.RawValue is VbArray vbArr)
                {
                    DeserializeFromBytes(vbArr.ToByteArray());
                }
                break;

            default:
                _properties[propertyName] = value;
                break;
        }
    }

    public VbValue InvokeMethod(string methodName, VbValue[] args)
    {
        switch (methodName.ToUpperInvariant())
        {
            case "READPROPERTY":
                if (args.Length > 0)
                {
                    string propName = args[0].AsString();
                    VbValue defVal = args.Length > 1 ? args[1] : VbValue.Empty;
                    return ReadProperty(propName, defVal);
                }
                return VbValue.Empty;

            case "WRITEPROPERTY":
                if (args.Length > 1)
                {
                    string propName = args[0].AsString();
                    VbValue val = args[1];
                    VbValue defVal = args.Length > 2 ? args[2] : VbValue.Empty;
                    WriteProperty(propName, val, defVal);
                }
                return VbValue.Empty;

            case "CLEAR":
                _properties.Clear();
                return VbValue.Empty;

            default:
                return VbValue.Empty;
        }
    }

    public static VbValue CoerceToDefaultType(VbValue stored, VbValue fallback)
    {
        if (stored.RawValue is byte[] rawBytes)
        {
            return VbValue.FromObject(VbArray.FromByteArray(rawBytes));
        }

        if (stored.RawValue is VbDynamicObject dynObj && dynObj.TypeName.Equals("StdFont", StringComparison.OrdinalIgnoreCase))
        {
            return CloneIfStdFont(stored);
        }

        if (fallback.IsEmpty)
            return stored;

        // Si el valor esperado es un objeto StdFont y lo guardado no es un objeto, devolver el fallback clonado
        if (fallback.RawValue is VbDynamicObject fbObj && fbObj.TypeName.Equals("StdFont", StringComparison.OrdinalIgnoreCase))
        {
            return stored.VarType == VbVarType.Object && stored.RawValue != null ? stored : fallback;
        }

        // Si viene como cadena cruda de .frm (ej. "-1  'True", "&H8000000F&", "\"Hola\"")
        if (stored.VarType == VbVarType.String && fallback.VarType != VbVarType.String)
        {
            stored = VbUserControlDesignSandbox.ParsePropertyStringToVbValue(stored.AsString());
        }

        return fallback.VarType switch
        {
            VbVarType.Boolean => VbValue.FromBoolean(stored.AsBoolean()),
            VbVarType.Integer => VbValue.FromInteger(unchecked((short)stored.AsLong())),
            VbVarType.Long => VbValue.FromLong(stored.AsLong()),
            VbVarType.Single => VbValue.FromSingle((float)stored.AsDouble()),
            VbVarType.Double => VbValue.FromDouble(stored.AsDouble()),
            VbVarType.String => VbValue.FromString(UnquoteFrmString(stored.AsString())),
            _ => stored
        };
    }

    private static string UnquoteFrmString(string raw)
    {
        if (raw.Length >= 2 && raw.StartsWith('"') && raw.EndsWith('"'))
            return raw[1..^1];
        return raw;
    }

    private static VbValue CloneIfStdFont(VbValue val)
    {
        if (val.RawValue is VbDynamicObject dyn && dyn.TypeName.Equals("StdFont", StringComparison.OrdinalIgnoreCase))
        {
            var copy = new VbDynamicObject(dyn.Name, "StdFont");
            copy.SetProperty("Name", dyn.GetProperty("Name"));
            copy.SetProperty("Size", dyn.GetProperty("Size"));
            copy.SetProperty("Bold", dyn.GetProperty("Bold"));
            copy.SetProperty("Italic", dyn.GetProperty("Italic"));
            copy.SetProperty("Underline", dyn.GetProperty("Underline"));
            copy.SetProperty("Strikethrough", dyn.GetProperty("Strikethrough"));
            copy.SetProperty("Weight", dyn.GetProperty("Weight"));
            copy.SetProperty("Charset", dyn.GetProperty("Charset"));
            return VbValue.FromObject(copy);
        }
        return val;
    }

    public byte[] SerializeToBytes()
    {
        using var ms = new MemoryStream();
        using var bw = new BinaryWriter(ms, Encoding.UTF8);

        bw.Write(Encoding.ASCII.GetBytes("VB7P"));
        bw.Write(_properties.Count);

        foreach (var kvp in _properties)
        {
            bw.Write(kvp.Key);
            bw.Write(kvp.Value.AsString());
        }

        return ms.ToArray();
    }

    public void DeserializeFromBytes(byte[] data)
    {
        if (data == null || data.Length < 8) return;

        using var ms = new MemoryStream(data);
        using var br = new BinaryReader(ms, Encoding.UTF8);

        string magic = Encoding.ASCII.GetString(br.ReadBytes(4));
        if (magic != "VB7P") return;

        int count = br.ReadInt32();
        for (int i = 0; i < count && ms.Position < ms.Length; i++)
        {
            string key = br.ReadString();
            string val = br.ReadString();
            _properties[key] = VbUserControlDesignSandbox.ParsePropertyStringToVbValue(val);
        }
    }
}
