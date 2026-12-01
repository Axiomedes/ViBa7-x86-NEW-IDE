using System;
using System.Globalization;

namespace ViBa7.ProjectModel.Execution;

/// <summary>
/// Implementación de funciones intrínsecas del runtime de Visual Basic 6.0
/// invocables directamente por el motor de ejecución en caliente.
/// </summary>
public static class VbRuntimeFunctions
{
    private static readonly Random _random = new();

    #region Funciones de Cadena

    public static VbValue Len(VbValue val) => VbValue.FromLong(val.AsString().Length);

    public static VbValue Mid(VbValue str, VbValue start, VbValue? length = null)
    {
        string s = str.AsString();
        int st = Math.Max(1, start.AsLong()) - 1;
        if (st >= s.Length) return VbValue.FromString(string.Empty);

        if (length == null || length.Value.IsEmpty)
        {
            return VbValue.FromString(s[st..]);
        }

        int len = Math.Max(0, length.Value.AsLong());
        int available = Math.Min(len, s.Length - st);
        return VbValue.FromString(s.Substring(st, available));
    }

    public static VbValue Left(VbValue str, VbValue length)
    {
        string s = str.AsString();
        int len = Math.Max(0, Math.Min(length.AsLong(), s.Length));
        return VbValue.FromString(s[..len]);
    }

    public static VbValue Right(VbValue str, VbValue length)
    {
        string s = str.AsString();
        int len = Math.Max(0, Math.Min(length.AsLong(), s.Length));
        return VbValue.FromString(s.Substring(s.Length - len, len));
    }

    public static VbValue InStr(VbValue arg1, VbValue arg2, VbValue? arg3 = null)
    {
        // Firma: InStr([start], string1, string2)
        int start = 1;
        string s1, s2;

        if (arg3 != null && !arg3.Value.IsEmpty)
        {
            start = Math.Max(1, arg1.AsLong());
            s1 = arg2.AsString();
            s2 = arg3.Value.AsString();
        }
        else
        {
            s1 = arg1.AsString();
            s2 = arg2.AsString();
        }

        if (string.IsNullOrEmpty(s2)) return VbValue.FromLong(start);
        if (string.IsNullOrEmpty(s1) || start > s1.Length) return VbValue.FromLong(0);

        int idx = s1.IndexOf(s2, start - 1, StringComparison.OrdinalIgnoreCase);
        return VbValue.FromLong(idx >= 0 ? idx + 1 : 0);
    }

    public static VbValue UCase(VbValue val) => VbValue.FromString(val.AsString().ToUpperInvariant());
    public static VbValue LCase(VbValue val) => VbValue.FromString(val.AsString().ToLowerInvariant());

    public static VbValue Trim(VbValue val) => VbValue.FromString(val.AsString().Trim());
    public static VbValue LTrim(VbValue val) => VbValue.FromString(val.AsString().TrimStart());
    public static VbValue RTrim(VbValue val) => VbValue.FromString(val.AsString().TrimEnd());

    public static VbValue Space(VbValue count) => VbValue.FromString(new string(' ', Math.Max(0, count.AsLong())));

    public static VbValue Chr(VbValue charCode) => VbValue.FromString(((char)unchecked((ushort)charCode.AsLong())).ToString());

    public static VbValue ChrW(VbValue charCode) => VbValue.FromString(((char)unchecked((ushort)charCode.AsLong())).ToString());

    public static VbValue Asc(VbValue val)
    {
        string s = val.AsString();
        return s.Length > 0 ? VbValue.FromInteger(unchecked((short)s[0])) : VbValue.FromInteger(0);
    }

    public static VbValue AscW(VbValue val)
    {
        string s = val.AsString();
        return s.Length > 0 ? VbValue.FromLong(s[0]) : VbValue.FromLong(0);
    }

    public static VbValue Replace(VbValue expression, VbValue find, VbValue replaceWith)
    {
        return VbValue.FromString(expression.AsString().Replace(find.AsString(), replaceWith.AsString(), StringComparison.OrdinalIgnoreCase));
    }

    #endregion

    #region Funciones de Conversión y Comprobación

    public static VbValue Val(VbValue val)
    {
        string s = val.AsString().Trim();
        if (string.IsNullOrEmpty(s)) return VbValue.FromDouble(0.0);

        int end = 0;
        bool hasDot = false;
        if (end < s.Length && (s[end] == '+' || s[end] == '-')) end++;
        while (end < s.Length)
        {
            char c = s[end];
            if (char.IsDigit(c)) { end++; continue; }
            if (c == '.' && !hasDot) { hasDot = true; end++; continue; }
            break;
        }

        if (end == 0) return VbValue.FromDouble(0.0);
        string sub = s[..end];
        if (double.TryParse(sub, NumberStyles.Any, CultureInfo.InvariantCulture, out double d))
        {
            return VbValue.FromDouble(d);
        }
        return VbValue.FromDouble(0.0);
    }

    public static VbValue Str(VbValue val)
    {
        double d = val.AsDouble();
        return VbValue.FromString(d >= 0 ? " " + d.ToString(CultureInfo.InvariantCulture) : d.ToString(CultureInfo.InvariantCulture));
    }

    public static VbValue CByte(VbValue val) => VbValue.FromLong(Math.Clamp((int)Math.Round(val.AsDouble()), 0, 255));
    public static VbValue CInt(VbValue val) => VbValue.FromInteger((short)val.AsLong());
    public static VbValue CLng(VbValue val) => VbValue.FromLong(val.AsLong());
    public static VbValue CSng(VbValue val) => VbValue.FromSingle((float)val.AsDouble());
    public static VbValue CDbl(VbValue val) => VbValue.FromDouble(val.AsDouble());
    public static VbValue CBool(VbValue val) => VbValue.FromBoolean(val.AsBoolean());
    public static VbValue CStr(VbValue val) => VbValue.FromString(val.AsString());
    public static VbValue CDate(VbValue val) => VbValue.FromDate(val.AsDate());

    public static VbValue IsNumeric(VbValue val) => VbValue.FromBoolean(val.IsNumeric);
    public static VbValue IsDate(VbValue val) => VbValue.FromBoolean(val.VarType == VbVarType.Date || DateTime.TryParse(val.AsString(), CultureInfo.InvariantCulture, DateTimeStyles.None, out _));
    public static VbValue IsEmpty(VbValue val) => VbValue.FromBoolean(val.IsEmpty);
    public static VbValue IsNull(VbValue val) => VbValue.FromBoolean(val.IsNull);

    #endregion

    #region Funciones Matemáticas

    public static VbValue Abs(VbValue val) => VbValue.FromDouble(Math.Abs(val.AsDouble()));
    public static VbValue Sqr(VbValue val) => VbValue.FromDouble(Math.Sqrt(val.AsDouble()));
    public static VbValue Int(VbValue val) => VbValue.FromLong((int)Math.Floor(val.AsDouble()));
    public static VbValue Fix(VbValue val) => VbValue.FromLong((int)Math.Truncate(val.AsDouble()));
    public static VbValue Round(VbValue val, VbValue? decimals = null)
    {
        int dec = decimals?.AsLong() ?? 0;
        return VbValue.FromDouble(Math.Round(val.AsDouble(), Math.Max(0, dec)));
    }
    public static VbValue Rnd(VbValue? val = null) => VbValue.FromSingle((float)_random.NextDouble());
    public static VbValue Sgn(VbValue val) => VbValue.FromInteger((short)Math.Sign(val.AsDouble()));

    #endregion

    #region Fecha y Hora

    public static VbValue Now() => VbValue.FromDate(DateTime.Now);
    public static VbValue Date() => VbValue.FromDate(DateTime.Today);
    public static VbValue Time() => VbValue.FromString(DateTime.Now.ToString("HH:mm:ss"));
    public static VbValue Year(VbValue date) => VbValue.FromInteger((short)date.AsDate().Year);
    public static VbValue Month(VbValue date) => VbValue.FromInteger((short)date.AsDate().Month);
    public static VbValue Day(VbValue date) => VbValue.FromInteger((short)date.AsDate().Day);
    public static VbValue Hour(VbValue date) => VbValue.FromInteger((short)date.AsDate().Hour);
    public static VbValue Minute(VbValue date) => VbValue.FromInteger((short)date.AsDate().Minute);
    public static VbValue Second(VbValue date) => VbValue.FromInteger((short)date.AsDate().Second);

    public static VbValue IIf(VbValue expression, VbValue truePart, VbValue falsePart) =>
        expression.AsBoolean() ? truePart : falsePart;

    #endregion

    public static bool TryInvoke(string functionName, VbValue[] args, out VbValue result)
    {
        result = VbValue.Empty;
        string fn = functionName.Trim().TrimEnd('$').ToUpperInvariant();

        switch (fn)
        {
            case "IIF":
                if (args.Length >= 3) { result = IIf(args[0], args[1], args[2]); return true; }
                break;
            case "LEN":
                if (args.Length >= 1) { result = Len(args[0]); return true; }
                break;
            case "MID":
                if (args.Length >= 2) { result = Mid(args[0], args[1], args.Length >= 3 ? args[2] : null); return true; }
                break;
            case "LEFT":
                if (args.Length >= 2) { result = Left(args[0], args[1]); return true; }
                break;
            case "RIGHT":
                if (args.Length >= 2) { result = Right(args[0], args[1]); return true; }
                break;
            case "INSTR":
                if (args.Length >= 2) { result = InStr(args[0], args[1], args.Length >= 3 ? args[2] : null); return true; }
                break;
            case "UCASE":
                if (args.Length >= 1) { result = UCase(args[0]); return true; }
                break;
            case "LCASE":
                if (args.Length >= 1) { result = LCase(args[0]); return true; }
                break;
            case "TRIM":
                if (args.Length >= 1) { result = Trim(args[0]); return true; }
                break;
            case "LTRIM":
                if (args.Length >= 1) { result = LTrim(args[0]); return true; }
                break;
            case "RTRIM":
                if (args.Length >= 1) { result = RTrim(args[0]); return true; }
                break;
            case "SPACE":
                if (args.Length >= 1) { result = Space(args[0]); return true; }
                break;
            case "CHR":
                if (args.Length >= 1) { result = Chr(args[0]); return true; }
                break;
            case "CHRW":
                if (args.Length >= 1) { result = ChrW(args[0]); return true; }
                break;
            case "ASC":
                if (args.Length >= 1) { result = Asc(args[0]); return true; }
                break;
            case "ASCW":
                if (args.Length >= 1) { result = AscW(args[0]); return true; }
                break;
            case "REPLACE":
                if (args.Length >= 3) { result = Replace(args[0], args[1], args[2]); return true; }
                break;
            case "VAL":
                if (args.Length >= 1) { result = Val(args[0]); return true; }
                break;
            case "STR":
                if (args.Length >= 1) { result = Str(args[0]); return true; }
                break;
            case "CBYTE":
                if (args.Length >= 1) { result = CByte(args[0]); return true; }
                break;
            case "CINT":
                if (args.Length >= 1) { result = CInt(args[0]); return true; }
                break;
            case "CLNG":
                if (args.Length >= 1) { result = CLng(args[0]); return true; }
                break;
            case "CSNG":
                if (args.Length >= 1) { result = CSng(args[0]); return true; }
                break;
            case "CDBL":
                if (args.Length >= 1) { result = CDbl(args[0]); return true; }
                break;
            case "CBOOL":
                if (args.Length >= 1) { result = CBool(args[0]); return true; }
                break;
            case "CSTR":
                if (args.Length >= 1) { result = CStr(args[0]); return true; }
                break;
            case "CDATE":
                if (args.Length >= 1) { result = CDate(args[0]); return true; }
                break;
            case "ISNUMERIC":
                if (args.Length >= 1) { result = IsNumeric(args[0]); return true; }
                break;
            case "ISDATE":
                if (args.Length >= 1) { result = IsDate(args[0]); return true; }
                break;
            case "ISEMPTY":
                if (args.Length >= 1) { result = IsEmpty(args[0]); return true; }
                break;
            case "ISNULL":
                if (args.Length >= 1) { result = IsNull(args[0]); return true; }
                break;
            case "ABS":
                if (args.Length >= 1) { result = Abs(args[0]); return true; }
                break;
            case "SQR":
                if (args.Length >= 1) { result = Sqr(args[0]); return true; }
                break;
            case "INT":
                if (args.Length >= 1) { result = Int(args[0]); return true; }
                break;
            case "FIX":
                if (args.Length >= 1) { result = Fix(args[0]); return true; }
                break;
            case "ROUND":
                if (args.Length >= 1) { result = Round(args[0], args.Length >= 2 ? args[1] : null); return true; }
                break;
            case "RND":
                result = Rnd(args.Length >= 1 ? args[0] : null); return true;
            case "SGN":
                if (args.Length >= 1) { result = Sgn(args[0]); return true; }
                break;
            case "NOW":
                result = Now(); return true;
            case "DATE":
                result = Date(); return true;
            case "TIME":
                result = Time(); return true;
            case "YEAR":
                if (args.Length >= 1) { result = Year(args[0]); return true; }
                break;
            case "MONTH":
                if (args.Length >= 1) { result = Month(args[0]); return true; }
                break;
            case "DAY":
                if (args.Length >= 1) { result = Day(args[0]); return true; }
                break;
            case "HOUR":
                if (args.Length >= 1) { result = Hour(args[0]); return true; }
                break;
            case "MINUTE":
                if (args.Length >= 1) { result = Minute(args[0]); return true; }
                break;
            case "SECOND":
                if (args.Length >= 1) { result = Second(args[0]); return true; }
                break;
            case "RGB":
                if (args.Length >= 3)
                {
                    int r = Math.Clamp(args[0].AsLong(), 0, 255);
                    int g = Math.Clamp(args[1].AsLong(), 0, 255);
                    int b = Math.Clamp(args[2].AsLong(), 0, 255);
                    result = VbValue.FromLong((b << 16) | (g << 8) | r);
                    return true;
                }
                break;
            case "QBCOLOR":
                if (args.Length >= 1)
                {
                    int[] qb =
                    [
                        0x000000, 0x800000, 0x008000, 0x808000,
                        0x000080, 0x800080, 0x008080, 0xC0C0C0,
                        0x808080, 0xFF0000, 0x00FF00, 0xFFFF00,
                        0x0000FF, 0xFF00FF, 0x00FFFF, 0xFFFFFF
                    ];
                    int idx = Math.Clamp(args[0].AsLong(), 0, 15);
                    result = VbValue.FromLong(qb[idx]);
                    return true;
                }
                break;
            case "SIN":
                if (args.Length >= 1) { result = VbValue.FromDouble(Math.Sin(args[0].AsDouble())); return true; }
                break;
            case "COS":
                if (args.Length >= 1) { result = VbValue.FromDouble(Math.Cos(args[0].AsDouble())); return true; }
                break;
            case "TAN":
                if (args.Length >= 1) { result = VbValue.FromDouble(Math.Tan(args[0].AsDouble())); return true; }
                break;
            case "ATN":
                if (args.Length >= 1) { result = VbValue.FromDouble(Math.Atan(args[0].AsDouble())); return true; }
                break;
            case "EXP":
                if (args.Length >= 1) { result = VbValue.FromDouble(Math.Exp(args[0].AsDouble())); return true; }
                break;
            case "LOG":
                if (args.Length >= 1 && args[0].AsDouble() > 0) { result = VbValue.FromDouble(Math.Log(args[0].AsDouble())); return true; }
                break;
            case "HEX":
                if (args.Length >= 1) { result = VbValue.FromString(args[0].AsLong().ToString("X", CultureInfo.InvariantCulture)); return true; }
                break;
            case "OCT":
                if (args.Length >= 1) { result = VbValue.FromString(Convert.ToString(args[0].AsLong(), 8)); return true; }
                break;
            case "FORMAT":
                if (args.Length >= 1) { result = VbValue.FromString(args[0].AsString()); return true; }
                break;
            case "STRING":
                if (args.Length >= 2)
                {
                    int count = Math.Max(0, args[0].AsLong());
                    char ch = args[1].VarType == VbVarType.String
                        ? (args[1].AsString().Length > 0 ? args[1].AsString()[0] : ' ')
                        : (char)args[1].AsLong();
                    result = VbValue.FromString(new string(ch, count));
                    return true;
                }
                break;
            case "UBOUND":
                if (args.Length >= 1)
                {
                    if (args[0].RawValue is VbArray vbArr) { result = VbValue.FromLong(vbArr.UBound); return true; }
                    if (args[0].RawValue is ILiveControlArray ctrlArr) { result = VbValue.FromLong(ctrlArr.UBound); return true; }
                    result = VbValue.FromLong(0);
                    return true;
                }
                break;
            case "LBOUND":
                if (args.Length >= 1)
                {
                    if (args[0].RawValue is VbArray vbArr) { result = VbValue.FromLong(vbArr.LBound); return true; }
                    if (args[0].RawValue is ILiveControlArray ctrlArr) { result = VbValue.FromLong(ctrlArr.LBound); return true; }
                    result = VbValue.FromLong(0);
                    return true;
                }
                break;
            case "ARRAY":
                {
                    var arr = new VbArray("Variant");
                    if (args.Length > 0)
                    {
                        arr.Resize(0, args.Length - 1, preserve: false);
                        for (int i = 0; i < args.Length; i++) arr.SetElement(i, args[i]);
                    }
                    result = VbValue.FromObject(arr);
                    return true;
                }
            case "ISARRAY":
                if (args.Length >= 1) { result = VbValue.FromBoolean(args[0].RawValue is VbArray); return true; }
                break;
            case "ISOBJECT":
                if (args.Length >= 1) { result = VbValue.FromBoolean(args[0].VarType == VbVarType.Object); return true; }
                break;
            case "TYPENAME":
                if (args.Length >= 1)
                {
                    var v = args[0];
                    string tn = v.RawValue switch
                    {
                        VbArray a => $"{a.ElementTypeName}()",
                        ILiveControl lc => lc.TypeName,
                        null when v.IsNothing => "Nothing",
                        _ => v.VarType.ToString()
                    };
                    result = VbValue.FromString(tn);
                    return true;
                }
                break;
            case "MULDIV":
                if (args.Length >= 3)
                {
                    long denom = args[2].AsLong();
                    result = denom == 0
                        ? VbValue.FromLong(-1)
                        : VbValue.FromLong((int)Math.Round((double)args[0].AsLong() * args[1].AsLong() / denom));
                    return true;
                }
                break;
        }

        return false;
    }
}
