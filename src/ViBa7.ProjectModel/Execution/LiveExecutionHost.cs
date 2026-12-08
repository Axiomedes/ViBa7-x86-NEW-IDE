using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;
using ViBa7.ProjectModel.Navigation;
using ViBa7.ProjectModel.Vbp;

namespace ViBa7.ProjectModel.Execution;

public record LoadedParameter(
    string Name,
    string TypeName,
    bool IsByVal,
    bool IsOptional,
    bool IsArray,
    string? DefaultValueExpr = null
);

public record LoadedProcedure(
    string Name,
    string? ContainerName,
    List<string> Parameters,
    List<string> BodyLines,
    int StartLine,
    string? SourceFilePath = null,
    List<LoadedParameter>? ParameterMetadata = null,
    string? ReturnTypeName = null
);

/// <summary>
/// Orquestador general del motor de ejecución en caliente (Hot-Run Host).
/// Indexa los procedimientos, tipos UDT, enums y sentencias Declare de los archivos del proyecto,
/// resuelve invocaciones de eventos y coordina la ejecución en vivo sin compilar a disco.
/// </summary>
public class LiveExecutionHost
{
    private readonly VbExecutionContext _context;
    private readonly VbStatementInterpreter _interpreter;
    private readonly Dictionary<string, LoadedProcedure> _procedures = new(StringComparer.OrdinalIgnoreCase);

    public VbExecutionContext Context => _context;
    public VbStatementInterpreter Interpreter => _interpreter;

    public LiveExecutionHost(VbExecutionContext? context = null)
    {
        _context = context ?? new VbExecutionContext();
        _interpreter = new VbStatementInterpreter(_context);
        _context.ProcedureInvoker = (name, args) => InvokeProcedureWithResult(name, null, args);
        _context.BoundProcedureInvoker = (name, bindings) => InvokeBoundProcedureOrDeclare(name, null, bindings);
        _context.PropertyLetInvoker = (name, val) => InvokePropertyLetOrSet(name, null, val);
    }

    /// <summary>
    /// Indexa los procedimientos, estructuras Type, Enums, Consts, variables y Declares de un archivo VB6.
    /// </summary>
    public void LoadSourceCode(string code, string? containerName = null, string? sourceFilePath = null)
    {
        string preprocessedCode = PreprocessConditionalCompilation(code);
        var blocks = Advanced.VB6BlockParser.ParseBlocks(preprocessedCode);
        string[] allLines = preprocessedCode.Replace("\r\n", "\n").Split('\n');

        var procRegex = new Regex(
            @"^\s*(?:(?:Public|Private|Friend|Static)\s+)?(Sub|Function|Property\s+Get|Property\s+Let|Property\s+Set)\s+([a-zA-Z0-9_]+)\s*(?:\((.*)\))?(?:\s+As\s+([a-zA-Z0-9_]+(?:\(\))?))?\s*$",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        foreach (var block in blocks)
        {
            if (block.BlockType is "Sub" or "Function" or "Property")
            {
                int start = Math.Max(0, block.StartLine - 1);
                int end = Math.Min(allLines.Length - 1, block.EndLine - 1);

                // Colapsar encabezados de procedimiento multilínea con continuación '_'
                int headerEnd = start;
                string fullHeader = allLines[start];
                while (EndsWithLineContinuation(fullHeader) && headerEnd + 1 < end)
                {
                    int underscoreIdx = fullHeader.LastIndexOf('_');
                    fullHeader = fullHeader[..underscoreIdx].TrimEnd() + " " + allLines[headerEnd + 1].TrimStart();
                    headerEnd++;
                }

                string cleanHeader = StripComment(fullHeader).Trim();
                var match = procRegex.Match(cleanHeader);
                if (!match.Success) continue;

                string procKind = Regex.Replace(match.Groups[1].Value.Trim(), @"\s+", " ");
                string procName = match.Groups[2].Value;
                string rawParams = match.Groups[3].Success ? match.Groups[3].Value : string.Empty;
                string? returnType = match.Groups[4].Success ? match.Groups[4].Value.Trim() : null;

                var paramMeta = ParseProcedureParameters(rawParams);
                var paramNames = paramMeta.Select(p => p.Name).ToList();

                var body = new List<string>();
                for (int l = headerEnd + 1; l < end; l++)
                {
                    body.Add(allLines[l]);
                }

                body = CollapseLineContinuations(body);

                var proc = new LoadedProcedure(
                    Name: procName,
                    ContainerName: containerName,
                    Parameters: paramNames,
                    BodyLines: body,
                    StartLine: headerEnd + 1,
                    SourceFilePath: sourceFilePath,
                    ParameterMetadata: paramMeta,
                    ReturnTypeName: returnType
                );

                string key = !string.IsNullOrEmpty(containerName)
                    ? $"{containerName}.{procName}"
                    : procName;

                if (procKind.Equals("Property Let", StringComparison.OrdinalIgnoreCase) ||
                    procKind.Equals("Property Set", StringComparison.OrdinalIgnoreCase))
                {
                    bool isSet = procKind.Equals("Property Set", StringComparison.OrdinalIgnoreCase);
                    string prefix = isSet ? "PropertySet_" : "PropertyLet_";
                    _procedures[$"{prefix}{procName}"] = proc;
                    if (!isSet || !_procedures.ContainsKey($"PropertyLet_{procName}"))
                    {
                        _procedures[$"PropertyLet_{procName}"] = proc;
                    }
                    if (!string.IsNullOrEmpty(containerName))
                    {
                        _procedures[$"{containerName}.{prefix}{procName}"] = proc;
                        if (!isSet || !_procedures.ContainsKey($"{containerName}.PropertyLet_{procName}"))
                        {
                            _procedures[$"{containerName}.PropertyLet_{procName}"] = proc;
                        }
                    }
                    if (!_procedures.ContainsKey(procName))
                    {
                        _procedures[procName] = proc;
                    }
                }
                else if (procKind.Equals("Property Get", StringComparison.OrdinalIgnoreCase))
                {
                    _procedures[$"PropertyGet_{procName}"] = proc;
                    _procedures[procName] = proc;
                    if (!string.IsNullOrEmpty(containerName))
                    {
                        _procedures[$"{containerName}.PropertyGet_{procName}"] = proc;
                        _procedures[$"{containerName}.{procName}"] = proc;
                    }
                }
                else
                {
                    _procedures[key] = proc;
                    _procedures[procName] = proc;
                }
            }
        }

        // 2. Indexar sección de Declaraciones (UDTs, Enums, Consts, Declares y variables de módulo)
        var procedureLines = new HashSet<int>();
        foreach (var block in blocks)
        {
            if (block.BlockType is "Sub" or "Function" or "Property")
            {
                for (int l = Math.Max(0, block.StartLine - 1); l <= Math.Min(allLines.Length - 1, block.EndLine - 1); l++)
                {
                    procedureLines.Add(l);
                }
            }
        }

        ParseDeclarationsSection(allLines, procedureLines, containerName);
    }

    private static List<LoadedParameter> ParseProcedureParameters(string rawParams)
    {
        var list = new List<LoadedParameter>();
        if (string.IsNullOrWhiteSpace(rawParams)) return list;

        foreach (var part in SplitTopLevelCommas(rawParams))
        {
            string p = part.Trim();
            if (string.IsNullOrEmpty(p)) continue;

            bool isOptional = false;
            bool isByVal = false; // En VB6 el modo por omisión es ByRef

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
                if (p.StartsWith("ParamArray ", StringComparison.OrdinalIgnoreCase))
                {
                    p = p["ParamArray ".Length..].TrimStart();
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
            var asMatch = Regex.Match(p, @"\s+As\s+", RegexOptions.IgnoreCase);
            string pName;
            if (asMatch.Success)
            {
                pName = p[..asMatch.Index].Trim();
                typeName = p[(asMatch.Index + asMatch.Length)..].Trim();
            }
            else
            {
                pName = p.Trim();
            }

            bool isArray = pName.EndsWith("()", StringComparison.Ordinal);
            pName = pName.TrimEnd('(', ')').Trim();
            typeName = typeName.TrimEnd('(', ')').Trim();

            if (!string.IsNullOrEmpty(pName))
            {
                list.Add(new LoadedParameter(pName, typeName, isByVal, isOptional, isArray, defaultExpr));
            }
        }

        return list;
    }

    /// <summary>
    /// Preprocesa directivas `#Const` y `#If ... #ElseIf ... #Else ... #End If` preservando números de línea exactos.
    /// </summary>
    private string PreprocessConditionalCompilation(string code)
    {
        if (!code.Contains('#', StringComparison.Ordinal))
            return code;

        var ccVars = new Dictionary<string, VbValue>(StringComparer.OrdinalIgnoreCase)
        {
            ["Win32"] = VbValue.True,
            ["Win16"] = VbValue.False,
            ["Win64"] = VbValue.FromBoolean(IntPtr.Size == 8),
            ["VBA6"] = VbValue.True,
            ["VBA7"] = VbValue.FromBoolean(_context.Dialect != VbLanguageDialect.Vb6Classic)
        };

        string[] lines = code.Replace("\r\n", "\n").Split('\n');
        var stack = new Stack<(bool ParentActive, bool CurrentActive, bool AnyBranchTaken)>();

        for (int i = 0; i < lines.Length; i++)
        {
            string trimmed = lines[i].Trim();
            bool isActive = stack.Count == 0 || stack.Peek().CurrentActive;

            if (trimmed.StartsWith("#Const ", StringComparison.OrdinalIgnoreCase))
            {
                if (isActive)
                {
                    string rest = trimmed["#Const ".Length..].Trim();
                    int eq = rest.IndexOf('=');
                    if (eq > 0)
                    {
                        string cName = rest[..eq].Trim();
                        string cExpr = rest[(eq + 1)..].Trim();
                        ccVars[cName] = EvaluateConditionalExpr(cExpr, ccVars);
                    }
                }
                lines[i] = string.Empty;
                continue;
            }

            if (trimmed.StartsWith("#If ", StringComparison.OrdinalIgnoreCase))
            {
                string cond = trimmed["#If ".Length..];
                int thenIdx = cond.LastIndexOf(" Then", StringComparison.OrdinalIgnoreCase);
                if (thenIdx >= 0) cond = cond[..thenIdx];
                bool condTrue = isActive && EvaluateConditionalExpr(cond.Trim(), ccVars).AsBoolean();
                stack.Push((isActive, condTrue, condTrue));
                lines[i] = string.Empty;
                continue;
            }

            if (trimmed.StartsWith("#ElseIf ", StringComparison.OrdinalIgnoreCase) && stack.Count > 0)
            {
                var top = stack.Pop();
                string cond = trimmed["#ElseIf ".Length..];
                int thenIdx = cond.LastIndexOf(" Then", StringComparison.OrdinalIgnoreCase);
                if (thenIdx >= 0) cond = cond[..thenIdx];
                bool take = top.ParentActive && !top.AnyBranchTaken && EvaluateConditionalExpr(cond.Trim(), ccVars).AsBoolean();
                stack.Push((top.ParentActive, take, top.AnyBranchTaken || take));
                lines[i] = string.Empty;
                continue;
            }

            if (trimmed.StartsWith("#Else", StringComparison.OrdinalIgnoreCase) && stack.Count > 0)
            {
                var top = stack.Pop();
                bool take = top.ParentActive && !top.AnyBranchTaken;
                stack.Push((top.ParentActive, take, true));
                lines[i] = string.Empty;
                continue;
            }

            if (trimmed.StartsWith("#End If", StringComparison.OrdinalIgnoreCase) ||
                trimmed.Equals("#EndIf", StringComparison.OrdinalIgnoreCase))
            {
                if (stack.Count > 0) stack.Pop();
                lines[i] = string.Empty;
                continue;
            }

            if (!isActive)
            {
                lines[i] = string.Empty;
            }
        }

        return string.Join('\n', lines);
    }

    private static VbValue EvaluateConditionalExpr(string expr, Dictionary<string, VbValue> ccVars)
    {
        var tempCtx = new VbExecutionContext();
        foreach (var kvp in ccVars)
        {
            tempCtx.ModuleVariables[kvp.Key] = kvp.Value;
        }
        return VbExpressionEvaluator.Evaluate(expr, tempCtx);
    }

    private void ParseDeclarationsSection(string[] allLines, HashSet<int> procedureLines, string? containerName)
    {
        // Colapsar líneas de declaración con continuación '_'
        var declLines = new List<string>();
        for (int l = 0; l < allLines.Length; l++)
        {
            if (procedureLines.Contains(l)) continue;
            string current = allLines[l];
            while (EndsWithLineContinuation(current) && l + 1 < allLines.Length && !procedureLines.Contains(l + 1))
            {
                int underscoreIdx = current.LastIndexOf('_');
                current = current[..underscoreIdx].TrimEnd() + " " + allLines[l + 1].TrimStart();
                l++;
            }
            declLines.Add(current);
        }

        var pendingVarLines = new List<string>();
        bool inEnum = false;
        int nextEnumValue = 0;
        bool inType = false;
        string currentTypeName = string.Empty;
        var currentTypeFields = new List<(string FieldName, string TypeName, int ArrayCount)>();

        // Pasada 1: Types, Enums, Consts y Declares
        foreach (var rawLine in declLines)
        {
            string line = rawLine.Trim();
            if (string.IsNullOrWhiteSpace(line) || line.StartsWith('\'') || line.StartsWith("Rem ", StringComparison.OrdinalIgnoreCase))
                continue;

            if (line.StartsWith("Attribute ", StringComparison.OrdinalIgnoreCase) ||
                line.StartsWith("Option ", StringComparison.OrdinalIgnoreCase))
                continue;

            var typeOpenMatch = Regex.Match(line, @"^(?:(?:Public|Private)\s+)?Type\s+([a-zA-Z0-9_]+)", RegexOptions.IgnoreCase);
            if (typeOpenMatch.Success)
            {
                inType = true;
                currentTypeName = typeOpenMatch.Groups[1].Value.Trim();
                currentTypeFields = [];
                continue;
            }
            if (inType)
            {
                if (Regex.IsMatch(line, @"^End\s+Type\b", RegexOptions.IgnoreCase))
                {
                    _context.NativeDeclares.UdtRegistry.RegisterType(currentTypeName, currentTypeFields);
                    inType = false;
                    continue;
                }

                string cleanField = StripComment(line).Trim();
                var fm = Regex.Match(cleanField, @"^([a-zA-Z0-9_]+)(?:\(([^)]*)\))?\s+As\s+([a-zA-Z0-9_]+)", RegexOptions.IgnoreCase);
                if (fm.Success)
                {
                    string fName = fm.Groups[1].Value.Trim();
                    string fType = fm.Groups[3].Value.Trim();
                    int count = 1;
                    if (fm.Groups[2].Success && !string.IsNullOrWhiteSpace(fm.Groups[2].Value))
                    {
                        string bStr = fm.Groups[2].Value.Trim();
                        int toIdx = bStr.IndexOf(" To ", StringComparison.OrdinalIgnoreCase);
                        if (toIdx > 0)
                        {
                            int lb = VbExpressionEvaluator.Evaluate(bStr[..toIdx].Trim(), _context).AsLong();
                            int ub = VbExpressionEvaluator.Evaluate(bStr[(toIdx + 4)..].Trim(), _context).AsLong();
                            count = Math.Max(1, ub - lb + 1);
                        }
                        else
                        {
                            int ub = VbExpressionEvaluator.Evaluate(bStr, _context).AsLong();
                            count = Math.Max(1, ub + 1);
                        }
                    }
                    currentTypeFields.Add((fName, fType, count));
                }
                continue;
            }

            var enumOpenMatch = Regex.Match(line, @"^(?:(?:Public|Private)\s+)?Enum\s+([a-zA-Z0-9_]+)", RegexOptions.IgnoreCase);
            if (enumOpenMatch.Success)
            {
                inEnum = true;
                nextEnumValue = 0;
                string enumTypeName = enumOpenMatch.Groups[1].Value.Trim();
                _context.ModuleVariables[$"__EnumType_{enumTypeName}"] = VbValue.True;
                continue;
            }
            if (inEnum)
            {
                if (Regex.IsMatch(line, @"^End\s+Enum\b", RegexOptions.IgnoreCase))
                {
                    inEnum = false;
                    continue;
                }
                string enumLine = StripComment(line).Trim();
                if (!string.IsNullOrEmpty(enumLine))
                {
                    int eq = enumLine.IndexOf('=');
                    string memberName;
                    if (eq > 0)
                    {
                        memberName = enumLine[..eq].Trim();
                        string expr = enumLine[(eq + 1)..].Trim();
                        nextEnumValue = VbExpressionEvaluator.Evaluate(expr, _context).AsLong();
                    }
                    else
                    {
                        memberName = enumLine;
                    }

                    // Desenvolver identificadores entre corchetes: `[Windows XP] = 3`
                    if (memberName.Length >= 2 && memberName.StartsWith('[') && memberName.EndsWith(']'))
                    {
                        memberName = memberName[1..^1].Trim();
                    }

                    var enumVal = VbValue.FromLong(nextEnumValue);
                    _context.ModuleVariables[memberName] = enumVal;
                    if (!string.IsNullOrEmpty(containerName))
                    {
                        _context.ModuleVariables[$"{containerName}.{memberName}"] = enumVal;
                    }
                    nextEnumValue++;
                }
                continue;
            }

            // Sentencias Declare Sub / Function
            if (Regex.IsMatch(line, @"^(?:(?:Public|Private)\s+)?Declare\s+", RegexOptions.IgnoreCase))
            {
                _context.NativeDeclares.TryRegisterDeclare(line);
                continue;
            }

            // Constantes a nivel de módulo: [Public|Private] Const NOMBRE = VALOR
            string cleanConstLine = StripComment(line).Trim();
            var constMatch = Regex.Match(
                cleanConstLine,
                @"^(?:(?:Public|Private|Global)\s+)?Const\s+([a-zA-Z0-9_]+)\s*(?:As\s+[a-zA-Z0-9_]+)?\s*=\s*(.+)$",
                RegexOptions.IgnoreCase);

            if (constMatch.Success)
            {
                string constName = constMatch.Groups[1].Value.Trim();
                string constExpr = constMatch.Groups[2].Value.Trim();
                var val = VbExpressionEvaluator.Evaluate(constExpr, _context);

                _context.ModuleVariables[constName] = val;
                if (!string.IsNullOrEmpty(containerName))
                {
                    _context.ModuleVariables[$"{containerName}.{constName}"] = val;
                }
                continue;
            }

            pendingVarLines.Add(cleanConstLine);
        }

        // Pasada 2: Variables a nivel de módulo (ahora que todos los UDTs y Enums están registrados)
        foreach (var line in pendingVarLines)
        {
            var varDeclMatch = Regex.Match(
                line,
                @"^(?:Dim|Private|Public|Global)\s+(?!Sub\b|Function\b|Property\b|Type\b|Enum\b|Declare\b|Event\b|WithEvents\b)(.+)$",
                RegexOptions.IgnoreCase);

            string decls;
            if (varDeclMatch.Success)
            {
                decls = varDeclMatch.Groups[1].Value.Trim();
            }
            else
            {
                var withEventsMatch = Regex.Match(line, @"^(?:Private|Public)\s+WithEvents\s+(.+)$", RegexOptions.IgnoreCase);
                if (!withEventsMatch.Success) continue;
                decls = withEventsMatch.Groups[1].Value.Trim();
            }

            foreach (var d in SplitTopLevelCommas(decls))
            {
                string dTrim = d.Trim();
                if (string.IsNullOrEmpty(dTrim)) continue;

                int asIdx = dTrim.IndexOf(" As ", StringComparison.OrdinalIgnoreCase);
                string rawName = asIdx > 0 ? dTrim[..asIdx].Trim() : dTrim;
                string typeName = asIdx > 0 ? dTrim[(asIdx + 4)..].Trim() : string.Empty;
                if (typeName.StartsWith("New ", StringComparison.OrdinalIgnoreCase))
                {
                    typeName = typeName[4..].Trim();
                }

                string vName = rawName;
                bool isArray = false;
                string? boundsExpr = null;

                int openParen = rawName.IndexOf('(');
                int closeParen = rawName.LastIndexOf(')');
                if (openParen > 0 && closeParen >= openParen)
                {
                    isArray = true;
                    vName = rawName[..openParen].Trim();
                    boundsExpr = rawName[(openParen + 1)..closeParen].Trim();
                }

                if (string.IsNullOrEmpty(vName)) continue;

                // Preservar proxies de controles constituyentes si ya fueron registrados
                if (_context.ModuleVariables.TryGetValue(vName, out var existingProxy) &&
                    existingProxy.RawValue is ILiveControl and not VbDynamicObject)
                {
                    continue;
                }

                VbValue initVal = CreateModuleVariableDefault(vName, typeName, isArray, boundsExpr);
                _context.ModuleVariables[vName] = initVal;
                if (!string.IsNullOrEmpty(containerName))
                {
                    _context.ModuleVariables[$"{containerName}.{vName}"] = initVal;
                }
            }
        }
    }

    private VbValue CreateModuleVariableDefault(string varName, string typeName, bool isArray, string? boundsExpr)
    {
        if (isArray)
        {
            string elemType = string.IsNullOrWhiteSpace(typeName) ? "Variant" : typeName;
            if (string.IsNullOrWhiteSpace(boundsExpr))
            {
                return VbValue.FromObject(new VbArray(elemType));
            }
            int toIdx = boundsExpr.IndexOf(" To ", StringComparison.OrdinalIgnoreCase);
            int lb = 0;
            int ub;
            if (toIdx > 0)
            {
                lb = VbExpressionEvaluator.Evaluate(boundsExpr[..toIdx].Trim(), _context).AsLong();
                ub = VbExpressionEvaluator.Evaluate(boundsExpr[(toIdx + 4)..].Trim(), _context).AsLong();
            }
            else
            {
                ub = VbExpressionEvaluator.Evaluate(boundsExpr, _context).AsLong();
            }
            return VbValue.FromObject(new VbArray(elemType, lb, ub));
        }

        if (string.IsNullOrWhiteSpace(typeName))
            return VbValue.Empty;

        switch (typeName.ToUpperInvariant())
        {
            case "INTEGER":
                return VbValue.FromInteger(0);
            case "LONG" or "BYTE" or "OLE_COLOR" or "ALIGNMENTCONSTANTS":
                return VbValue.FromLong(0);
            case "SINGLE":
                return VbValue.FromSingle(0f);
            case "DOUBLE":
                return VbValue.FromDouble(0.0);
            case "CURRENCY":
                return VbValue.FromCurrency(0m);
            case "STRING":
                return VbValue.FromString(string.Empty);
            case "BOOLEAN":
                return VbValue.False;
            case "DATE":
                return VbValue.FromDate(DateTime.MinValue);
            case "VARIANT":
                return VbValue.Empty;
            case "OBJECT" or "STDFONT" or "STDPICTURE" or "IPICTUREDISP" or "IFONTDISP":
                return VbValue.Nothing;
            default:
                if (_context.NativeDeclares.UdtRegistry.IsKnownUdt(typeName))
                {
                    return VbValue.FromObject(_context.NativeDeclares.UdtRegistry.CreateInstance(varName, typeName));
                }
                if (_context.ModuleVariables.ContainsKey($"__EnumType_{typeName}"))
                {
                    return VbValue.FromLong(0);
                }
                // Clases COM / controles externos se inicializan en Nothing; estructuras desconocidas en DynamicObject
                if (typeName.EndsWith("Constants", StringComparison.OrdinalIgnoreCase))
                {
                    return VbValue.FromLong(0);
                }
                return VbValue.Nothing;
        }
    }

    private const int MaxCallStackDepth = 128;

    public FlowSignal InvokeProcedure(string procedureName, string? containerName = null, params VbValue[] args)
    {
        if (_context.CallStack.Count >= MaxCallStackDepth)
        {
            return FlowSignal.ExitSub;
        }

        string lookupKey = !string.IsNullOrEmpty(containerName)
            ? $"{containerName}.{procedureName}"
            : procedureName;

        if (!_procedures.TryGetValue(lookupKey, out var proc))
        {
            if (!_procedures.TryGetValue(procedureName, out proc))
            {
                return FlowSignal.Normal;
            }
        }

        if (_context.State == ExecutionState.Stopped)
        {
            _context.State = ExecutionState.Running;
        }

        bool isRootInvocation = _context.CallStack.Count == 0;
        _context.PushFrame(proc.Name, proc.ContainerName);

        try
        {
            BindProcedureParametersToFrame(proc, args);
            return _interpreter.ExecuteBlock(proc.BodyLines, proc.SourceFilePath ?? containerName, proc.StartLine + 1);
        }
        finally
        {
            if (_context.CurrentFrame != null)
            {
                for (int i = 0; i < proc.Parameters.Count && i < args.Length; i++)
                {
                    bool isByVal = proc.ParameterMetadata != null && i < proc.ParameterMetadata.Count && proc.ParameterMetadata[i].IsByVal;
                    if (!isByVal && _context.CurrentFrame.LocalVariables.TryGetValue(proc.Parameters[i], out var updatedVal))
                    {
                        args[i] = updatedVal;
                    }
                }
            }
            _context.PopFrame();
            if (isRootInvocation)
            {
                _context.FlushAndReleasePinnedMemory();
            }
        }
    }

    public VbValue EvaluateImmediate(string input)
    {
        string trimmed = input.Trim();
        if (string.IsNullOrWhiteSpace(trimmed)) return VbValue.Empty;

        if (trimmed.StartsWith('?'))
        {
            string expr = trimmed[1..].Trim();
            return VbExpressionEvaluator.Evaluate(expr, _context);
        }

        if (trimmed.StartsWith("Print ", StringComparison.OrdinalIgnoreCase))
        {
            string expr = trimmed[6..].Trim();
            return VbExpressionEvaluator.Evaluate(expr, _context);
        }

        _interpreter.ExecuteSingleStatement(trimmed);
        return VbValue.Empty;
    }

    public void Reset()
    {
        _procedures.Clear();
        _context.NativeDeclares.Clear();
        _context.Clear();
    }

    public bool HasProcedure(string procedureName, string? containerName = null)
    {
        if (!string.IsNullOrEmpty(containerName) && _procedures.ContainsKey($"{containerName}.{procedureName}"))
            return true;
        return _procedures.ContainsKey(procedureName);
    }

    public bool InvokePropertyLet(string propertyName, string? containerName, VbValue value)
    {
        return InvokePropertyLetOrSet(propertyName, containerName, value);
    }

    public bool InvokePropertySet(string propertyName, string? containerName, VbValue value)
    {
        string setName = $"PropertySet_{propertyName}";
        if (HasProcedure(setName, containerName))
        {
            InvokeProcedure(setName, containerName, value);
            return true;
        }
        return InvokePropertyLet(propertyName, containerName, value);
    }

    public bool InvokePropertyLetOrSet(string propertyName, string? containerName, VbValue value)
    {
        // Impedir auto-recursión cuando un Property Let escribe a UserControl.<Prop> o a su propia variable implícita
        foreach (var frame in _context.CallStack)
        {
            if (string.Equals(frame.ProcedureName, propertyName, StringComparison.OrdinalIgnoreCase))
            {
                return false;
            }
        }

        if (value.VarType == VbVarType.Object && HasProcedure($"PropertySet_{propertyName}", containerName))
        {
            InvokeProcedure($"PropertySet_{propertyName}", containerName, value);
            return true;
        }
        string letName = $"PropertyLet_{propertyName}";
        if (HasProcedure(letName, containerName))
        {
            InvokeProcedure(letName, containerName, value);
            return true;
        }
        if (HasProcedure($"PropertySet_{propertyName}", containerName))
        {
            InvokeProcedure($"PropertySet_{propertyName}", containerName, value);
            return true;
        }
        return false;
    }

    public (bool Handled, VbValue Result) InvokePropertyGet(string propertyName, string? containerName = null)
    {
        string getName = $"PropertyGet_{propertyName}";
        if (HasProcedure(getName, containerName))
        {
            return InvokeProcedureWithResult(getName, containerName);
        }
        return (false, VbValue.Empty);
    }

    public (bool Handled, VbValue Result) InvokeBoundProcedureOrDeclare(
        string procedureName,
        string? containerName,
        IList<VbArgumentBinding> bindings)
    {
        // 1. Verificar primero si es un procedimiento VB6 local/módulo (puede sombrear APIs o intrínsecas)
        string? activeContainer = containerName ?? _context.CurrentFrame?.ModuleOrFormName;
        LoadedProcedure? proc = FindProcedureOrGetter(procedureName, activeContainer);

        if (proc != null)
        {
            var rawArgs = new VbValue[bindings.Count];
            for (int i = 0; i < bindings.Count; i++) rawArgs[i] = bindings[i].Value;

            var res = ExecuteLoadedProcedure(proc, activeContainer, rawArgs, bindings);
            return (true, res);
        }

        // 2. Despachar sentencia Declare Sub / Function hacia Win32 / GDI / GDI+ nativo
        if (_context.NativeDeclares.TryInvoke(procedureName, bindings, _context, out var nativeResult))
        {
            return (true, nativeResult);
        }

        return (false, VbValue.Empty);
    }

    public (bool Handled, VbValue Result) InvokeProcedureWithResult(string procedureName, string? containerName = null, params VbValue[] args)
    {
        string? activeContainer = containerName ?? _context.CurrentFrame?.ModuleOrFormName;
        LoadedProcedure? proc = FindProcedureOrGetter(procedureName, activeContainer);

        if (proc == null)
        {
            if (_context.NativeDeclares.HasDeclare(procedureName))
            {
                var bindings = args.Select(a => new VbArgumentBinding { Value = a }).ToList();
                if (_context.NativeDeclares.TryInvoke(procedureName, bindings, _context, out var natRes))
                {
                    for (int i = 0; i < args.Length && i < bindings.Count; i++)
                    {
                        if (bindings[i].WasModified) args[i] = bindings[i].Value;
                    }
                    return (true, natRes);
                }
            }

            if (_context.ImplicitTarget != null)
            {
                var implicitRes = _context.ImplicitTarget.InvokeMethod(procedureName, args);
                if (!implicitRes.IsEmpty)
                {
                    return (true, implicitRes);
                }
            }
            return (false, VbValue.Empty);
        }

        var returnValue = ExecuteLoadedProcedure(proc, activeContainer, args, null);
        return (true, returnValue);
    }

    private LoadedProcedure? FindProcedureOrGetter(string procedureName, string? activeContainer)
    {
        LoadedProcedure? proc = null;
        if (!string.IsNullOrEmpty(activeContainer))
        {
            _procedures.TryGetValue($"{activeContainer}.{procedureName}", out proc);
            if (proc == null)
            {
                _procedures.TryGetValue($"{activeContainer}.PropertyGet_{procedureName}", out proc);
            }
        }

        if (proc == null)
        {
            _procedures.TryGetValue(procedureName, out proc);
            if (proc == null)
            {
                _procedures.TryGetValue($"PropertyGet_{procedureName}", out proc);
            }
        }
        return proc;
    }

    private VbValue ExecuteLoadedProcedure(
        LoadedProcedure proc,
        string? activeContainer,
        VbValue[] args,
        IList<VbArgumentBinding>? bindings)
    {
        if (_context.CallStack.Count >= MaxCallStackDepth)
        {
            return VbValue.Empty;
        }

        if (_context.State == ExecutionState.Stopped)
        {
            _context.State = ExecutionState.Running;
        }

        bool isRootInvocation = _context.CallStack.Count == 0;
        _context.PushFrame(proc.Name, proc.ContainerName);
        VbValue returnValue = VbValue.Empty;

        try
        {
            // Pre-inicializar variable de retorno de Function/Property Get (ej. `OleTranslateColor ..., ConvertFromSystemColor`)
            if (_context.CurrentFrame != null && !string.IsNullOrEmpty(proc.ReturnTypeName))
            {
                _context.CurrentFrame.LocalVariables[proc.Name] =
                    CreateModuleVariableDefault(proc.Name, proc.ReturnTypeName, proc.ReturnTypeName.EndsWith("()", StringComparison.Ordinal), null);
            }

            BindProcedureParametersToFrame(proc, args);

            _interpreter.ExecuteBlock(proc.BodyLines, proc.SourceFilePath ?? activeContainer, proc.StartLine + 1);

            if (_context.CurrentFrame != null &&
                _context.CurrentFrame.LocalVariables.TryGetValue(proc.Name, out var retVal))
            {
                returnValue = retVal;
            }
        }
        finally
        {
            if (_context.CurrentFrame != null)
            {
                for (int i = 0; i < proc.Parameters.Count; i++)
                {
                    bool isByVal = proc.ParameterMetadata != null && i < proc.ParameterMetadata.Count && proc.ParameterMetadata[i].IsByVal;
                    if (isByVal) continue;

                    string paramName = proc.Parameters[i];
                    if (_context.CurrentFrame.LocalVariables.TryGetValue(paramName, out var updatedVal))
                    {
                        if (i < args.Length)
                        {
                            args[i] = updatedVal;
                        }
                        if (bindings != null && i < bindings.Count && !bindings[i].ForceByVal)
                        {
                            bindings[i].Value = updatedVal;
                            bindings[i].WasModified = true;
                        }
                    }
                }
            }
            _context.PopFrame();
            if (isRootInvocation)
            {
                _context.FlushAndReleasePinnedMemory();
            }
        }

        return returnValue;
    }

    private void BindProcedureParametersToFrame(LoadedProcedure proc, VbValue[] args)
    {
        for (int i = 0; i < proc.Parameters.Count; i++)
        {
            string paramName = proc.Parameters[i];
            LoadedParameter? meta = proc.ParameterMetadata != null && i < proc.ParameterMetadata.Count
                ? proc.ParameterMetadata[i]
                : null;

            VbValue val;
            if (i < args.Length && !args[i].IsEmpty)
            {
                val = args[i];
                if (val.RawValue is VbCallSiteByVal explicitByVal)
                {
                    val = explicitByVal.Value;
                }
            }
            else if (meta is { IsOptional: true } && !string.IsNullOrWhiteSpace(meta.DefaultValueExpr))
            {
                val = VbExpressionEvaluator.Evaluate(meta.DefaultValueExpr, _context);
            }
            else if (meta != null)
            {
                val = CreateModuleVariableDefault(paramName, meta.TypeName, meta.IsArray, null);
            }
            else
            {
                val = VbValue.Empty;
            }

            if (_context.CurrentFrame != null)
            {
                _context.CurrentFrame.LocalVariables[paramName] = val;
            }
            else
            {
                _context.SetVariable(paramName, val);
            }
        }
    }

    private static List<string> SplitTopLevelCommas(string text)
    {
        var result = new List<string>();
        bool inQuotes = false;
        int parenDepth = 0;
        int start = 0;

        for (int i = 0; i < text.Length; i++)
        {
            char c = text[i];
            if (c == '"') inQuotes = !inQuotes;
            else if (!inQuotes)
            {
                if (c == '(') parenDepth++;
                else if (c == ')') parenDepth--;
                else if (c == ',' && parenDepth == 0)
                {
                    result.Add(text[start..i]);
                    start = i + 1;
                }
            }
        }

        result.Add(text[start..]);
        return result;
    }

    private static string StripComment(string line)
    {
        bool inQuotes = false;
        for (int i = 0; i < line.Length; i++)
        {
            if (line[i] == '"') inQuotes = !inQuotes;
            else if (line[i] == '\'' && !inQuotes) return line[..i];
        }
        return line;
    }

    private static List<string> CollapseLineContinuations(List<string> rawLines)
    {
        var result = new List<string>(rawLines.Count);
        for (int i = 0; i < rawLines.Count; i++)
        {
            string current = rawLines[i];
            while (EndsWithLineContinuation(current) && i + 1 < rawLines.Count)
            {
                int underscoreIdx = current.LastIndexOf('_');
                current = current[..underscoreIdx].TrimEnd() + " " + rawLines[i + 1].TrimStart();
                i++;
            }
            result.Add(current);
        }
        return result;
    }

    private static bool EndsWithLineContinuation(string line)
    {
        bool inQuotes = false;
        int commentStart = -1;
        for (int i = 0; i < line.Length; i++)
        {
            if (line[i] == '"') inQuotes = !inQuotes;
            else if (line[i] == '\'' && !inQuotes)
            {
                commentStart = i;
                break;
            }
        }
        string codePart = (commentStart >= 0 ? line[..commentStart] : line).TrimEnd();
        return codePart.Length >= 2 && codePart.EndsWith('_') && char.IsWhiteSpace(codePart[^2]);
    }
}
