using System;
using System.Collections.Generic;
using System.Text.RegularExpressions;

namespace ViBa7.ProjectModel.Execution;

public enum FlowSignal
{
    Normal,
    ExitSub,
    ExitFunction,
    ExitFor,
    ExitDo,
    EndExecution
}

/// <summary>
/// Intérprete y ejecutor de sentencias de Visual Basic 6.0 en caliente (Hot-Run).
/// </summary>
public class VbStatementInterpreter
{
    private readonly VbExecutionContext _context;

    public VbStatementInterpreter(VbExecutionContext context)
    {
        _context = context;
    }

    /// <summary>
    /// Ejecuta un bloque completo de líneas de código VB6 (cuerpo de un procedimiento o evento).
    /// </summary>
    public FlowSignal ExecuteBlock(IReadOnlyList<string> lines, string? sourceFile = null, int baseLineNumber = 1)
    {
        if (_context.State == ExecutionState.Stopped)
        {
            _context.State = ExecutionState.Running;
        }
        int index = 0;
        return ExecuteBlockInternal(lines, ref index, sourceFile, baseLineNumber);
    }

    private FlowSignal ExecuteBlockInternal(IReadOnlyList<string> lines, ref int index, string? sourceFile, int baseLineNumber)
    {
        while (index < lines.Count)
        {
            if (_context.State == ExecutionState.Stopped)
            {
                return FlowSignal.EndExecution;
            }

            int currentLine = baseLineNumber + index;
            string rawLine = lines[index].Trim();
            index++;

            // Líneas vacías o comentarios puros
            if (string.IsNullOrWhiteSpace(rawLine) || rawLine.StartsWith('\'') || rawLine.StartsWith("Rem ", StringComparison.OrdinalIgnoreCase))
            {
                continue;
            }

            // Comprobar breakpoints activos o modo paso a paso
            bool hasBp = _context.HasBreakpoint(sourceFile, currentLine);
            bool isStepping = _context.CurrentStepMode == StepMode.StepInto ||
                              (_context.CurrentStepMode == StepMode.StepOver && _context.CallStack.Count <= _context.StepOverFrameDepth);

            if ((hasBp || isStepping) && _context.State != ExecutionState.Stopped)
            {
                if (_context.CurrentFrame != null)
                {
                    _context.CurrentFrame.CurrentLineNumber = currentLine;
                }

                _context.TriggerBreakpoint(sourceFile ?? string.Empty, currentLine);

                if (_context.State == ExecutionState.Stopped)
                {
                    return FlowSignal.ExitSub;
                }
            }

            // Ejecutar sentencia con captura de errores según On Error
            try
            {
                var signal = ExecuteSingleStatement(rawLine, ref index, lines, sourceFile, baseLineNumber);
                if (signal != FlowSignal.Normal)
                {
                    return signal;
                }
            }
            catch (Exception ex)
            {
                var errorMode = _context.CurrentFrame?.ErrorMode ?? _context.GlobalErrorMode;

                int errNum = ex is DivideByZeroException ? 11 : 5;
                _context.Err.Raise(errNum, description: ex.Message);

                if (errorMode == OnErrorHandling.ResumeNext)
                {
                    // Ignora el error y continúa con la siguiente instrucción
                    continue;
                }
                else if (errorMode == OnErrorHandling.GoToLabel && !string.IsNullOrEmpty(_context.CurrentFrame?.ErrorHandlerLabel))
                {
                    string targetLabel = _context.CurrentFrame.ErrorHandlerLabel;
                    int labelIdx = -1;
                    for (int l = 0; l < lines.Count; l++)
                    {
                        string lineTrim = lines[l].Trim();
                        if (lineTrim.Equals(targetLabel + ":", StringComparison.OrdinalIgnoreCase) ||
                            lineTrim.Equals(targetLabel, StringComparison.OrdinalIgnoreCase))
                        {
                            labelIdx = l;
                            break;
                        }
                    }

                    if (labelIdx >= 0)
                    {
                        index = labelIdx + 1;
                        continue;
                    }
                }

                throw;
            }
        }

        return FlowSignal.Normal;
    }

    public FlowSignal ExecuteSingleStatement(string rawLine)
    {
        int dummy = 0;
        return ExecuteSingleStatement(rawLine, ref dummy);
    }

    public FlowSignal ExecuteSingleStatement(
        string rawLine,
        ref int nextLineIndex,
        IReadOnlyList<string>? enclosingLines = null,
        string? sourceFile = null,
        int baseLineNumber = 1)
    {
        string line = rawLine.Trim();
        if (line.StartsWith("Attribute ", StringComparison.OrdinalIgnoreCase))
        {
            return FlowSignal.Normal;
        }

        // Eliminar comentarios al final de la línea si no están dentro de comillas
        line = StripTrailingComment(line);
        if (string.IsNullOrWhiteSpace(line)) return FlowSignal.Normal;

        // Separar múltiples instrucciones separadas por dos puntos ':'
        var statements = SplitStatements(line);
        if (statements.Count > 1)
        {
            foreach (var st in statements)
            {
                var sig = ExecuteSingleStatement(st, ref nextLineIndex, enclosingLines, sourceFile, baseLineNumber);
                if (sig != FlowSignal.Normal) return sig;
            }
            return FlowSignal.Normal;
        }

        // 1. Manejo de Errores: On Error ...
        if (line.StartsWith("On Error ", StringComparison.OrdinalIgnoreCase))
        {
            ExecuteOnError(line);
            return FlowSignal.Normal;
        }

        // 2. Sentencias Exit ...
        if (line.Equals("Exit Sub", StringComparison.OrdinalIgnoreCase)) return FlowSignal.ExitSub;
        if (line.Equals("Exit Function", StringComparison.OrdinalIgnoreCase)) return FlowSignal.ExitFunction;
        if (line.Equals("Exit Property", StringComparison.OrdinalIgnoreCase)) return FlowSignal.ExitFunction;
        if (line.Equals("Exit For", StringComparison.OrdinalIgnoreCase)) return FlowSignal.ExitFor;
        if (line.Equals("Exit Do", StringComparison.OrdinalIgnoreCase)) return FlowSignal.ExitDo;

        // 3. Sentencia End
        if (line.Equals("End", StringComparison.OrdinalIgnoreCase))
        {
            _context.State = ExecutionState.Stopped;
            return FlowSignal.EndExecution;
        }

        // 3b. Sentencia Stop (pausa la ejecución como un breakpoint en VB6)
        if (line.Equals("Stop", StringComparison.OrdinalIgnoreCase))
        {
            int stopLine = baseLineNumber + nextLineIndex;
            _context.TriggerBreakpoint(sourceFile ?? string.Empty, stopLine);
            if (_context.State == ExecutionState.Stopped)
            {
                return FlowSignal.EndExecution;
            }
            return FlowSignal.Normal;
        }

        // 4. Debug.Print
        if (line.StartsWith("Debug.Print", StringComparison.OrdinalIgnoreCase))
        {
            string printExpr = line["Debug.Print".Length..].Trim();
            ExecuteDebugPrint(printExpr);
            return FlowSignal.Normal;
        }

        // 5. Beep
        if (line.Equals("Beep", StringComparison.OrdinalIgnoreCase))
        {
            try { Console.Beep(); } catch { }
            return FlowSignal.Normal;
        }

        // 6. Declaraciones Dim / Static / ReDim
        if (line.StartsWith("Dim ", StringComparison.OrdinalIgnoreCase) || line.StartsWith("Static ", StringComparison.OrdinalIgnoreCase))
        {
            ExecuteDim(line);
            return FlowSignal.Normal;
        }

        if (line.StartsWith("ReDim ", StringComparison.OrdinalIgnoreCase))
        {
            ExecuteReDim(line);
            return FlowSignal.Normal;
        }

        if (line.StartsWith("Const ", StringComparison.OrdinalIgnoreCase))
        {
            ExecuteConst(line);
            return FlowSignal.Normal;
        }

        if (line.StartsWith("With ", StringComparison.OrdinalIgnoreCase) && enclosingLines != null)
        {
            return ExecuteWithBlock(line, enclosingLines, ref nextLineIndex, sourceFile, baseLineNumber);
        }

        // 7. Bucle For ... Next
        if (line.StartsWith("For ", StringComparison.OrdinalIgnoreCase) && enclosingLines != null)
        {
            return ExecuteForLoop(line, enclosingLines, ref nextLineIndex, sourceFile, baseLineNumber);
        }

        // 8. Bucle Do ... Loop
        if (line.StartsWith("Do", StringComparison.OrdinalIgnoreCase) && enclosingLines != null)
        {
            return ExecuteDoLoop(line, enclosingLines, ref nextLineIndex, sourceFile, baseLineNumber);
        }

        // 9. Bucle While ... Wend
        if (line.StartsWith("While ", StringComparison.OrdinalIgnoreCase) && enclosingLines != null)
        {
            return ExecuteWhileLoop(line, enclosingLines, ref nextLineIndex, sourceFile, baseLineNumber);
        }

        // 10. Condicional If ... Then
        if (line.StartsWith("If ", StringComparison.OrdinalIgnoreCase))
        {
            return ExecuteIf(line, enclosingLines, ref nextLineIndex, sourceFile, baseLineNumber);
        }

        // 11. Estructura Select Case ... End Select
        if (line.StartsWith("Select Case", StringComparison.OrdinalIgnoreCase) && enclosingLines != null)
        {
            return ExecuteSelectCase(line, enclosingLines, ref nextLineIndex, sourceFile, baseLineNumber);
        }

        // 12. Invocación Call ...
        if (line.StartsWith("Call ", StringComparison.OrdinalIgnoreCase))
        {
            string callExpr = line[5..].Trim();
            ExecuteSubInvocation(callExpr);
            return FlowSignal.Normal;
        }

        // 12. Asignación: [Let] Var/Prop = Expr o Set Obj = Expr
        if (line.StartsWith("Set ", StringComparison.OrdinalIgnoreCase))
        {
            ExecuteAssignment(line[4..].Trim());
            return FlowSignal.Normal;
        }

        if (line.StartsWith("Let ", StringComparison.OrdinalIgnoreCase))
        {
            line = line[4..].Trim();
        }

        int eqIndex = FindAssignmentEqualSign(line);
        if (eqIndex > 0)
        {
            ExecuteAssignment(line);
            return FlowSignal.Normal;
        }

        // 13. RaiseEvent
        if (line.StartsWith("RaiseEvent ", StringComparison.OrdinalIgnoreCase))
        {
            ExecuteRaiseEvent(line["RaiseEvent ".Length..].Trim());
            return FlowSignal.Normal;
        }

        // 14. DoEvents
        if (line.Equals("DoEvents", StringComparison.OrdinalIgnoreCase))
        {
            _context.DoEvents();
            return FlowSignal.Normal;
        }

        // 15. Invocación directa de método o subrutina sin Call: ej. `MsgBox "Hola"` o `MiSub 1, 2`
        if (TryExecuteGraphicsStatement(line))
        {
            return FlowSignal.Normal;
        }

        ExecuteSubInvocation(line);

        return FlowSignal.Normal;
    }

    #region Ejecución de Sentencias Específicas

    private void ExecuteRaiseEvent(string rest)
    {
        if (string.IsNullOrWhiteSpace(rest)) return;

        string eventName;
        string rawArgs = string.Empty;

        int openParen = rest.IndexOf('(');
        int firstSpace = rest.IndexOf(' ');

        if (openParen > 0 && (firstSpace < 0 || openParen < firstSpace))
        {
            eventName = rest[..openParen].Trim();
            int closeParen = rest.LastIndexOf(')');
            if (closeParen > openParen)
            {
                rawArgs = rest[(openParen + 1)..closeParen].Trim();
            }
        }
        else if (firstSpace > 0)
        {
            eventName = rest[..firstSpace].Trim();
            rawArgs = rest[(firstSpace + 1)..].Trim();
        }
        else
        {
            eventName = rest.Trim();
        }

        var argValues = new List<VbValue>();
        if (!string.IsNullOrWhiteSpace(rawArgs))
        {
            var parts = SplitCommaArguments(rawArgs);
            foreach (var p in parts)
            {
                if (string.IsNullOrWhiteSpace(p))
                {
                    argValues.Add(VbValue.Empty);
                }
                else
                {
                    argValues.Add(VbExpressionEvaluator.Evaluate(p, _context));
                }
            }
        }

        _context.RaiseEvent(eventName, argValues.ToArray());
    }

    private void ExecuteDebugPrint(string expr)
    {
        if (string.IsNullOrWhiteSpace(expr))
        {
            _context.WriteDebugPrint(string.Empty);
            return;
        }

        var parts = SplitPrintArguments(expr);
        var sb = new System.Text.StringBuilder();

        foreach (var p in parts)
        {
            var val = VbExpressionEvaluator.Evaluate(p, _context);
            sb.Append(val.AsString());
            sb.Append(' ');
        }

        _context.WriteDebugPrint(sb.ToString().TrimEnd());
    }

    private void ExecuteOnError(string line)
    {
        string sub = line["On Error ".Length..].Trim();
        if (sub.Equals("Resume Next", StringComparison.OrdinalIgnoreCase))
        {
            if (_context.CurrentFrame != null)
            {
                _context.CurrentFrame.ErrorMode = OnErrorHandling.ResumeNext;
            }
            _context.GlobalErrorMode = OnErrorHandling.ResumeNext;
        }
        else if (sub.Equals("GoTo 0", StringComparison.OrdinalIgnoreCase))
        {
            if (_context.CurrentFrame != null)
            {
                _context.CurrentFrame.ErrorMode = OnErrorHandling.Standard;
                _context.CurrentFrame.ErrorHandlerLabel = null;
            }
            _context.GlobalErrorMode = OnErrorHandling.Standard;
        }
        else if (sub.StartsWith("GoTo ", StringComparison.OrdinalIgnoreCase))
        {
            string label = sub[5..].Trim();
            if (_context.CurrentFrame != null)
            {
                _context.CurrentFrame.ErrorMode = OnErrorHandling.GoToLabel;
                _context.CurrentFrame.ErrorHandlerLabel = label;
            }
        }
    }

    private void ExecuteDim(string line)
    {
        bool isStatic = line.StartsWith("Static ", StringComparison.OrdinalIgnoreCase);
        int spaceIdx = line.IndexOf(' ');
        string decls = line[(spaceIdx + 1)..].Trim();

        foreach (var decl in SplitCommaArguments(decls))
        {
            string d = decl.Trim();
            if (string.IsNullOrEmpty(d)) continue;

            int asIdx = d.IndexOf(" As ", StringComparison.OrdinalIgnoreCase);
            string rawNamePart = asIdx > 0 ? d[..asIdx].Trim() : d;
            string typeName = asIdx > 0 ? d[(asIdx + 4)..].Trim() : string.Empty;
            if (typeName.StartsWith("New ", StringComparison.OrdinalIgnoreCase))
            {
                typeName = typeName[4..].Trim();
            }

            string varName = rawNamePart;
            bool isArrayDecl = false;
            string? boundsExpr = null;

            int openParen = rawNamePart.IndexOf('(');
            int closeParen = rawNamePart.LastIndexOf(')');
            if (openParen > 0 && closeParen >= openParen)
            {
                isArrayDecl = true;
                varName = rawNamePart[..openParen].Trim();
                boundsExpr = rawNamePart[(openParen + 1)..closeParen].Trim();
            }

            VbValue initialVal = CreateInitialVariableValue(varName, typeName, isArrayDecl, boundsExpr);

            if (isStatic && _context.CurrentFrame != null)
            {
                string staticKey = VbExecutionContext.GetStaticVarKey(_context.CurrentFrame.ProcedureName, varName);
                if (!_context.StaticVariables.ContainsKey(staticKey))
                {
                    _context.StaticVariables[staticKey] = initialVal;
                }
            }
            else if (_context.CurrentFrame != null)
            {
                _context.CurrentFrame.LocalVariables[varName] = initialVal;
            }
            else
            {
                _context.SetVariable(varName, initialVal);
            }
        }
    }

    private void ExecuteReDim(string line)
    {
        string rest = line["ReDim ".Length..].Trim();
        bool preserve = false;
        if (rest.StartsWith("Preserve ", StringComparison.OrdinalIgnoreCase))
        {
            preserve = true;
            rest = rest["Preserve ".Length..].Trim();
        }

        foreach (var clause in SplitCommaArguments(rest))
        {
            string c = clause.Trim();
            if (string.IsNullOrEmpty(c)) continue;

            int asIdx = c.IndexOf(" As ", StringComparison.OrdinalIgnoreCase);
            string targetPart = asIdx > 0 ? c[..asIdx].Trim() : c;
            string explicitType = asIdx > 0 ? c[(asIdx + 4)..].Trim() : string.Empty;

            int openParen = targetPart.IndexOf('(');
            int closeParen = targetPart.LastIndexOf(')');
            if (openParen <= 0 || closeParen <= openParen) continue;

            string varName = targetPart[..openParen].Trim();
            string boundsStr = targetPart[(openParen + 1)..closeParen].Trim();

            var (lb, ub) = ParseArrayBounds(boundsStr);
            var existing = _context.GetVariable(varName);

            if (existing.RawValue is VbArray existingArr)
            {
                string elemType = existingArr.ElementTypeName;
                existingArr.Resize(lb, ub, preserve, () => CreateDefaultForType(elemType, elemType));
            }
            else
            {
                string elemType = !string.IsNullOrEmpty(explicitType) ? explicitType : "Variant";
                var newArr = new VbArray(elemType, lb, ub, () => CreateDefaultForType(elemType, elemType));
                _context.SetVariable(varName, VbValue.FromObject(newArr));
            }
        }
    }

    private (int LBound, int UBound) ParseArrayBounds(string boundsStr)
    {
        // Si es multidimensional (a, b), tomamos la primera dimensión o el producto total de elementos
        var dims = SplitCommaArguments(boundsStr);
        if (dims.Count == 0 || string.IsNullOrWhiteSpace(dims[0]))
            return (0, -1);

        string firstDim = dims[0].Trim();
        int toIdx = IndexOfKeyword(firstDim, "To");
        if (toIdx > 0)
        {
            int lb = VbExpressionEvaluator.Evaluate(firstDim[..toIdx].Trim(), _context).AsLong();
            int ub = VbExpressionEvaluator.Evaluate(firstDim[(toIdx + 2)..].Trim(), _context).AsLong();
            return (lb, ub);
        }

        int upper = VbExpressionEvaluator.Evaluate(firstDim, _context).AsLong();
        return (0, upper);
    }

    private VbValue CreateInitialVariableValue(string varName, string typeName, bool isArray, string? boundsExpr)
    {
        if (isArray)
        {
            string elemType = string.IsNullOrWhiteSpace(typeName) ? "Variant" : typeName;
            if (string.IsNullOrWhiteSpace(boundsExpr))
            {
                return VbValue.FromObject(new VbArray(elemType));
            }
            var (lb, ub) = ParseArrayBounds(boundsExpr);
            return VbValue.FromObject(new VbArray(elemType, lb, ub, () => CreateDefaultForType(elemType, elemType)));
        }

        return CreateDefaultForType(varName, typeName);
    }

    private VbValue CreateDefaultForType(string varName, string typeName)
    {
        if (string.IsNullOrWhiteSpace(typeName))
            return VbValue.Empty;

        switch (typeName.ToUpperInvariant())
        {
            case "INTEGER":
                return VbValue.FromInteger(0);
            case "LONG" or "BYTE" or "OLE_COLOR":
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
                // Si el nombre coincide con una constante Enum conocida en el módulo, es un entero Enum (0), no UDT
                if (_context.ModuleVariables.ContainsKey($"__EnumType_{typeName}"))
                {
                    return VbValue.FromLong(0);
                }
                return VbValue.FromObject(new VbDynamicObject(varName, typeName));
        }
    }

    private void ExecuteConst(string line)
    {
        string rest = line["Const ".Length..].Trim();
        foreach (var part in SplitCommaArguments(rest))
        {
            var m = Regex.Match(part, @"^([a-zA-Z0-9_]+)\s*(?:As\s+[a-zA-Z0-9_]+)?\s*=\s*(.+)$", RegexOptions.IgnoreCase);
            if (m.Success)
            {
                string cName = m.Groups[1].Value.Trim();
                var cVal = VbExpressionEvaluator.Evaluate(m.Groups[2].Value.Trim(), _context);
                _context.SetVariable(cName, cVal);
            }
        }
    }

    private FlowSignal ExecuteWithBlock(
        string line,
        IReadOnlyList<string> lines,
        ref int nextLineIndex,
        string? sourceFile,
        int baseLineNumber)
    {
        string targetExpr = line["With ".Length..].Trim();
        var targetVal = VbExpressionEvaluator.Evaluate(targetExpr, _context);
        if (targetVal.IsEmpty && Regex.IsMatch(targetExpr, @"^[a-zA-Z_][a-zA-Z0-9_]*$"))
        {
            targetVal = VbValue.FromObject(new VbDynamicObject(targetExpr));
            _context.SetVariable(targetExpr, targetVal);
        }

        int bodyStartIndex = nextLineIndex;
        var body = new List<string>();
        int depth = 1;

        while (nextLineIndex < lines.Count)
        {
            string curLine = lines[nextLineIndex++];
            string upper = StripTrailingComment(curLine.Trim()).ToUpperInvariant();
            if (upper.StartsWith("WITH ")) depth++;
            else if (upper.StartsWith("END WITH") || upper == "ENDWITH")
            {
                depth--;
                if (depth == 0) break;
            }
            body.Add(curLine);
        }

        _context.WithStack.Push(targetVal);
        try
        {
            int bIdx = 0;
            return ExecuteBlockInternal(body, ref bIdx, sourceFile, baseLineNumber + bodyStartIndex);
        }
        finally
        {
            if (_context.WithStack.Count > 0)
            {
                _context.WithStack.Pop();
            }
        }
    }

    private void ExecuteAssignment(string line)
    {
        int eqIndex = FindAssignmentEqualSign(line);
        if (eqIndex <= 0) return;

        string target = line[..eqIndex].Trim();
        string expr = line[(eqIndex + 1)..].Trim();

        var value = VbExpressionEvaluator.Evaluate(expr, _context);

        // Si es asignación a propiedad de control u objeto encadenado:
        // ej. `Text1.Text = "Hola"`, `MSFlexGrid1.TextMatrix(r, c) = "X"`, `ListView1.ListItems(1).SubItems(1) = "Y"`
        int dot = FindLastTopLevelDot(target);
        if (dot == 0 && _context.WithStack.Count > 0 && _context.WithStack.Peek().RawValue is ILiveControl withTargetCtrl)
        {
            string propName = target[1..].Trim();
            int openParen = propName.IndexOf('(');
            int closeParen = propName.LastIndexOf(')');
            if (openParen > 0 && closeParen > openParen && closeParen == propName.Length - 1)
            {
                string basePropName = propName[..openParen].Trim();
                string insideArgs = propName[(openParen + 1)..closeParen].Trim();
                var indexArgs = new List<VbValue>();
                if (!string.IsNullOrWhiteSpace(insideArgs))
                {
                    foreach (var argExpr in SplitCommaArguments(insideArgs))
                    {
                        indexArgs.Add(VbExpressionEvaluator.Evaluate(argExpr, _context));
                    }
                }
                withTargetCtrl.SetIndexedProperty(basePropName, indexArgs.ToArray(), value);
                return;
            }
            if (ReferenceEquals(withTargetCtrl, _context.ImplicitTarget) &&
                _context.PropertyLetInvoker != null &&
                _context.PropertyLetInvoker(propName, value))
            {
                return;
            }
            withTargetCtrl.SetProperty(propName, value);
            return;
        }
        if (dot > 0)
        {
            string objName = target[..dot].Trim();
            string propName = target[(dot + 1)..].Trim();

            var obj = (objName.Contains('(') || objName.Contains('.'))
                ? VbExpressionEvaluator.Evaluate(objName, _context)
                : _context.GetVariable(objName);

            if (obj.IsEmpty && Regex.IsMatch(objName, @"^[a-zA-Z_][a-zA-Z0-9_]*$"))
            {
                var dynObj = new VbDynamicObject(objName);
                obj = VbValue.FromObject(dynObj);
                _context.SetVariable(objName, obj);
            }

            if (obj.RawValue is ILiveControl ctrl)
            {
                int openParen = propName.IndexOf('(');
                int closeParen = propName.LastIndexOf(')');
                if (openParen > 0 && closeParen >= openParen && closeParen == propName.Length - 1)
                {
                    string basePropName = propName[..openParen].Trim();
                    string insideArgs = propName[(openParen + 1)..closeParen].Trim();
                    if (string.IsNullOrWhiteSpace(insideArgs))
                    {
                        // Sintaxis del asistente VB6: `UserControl.Enabled() = New_Enabled`
                        propName = basePropName;
                    }
                    else
                    {
                        var indexArgs = new List<VbValue>();
                        foreach (var argExpr in SplitCommaArguments(insideArgs))
                        {
                            indexArgs.Add(VbExpressionEvaluator.Evaluate(argExpr, _context));
                        }

                        ctrl.SetIndexedProperty(basePropName, indexArgs.ToArray(), value);
                        return;
                    }
                }

                // `UserControl.Prop = val` accede siempre a la superficie base UserControl, nunca re-entra Property Let Prop
                if (!objName.Equals("UserControl", StringComparison.OrdinalIgnoreCase) &&
                    ReferenceEquals(ctrl, _context.ImplicitTarget) &&
                    !string.Equals(_context.CurrentFrame?.ProcedureName, propName, StringComparison.OrdinalIgnoreCase) &&
                    _context.PropertyLetInvoker != null &&
                    _context.PropertyLetInvoker(propName, value))
                {
                    return;
                }
                ctrl.SetProperty(propName, value);
                return;
            }
            if (obj.RawValue is VbErrObject err)
            {
                if (propName.Equals("Number", StringComparison.OrdinalIgnoreCase)) err.Number = value.AsLong();
                else if (propName.Equals("Description", StringComparison.OrdinalIgnoreCase)) err.Description = value.AsString();
                else if (propName.Equals("Source", StringComparison.OrdinalIgnoreCase)) err.Source = value.AsString();
                return;
            }
        }

        // Asignación a arreglo indexado `arr(idx) = val` o arreglo completo `bColors() = val`
        int targetOpenParen = target.IndexOf('(');
        int targetCloseParen = target.LastIndexOf(')');
        if (dot < 0 && targetOpenParen > 0 && targetCloseParen >= targetOpenParen && targetCloseParen == target.Length - 1)
        {
            string arrName = target[..targetOpenParen].Trim();
            string inside = target[(targetOpenParen + 1)..targetCloseParen].Trim();

            if (string.IsNullOrEmpty(inside))
            {
                // `bColors() = ...`
                if (value.RawValue is byte[] rawBytes)
                {
                    _context.SetVariable(arrName, VbValue.FromObject(VbArray.FromByteArray(rawBytes)));
                    return;
                }
                if (value.RawValue is VbArray rhsArr)
                {
                    _context.SetVariable(arrName, VbValue.FromObject(rhsArr.Clone()));
                    return;
                }
                _context.SetVariable(arrName, VbValue.FromObject(new VbArray("Byte")));
                return;
            }

            var existingContainer = _context.GetVariable(arrName);
            if (existingContainer.RawValue is VbArray targetVbArr)
            {
                int idx = VbExpressionEvaluator.Evaluate(inside, _context).AsLong();
                targetVbArr.SetElement(idx, value);
                return;
            }
            if (existingContainer.RawValue is ILiveControl indexedCtrl)
            {
                var idxArgs = new List<VbValue>();
                foreach (var aExpr in SplitCommaArguments(inside))
                {
                    idxArgs.Add(VbExpressionEvaluator.Evaluate(aExpr, _context));
                }
                indexedCtrl.SetIndexedProperty(string.Empty, idxArgs.ToArray(), value);
                return;
            }
        }

        if (value.RawValue is byte[] directBytes &&
            _context.GetVariable(target).RawValue is VbArray)
        {
            _context.SetVariable(target, VbValue.FromObject(VbArray.FromByteArray(directBytes)));
            return;
        }

        if (value.RawValue is VbArray assignedArr &&
            !string.Equals(_context.CurrentFrame?.ProcedureName, target, StringComparison.OrdinalIgnoreCase))
        {
            _context.SetVariable(target, VbValue.FromObject(assignedArr.Clone()));
            return;
        }

        // Asignación a propiedad implícita de UserControl/Form o variable local/global
        bool isExistingVar =
            (_context.CurrentFrame != null && _context.CurrentFrame.LocalVariables.ContainsKey(target)) ||
            _context.ModuleVariables.ContainsKey(target) ||
            (_context.CurrentFrame != null && _context.StaticVariables.ContainsKey(VbExecutionContext.GetStaticVarKey(_context.CurrentFrame.ProcedureName, target))) ||
            string.Equals(_context.CurrentFrame?.ProcedureName, target, StringComparison.OrdinalIgnoreCase);

        if (!isExistingVar)
        {
            if (_context.PropertyLetInvoker != null && _context.PropertyLetInvoker(target, value))
            {
                return;
            }
            if (_context.ImplicitTarget != null &&
                _context.ImplicitTarget.InvokeMethod("__HasSurfaceProperty", [VbValue.FromString(target)]).AsBoolean())
            {
                _context.ImplicitTarget.SetProperty(target, value);
                return;
            }
        }

        _context.SetVariable(target, value);
    }

    private void ExecuteSubInvocation(string line)
    {
        string subName;
        string argsStr;

        int topSpace = FindFirstTopLevelSpace(line);
        if (topSpace > 0)
        {
            subName = line[..topSpace].Trim();
            argsStr = line[(topSpace + 1)..].Trim();
        }
        else if (line.EndsWith(')') && TrySplitTrailingParenthesizedCall(line, out string? parsedSub, out string? parsedArgs))
        {
            subName = parsedSub!;
            argsStr = parsedArgs!;
        }
        else
        {
            subName = line;
            argsStr = string.Empty;
        }

        argsStr = StripOutermostParentheses(argsStr);

        var args = new List<VbValue>();
        var bindings = new List<VbArgumentBinding>();
        if (!string.IsNullOrWhiteSpace(argsStr))
        {
            foreach (var a in SplitCommaArguments(argsStr))
            {
                var binding = VbExpressionEvaluator.EvaluateArgumentBinding(a, _context);
                bindings.Add(binding);
                args.Add(binding.Value);
            }
        }

        // Comprobar funciones intrínsecas como MsgBox
        if (subName.Equals("MsgBox", StringComparison.OrdinalIgnoreCase) && args.Count > 0)
        {
            string prompt = args[0].AsString();
            int buttons = args.Count > 1 ? (int)args[1].AsLong() : 0;
            string title = args.Count > 2 ? args[2].AsString() : string.Empty;

            if (_context.MsgBoxHandler != null)
            {
                _context.MsgBoxHandler(prompt, buttons, title);
            }
            else
            {
                _context.WriteDebugPrint($"[MsgBox]: {prompt}");
            }
            return;
        }

        // Si es método de objeto/control o colección encadenada:
        // ej. `Command1.SetFocus`, `TreeView1.Nodes.Add , , "k", "Texto"`, `ListView1.ListItems(1).EnsureVisible`
        int dot = FindLastTopLevelDot(subName);
        if (dot == 0 && _context.WithStack.Count > 0 && _context.WithStack.Peek().RawValue is ILiveControl withSubCtrl)
        {
            string methodName = subName[1..].Trim();
            withSubCtrl.InvokeMethod(methodName, args.ToArray());
            return;
        }
        if (dot > 0)
        {
            string objName = subName[..dot].Trim();
            string methodName = subName[(dot + 1)..].Trim();

            var obj = (objName.Contains('(') || objName.Contains('.'))
                ? VbExpressionEvaluator.Evaluate(objName, _context)
                : _context.GetVariable(objName);

            if (obj.IsEmpty && Regex.IsMatch(objName, @"^[a-zA-Z_][a-zA-Z0-9_]*$"))
            {
                var dynObj = new VbDynamicObject(objName);
                obj = VbValue.FromObject(dynObj);
                _context.SetVariable(objName, obj);
            }

            if (obj.RawValue is ILiveControl ctrl)
            {
                ctrl.InvokeMethod(methodName, args.ToArray());
                return;
            }
        }

        // Primero probar Declare nativo o procedimiento VB6 definido en el módulo (con soporte ByRef)
        if (_context.BoundProcedureInvoker != null)
        {
            var (handled, _) = _context.BoundProcedureInvoker(subName, bindings);
            if (handled)
            {
                VbExpressionEvaluator.CommitArgumentBindings(bindings, _context);
                return;
            }
        }

        // Probar si existe en el runtime intrínseco
        if (VbRuntimeFunctions.TryInvoke(subName, args.ToArray(), out _))
        {
            return;
        }

        if (_context.ProcedureInvoker != null)
        {
            var argsArr = args.ToArray();
            var (handled, _) = _context.ProcedureInvoker(subName, argsArr);
            if (handled)
            {
                for (int i = 0; i < argsArr.Length && i < bindings.Count; i++)
                {
                    if (!string.IsNullOrEmpty(bindings[i].VariableName) && !bindings[i].ForceByVal)
                    {
                        _context.SetVariable(bindings[i].VariableName!, argsArr[i]);
                    }
                }
                return;
            }
        }

        if (_context.ImplicitTarget != null)
        {
            _context.ImplicitTarget.InvokeMethod(subName, args.ToArray());
        }
    }

    private bool TryExecuteGraphicsStatement(string line)
    {
        string work = line.Trim();
        ILiveControl? target = _context.ImplicitTarget;

        // Comprobar si tiene prefijo de objeto (ej. UserControl.Line, Me.Circle, pic.PSet, .Line)
        var prefixMatch = Regex.Match(work, @"^(?:([a-zA-Z_][a-zA-Z0-9_]*)\.|(\.))\s*(Line|Circle|PSet|Print|Cls)\b(.*)$", RegexOptions.IgnoreCase);
        if (prefixMatch.Success)
        {
            if (prefixMatch.Groups[2].Success)
            {
                target = _context.WithStack.Count > 0 ? _context.WithStack.Peek().RawValue as ILiveControl : target;
            }
            else
            {
                string objName = prefixMatch.Groups[1].Value;
                target = _context.GetVariable(objName).RawValue as ILiveControl ?? target;
            }
            work = prefixMatch.Groups[3].Value + prefixMatch.Groups[4].Value;
        }

        if (target == null) return false;

        if (work.Equals("Cls", StringComparison.OrdinalIgnoreCase))
        {
            target.InvokeMethod("Cls", Array.Empty<VbValue>());
            return true;
        }

        // Line [Step](x1, y1)-[Step](x2, y2)[, [color][, [B|BF]]] o Line -(x2, y2)[, color]
        var lineMatch = Regex.Match(
            work,
            @"^Line\s*(?:(?:Step\s*)?\(([^,]+),([^)]+)\)\s*)?-\s*(?:Step\s*)?\(([^,]+),([^)]+)\)\s*(?:,\s*(.*))?$",
            RegexOptions.IgnoreCase);
        if (lineMatch.Success)
        {
            var x1 = lineMatch.Groups[1].Success
                ? VbExpressionEvaluator.Evaluate(lineMatch.Groups[1].Value.Trim(), _context)
                : target.GetProperty("CurrentX");
            var y1 = lineMatch.Groups[2].Success
                ? VbExpressionEvaluator.Evaluate(lineMatch.Groups[2].Value.Trim(), _context)
                : target.GetProperty("CurrentY");
            var x2 = VbExpressionEvaluator.Evaluate(lineMatch.Groups[3].Value.Trim(), _context);
            var y2 = VbExpressionEvaluator.Evaluate(lineMatch.Groups[4].Value.Trim(), _context);
            VbValue colorVal = VbValue.Empty;
            VbValue boxFlags = VbValue.FromString(string.Empty);
            if (lineMatch.Groups[5].Success && !string.IsNullOrWhiteSpace(lineMatch.Groups[5].Value))
            {
                var tailParts = SplitCommaArguments(lineMatch.Groups[5].Value);
                if (tailParts.Count > 0 && !string.IsNullOrWhiteSpace(tailParts[0]))
                {
                    colorVal = VbExpressionEvaluator.Evaluate(tailParts[0].Trim(), _context);
                }
                if (tailParts.Count > 1 && !string.IsNullOrWhiteSpace(tailParts[1]))
                {
                    boxFlags = VbValue.FromString(tailParts[1].Trim().ToUpperInvariant());
                }
            }

            target.InvokeMethod("__VbLine", [x1, y1, x2, y2, colorVal, boxFlags]);
            return true;
        }

        // Circle [Step](x, y), radius[, [color]...]
        var circleMatch = Regex.Match(
            work,
            @"^Circle\s*(?:Step\s*)?\(([^,]+),([^)]+)\)\s*,\s*(.+)$",
            RegexOptions.IgnoreCase);
        if (circleMatch.Success)
        {
            var cx = VbExpressionEvaluator.Evaluate(circleMatch.Groups[1].Value.Trim(), _context);
            var cy = VbExpressionEvaluator.Evaluate(circleMatch.Groups[2].Value.Trim(), _context);
            var tailParts = SplitCommaArguments(circleMatch.Groups[3].Value);
            var radius = tailParts.Count > 0 && !string.IsNullOrWhiteSpace(tailParts[0])
                ? VbExpressionEvaluator.Evaluate(tailParts[0].Trim(), _context)
                : VbValue.FromDouble(100);
            var colorVal = tailParts.Count > 1 && !string.IsNullOrWhiteSpace(tailParts[1])
                ? VbExpressionEvaluator.Evaluate(tailParts[1].Trim(), _context)
                : VbValue.Empty;

            target.InvokeMethod("__VbCircle", [cx, cy, radius, colorVal]);
            return true;
        }

        // PSet [Step](x, y)[, color]
        var psetMatch = Regex.Match(
            work,
            @"^PSet\s*(?:Step\s*)?\(([^,]+),([^)]+)\)\s*(?:,\s*(.+))?$",
            RegexOptions.IgnoreCase);
        if (psetMatch.Success)
        {
            var px = VbExpressionEvaluator.Evaluate(psetMatch.Groups[1].Value.Trim(), _context);
            var py = VbExpressionEvaluator.Evaluate(psetMatch.Groups[2].Value.Trim(), _context);
            var colorVal = psetMatch.Groups[3].Success && !string.IsNullOrWhiteSpace(psetMatch.Groups[3].Value)
                ? VbExpressionEvaluator.Evaluate(psetMatch.Groups[3].Value.Trim(), _context)
                : VbValue.Empty;

            target.InvokeMethod("__VbPSet", [px, py, colorVal]);
            return true;
        }

        // Print expr (cuando no es Print #archivo)
        if (work.StartsWith("Print ", StringComparison.OrdinalIgnoreCase) && !work[6..].TrimStart().StartsWith('#'))
        {
            string printExpr = work[6..].Trim();
            bool trailingSemi = printExpr.EndsWith(';');
            var parts = SplitPrintArguments(printExpr);
            var sb = new System.Text.StringBuilder();
            foreach (var p in parts)
            {
                sb.Append(VbExpressionEvaluator.Evaluate(p, _context).AsString());
            }
            target.InvokeMethod("__VbPrint", [VbValue.FromString(sb.ToString()), VbValue.FromBoolean(trailingSemi)]);
            return true;
        }

        return false;
    }

    private static int FindLastTopLevelDot(string expr)
    {
        bool inQuotes = false;
        int parenDepth = 0;
        int lastDot = -1;

        for (int i = 0; i < expr.Length; i++)
        {
            char c = expr[i];
            if (c == '"') inQuotes = !inQuotes;
            else if (!inQuotes)
            {
                if (c == '(') parenDepth++;
                else if (c == ')') parenDepth--;
                else if (c == '.' && parenDepth == 0)
                {
                    lastDot = i;
                }
            }
        }
        return lastDot;
    }

    private static int FindFirstTopLevelSpace(string expr)
    {
        bool inQuotes = false;
        int parenDepth = 0;

        for (int i = 0; i < expr.Length; i++)
        {
            char c = expr[i];
            if (c == '"') inQuotes = !inQuotes;
            else if (!inQuotes)
            {
                if (c == '(') parenDepth++;
                else if (c == ')') parenDepth--;
                else if (c == ' ' && parenDepth == 0)
                {
                    return i;
                }
            }
        }
        return -1;
    }

    private static bool TrySplitTrailingParenthesizedCall(string expr, out string? subName, out string? argsStr)
    {
        subName = null;
        argsStr = null;
        if (!expr.EndsWith(')')) return false;

        bool inQuotes = false;
        int parenDepth = 0;
        int openParenIdx = -1;

        for (int i = expr.Length - 1; i >= 0; i--)
        {
            char c = expr[i];
            if (c == '"') inQuotes = !inQuotes;
            else if (!inQuotes)
            {
                if (c == ')') parenDepth++;
                else if (c == '(')
                {
                    parenDepth--;
                    if (parenDepth == 0)
                    {
                        openParenIdx = i;
                        break;
                    }
                }
            }
        }

        if (openParenIdx > 0)
        {
            subName = expr[..openParenIdx].Trim();
            argsStr = expr[(openParenIdx + 1)..^1].Trim();
            return true;
        }
        return false;
    }

    #endregion

    #region Estructuras de Control (If, For, Do, While)

    private FlowSignal ExecuteIf(
        string line,
        IReadOnlyList<string>? lines,
        ref int nextLineIndex,
        string? sourceFile,
        int baseLineNumber)
    {
        // 1. Detección de If de una sola línea: `If cond Then stmt [Else stmt]`
        int thenIdx = IndexOfKeyword(line, "Then");
        if (thenIdx < 0) return FlowSignal.Normal;

        string condExpr = line[3..thenIdx].Trim();
        string afterThen = line[(thenIdx + 4)..].Trim();

        bool condResult = VbExpressionEvaluator.Evaluate(condExpr, _context).AsBoolean();

        if (!string.IsNullOrWhiteSpace(afterThen))
        {
            // If de una sola línea
            int elseIdx = IndexOfKeyword(afterThen, "Else");
            if (elseIdx >= 0)
            {
                string thenStmt = afterThen[..elseIdx].Trim();
                string elseStmt = afterThen[(elseIdx + 4)..].Trim();

                if (condResult)
                {
                    return ExecuteSingleStatement(thenStmt, ref nextLineIndex, lines, sourceFile, baseLineNumber);
                }
                else
                {
                    return ExecuteSingleStatement(elseStmt, ref nextLineIndex, lines, sourceFile, baseLineNumber);
                }
            }
            else
            {
                if (condResult)
                {
                    return ExecuteSingleStatement(afterThen, ref nextLineIndex, lines, sourceFile, baseLineNumber);
                }
                return FlowSignal.Normal;
            }
        }

        // 2. If en Bloque multilínea: If cond Then ... [ElseIf ...] [Else ...] End If
        if (lines == null) return FlowSignal.Normal;

        var branches = new List<(string? ConditionExpr, List<string> Body)>();
        var currentBody = new List<string>();
        branches.Add((condExpr, currentBody));

        int depth = 1;
        while (nextLineIndex < lines.Count)
        {
            string curLine = lines[nextLineIndex++];
            string trimmed = curLine.Trim();
            string upper = trimmed.ToUpperInvariant();

            if (upper.StartsWith("IF ") && IndexOfKeyword(curLine, "THEN") >= 0 && string.IsNullOrWhiteSpace(curLine[(IndexOfKeyword(curLine, "THEN") + 4)..].Trim()))
            {
                depth++;
                currentBody.Add(curLine);
                continue;
            }

            if (upper.StartsWith("END IF") || upper == "ENDIF")
            {
                depth--;
                if (depth == 0) break;
                currentBody.Add(curLine);
                continue;
            }

            if (depth == 1 && upper.StartsWith("ELSEIF "))
            {
                int eiThen = IndexOfKeyword(trimmed, "Then");
                string eiCond = eiThen > 0 ? trimmed["ElseIf".Length..eiThen].Trim() : trimmed["ElseIf".Length..].Trim();
                currentBody = new List<string>();
                branches.Add((eiCond, currentBody));
                continue;
            }

            if (depth == 1 && (upper == "ELSE" || (upper.StartsWith("ELSE ") && !upper.StartsWith("ELSEIF"))))
            {
                currentBody = new List<string>();
                branches.Add((null, currentBody));
                continue;
            }

            currentBody.Add(curLine);
        }

        foreach (var branch in branches)
        {
            bool isMatch = branch.ConditionExpr == null || VbExpressionEvaluator.Evaluate(branch.ConditionExpr, _context).AsBoolean();
            if (isMatch)
            {
                if (branch.Body.Count > 0)
                {
                    int bIdx = 0;
                    return ExecuteBlockInternal(branch.Body, ref bIdx, sourceFile, baseLineNumber);
                }
                return FlowSignal.Normal;
            }
        }

        return FlowSignal.Normal;
    }

    private FlowSignal ExecuteSelectCase(
        string line,
        IReadOnlyList<string> lines,
        ref int nextLineIndex,
        string? sourceFile,
        int baseLineNumber)
    {
        string testExpr = line["Select Case".Length..].Trim();
        var testVal = VbExpressionEvaluator.Evaluate(testExpr, _context);

        var cases = new List<(List<string> Conds, List<string> Body, bool IsElse)>();
        List<string>? currentBody = null;
        int depth = 1;

        while (nextLineIndex < lines.Count)
        {
            string curLine = lines[nextLineIndex++];
            string trimmed = curLine.Trim();
            string upper = trimmed.ToUpperInvariant();

            if (upper.StartsWith("SELECT CASE ", StringComparison.Ordinal) || upper == "SELECT CASE")
            {
                depth++;
                currentBody?.Add(curLine);
                continue;
            }

            if (upper.StartsWith("END SELECT", StringComparison.Ordinal) || upper == "ENDSELECT")
            {
                depth--;
                if (depth == 0) break;
                currentBody?.Add(curLine);
                continue;
            }

            if (depth == 1 && (upper.StartsWith("CASE ") || upper == "CASE"))
            {
                string caseClause = trimmed["Case".Length..].Trim();
                if (caseClause.StartsWith("Else", StringComparison.OrdinalIgnoreCase))
                {
                    currentBody = new List<string>();
                    cases.Add((new List<string>(), currentBody, true));
                }
                else
                {
                    var conds = SplitCommaArguments(caseClause);
                    currentBody = new List<string>();
                    cases.Add((conds, currentBody, false));
                }
                continue;
            }

            currentBody?.Add(curLine);
        }

        List<string>? matchingBody = null;
        foreach (var c in cases)
        {
            if (c.IsElse)
            {
                matchingBody ??= c.Body;
                continue;
            }

            bool matched = false;
            foreach (var cond in c.Conds)
            {
                string condTrim = cond.Trim();
                if (string.IsNullOrEmpty(condTrim)) continue;

                if (condTrim.StartsWith("Is ", StringComparison.OrdinalIgnoreCase))
                {
                    string rest = condTrim[3..].Trim();
                    string op = "";
                    string opExpr = "";
                    if (rest.StartsWith("<=") || rest.StartsWith(">=") || rest.StartsWith("<>"))
                    {
                        op = rest[..2];
                        opExpr = rest[2..].Trim();
                    }
                    else if (rest.StartsWith("<") || rest.StartsWith(">") || rest.StartsWith("="))
                    {
                        op = rest[..1];
                        opExpr = rest[1..].Trim();
                    }

                    if (!string.IsNullOrEmpty(op))
                    {
                        var rightVal = VbExpressionEvaluator.Evaluate(opExpr, _context);
                        matched = EvaluateComparison(testVal, op, rightVal);
                        if (matched) break;
                    }
                }
                else if (Regex.IsMatch(condTrim, @"\s+To\s+", RegexOptions.IgnoreCase))
                {
                    var m = Regex.Match(condTrim, @"^(.*?)\s+To\s+(.*)$", RegexOptions.IgnoreCase);
                    if (m.Success)
                    {
                        var lowVal = VbExpressionEvaluator.Evaluate(m.Groups[1].Value.Trim(), _context);
                        var highVal = VbExpressionEvaluator.Evaluate(m.Groups[2].Value.Trim(), _context);
                        if (VbValue.CompareGreaterOrEqual(testVal, lowVal).AsBoolean() &&
                            VbValue.CompareLessOrEqual(testVal, highVal).AsBoolean())
                        {
                            matched = true;
                            break;
                        }
                    }
                }
                else
                {
                    var val = VbExpressionEvaluator.Evaluate(condTrim, _context);
                    if (VbValue.CompareEqual(testVal, val).AsBoolean())
                    {
                        matched = true;
                        break;
                    }
                }
            }

            if (matched)
            {
                matchingBody = c.Body;
                break;
            }
        }

        if (matchingBody != null && matchingBody.Count > 0)
        {
            int bIdx = 0;
            return ExecuteBlockInternal(matchingBody, ref bIdx, sourceFile, baseLineNumber);
        }

        return FlowSignal.Normal;
    }

    private static bool EvaluateComparison(VbValue left, string op, VbValue right)
    {
        return op switch
        {
            "=" => VbValue.CompareEqual(left, right).AsBoolean(),
            "<>" => VbValue.CompareNotEqual(left, right).AsBoolean(),
            "<" => VbValue.CompareLessThan(left, right).AsBoolean(),
            ">" => VbValue.CompareGreaterThan(left, right).AsBoolean(),
            "<=" => VbValue.CompareLessOrEqual(left, right).AsBoolean(),
            ">=" => VbValue.CompareGreaterOrEqual(left, right).AsBoolean(),
            _ => false
        };
    }

    private FlowSignal ExecuteForLoop(
        string line,
        IReadOnlyList<string> lines,
        ref int nextLineIndex,
        string? sourceFile,
        int baseLineNumber)
    {
        // Sintaxis: For var = start To end [Step step]
        var match = Regex.Match(line, @"^For\s+([a-zA-Z0-9_]+)\s*=\s*(.+?)\s+To\s+(.+?)(?:\s+Step\s+(.+?))?$", RegexOptions.IgnoreCase);
        if (!match.Success) return FlowSignal.Normal;

        string varName = match.Groups[1].Value;
        string startExpr = match.Groups[2].Value;
        string endExpr = match.Groups[3].Value;
        string stepExpr = match.Groups[4].Success ? match.Groups[4].Value : "1";

        int bodyStartIndex = nextLineIndex;
        var loopBody = new List<string>();
        int depth = 1;

        while (nextLineIndex < lines.Count)
        {
            string curLine = lines[nextLineIndex++];
            string upper = curLine.Trim().ToUpperInvariant();

            if (upper.StartsWith("FOR ")) depth++;
            else if (upper.StartsWith("NEXT"))
            {
                depth--;
                if (depth == 0) break;
            }

            loopBody.Add(curLine);
        }

        double startVal = VbExpressionEvaluator.Evaluate(startExpr, _context).AsDouble();
        double endVal = VbExpressionEvaluator.Evaluate(endExpr, _context).AsDouble();
        double stepVal = VbExpressionEvaluator.Evaluate(stepExpr, _context).AsDouble();

        for (double v = startVal; (stepVal > 0 ? v <= endVal : v >= endVal); v += stepVal)
        {
            _context.SetVariable(varName, VbValue.FromDouble(v));
            int bodyIdx = 0;
            var sig = ExecuteBlockInternal(loopBody, ref bodyIdx, sourceFile, baseLineNumber + bodyStartIndex);
            if (sig == FlowSignal.ExitFor) break;
            if (sig is FlowSignal.ExitSub or FlowSignal.ExitFunction or FlowSignal.EndExecution) return sig;
        }

        return FlowSignal.Normal;
    }

    private FlowSignal ExecuteDoLoop(
        string line,
        IReadOnlyList<string> lines,
        ref int nextLineIndex,
        string? sourceFile,
        int baseLineNumber)
    {
        int bodyStartIndex = nextLineIndex;
        var loopBody = new List<string>();
        int depth = 1;
        string loopLine = string.Empty;

        while (nextLineIndex < lines.Count)
        {
            string curLine = lines[nextLineIndex++];
            string upper = curLine.Trim().ToUpperInvariant();

            if (upper.StartsWith("DO")) depth++;
            else if (upper.StartsWith("LOOP"))
            {
                depth--;
                if (depth == 0)
                {
                    loopLine = curLine.Trim();
                    break;
                }
            }

            loopBody.Add(curLine);
        }

        while (true)
        {
            if (_context.State == ExecutionState.Stopped) return FlowSignal.EndExecution;

            // Condición inicial en Do While / Do Until
            if (line.StartsWith("Do While ", StringComparison.OrdinalIgnoreCase))
            {
                if (!VbExpressionEvaluator.Evaluate(line[9..], _context).AsBoolean()) break;
            }
            else if (line.StartsWith("Do Until ", StringComparison.OrdinalIgnoreCase))
            {
                if (VbExpressionEvaluator.Evaluate(line[9..], _context).AsBoolean()) break;
            }

            int bodyIdx = 0;
            var sig = ExecuteBlockInternal(loopBody, ref bodyIdx, sourceFile, baseLineNumber + bodyStartIndex);
            if (sig == FlowSignal.ExitDo) break;
            if (sig is FlowSignal.ExitSub or FlowSignal.ExitFunction or FlowSignal.EndExecution) return sig;

            // Condición final en Loop While / Loop Until
            if (loopLine.StartsWith("Loop While ", StringComparison.OrdinalIgnoreCase))
            {
                if (!VbExpressionEvaluator.Evaluate(loopLine[11..], _context).AsBoolean()) break;
            }
            else if (loopLine.StartsWith("Loop Until ", StringComparison.OrdinalIgnoreCase))
            {
                if (VbExpressionEvaluator.Evaluate(loopLine[11..], _context).AsBoolean()) break;
            }
        }

        return FlowSignal.Normal;
    }

    private FlowSignal ExecuteWhileLoop(
        string line,
        IReadOnlyList<string> lines,
        ref int nextLineIndex,
        string? sourceFile,
        int baseLineNumber)
    {
        string condExpr = line[6..].Trim();
        int bodyStartIndex = nextLineIndex;
        var loopBody = new List<string>();
        int depth = 1;

        while (nextLineIndex < lines.Count)
        {
            string curLine = lines[nextLineIndex++];
            string upper = curLine.Trim().ToUpperInvariant();

            if (upper.StartsWith("WHILE ")) depth++;
            else if (upper == "WEND")
            {
                depth--;
                if (depth == 0) break;
            }

            loopBody.Add(curLine);
        }

        while (VbExpressionEvaluator.Evaluate(condExpr, _context).AsBoolean())
        {
            if (_context.State == ExecutionState.Stopped) return FlowSignal.EndExecution;

            int bodyIdx = 0;
            var sig = ExecuteBlockInternal(loopBody, ref bodyIdx, sourceFile, baseLineNumber + bodyStartIndex);
            if (sig == FlowSignal.ExitDo || sig == FlowSignal.ExitFor) break;
            if (sig is FlowSignal.ExitSub or FlowSignal.ExitFunction or FlowSignal.EndExecution) return sig;
        }

        return FlowSignal.Normal;
    }

    #endregion

    #region Utilidades Auxiliares de Parsing

    private static string StripTrailingComment(string line)
    {
        bool inQuotes = false;
        for (int i = 0; i < line.Length; i++)
        {
            if (line[i] == '"') inQuotes = !inQuotes;
            else if (line[i] == '\'' && !inQuotes) return line[..i].Trim();
        }
        return line;
    }

    private static List<string> SplitStatements(string line)
    {
        var result = new List<string>();
        int start = 0;
        bool inQuotes = false;

        for (int i = 0; i < line.Length; i++)
        {
            if (line[i] == '"') inQuotes = !inQuotes;
            else if (line[i] == ':' && !inQuotes)
            {
                result.Add(line[start..i].Trim());
                start = i + 1;
            }
        }

        if (start < line.Length)
        {
            result.Add(line[start..].Trim());
        }

        return result;
    }

    private static int FindAssignmentEqualSign(string line)
    {
        bool inQuotes = false;
        int parenDepth = 0;

        for (int i = 0; i < line.Length; i++)
        {
            char c = line[i];
            if (c == '"') inQuotes = !inQuotes;
            else if (!inQuotes)
            {
                if (c == '(') parenDepth++;
                else if (c == ')') parenDepth--;
                else if (c == '=' && parenDepth == 0)
                {
                    // Asegurar que no sea <= o >= o ==
                    if (i > 0 && (line[i - 1] == '<' || line[i - 1] == '>')) continue;
                    return i;
                }
            }
        }
        return -1;
    }

    private static int IndexOfKeyword(string text, string keyword)
    {
        var match = Regex.Match(text, $@"\b{Regex.Escape(keyword)}\b", RegexOptions.IgnoreCase);
        return match.Success ? match.Index : -1;
    }

    private static List<string> SplitPrintArguments(string expr)
    {
        var list = new List<string>();
        int start = 0;
        bool inQuotes = false;

        for (int i = 0; i < expr.Length; i++)
        {
            if (expr[i] == '"') inQuotes = !inQuotes;
            else if ((expr[i] == ',' || expr[i] == ';') && !inQuotes)
            {
                string slice = expr[start..i].Trim();
                if (!string.IsNullOrEmpty(slice)) list.Add(slice);
                start = i + 1;
            }
        }

        if (start < expr.Length)
        {
            string slice = expr[start..].Trim();
            if (!string.IsNullOrEmpty(slice)) list.Add(slice);
        }

        return list;
    }

    private static string StripOutermostParentheses(string text)
    {
        string trimmed = text.Trim();
        if (trimmed.StartsWith('(') && trimmed.EndsWith(')'))
        {
            int depth = 0;
            bool wrapsAll = true;
            bool inQuotes = false;
            for (int i = 0; i < trimmed.Length - 1; i++)
            {
                if (trimmed[i] == '"') inQuotes = !inQuotes;
                else if (!inQuotes)
                {
                    if (trimmed[i] == '(') depth++;
                    else if (trimmed[i] == ')')
                    {
                        depth--;
                        if (depth <= 0)
                        {
                            wrapsAll = false;
                            break;
                        }
                    }
                }
            }
            if (wrapsAll && depth == 1)
            {
                return trimmed[1..^1].Trim();
            }
        }
        return trimmed;
    }

    private static List<string> SplitCommaArguments(string expr)
    {
        var list = new List<string>();
        int start = 0;
        bool inQuotes = false;
        int paren = 0;

        for (int i = 0; i < expr.Length; i++)
        {
            if (expr[i] == '"') inQuotes = !inQuotes;
            else if (!inQuotes)
            {
                if (expr[i] == '(') paren++;
                else if (expr[i] == ')') paren--;
                else if (expr[i] == ',' && paren == 0)
                {
                    list.Add(expr[start..i].Trim());
                    start = i + 1;
                }
            }
        }

        if (start <= expr.Length)
        {
            list.Add(expr[start..].Trim());
        }

        return list;
    }

    #endregion
}
