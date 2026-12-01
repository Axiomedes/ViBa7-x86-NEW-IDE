using System;
using System.Collections.Generic;
using ViBa7.ProjectModel.Execution;
using ViBa7.ProjectModel.Navigation;
using ViBa7.ProjectModel.Vbp;
using Xunit;

namespace ViBa7.Tests;

public class InteractiveDebuggerTests
{
    [Fact]
    public void BreakpointManager_TogglesAndClearsBreakpointsSuccessfully()
    {
        var manager = BreakpointManager.Instance;
        manager.ClearAll();

        string file = @"C:\TestProject\Form1.frm";

        Assert.False(manager.HasBreakpoint(file, 10));
        Assert.Equal(0, manager.TotalBreakpointCount);

        // Toggle ON
        bool added = manager.ToggleBreakpoint(file, 10);
        Assert.True(added);
        Assert.True(manager.HasBreakpoint(file, 10));
        Assert.Equal(1, manager.TotalBreakpointCount);

        // Toggle otro
        manager.ToggleBreakpoint(file, 25);
        Assert.Equal(2, manager.TotalBreakpointCount);

        var list = manager.GetBreakpoints(file);
        Assert.Contains(10, list);
        Assert.Contains(25, list);

        // Toggle OFF el primero
        bool removed = !manager.ToggleBreakpoint(file, 10);
        Assert.True(removed);
        Assert.False(manager.HasBreakpoint(file, 10));
        Assert.Equal(1, manager.TotalBreakpointCount);

        // Limpiar todos
        manager.ClearAll();
        Assert.Equal(0, manager.TotalBreakpointCount);
    }

    [Fact]
    public void BreakpointManager_ApplyTextChange_ShiftsBreakpointsDown_WhenLinesInsertedAbove()
    {
        var manager = BreakpointManager.Instance;
        manager.ClearAll();

        string file = @"C:\TestProject\Module1.bas";
        manager.ToggleBreakpoint(file, 5);
        manager.ToggleBreakpoint(file, 10);

        // Insertar 3 líneas en la línea 2 (ej. pegar 3 líneas o 3 enters)
        // startLine=2, startCol=1, endLine=2, endCol=1, linesInserted=3, linesRemoved=0, isBeforeOrAtFirstChar=true
        manager.ApplyTextChange(file, 2, 1, 2, 1, linesInserted: 3, linesRemoved: 0, isBeforeOrAtFirstChar: true);

        // Línea 5 se desplaza a 8, línea 10 se desplaza a 13
        Assert.False(manager.HasBreakpoint(file, 5));
        Assert.True(manager.HasBreakpoint(file, 8));
        Assert.False(manager.HasBreakpoint(file, 10));
        Assert.True(manager.HasBreakpoint(file, 13));
        Assert.Equal(2, manager.TotalBreakpointCount);

        manager.ClearAll();
    }

    [Fact]
    public void BreakpointManager_ApplyTextChange_ShiftsBreakpointsUp_WhenLinesDeletedAbove()
    {
        var manager = BreakpointManager.Instance;
        manager.ClearAll();

        string file = @"C:\TestProject\Module1.bas";
        manager.ToggleBreakpoint(file, 8);
        manager.ToggleBreakpoint(file, 15);

        // Eliminar 2 líneas entre la línea 2 y 4 (startLine=2, endLine=4, linesRemoved=2, linesInserted=0)
        manager.ApplyTextChange(file, 2, 1, 4, 1, linesInserted: 0, linesRemoved: 2, isBeforeOrAtFirstChar: true);

        // Línea 8 se desplaza a 6, línea 15 se desplaza a 13
        Assert.False(manager.HasBreakpoint(file, 8));
        Assert.True(manager.HasBreakpoint(file, 6));
        Assert.False(manager.HasBreakpoint(file, 15));
        Assert.True(manager.HasBreakpoint(file, 13));
        Assert.Equal(2, manager.TotalBreakpointCount);

        manager.ClearAll();
    }

    [Fact]
    public void BreakpointManager_ApplyTextChange_DeletesBreakpoint_WhenContainingLineIsDeleted()
    {
        var manager = BreakpointManager.Instance;
        manager.ClearAll();

        string file = @"C:\TestProject\Module1.bas";
        manager.ToggleBreakpoint(file, 4);
        manager.ToggleBreakpoint(file, 6);
        manager.ToggleBreakpoint(file, 12);

        // Eliminar rango que abarca líneas 5 a 8 (startLine=5, endLine=9, linesRemoved=4, linesInserted=0)
        manager.ApplyTextChange(file, 5, 1, 9, 1, linesInserted: 0, linesRemoved: 4, isBeforeOrAtFirstChar: true);

        // Línea 4 intacta (anterior al corte)
        Assert.True(manager.HasBreakpoint(file, 4));
        // Línea 6 fue suprimida (estaba dentro del bloque eliminado)
        Assert.False(manager.HasBreakpoint(file, 6));
        // Línea 12 se desplaza hacia arriba: 12 - 4 = 8
        Assert.True(manager.HasBreakpoint(file, 8));
        Assert.Equal(2, manager.TotalBreakpointCount);

        manager.ClearAll();
    }

    [Fact]
    public void BreakpointManager_ApplyTextChange_PushesBreakpointDown_WhenEnterPressedAtStartOfLine()
    {
        var manager = BreakpointManager.Instance;
        manager.ClearAll();

        string file = @"C:\TestProject\Form1.frm";
        manager.ToggleBreakpoint(file, 7);

        // Usuario presiona Enter en la columna 1 de la línea 7 (antes del código)
        // startLine=7, startCol=1, endLine=7, endCol=1, linesInserted=1, linesRemoved=0, isBeforeOrAtFirstChar=true
        manager.ApplyTextChange(file, 7, 1, 7, 1, linesInserted: 1, linesRemoved: 0, isBeforeOrAtFirstChar: true);

        // El punto de interrupción se mueve hacia la línea 8 junto con la instrucción de código
        Assert.False(manager.HasBreakpoint(file, 7));
        Assert.True(manager.HasBreakpoint(file, 8));
        Assert.Equal(1, manager.TotalBreakpointCount);

        manager.ClearAll();
    }

    [Fact]
    public void BreakpointManager_ApplyTextChange_PreservesBreakpointOnLine_WhenEnterPressedAtEndOfLine()
    {
        var manager = BreakpointManager.Instance;
        manager.ClearAll();

        string file = @"C:\TestProject\Form1.frm";
        manager.ToggleBreakpoint(file, 7);
        manager.ToggleBreakpoint(file, 11);

        // Usuario presiona Enter al final de la línea 7 (después del código)
        // startLine=7, startCol=15, endLine=7, endCol=15, linesInserted=1, linesRemoved=0, isBeforeOrAtFirstChar=false
        manager.ApplyTextChange(file, 7, 15, 7, 15, linesInserted: 1, linesRemoved: 0, isBeforeOrAtFirstChar: false);

        // El punto de interrupción en línea 7 permanece en la línea 7
        Assert.True(manager.HasBreakpoint(file, 7));
        // El punto de interrupción subsiguiente (línea 11) se desplaza a la línea 12
        Assert.False(manager.HasBreakpoint(file, 11));
        Assert.True(manager.HasBreakpoint(file, 12));
        Assert.Equal(2, manager.TotalBreakpointCount);

        manager.ClearAll();
    }

    [Fact]
    public void BreakpointManager_ApplyTextChange_MergesBreakpointToPreviousLine_WhenBackspaceAtStartOfLine()
    {
        var manager = BreakpointManager.Instance;
        manager.ClearAll();

        string file = @"C:\TestProject\Form1.frm";
        manager.ToggleBreakpoint(file, 6);

        // Usuario presiona Backspace en el inicio de la línea 6, fusionándola con la línea 5
        // startLine=5 (fin de línea 5), endLine=6 (inicio de línea 6), linesRemoved=1
        manager.ApplyTextChange(file, 5, 20, 6, 1, linesInserted: 0, linesRemoved: 1, isBeforeOrAtFirstChar: false);

        // El código y breakpoint de la línea 6 se transfieren a la línea 5
        Assert.False(manager.HasBreakpoint(file, 6));
        Assert.True(manager.HasBreakpoint(file, 5));
        Assert.Equal(1, manager.TotalBreakpointCount);

        manager.ClearAll();
    }

    [Fact]
    public void BookmarkManager_ApplyTextChange_ShiftsBookmarksCorrectly()
    {
        var manager = BookmarkManager.Instance;
        manager.ClearAllBookmarks();

        string file = @"C:\TestProject\Form1.frm";
        manager.ToggleBookmark(file, 10);
        manager.ToggleBookmark(file, 20);

        // Insertar 2 líneas antes de la línea 10 (ej. en línea 5)
        manager.ApplyTextChange(file, 5, 1, 5, 1, linesInserted: 2, linesRemoved: 0, isBeforeOrAtFirstChar: true);

        Assert.False(manager.HasBookmark(file, 10));
        Assert.True(manager.HasBookmark(file, 12));
        Assert.False(manager.HasBookmark(file, 20));
        Assert.True(manager.HasBookmark(file, 22));

        manager.ClearAllBookmarks();
    }

    [Fact]
    public void Interpreter_PausesOnActiveBreakpoint_AndInspectsLocalsAndCallStack()
    {
        var ctx = new VbExecutionContext();
        ctx.ModuleVariables["g_result"] = VbValue.FromLong(0);
        var host = new LiveExecutionHost(ctx);

        string file = @"C:\App\Module1.bas";
        string code = @"
Sub Main()
    Dim x As Integer
    Dim y As Integer
    x = 10
    y = 20
    g_result = x + y
End Sub
";
        host.LoadSourceCode(code, "Module1", file);

        // Colocar breakpoint en la línea 6 ("y = 20")
        int targetLine = 6;
        ctx.Breakpoints.Add((file, targetLine));

        bool pauseHit = false;
        string? pausedAtFile = null;
        int pausedAtLine = 0;
        VbValue localXAtPause = VbValue.Empty;
        int stackDepthAtPause = 0;

        ctx.PauseHook = () =>
        {
            pauseHit = true;
            pausedAtFile = ctx.PausedFilePath;
            pausedAtLine = ctx.PausedLineNumber;
            localXAtPause = ctx.GetVariable("x");
            stackDepthAtPause = ctx.CallStack.Count;

            // Retorna true para continuar la ejecución tras la inspección
            return true;
        };

        var sig = host.InvokeProcedure("Main", "Module1");

        Assert.True(pauseHit, "El depurador debió pausar la ejecución en el punto de interrupción");
        Assert.Equal(file, pausedAtFile);
        Assert.Equal(targetLine, pausedAtLine);
        Assert.Equal(1, stackDepthAtPause);
        Assert.Equal(10, localXAtPause.AsLong()); // x ya fue asignado (x = 10) antes de y = 20
        Assert.Equal(FlowSignal.Normal, sig);
        Assert.Equal(30, ctx.GetVariable("g_result").AsLong()); // Al terminar, g_result = 10 + 20 = 30
    }

    [Fact]
    public void Interpreter_StepInto_ExecutesInstructionByInstruction()
    {
        var ctx = new VbExecutionContext();
        var host = new LiveExecutionHost(ctx);

        string file = @"C:\App\Module1.bas";
        string code = @"
Sub Pasos()
    Dim a As Integer
    a = 1
    a = 2
    a = 3
End Sub
";
        host.LoadSourceCode(code, "Module1", file);

        var linesExecuted = new List<int>();

        ctx.CurrentStepMode = StepMode.StepInto;
        ctx.PauseHook = () =>
        {
            linesExecuted.Add(ctx.PausedLineNumber);
            // Mantener StepInto activo para el siguiente paso
            ctx.CurrentStepMode = StepMode.StepInto;
            return true;
        };

        host.InvokeProcedure("Pasos", "Module1");

        // Debe haberse detenido en las 3 asignaciones ejecutables del procedimiento
        Assert.True(linesExecuted.Count >= 3, $"Se esperaban al menos 3 pausas de StepInto, se obtuvieron {linesExecuted.Count}");
    }

    [Fact]
    public void Interpreter_Abort_StopsExecutionImmediately()
    {
        var ctx = new VbExecutionContext();
        var host = new LiveExecutionHost(ctx);

        string file = @"C:\App\Module1.bas";
        string code = @"
Sub BucleInfinito()
    Dim i As Long
    i = 0
    Do While True
        i = i + 1
    Loop
End Sub
";
        host.LoadSourceCode(code, "Module1", file);

        int iterations = 0;
        ctx.CurrentStepMode = StepMode.StepInto;
        ctx.PauseHook = () =>
        {
            iterations++;
            if (iterations >= 3)
            {
                // Usuario presiona "Detener" (Shift+F5)
                ctx.State = ExecutionState.Stopped;
                return false; // Abortar
            }
            return true;
        };

        var sig = host.InvokeProcedure("BucleInfinito", "Module1");

        Assert.Equal(FlowSignal.ExitSub, sig);
        Assert.Equal(3, iterations);
    }

    [Fact]
    public void Project_LanguageDialect_DefaultsToVb6Classic_AndPersistsExtensions()
    {
        var proj = new VB6Project
        {
            Name = "LegacyProject"
        };

        // 1. Sin especificar en el .vbp, debe ser VB6 Clásico Estricto
        Assert.Equal(VbLanguageDialect.Vb6Classic, proj.Dialect);

        // 2. Asignar VB7 Office (VBA7 64-bit bridge)
        proj.Dialect = VbLanguageDialect.Vb7Office;
        Assert.Equal(VbLanguageDialect.Vb7Office, proj.Dialect);
        Assert.Equal("Vb7Office", proj.Settings["LanguageDialect"]);

        // 3. Asignar ViBa7 Moderno
        proj.Dialect = VbLanguageDialect.ViBaModern;
        Assert.Equal(VbLanguageDialect.ViBaModern, proj.Dialect);
        Assert.Equal("ViBaModern", proj.Settings["LanguageDialect"]);

        // 4. Volver a VB6 Clásico
        proj.Dialect = VbLanguageDialect.Vb6Classic;
        Assert.Equal(VbLanguageDialect.Vb6Classic, proj.Dialect);
        Assert.Equal("VB6", proj.Settings["LanguageDialect"]);
    }

    [Fact]
    public void Interpreter_StopStatement_TriggersBreakpointAndPausesExecution()
    {
        var ctx = new VbExecutionContext();
        ctx.ModuleVariables["g_stopResult"] = VbValue.FromLong(0);
        var host = new LiveExecutionHost(ctx);

        string file = @"C:\App\Form1.frm";
        string code = @"
Sub TestStop()
    Dim a As Integer
    a = 42
    Stop
    g_stopResult = a + 58
End Sub
";
        host.LoadSourceCode(code, "Form1", file);

        bool pauseHit = false;
        int pausedAtLine = 0;
        VbValue valAtPause = VbValue.Empty;

        ctx.PauseHook = () =>
        {
            pauseHit = true;
            pausedAtLine = ctx.PausedLineNumber;
            valAtPause = ctx.GetVariable("a");
            return true; // Continuar
        };

        var sig = host.InvokeProcedure("TestStop", "Form1");

        Assert.True(pauseHit, "La sentencia Stop debe pausar la ejecución en el depurador");
        Assert.Equal(6, pausedAtLine);
        Assert.Equal(42, valAtPause.AsLong());
        Assert.Equal(FlowSignal.Normal, sig);
        Assert.Equal(100, ctx.GetVariable("g_stopResult").AsLong());
    }

    [Fact]
    public void VbControlMemberCatalog_TryGetOcxEvents_ResolvesEventMetadataCorrectly()
    {
        var lib = new ViBa7.ProjectModel.ActiveX.OcxLibraryInfo
        {
            LibraryName = "ButtonLib",
            FilePath = @"C:\Windows\System32\ButtonLib.ocx"
        };

        var ctrl = new ViBa7.ProjectModel.ActiveX.OcxControlInfo
        {
            Name = "MyButton",
            Clsid = "{11111111-2222-3333-4444-555555555555}",
            EventsInterfaceIid = "{99999999-8888-7777-6666-555555555555}"
        };

        ctrl.Events.Add(new ViBa7.ProjectModel.ActiveX.OcxEventInfo
        {
            Name = "Click",
            DispId = 1
        });

        ctrl.Events.Add(new ViBa7.ProjectModel.ActiveX.OcxEventInfo
        {
            Name = "MouseUp",
            DispId = 2
        });

        lib.Controls.Add(ctrl);
        ViBa7.ProjectModel.IntelliSense.VbControlMemberCatalog.RegisterOcxLibrary(lib);

        Assert.True(ViBa7.ProjectModel.IntelliSense.VbControlMemberCatalog.TryGetOcxEvents("ButtonLib.MyButton", out var evIid, out var evList));
        Assert.Equal("{99999999-8888-7777-6666-555555555555}", evIid);
        Assert.NotNull(evList);
        Assert.Equal(2, evList!.Count);
        Assert.Contains(evList, e => e.Name == "Click" && e.DispId == 1);

        // Búsqueda por nombre corto
        Assert.True(ViBa7.ProjectModel.IntelliSense.VbControlMemberCatalog.TryGetOcxEvents("MyButton", out var shortIid, out _));
        Assert.Equal("{99999999-8888-7777-6666-555555555555}", shortIid);
    }
}
