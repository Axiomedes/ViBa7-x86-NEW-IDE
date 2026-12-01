using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;

namespace ViBa7.ProjectModel.Navigation;

/// <summary>
/// Gestor centralizado de puntos de interrupción (Breakpoints) del proyecto.
/// Mantiene los puntos de interrupción activos asociados a rutas de archivo y números de línea,
/// sincronizándose en tiempo real con el margen del editor y el motor de ejecución.
/// </summary>
public class BreakpointManager
{
    private static readonly Lazy<BreakpointManager> _instance = new(() => new BreakpointManager());
    public static BreakpointManager Instance => _instance.Value;

    private readonly object _lock = new();
    private readonly Dictionary<string, SortedSet<int>> _breakpoints = new(StringComparer.OrdinalIgnoreCase);

    public event Action? BreakpointsChanged;

    private string Normalize(string path)
    {
        try { return Path.GetFullPath(path); }
        catch { return path; }
    }

    /// <summary>
    /// Alterna el estado del punto de interrupción en una línea de un archivo.
    /// Retorna true si se agregó el breakpoint, false si se eliminó.
    /// </summary>
    public bool ToggleBreakpoint(string filePath, int line)
    {
        if (string.IsNullOrWhiteSpace(filePath) || line <= 0) return false;
        string key = Normalize(filePath);
        bool added;

        lock (_lock)
        {
            if (!_breakpoints.TryGetValue(key, out var set))
            {
                set = [];
                _breakpoints[key] = set;
            }

            if (set.Contains(line))
            {
                set.Remove(line);
                if (set.Count == 0) _breakpoints.Remove(key);
                added = false;
            }
            else
            {
                set.Add(line);
                added = true;
            }
        }

        BreakpointsChanged?.Invoke();
        return added;
    }

    /// <summary>
    /// Comprueba si existe un punto de interrupción en un archivo y línea especificados.
    /// </summary>
    public bool HasBreakpoint(string filePath, int line)
    {
        if (string.IsNullOrWhiteSpace(filePath) || line <= 0) return false;
        string key = Normalize(filePath);

        lock (_lock)
        {
            return _breakpoints.TryGetValue(key, out var set) && set.Contains(line);
        }
    }

    /// <summary>
    /// Obtiene todos los números de línea con punto de interrupción para un archivo.
    /// </summary>
    public IReadOnlyCollection<int> GetBreakpoints(string filePath)
    {
        if (string.IsNullOrWhiteSpace(filePath)) return Array.Empty<int>();
        string key = Normalize(filePath);

        lock (_lock)
        {
            if (_breakpoints.TryGetValue(key, out var set))
            {
                return set.ToArray();
            }
        }
        return Array.Empty<int>();
    }

    /// <summary>
    /// Obtiene todos los puntos de interrupción registrados en el proyecto como tuplas (FilePath, Line).
    /// </summary>
    public IReadOnlyCollection<(string FilePath, int Line)> GetAllBreakpoints()
    {
        lock (_lock)
        {
            var list = new List<(string FilePath, int Line)>();
            foreach (var kvp in _breakpoints)
            {
                foreach (int line in kvp.Value)
                {
                    list.Add((kvp.Key, line));
                }
            }
            return list;
        }
    }

    /// <summary>
    /// Total de puntos de interrupción activos en el proyecto.
    /// </summary>
    public int TotalBreakpointCount
    {
        get
        {
            lock (_lock)
            {
                return _breakpoints.Values.Sum(s => s.Count);
            }
        }
    }

    /// <summary>
    /// Desplaza o elimina los puntos de interrupción tras una modificación en el documento de código fuente.
    /// Mantiene los puntos de interrupción sincronizados con el movimiento de líneas (inserciones o eliminaciones),
    /// emulando el comportamiento exacto de Microsoft Visual Basic 6.0.
    /// </summary>
    public void ApplyTextChange(string filePath, int startLine, int startCol, int endLine, int endCol, int linesInserted, int linesRemoved, bool isBeforeOrAtFirstChar)
    {
        if (string.IsNullOrWhiteSpace(filePath)) return;
        if (linesInserted == 0 && linesRemoved == 0) return;

        string key = Normalize(filePath);
        bool changed = false;

        lock (_lock)
        {
            if (!_breakpoints.TryGetValue(key, out var currentSet) || currentSet.Count == 0)
                return;

            var newSet = new SortedSet<int>();
            int netDelta = linesInserted - linesRemoved;

            foreach (int line in currentSet)
            {
                // Caso 1: Línea anterior al cambio -> no se modifica
                if (line < startLine)
                {
                    newSet.Add(line);
                }
                // Caso 2: El cambio inicia en esta misma línea
                else if (line == startLine)
                {
                    if (linesRemoved > 0)
                    {
                        // Si se borró desde el inicio de la línea (startCol == 1), la línea fue eliminada
                        if (startCol == 1)
                        {
                            changed = true;
                        }
                        else
                        {
                            newSet.Add(line);
                        }
                    }
                    else if (linesInserted > 0)
                    {
                        // Si el cambio ocurrió antes o al inicio del código de la línea, la línea se desplaza
                        if (isBeforeOrAtFirstChar)
                        {
                            newSet.Add(line + linesInserted);
                            changed = true;
                        }
                        else
                        {
                            // Enter o texto añadido al final del código -> la instrucción se mantiene en la misma línea
                            newSet.Add(line);
                        }
                    }
                    else
                    {
                        newSet.Add(line);
                    }
                }
                // Caso 3: La línea estaba dentro del rango de líneas eliminadas
                else if (line > startLine && line < endLine)
                {
                    // La línea fue eliminada por la selección
                    changed = true;
                }
                // Caso 4: La línea es el final del rango eliminado (endLine > startLine)
                else if (line == endLine && endLine > startLine)
                {
                    int targetLine = startLine + linesInserted;
                    if (targetLine > 0)
                    {
                        newSet.Add(targetLine);
                    }
                    changed = true;
                }
                // Caso 5: La línea estaba estrictamente después del rango afectado
                else if (line > endLine)
                {
                    int newLine = line + netDelta;
                    if (newLine > 0)
                    {
                        newSet.Add(newLine);
                    }
                    changed = true;
                }
            }

            if (changed || newSet.Count != currentSet.Count || !newSet.SetEquals(currentSet))
            {
                if (newSet.Count == 0)
                {
                    _breakpoints.Remove(key);
                }
                else
                {
                    _breakpoints[key] = newSet;
                }
                changed = true;
            }
        }

        if (changed)
        {
            BreakpointsChanged?.Invoke();
        }
    }

    /// <summary>
    /// Desplaza directamente las líneas de los puntos de interrupción a partir de una línea base.
    /// </summary>
    public void ShiftLines(string filePath, int fromLine, int delta, bool inclusive = false)
    {
        if (string.IsNullOrWhiteSpace(filePath) || delta == 0) return;
        string key = Normalize(filePath);
        bool changed = false;

        lock (_lock)
        {
            if (!_breakpoints.TryGetValue(key, out var currentSet) || currentSet.Count == 0)
                return;

            var newSet = new SortedSet<int>();
            foreach (int line in currentSet)
            {
                if (line < fromLine || (!inclusive && line == fromLine))
                {
                    newSet.Add(line);
                }
                else
                {
                    int newLine = line + delta;
                    if (newLine > 0)
                    {
                        newSet.Add(newLine);
                    }
                    changed = true;
                }
            }

            if (changed)
            {
                if (newSet.Count == 0)
                    _breakpoints.Remove(key);
                else
                    _breakpoints[key] = newSet;
            }
        }

        if (changed)
        {
            BreakpointsChanged?.Invoke();
        }
    }

    /// <summary>
    /// Elimina todos los puntos de interrupción del proyecto.
    /// </summary>
    public void ClearAll()
    {
        lock (_lock)
        {
            if (_breakpoints.Count == 0) return;
            _breakpoints.Clear();
        }

        BreakpointsChanged?.Invoke();
    }
}
