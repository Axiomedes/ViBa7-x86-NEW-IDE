using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;

namespace ViBa7.ProjectModel.Navigation;

public class BookmarkManager
{
    private static readonly Lazy<BookmarkManager> _instance = new(() => new BookmarkManager());
    public static BookmarkManager Instance => _instance.Value;

    private readonly object _lock = new();
    private readonly Dictionary<string, SortedSet<int>> _bookmarks = new(StringComparer.OrdinalIgnoreCase);

    public event Action? BookmarksChanged;

    private string Normalize(string path)
    {
        try { return Path.GetFullPath(path); }
        catch { return path; }
    }

    /// <summary>
    /// Alterna el estado del marcador en una línea de un archivo. Retorna true si se agregó, false si se eliminó.
    /// </summary>
    public bool ToggleBookmark(string filePath, int line)
    {
        if (string.IsNullOrWhiteSpace(filePath) || line <= 0) return false;
        string key = Normalize(filePath);
        bool added;

        lock (_lock)
        {
            if (!_bookmarks.TryGetValue(key, out var set))
            {
                set = [];
                _bookmarks[key] = set;
            }

            if (set.Contains(line))
            {
                set.Remove(line);
                if (set.Count == 0) _bookmarks.Remove(key);
                added = false;
            }
            else
            {
                set.Add(line);
                added = true;
            }
        }

        BookmarksChanged?.Invoke();
        return added;
    }

    public bool HasBookmark(string filePath, int line)
    {
        if (string.IsNullOrWhiteSpace(filePath) || line <= 0) return false;
        string key = Normalize(filePath);

        lock (_lock)
        {
            return _bookmarks.TryGetValue(key, out var set) && set.Contains(line);
        }
    }

    public IReadOnlyCollection<int> GetBookmarks(string filePath)
    {
        if (string.IsNullOrWhiteSpace(filePath)) return Array.Empty<int>();
        string key = Normalize(filePath);

        lock (_lock)
        {
            if (_bookmarks.TryGetValue(key, out var set))
            {
                return set.ToArray();
            }
        }
        return Array.Empty<int>();
    }

    public int TotalBookmarkCount
    {
        get
        {
            lock (_lock)
            {
                return _bookmarks.Values.Sum(s => s.Count);
            }
        }
    }

    public (string FilePath, int Line)? GetNextBookmark(string currentFilePath, int currentLine)
    {
        if (string.IsNullOrWhiteSpace(currentFilePath)) return null;
        string currentKey = Normalize(currentFilePath);

        lock (_lock)
        {
            if (_bookmarks.Count == 0) return null;

            // 1. Buscar en el archivo actual después de la línea indicada
            if (_bookmarks.TryGetValue(currentKey, out var currentSet))
            {
                foreach (int line in currentSet)
                {
                    if (line > currentLine)
                    {
                        return (currentKey, line);
                    }
                }
            }

            // 2. Si no hay más en el archivo actual, buscar en los siguientes archivos ordenados
            var files = _bookmarks.Keys.OrderBy(f => f, StringComparer.OrdinalIgnoreCase).ToList();
            int currentIndex = files.IndexOf(currentKey);

            for (int step = 1; step <= files.Count; step++)
            {
                int nextIndex = (currentIndex + step + files.Count) % files.Count;
                string nextFile = files[nextIndex];
                var nextSet = _bookmarks[nextFile];
                if (nextSet.Count > 0)
                {
                    // Si dimos la vuelta al archivo actual
                    if (string.Equals(nextFile, currentKey, StringComparison.OrdinalIgnoreCase))
                    {
                        return (currentKey, nextSet.First());
                    }
                    return (nextFile, nextSet.First());
                }
            }
        }

        return null;
    }

    public (string FilePath, int Line)? GetPreviousBookmark(string currentFilePath, int currentLine)
    {
        if (string.IsNullOrWhiteSpace(currentFilePath)) return null;
        string currentKey = Normalize(currentFilePath);

        lock (_lock)
        {
            if (_bookmarks.Count == 0) return null;

            // 1. Buscar en el archivo actual antes de la línea indicada (la mayor línea < currentLine)
            if (_bookmarks.TryGetValue(currentKey, out var currentSet))
            {
                var prevLines = currentSet.Where(l => l < currentLine).ToList();
                if (prevLines.Count > 0)
                {
                    return (currentKey, prevLines.Last());
                }
            }

            // 2. Si no hay más en el archivo actual antes, buscar en archivos anteriores
            var files = _bookmarks.Keys.OrderBy(f => f, StringComparer.OrdinalIgnoreCase).ToList();
            int currentIndex = files.IndexOf(currentKey);
            if (currentIndex < 0) currentIndex = 0;

            for (int step = 1; step <= files.Count; step++)
            {
                int prevIndex = (currentIndex - step + files.Count) % files.Count;
                string prevFile = files[prevIndex];
                var prevSet = _bookmarks[prevFile];
                if (prevSet.Count > 0)
                {
                    if (string.Equals(prevFile, currentKey, StringComparison.OrdinalIgnoreCase))
                    {
                        return (currentKey, prevSet.Last());
                    }
                    return (prevFile, prevSet.Last());
                }
            }
        }

        return null;
    }

    /// <summary>
    /// Desplaza o elimina los marcadores tras una modificación en el documento de código fuente.
    /// Mantiene los marcadores sincronizados con el movimiento de líneas (inserciones o eliminaciones).
    /// </summary>
    public void ApplyTextChange(string filePath, int startLine, int startCol, int endLine, int endCol, int linesInserted, int linesRemoved, bool isBeforeOrAtFirstChar)
    {
        if (string.IsNullOrWhiteSpace(filePath)) return;
        if (linesInserted == 0 && linesRemoved == 0) return;

        string key = Normalize(filePath);
        bool changed = false;

        lock (_lock)
        {
            if (!_bookmarks.TryGetValue(key, out var currentSet) || currentSet.Count == 0)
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
                        if (isBeforeOrAtFirstChar)
                        {
                            newSet.Add(line + linesInserted);
                            changed = true;
                        }
                        else
                        {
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
                    changed = true;
                }
                // Caso 4: La línea es el final del rango eliminado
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
                    _bookmarks.Remove(key);
                }
                else
                {
                    _bookmarks[key] = newSet;
                }
                changed = true;
            }
        }

        if (changed)
        {
            BookmarksChanged?.Invoke();
        }
    }

    /// <summary>
    /// Desplaza directamente las líneas de los marcadores a partir de una línea base.
    /// </summary>
    public void ShiftLines(string filePath, int fromLine, int delta, bool inclusive = false)
    {
        if (string.IsNullOrWhiteSpace(filePath) || delta == 0) return;
        string key = Normalize(filePath);
        bool changed = false;

        lock (_lock)
        {
            if (!_bookmarks.TryGetValue(key, out var currentSet) || currentSet.Count == 0)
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
                    _bookmarks.Remove(key);
                else
                    _bookmarks[key] = newSet;
            }
        }

        if (changed)
        {
            BookmarksChanged?.Invoke();
        }
    }

    public void ClearAllBookmarks()
    {
        lock (_lock)
        {
            _bookmarks.Clear();
        }
        BookmarksChanged?.Invoke();
    }

    public void ClearBookmarksForFile(string filePath)
    {
        if (string.IsNullOrWhiteSpace(filePath)) return;
        string key = Normalize(filePath);
        lock (_lock)
        {
            _bookmarks.Remove(key);
        }
        BookmarksChanged?.Invoke();
    }
}
