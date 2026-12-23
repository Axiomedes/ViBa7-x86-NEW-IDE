using System;
using System.Collections.Generic;

namespace ViBa7.ProjectModel.Navigation;

public enum CodeMapLineKind
{
    Blank,
    NormalCode,
    Comment,
    Declaration,
    ControlFlow,
    ProcedureHeader,
    ProcedureEnd
}

public enum CodeMapTokenColor
{
    Identifier,
    Keyword,
    Comment,
    StringLiteral,
    ProcedureName,
    TypeOrDirective
}

public readonly record struct CodeMapSegment(int StartCol, int Length, CodeMapTokenColor ColorKind);

public sealed class CodeMapLineInfo
{
    public int LineNumber { get; init; }
    public CodeMapLineKind Kind { get; init; }
    public string? ProcedureTitle { get; init; }
    public string RawPreview { get; init; } = string.Empty;
    public IReadOnlyList<CodeMapSegment> Segments { get; init; } = [];
}

/// <summary>
/// Analizador de líneas y cálculo proporcional de coordenadas para la ventana CodeMap.
/// </summary>
public static class CodeMapAnalyzer
{
    private static readonly HashSet<string> Keywords = new(StringComparer.OrdinalIgnoreCase)
    {
        "Private", "Public", "Friend", "Static", "Dim", "Const", "ReDim", "Global",
        "Sub", "Function", "Property", "Get", "Let", "Set", "End", "Exit",
        "If", "Then", "Else", "ElseIf", "Select", "Case", "For", "Each", "In", "To", "Step", "Next",
        "Do", "While", "Until", "Loop", "Wend", "With", "Call", "On", "Error", "GoTo", "Resume",
        "As", "New", "Nothing", "True", "False", "Me", "ByVal", "ByRef", "Optional", "ParamArray",
        "Option", "Explicit", "Compare", "Base", "Type", "Enum", "Declare", "PtrSafe", "Lib", "Alias", "Event", "RaiseEvent"
    };

    private static readonly HashSet<string> TypeNames = new(StringComparer.OrdinalIgnoreCase)
    {
        "Integer", "Long", "LongLong", "LongPtr", "Single", "Double", "Currency", "Decimal",
        "String", "Boolean", "Byte", "Date", "Variant", "Object", "Collection", "Any"
    };

    public static List<CodeMapLineInfo> AnalyzeLines(string? text)
    {
        if (string.IsNullOrEmpty(text))
        {
            return [];
        }

        string[] rawLines = text.Split('\n');
        var result = new List<CodeMapLineInfo>(rawLines.Length);

        for (int i = 0; i < rawLines.Length; i++)
        {
            string line = rawLines[i].TrimEnd('\r');
            result.Add(AnalyzeSingleLine(i + 1, line));
        }

        return result;
    }

    public static double MapYToTopLine(
        double y,
        double canvasHeight,
        int totalLines,
        double visibleLinesCount,
        double rowStepPixels,
        double mapScrollTopPixels)
    {
        if (totalLines <= 1 || canvasHeight <= 1.0 || rowStepPixels <= 0.1)
        {
            return 1.0;
        }

        double docLineAtPointer = ((y + mapScrollTopPixels) / rowStepPixels) + 1.0;
        double topLine = docLineAtPointer - (visibleLinesCount * 0.5);
        return Math.Clamp(topLine, 1.0, Math.Max(1.0, totalLines - visibleLinesCount + 1.0));
    }

    private static CodeMapLineInfo AnalyzeSingleLine(int lineNumber, string rawLine)
    {
        if (string.IsNullOrWhiteSpace(rawLine))
        {
            return new CodeMapLineInfo
            {
                LineNumber = lineNumber,
                Kind = CodeMapLineKind.Blank,
                RawPreview = string.Empty,
                Segments = []
            };
        }

        string expanded = rawLine.Contains('\t') ? rawLine.Replace("\t", "    ") : rawLine;
        string trimmed = expanded.TrimStart();

        if (trimmed.StartsWith('\'') || trimmed.StartsWith("Rem ", StringComparison.OrdinalIgnoreCase))
        {
            int startCol = expanded.Length - trimmed.Length;
            return new CodeMapLineInfo
            {
                LineNumber = lineNumber,
                Kind = CodeMapLineKind.Comment,
                RawPreview = trimmed.Length > 90 ? trimmed[..90] : trimmed,
                Segments = [new CodeMapSegment(startCol, Math.Min(110, trimmed.Length), CodeMapTokenColor.Comment)]
            };
        }

        var kind = ClassifyKind(trimmed, out string? procTitle);
        var segments = TokenizeLine(expanded, kind == CodeMapLineKind.ProcedureHeader);

        return new CodeMapLineInfo
        {
            LineNumber = lineNumber,
            Kind = kind,
            ProcedureTitle = procTitle,
            RawPreview = trimmed.Length > 90 ? trimmed[..90] : trimmed,
            Segments = segments
        };
    }

    private static CodeMapLineKind ClassifyKind(string trimmed, out string? procTitle)
    {
        procTitle = null;

        if (trimmed.StartsWith("End Sub", StringComparison.OrdinalIgnoreCase) ||
            trimmed.StartsWith("End Function", StringComparison.OrdinalIgnoreCase) ||
            trimmed.StartsWith("End Property", StringComparison.OrdinalIgnoreCase))
        {
            return CodeMapLineKind.ProcedureEnd;
        }

        string rest = StripModifiers(trimmed);
        if (TryExtractProcedureTitle(rest, out procTitle))
        {
            return CodeMapLineKind.ProcedureHeader;
        }

        if (trimmed.StartsWith("Dim ", StringComparison.OrdinalIgnoreCase) ||
            trimmed.StartsWith("Private ", StringComparison.OrdinalIgnoreCase) ||
            trimmed.StartsWith("Public ", StringComparison.OrdinalIgnoreCase) ||
            trimmed.StartsWith("Const ", StringComparison.OrdinalIgnoreCase) ||
            trimmed.StartsWith("Option ", StringComparison.OrdinalIgnoreCase) ||
            trimmed.StartsWith("Declare ", StringComparison.OrdinalIgnoreCase) ||
            trimmed.StartsWith('#'))
        {
            return CodeMapLineKind.Declaration;
        }

        if (trimmed.StartsWith("If ", StringComparison.OrdinalIgnoreCase) ||
            trimmed.StartsWith("Else", StringComparison.OrdinalIgnoreCase) ||
            trimmed.StartsWith("End If", StringComparison.OrdinalIgnoreCase) ||
            trimmed.StartsWith("For ", StringComparison.OrdinalIgnoreCase) ||
            trimmed.StartsWith("Next", StringComparison.OrdinalIgnoreCase) ||
            trimmed.StartsWith("Do ", StringComparison.OrdinalIgnoreCase) ||
            (trimmed.StartsWith("Do", StringComparison.OrdinalIgnoreCase) && trimmed.Length == 2) ||
            trimmed.StartsWith("Loop", StringComparison.OrdinalIgnoreCase) ||
            trimmed.StartsWith("Select Case", StringComparison.OrdinalIgnoreCase) ||
            trimmed.StartsWith("Case ", StringComparison.OrdinalIgnoreCase))
        {
            return CodeMapLineKind.ControlFlow;
        }

        return CodeMapLineKind.NormalCode;
    }

    private static string StripModifiers(string s)
    {
        string current = s;
        while (true)
        {
            if (current.StartsWith("Public ", StringComparison.OrdinalIgnoreCase))
                current = current[7..].TrimStart();
            else if (current.StartsWith("Private ", StringComparison.OrdinalIgnoreCase))
                current = current[8..].TrimStart();
            else if (current.StartsWith("Friend ", StringComparison.OrdinalIgnoreCase))
                current = current[7..].TrimStart();
            else if (current.StartsWith("Static ", StringComparison.OrdinalIgnoreCase))
                current = current[7..].TrimStart();
            else
                break;
        }
        return current;
    }

    private static bool TryExtractProcedureTitle(string stripped, out string? title)
    {
        title = null;
        string? prefixKind = null;
        string afterKeyword = string.Empty;

        if (stripped.StartsWith("Sub ", StringComparison.OrdinalIgnoreCase))
        {
            prefixKind = "Sub";
            afterKeyword = stripped[4..].TrimStart();
        }
        else if (stripped.StartsWith("Function ", StringComparison.OrdinalIgnoreCase))
        {
            prefixKind = "Fn";
            afterKeyword = stripped[9..].TrimStart();
        }
        else if (stripped.StartsWith("Property Get ", StringComparison.OrdinalIgnoreCase))
        {
            prefixKind = "Get";
            afterKeyword = stripped[13..].TrimStart();
        }
        else if (stripped.StartsWith("Property Let ", StringComparison.OrdinalIgnoreCase))
        {
            prefixKind = "Let";
            afterKeyword = stripped[13..].TrimStart();
        }
        else if (stripped.StartsWith("Property Set ", StringComparison.OrdinalIgnoreCase))
        {
            prefixKind = "Set";
            afterKeyword = stripped[13..].TrimStart();
        }

        if (prefixKind == null || string.IsNullOrEmpty(afterKeyword))
        {
            return false;
        }

        int endName = 0;
        while (endName < afterKeyword.Length && (char.IsLetterOrDigit(afterKeyword[endName]) || afterKeyword[endName] == '_'))
        {
            endName++;
        }

        if (endName == 0)
        {
            return false;
        }

        string name = afterKeyword[..endName];
        title = $"{prefixKind} {name}";
        return true;
    }

    private static List<CodeMapSegment> TokenizeLine(string line, bool isProcedureHeader)
    {
        var list = new List<CodeMapSegment>(8);
        int len = Math.Min(line.Length, 120);
        int i = 0;
        bool nextIdentifierIsProc = false;

        while (i < len)
        {
            char ch = line[i];
            if (char.IsWhiteSpace(ch))
            {
                i++;
                continue;
            }

            if (ch == '\'')
            {
                list.Add(new CodeMapSegment(i, len - i, CodeMapTokenColor.Comment));
                break;
            }

            if (ch == '"')
            {
                int start = i++;
                while (i < len && line[i] != '"') i++;
                if (i < len) i++;
                list.Add(new CodeMapSegment(start, Math.Max(1, i - start), CodeMapTokenColor.StringLiteral));
                continue;
            }

            if (char.IsLetter(ch) || ch == '_' || ch == '#')
            {
                int start = i++;
                while (i < len && (char.IsLetterOrDigit(line[i]) || line[i] == '_')) i++;
                string word = line[start..i];

                CodeMapTokenColor color;
                if (word.StartsWith('#'))
                {
                    color = CodeMapTokenColor.TypeOrDirective;
                }
                else if (Keywords.Contains(word))
                {
                    color = CodeMapTokenColor.Keyword;
                    if (isProcedureHeader &&
                        (word.Equals("Sub", StringComparison.OrdinalIgnoreCase) ||
                         word.Equals("Function", StringComparison.OrdinalIgnoreCase) ||
                         word.Equals("Get", StringComparison.OrdinalIgnoreCase) ||
                         word.Equals("Let", StringComparison.OrdinalIgnoreCase) ||
                         word.Equals("Set", StringComparison.OrdinalIgnoreCase)))
                    {
                        nextIdentifierIsProc = true;
                    }
                }
                else if (TypeNames.Contains(word))
                {
                    color = CodeMapTokenColor.TypeOrDirective;
                }
                else if (nextIdentifierIsProc)
                {
                    color = CodeMapTokenColor.ProcedureName;
                    nextIdentifierIsProc = false;
                }
                else
                {
                    color = CodeMapTokenColor.Identifier;
                }

                list.Add(new CodeMapSegment(start, i - start, color));
                continue;
            }

            int symStart = i++;
            while (i < len && !char.IsWhiteSpace(line[i]) && !char.IsLetter(line[i]) && line[i] != '\'' && line[i] != '"')
            {
                i++;
            }
            list.Add(new CodeMapSegment(symStart, i - symStart, CodeMapTokenColor.Identifier));
        }

        return list;
    }
}
