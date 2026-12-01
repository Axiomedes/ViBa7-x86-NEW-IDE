using System;
using System.Collections.Generic;

namespace ViBa7.ProjectModel.Execution;

/// <summary>
/// Catálogo de constantes intrínsecas de Visual Basic 6.0
/// (MsgBox, colores, formato, tipos de datos, etc.).
/// </summary>
public static class VbConstants
{
    private static readonly Dictionary<string, VbValue> _constants = new(StringComparer.OrdinalIgnoreCase)
    {
        // MsgBox Botones / Estilos
        ["vbOKOnly"] = VbValue.FromLong(0),
        ["vbOKCancel"] = VbValue.FromLong(1),
        ["vbAbortRetryIgnore"] = VbValue.FromLong(2),
        ["vbYesNoCancel"] = VbValue.FromLong(3),
        ["vbYesNo"] = VbValue.FromLong(4),
        ["vbRetryCancel"] = VbValue.FromLong(5),

        // MsgBox Iconos
        ["vbCritical"] = VbValue.FromLong(16),
        ["vbQuestion"] = VbValue.FromLong(32),
        ["vbExclamation"] = VbValue.FromLong(48),
        ["vbInformation"] = VbValue.FromLong(64),

        // MsgBox Botón predeterminado
        ["vbDefaultButton1"] = VbValue.FromLong(0),
        ["vbDefaultButton2"] = VbValue.FromLong(256),
        ["vbDefaultButton3"] = VbValue.FromLong(512),
        ["vbDefaultButton4"] = VbValue.FromLong(768),

        // MsgBox Modalidad
        ["vbApplicationModal"] = VbValue.FromLong(0),
        ["vbSystemModal"] = VbValue.FromLong(4096),

        // MsgBox Valores de Retorno
        ["vbOK"] = VbValue.FromLong(1),
        ["vbCancel"] = VbValue.FromLong(2),
        ["vbAbort"] = VbValue.FromLong(3),
        ["vbRetry"] = VbValue.FromLong(4),
        ["vbIgnore"] = VbValue.FromLong(5),
        ["vbYes"] = VbValue.FromLong(6),
        ["vbNo"] = VbValue.FromLong(7),

        // Constantes de Caracteres y Cadenas
        ["vbCrLf"] = VbValue.FromString("\r\n"),
        ["vbNewLine"] = VbValue.FromString("\r\n"),
        ["vbCr"] = VbValue.FromString("\r"),
        ["vbLf"] = VbValue.FromString("\n"),
        ["vbTab"] = VbValue.FromString("\t"),
        ["vbBack"] = VbValue.FromString("\b"),
        ["vbNullChar"] = VbValue.FromString("\0"),
        ["vbNullString"] = VbValue.FromString(string.Empty),

        // Constantes de Color
        ["vbBlack"] = VbValue.FromLong(0x000000),
        ["vbRed"] = VbValue.FromLong(0x0000FF),
        ["vbGreen"] = VbValue.FromLong(0x00FF00),
        ["vbYellow"] = VbValue.FromLong(0x00FFFF),
        ["vbBlue"] = VbValue.FromLong(0xFF0000),
        ["vbMagenta"] = VbValue.FromLong(0xFF00FF),
        ["vbCyan"] = VbValue.FromLong(0xFFFF00),
        ["vbWhite"] = VbValue.FromLong(0xFFFFFF),

        // Comparación y Lógica
        ["vbBinaryCompare"] = VbValue.FromLong(0),
        ["vbTextCompare"] = VbValue.FromLong(1),
        ["vbDatabaseCompare"] = VbValue.FromLong(2),
        ["vbTrue"] = VbValue.FromLong(-1),
        ["vbFalse"] = VbValue.FromLong(0),
        ["vbUseDefault"] = VbValue.FromLong(-2),

        // Tipos de datos (VarType)
        ["vbEmpty"] = VbValue.FromLong(0),
        ["vbNull"] = VbValue.FromLong(1),
        ["vbInteger"] = VbValue.FromLong(2),
        ["vbLong"] = VbValue.FromLong(3),
        ["vbSingle"] = VbValue.FromLong(4),
        ["vbDouble"] = VbValue.FromLong(5),
        ["vbCurrency"] = VbValue.FromLong(6),
        ["vbDate"] = VbValue.FromLong(7),
        ["vbString"] = VbValue.FromLong(8),
        ["vbObject"] = VbValue.FromLong(9),
        ["vbError"] = VbValue.FromLong(10),
        ["vbBoolean"] = VbValue.FromLong(11),
        ["vbVariant"] = VbValue.FromLong(12),
        ["vbDataObject"] = VbValue.FromLong(13),
        ["vbDecimal"] = VbValue.FromLong(14),
        ["vbByte"] = VbValue.FromLong(17),
        ["vbArray"] = VbValue.FromLong(8192),

        ["vbObjectError"] = VbValue.FromLong(-2147221504),

        // Colores del sistema de VB6
        ["vbScrollBars"] = VbValue.FromLong(unchecked((int)0x80000000)),
        ["vbDesktop"] = VbValue.FromLong(unchecked((int)0x80000001)),
        ["vbActiveTitleBar"] = VbValue.FromLong(unchecked((int)0x80000002)),
        ["vbInactiveTitleBar"] = VbValue.FromLong(unchecked((int)0x80000003)),
        ["vbMenuBar"] = VbValue.FromLong(unchecked((int)0x80000004)),
        ["vbWindowBackground"] = VbValue.FromLong(unchecked((int)0x80000005)),
        ["vbWindowFrame"] = VbValue.FromLong(unchecked((int)0x80000006)),
        ["vbMenuText"] = VbValue.FromLong(unchecked((int)0x80000007)),
        ["vbWindowText"] = VbValue.FromLong(unchecked((int)0x80000008)),
        ["vbTitleBarText"] = VbValue.FromLong(unchecked((int)0x80000009)),
        ["vbActiveBorder"] = VbValue.FromLong(unchecked((int)0x8000000A)),
        ["vbInactiveBorder"] = VbValue.FromLong(unchecked((int)0x8000000B)),
        ["vbApplicationWorkspace"] = VbValue.FromLong(unchecked((int)0x8000000C)),
        ["vbHighlight"] = VbValue.FromLong(unchecked((int)0x8000000D)),
        ["vbHighlightText"] = VbValue.FromLong(unchecked((int)0x8000000E)),
        ["vbButtonFace"] = VbValue.FromLong(unchecked((int)0x8000000F)),
        ["vb3DFace"] = VbValue.FromLong(unchecked((int)0x8000000F)),
        ["vbButtonShadow"] = VbValue.FromLong(unchecked((int)0x80000010)),
        ["vb3DShadow"] = VbValue.FromLong(unchecked((int)0x80000010)),
        ["vbGrayText"] = VbValue.FromLong(unchecked((int)0x80000011)),
        ["vbButtonText"] = VbValue.FromLong(unchecked((int)0x80000012)),
        ["vbInactiveCaptionText"] = VbValue.FromLong(unchecked((int)0x80000013)),
        ["vb3DHighlight"] = VbValue.FromLong(unchecked((int)0x80000014)),
        ["vb3DDKShadow"] = VbValue.FromLong(unchecked((int)0x80000015)),
        ["vb3DLight"] = VbValue.FromLong(unchecked((int)0x80000016)),
        ["vbInfoText"] = VbValue.FromLong(unchecked((int)0x80000017)),
        ["vbInfoBackground"] = VbValue.FromLong(unchecked((int)0x80000018)),

        // ScaleMode, DrawStyle, FillStyle, Alignment, Shape, BorderStyle
        ["vbUser"] = VbValue.FromLong(0),
        ["vbTwips"] = VbValue.FromLong(1),
        ["vbPoints"] = VbValue.FromLong(2),
        ["vbPixels"] = VbValue.FromLong(3),
        ["vbCharacters"] = VbValue.FromLong(4),
        ["vbInches"] = VbValue.FromLong(5),
        ["vbMillimeters"] = VbValue.FromLong(6),
        ["vbCentimeters"] = VbValue.FromLong(7),
        ["vbHimetric"] = VbValue.FromLong(8),
        ["vbContainerPosition"] = VbValue.FromLong(9),
        ["vbContainerSize"] = VbValue.FromLong(10),
        ["vbHitResultOutside"] = VbValue.FromLong(0),
        ["vbHitResultTransparent"] = VbValue.FromLong(1),
        ["vbHitResultClose"] = VbValue.FromLong(2),
        ["vbHitResultHit"] = VbValue.FromLong(3),
        ["vbLeftButton"] = VbValue.FromLong(1),
        ["vbRightButton"] = VbValue.FromLong(2),
        ["vbMiddleButton"] = VbValue.FromLong(4),
        ["vbShiftMask"] = VbValue.FromLong(1),
        ["vbCtrlMask"] = VbValue.FromLong(2),
        ["vbAltMask"] = VbValue.FromLong(4),
        ["vbModeless"] = VbValue.FromLong(0),
        ["vbModal"] = VbValue.FromLong(1),
        ["vbSolid"] = VbValue.FromLong(0),
        ["vbDash"] = VbValue.FromLong(1),
        ["vbDot"] = VbValue.FromLong(2),
        ["vbDashDot"] = VbValue.FromLong(3),
        ["vbDashDotDot"] = VbValue.FromLong(4),
        ["vbInvisible"] = VbValue.FromLong(5),
        ["vbInsideSolid"] = VbValue.FromLong(6),
        ["vbFSSolid"] = VbValue.FromLong(0),
        ["vbFSTransparent"] = VbValue.FromLong(1),
        ["vbBSNone"] = VbValue.FromLong(0),
        ["vbFixedSingle"] = VbValue.FromLong(1),
        ["vbTransparent"] = VbValue.FromLong(0),
        ["vbOpaque"] = VbValue.FromLong(1),
        ["vbLeftJustify"] = VbValue.FromLong(0),
        ["vbRightJustify"] = VbValue.FromLong(1),
        ["vbCenter"] = VbValue.FromLong(2),
        ["vbShapeRectangle"] = VbValue.FromLong(0),
        ["vbShapeSquare"] = VbValue.FromLong(1),
        ["vbShapeOval"] = VbValue.FromLong(2),
        ["vbShapeCircle"] = VbValue.FromLong(3),
        ["vbShapeRoundedRectangle"] = VbValue.FromLong(4),
        ["vbShapeRoundedSquare"] = VbValue.FromLong(5),
        ["vbUnchecked"] = VbValue.FromLong(0),
        ["vbChecked"] = VbValue.FromLong(1),
        ["vbGrayed"] = VbValue.FromLong(2)
    };

    public static bool TryGetConstant(string name, out VbValue value)
    {
        return _constants.TryGetValue(name, out value);
    }
}
