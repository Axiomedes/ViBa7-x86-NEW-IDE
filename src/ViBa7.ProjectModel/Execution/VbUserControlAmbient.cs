using System;
using System.Globalization;
using System.Text;
using ViBa7.ProjectModel.Designers;

namespace ViBa7.ProjectModel.Execution;

/// <summary>
/// Proveedor unificado de propiedades ambientales OLE/VB6 (`AmbientProperties`, DISPIDs -701..-732 y -740..-744)
/// compartido por controles UserControl (.ctl) en modo Diseño y F5, y espejo de referencia para sitios COM ActiveX (.ocx).
/// </summary>
public class VbAmbientProvider : ILiveControl
{
    private FormFontDescription _containerFont;

    public string Name => "Ambient";
    public string TypeName => "AmbientProperties";

    public bool UserMode { get; set; }
    public bool IsBreakMode { get; set; }
    public bool UIDead => !UserMode || IsBreakMode;
    public string DisplayName { get; set; }
    public int BackColor { get; set; }
    public int ForeColor { get; set; }
    public int LocaleID { get; set; } = CultureInfo.CurrentUICulture.LCID > 0 ? CultureInfo.CurrentUICulture.LCID : 0x0409;
    public bool MessageReflect { get; set; } = true;
    public string ScaleUnits { get; set; } = "Twip";
    public short TextAlign { get; set; }
    public bool ShowGrabHandles => !UserMode;
    public bool ShowHatching => !UserMode;
    public bool DisplayAsDefault { get; set; }
    public bool SupportsMnemonics { get; set; } = true;
    public bool AutoClip { get; set; } = true;
    public short Appearance { get; set; } = 1;
    public int CodePage { get; set; } = GetSystemAnsiCodePage();
    public int Palette { get; set; }
    public bool RightToLeft { get; set; }
    public bool ShowHint { get; set; } = true;
    public string ProjectDirectory { get; set; } = Environment.CurrentDirectory;
    public string ProjectName { get; set; } = "Project1";

    public VbAmbientProvider(
        bool isUserMode = false,
        string displayName = "UserControl1",
        int backColor = unchecked((int)0x8000000F),
        int foreColor = unchecked((int)0x80000012),
        FormFontDescription? containerFont = null,
        string scaleUnits = "Twip")
    {
        UserMode = isUserMode;
        DisplayName = string.IsNullOrWhiteSpace(displayName) ? "UserControl1" : displayName;
        BackColor = backColor;
        ForeColor = foreColor;
        ScaleUnits = string.IsNullOrWhiteSpace(scaleUnits) ? "Twip" : scaleUnits;
        _containerFont = CloneFontDescription(containerFont);
    }

    public void UpdateContainerFont(FormFontDescription? font)
    {
        _containerFont = CloneFontDescription(font);
    }

    /// <summary>
    /// En VB6 (DISPID_AMBIENT_FONT = -703), cada lectura de `Ambient.Font` devuelve un clon independiente de StdFont
    /// para evitar que `Set m_Font1 = Ambient.Font : m_Font1.Size = 14` altere la fuente del formulario o de otras propiedades.
    /// </summary>
    public VbDynamicObject CloneAmbientStdFont()
    {
        return CreateStdFontObject(_containerFont);
    }

    public static VbDynamicObject CreateStdFontObject(FormFontDescription? desc, string objectName = "Font")
    {
        var f = new VbDynamicObject(objectName, "StdFont");
        string name = !string.IsNullOrWhiteSpace(desc?.Name) ? desc!.Name : "MS Sans Serif";
        double size = desc != null && desc.Size > 0 ? desc.Size : 8.25;
        int weight = desc != null && desc.Weight > 0 ? desc.Weight : (desc?.IsBold == true ? 700 : 400);
        bool bold = desc?.IsBold ?? (weight >= 600);
        bool italic = desc?.Italic ?? false;
        bool underline = desc?.Underline ?? false;
        bool strikethrough = desc?.Strikethrough ?? false;
        int charset = desc?.Charset ?? 0;

        f.SetProperty("Name", VbValue.FromString(name));
        f.SetProperty("Size", VbValue.FromDouble(size));
        f.SetProperty("Bold", VbValue.FromBoolean(bold));
        f.SetProperty("Italic", VbValue.FromBoolean(italic));
        f.SetProperty("Underline", VbValue.FromBoolean(underline));
        f.SetProperty("Strikethrough", VbValue.FromBoolean(strikethrough));
        f.SetProperty("Weight", VbValue.FromInteger((short)weight));
        f.SetProperty("Charset", VbValue.FromInteger((short)charset));
        return f;
    }

    public VbValue GetProperty(string propertyName)
    {
        switch (propertyName.Trim().ToUpperInvariant())
        {
            case "BACKCOLOR":
                return VbValue.FromLong(BackColor);
            case "DISPLAYNAME":
                return VbValue.FromString(DisplayName);
            case "FONT":
                return VbValue.FromObject(CloneAmbientStdFont());
            case "FORECOLOR":
                return VbValue.FromLong(ForeColor);
            case "LOCALEID":
                return VbValue.FromLong(LocaleID);
            case "MESSAGEREFLECT":
                return VbValue.FromBoolean(MessageReflect);
            case "SCALEUNITS":
                return VbValue.FromString(ScaleUnits);
            case "TEXTALIGN":
                return VbValue.FromInteger(TextAlign);
            case "USERMODE":
                return VbValue.FromBoolean(UserMode);
            case "UIDEAD":
                return VbValue.FromBoolean(UIDead);
            case "SHOWGRABHANDLES":
                return VbValue.FromBoolean(ShowGrabHandles);
            case "SHOWHATCHING":
                return VbValue.FromBoolean(ShowHatching);
            case "DISPLAYASDEFAULT":
                return VbValue.FromBoolean(DisplayAsDefault);
            case "SUPPORTSMNEMONICS":
                return VbValue.FromBoolean(SupportsMnemonics);
            case "AUTOCLIP":
                return VbValue.FromBoolean(AutoClip);
            case "APPEARANCE":
                return VbValue.FromInteger(Appearance);
            case "CODEPAGE":
                return VbValue.FromLong(CodePage);
            case "PALETTE":
                return VbValue.FromLong(Palette);
            case "RIGHTTOLEFT":
                return VbValue.FromBoolean(RightToLeft);
            case "SHOWHINT":
                return VbValue.FromBoolean(ShowHint);
            case "PROJECTDIRECTORY" or "PROJECTPATH":
                return VbValue.FromString(ProjectDirectory);
            case "PROJECTNAME":
                return VbValue.FromString(ProjectName);
            default:
                return VbValue.Empty;
        }
    }

    public void SetProperty(string propertyName, VbValue value)
    {
        // En VB6 AmbientProperties es de solo lectura desde el UserControl.
    }

    public VbValue InvokeMethod(string methodName, VbValue[] args)
    {
        return GetProperty(methodName);
    }

    private static FormFontDescription CloneFontDescription(FormFontDescription? src)
    {
        if (src == null)
        {
            return new FormFontDescription
            {
                Name = "MS Sans Serif",
                Size = 8.25,
                Weight = 400,
                Charset = 0
            };
        }

        return new FormFontDescription
        {
            Name = src.Name,
            Size = src.Size,
            Charset = src.Charset,
            Weight = src.Weight,
            Underline = src.Underline,
            Italic = src.Italic,
            Strikethrough = src.Strikethrough
        };
    }

    private static int GetSystemAnsiCodePage()
    {
        try
        {
            int cp = CultureInfo.CurrentCulture.TextInfo.ANSICodePage;
            return cp > 0 ? cp : 1252;
        }
        catch
        {
            return 1252;
        }
    }
}

/// <summary>
/// Clase de compatibilidad directa con código existente que instancia VbUserControlAmbient.
/// </summary>
public sealed class VbUserControlAmbient : VbAmbientProvider
{
    public VbUserControlAmbient(
        bool isUserMode = true,
        string displayName = "UserControl1",
        long backColor = 0x8000000F,
        long foreColor = 0x80000012,
        FormFontDescription? containerFont = null,
        string scaleUnits = "Twip")
        : base(isUserMode, displayName, unchecked((int)backColor), unchecked((int)foreColor), containerFont, scaleUnits)
    {
    }
}
