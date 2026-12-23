using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using ViBa7.ProjectModel.Designers;
using ViBa7.ProjectModel.Documents;

namespace ViBa7.ProjectModel.Vbp;

public class VB6Project
{
    public string ProjectFilePath { get; set; } = string.Empty;
    public string ProjectDirectory => Path.GetDirectoryName(ProjectFilePath) ?? string.Empty;

    public string Name { get; set; } = string.Empty;
    public string ProjectType { get; set; } = "Exe";
    public string Startup { get; set; } = string.Empty;
    public string Title { get; set; } = string.Empty;
    public string ExeName32 { get; set; } = string.Empty;

    /// <summary>
    /// Grupo de proyectos (.vbg) al que pertenece este proyecto, si aplica.
    /// </summary>
    public VB6ProjectGroup? ParentGroup { get; set; }

    /// <summary>
    /// Indica si este proyecto es el proyecto principal (proceso de inicio) dentro del grupo.
    /// </summary>
    public bool IsPrimaryProject => ParentGroup != null ? ParentGroup.IsPrimaryProject(this) : true;

    /// <summary>
    /// Indica si este proyecto es un proyecto secundario (subproceso / componente dependiente) dentro del grupo.
    /// </summary>
    public bool IsSecondaryProject => ParentGroup != null && ParentGroup.IsSecondaryProject(this);

    /// <summary>
    /// Rol clasificado del proyecto dentro de su grupo o de forma individual.
    /// </summary>
    public ProjectGroupRole GroupRole
    {
        get
        {
            if (ParentGroup == null) return ProjectGroupRole.Standalone;
            return IsPrimaryProject ? ProjectGroupRole.Primary : ProjectGroupRole.Secondary;
        }
    }

    /// <summary>
    /// DescripciÃ³n textual en espaÃ±ol del rol del proyecto para visualizaciÃ³n en el IDE y barra de estado.
    /// </summary>
    public string RoleDescription
    {
        get
        {
            return GroupRole switch
            {
                ProjectGroupRole.Primary => "Proyecto Principal (Inicio / EjecuciÃ³n)",
                ProjectGroupRole.Secondary => $"Proyecto Secundario (Subproceso / {ProjectType})",
                _ => "Proyecto Individual"
            };
        }
    }

    public List<ProjectItem> Items { get; } = [];
    public List<ProjectReference> References { get; } = [];
    public List<string> RawLines { get; } = [];
    public Dictionary<string, string> Settings { get; } = new(StringComparer.OrdinalIgnoreCase);

    public int MajorVer
    {
        get => int.TryParse(Settings.TryGetValue("MajorVer", out var v) ? v : "1", out var n) ? n : 1;
        set => Settings["MajorVer"] = value.ToString();
    }

    public int MinorVer
    {
        get => int.TryParse(Settings.TryGetValue("MinorVer", out var v) ? v : "0", out var n) ? n : 0;
        set => Settings["MinorVer"] = value.ToString();
    }

    public int RevisionVer
    {
        get => int.TryParse(Settings.TryGetValue("RevisionVer", out var v) ? v : "0", out var n) ? n : 0;
        set => Settings["RevisionVer"] = value.ToString();
    }

    public bool AutoIncrementVer
    {
        get => Settings.TryGetValue("AutoIncrementVer", out var v) && (v == "1" || string.Equals(v, "true", StringComparison.OrdinalIgnoreCase));
        set => Settings["AutoIncrementVer"] = value ? "1" : "0";
    }

    public string CompanyName
    {
        get => Settings.TryGetValue("VersionCompanyName", out var v) ? v : (Settings.TryGetValue("CompanyName", out var v2) ? v2 : string.Empty);
        set
        {
            Settings["VersionCompanyName"] = value;
            Settings["CompanyName"] = value;
        }
    }

    public string FileDescription
    {
        get => Settings.TryGetValue("VersionFileDescription", out var v) ? v : (Settings.TryGetValue("FileDescription", out var v2) ? v2 : Title);
        set
        {
            Settings["VersionFileDescription"] = value;
            Settings["FileDescription"] = value;
        }
    }

    public string LegalCopyright
    {
        get => Settings.TryGetValue("VersionLegalCopyright", out var v) ? v : (Settings.TryGetValue("LegalCopyright", out var v2) ? v2 : string.Empty);
        set
        {
            Settings["VersionLegalCopyright"] = value;
            Settings["LegalCopyright"] = value;
        }
    }

    /// <summary>
    /// Dialecto de lenguaje seleccionado para el proyecto (VB6 Clásico, VB7 Office, o ViBa7 Moderno).
    /// Si no está presente en el .vbp, por defecto es VB6 Clásico Estándar (retrocompatibilidad total).
    /// </summary>
    public Execution.VbLanguageDialect Dialect
    {
        get
        {
            if (Settings.TryGetValue("LanguageDialect", out var v))
            {
                if (string.Equals(v, "Vb7Office", StringComparison.OrdinalIgnoreCase) || string.Equals(v, "VB7", StringComparison.OrdinalIgnoreCase))
                    return Execution.VbLanguageDialect.Vb7Office;
                if (string.Equals(v, "ViBaModern", StringComparison.OrdinalIgnoreCase) || string.Equals(v, "Modern", StringComparison.OrdinalIgnoreCase))
                    return Execution.VbLanguageDialect.ViBaModern;
            }
            return Execution.VbLanguageDialect.Vb6Classic;
        }
        set
        {
            Settings["LanguageDialect"] = value switch
            {
                Execution.VbLanguageDialect.Vb7Office => "Vb7Office",
                Execution.VbLanguageDialect.ViBaModern => "ViBaModern",
                _ => "VB6"
            };
        }
    }

    public IEnumerable<ProjectItem> Forms => Items.FindAll(i => i.Type == ProjectItemType.Form);
    public IEnumerable<ProjectItem> Modules => Items.FindAll(i => i.Type == ProjectItemType.Module);
    public IEnumerable<ProjectItem> Classes => Items.FindAll(i => i.Type == ProjectItemType.Class);
    public IEnumerable<ProjectItem> UserControls => Items.FindAll(i => i.Type == ProjectItemType.UserControl);
    public IEnumerable<ProjectItem> PropertyPages => Items.FindAll(i => i.Type == ProjectItemType.PropertyPage);
    public IEnumerable<ProjectItem> ActiveXControls => Items.FindAll(i => i.Type == ProjectItemType.ActiveXControl);

    /// <summary>
    /// Bibliotecas OCX / TypeLibs cargadas e integradas en este proyecto.
    /// </summary>
    public List<ViBa7.ProjectModel.ActiveX.OcxLibraryInfo> LoadedOcxLibraries { get; } = [];

    /// <summary>
    /// Registra un control ActiveX en el proyecto.
    /// </summary>
    public void AddActiveXControl(ViBa7.ProjectModel.ActiveX.OcxLibraryInfo libInfo, string relativeOrAbsolutePath)
    {
        ArgumentNullException.ThrowIfNull(libInfo);

        if (!LoadedOcxLibraries.Any(l => string.Equals(l.Guid, libInfo.Guid, StringComparison.OrdinalIgnoreCase) || string.Equals(l.FilePath, libInfo.FilePath, StringComparison.OrdinalIgnoreCase)))
        {
            LoadedOcxLibraries.Add(libInfo);
        }

        string fileName = Path.GetFileName(relativeOrAbsolutePath);
        if (!Items.Any(i => i.Type == ProjectItemType.ActiveXControl && (string.Equals(i.AbsolutePath, libInfo.FilePath, StringComparison.OrdinalIgnoreCase) || string.Equals(i.Name, libInfo.LibraryName, StringComparison.OrdinalIgnoreCase) || string.Equals(Path.GetFileName(i.RelativePath), fileName, StringComparison.OrdinalIgnoreCase))))
        {
            string guidFormatted = libInfo.Guid;
            if (!guidFormatted.StartsWith('{')) guidFormatted = "{" + guidFormatted + "}";
            string rawLine = $"Object={guidFormatted}#{libInfo.MajorVersion}.{libInfo.MinorVersion}#0; {fileName}";

            Items.Add(new ProjectItem
            {
                Type = ProjectItemType.ActiveXControl,
                Name = libInfo.LibraryName,
                RelativePath = relativeOrAbsolutePath,
                AbsolutePath = libInfo.FilePath,
                RawLine = rawLine,
                Guid = libInfo.Guid,
                MajorVersion = libInfo.MajorVersion.ToString(),
                MinorVersion = libInfo.MinorVersion.ToString(),
                FileExists = true
            });

            RawLines.Add(rawLine);
        }
    }

    /// <summary>
    /// Elimina un control ActiveX del proyecto en memoria y de la lista de librerÃ­as cargadas.
    /// </summary>
    public void RemoveActiveXControl(string libraryNameOrPathOrGuid)
    {
        if (string.IsNullOrWhiteSpace(libraryNameOrPathOrGuid)) return;

        string cleanGuid = libraryNameOrPathOrGuid.Trim('{', '}');
        string fileName = Path.GetFileName(libraryNameOrPathOrGuid);

        LoadedOcxLibraries.RemoveAll(l =>
            string.Equals(l.LibraryName, libraryNameOrPathOrGuid, StringComparison.OrdinalIgnoreCase) ||
            string.Equals(l.FilePath, libraryNameOrPathOrGuid, StringComparison.OrdinalIgnoreCase) ||
            string.Equals(l.Guid.Trim('{', '}'), cleanGuid, StringComparison.OrdinalIgnoreCase));

        Items.RemoveAll(i => i.Type == ProjectItemType.ActiveXControl && (
            string.Equals(i.Name, libraryNameOrPathOrGuid, StringComparison.OrdinalIgnoreCase) ||
            string.Equals(i.AbsolutePath, libraryNameOrPathOrGuid, StringComparison.OrdinalIgnoreCase) ||
            string.Equals(Path.GetFileName(i.RelativePath), fileName, StringComparison.OrdinalIgnoreCase) ||
            (!string.IsNullOrEmpty(i.Guid) && string.Equals(i.Guid.Trim('{', '}'), cleanGuid, StringComparison.OrdinalIgnoreCase))));
    }

    /// <summary>
    /// Elimina una referencia COM / TypeLib del proyecto en memoria.
    /// </summary>
    public void RemoveReference(string guidOrPath)
    {
        if (string.IsNullOrWhiteSpace(guidOrPath)) return;

        string cleanGuid = guidOrPath.Trim('{', '}');
        References.RemoveAll(r =>
            (!string.IsNullOrEmpty(r.Guid) && string.Equals(r.Guid.Trim('{', '}'), cleanGuid, StringComparison.OrdinalIgnoreCase)) ||
            string.Equals(r.FilePath, guidOrPath, StringComparison.OrdinalIgnoreCase));

        Items.RemoveAll(i => i.Type == ProjectItemType.Reference && (
            (!string.IsNullOrEmpty(i.Guid) && string.Equals(i.Guid.Trim('{', '}'), cleanGuid, StringComparison.OrdinalIgnoreCase)) ||
            string.Equals(i.AbsolutePath, guidOrPath, StringComparison.OrdinalIgnoreCase)));
    }

    /// <summary>
    /// Agrega una referencia COM / TypeLib al proyecto si no existe previamente.
    /// </summary>
    public void AddReference(ProjectReference reference)
    {
        ArgumentNullException.ThrowIfNull(reference);

        string cleanGuid = reference.Guid.Trim('{', '}');
        if (!References.Any(r => (!string.IsNullOrEmpty(r.Guid) && string.Equals(r.Guid.Trim('{', '}'), cleanGuid, StringComparison.OrdinalIgnoreCase)) ||
                                 (!string.IsNullOrEmpty(r.FilePath) && string.Equals(r.FilePath, reference.FilePath, StringComparison.OrdinalIgnoreCase))))
        {
            if (string.IsNullOrEmpty(reference.RawLine))
            {
                string guidFormatted = reference.Guid;
                if (!guidFormatted.StartsWith('{')) guidFormatted = "{" + guidFormatted + "}";
                reference.RawLine = $"Reference=*\\G{guidFormatted}#{reference.MajorVersion}.{reference.MinorVersion}#{reference.Lcid}#{reference.FilePath}#{reference.Description}";
            }

            References.Add(reference);

            Items.Add(new ProjectItem
            {
                Type = ProjectItemType.Reference,
                Name = !string.IsNullOrWhiteSpace(reference.Description) ? reference.Description : Path.GetFileNameWithoutExtension(reference.FilePath),
                RelativePath = reference.FilePath,
                AbsolutePath = reference.FilePath,
                RawLine = reference.RawLine,
                Guid = reference.Guid,
                MajorVersion = reference.MajorVersion,
                MinorVersion = reference.MinorVersion,
                FileExists = File.Exists(reference.FilePath),
                ContainingProject = this
            });
        }
    }

    /// <summary>
    /// Reemplaza la lista completa de referencias del proyecto manteniendo el orden de prioridad especificado.
    /// </summary>
    public void SetReferences(IEnumerable<ProjectReference> newReferences)
    {
        ArgumentNullException.ThrowIfNull(newReferences);

        References.Clear();
        Items.RemoveAll(i => i.Type == ProjectItemType.Reference);

        foreach (var r in newReferences)
        {
            AddReference(r);
        }
    }

    private readonly Dictionary<string, FormDesignModel> _cachedUserControlModels = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>
    /// Busca un ProjectItem de tipo UserControl por su nombre, tipo o nombre de archivo.
    /// </summary>
    public ProjectItem? FindUserControl(string typeOrName)
    {
        if (string.IsNullOrWhiteSpace(typeOrName)) return null;

        string cleanName = typeOrName.Trim();
        if (!string.IsNullOrEmpty(Name) && cleanName.StartsWith($"{Name}.", StringComparison.OrdinalIgnoreCase))
        {
            cleanName = cleanName[(Name.Length + 1)..];
        }

        int dot = cleanName.LastIndexOf('.');
        string shortName = dot >= 0 && dot < cleanName.Length - 1 ? cleanName[(dot + 1)..] : cleanName;

        var directMatch = UserControls.FirstOrDefault(u =>
            string.Equals(u.Name, cleanName, StringComparison.OrdinalIgnoreCase) ||
            string.Equals(u.Name, shortName, StringComparison.OrdinalIgnoreCase) ||
            string.Equals(Path.GetFileNameWithoutExtension(u.RelativePath), cleanName, StringComparison.OrdinalIgnoreCase) ||
            string.Equals(Path.GetFileNameWithoutExtension(u.RelativePath), shortName, StringComparison.OrdinalIgnoreCase) ||
            string.Equals(Path.GetFileName(u.RelativePath), cleanName, StringComparison.OrdinalIgnoreCase) ||
            string.Equals($"{Name}.{u.Name}", typeOrName, StringComparison.OrdinalIgnoreCase));

        if (directMatch != null) return directMatch;

        // Segunda pasada: comprobar si el nombre interno (Begin VB.UserControl <Nombre> / Attribute VB_Name) coincide con shortName
        foreach (var uc in UserControls)
        {
            string? path = !string.IsNullOrEmpty(uc.AbsolutePath)
                ? uc.AbsolutePath
                : (!string.IsNullOrEmpty(ProjectDirectory) && !string.IsNullOrEmpty(uc.RelativePath)
                    ? Path.Combine(ProjectDirectory, uc.RelativePath)
                    : null);
            if (!string.IsNullOrEmpty(path) && File.Exists(path))
            {
                try
                {
                    foreach (var line in File.ReadLines(path))
                    {
                        string t = line.Trim();
                        if (t.StartsWith("Begin VB.UserControl ", StringComparison.OrdinalIgnoreCase))
                        {
                            string internalName = t["Begin VB.UserControl ".Length..].Trim().Split(' ')[0].Trim();
                            if (string.Equals(internalName, shortName, StringComparison.OrdinalIgnoreCase))
                            {
                                return uc;
                            }
                            break;
                        }
                    }
                }
                catch { }
            }
        }

        return null;
    }

    /// <summary>
    /// Obtiene y parsea el modelo de diseÃ±o (FormDesignModel) de un UserControl del proyecto.
    /// </summary>
    public FormDesignModel? GetUserControlDesignModel(string typeOrName)
    {
        var item = FindUserControl(typeOrName);
        if (item == null)
        {
            if (!string.IsNullOrEmpty(ProjectDirectory) && Directory.Exists(ProjectDirectory))
            {
                return FormDesignParser.TryResolveUserControlFromDirectory(typeOrName, ProjectDirectory);
            }
            return null;
        }

        string? absPath = !string.IsNullOrEmpty(item.AbsolutePath)
            ? item.AbsolutePath
            : (!string.IsNullOrEmpty(ProjectDirectory) && !string.IsNullOrEmpty(item.RelativePath)
                ? Path.Combine(ProjectDirectory, item.RelativePath)
                : null);

        string key = absPath ?? item.Name;
        if (_cachedUserControlModels.TryGetValue(key, out var cached))
        {
            return cached;
        }

        if (!string.IsNullOrEmpty(absPath) && File.Exists(absPath))
        {
            try
            {
                var doc = SafeFileStorage.LoadDocument(absPath);
                if (!string.IsNullOrWhiteSpace(doc.Header))
                {
                    var model = FormDesignParser.Parse(doc.Header);
                    model.SourceFilePath = absPath;
                    model.SourceCode = !string.IsNullOrWhiteSpace(doc.Code) ? doc.Code : doc.Text;

                    string? dir = Path.GetDirectoryName(absPath);
                    if (!string.IsNullOrEmpty(dir))
                    {
                        FormDesignParser.ResolveControlPictures(model, dir);
                    }

                    if (!string.IsNullOrWhiteSpace(model.SourceCode))
                    {
                        model.ExposedProperties = UserControlPropertyExtractor.ExtractProperties(model.SourceCode);
                    }

                    IntelliSense.VbControlMemberCatalog.RegisterUserControl(model.Name, Name, model.ExposedProperties);
                    if (!string.Equals(item.Name, model.Name, StringComparison.OrdinalIgnoreCase))
                    {
                        IntelliSense.VbControlMemberCatalog.RegisterUserControl(item.Name, Name, model.ExposedProperties);
                    }

                    _cachedUserControlModels[key] = model;
                    return model;
                }
            }
            catch
            {
                // Fallback silencioso si no se puede leer
            }
        }

        return null;
    }

    /// <summary>
    /// Invalida la cachÃ© del modelo visual de un UserControl (por ejemplo cuando se guardan cambios en el editor).
    /// </summary>
    public void InvalidateUserControlCache(string? keyOrPath = null)
    {
        if (string.IsNullOrEmpty(keyOrPath))
        {
            _cachedUserControlModels.Clear();
            FormDesignParser.InvalidateUserControlCache();
        }
        else
        {
            _cachedUserControlModels.Remove(keyOrPath);
        }
    }

    /// <summary>
    /// Determina si un formulario es el objeto de inicio (Startup) del proyecto.
    /// </summary>
    public bool IsStartupForm(ProjectItem item)
    {
        if (item == null || item.Type != ProjectItemType.Form || string.IsNullOrWhiteSpace(Startup))
        {
            return false;
        }

        string cleanStartup = Startup.Trim().Trim('"');
        string fileStem = Path.GetFileNameWithoutExtension(item.RelativePath);
        return string.Equals(cleanStartup, item.Name, StringComparison.OrdinalIgnoreCase) ||
               (!string.IsNullOrEmpty(fileStem) && string.Equals(cleanStartup, fileStem, StringComparison.OrdinalIgnoreCase));
    }

    /// <summary>
    /// Establece el objeto de inicio (Startup) en memoria y lo persiste en el archivo .vbp.
    /// </summary>
    public bool SetStartupObject(string startupName)
    {
        Startup = startupName?.Trim().Trim('"') ?? string.Empty;
        Settings["Startup"] = Startup;

        if (string.IsNullOrWhiteSpace(ProjectFilePath) || !File.Exists(ProjectFilePath))
        {
            return true;
        }

        try
        {
            var enc = System.Text.Encoding.GetEncoding(1252);
            var lines = File.ReadAllLines(ProjectFilePath, enc).ToList();
            string newLine = string.IsNullOrEmpty(Startup) ? "Startup=\"(None)\"" : $"Startup=\"{Startup}\"";
            bool replaced = false;

            for (int i = 0; i < lines.Count; i++)
            {
                if (lines[i].TrimStart().StartsWith("Startup=", StringComparison.OrdinalIgnoreCase))
                {
                    lines[i] = newLine;
                    replaced = true;
                    break;
                }
            }

            if (!replaced)
            {
                lines.Add(newLine);
            }

            RawLines.Clear();
            RawLines.AddRange(lines);
            File.WriteAllLines(ProjectFilePath, lines, enc);
            return true;
        }
        catch
        {
            return false;
        }
    }

    /// <summary>
    /// Persiste los metadatos de versión, título y nombre de salida en el archivo .vbp en disco (Windows-1252).
    /// </summary>
    public bool SaveMetadataToVbpFile()
    {
        if (string.IsNullOrWhiteSpace(ProjectFilePath) || !File.Exists(ProjectFilePath))
        {
            return false;
        }

        try
        {
            var enc = System.Text.Encoding.GetEncoding(1252);
            var lines = File.ReadAllLines(ProjectFilePath, enc).ToList();

            static void UpsertKey(List<string> targetLines, string key, string formattedValue, bool appendIfMissing)
            {
                string prefix = key + "=";
                for (int i = 0; i < targetLines.Count; i++)
                {
                    if (targetLines[i].TrimStart().StartsWith(prefix, StringComparison.OrdinalIgnoreCase))
                    {
                        targetLines[i] = $"{key}={formattedValue}";
                        return;
                    }
                }

                if (appendIfMissing)
                {
                    targetLines.Add($"{key}={formattedValue}");
                }
            }

            UpsertKey(lines, "Title", $"\"{Title}\"", appendIfMissing: !string.IsNullOrWhiteSpace(Title));
            if (!string.IsNullOrWhiteSpace(ExeName32))
            {
                UpsertKey(lines, "ExeName32", $"\"{ExeName32}\"", appendIfMissing: true);
            }
            UpsertKey(lines, "MajorVer", MajorVer.ToString(), appendIfMissing: true);
            UpsertKey(lines, "MinorVer", MinorVer.ToString(), appendIfMissing: true);
            UpsertKey(lines, "RevisionVer", RevisionVer.ToString(), appendIfMissing: true);
            UpsertKey(lines, "AutoIncrementVer", AutoIncrementVer ? "1" : "0", appendIfMissing: true);
            UpsertKey(lines, "VersionFileDescription", $"\"{FileDescription}\"", appendIfMissing: !string.IsNullOrWhiteSpace(FileDescription));
            UpsertKey(lines, "VersionCompanyName", $"\"{CompanyName}\"", appendIfMissing: !string.IsNullOrWhiteSpace(CompanyName));
            UpsertKey(lines, "VersionLegalCopyright", $"\"{LegalCopyright}\"", appendIfMissing: !string.IsNullOrWhiteSpace(LegalCopyright));

            RawLines.Clear();
            RawLines.AddRange(lines);
            File.WriteAllLines(ProjectFilePath, lines, enc);
            return true;
        }
        catch
        {
            return false;
        }
    }

    /// <summary>
    /// Quita un elemento del proyecto (Formulario, Módulo, Clase, UserControl, PropertyPage, ActiveXControl o Reference)
    /// tanto de la estructura en memoria como del archivo .vbp en disco.
    /// </summary>
    public bool RemoveProjectItem(ProjectItem item)
    {
        if (item == null) return false;

        if (item.Type == ProjectItemType.ActiveXControl)
        {
            if (!string.IsNullOrEmpty(item.Name)) RemoveActiveXControl(item.Name);
            if (!string.IsNullOrEmpty(item.Guid)) RemoveActiveXControl(item.Guid);
            if (!string.IsNullOrEmpty(item.AbsolutePath)) RemoveActiveXControl(item.AbsolutePath);
            if (!string.IsNullOrEmpty(item.RelativePath)) RemoveActiveXControl(item.RelativePath);
        }
        else if (item.Type == ProjectItemType.Reference)
        {
            if (!string.IsNullOrEmpty(item.Guid)) RemoveReference(item.Guid);
            if (!string.IsNullOrEmpty(item.AbsolutePath)) RemoveReference(item.AbsolutePath);
            Items.Remove(item);
        }
        else
        {
            bool wasStartup = IsStartupForm(item);
            Items.Remove(item);

            if (item.Type == ProjectItemType.UserControl)
            {
                InvalidateUserControlCache(item.AbsolutePath);
            }

            if (wasStartup)
            {
                var nextForm = Forms.FirstOrDefault();
                bool hasSubMain = Modules.Any(m =>
                {
                    if (!m.FileExists || string.IsNullOrEmpty(m.AbsolutePath)) return false;
                    try
                    {
                        string txt = File.ReadAllText(m.AbsolutePath, System.Text.Encoding.GetEncoding(1252));
                        return txt.Contains("Sub Main", StringComparison.OrdinalIgnoreCase);
                    }
                    catch { return false; }
                });

                Startup = nextForm != null ? nextForm.Name : (hasSubMain ? "Sub Main" : string.Empty);
                Settings["Startup"] = Startup;
            }
        }

        return RemoveDirectiveFromVbpFile(item.Type, item.RawLine, item.RelativePath, item.Name, item.Guid);
    }

    /// <summary>
    /// Quita una referencia COM / Librería del proyecto en memoria y del archivo .vbp en disco.
    /// </summary>
    public bool RemoveProjectReference(ProjectReference reference)
    {
        if (reference == null) return false;

        if (!string.IsNullOrEmpty(reference.Guid))
        {
            RemoveReference(reference.Guid);
        }
        if (!string.IsNullOrEmpty(reference.FilePath))
        {
            RemoveReference(reference.FilePath);
        }
        References.Remove(reference);

        return RemoveDirectiveFromVbpFile(
            ProjectItemType.Reference,
            reference.RawLine,
            reference.FilePath,
            reference.Description,
            reference.Guid);
    }

    private bool RemoveDirectiveFromVbpFile(
        ProjectItemType itemType,
        string? rawLine,
        string? relativeOrFilePath,
        string? itemName,
        string? guid)
    {
        if (string.IsNullOrWhiteSpace(ProjectFilePath) || !File.Exists(ProjectFilePath))
        {
            if (!string.IsNullOrWhiteSpace(rawLine))
            {
                RawLines.RemoveAll(l => string.Equals(l.Trim(), rawLine.Trim(), StringComparison.OrdinalIgnoreCase));
            }
            return true;
        }

        try
        {
            var enc = System.Text.Encoding.GetEncoding(1252);
            var lines = File.ReadAllLines(ProjectFilePath, enc).ToList();
            string cleanGuid = guid?.Trim('{', '}') ?? string.Empty;
            string fileName = !string.IsNullOrWhiteSpace(relativeOrFilePath) ? Path.GetFileName(relativeOrFilePath) : string.Empty;
            string expectedPrefix = itemType switch
            {
                ProjectItemType.Form => "Form=",
                ProjectItemType.Module => "Module=",
                ProjectItemType.Class => "Class=",
                ProjectItemType.UserControl => "UserControl=",
                ProjectItemType.PropertyPage => "PropertyPage=",
                ProjectItemType.UserDocument => "UserDocument=",
                ProjectItemType.Designer => "Designer=",
                ProjectItemType.ActiveXControl => "Object=",
                ProjectItemType.Reference => "Reference=",
                _ => string.Empty
            };

            bool removedAny = false;

            if (!string.IsNullOrWhiteSpace(rawLine))
            {
                int idx = lines.FindIndex(l => string.Equals(l.Trim(), rawLine.Trim(), StringComparison.OrdinalIgnoreCase));
                if (idx >= 0)
                {
                    lines.RemoveAt(idx);
                    removedAny = true;
                }
            }

            if (!removedAny && !string.IsNullOrEmpty(expectedPrefix))
            {
                for (int i = lines.Count - 1; i >= 0; i--)
                {
                    string trimmed = lines[i].Trim();
                    if (!trimmed.StartsWith(expectedPrefix, StringComparison.OrdinalIgnoreCase))
                        continue;

                    string rhs = trimmed[expectedPrefix.Length..].Trim();

                    bool matchByGuid = !string.IsNullOrEmpty(cleanGuid) &&
                                       rhs.Contains(cleanGuid, StringComparison.OrdinalIgnoreCase);

                    bool matchByRelPath = !string.IsNullOrEmpty(relativeOrFilePath) &&
                                          (string.Equals(rhs.Trim('"'), relativeOrFilePath, StringComparison.OrdinalIgnoreCase) ||
                                           rhs.EndsWith($"; {relativeOrFilePath}", StringComparison.OrdinalIgnoreCase) ||
                                           rhs.EndsWith($";{relativeOrFilePath}", StringComparison.OrdinalIgnoreCase));

                    bool matchByFileName = !string.IsNullOrEmpty(fileName) &&
                                           (string.Equals(rhs.Trim('"'), fileName, StringComparison.OrdinalIgnoreCase) ||
                                            rhs.EndsWith($"\\{fileName}", StringComparison.OrdinalIgnoreCase) ||
                                            rhs.EndsWith($"; {fileName}", StringComparison.OrdinalIgnoreCase) ||
                                            rhs.EndsWith($";{fileName}", StringComparison.OrdinalIgnoreCase) ||
                                            (itemType == ProjectItemType.Reference && rhs.Contains($"#{fileName}#", StringComparison.OrdinalIgnoreCase)));

                    if (matchByGuid || matchByRelPath || matchByFileName)
                    {
                        lines.RemoveAt(i);
                        removedAny = true;
                        break;
                    }
                }
            }

            for (int i = 0; i < lines.Count; i++)
            {
                if (lines[i].TrimStart().StartsWith("Startup=", StringComparison.OrdinalIgnoreCase))
                {
                    string desiredStartup = string.IsNullOrEmpty(Startup) ? "Startup=\"(None)\"" : $"Startup=\"{Startup}\"";
                    lines[i] = desiredStartup;
                    break;
                }
            }

            RawLines.Clear();
            RawLines.AddRange(lines);
            File.WriteAllLines(ProjectFilePath, lines, enc);
            return removedAny;
        }
        catch
        {
            return false;
        }
    }
}

