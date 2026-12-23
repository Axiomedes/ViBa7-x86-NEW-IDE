using System;

namespace ViBa7.ProjectModel.Vbp;

public class ProjectReference
{
    public string RawLine { get; set; } = string.Empty;
    public string Guid { get; set; } = string.Empty;
    public string MajorVersion { get; set; } = "1";
    public string MinorVersion { get; set; } = "0";
    public string Lcid { get; set; } = "0";
    public string FilePath { get; set; } = string.Empty;
    public string Description { get; set; } = string.Empty;
    public VB6Project? ContainingProject { get; set; }

    public string DisplayTitle => string.IsNullOrWhiteSpace(Description)
        ? (!string.IsNullOrWhiteSpace(FilePath) ? FilePath : Guid)
        : Description;

    /// <summary>
    /// Indica si esta referencia corresponde a una biblioteca base intrínseca de VB6 (VBA / stdole2)
    /// cuya eliminación suele no ser deseada salvo confirmación explícita.
    /// </summary>
    public bool IsCoreRuntimeReference
    {
        get
        {
            string cleanGuid = Guid.Trim('{', '}');
            // stdole2.tlb ({00020430-0000-0000-C000-000000000046}) o VBA ({000204EF-0000-0000-C000-000000000046})
            return string.Equals(cleanGuid, "00020430-0000-0000-C000-000000000046", StringComparison.OrdinalIgnoreCase) ||
                   string.Equals(cleanGuid, "000204EF-0000-0000-C000-000000000046", StringComparison.OrdinalIgnoreCase);
        }
    }
}
