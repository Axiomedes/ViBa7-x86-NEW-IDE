using System;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Text;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using Microsoft.Win32;
using ICSharpCode.AvalonEdit;
using ViBa7.IDE.CodeBuilders;
using ViBa7.IDE.Designer;
using ViBa7.IDE.Dialogs;
using ViBa7.IDE.Editor;
using ViBa7.IDE.Logging;
using ViBa7.IDE.Settings;
using ViBa7.ProjectModel.ActiveX;
using ViBa7.ProjectModel.Analysis;
using ViBa7.ProjectModel.CodeBuilders;
using ViBa7.ProjectModel.Designers;
using ViBa7.ProjectModel.Documents;
using ViBa7.ProjectModel.ErrorHandling;
using ViBa7.ProjectModel.Formatting;
using ViBa7.ProjectModel.IntelliSense;
using ViBa7.IDE.Execution;
using ViBa7.ProjectModel.Execution;
using ViBa7.ProjectModel.Navigation;
using ViBa7.ProjectModel.Compilation;
using ViBa7.ProjectModel.Settings;
using ViBa7.ProjectModel.Vbp;

namespace ViBa7.IDE;

public partial class MainWindow : Window
{
    private readonly AppSettings _settings;
    private VB6Project? _currentProject;
    private VB6ProjectGroup? _currentProjectGroup;
    private LiveExecutionHost? _liveExecutionHost;
    private LiveFormWindow? _liveFormWindow;
    private CodeMapWindow? _floatingCodeMapWindow;

    public EditorTabItem? ActiveTab => DocumentsTabControl.SelectedItem as EditorTabItem;
    public TextEditor? ActiveEditor => ActiveTab?.Editor;

    public MainWindow()
    {
        InitializeComponent();
        _settings = AppSettings.Load();

        Loaded += MainWindow_Loaded;
        Closing += MainWindow_Closing;
        DocumentsTabControl.SelectionChanged += DocumentsTabControl_SelectionChanged;

        // Suscribirse al stream de log en tiempo real
        AppLogger.LogMessageReceived += OnLogMessageReceived;

        // Mantener sincronizados los breakpoints activos con el host de ejecución interactiva
        BreakpointManager.Instance.BreakpointsChanged += OnGlobalBreakpointsChanged;

        Title = $"{AppVersion.AppTitle} v{AppVersion.VersionString} - Entorno de Desarrollo ViBa7 (Compatibilidad con VB6)";
        UpdateDocumentsVisibility();
    }

    private void OnLogMessageReceived(string logEntry)
    {
        Dispatcher.Invoke(() =>
        {
            if (TxtOutputLog.Text.Length > 100000)
            {
                TxtOutputLog.Text = TxtOutputLog.Text[^50000..];
            }
            TxtOutputLog.AppendText(logEntry + Environment.NewLine);
            TxtOutputLog.ScrollToEnd();
        });
    }

    private void MainWindow_Loaded(object sender, RoutedEventArgs e)
    {
        // Restaurar posiciÃ³n y tamaÃ±o de ventana
        if (_settings.WindowWidth > 200) Width = _settings.WindowWidth;
        if (_settings.WindowHeight > 200) Height = _settings.WindowHeight;
        if (_settings.WindowLeft >= 0) Left = _settings.WindowLeft;
        if (_settings.WindowTop >= 0) Top = _settings.WindowTop;
        if (_settings.IsMaximized) WindowState = WindowState.Maximized;

        // Restaurar estado de paneles clÃ¡sicos VB6
        MenuToggleToolbox.IsChecked = _settings.ShowToolbox;
        ColToolbox.Width = _settings.ShowToolbox ? new GridLength(_settings.ToolboxWidth) : new GridLength(0);

        MenuToggleProjectExplorer.IsChecked = _settings.ShowProjectExplorer;
        ColProjectExplorer.Width = _settings.ShowProjectExplorer ? new GridLength(_settings.ProjectExplorerWidth) : new GridLength(0);

        MenuToggleProperties.IsChecked = _settings.ShowProperties;
        RowProperties.Height = _settings.ShowProperties ? new GridLength(_settings.PropertiesHeight) : new GridLength(0);
        RowPropertiesSplitter.Height = _settings.ShowProperties ? new GridLength(4) : new GridLength(0);

        MainCodeMapPanel.RequestClose += () => SetCodeMapVisibility(false);
        MainCodeMapPanel.RequestToggleFloat += ToggleFloatingCodeMapWindow;
        SetCodeMapVisibility(_settings.ShowCodeMap);

        MenuToggleOutput.IsChecked = _settings.ShowOutputPanel;
        SetOutputPanelVisibility(_settings.ShowOutputPanel);

        // Inicializar integraciÃ³n de paneles de diseÃ±o visual
        InitializeDesignerPanels();

        // Restaurar estado de Funciones Avanzadas VB7
        MenuToggleLineHighlight.IsChecked = _settings.EnableCurrentLineHighlight;
        BtnToolbarToggleLineHighlight.IsChecked = _settings.EnableCurrentLineHighlight;
        MenuToggleBranchLines.IsChecked = _settings.EnableBranchLines;
        BtnToolbarToggleBranchLines.IsChecked = _settings.EnableBranchLines;
        MenuToggleEndOfLineDetails.IsChecked = _settings.EnableEndOfLineDetails;
        BtnToolbarToggleEndOfLineDetails.IsChecked = _settings.EnableEndOfLineDetails;

        UpdateExplorerModeUI();

        PreviewKeyDown += MainWindow_PreviewKeyDown;

        UpdateRecentMenus();

        AppLogger.Info("Ventana principal cargada correctamente.");
    }

    private void MainWindow_Closing(object? sender, System.ComponentModel.CancelEventArgs e)
    {
        // Verificar si hay documentos con cambios pendientes
        foreach (var item in DocumentsTabControl.Items)
        {
            if (item is EditorTabItem tab && tab.Document.IsDirty)
            {
                var response = MessageBox.Show(
                    $"Â¿Deseas guardar los cambios en '{tab.Document.DisplayName}' antes de salir?",
                    "Cambios pendientes",
                    MessageBoxButton.YesNoCancel,
                    MessageBoxImage.Question);

                if (response == MessageBoxResult.Cancel)
                {
                    e.Cancel = true;
                    return;
                }

                if (response == MessageBoxResult.Yes)
                {
                    var result = tab.Save(_settings.CreateBackupBeforeSave);
                    if (result.Status != SaveStatus.Success && result.Status != SaveStatus.NotModified)
                    {
                        MessageBox.Show(result.Message, "Error al guardar", MessageBoxButton.OK, MessageBoxImage.Error);
                        e.Cancel = true;
                        return;
                    }
                }
            }
        }

        // Guardar configuraciÃ³n de ventana y paneles
        _settings.IsMaximized = WindowState == WindowState.Maximized;
        if (WindowState == WindowState.Normal)
        {
            _settings.WindowWidth = Width;
            _settings.WindowHeight = Height;
            _settings.WindowLeft = Left;
            _settings.WindowTop = Top;
        }

        _settings.ShowToolbox = MenuToggleToolbox.IsChecked;
        if (ColToolbox.Width.Value > 30)
        {
            _settings.ToolboxWidth = ColToolbox.Width.Value;
        }

        _settings.ShowProjectExplorer = MenuToggleProjectExplorer.IsChecked;
        if (ColProjectExplorer.Width.Value > 50)
        {
            _settings.ProjectExplorerWidth = ColProjectExplorer.Width.Value;
        }

        _settings.ShowProperties = MenuToggleProperties.IsChecked;
        if (RowProperties.Height.Value > 50)
        {
            _settings.PropertiesHeight = RowProperties.Height.Value;
        }

        _settings.ShowCodeMap = MenuToggleCodeMap.IsChecked || _floatingCodeMapWindow != null;
        if (ColCodeMap.Width.Value > 60)
        {
            _settings.CodeMapWidth = ColCodeMap.Width.Value;
        }
        if (_floatingCodeMapWindow != null)
        {
            var floatWin = _floatingCodeMapWindow;
            _floatingCodeMapWindow = null;
            try { floatWin.Close(); } catch { }
        }

        _settings.ShowOutputPanel = MenuToggleOutput.IsChecked;
        if (RowOutput.Height.Value > 30)
        {
            _settings.OutputPanelHeight = RowOutput.Height.Value;
        }

        _settings.Save();
        AppLogger.Info("ConfiguraciÃ³n guardada.");
    }

    private void UpdateRecentMenus()
    {
        // Actualizar menÃº de proyectos recientes
        MenuRecentProjects.Items.Clear();
        if (_settings.RecentProjects.Count == 0)
        {
            MenuRecentProjects.Items.Add(new MenuItem { Header = "(VacÃ­o)", IsEnabled = false });
        }
        else
        {
            foreach (var prj in _settings.RecentProjects)
            {
                var mi = new MenuItem { Header = Path.GetFileName(prj), ToolTip = prj };
                mi.Click += (_, _) => LoadProject(prj);
                MenuRecentProjects.Items.Add(mi);
            }
        }

        // Actualizar menÃº de archivos recientes
        MenuRecentFiles.Items.Clear();
        if (_settings.RecentFiles.Count == 0)
        {
            MenuRecentFiles.Items.Add(new MenuItem { Header = "(VacÃ­o)", IsEnabled = false });
        }
        else
        {
            foreach (var file in _settings.RecentFiles)
            {
                var mi = new MenuItem { Header = Path.GetFileName(file), ToolTip = file };
                mi.Click += (_, _) => OpenFile(file);
                MenuRecentFiles.Items.Add(mi);
            }
        }
    }

    private void DocumentsTabControl_SelectionChanged(object sender, SelectionChangedEventArgs e)
    {
        UpdateStatusFromActiveTab();
        SyncDesignerPanelsWithActiveTab();
        SyncCodeMapWithActiveTab();
        UpdateRemoveProjectItemUIState();
    }

    private void UpdateStatusFromActiveTab()
    {
        if (ActiveTab != null)
        {
            int line = ActiveTab.Editor.TextArea.Caret.Line;
            int col = ActiveTab.Editor.TextArea.Caret.Column;
            SetLineCol(line, col);

            string encName = ActiveTab.Document.Encoding.EncodingName;
            string bomInfo = ActiveTab.Document.HasByteOrderMark ? " (BOM)" : "";
            string nl = ActiveTab.Document.NewLineConvention.ToString().ToUpperInvariant();
            SetEncodingInfo($"{encName}{bomInfo}", nl);
            SetStatusMessage($"Documento activo: {ActiveTab.Document.DisplayName}");
        }
        else
        {
            SetLineCol(1, 1);
            SetEncodingInfo("Windows-1252 (ANSI)", "CRLF");
            SetStatusMessage("Listo");
        }
    }

    private void InitializeDesignerPanels()
    {
        // Resolver de modelos visuales para UserControls del proyecto actual o grupo (.vbg)
        FormDesignModel? ResolveUcModel(string typeName)
        {
            if (string.IsNullOrWhiteSpace(typeName)) return null;
            string shortName = typeName;
            int dotIdx = typeName.LastIndexOf('.');
            if (dotIdx >= 0 && dotIdx < typeName.Length - 1)
                shortName = typeName[(dotIdx + 1)..];

            // 1. Buscar primero en pestañas .ctl abiertas (para reflejar cambios en vivo de código/diseño)
            foreach (var item in DocumentsTabControl.Items)
            {
                if (item is EditorTabItem tab && tab.DesignModel != null && tab.DesignModel.IsUserControl)
                {
                    if (string.Equals(tab.DesignModel.Name, shortName, StringComparison.OrdinalIgnoreCase) ||
                        string.Equals(tab.TitleWithoutExtension, shortName, StringComparison.OrdinalIgnoreCase))
                    {
                        tab.DesignModel.SourceCode = tab.Editor.Text ?? tab.Document.Text ?? string.Empty;
                        return tab.DesignModel;
                    }
                }
            }

            // 2. Buscar en el grupo de proyectos (.vbg) o proyecto actual (.vbp)
            var model = _currentProjectGroup?.GetUserControlDesignModel(typeName)
                        ?? _currentProject?.GetUserControlDesignModel(typeName);
            if (model != null) return model;

            // 3. Buscar archivos .ctl en el directorio del documento activo o proyecto
            string? activeFile = ActiveTab?.Document.FilePath;
            if (!string.IsNullOrWhiteSpace(activeFile))
            {
                string? activeDir = Path.GetDirectoryName(activeFile);
                if (!string.IsNullOrWhiteSpace(activeDir))
                {
                    model = FormDesignParser.TryResolveUserControlFromDirectory(typeName, activeDir);
                    if (model != null) return model;
                }
            }

            return null;
        }

        ControlVisualRenderer.UserControlModelResolver = ResolveUcModel;
        FormDesignerControl.IsUserControlContainerResolver = (typeName) => ResolveUcModel(typeName)?.ControlContainer ?? false;
        DesignerPropertyFactory.UserControlPropertiesResolver = (typeName) => ResolveUcModel(typeName)?.ExposedProperties;
        FormDesignParser.ControlResolutionChecker = (typeName) => ResolveUcModel(typeName) != null;



        // Enlazar eventos de Toolbox global al diseÃ±ador activo
        MainToolboxPanel.ToolSelected += typeName =>
        {
            if (ActiveTab?.DesignSurface != null && ActiveTab.IsDesignerActive)
            {
                ActiveTab.DesignSurface.ActiveCreationTool = typeName;
            }
        };

        MainToolboxPanel.ToolDoubleClicked += typeName =>
        {
            if (ActiveTab?.DesignSurface != null && ActiveTab.IsDesignerActive)
            {
                ActiveTab.DesignSurface.CreateControlInCenter(typeName);
            }
        };

        // Enlazar eventos de PropertyGrid global
        MainPropertyGridPanel.ObjectSelected += ctrl =>
        {
            if (ActiveTab?.DesignSurface != null && ActiveTab.IsDesignerActive)
            {
                ActiveTab.DesignSurface.SelectControl(ctrl);
            }
        };

        MainPropertyGridPanel.ControlRenamed += (ctrl, oldName, newName) =>
        {
            ActiveTab?.RenameControlInCode(oldName, newName);
        };

        MainPropertyGridPanel.ModelChanged += () =>
        {
            if (ActiveTab?.DesignSurface != null && ActiveTab.DesignModel != null)
            {
                ActiveTab.Document.Header = FormDesignSerializer.Serialize(ActiveTab.DesignModel);
                ActiveTab.Document.IsDirty = true;
                ActiveTab.DesignSurface.RefreshVisuals();
            }
        };

        MainPropertyGridPanel.VisualResolver = ctrl => ActiveTab?.DesignSurface?.GetVisualForControl(ctrl);
    }

    private void SyncDesignerPanelsWithActiveTab()
    {
        if (ActiveTab?.DesignSurface != null && ActiveTab.DesignModel != null)
        {
            var surface = ActiveTab.DesignSurface;
            var model = ActiveTab.DesignModel;

            MainPropertyGridPanel.BindModel(model, surface.SelectedControl, ActiveTab?.Document?.FilePath);

            // Suscribir eventos del diseÃ±ador de esta pestaÃ±a
            surface.SelectionChanged += selList =>
            {
                if (ActiveTab?.DesignSurface == surface)
                {
                    if (selList.Count == 0)
                        MainPropertyGridPanel.SelectForm();
                    else
                        MainPropertyGridPanel.SelectControl(selList.LastOrDefault());
                }
            };

            surface.ControlAdded += ctrl =>
            {
                if (ActiveTab?.DesignSurface == surface)
                {
                    MainPropertyGridPanel.RefreshObjectList();
                    MainPropertyGridPanel.SelectControl(ctrl);
                }
            };

            surface.ControlDeleted += ctrl =>
            {
                if (ActiveTab?.DesignSurface == surface)
                {
                    MainPropertyGridPanel.RefreshObjectList();
                    MainPropertyGridPanel.SelectForm();
                }
            };

            surface.ModelModified += () =>
            {
                if (ActiveTab?.DesignSurface == surface)
                {
                    MainPropertyGridPanel.RefreshCurrentProperties();
                }
            };

            surface.ToolCreationFinished += () =>
            {
                MainToolboxPanel.ResetToPointer();
            };
        }
        else
        {
            MainPropertyGridPanel.ClearModel();
            MainToolboxPanel.ResetToPointer();
        }

        // Sincronizar estado de habilitación de herramientas en la Caja de Herramientas
        MainToolboxPanel.EnableAllTools();
        if (ActiveTab?.Document?.FilePath?.EndsWith(".ctl", StringComparison.OrdinalIgnoreCase) == true)
        {
            string activeUcName = Path.GetFileNameWithoutExtension(ActiveTab.Document.FilePath);
            MainToolboxPanel.SetToolEnabled(activeUcName, false);
        }
    }

    private void UpdateDocumentsVisibility()
    {
        if (DocumentsTabControl.Items.Count == 0)
        {
            EmptyDocsNotice.Visibility = Visibility.Visible;
            DocumentsTabControl.Visibility = Visibility.Collapsed;
        }
        else
        {
            EmptyDocsNotice.Visibility = Visibility.Collapsed;
            DocumentsTabControl.Visibility = Visibility.Visible;
        }
    }

    public void SetStatusMessage(string message) => TxtStatusMessage.Text = message;
    public void SetLineCol(int line, int col) => TxtStatusLineCol.Text = $"Ln {line}, Col {col}";
    public void SetEncodingInfo(string encoding, string lineEnding) => TxtStatusEncoding.Text = $"{encoding} | {lineEnding}";

    public EditorTabItem? OpenFile(string filePath)
    {
        try
        {
            string fullPath = Path.GetFullPath(filePath);

            // Evitar abrir duplicados para la misma ruta canÃ³nica
            foreach (var item in DocumentsTabControl.Items)
            {
                if (item is EditorTabItem openTab &&
                    string.Equals(Path.GetFullPath(openTab.Document.FilePath), fullPath, StringComparison.OrdinalIgnoreCase))
                {
                    DocumentsTabControl.SelectedItem = openTab;
                    UpdateStatusFromActiveTab();
                    return openTab;
                }
            }

            var doc = SafeFileStorage.LoadDocument(fullPath);
            var tabItem = new EditorTabItem(doc, _settings);

            tabItem.CaretPositionChanged += (line, col) =>
            {
                if (DocumentsTabControl.SelectedItem == tabItem)
                {
                    SetLineCol(line, col);
                }
            };

            tabItem.ViewModeChanged += isDesigner =>
            {
                SyncDesignerPanelsWithActiveTab();
            };

            DocumentsTabControl.Items.Add(tabItem);
            DocumentsTabControl.SelectedItem = tabItem;

            _settings.AddRecentFile(fullPath);
            UpdateRecentMenus();

            UpdateDocumentsVisibility();
            UpdateStatusFromActiveTab();
            AppLogger.Info($"Archivo abierto: {fullPath}");
            return tabItem;
        }
        catch (Exception ex)
        {
            AppLogger.Error($"Error al abrir el archivo {filePath}", ex);
            MessageBox.Show($"No se pudo abrir el archivo:\n\n{ex.Message}", "Error al abrir archivo", MessageBoxButton.OK, MessageBoxImage.Error);
            return null;
        }
    }

    public bool CloseTab(EditorTabItem tab)
    {
        if (tab.Document.IsDirty)
        {
            var response = MessageBox.Show(
                $"Â¿Deseas guardar los cambios en '{tab.Document.DisplayName}' antes de cerrar?",
                "Cambios pendientes",
                MessageBoxButton.YesNoCancel,
                MessageBoxImage.Question);

            if (response == MessageBoxResult.Cancel) return false;

            if (response == MessageBoxResult.Yes)
            {
                var result = tab.Save(_settings.CreateBackupBeforeSave);
                if (result.Status != SaveStatus.Success && result.Status != SaveStatus.NotModified)
                {
                    MessageBox.Show(result.Message, "Error al guardar", MessageBoxButton.OK, MessageBoxImage.Error);
                    return false;
                }
            }
        }

        int index = DocumentsTabControl.Items.IndexOf(tab);
        DocumentsTabControl.Items.Remove(tab);

        if (DocumentsTabControl.Items.Count > 0)
        {
            int nextIndex = Math.Min(index, DocumentsTabControl.Items.Count - 1);
            DocumentsTabControl.SelectedIndex = Math.Max(0, nextIndex);
        }
        else
        {
            DocumentsTabControl.SelectedItem = null;
        }

        UpdateDocumentsVisibility();
        UpdateStatusFromActiveTab();
        SyncDesignerPanelsWithActiveTab();
        SyncCodeMapWithActiveTab();
        UpdateRemoveProjectItemUIState();
        return true;
    }

    public bool CloseAllDocuments()
    {
        var tabs = DocumentsTabControl.Items.OfType<EditorTabItem>().ToList();
        foreach (var tab in tabs)
        {
            if (!CloseTab(tab))
            {
                return false; // El usuario cancelÃ³
            }
        }
        return true;
    }

    public void CloseProjectAndAllDocuments()
    {
        if (!CloseAllDocuments()) return;

        _currentProject = null;
        _currentProjectGroup = null;

        if (MenuSaveProjectGroup != null) MenuSaveProjectGroup.Visibility = Visibility.Collapsed;
        if (MenuSetStartupProject != null) MenuSetStartupProject.Visibility = Visibility.Collapsed;
        if (SepGroupOptions != null) SepGroupOptions.Visibility = Visibility.Collapsed;

        ProjectTreeView.Items.Clear();
        RefreshProjectTree();
        UpdateRemoveProjectItemUIState();

        MainPropertyGridPanel.ClearModel();
        ControlToolboxRegistry.UnregisterUserControlTools();
        MainToolboxPanel.ReloadTools();
        MainToolboxPanel.ResetToPointer();

        Title = $"{AppVersion.AppTitle} v{AppVersion.VersionString} - Entorno de Desarrollo ViBa7 (Compatibilidad con VB6)";
        SetStatusMessage("Proyecto y documentos cerrados.");
        AppLogger.Info("Proyecto y todos los documentos cerrados.");
    }

    #region Project Handling (Milestone 5 & VBG Groups)
    public void LoadProject(string filePath)
    {
        string ext = Path.GetExtension(filePath);
        if (string.Equals(ext, ".vbg", StringComparison.OrdinalIgnoreCase))
        {
            LoadProjectGroup(filePath);
        }
        else
        {
            LoadSingleProject(filePath);
        }
    }

    public void LoadProjectGroup(string vbgFilePath)
    {
        try
        {
            var group = VbgParser.Parse(vbgFilePath);
            _currentProjectGroup = group;
            _currentProject = group.PrimaryProject ?? group.Projects.FirstOrDefault();

            foreach (var p in group.Projects)
            {
                LoadProjectActiveXComponents(p);
            }
            ControlToolboxRegistry.RegisterUserControlTools(group);
            MainToolboxPanel.ReloadTools();

            if (MenuSaveProjectGroup != null) MenuSaveProjectGroup.Visibility = Visibility.Visible;
            if (MenuSetStartupProject != null) MenuSetStartupProject.Visibility = Visibility.Visible;
            if (SepGroupOptions != null) SepGroupOptions.Visibility = Visibility.Visible;

            RefreshProjectTree();
            string primaryName = group.PrimaryProject?.Name ?? "Sin definir";
            int secCount = group.SecondaryProjects.Count;
            SetStatusMessage($"Grupo de proyectos '{group.Name}' cargado: Principal '{primaryName}' (Inicio), {secCount} secundario(s) (subprocesos).");
            Title = $"{AppVersion.AppTitle} v{AppVersion.VersionString} - [Grupo: {group.Name}] Principal: {primaryName} ({Path.GetFileName(group.GroupFilePath)})";

            _settings.AddRecentProject(group.GroupFilePath);
            UpdateRecentMenus();

            AppLogger.Info($"Grupo de proyectos cargado: {group.GroupFilePath}");
        }
        catch (Exception ex)
        {
            AppLogger.Error($"Error al abrir el grupo de proyectos {vbgFilePath}", ex);
            MessageBox.Show($"Error al abrir el grupo de proyectos:\n\n{ex.Message}", "Error al abrir grupo de proyectos", MessageBoxButton.OK, MessageBoxImage.Error);
        }
    }

    public void LoadSingleProject(string vbpFilePath)
    {
        try
        {
            var project = VbpParser.Parse(vbpFilePath);
            _currentProject = project;
            _currentProjectGroup = null;

            if (MenuSaveProjectGroup != null) MenuSaveProjectGroup.Visibility = Visibility.Collapsed;
            if (MenuSetStartupProject != null) MenuSetStartupProject.Visibility = Visibility.Collapsed;
            if (SepGroupOptions != null) SepGroupOptions.Visibility = Visibility.Collapsed;

            LoadProjectActiveXComponents(project);
            ControlToolboxRegistry.RegisterUserControlTools(project);
            MainToolboxPanel.ReloadTools();

            RefreshProjectTree();
            SetStatusMessage($"Proyecto '{project.Name}' cargado exitosamente.");
            Title = $"{AppVersion.AppTitle} v{AppVersion.VersionString} - {project.Name} ({Path.GetFileName(project.ProjectFilePath)})";

            _settings.AddRecentProject(project.ProjectFilePath);
            UpdateRecentMenus();

            AppLogger.Info($"Proyecto cargado: {project.ProjectFilePath}");
        }
        catch (Exception ex)
        {
            AppLogger.Error($"Error al abrir el proyecto {vbpFilePath}", ex);
            MessageBox.Show($"Error al abrir el proyecto:\n\n{ex.Message}", "Error al abrir proyecto", MessageBoxButton.OK, MessageBoxImage.Error);
        }
    }

    public void RefreshProjectTree()
    {
        string filter = TxtProjectSearch?.Text.Trim() ?? "";

        if (_currentProjectGroup != null)
        {
            ProjectTreeView.Items.Clear();
            var groupRoot = new TreeViewItem
            {
                Header = BuildTreeHeader(
                    "Icon_ProjectGroup",
                    $"Grupo: {_currentProjectGroup.Name}",
                    Path.GetFileName(_currentProjectGroup.GroupFilePath),
                    badgeText: $"{_currentProjectGroup.Projects.Count} proy.",
                    badgeBgHex: "#EFE7F9",
                    badgeFgHex: "#5C2D91",
                    isBold: true),
                IsExpanded = true,
                Tag = _currentProjectGroup
            };

            var groupMenu = new ContextMenu();
            var mnuSaveGroup = new MenuItem
            {
                Header = "Guardar grupo de proyectos (.vbg)",
                Icon = CreateMenuIcon("Icon_SaveAll")
            };
            mnuSaveGroup.Click += (s, e) => MenuSaveProjectGroup_Click(s, e);
            groupMenu.Items.Add(mnuSaveGroup);
            groupRoot.ContextMenu = groupMenu;

            foreach (var project in _currentProjectGroup.Projects)
            {
                bool isStartup = _currentProjectGroup.IsPrimaryProject(project);
                var prjNode = CreateProjectNode(project, isStartup, filter, _settings.ProjectExplorerMode);
                if (prjNode != null)
                {
                    groupRoot.Items.Add(prjNode);
                }
            }

            if (groupRoot.Items.Count > 0)
            {
                ProjectTreeView.Items.Add(groupRoot);
            }
            else
            {
                ProjectTreeView.Items.Add(new TreeViewItem
                {
                    Header = "No se encontraron coincidencias para el filtro actual",
                    Foreground = Brushes.Gray,
                    FontStyle = FontStyles.Italic
                });
            }
        }
        else if (_currentProject != null)
        {
            ProjectTreeView.Items.Clear();
            var prjNode = CreateProjectNode(_currentProject, false, filter, _settings.ProjectExplorerMode);
            if (prjNode != null)
            {
                ProjectTreeView.Items.Add(prjNode);
            }
            else
            {
                ProjectTreeView.Items.Add(new TreeViewItem
                {
                    Header = "No se encontraron coincidencias para el filtro actual",
                    Foreground = Brushes.Gray,
                    FontStyle = FontStyles.Italic
                });
            }
        }
        else
        {
            ProjectTreeView.Items.Clear();
            ProjectTreeView.Items.Add(new TreeViewItem
            {
                Header = "Ningún proyecto abierto",
                IsSelected = true,
                Foreground = Brushes.Gray,
                FontStyle = FontStyles.Italic
            });
        }

        UpdateMakeExeMenuState();
        UpdateRemoveProjectItemUIState();
    }

    private Image? CreateMenuIcon(string resourceKey, double size = 14)
    {
        if (TryFindResource(resourceKey) is not ImageSource src)
            return null;

        var img = new Image
        {
            Source = src,
            Width = size,
            Height = size,
            VerticalAlignment = VerticalAlignment.Center
        };
        RenderOptions.SetBitmapScalingMode(img, BitmapScalingMode.HighQuality);
        return img;
    }

    private FrameworkElement BuildTreeHeader(
        string iconResourceKey,
        string primaryText,
        string? secondaryText = null,
        string? badgeText = null,
        string badgeBgHex = "#E6EEF8",
        string badgeFgHex = "#1E4B85",
        bool isBold = false,
        bool isMissing = false)
    {
        var panel = new StackPanel
        {
            Orientation = Orientation.Horizontal,
            VerticalAlignment = VerticalAlignment.Center
        };

        if (TryFindResource(iconResourceKey) is ImageSource iconSrc)
        {
            var img = new Image
            {
                Source = iconSrc,
                Width = 15,
                Height = 15,
                Margin = new Thickness(0, 0, 6, 0),
                VerticalAlignment = VerticalAlignment.Center,
                Opacity = isMissing ? 0.55 : 1.0
            };
            RenderOptions.SetBitmapScalingMode(img, BitmapScalingMode.HighQuality);
            panel.Children.Add(img);
        }

        var txtPrimary = new TextBlock
        {
            Text = primaryText,
            FontSize = 12,
            FontWeight = isBold ? FontWeights.SemiBold : FontWeights.Normal,
            Foreground = isMissing
                ? new SolidColorBrush(Color.FromRgb(196, 43, 28))
                : new SolidColorBrush(Color.FromRgb(22, 35, 52)),
            VerticalAlignment = VerticalAlignment.Center
        };
        panel.Children.Add(txtPrimary);

        if (!string.IsNullOrWhiteSpace(secondaryText))
        {
            panel.Children.Add(new TextBlock
            {
                Text = $" ({secondaryText})",
                FontSize = 11,
                Foreground = isMissing
                    ? new SolidColorBrush(Color.FromRgb(196, 43, 28))
                    : new SolidColorBrush(Color.FromRgb(115, 128, 145)),
                VerticalAlignment = VerticalAlignment.Center
            });
        }

        if (!string.IsNullOrWhiteSpace(badgeText))
        {
            Color bg = (Color)ColorConverter.ConvertFromString(badgeBgHex);
            Color fg = (Color)ColorConverter.ConvertFromString(badgeFgHex);
            var badge = new Border
            {
                Background = new SolidColorBrush(bg),
                CornerRadius = new CornerRadius(7),
                Padding = new Thickness(5, 0.5, 5, 1),
                Margin = new Thickness(6, 0, 0, 0),
                VerticalAlignment = VerticalAlignment.Center,
                Child = new TextBlock
                {
                    Text = badgeText,
                    FontSize = 9.5,
                    FontWeight = FontWeights.SemiBold,
                    Foreground = new SolidColorBrush(fg),
                    VerticalAlignment = VerticalAlignment.Center
                }
            };
            panel.Children.Add(badge);
        }

        return panel;
    }

    private TreeViewItem? CreateProjectNode(VB6Project project, bool isStartup, string filter, ProjectExplorerMode mode)
    {
        bool hasFilter = !string.IsNullOrEmpty(filter);
        string fileName = Path.GetFileName(project.ProjectFilePath);
        string? roleBadge = null;
        string badgeBg = "#E6EEF8";
        string badgeFg = "#1E4B85";
        string toolTipText;

        if (_currentProjectGroup != null)
        {
            if (isStartup)
            {
                roleBadge = "PRINCIPAL";
                badgeBg = "#DFF6DD";
                badgeFg = "#0E700E";
                toolTipText = $"Proyecto Principal (Inicio de ejecución)\nArchivo: {project.ProjectFilePath}\nTipo: {project.ProjectType}";
            }
            else
            {
                roleBadge = project.ProjectType.ToUpperInvariant();
                toolTipText = $"Proyecto Secundario (Subproceso)\nArchivo: {project.ProjectFilePath}\nTipo: {project.ProjectType}";
            }
        }
        else
        {
            roleBadge = project.ProjectType.ToUpperInvariant();
            toolTipText = $"Proyecto: {project.Name}\nArchivo: {project.ProjectFilePath}\nTipo: {project.ProjectType}\nInicio: {project.Startup}";
        }

        var rootItem = new TreeViewItem
        {
            Header = BuildTreeHeader(
                "Icon_ProjectNode",
                project.Name,
                fileName,
                badgeText: roleBadge,
                badgeBgHex: badgeBg,
                badgeFgHex: badgeFg,
                isBold: true),
            IsExpanded = true,
            ToolTip = toolTipText,
            Tag = project
        };

        var contextMenu = new ContextMenu();
        if (_currentProjectGroup != null)
        {
            var mnuSetStartup = new MenuItem
            {
                Header = isStartup ? "✓ Proyecto Principal (Inicio)" : "Establecer como proyecto principal (Inicio)",
                IsEnabled = !isStartup,
                FontWeight = isStartup ? FontWeights.SemiBold : FontWeights.Normal
            };
            mnuSetStartup.Click += (s, e) =>
            {
                _currentProjectGroup.SetPrimaryProject(project);
                _currentProject = project;
                RefreshProjectTree();
                UpdateMakeExeMenuState();
                SetStatusMessage($"'{project.Name}' establecido como Proyecto Principal (Inicio).");
            };
            contextMenu.Items.Add(mnuSetStartup);
            contextMenu.Items.Add(new Separator());
        }

        var mnuAddForm = new MenuItem { Header = "Agregar Formulario...", Icon = CreateMenuIcon("Icon_FileForm") };
        mnuAddForm.Click += (s, e) => { _currentProject = project; MenuNewForm_Click(s, e); };
        contextMenu.Items.Add(mnuAddForm);

        var mnuAddMod = new MenuItem { Header = "Agregar Módulo...", Icon = CreateMenuIcon("Icon_FileModule") };
        mnuAddMod.Click += (s, e) => { _currentProject = project; MenuAddModule_Click(s, e); };
        contextMenu.Items.Add(mnuAddMod);

        var mnuAddCls = new MenuItem { Header = "Agregar Módulo de Clase...", Icon = CreateMenuIcon("Icon_FileClass") };
        mnuAddCls.Click += (s, e) => { _currentProject = project; MenuAddClass_Click(s, e); };
        contextMenu.Items.Add(mnuAddCls);

        var mnuAddUc = new MenuItem { Header = "Agregar Control de Usuario...", Icon = CreateMenuIcon("Icon_FileUserControl") };
        mnuAddUc.Click += (s, e) => { _currentProject = project; MenuAddUserControl_Click(s, e); };
        contextMenu.Items.Add(mnuAddUc);

        contextMenu.Items.Add(new Separator());

        var mnuRefs = new MenuItem { Header = "Gestionar Referencias COM...", Icon = CreateMenuIcon("Icon_ReferenceLib") };
        mnuRefs.Click += (s, e) => { _currentProject = project; ShowReferencesDialog(); };
        contextMenu.Items.Add(mnuRefs);

        var mnuComps = new MenuItem { Header = "Gestionar Componentes ActiveX...", Icon = CreateMenuIcon("Icon_ComponentOcx") };
        mnuComps.Click += (s, e) => { _currentProject = project; ShowComponentsDialog(); };
        contextMenu.Items.Add(mnuComps);

        contextMenu.Items.Add(new Separator());

        var mnuExplore = new MenuItem
        {
            Header = "Abrir carpeta en el Explorador de Windows",
            Icon = CreateMenuIcon("Icon_OpenProject")
        };
        mnuExplore.Click += (s, e) =>
        {
            string dir = project.ProjectDirectory;
            if (!string.IsNullOrEmpty(dir) && Directory.Exists(dir))
            {
                try
                {
                    Process.Start(new ProcessStartInfo
                    {
                        FileName = dir,
                        UseShellExecute = true
                    });
                }
                catch { }
            }
        };
        contextMenu.Items.Add(mnuExplore);
        rootItem.ContextMenu = contextMenu;

        int totalMatches = 0;

        void AddCategory(string headerTitle, string folderIconKey, IEnumerable<ProjectItem> items, bool defaultExpanded = true)
        {
            var itemList = items.ToList();
            if (itemList.Count == 0) return;

            var folderItem = new TreeViewItem
            {
                Header = BuildTreeHeader(
                    folderIconKey,
                    headerTitle,
                    badgeText: itemList.Count.ToString(),
                    badgeBgHex: "#EEF2F7",
                    badgeFgHex: "#475569",
                    isBold: true),
                IsExpanded = hasFilter || defaultExpanded
            };

            int folderMatches = 0;
            foreach (var item in itemList)
            {
                item.ContainingProject ??= project;
                var itemNode = CreateProjectItemNode(item, filter, mode);
                if (itemNode != null)
                {
                    folderItem.Items.Add(itemNode);
                    folderMatches++;
                }
            }

            if (folderMatches > 0)
            {
                totalMatches += folderMatches;
                rootItem.Items.Add(folderItem);
            }
        }

        AddCategory("Formularios", "Icon_Folder", project.Forms, defaultExpanded: true);
        AddCategory("Módulos", "Icon_Folder", project.Modules, defaultExpanded: true);
        AddCategory("Módulos de Clase", "Icon_Folder", project.Classes, defaultExpanded: true);
        AddCategory("Controles de Usuario", "Icon_Folder", project.UserControls, defaultExpanded: true);
        AddCategory("Páginas de Propiedades", "Icon_Folder", project.PropertyPages, defaultExpanded: false);
        AddCategory("Componentes ActiveX", "Icon_ComponentOcx", project.ActiveXControls, defaultExpanded: false);

        // Referencias / Librerías COM
        if (project.References.Count > 0)
        {
            var matchingRefs = project.References
                .Where(r => !hasFilter ||
                            r.DisplayTitle.Contains(filter, StringComparison.OrdinalIgnoreCase) ||
                            (!string.IsNullOrEmpty(r.FilePath) && Path.GetFileName(r.FilePath).Contains(filter, StringComparison.OrdinalIgnoreCase)))
                .ToList();

            if (matchingRefs.Count > 0)
            {
                var refFolder = new TreeViewItem
                {
                    Header = BuildTreeHeader(
                        "Icon_ReferenceLib",
                        "Referencias y Librerías",
                        badgeText: project.References.Count.ToString(),
                        badgeBgHex: "#EEF2F7",
                        badgeFgHex: "#475569",
                        isBold: true),
                    IsExpanded = hasFilter
                };

                var refFolderMenu = new ContextMenu();
                var mnuEditRefs = new MenuItem { Header = "Agregar o Editar Referencias...", Icon = CreateMenuIcon("Icon_ReferenceLib") };
                mnuEditRefs.Click += (_, _) => { _currentProject = project; ShowReferencesDialog(); };
                refFolderMenu.Items.Add(mnuEditRefs);
                refFolder.ContextMenu = refFolderMenu;

                foreach (var r in matchingRefs)
                {
                    r.ContainingProject = project;
                    string? refFileName = !string.IsNullOrWhiteSpace(r.FilePath) ? Path.GetFileName(r.FilePath) : null;
                    bool refExists = string.IsNullOrWhiteSpace(r.FilePath) || File.Exists(r.FilePath);

                    var refNode = new TreeViewItem
                    {
                        Header = BuildTreeHeader(
                            "Icon_ReferenceLib",
                            r.DisplayTitle,
                            refFileName,
                            badgeText: r.IsCoreRuntimeReference ? "BASE" : (!refExists ? "FALTA" : null),
                            badgeBgHex: !refExists ? "#FDE7E9" : "#EEF2F7",
                            badgeFgHex: !refExists ? "#C42B1C" : "#5A6B7C",
                            isMissing: !refExists),
                        Tag = r,
                        ToolTip = $"{r.DisplayTitle}\nVersión: {r.MajorVersion}.{r.MinorVersion}\nGUID: {r.Guid}\nArchivo: {r.FilePath}"
                    };

                    var refMenu = new ContextMenu();
                    var miRemoveRef = new MenuItem
                    {
                        Header = $"Quitar referencia '{r.DisplayTitle}' del proyecto...",
                        Icon = CreateMenuIcon("Icon_DeleteItem")
                    };
                    miRemoveRef.Click += (_, _) => RemoveProjectReferenceWithConfirmation(r, project);
                    refMenu.Items.Add(miRemoveRef);
                    refNode.ContextMenu = refMenu;

                    refFolder.Items.Add(refNode);
                }

                rootItem.Items.Add(refFolder);
                totalMatches += matchingRefs.Count;
            }
        }

        if (hasFilter && totalMatches == 0 && !project.Name.Contains(filter, StringComparison.OrdinalIgnoreCase))
        {
            return null;
        }

        return rootItem;
    }

    private TreeViewItem? CreateProjectItemNode(ProjectItem item, string filter, ProjectExplorerMode mode)
    {
        bool hasFilter = !string.IsNullOrEmpty(filter);
        bool fileMatches = !hasFilter ||
                           item.DisplayTitle.Contains(filter, StringComparison.OrdinalIgnoreCase) ||
                           (!string.IsNullOrEmpty(item.RelativePath) && item.RelativePath.Contains(filter, StringComparison.OrdinalIgnoreCase));

        string iconKey = item.Type switch
        {
            ProjectItemType.Form => "Icon_FileForm",
            ProjectItemType.Module => "Icon_FileModule",
            ProjectItemType.Class => "Icon_FileClass",
            ProjectItemType.UserControl => "Icon_FileUserControl",
            ProjectItemType.PropertyPage => "Icon_FilePropertyPage",
            ProjectItemType.ActiveXControl => "Icon_ComponentOcx",
            ProjectItemType.Reference => "Icon_ReferenceLib",
            _ => "Icon_FileGeneric"
        };

        var ownerProject = item.ContainingProject ?? _currentProject;
        bool isStartupForm = ownerProject != null && ownerProject.IsStartupForm(item);

        string primaryLabel = !string.IsNullOrWhiteSpace(item.Name)
            ? item.Name
            : Path.GetFileName(item.RelativePath);
        string? secondaryLabel = Path.GetFileName(item.RelativePath);
        if (string.Equals(primaryLabel, secondaryLabel, StringComparison.OrdinalIgnoreCase))
        {
            secondaryLabel = null;
        }

        string? badge = !item.FileExists
            ? "NO ENCONTRADO"
            : (isStartupForm ? "INICIO" : null);
        string badgeBg = !item.FileExists ? "#FDE7E9" : "#DFF6DD";
        string badgeFg = !item.FileExists ? "#C42B1C" : "#0E700E";

        var node = new TreeViewItem
        {
            Header = BuildTreeHeader(
                iconKey,
                primaryLabel,
                secondaryLabel,
                badgeText: badge,
                badgeBgHex: badgeBg,
                badgeFgHex: badgeFg,
                isBold: isStartupForm,
                isMissing: !item.FileExists),
            Tag = item,
            IsExpanded = hasFilter
        };

        node.ContextMenu = BuildProjectItemContextMenu(item);

        if (!item.FileExists)
        {
            node.ToolTip = $"El archivo no fue encontrado en: {item.AbsolutePath}\nClic derecho -> Quitar del proyecto.";
            return fileMatches ? node : null;
        }

        node.ToolTip = item.Type == ProjectItemType.ActiveXControl
            ? $"Componente ActiveX: {item.DisplayTitle}\nGUID: {item.Guid}\nRuta: {item.AbsolutePath}"
            : item.AbsolutePath;

        // Si estamos en modo Avanzado y es un archivo de código editable, parsear miembros
        if (mode == ProjectExplorerMode.Advanced && item.IsEditable)
        {
            List<CodeMemberSymbol> members = [];
            try
            {
                string text = "";
                foreach (var tabObj in DocumentsTabControl.Items)
                {
                    if (tabObj is EditorTabItem openTab &&
                        string.Equals(Path.GetFullPath(openTab.Document.FilePath), Path.GetFullPath(item.AbsolutePath), StringComparison.OrdinalIgnoreCase))
                    {
                        text = openTab.Editor.Text;
                        break;
                    }
                }

                if (string.IsNullOrEmpty(text))
                {
                    text = SafeFileStorage.LoadDocument(item.AbsolutePath).Text;
                }

                members = CodeStructureParser.ParseMembers(text, item.AbsolutePath);
            }
            catch
            {
                members = [];
            }

            int matchingMembers = 0;
            foreach (var member in members)
            {
                bool memberMatches = !hasFilter ||
                    member.Name.Contains(filter, StringComparison.OrdinalIgnoreCase) ||
                    member.DisplayText.Contains(filter, StringComparison.OrdinalIgnoreCase);

                if (memberMatches)
                {
                    matchingMembers++;
                    var memberNode = new TreeViewItem
                    {
                        Header = BuildTreeHeader("Icon_CodeMember", member.DisplayText),
                        Tag = member,
                        ToolTip = $"{member.DisplayText}\nLínea {member.LineNumber}\n{member.SourceFilePath}"
                    };
                    node.Items.Add(memberNode);
                }
            }

            if (hasFilter)
            {
                if (!fileMatches && matchingMembers == 0)
                {
                    return null;
                }
                node.IsExpanded = true;
            }
        }
        else
        {
            if (hasFilter && !fileMatches)
            {
                return null;
            }
        }

        return node;
    }

    private ContextMenu BuildProjectItemContextMenu(ProjectItem item)
    {
        var cm = new ContextMenu();
        var proj = item.ContainingProject ?? _currentProject;

        if (item.Type is ProjectItemType.Form or ProjectItemType.UserControl or ProjectItemType.PropertyPage)
        {
            var miDesigner = new MenuItem
            {
                Header = "Ver Objeto / Diseñador",
                InputGestureText = "Shift+F7",
                Icon = CreateMenuIcon("Icon_ViewObject"),
                IsEnabled = item.FileExists
            };
            miDesigner.Click += (_, _) =>
            {
                var tab = OpenFile(item.AbsolutePath);
                tab?.SwitchToDesignerView();
            };
            cm.Items.Add(miDesigner);
        }

        if (item.IsEditable)
        {
            var miCode = new MenuItem
            {
                Header = "Ver Código",
                InputGestureText = "F7",
                Icon = CreateMenuIcon("Icon_ViewCode"),
                IsEnabled = item.FileExists
            };
            miCode.Click += (_, _) =>
            {
                var tab = OpenFile(item.AbsolutePath);
                tab?.SwitchToCodeView();
            };
            cm.Items.Add(miCode);
        }

        if (item.Type == ProjectItemType.Form && proj != null)
        {
            bool isStart = proj.IsStartupForm(item);
            var miSetStart = new MenuItem
            {
                Header = isStart ? "✓ Formulario de Inicio del Proyecto" : $"Establecer '{item.Name}' como Formulario de Inicio",
                IsEnabled = !isStart
            };
            miSetStart.Click += (_, _) =>
            {
                proj.SetStartupObject(item.Name);
                RefreshProjectTree();
                SetStatusMessage($"'{item.Name}' establecido como objeto de inicio de '{proj.Name}'.");
            };
            cm.Items.Add(new Separator());
            cm.Items.Add(miSetStart);
        }

        if (!string.IsNullOrWhiteSpace(item.AbsolutePath) && File.Exists(item.AbsolutePath))
        {
            cm.Items.Add(new Separator());
            var miReveal = new MenuItem
            {
                Header = "Mostrar archivo en el Explorador de Windows",
                Icon = CreateMenuIcon("Icon_OpenFile")
            };
            miReveal.Click += (_, _) =>
            {
                try
                {
                    Process.Start(new ProcessStartInfo
                    {
                        FileName = "explorer.exe",
                        Arguments = $"/select,\"{item.AbsolutePath}\"",
                        UseShellExecute = true
                    });
                }
                catch { }
            };
            cm.Items.Add(miReveal);
        }

        cm.Items.Add(new Separator());
        string itemTypeName = GetFriendlyItemTypeName(item.Type);
        string displayName = !string.IsNullOrWhiteSpace(item.Name) ? item.Name : Path.GetFileName(item.RelativePath);
        var miRemove = new MenuItem
        {
            Header = $"Quitar {itemTypeName} '{displayName}' del Proyecto...",
            InputGestureText = "Supr",
            Icon = CreateMenuIcon("Icon_DeleteItem")
        };
        miRemove.Click += (_, _) => RemoveProjectItemWithConfirmation(item, proj);
        cm.Items.Add(miRemove);

        return cm;
    }

    private static string GetFriendlyItemTypeName(ProjectItemType type) => type switch
    {
        ProjectItemType.Form => "formulario",
        ProjectItemType.Module => "módulo",
        ProjectItemType.Class => "clase",
        ProjectItemType.UserControl => "control de usuario",
        ProjectItemType.PropertyPage => "página de propiedades",
        ProjectItemType.ActiveXControl => "componente ActiveX",
        ProjectItemType.Reference => "referencia",
        _ => "elemento"
    };

    private void ProjectTreeView_MouseDoubleClick(object sender, MouseButtonEventArgs e)
    {
        if (ProjectTreeView.SelectedItem is TreeViewItem selItem)
        {
            if (selItem.Tag is CodeMemberSymbol sym)
            {
                var tab = OpenFile(sym.SourceFilePath);
                if (tab != null && sym.LineNumber > 0 && sym.LineNumber <= tab.Editor.Document.LineCount)
                {
                    var line = tab.Editor.Document.GetLineByNumber(sym.LineNumber);
                    tab.Editor.CaretOffset = line.Offset;
                    tab.Editor.ScrollToLine(sym.LineNumber);
                    tab.Editor.Focus();
                }
                e.Handled = true;
                return;
            }

            if (selItem.Tag is ProjectItem item)
            {
                if (!item.FileExists)
                {
                    MessageBox.Show($"El archivo '{item.DisplayTitle}' no existe en la ruta esperada:\n\n{item.AbsolutePath}",
                        "Archivo no encontrado", MessageBoxButton.OK, MessageBoxImage.Warning);
                    return;
                }

                if (item.IsEditable)
                {
                    OpenFile(item.AbsolutePath);
                }
                e.Handled = true;
            }
        }
    }

    private void ProjectTreeView_SelectedItemChanged(object sender, RoutedPropertyChangedEventArgs<object> e)
    {
        if (e.NewValue is TreeViewItem item)
        {
            if (item.Tag is VB6Project prj)
            {
                _currentProject = prj;
                UpdateMakeExeMenuState();
                if (_currentProjectGroup != null)
                {
                    SetStatusMessage($"{prj.RoleDescription}: '{prj.Name}' ({Path.GetFileName(prj.ProjectFilePath)})");
                }
                else
                {
                    SetStatusMessage($"Proyecto: '{prj.Name}'");
                }
            }
            else if (item.Tag is ProjectItem pItem && pItem.ContainingProject != null)
            {
                _currentProject = pItem.ContainingProject;
                UpdateMakeExeMenuState();
            }
            else if (item.Tag is ProjectReference pRef && pRef.ContainingProject != null)
            {
                _currentProject = pRef.ContainingProject;
                UpdateMakeExeMenuState();
            }
        }

        UpdateRemoveProjectItemUIState();
    }

    private void ProjectTreeView_PreviewMouseRightButtonDown(object sender, MouseButtonEventArgs e)
    {
        DependencyObject? cur = e.OriginalSource as DependencyObject;
        while (cur != null && cur is not TreeViewItem)
        {
            cur = VisualTreeHelper.GetParent(cur);
        }

        if (cur is TreeViewItem tvi)
        {
            tvi.IsSelected = true;
            tvi.Focus();
        }
    }

    private void ProjectTreeView_PreviewKeyDown(object sender, KeyEventArgs e)
    {
        if (e.Key == Key.Delete && Keyboard.Modifiers == ModifierKeys.None)
        {
            if (TryRemoveSelectedExplorerElement())
            {
                e.Handled = true;
            }
        }
    }

    private void BtnExpandAllExplorer_Click(object sender, RoutedEventArgs e)
    {
        SetTreeItemsExpanded(ProjectTreeView.Items, expandAll: true, isRootLevel: true);
    }

    private void BtnCollapseAllExplorer_Click(object sender, RoutedEventArgs e)
    {
        SetTreeItemsExpanded(ProjectTreeView.Items, expandAll: false, isRootLevel: true);
    }

    private static void SetTreeItemsExpanded(ItemCollection items, bool expandAll, bool isRootLevel)
    {
        foreach (var obj in items)
        {
            if (obj is not TreeViewItem tvi) continue;
            if (expandAll)
            {
                tvi.IsExpanded = true;
                SetTreeItemsExpanded(tvi.Items, true, false);
            }
            else
            {
                bool keepOpen = isRootLevel || tvi.Tag is VB6ProjectGroup;
                tvi.IsExpanded = keepOpen;
                SetTreeItemsExpanded(tvi.Items, false, tvi.Tag is VB6ProjectGroup);
            }
        }
    }

    private (ProjectItem? Item, ProjectReference? Reference, VB6Project? Project) ResolveRemovableTarget()
    {
        if (ProjectTreeView?.SelectedItem is TreeViewItem selNode)
        {
            if (selNode.Tag is ProjectItem pi)
            {
                return (pi, null, pi.ContainingProject ?? _currentProject);
            }

            if (selNode.Tag is ProjectReference pr)
            {
                return (null, pr, pr.ContainingProject ?? _currentProject);
            }
        }

        if (ActiveTab != null && _currentProject != null && !string.IsNullOrWhiteSpace(ActiveTab.Document.FilePath))
        {
            string activeFull = Path.GetFullPath(ActiveTab.Document.FilePath);
            var matched = _currentProject.Items.FirstOrDefault(i =>
                i.IsEditable &&
                !string.IsNullOrWhiteSpace(i.AbsolutePath) &&
                string.Equals(Path.GetFullPath(i.AbsolutePath), activeFull, StringComparison.OrdinalIgnoreCase));

            if (matched != null)
            {
                return (matched, null, _currentProject);
            }
        }

        return (null, null, _currentProject);
    }

    private void UpdateRemoveProjectItemUIState()
    {
        if (MenuRemoveSelectedProjectItem == null || BtnRemoveExplorerItem == null)
            return;

        var (item, reference, _) = ResolveRemovableTarget();
        if (item != null)
        {
            string label = !string.IsNullOrWhiteSpace(item.Name) ? item.Name : Path.GetFileName(item.RelativePath);
            string kind = GetFriendlyItemTypeName(item.Type);
            MenuRemoveSelectedProjectItem.Header = $"_Quitar {kind} '{label}' del Proyecto...";
            MenuRemoveSelectedProjectItem.IsEnabled = true;

            if (ProjectTreeView?.SelectedItem is TreeViewItem tvi && ReferenceEquals(tvi.Tag, item))
            {
                BtnRemoveExplorerItem.IsEnabled = true;
                BtnRemoveExplorerItem.Opacity = 1.0;
                BtnRemoveExplorerItem.ToolTip = $"Quitar {kind} '{label}' del proyecto (Supr)";
            }
            else
            {
                BtnRemoveExplorerItem.IsEnabled = false;
                BtnRemoveExplorerItem.Opacity = 0.45;
                BtnRemoveExplorerItem.ToolTip = "Selecciona un elemento en el Explorador de Proyectos para quitarlo (Supr)";
            }
        }
        else if (reference != null)
        {
            MenuRemoveSelectedProjectItem.Header = $"_Quitar referencia '{reference.DisplayTitle}' del Proyecto...";
            MenuRemoveSelectedProjectItem.IsEnabled = true;
            BtnRemoveExplorerItem.IsEnabled = true;
            BtnRemoveExplorerItem.Opacity = 1.0;
            BtnRemoveExplorerItem.ToolTip = $"Quitar referencia '{reference.DisplayTitle}' del proyecto (Supr)";
        }
        else
        {
            MenuRemoveSelectedProjectItem.Header = "_Quitar elemento seleccionado del proyecto...";
            MenuRemoveSelectedProjectItem.IsEnabled = false;
            BtnRemoveExplorerItem.IsEnabled = false;
            BtnRemoveExplorerItem.Opacity = 0.45;
            BtnRemoveExplorerItem.ToolTip = "Selecciona un formulario, módulo, clase, control o referencia para quitarlo (Supr)";
        }
    }

    private void MenuProjectRoot_SubmenuOpened(object sender, RoutedEventArgs e)
    {
        UpdateRemoveProjectItemUIState();
        RebuildRemoveProjectElementsSubmenu();
    }

    private void RebuildRemoveProjectElementsSubmenu()
    {
        if (MenuRemoveProjectElementsSubmenu == null) return;
        MenuRemoveProjectElementsSubmenu.Items.Clear();

        var project = _currentProject;
        if (project == null)
        {
            MenuRemoveProjectElementsSubmenu.Items.Add(new MenuItem { Header = "(Ningún proyecto abierto)", IsEnabled = false });
            MenuRemoveProjectElementsSubmenu.IsEnabled = false;
            return;
        }

        MenuRemoveProjectElementsSubmenu.IsEnabled = true;
        int addedGroups = 0;

        void AddRemovalSubGroup(string groupHeader, string iconKey, IEnumerable<ProjectItem> items)
        {
            var list = items.ToList();
            if (list.Count == 0) return;

            var groupMi = new MenuItem
            {
                Header = $"{groupHeader} ({list.Count})",
                Icon = CreateMenuIcon(iconKey)
            };

            foreach (var it in list)
            {
                var itemMi = new MenuItem
                {
                    Header = $"Quitar {it.DisplayTitle}...",
                    Icon = CreateMenuIcon("Icon_DeleteItem")
                };
                itemMi.Click += (_, _) => RemoveProjectItemWithConfirmation(it, project);
                groupMi.Items.Add(itemMi);
            }

            MenuRemoveProjectElementsSubmenu.Items.Add(groupMi);
            addedGroups++;
        }

        AddRemovalSubGroup("Formularios", "Icon_FileForm", project.Forms);
        AddRemovalSubGroup("Módulos", "Icon_FileModule", project.Modules);
        AddRemovalSubGroup("Módulos de Clase", "Icon_FileClass", project.Classes);
        AddRemovalSubGroup("Controles de Usuario", "Icon_FileUserControl", project.UserControls);
        AddRemovalSubGroup("Páginas de Propiedades", "Icon_FilePropertyPage", project.PropertyPages);
        AddRemovalSubGroup("Componentes ActiveX (.ocx)", "Icon_ComponentOcx", project.ActiveXControls);

        if (project.References.Count > 0)
        {
            var refsMi = new MenuItem
            {
                Header = $"Referencias / Librerías ({project.References.Count})",
                Icon = CreateMenuIcon("Icon_ReferenceLib")
            };

            foreach (var r in project.References.ToList())
            {
                var refItemMi = new MenuItem
                {
                    Header = $"Quitar {r.DisplayTitle}...",
                    Icon = CreateMenuIcon("Icon_DeleteItem")
                };
                refItemMi.Click += (_, _) => RemoveProjectReferenceWithConfirmation(r, project);
                refsMi.Items.Add(refItemMi);
            }

            MenuRemoveProjectElementsSubmenu.Items.Add(refsMi);
            addedGroups++;
        }

        if (addedGroups == 0)
        {
            MenuRemoveProjectElementsSubmenu.Items.Add(new MenuItem { Header = "(El proyecto no contiene elementos removibles)", IsEnabled = false });
        }
    }

    private void MenuRemoveSelectedProjectItem_Click(object sender, RoutedEventArgs e)
    {
        TryRemoveSelectedExplorerElement();
    }

    private bool TryRemoveSelectedExplorerElement()
    {
        var (item, reference, project) = ResolveRemovableTarget();
        if (project == null) return false;

        if (item != null)
        {
            RemoveProjectItemWithConfirmation(item, project);
            return true;
        }

        if (reference != null)
        {
            RemoveProjectReferenceWithConfirmation(reference, project);
            return true;
        }

        return false;
    }

    private void RemoveProjectItemWithConfirmation(ProjectItem item, VB6Project? project)
    {
        project ??= item.ContainingProject ?? _currentProject;
        if (project == null) return;

        string kind = GetFriendlyItemTypeName(item.Type);
        string displayName = !string.IsNullOrWhiteSpace(item.Name) ? item.Name : Path.GetFileName(item.RelativePath);

        if (item.Type == ProjectItemType.ActiveXControl)
        {
            var confirmOcx = MessageBox.Show(
                $"¿Deseas quitar el componente ActiveX '{displayName}' ({Path.GetFileName(item.RelativePath)}) del proyecto '{project.Name}'?",
                "Quitar Componente ActiveX",
                MessageBoxButton.YesNo,
                MessageBoxImage.Question);

            if (confirmOcx != MessageBoxResult.Yes) return;

            VbControlMemberCatalog.UnregisterOcxLibrary(item.Name);
            if (!string.IsNullOrEmpty(item.AbsolutePath)) VbControlMemberCatalog.UnregisterOcxLibrary(item.AbsolutePath);
            if (!string.IsNullOrEmpty(item.Guid)) VbControlMemberCatalog.UnregisterOcxLibrary(item.Guid);

            ControlToolboxRegistry.UnregisterOcxTools(item.Name);
            if (!string.IsNullOrEmpty(item.RelativePath))
            {
                ControlToolboxRegistry.UnregisterOcxTools(Path.GetFileNameWithoutExtension(item.RelativePath));
            }

            project.RemoveProjectItem(item);
            MainToolboxPanel.ReloadTools();
            RefreshProjectTree();
            SetStatusMessage($"Componente ActiveX '{displayName}' quitado del proyecto '{project.Name}'.");
            return;
        }

        bool deleteFromDisk = false;
        if (item.IsEditable && item.FileExists && !string.IsNullOrWhiteSpace(item.AbsolutePath))
        {
            var promptWin = new Window
            {
                Title = "Quitar Elemento del Proyecto",
                Width = 450,
                SizeToContent = SizeToContent.Height,
                WindowStartupLocation = WindowStartupLocation.CenterOwner,
                ResizeMode = ResizeMode.NoResize,
                WindowStyle = WindowStyle.SingleBorderWindow,
                Owner = this,
                Background = new SolidColorBrush(Color.FromRgb(248, 250, 252))
            };

            var rootStack = new StackPanel { Margin = new Thickness(16, 14, 16, 14) };
            rootStack.Children.Add(new TextBlock
            {
                Text = $"¿Deseas quitar el {kind} '{displayName}' del proyecto '{project.Name}'?",
                FontWeight = FontWeights.SemiBold,
                FontSize = 13,
                Foreground = new SolidColorBrush(Color.FromRgb(16, 42, 69)),
                TextWrapping = TextWrapping.Wrap
            });
            rootStack.Children.Add(new TextBlock
            {
                Text = item.AbsolutePath,
                FontSize = 11,
                Foreground = new SolidColorBrush(Color.FromRgb(100, 116, 139)),
                Margin = new Thickness(0, 4, 0, 12),
                TextTrimming = TextTrimming.CharacterEllipsis
            });

            var chkDeleteDisk = new CheckBox
            {
                Content = "Eliminar permanentemente el archivo físico del disco (y su binario .frx/.ctx si existe)",
                FontSize = 11.5,
                Foreground = new SolidColorBrush(Color.FromRgb(180, 35, 24)),
                Margin = new Thickness(0, 0, 0, 14)
            };
            rootStack.Children.Add(chkDeleteDisk);

            var btnRow = new StackPanel
            {
                Orientation = Orientation.Horizontal,
                HorizontalAlignment = HorizontalAlignment.Right
            };
            var btnAccept = new Button
            {
                Content = "Quitar del Proyecto",
                Width = 140,
                Height = 28,
                Margin = new Thickness(0, 0, 8, 0),
                IsDefault = true
            };
            var btnCancel = new Button
            {
                Content = "Cancelar",
                Width = 90,
                Height = 28,
                IsCancel = true
            };

            btnAccept.Click += (_, _) => { promptWin.DialogResult = true; };
            btnRow.Children.Add(btnAccept);
            btnRow.Children.Add(btnCancel);
            rootStack.Children.Add(btnRow);
            promptWin.Content = rootStack;

            if (promptWin.ShowDialog() != true) return;
            deleteFromDisk = chkDeleteDisk.IsChecked == true;
        }
        else
        {
            var res = MessageBox.Show(
                $"¿Deseas quitar el {kind} '{displayName}' del proyecto '{project.Name}'?",
                "Quitar del Proyecto",
                MessageBoxButton.YesNo,
                MessageBoxImage.Question);
            if (res != MessageBoxResult.Yes) return;
        }

        if (!string.IsNullOrWhiteSpace(item.AbsolutePath))
        {
            var openTab = DocumentsTabControl.Items
                .OfType<EditorTabItem>()
                .FirstOrDefault(t => string.Equals(Path.GetFullPath(t.Document.FilePath), Path.GetFullPath(item.AbsolutePath), StringComparison.OrdinalIgnoreCase));

            if (openTab != null)
            {
                if (deleteFromDisk)
                {
                    openTab.Document.IsDirty = false;
                }
                if (!CloseTab(openTab))
                {
                    return;
                }
            }
        }

        project.RemoveProjectItem(item);

        if (item.Type == ProjectItemType.UserControl)
        {
            ControlToolboxRegistry.UnregisterUserControlTools();
            if (_currentProjectGroup != null)
                ControlToolboxRegistry.RegisterUserControlTools(_currentProjectGroup);
            else
                ControlToolboxRegistry.RegisterUserControlTools(project);
            MainToolboxPanel.ReloadTools();
        }

        if (deleteFromDisk && !string.IsNullOrWhiteSpace(item.AbsolutePath))
        {
            try
            {
                if (File.Exists(item.AbsolutePath))
                {
                    File.Delete(item.AbsolutePath);
                }

                string ext = Path.GetExtension(item.AbsolutePath);
                string? companionBinary = ext.ToLowerInvariant() switch
                {
                    ".frm" => Path.ChangeExtension(item.AbsolutePath, ".frx"),
                    ".ctl" => Path.ChangeExtension(item.AbsolutePath, ".ctx"),
                    ".pag" => Path.ChangeExtension(item.AbsolutePath, ".pgx"),
                    ".dob" => Path.ChangeExtension(item.AbsolutePath, ".dox"),
                    _ => null
                };

                if (!string.IsNullOrEmpty(companionBinary) && File.Exists(companionBinary))
                {
                    File.Delete(companionBinary);
                }
            }
            catch (Exception ex)
            {
                AppLogger.Warn($"Se quitó '{displayName}' del .vbp, pero no se pudo eliminar el archivo físico: {ex.Message}");
                MessageBox.Show($"El elemento se quitó del proyecto, pero ocurrió un error al borrar el archivo del disco:\n\n{ex.Message}",
                    "Aviso", MessageBoxButton.OK, MessageBoxImage.Warning);
            }
        }

        RefreshProjectTree();
        SetStatusMessage(deleteFromDisk
            ? $"Se quitó '{displayName}' del proyecto '{project.Name}' y se eliminó del disco."
            : $"Se quitó '{displayName}' del proyecto '{project.Name}'.");
    }

    private void RemoveProjectReferenceWithConfirmation(ProjectReference reference, VB6Project? project)
    {
        project ??= reference.ContainingProject ?? _currentProject;
        if (project == null) return;

        string warningExtra = reference.IsCoreRuntimeReference
            ? "\n\nADVERTENCIA: Esta es una biblioteca base del entorno de ejecución VB6 (stdole2 / VBA). Quitarla puede afectar el tipado básico."
            : string.Empty;

        var res = MessageBox.Show(
            $"¿Deseas quitar la referencia / librería '{reference.DisplayTitle}' del proyecto '{project.Name}'?{warningExtra}",
            "Quitar Referencia del Proyecto",
            MessageBoxButton.YesNo,
            reference.IsCoreRuntimeReference ? MessageBoxImage.Warning : MessageBoxImage.Question);

        if (res != MessageBoxResult.Yes) return;

        project.RemoveProjectReference(reference);
        RefreshProjectTree();
        SetStatusMessage($"Referencia '{reference.DisplayTitle}' quitada del proyecto '{project.Name}'.");
    }

    private void UpdateExplorerModeUI()
    {
        bool isAdvanced = _settings.ProjectExplorerMode == ProjectExplorerMode.Advanced;
        MenuExplorerMode.IsChecked = isAdvanced;
        MenuExplorerMode.Header = isAdvanced ? "Modo de Explorador: _Avanzado (activo)" : "Modo de Explorador: _EstÃ¡ndar (activo)";
        BtnToggleExplorerMode.Opacity = isAdvanced ? 1.0 : 0.6;
        BtnToggleExplorerMode.ToolTip = isAdvanced
            ? "Modo de Explorador: Avanzado (clic para cambiar a EstÃ¡ndar)"
            : "Modo de Explorador: EstÃ¡ndar (clic para cambiar a Avanzado)";
    }

    private void BtnToggleExplorerMode_Click(object sender, RoutedEventArgs e)
    {
        _settings.ProjectExplorerMode = _settings.ProjectExplorerMode == ProjectExplorerMode.Advanced
            ? ProjectExplorerMode.Standard
            : ProjectExplorerMode.Advanced;
        _settings.Save();
        UpdateExplorerModeUI();
        RefreshProjectTree();
        SetStatusMessage($"Modo de Explorador cambiado a: {(_settings.ProjectExplorerMode == ProjectExplorerMode.Advanced ? "Avanzado" : "EstÃ¡ndar")}.");
    }

    private void MenuExplorerMode_Click(object sender, RoutedEventArgs e)
    {
        BtnToggleExplorerMode_Click(sender, e);
    }

    private void TxtProjectSearch_TextChanged(object sender, TextChangedEventArgs e)
    {
        string filter = TxtProjectSearch.Text.Trim();
        BtnClearSearch.Visibility = string.IsNullOrEmpty(filter) ? Visibility.Collapsed : Visibility.Visible;
        if (TxtProjectSearchPlaceholder != null)
        {
            TxtProjectSearchPlaceholder.Visibility = string.IsNullOrEmpty(TxtProjectSearch.Text) ? Visibility.Visible : Visibility.Collapsed;
        }
        RefreshProjectTree();
    }

    private void BtnClearSearch_Click(object sender, RoutedEventArgs e)
    {
        TxtProjectSearch.Text = string.Empty;
    }
    #endregion

    #region Menu File Actions
    private void MenuNewProject_Click(object sender, RoutedEventArgs e)
    {
        try
        {
            var dlg = new Dialogs.NewProjectDialog();
            dlg.Owner = this;
            if (dlg.ShowDialog() != true) return;

            string projectDir = dlg.ProjectLocation;
            string projectName = dlg.ProjectName;
            string vbpPath = dlg.ProjectFilePath;
            var dialect = dlg.SelectedDialect;
            var projType = dlg.SelectedProjectType;

            if (!Directory.Exists(projectDir))
            {
                Directory.CreateDirectory(projectDir);
            }

            string startupObject = "Form1";
            string initialItemPath = Path.Combine(projectDir, "Form1.frm");
            string itemEntry = "Form=Form1.frm";
            string typeStr = "Exe";

            if (projType == Dialogs.NewProjectType.ActiveXControl)
            {
                typeStr = "Control";
                startupObject = "(None)";
                initialItemPath = Path.Combine(projectDir, "UserControl1.ctl");
                itemEntry = "UserControl=UserControl1.ctl";

                string ctlContent =
                    "VERSION 5.00\r\n" +
                    "Begin VB.UserControl UserControl1 \r\n" +
                    "   ClientHeight    =   3600\r\n" +
                    "   ClientLeft      =   0\r\n" +
                    "   ClientTop       =   0\r\n" +
                    "   ClientWidth     =   4800\r\n" +
                    "   ScaleHeight     =   3600\r\n" +
                    "   ScaleWidth      =   4800\r\n" +
                    "End\r\n" +
                    "Attribute VB_Name = \"UserControl1\"\r\n" +
                    "Attribute VB_GlobalNameSpace = False\r\n" +
                    "Attribute VB_Creatable = True\r\n" +
                    "Attribute VB_PredeclaredId = False\r\n" +
                    "Attribute VB_Exposed = True\r\n" +
                    "\r\n" +
                    "Private Sub UserControl_Initialize()\r\n" +
                    "    \r\n" +
                    "End Sub\r\n";
                File.WriteAllText(initialItemPath, ctlContent, Encoding.GetEncoding(1252));
            }
            else if (projType == Dialogs.NewProjectType.ActiveXDll)
            {
                typeStr = "OleDll";
                startupObject = "(None)";
                initialItemPath = Path.Combine(projectDir, "Class1.cls");
                itemEntry = "Class=Class1; Class1.cls";

                string clsContent =
                    "VERSION 1.0 CLASS\r\n" +
                    "BEGIN\r\n" +
                    "  MultiUse = -1  'True\r\n" +
                    "  Persistable = 0  'NotPersistable\r\n" +
                    "  DataBindingBehavior = 0  'vbNone\r\n" +
                    "  DataSourceBehavior  = 0  'vbNone\r\n" +
                    "  MTSTransactionMode  = 0  'NotAnMTSObject\r\n" +
                    "END\r\n" +
                    "Attribute VB_Name = \"Class1\"\r\n" +
                    "Attribute VB_GlobalNameSpace = False\r\n" +
                    "Attribute VB_Creatable = True\r\n" +
                    "Attribute VB_PredeclaredId = False\r\n" +
                    "Attribute VB_Exposed = True\r\n" +
                    "Option Explicit\r\n" +
                    "\r\n" +
                    "Private Sub Class_Initialize()\r\n" +
                    "    \r\n" +
                    "End Sub\r\n";
                File.WriteAllText(initialItemPath, clsContent, Encoding.GetEncoding(1252));
            }
            else
            {
                // Standard EXE
                string formContent =
                    "VERSION 5.00\r\n" +
                    "Begin VB.Form Form1 \r\n" +
                    "   Caption         =   \"Form1\"\r\n" +
                    "   ClientHeight    =   4500\r\n" +
                    "   ClientLeft      =   60\r\n" +
                    "   ClientTop       =   450\r\n" +
                    "   ClientWidth     =   6800\r\n" +
                    "   LinkTopic       =   \"Form1\"\r\n" +
                    "   ScaleHeight     =   4500\r\n" +
                    "   ScaleWidth      =   6800\r\n" +
                    "   StartUpPosition =   3  'Windows Default\r\n" +
                    "End\r\n" +
                    "Attribute VB_Name = \"Form1\"\r\n" +
                    "Attribute VB_GlobalNameSpace = False\r\n" +
                    "Attribute VB_Creatable = False\r\n" +
                    "Attribute VB_PredeclaredId = True\r\n" +
                    "Attribute VB_Exposed = False\r\n" +
                    "\r\n" +
                    "Private Sub Form_Load()\r\n" +
                    "    \r\n" +
                    "End Sub\r\n";
                File.WriteAllText(initialItemPath, formContent, Encoding.GetEncoding(1252));
            }

            string dialectStr = dialect switch
            {
                VbLanguageDialect.Vb7Office => "Vb7Office",
                VbLanguageDialect.ViBaModern => "ViBaModern",
                _ => "VB6"
            };

            string defaultExt = projType switch
            {
                Dialogs.NewProjectType.ActiveXControl => ".ocx",
                Dialogs.NewProjectType.ActiveXDll => ".dll",
                _ => ".exe"
            };

            string vbpContent =
                $"Type={typeStr}\r\n" +
                $"{itemEntry}\r\n" +
                $"Startup=\"{startupObject}\"\r\n" +
                $"Name=\"{projectName}\"\r\n" +
                $"Title=\"{projectName}\"\r\n" +
                $"ExeName32=\"{projectName}{defaultExt}\"\r\n" +
                $"LanguageDialect=\"{dialectStr}\"\r\n" +
                "Command32=\"\"\r\n" +
                "CompatibleMode=\"0\"\r\n" +
                "MajorVer=1\r\n" +
                "MinorVer=0\r\n" +
                "RevisionVer=0\r\n" +
                "AutoIncrementVer=0\r\n" +
                "ServerSupportFiles=0\r\n" +
                "CompilationType=0\r\n" +
                "OptimizationType=0\r\n" +
                "FavorPentiumPro(tm)=0\r\n" +
                "CodeViewDebugInfo=0\r\n" +
                "NoAliasing=0\r\n" +
                "BoundsCheck=0\r\n" +
                "OverflowCheck=0\r\n" +
                "FlPointCheck=0\r\n" +
                "FDIVCheck=0\r\n" +
                "UnroundedFP=0\r\n" +
                "StartMode=0\r\n" +
                "Unattended=0\r\n" +
                "Retained=0\r\n" +
                "ThreadPerObject=0\r\n" +
                "MaxNumberOfThreads=1\r\n";

            File.WriteAllText(vbpPath, vbpContent, Encoding.GetEncoding(1252));

            LoadProject(vbpPath);
            OpenFile(initialItemPath);
            SetStatusMessage($"Nuevo proyecto creado: {projectName} [{dialect}] ({vbpPath})");
        }
        catch (Exception ex)
        {
            AppLogger.Error("Error al crear nuevo proyecto", ex);
            MessageBox.Show($"Error al crear el nuevo proyecto:\n\n{ex.Message}", "Error", MessageBoxButton.OK, MessageBoxImage.Error);
        }
    }

    private void MenuNewForm_Click(object? sender, RoutedEventArgs? e)
    {
        try
        {
            if (_currentProject != null)
            {
                int idx = 1;
                string formName = $"Form{idx}";
                while (_currentProject.Forms.Any(f => string.Equals(Path.GetFileNameWithoutExtension(f.AbsolutePath), formName, StringComparison.OrdinalIgnoreCase)) ||
                       File.Exists(Path.Combine(_currentProject.ProjectDirectory, $"{formName}.frm")))
                {
                    idx++;
                    formName = $"Form{idx}";
                }

                string formPath = Path.Combine(_currentProject.ProjectDirectory, $"{formName}.frm");
                string formContent =
                    "VERSION 5.00\r\n" +
                    $"Begin VB.Form {formName} \r\n" +
                    $"   Caption         =   \"{formName}\"\r\n" +
                    "   ClientHeight    =   4500\r\n" +
                    "   ClientLeft      =   60\r\n" +
                    "   ClientTop       =   450\r\n" +
                    "   ClientWidth     =   6800\r\n" +
                    $"   LinkTopic       =   \"{formName}\"\r\n" +
                    "   ScaleHeight     =   4500\r\n" +
                    "   ScaleWidth      =   6800\r\n" +
                    "   StartUpPosition =   3  'Windows Default\r\n" +
                    "End\r\n" +
                    $"Attribute VB_Name = \"{formName}\"\r\n" +
                    "Attribute VB_GlobalNameSpace = False\r\n" +
                    "Attribute VB_Creatable = False\r\n" +
                    "Attribute VB_PredeclaredId = True\r\n" +
                    "Attribute VB_Exposed = False\r\n" +
                    "\r\n" +
                    "Private Sub Form_Load()\r\n" +
                    "    \r\n" +
                    "End Sub\r\n";

                File.WriteAllText(formPath, formContent, Encoding.GetEncoding(1252));

                string vbpText = File.ReadAllText(_currentProject.ProjectFilePath, Encoding.GetEncoding(1252));
                string newEntry = $"Form={formName}.frm\r\n";
                int lastFormIdx = vbpText.LastIndexOf("Form=", StringComparison.OrdinalIgnoreCase);
                if (lastFormIdx >= 0)
                {
                    int endOfLine = vbpText.IndexOf("\r\n", lastFormIdx);
                    if (endOfLine >= 0)
                        vbpText = vbpText.Insert(endOfLine + 2, newEntry);
                    else
                        vbpText += "\r\n" + newEntry;
                }
                else
                {
                    vbpText = newEntry + vbpText;
                }
                File.WriteAllText(_currentProject.ProjectFilePath, vbpText, Encoding.GetEncoding(1252));

                LoadProject(_currentProject.ProjectFilePath);
                OpenFile(formPath);
                SetStatusMessage($"Formulario '{formName}.frm' agregado al proyecto.");
            }
            else
            {
                var saveDlg = new SaveFileDialog
                {
                    Title = "Guardar Nuevo Formulario",
                    Filter = "Formulario ViBa7 (Compatibilidad con VB6) (*.frm)|*.frm",
                    FileName = "Form1.frm",
                    DefaultExt = ".frm"
                };

                if (saveDlg.ShowDialog() != true) return;

                string formPath = saveDlg.FileName;
                string formName = Path.GetFileNameWithoutExtension(formPath);
                string formContent =
                    "VERSION 5.00\r\n" +
                    $"Begin VB.Form {formName} \r\n" +
                    $"   Caption         =   \"{formName}\"\r\n" +
                    "   ClientHeight    =   4500\r\n" +
                    "   ClientLeft      =   60\r\n" +
                    "   ClientTop       =   450\r\n" +
                    "   ClientWidth     =   6800\r\n" +
                    $"   LinkTopic       =   \"{formName}\"\r\n" +
                    "   ScaleHeight     =   4500\r\n" +
                    "   ScaleWidth      =   6800\r\n" +
                    "   StartUpPosition =   3  'Windows Default\r\n" +
                    "End\r\n" +
                    $"Attribute VB_Name = \"{formName}\"\r\n" +
                    "Attribute VB_GlobalNameSpace = False\r\n" +
                    "Attribute VB_Creatable = False\r\n" +
                    "Attribute VB_PredeclaredId = True\r\n" +
                    "Attribute VB_Exposed = False\r\n" +
                    "\r\n" +
                    "Private Sub Form_Load()\r\n" +
                    "    \r\n" +
                    "End Sub\r\n";

                File.WriteAllText(formPath, formContent, Encoding.GetEncoding(1252));
                OpenFile(formPath);
                SetStatusMessage($"Nuevo formulario creado: {formName}.frm");
            }
        }
        catch (Exception ex)
        {
            AppLogger.Error("Error al agregar nuevo formulario", ex);
            MessageBox.Show($"Error al crear el formulario:\n\n{ex.Message}", "Error", MessageBoxButton.OK, MessageBoxImage.Error);
        }
    }

    private void MenuAddModule_Click(object sender, RoutedEventArgs e)
    {
        try
        {
            if (_currentProject == null)
            {
                MessageBox.Show("Debes tener un proyecto abierto para agregar un mÃ³dulo.", "InformaciÃ³n", MessageBoxButton.OK, MessageBoxImage.Information);
                return;
            }

            int idx = 1;
            string modName = $"Module{idx}";
            while (_currentProject.Modules.Any(m => string.Equals(Path.GetFileNameWithoutExtension(m.AbsolutePath), modName, StringComparison.OrdinalIgnoreCase)) ||
                   File.Exists(Path.Combine(_currentProject.ProjectDirectory, $"{modName}.bas")))
            {
                idx++;
                modName = $"Module{idx}";
            }

            string modPath = Path.Combine(_currentProject.ProjectDirectory, $"{modName}.bas");
            string modContent =
                $"Attribute VB_Name = \"{modName}\"\r\n" +
                "Option Explicit\r\n\r\n";

            File.WriteAllText(modPath, modContent, Encoding.GetEncoding(1252));

            string vbpText = File.ReadAllText(_currentProject.ProjectFilePath, Encoding.GetEncoding(1252));
            string newEntry = $"Module={modName}; {modName}.bas\r\n";
            vbpText += "\r\n" + newEntry;
            File.WriteAllText(_currentProject.ProjectFilePath, vbpText, Encoding.GetEncoding(1252));

            LoadProject(_currentProject.ProjectFilePath);
            OpenFile(modPath);
            SetStatusMessage($"MÃ³dulo '{modName}.bas' agregado al proyecto.");
        }
        catch (Exception ex)
        {
            AppLogger.Error("Error al agregar mÃ³dulo", ex);
            MessageBox.Show($"Error al crear el mÃ³dulo:\n\n{ex.Message}", "Error", MessageBoxButton.OK, MessageBoxImage.Error);
        }
    }

    private void MenuAddClass_Click(object sender, RoutedEventArgs e)
    {
        try
        {
            if (_currentProject == null)
            {
                MessageBox.Show("Debes tener un proyecto abierto para agregar un mÃ³dulo de clase.", "InformaciÃ³n", MessageBoxButton.OK, MessageBoxImage.Information);
                return;
            }

            int idx = 1;
            string clsName = $"Class{idx}";
            while (_currentProject.Classes.Any(c => string.Equals(Path.GetFileNameWithoutExtension(c.AbsolutePath), clsName, StringComparison.OrdinalIgnoreCase)) ||
                   File.Exists(Path.Combine(_currentProject.ProjectDirectory, $"{clsName}.cls")))
            {
                idx++;
                clsName = $"Class{idx}";
            }

            string clsPath = Path.Combine(_currentProject.ProjectDirectory, $"{clsName}.cls");
            string clsContent =
                "VERSION 1.0 CLASS\r\n" +
                "BEGIN\r\n" +
                "  MultiUse = -1  'True\r\n" +
                "  Persistable = 0  'NotPersistable\r\n" +
                "  DataBindingBehavior = 0  'vbNone\r\n" +
                "  DataSourceBehavior  = 0  'vbNone\r\n" +
                "  MTSTransactionMode  = 0  'NotAnMTSObject\r\n" +
                "END\r\n" +
                $"Attribute VB_Name = \"{clsName}\"\r\n" +
                "Attribute VB_GlobalNameSpace = False\r\n" +
                "Attribute VB_Creatable = True\r\n" +
                "Attribute VB_PredeclaredId = False\r\n" +
                "Attribute VB_Exposed = False\r\n" +
                "Option Explicit\r\n\r\n";

            File.WriteAllText(clsPath, clsContent, Encoding.GetEncoding(1252));

            string vbpText = File.ReadAllText(_currentProject.ProjectFilePath, Encoding.GetEncoding(1252));
            string newEntry = $"Class={clsName}; {clsName}.cls\r\n";
            vbpText += "\r\n" + newEntry;
            File.WriteAllText(_currentProject.ProjectFilePath, vbpText, Encoding.GetEncoding(1252));

            LoadProject(_currentProject.ProjectFilePath);
            OpenFile(clsPath);
            SetStatusMessage($"Clase '{clsName}.cls' agregada al proyecto.");
        }
        catch (Exception ex)
        {
            AppLogger.Error("Error al agregar clase", ex);
            MessageBox.Show($"Error al crear la clase:\n\n{ex.Message}", "Error", MessageBoxButton.OK, MessageBoxImage.Error);
        }
    }

    private void MenuAddUserControl_Click(object sender, RoutedEventArgs e)
    {
        try
        {
            if (_currentProject == null)
            {
                MessageBox.Show("Debes tener un proyecto abierto para agregar un control de usuario.", "Información", MessageBoxButton.OK, MessageBoxImage.Information);
                return;
            }

            int idx = 1;
            string ucName = $"UserControl{idx}";
            while (_currentProject.UserControls.Any(u => string.Equals(Path.GetFileNameWithoutExtension(u.AbsolutePath), ucName, StringComparison.OrdinalIgnoreCase)) ||
                   File.Exists(Path.Combine(_currentProject.ProjectDirectory, $"{ucName}.ctl")))
            {
                idx++;
                ucName = $"UserControl{idx}";
            }

            string ucPath = Path.Combine(_currentProject.ProjectDirectory, $"{ucName}.ctl");
            string ucContent =
                "VERSION 5.00\r\n" +
                $"Begin VB.UserControl {ucName}\r\n" +
                "   ClientHeight    =   3600\r\n" +
                "   ClientLeft      =   0\r\n" +
                "   ClientTop       =   0\r\n" +
                "   ClientWidth     =   4800\r\n" +
                "   ScaleHeight     =   3600\r\n" +
                "   ScaleWidth      =   4800\r\n" +
                "End\r\n" +
                $"Attribute VB_Name = \"{ucName}\"\r\n" +
                "Attribute VB_GlobalNameSpace = False\r\n" +
                "Attribute VB_Creatable = True\r\n" +
                "Attribute VB_PredeclaredId = False\r\n" +
                "Attribute VB_Exposed = True\r\n" +
                "Option Explicit\r\n\r\n";

            File.WriteAllText(ucPath, ucContent, Encoding.GetEncoding(1252));

            string vbpText = File.ReadAllText(_currentProject.ProjectFilePath, Encoding.GetEncoding(1252));
            string newEntry = $"UserControl={ucName}.ctl\r\n";
            vbpText += "\r\n" + newEntry;
            File.WriteAllText(_currentProject.ProjectFilePath, vbpText, Encoding.GetEncoding(1252));

            LoadProject(_currentProject.ProjectFilePath);
            OpenFile(ucPath);
            SetStatusMessage($"Control de usuario '{ucName}.ctl' agregado y proyectado en la Caja de Herramientas.");
            AppLogger.Info($"Control de usuario agregado al proyecto: {ucPath}");
        }
        catch (Exception ex)
        {
            AppLogger.Error("Error al agregar control de usuario", ex);
            MessageBox.Show($"Error al crear el control de usuario:\n\n{ex.Message}", "Error", MessageBoxButton.OK, MessageBoxImage.Error);
        }
    }

    private void MenuReferences_Click(object sender, RoutedEventArgs e)
    {
        ShowReferencesDialog();
    }

    private void ShowReferencesDialog()
    {
        if (_currentProject == null)
        {
            MessageBox.Show("Debes abrir o crear un proyecto para gestionar sus referencias de bibliotecas de tipos.", "Referencias del Proyecto", MessageBoxButton.OK, MessageBoxImage.Information);
            return;
        }

        var dlg = new Dialogs.ReferencesWindow(_currentProject)
        {
            Owner = this
        };

        if (dlg.ShowDialog() == true)
        {
            // 1. Registrar TypeLibs seleccionadas en IntelliSense para autocompletado y catálogo de miembros
            foreach (var r in _currentProject.References)
            {
                if (!string.IsNullOrEmpty(r.FilePath) && File.Exists(r.FilePath))
                {
                    if (OcxTypeLibReader.TryReadTypeLib(r.FilePath, out var lib, out _) && lib != null)
                    {
                        VbControlMemberCatalog.RegisterOcxLibrary(lib);
                    }
                }
            }

            // 2. Persistir lista completa de referencias en el archivo .vbp
            UpdateProjectReferencesInVbpFile(_currentProject);

            SetStatusMessage($"Referencias actualizadas: {_currentProject.References.Count} bibliotecas enlazadas.");
            AppLogger.Info($"Referencias del proyecto '{_currentProject.Name}' actualizadas. Total: {_currentProject.References.Count}");
        }
    }

    private void UpdateProjectReferencesInVbpFile(VB6Project project)
    {
        if (project == null || string.IsNullOrEmpty(project.ProjectFilePath) || !File.Exists(project.ProjectFilePath))
            return;

        try
        {
            var lines = File.ReadAllLines(project.ProjectFilePath, Encoding.GetEncoding(1252)).ToList();

            // Encontrar el primer índice donde estaban las referencias o insertar antes de Form=/Object=
            int insertIndex = -1;
            for (int i = 0; i < lines.Count; i++)
            {
                if (lines[i].TrimStart().StartsWith("Reference=", StringComparison.OrdinalIgnoreCase))
                {
                    insertIndex = i;
                    break;
                }
            }

            // Si no había referencias previas, buscar Form= o Object= o Startup=
            if (insertIndex < 0)
            {
                for (int i = 0; i < lines.Count; i++)
                {
                    string trimmed = lines[i].TrimStart();
                    if (trimmed.StartsWith("Object=", StringComparison.OrdinalIgnoreCase) ||
                        trimmed.StartsWith("Form=", StringComparison.OrdinalIgnoreCase) ||
                        trimmed.StartsWith("Module=", StringComparison.OrdinalIgnoreCase) ||
                        trimmed.StartsWith("Class=", StringComparison.OrdinalIgnoreCase) ||
                        trimmed.StartsWith("Startup=", StringComparison.OrdinalIgnoreCase))
                    {
                        insertIndex = i;
                        break;
                    }
                }
            }

            if (insertIndex < 0) insertIndex = lines.Count;

            // Remover todas las líneas Reference= existentes
            lines.RemoveAll(l => l.TrimStart().StartsWith("Reference=", StringComparison.OrdinalIgnoreCase));

            if (insertIndex > lines.Count) insertIndex = lines.Count;

            // Insertar las referencias actualizadas en orden de prioridad
            var refLines = project.References
                .Select(r => !string.IsNullOrEmpty(r.RawLine)
                    ? r.RawLine
                    : $"Reference=*\\G{(r.Guid.StartsWith('{') ? r.Guid : "{" + r.Guid + "}")}#{r.MajorVersion}.{r.MinorVersion}#{r.Lcid}#{r.FilePath}#{r.Description}")
                .ToList();

            lines.InsertRange(insertIndex, refLines);

            File.WriteAllLines(project.ProjectFilePath, lines, Encoding.GetEncoding(1252));
        }
        catch (Exception ex)
        {
            AppLogger.Error($"Error al actualizar referencias en {project.ProjectFilePath}: {ex.Message}", ex);
        }
    }

    private void MenuComponents_Click(object sender, RoutedEventArgs e)
    {
        ShowComponentsDialog();
    }

    private void ShowComponentsDialog()
    {
        var dlg = new Dialogs.ComponentsWindow(_currentProject)
        {
            Owner = this
        };

        if (dlg.ShowDialog() == true)
        {
            int addedCount = 0;
            int totalTools = 0;

            // 1. Procesar componentes seleccionados
            foreach (var item in dlg.SelectedItems)
            {
                var lib = item.LibraryInfo;
                if (lib == null && !string.IsNullOrEmpty(item.FilePath) && File.Exists(item.FilePath))
                {
                    if (OcxTypeLibReader.TryReadTypeLib(item.FilePath, out var readLib, out _))
                    {
                        lib = readLib;
                        item.LibraryInfo = readLib;
                    }
                }

                if (lib != null)
                {
                    // Registrar en el catÃ¡logo de miembros de IntelliSense
                    VbControlMemberCatalog.RegisterOcxLibrary(lib);

                    // Si es control visual o contiene controles, registrar en la caja de herramientas (Toolbox)
                    if (item.IsControl || lib.Controls.Any(c => c.IsControl))
                    {
                        ControlToolboxRegistry.RegisterOcxTools(lib);
                        totalTools += lib.Controls.Count(c => c.IsControl);
                    }

                    // Agregar al proyecto actual si estÃ¡ abierto
                    if (_currentProject != null)
                    {
                        string relPath = !string.IsNullOrEmpty(_currentProject.ProjectDirectory) && lib.FilePath.StartsWith(_currentProject.ProjectDirectory, StringComparison.OrdinalIgnoreCase)
                            ? Path.GetRelativePath(_currentProject.ProjectDirectory, lib.FilePath)
                            : Path.GetFileName(lib.FilePath);

                        _currentProject.AddActiveXControl(lib, relPath);

                        // Persistir directiva Object= o Reference= en el archivo .vbp en disco
                        try
                        {
                            if (File.Exists(_currentProject.ProjectFilePath))
                            {
                                string vbpContent = File.ReadAllText(_currentProject.ProjectFilePath, Encoding.GetEncoding(1252));
                                string guidFormatted = lib.Guid.StartsWith('{') ? lib.Guid : "{" + lib.Guid + "}";

                                if (item.IsControl || lib.Controls.Any(c => c.IsControl))
                                {
                                    string objLine = $"Object={guidFormatted}#{lib.MajorVersion}.{lib.MinorVersion}#0; {Path.GetFileName(lib.FilePath)}";
                                    if (!vbpContent.Contains(guidFormatted, StringComparison.OrdinalIgnoreCase))
                                    {
                                        int firstForm = vbpContent.IndexOf("Form=", StringComparison.OrdinalIgnoreCase);
                                        if (firstForm >= 0)
                                        {
                                            vbpContent = vbpContent.Insert(firstForm, objLine + "\r\n");
                                        }
                                        else
                                        {
                                            vbpContent += "\r\n" + objLine;
                                        }
                                        File.WriteAllText(_currentProject.ProjectFilePath, vbpContent, Encoding.GetEncoding(1252));
                                    }
                                }
                                else
                                {
                                    // Referencia COM / DLL ActiveX
                                    string refLine = $"Reference=*{guidFormatted}#{lib.MajorVersion}.{lib.MinorVersion}#0#{lib.FilePath}#{lib.Description}";
                                    if (!vbpContent.Contains(guidFormatted, StringComparison.OrdinalIgnoreCase))
                                    {
                                        int firstForm = vbpContent.IndexOf("Form=", StringComparison.OrdinalIgnoreCase);
                                        if (firstForm >= 0)
                                        {
                                            vbpContent = vbpContent.Insert(firstForm, refLine + "\r\n");
                                        }
                                        else
                                        {
                                            vbpContent += "\r\n" + refLine;
                                        }
                                        File.WriteAllText(_currentProject.ProjectFilePath, vbpContent, Encoding.GetEncoding(1252));
                                    }
                                }
                            }
                        }
                        catch (Exception ex)
                        {
                            AppLogger.Warn($"No se pudo persistir la lÃ­nea del componente en el archivo VBP: {ex.Message}");
                        }
                    }

                    addedCount++;
                }
            }

            // 2. Procesar componentes deseleccionados
            foreach (var item in dlg.DeselectedItems)
            {
                string libName = !string.IsNullOrEmpty(item.LibraryName) ? item.LibraryName : Path.GetFileNameWithoutExtension(item.FilePath);

                // Desregistrar de VbControlMemberCatalog por nombre, ruta y GUID
                VbControlMemberCatalog.UnregisterOcxLibrary(libName);
                if (!string.IsNullOrEmpty(item.FilePath)) VbControlMemberCatalog.UnregisterOcxLibrary(item.FilePath);
                if (!string.IsNullOrEmpty(item.Guid)) VbControlMemberCatalog.UnregisterOcxLibrary(item.Guid);

                // Desregistrar de ControlToolboxRegistry por nombre y por prefijo
                ControlToolboxRegistry.UnregisterOcxTools(libName);
                if (item.LibraryInfo != null && !string.IsNullOrEmpty(item.LibraryInfo.LibraryName))
                {
                    ControlToolboxRegistry.UnregisterOcxTools(item.LibraryInfo.LibraryName);
                }

                // Remover del proyecto en memoria
                if (_currentProject != null)
                {
                    _currentProject.RemoveActiveXControl(libName);
                    if (!string.IsNullOrEmpty(item.FilePath)) _currentProject.RemoveActiveXControl(item.FilePath);
                    if (!string.IsNullOrEmpty(item.Guid)) _currentProject.RemoveActiveXControl(item.Guid);
                    _currentProject.RemoveReference(item.Guid);
                    if (!string.IsNullOrEmpty(item.FilePath)) _currentProject.RemoveReference(item.FilePath);

                    if (File.Exists(_currentProject.ProjectFilePath))
                    {
                        try
                        {
                            string vbpContent = File.ReadAllText(_currentProject.ProjectFilePath, Encoding.GetEncoding(1252));
                            string cleanGuid = item.Guid.Trim('{', '}');
                            string fileName = Path.GetFileName(item.FilePath);
                            string[] lines = vbpContent.Split(["\r\n", "\r", "\n"], StringSplitOptions.None);

                            var filteredLines = lines.Where(l =>
                            {
                                if (!string.IsNullOrEmpty(cleanGuid) && l.Contains(cleanGuid, StringComparison.OrdinalIgnoreCase))
                                    return false;
                                if (!string.IsNullOrEmpty(fileName) && l.Contains(fileName, StringComparison.OrdinalIgnoreCase) && (l.StartsWith("Object=", StringComparison.OrdinalIgnoreCase) || l.StartsWith("Reference=", StringComparison.OrdinalIgnoreCase)))
                                    return false;
                                return true;
                            });

                            string newContent = string.Join("\r\n", filteredLines);
                            if (newContent != vbpContent)
                            {
                                File.WriteAllText(_currentProject.ProjectFilePath, newContent, Encoding.GetEncoding(1252));
                            }
                        }
                        catch (Exception ex)
                        {
                            AppLogger.Warn($"No se pudo remover la directiva del componente deseleccionado en VBP: {ex.Message}");
                        }
                    }
                }
            }

            // 3. Refrescar caja de herramientas en modo DiseÃ±o
            MainToolboxPanel.ReloadTools();

            // 3b. Refrescar superficies de diseÃ±o abiertas para re-resolver controles OCX que estaban pendientes
            foreach (var item in DocumentsTabControl.Items)
            {
                if (item is EditorTabItem tab && tab.DesignSurface != null && tab.DesignModel != null)
                {
                    foreach (var ctrl in tab.DesignModel.GetAllControls())
                    {
                        if (ctrl.IsUnresolved && VbControlMemberCatalog.IsControlRegistered(ctrl.TypeName))
                        {
                            ctrl.IsUnresolved = false;
                            ctrl.UnresolvedErrorMessage = null;
                        }
                    }
                    tab.DesignSurface.RefreshCanvas();
                }
            }

            SetStatusMessage($"Componentes actualizados: {addedCount} componentes activos ({totalTools} controles disponibles en Toolbox e IntelliSense).");
        }
    }

    private void LoadProjectActiveXComponents(VB6Project project)
    {
        if (project == null) return;

        int loadedCount = 0;
        foreach (var item in project.ActiveXControls)
        {
            string? resolvedPath = OcxTypeLibReader.ResolveOcxPath(item.RelativePath, project.ProjectDirectory, item.Guid);
            if (string.IsNullOrEmpty(resolvedPath) && !string.IsNullOrEmpty(item.AbsolutePath) && File.Exists(item.AbsolutePath))
            {
                resolvedPath = item.AbsolutePath;
            }

            if (!string.IsNullOrEmpty(resolvedPath) && File.Exists(resolvedPath))
            {
                if (OcxTypeLibReader.TryReadTypeLib(resolvedPath, out var lib, out _))
                {
                    VbControlMemberCatalog.RegisterOcxLibrary(lib!);
                    ControlToolboxRegistry.RegisterOcxTools(lib!);
                    if (!project.LoadedOcxLibraries.Contains(lib!))
                    {
                        project.LoadedOcxLibraries.Add(lib!);
                    }
                    loadedCount++;
                }
            }
        }

        if (loadedCount > 0)
        {
            MainToolboxPanel.ReloadTools();
            AppLogger.Info($"Se cargaron {loadedCount} componentes ActiveX del proyecto '{project.Name}'.");
        }
    }

    private void MenuOpenProject_Click(object sender, RoutedEventArgs e)
    {
        var dialog = new OpenFileDialog
        {
            Title = "Abrir Proyecto o Grupo de Proyectos ViBa7 (Compatibilidad con VB6)",
            Filter = "Proyectos y Grupos ViBa7 (*.vbp;*.vbg)|*.vbp;*.vbg|Grupos de Proyectos (*.vbg)|*.vbg|Proyectos ViBa7 (*.vbp)|*.vbp|Todos los archivos (*.*)|*.*"
        };

        if (dialog.ShowDialog() == true)
        {
            LoadProject(dialog.FileName);
        }
    }

    private void MenuOpenFile_Click(object sender, RoutedEventArgs e)
    {
        var dialog = new OpenFileDialog
        {
            Title = "Abrir Archivo de CÃ³digo ViBa7 (Compatibilidad con VB6)",
            Filter = "Archivos de CÃ³digo ViBa7 (*.bas;*.cls;*.frm;*.ctl;*.pag;*.dob;*.dsr)|*.bas;*.cls;*.frm;*.ctl;*.pag;*.dob;*.dsr|MÃ³dulos (*.bas)|*.bas|Clases (*.cls)|*.cls|Formularios (*.frm)|*.frm|User Controls (*.ctl)|*.ctl|PÃ¡ginas de Propiedades (*.pag)|*.pag|Documentos de Usuario (*.dob)|*.dob|DiseÃ±adores (*.dsr)|*.dsr|Todos los archivos (*.*)|*.*"
        };

        if (dialog.ShowDialog() == true)
        {
            OpenFile(dialog.FileName);
        }
    }

    private void MenuSave_Click(object sender, RoutedEventArgs e)
    {
        if (ActiveTab == null) return;

        var result = ActiveTab.Save(_settings.CreateBackupBeforeSave);
        switch (result.Status)
        {
            case SaveStatus.Success:
                if (ActiveTab.Document.FilePath?.EndsWith(".ctl", StringComparison.OrdinalIgnoreCase) == true)
                {
                    _currentProject?.InvalidateUserControlCache();
                    _currentProjectGroup?.InvalidateUserControlCache();

                    foreach (var item in DocumentsTabControl.Items)
                    {
                        if (item is EditorTabItem tab && tab.DesignSurface != null)
                        {
                            tab.DesignSurface.RefreshCanvas();
                        }
                    }

                    if (_currentProjectGroup != null)
                        ControlToolboxRegistry.RegisterUserControlTools(_currentProjectGroup);
                    else if (_currentProject != null)
                        ControlToolboxRegistry.RegisterUserControlTools(_currentProject);

                    MainToolboxPanel.ReloadTools();
                }
                SetStatusMessage($"'{ActiveTab.Document.DisplayName}' guardado exitosamente.");
                break;
            case SaveStatus.NotModified:
                SetStatusMessage($"'{ActiveTab.Document.DisplayName}' no tiene cambios.");
                break;
            case SaveStatus.ReadOnlyFile:
            case SaveStatus.ExternalConflict:
            case SaveStatus.Error:
                MessageBox.Show(result.Message, "Error al guardar", MessageBoxButton.OK, MessageBoxImage.Warning);
                SetStatusMessage(result.Message);
                break;
        }
    }

    private void MenuSaveAs_Click(object sender, RoutedEventArgs e)
    {
        if (ActiveTab == null) return;

        var dialog = new SaveFileDialog
        {
            Title = "Guardar como",
            FileName = ActiveTab.Document.DisplayName,
            Filter = "Archivos de CÃ³digo VB6 (*.bas;*.cls;*.frm)|*.bas;*.cls;*.frm|Todos los archivos (*.*)|*.*"
        };

        if (dialog.ShowDialog() == true)
        {
            ActiveTab.Document.FilePath = dialog.FileName;
            ActiveTab.Document.DisplayName = Path.GetFileName(dialog.FileName);
            ActiveTab.Document.IsDirty = true;
            MenuSave_Click(sender, e);
        }
    }

    private void MenuSaveAll_Click(object sender, RoutedEventArgs e)
    {
        int count = 0;
        bool userControlSaved = false;
        foreach (var item in DocumentsTabControl.Items)
        {
            if (item is EditorTabItem tab && tab.Document.IsDirty)
            {
                var result = tab.Save(_settings.CreateBackupBeforeSave);
                if (result.Status == SaveStatus.Success)
                {
                    count++;
                    if (tab.Document.FilePath?.EndsWith(".ctl", StringComparison.OrdinalIgnoreCase) == true)
                    {
                        userControlSaved = true;
                    }
                }
            }
        }

        if (userControlSaved)
        {
            _currentProject?.InvalidateUserControlCache();
            _currentProjectGroup?.InvalidateUserControlCache();

            foreach (var item in DocumentsTabControl.Items)
            {
                if (item is EditorTabItem tab && tab.DesignSurface != null)
                {
                    tab.DesignSurface.RefreshCanvas();
                }
            }

            if (_currentProjectGroup != null)
                ControlToolboxRegistry.RegisterUserControlTools(_currentProjectGroup);
            else if (_currentProject != null)
                ControlToolboxRegistry.RegisterUserControlTools(_currentProject);

            MainToolboxPanel.ReloadTools();
        }

        SetStatusMessage(count > 0 ? $"Se guardaron {count} documentos modificados." : "Todos los documentos estÃ¡n actualizados.");
    }

    private void MenuCloseDoc_Click(object sender, RoutedEventArgs e)
    {
        if (ActiveTab != null)
        {
            CloseTab(ActiveTab);
        }
    }

    private void MenuCloseAll_Click(object sender, RoutedEventArgs e)
    {
        CloseProjectAndAllDocuments();
    }

    private void MenuSaveProjectGroup_Click(object sender, RoutedEventArgs e)
    {
        if (_currentProjectGroup == null) return;
        try
        {
            _currentProjectGroup.Save();
            SetStatusMessage($"Grupo de proyectos '{_currentProjectGroup.Name}' guardado exitosamente.");
        }
        catch (Exception ex)
        {
            MessageBox.Show($"Error al guardar grupo de proyectos:\n\n{ex.Message}", "Guardar Grupo", MessageBoxButton.OK, MessageBoxImage.Error);
        }
    }

    private void MenuSetStartupProject_Click(object sender, RoutedEventArgs e)
    {
        if (_currentProjectGroup == null) return;

        var targetProj = _currentProject;
        if (targetProj == null || _currentProjectGroup.IsPrimaryProject(targetProj))
        {
            targetProj = _currentProjectGroup.SecondaryProjects.FirstOrDefault();
        }

        if (targetProj != null)
        {
            _currentProjectGroup.SetPrimaryProject(targetProj);
            _currentProject = targetProj;
            RefreshProjectTree();
            UpdateMakeExeMenuState();
            SetStatusMessage($"'{targetProj.Name}' establecido como Proyecto Principal (Inicio).");
        }
    }

    private void UpdateMakeExeMenuState()
    {
        if (MenuMakeExe == null) return;

        var projToBuild = _currentProject ?? _currentProjectGroup?.PrimaryProject;
        if (projToBuild != null)
        {
            string name = !string.IsNullOrWhiteSpace(projToBuild.Name) ? projToBuild.Name : "Proyecto1";
            string roleSuffix = _currentProjectGroup != null && _currentProjectGroup.IsPrimaryProject(projToBuild) ? " (Principal)" : "";
            string header = $"Generar _{name}.exe{roleSuffix}...";
            MenuMakeExe.Header = header;
            MenuMakeExe.IsEnabled = true;
            if (MenuProjectMakeExe != null)
            {
                MenuProjectMakeExe.Header = header;
                MenuProjectMakeExe.IsEnabled = true;
            }
            if (MenuProjectCompileSubmenu != null) MenuProjectCompileSubmenu.IsEnabled = true;
            if (BtnToolbarMakeExe != null) BtnToolbarMakeExe.IsEnabled = true;
        }
        else
        {
            MenuMakeExe.Header = "Generar _Ejecutable...";
            MenuMakeExe.IsEnabled = false;
            if (MenuProjectMakeExe != null)
            {
                MenuProjectMakeExe.Header = "Generar _Ejecutable...";
                MenuProjectMakeExe.IsEnabled = false;
            }
            if (MenuProjectCompileSubmenu != null) MenuProjectCompileSubmenu.IsEnabled = false;
            if (BtnToolbarMakeExe != null) BtnToolbarMakeExe.IsEnabled = false;
        }
    }

    private void MenuMakeExe_Click(object sender, RoutedEventArgs e)
        => OpenMakeProjectExeDialog();

    private void MenuCompileWin64_Click(object sender, RoutedEventArgs e)
        => OpenMakeProjectExeDialog(ProjectModel.Compilation.Vb7cTargetArchitecture.Win64);

    private void MenuCompileWin32_Click(object sender, RoutedEventArgs e)
        => OpenMakeProjectExeDialog(ProjectModel.Compilation.Vb7cTargetArchitecture.Win32);

    private void MenuCompileBoth_Click(object sender, RoutedEventArgs e)
        => OpenMakeProjectExeDialog(ProjectModel.Compilation.Vb7cTargetArchitecture.Both);

    private void MenuCheckSyntax_Click(object sender, RoutedEventArgs e)
        => OpenMakeProjectExeDialog(null, checkOnly: true);

    private void OpenMakeProjectExeDialog(
        ProjectModel.Compilation.Vb7cTargetArchitecture? initialTarget = null,
        bool checkOnly = false)
    {
        var targetProject = _currentProjectGroup?.PrimaryProject ?? _currentProject;
        if (targetProject == null)
        {
            MessageBox.Show("No hay ningún proyecto activo cargado para compilar.\n\nPor favor abra o cree un proyecto primero.", "Compilar Proyecto (vb7c)", MessageBoxButton.OK, MessageBoxImage.Information);
            return;
        }

        // Guardar automáticamente pestañas abiertas modificadas para que vb7c.exe compile el código más reciente en disco
        foreach (var item in DocumentsTabControl.Items)
        {
            if (item is EditorTabItem tab && tab.Document.IsDirty && !string.IsNullOrWhiteSpace(tab.Document.FilePath))
            {
                try
                {
                    tab.Save(_settings.CreateBackupBeforeSave);
                }
                catch (Exception ex)
                {
                    AppLogger.Warn($"No se pudo guardar automáticamente {tab.Document.FilePath} antes de compilar: {ex.Message}");
                }
            }
        }

        var dlg = new MakeProjectExeDialog(targetProject, initialTarget, checkOnly)
        {
            Owner = this
        };

        if (dlg.ShowDialog() == true && dlg.Vb7cResults.Count > 0)
        {
            string summary = string.Join(" | ", dlg.Vb7cResults.Select(r =>
            {
                string arch = r.Target == ProjectModel.Compilation.Vb7cTargetArchitecture.Win32 ? "x32" : "x64";
                return string.IsNullOrWhiteSpace(r.OutputPath)
                    ? $"{arch}: verificación OK"
                    : $"{arch}: {Path.GetFileName(r.OutputPath)} ({r.OutputSizeBytes:N0} bytes)";
            }));

            SetStatusMessage($"Compilación vb7c completada — {summary}");
            AppLogger.Info($"Compilación vb7c exitosa para '{targetProject.Name}': {summary}");
        }
    }

    private void MenuExit_Click(object sender, RoutedEventArgs e)
    {
        Close();
    }
    #endregion

    #region Menu Edit Actions
    private void MenuUndo_Click(object sender, RoutedEventArgs e)
    {
        if (ActiveEditor != null && ActiveEditor.CanUndo) ActiveEditor.Undo();
    }

    private void MenuRedo_Click(object sender, RoutedEventArgs e)
    {
        if (ActiveEditor != null && ActiveEditor.CanRedo) ActiveEditor.Redo();
    }

    private void MenuCut_Click(object sender, RoutedEventArgs e)
    {
        if (ActiveTab?.IsDesignerActive == true && ActiveTab.DesignSurface != null)
        {
            ActiveTab.DesignSurface.CutSelectedControls();
            return;
        }

        if (ActiveEditor != null)
        {
            string sel = ActiveEditor.SelectedText;
            if (!string.IsNullOrWhiteSpace(sel))
            {
                ClipboardRing.Instance.Add(sel);
            }
            ActiveEditor.Cut();
        }
    }

    private void MenuCopy_Click(object sender, RoutedEventArgs e)
    {
        if (ActiveTab?.IsDesignerActive == true && ActiveTab.DesignSurface != null)
        {
            ActiveTab.DesignSurface.CopySelectedControls();
            return;
        }

        if (ActiveEditor != null)
        {
            string sel = ActiveEditor.SelectedText;
            if (!string.IsNullOrWhiteSpace(sel))
            {
                ClipboardRing.Instance.Add(sel);
            }
            ActiveEditor.Copy();
        }
    }

    private void MenuPaste_Click(object sender, RoutedEventArgs e)
    {
        if (ActiveTab?.IsDesignerActive == true && ActiveTab.DesignSurface != null)
        {
            ActiveTab.DesignSurface.PasteControls();
            return;
        }

        ActiveEditor?.Paste();
    }

    private void MenuFind_Click(object sender, RoutedEventArgs e)
    {
        if (ActiveEditor == null) return;
        var dlg = new FindReplaceDialog(ActiveEditor) { Owner = this };
        dlg.Show();
    }

    private void MenuReplace_Click(object sender, RoutedEventArgs e)
    {
        if (ActiveEditor == null) return;
        var dlg = new FindReplaceDialog(ActiveEditor) { Owner = this };
        dlg.Show();
    }

    private void MenuFindInProject_Click(object sender, RoutedEventArgs e)
    {
        IReadOnlyList<VB6Project> projectsToSearch;
        if (_currentProjectGroup != null && _currentProjectGroup.Projects.Count > 0)
        {
            projectsToSearch = _currentProjectGroup.Projects;
        }
        else if (_currentProject != null)
        {
            projectsToSearch = [_currentProject];
        }
        else
        {
            MessageBox.Show("Debes abrir un proyecto .vbp o grupo .vbg para buscar.", "Buscar en Proyecto", MessageBoxButton.OK, MessageBoxImage.Information);
            return;
        }

        var dlg = new FindInProjectDialog(projectsToSearch, (filePath, line) =>
        {
            var tab = OpenFile(filePath);
            if (tab != null)
            {
                var lineObj = tab.Editor.Document.GetLineByNumber(Math.Min(line, tab.Editor.Document.LineCount));
                tab.Editor.CaretOffset = lineObj.Offset;
                tab.Editor.ScrollToLine(line);
                tab.Editor.Focus();
            }
        })
        {
            Owner = this
        };
        dlg.Show();
    }

    private void MenuGoToLine_Click(object sender, RoutedEventArgs e)
    {
        if (ActiveEditor == null) return;

        int currentLine = ActiveEditor.TextArea.Caret.Line;
        int lineCount = ActiveEditor.Document.LineCount;

        var dlg = new GoToLineDialog(currentLine, lineCount) { Owner = this };
        if (dlg.ShowDialog() == true)
        {
            int targetLine = dlg.SelectedLine;
            var line = ActiveEditor.Document.GetLineByNumber(targetLine);
            ActiveEditor.CaretOffset = line.Offset;
            ActiveEditor.ScrollToLine(targetLine);
        }
    }
    #endregion

    #region Menu View Actions
    private void BtnViewCode_Click(object sender, RoutedEventArgs e)
    {
        if (ActiveTab != null && ActiveTab.DesignSurface != null)
        {
            ActiveTab.SwitchToCodeView();
            return;
        }

        if (ProjectTreeView.SelectedItem is TreeViewItem selItem && selItem.Tag is ProjectItem item)
        {
            var tab = OpenFile(item.AbsolutePath);
            tab?.SwitchToCodeView();
        }
    }

    private void BtnViewObject_Click(object sender, RoutedEventArgs e)
    {
        if (ActiveTab != null && ActiveTab.DesignSurface != null)
        {
            ActiveTab.SwitchToDesignerView();
            return;
        }

        if (ProjectTreeView.SelectedItem is TreeViewItem selItem && selItem.Tag is ProjectItem item)
        {
            var tab = OpenFile(item.AbsolutePath);
            tab?.SwitchToDesignerView();
        }
    }

    private void MenuObjectBrowser_Click(object sender, RoutedEventArgs e)
    {
        OpenObjectBrowser();
    }

    public void OpenObjectBrowser()
    {
        var ob = new Dialogs.ObjectBrowserWindow(_currentProject)
        {
            Owner = this
        };

        ob.RequestNavigateToCode = (filePath, lineNumber) =>
        {
            var tab = OpenFile(filePath);
            if (tab != null)
            {
                Dispatcher.BeginInvoke(System.Windows.Threading.DispatcherPriority.Loaded, new Action(() =>
                {
                    tab.SwitchToCodeView();
                    tab.Editor.TextArea.Caret.Line = Math.Max(1, lineNumber);
                    tab.Editor.TextArea.Caret.Column = 1;
                    tab.Editor.ScrollTo(lineNumber, 1);
                    tab.Editor.Focus();
                }));
            }
        };

        ob.ShowDialog();
    }

    private void MenuToggleToolbox_Click(object sender, RoutedEventArgs e)
    {
        ColToolbox.Width = MenuToggleToolbox.IsChecked ? new GridLength(_settings.ToolboxWidth) : new GridLength(0);
    }

    private void MenuToggleProjectExplorer_Click(object sender, RoutedEventArgs e)
    {
        ColProjectExplorer.Width = MenuToggleProjectExplorer.IsChecked ? new GridLength(_settings.ProjectExplorerWidth) : new GridLength(0);
    }

    private void MenuToggleProperties_Click(object sender, RoutedEventArgs e)
    {
        RowProperties.Height = MenuToggleProperties.IsChecked ? new GridLength(_settings.PropertiesHeight) : new GridLength(0);
        RowPropertiesSplitter.Height = MenuToggleProperties.IsChecked ? new GridLength(4) : new GridLength(0);
    }

    private void MenuToggleCodeMap_Click(object sender, RoutedEventArgs e)
    {
        SetCodeMapVisibility(MenuToggleCodeMap.IsChecked);
    }

    private void BtnToolbarCodeMap_Click(object sender, RoutedEventArgs e)
    {
        SetCodeMapVisibility(BtnToolbarCodeMap.IsChecked == true);
    }

    private void SetCodeMapVisibility(bool isVisible)
    {
        _settings.ShowCodeMap = isVisible;

        if (!isVisible && _floatingCodeMapWindow != null)
        {
            var win = _floatingCodeMapWindow;
            _floatingCodeMapWindow = null;
            try { win.Close(); } catch { }
        }

        bool showDocked = isVisible && _floatingCodeMapWindow == null;
        double width = _settings.CodeMapWidth > 80 ? _settings.CodeMapWidth : 165.0;

        if (ColCodeMap != null && ColCodeMapSplitter != null && BorderDockedCodeMap != null)
        {
            ColCodeMap.Width = showDocked ? new GridLength(width) : new GridLength(0);
            ColCodeMap.MinWidth = showDocked ? 110 : 0;
            ColCodeMapSplitter.Width = showDocked ? new GridLength(4) : new GridLength(0);
            BorderDockedCodeMap.Visibility = showDocked ? Visibility.Visible : Visibility.Collapsed;
        }

        if (MenuToggleCodeMap != null) MenuToggleCodeMap.IsChecked = isVisible;
        if (BtnToolbarCodeMap != null) BtnToolbarCodeMap.IsChecked = isVisible;

        SyncCodeMapWithActiveTab();
    }

    private void ToggleFloatingCodeMapWindow()
    {
        if (_floatingCodeMapWindow != null)
        {
            var win = _floatingCodeMapWindow;
            _floatingCodeMapWindow = null;
            try { win.Close(); } catch { }
            SetCodeMapVisibility(true);
            SetStatusMessage("Ventana CodeMap reacoplada al editor de código.");
            return;
        }

        if (ColCodeMap.Width.Value > 80)
        {
            _settings.CodeMapWidth = ColCodeMap.Width.Value;
        }

        MainCodeMapPanel.DetachCurrentTab();
        ColCodeMap.MinWidth = 0;
        ColCodeMap.Width = new GridLength(0);
        ColCodeMapSplitter.Width = new GridLength(0);
        BorderDockedCodeMap.Visibility = Visibility.Collapsed;

        var floatWin = new CodeMapWindow
        {
            Owner = this,
            Left = Math.Max(40, Left + Width - 300),
            Top = Math.Max(40, Top + 95),
            Height = Math.Max(360, Height - 170)
        };

        floatWin.RequestRedock += () =>
        {
            if (_floatingCodeMapWindow == floatWin)
            {
                _floatingCodeMapWindow = null;
                try { floatWin.Close(); } catch { }
                SetCodeMapVisibility(true);
                SetStatusMessage("Ventana CodeMap reacoplada al editor de código.");
            }
        };

        floatWin.Closed += (_, _) =>
        {
            if (_floatingCodeMapWindow == floatWin)
            {
                _floatingCodeMapWindow = null;
                SetCodeMapVisibility(false);
            }
        };

        _floatingCodeMapWindow = floatWin;
        MenuToggleCodeMap.IsChecked = true;
        BtnToolbarCodeMap.IsChecked = true;
        floatWin.Show();
        SyncCodeMapWithActiveTab();
        SetStatusMessage("Ventana CodeMap desacoplada en modo flotante.");
    }

    private void SyncCodeMapWithActiveTab()
    {
        if (_floatingCodeMapWindow != null)
        {
            MainCodeMapPanel.DetachCurrentTab();
            _floatingCodeMapWindow.Panel.AttachToTab(ActiveTab);
            _floatingCodeMapWindow.Title = ActiveTab != null
                ? $"CodeMap — {ActiveTab.TitleWithoutExtension}"
                : "CodeMap — Navegación Rápida de Código";
        }
        else if (_settings.ShowCodeMap && MainCodeMapPanel != null)
        {
            MainCodeMapPanel.AttachToTab(ActiveTab);
        }
        else
        {
            MainCodeMapPanel?.DetachCurrentTab();
        }
    }

    private void MenuToggleStatusBar_Click(object sender, RoutedEventArgs e)
    {
        MainStatusBar.Visibility = MenuToggleStatusBar.IsChecked ? Visibility.Visible : Visibility.Collapsed;
    }

    private void MenuToggleOutput_Click(object sender, RoutedEventArgs e)
    {
        SetOutputPanelVisibility(MenuToggleOutput.IsChecked);
        if (MenuToggleOutput.IsChecked)
        {
            ShowBottomTab("Output");
        }
    }

    private void SetOutputPanelVisibility(bool isVisible)
    {
        if (RowOutput == null || RowOutputSplitter == null) return;
        double h = _settings.OutputPanelHeight > 50 ? _settings.OutputPanelHeight : 160;
        RowOutput.Height = isVisible ? new GridLength(h) : new GridLength(0);
        RowOutputSplitter.Height = isVisible ? new GridLength(4) : new GridLength(0);
        if (MenuToggleOutput != null) MenuToggleOutput.IsChecked = isVisible;
    }

    private void BottomTabRadio_Click(object sender, RoutedEventArgs e)
    {
        if (TabRadioOutput?.IsChecked == true) ShowBottomTab("Output");
        else if (TabRadioReferences?.IsChecked == true) ShowBottomTab("References");
        else if (TabRadioTasks?.IsChecked == true) ShowBottomTab("Tasks");
        else if (TabRadioAnalysis?.IsChecked == true) ShowBottomTab("Analysis");
        else if (TabRadioImmediate?.IsChecked == true) ShowBottomTab("Immediate");
        else if (TabRadioLocals?.IsChecked == true) ShowBottomTab("Locals");
        else if (TabRadioCallStack?.IsChecked == true) ShowBottomTab("CallStack");
    }

    public void ShowBottomTab(string tabName)
    {
        if (ViewOutput == null || ViewReferences == null || ViewTasks == null || ViewAnalysis == null || ViewImmediate == null || ViewLocals == null || ViewCallStack == null) return;
        if (TabRadioOutput == null || TabRadioReferences == null || TabRadioTasks == null || TabRadioAnalysis == null || TabRadioImmediate == null || TabRadioLocals == null || TabRadioCallStack == null) return;

        ViewOutput.Visibility = (tabName == "Output") ? Visibility.Visible : Visibility.Collapsed;
        ViewReferences.Visibility = (tabName == "References") ? Visibility.Visible : Visibility.Collapsed;
        ViewTasks.Visibility = (tabName == "Tasks") ? Visibility.Visible : Visibility.Collapsed;
        ViewAnalysis.Visibility = (tabName == "Analysis") ? Visibility.Visible : Visibility.Collapsed;
        ViewImmediate.Visibility = (tabName == "Immediate") ? Visibility.Visible : Visibility.Collapsed;
        ViewLocals.Visibility = (tabName == "Locals") ? Visibility.Visible : Visibility.Collapsed;
        ViewCallStack.Visibility = (tabName == "CallStack") ? Visibility.Visible : Visibility.Collapsed;

        TabRadioOutput.IsChecked = (tabName == "Output");
        TabRadioReferences.IsChecked = (tabName == "References");
        TabRadioTasks.IsChecked = (tabName == "Tasks");
        TabRadioAnalysis.IsChecked = (tabName == "Analysis");
        TabRadioImmediate.IsChecked = (tabName == "Immediate");
        TabRadioLocals.IsChecked = (tabName == "Locals");
        TabRadioCallStack.IsChecked = (tabName == "CallStack");

        SetOutputPanelVisibility(true);
    }

    public class LocalVariableDisplayItem
    {
        public string Name { get; set; } = string.Empty;
        public string Value { get; set; } = string.Empty;
        public string Type { get; set; } = string.Empty;
        public string Scope { get; set; } = string.Empty;
    }

    public class CallStackDisplayItem
    {
        public string ProcedureName { get; set; } = string.Empty;
        public string ContainerName { get; set; } = string.Empty;
        public int LineNumber { get; set; }
    }

    public void RefreshLocalsWindow()
    {
        if (_liveExecutionHost == null || LstLocals == null) return;

        var items = new List<LocalVariableDisplayItem>();
        var frame = _liveExecutionHost.Context.CurrentFrame;
        if (frame != null)
        {
            foreach (var kvp in frame.LocalVariables.OrderBy(k => k.Key))
            {
                items.Add(new LocalVariableDisplayItem
                {
                    Name = kvp.Key,
                    Value = kvp.Value.AsString(),
                    Type = kvp.Value.VarType.ToString(),
                    Scope = "Local"
                });
            }

            foreach (var kvp in _liveExecutionHost.Context.StaticVariables.OrderBy(k => k.Key))
            {
                if (kvp.Key.StartsWith(frame.ProcedureName + ".", StringComparison.OrdinalIgnoreCase))
                {
                    string varName = kvp.Key[(frame.ProcedureName.Length + 1)..];
                    items.Add(new LocalVariableDisplayItem
                    {
                        Name = varName,
                        Value = kvp.Value.AsString(),
                        Type = kvp.Value.VarType.ToString(),
                        Scope = "Static"
                    });
                }
            }
        }

        foreach (var kvp in _liveExecutionHost.Context.ModuleVariables.OrderBy(k => k.Key))
        {
            if (!kvp.Key.Contains('.'))
            {
                items.Add(new LocalVariableDisplayItem
                {
                    Name = kvp.Key,
                    Value = kvp.Value.AsString(),
                    Type = kvp.Value.VarType.ToString(),
                    Scope = "Module"
                });
            }
        }

        LstLocals.ItemsSource = items;
    }

    public void RefreshCallStackWindow()
    {
        if (_liveExecutionHost == null || LstCallStack == null) return;

        var stackItems = new List<CallStackDisplayItem>();
        foreach (var frame in _liveExecutionHost.Context.CallStack)
        {
            stackItems.Add(new CallStackDisplayItem
            {
                ProcedureName = frame.ProcedureName,
                ContainerName = frame.ModuleOrFormName ?? "(General)",
                LineNumber = frame.CurrentLineNumber
            });
        }

        LstCallStack.ItemsSource = stackItems;
    }

    private void LstCallStack_MouseDoubleClick(object sender, MouseButtonEventArgs e)
    {
        if (LstCallStack.SelectedItem is CallStackDisplayItem item)
        {
            if (item.LineNumber > 0 && ActiveEditor != null && item.LineNumber <= ActiveEditor.Document.LineCount)
            {
                ActiveEditor.ScrollToLine(item.LineNumber);
                ActiveEditor.TextArea.Caret.Line = item.LineNumber;
                ActiveEditor.Focus();
            }
        }
    }

    private void MenuImmediateWindow_Click(object sender, RoutedEventArgs e)
    {
        ShowBottomTab("Immediate");
        MainImmediateWindowControl?.TxtInput.Focus();
    }

    private void MenuToggleReferences_Click(object sender, RoutedEventArgs e)
    {
        ShowBottomTab("References");
    }

    private void MenuToggleTasks_Click(object sender, RoutedEventArgs e)
    {
        ShowBottomTab("Tasks");
        RefreshTaskList();
    }

    private void BtnClearOutput_Click(object sender, RoutedEventArgs e)
    {
        TxtOutputLog.Clear();
    }

    private void BtnCloseOutput_Click(object sender, RoutedEventArgs e)
    {
        MenuToggleOutput.IsChecked = false;
        SetOutputPanelVisibility(false);
    }

    private void MenuOpenLogsFolder_Click(object sender, RoutedEventArgs e)
    {
        try
        {
            string dir = Path.GetDirectoryName(AppLogger.LogFilePath)!;
            Process.Start(new ProcessStartInfo
            {
                FileName = dir,
                UseShellExecute = true
            });
        }
        catch (Exception ex)
        {
            AppLogger.Error("No se pudo abrir la carpeta de logs", ex);
        }
    }
    #endregion

    #region Tools & Options
    private void MenuMenuEditor_Click(object sender, RoutedEventArgs e)
    {
        OpenMenuEditor();
    }

    public void OpenMenuEditor()
    {
        if (ActiveTab == null)
        {
            MessageBox.Show("No hay ningÃºn documento activo para editar menÃºs.", "Editor de MenÃºs", MessageBoxButton.OK, MessageBoxImage.Information);
            return;
        }

        if (ActiveTab.DesignModel == null)
        {
            MessageBox.Show("El Editor de MenÃºs solo estÃ¡ disponible para formularios y controles de usuario ViBa7 (Compatibilidad con VB6) (.frm / .ctl).", "Editor de MenÃºs", MessageBoxButton.OK, MessageBoxImage.Information);
            return;
        }

        try
        {
            var editorWnd = new ViBa7.IDE.Designer.MenuEditor.MenuEditorWindow(ActiveTab.DesignModel)
            {
                Owner = this
            };

            if (editorWnd.ShowDialog() == true)
            {
                // El modelo fue actualizado con la nueva jerarquÃ­a de menÃºs
                ActiveTab.Document.Header = FormDesignSerializer.Serialize(ActiveTab.DesignModel);
                ActiveTab.Document.IsDirty = true;
                ActiveTab.DesignSurface?.RefreshVisuals();
                MainPropertyGridPanel.RefreshObjectList();
                SetStatusMessage("Estructura de menÃºs actualizada.");
            }
        }
        catch (Exception ex)
        {
            AppLogger.Error("Error al abrir el Editor de MenÃºs", ex);
            MessageBox.Show($"OcurriÃ³ un error al abrir el Editor de MenÃºs:\n\n{ex.Message}", "Editor de MenÃºs", MessageBoxButton.OK, MessageBoxImage.Error);
        }
    }

    private void MenuOptions_Click(object sender, RoutedEventArgs e)
    {
        var opt = new OptionsWindow(_settings) { Owner = this };
        if (opt.ShowDialog() == true)
        {
            // Aplicar cambios a las pestaÃ±as abiertas
            foreach (var item in DocumentsTabControl.Items)
            {
                if (item is EditorTabItem tab)
                {
                    tab.ApplyThemeSettings(_settings);
                }
            }

            UpdateExplorerModeUI();
            RefreshProjectTree();
        }
    }
    #endregion

    #region Menu Help Actions
    private void MenuAbout_Click(object sender, RoutedEventArgs e)
    {
        var about = new AboutWindow { Owner = this };
        about.ShowDialog();
    }
    #endregion

    #region Funciones Avanzadas
    private bool _isChordCtrlK;

    private void MainWindow_PreviewKeyDown(object sender, KeyEventArgs e)
    {
        // F5: Iniciar EjecuciÃ³n en Caliente / Shift+F5: Detener
        if (e.Key == Key.F5)
        {
            if ((Keyboard.Modifiers & ModifierKeys.Shift) == ModifierKeys.Shift)
            {
                MenuRunStop_Click(this, new RoutedEventArgs());
            }
            else
            {
                MenuRunStart_Click(this, new RoutedEventArgs());
            }
            e.Handled = true;
            return;
        }

        // Ctrl+Shift+B: Generar Ejecutable (Build / Make EXE)
        if (e.Key == Key.B && Keyboard.Modifiers == (ModifierKeys.Control | ModifierKeys.Shift))
        {
            MenuMakeExe_Click(this, new RoutedEventArgs());
            e.Handled = true;
            return;
        }

        // Ctrl+G: Ventana Inmediata (Immediate Window)
        if (e.Key == Key.G && Keyboard.Modifiers == ModifierKeys.Control)
        {
            MenuImmediateWindow_Click(this, new RoutedEventArgs());
            e.Handled = true;
            return;
        }

        // F2: Examinador de Objetos (VB6 Clásico)
        if (e.Key == Key.F2 && Keyboard.Modifiers == ModifierKeys.None)
        {
            OpenObjectBrowser();
            e.Handled = true;
            return;
        }

        // Ctrl+Break / Pause: Interrumpir / Pausa
        if (e.Key is Key.Pause or Key.Cancel && (Keyboard.Modifiers & ModifierKeys.Control) == ModifierKeys.Control)
        {
            MenuRunPause_Click(this, new RoutedEventArgs());
            e.Handled = true;
            return;
        }

        // F8: Paso a paso por instrucciones / Shift+F8: Paso a paso por procedimientos
        if (e.Key == Key.F8)
        {
            if ((Keyboard.Modifiers & ModifierKeys.Shift) == ModifierKeys.Shift)
            {
                MenuStepOver_Click(this, new RoutedEventArgs());
            }
            else
            {
                MenuStepInto_Click(this, new RoutedEventArgs());
            }
            e.Handled = true;
            return;
        }

        // F9: Alternar punto de interrupciÃ³n
        if (e.Key == Key.F9)
        {
            if ((Keyboard.Modifiers & (ModifierKeys.Control | ModifierKeys.Shift)) == (ModifierKeys.Control | ModifierKeys.Shift))
            {
                MenuClearAllBreakpoints_Click(this, new RoutedEventArgs());
                e.Handled = true;
                return;
            }
            if (Keyboard.Modifiers == ModifierKeys.None)
            {
                MenuToggleBreakpoint_Click(this, new RoutedEventArgs());
                e.Handled = true;
                return;
            }
        }

        // Ctrl+Shift+N: Nuevo Proyecto / Ctrl+N: Nuevo Formulario
        if (e.Key == Key.N && (Keyboard.Modifiers & ModifierKeys.Control) == ModifierKeys.Control)
        {
            if ((Keyboard.Modifiers & ModifierKeys.Shift) == ModifierKeys.Shift)
            {
                MenuNewProject_Click(this, new RoutedEventArgs());
            }
            else
            {
                MenuNewForm_Click(this, new RoutedEventArgs());
            }
            e.Handled = true;
            return;
        }

        // Ctrl+O: Abrir Proyecto o Grupo
        if (e.Key == Key.O && Keyboard.Modifiers == ModifierKeys.Control)
        {
            MenuOpenProject_Click(this, new RoutedEventArgs());
            e.Handled = true;
            return;
        }

        // Ctrl+S / Ctrl+Shift+S: Guardar / Guardar Todo
        if (e.Key == Key.S && (Keyboard.Modifiers & ModifierKeys.Control) == ModifierKeys.Control)
        {
            if ((Keyboard.Modifiers & ModifierKeys.Shift) == ModifierKeys.Shift)
            {
                MenuSaveAll_Click(this, new RoutedEventArgs());
            }
            else
            {
                MenuSave_Click(this, new RoutedEventArgs());
            }
            e.Handled = true;
            return;
        }

        // Ctrl+W: Cerrar Documento / Ctrl+Shift+W: Cerrar Todo
        if (e.Key == Key.W && (Keyboard.Modifiers & ModifierKeys.Control) == ModifierKeys.Control)
        {
            if ((Keyboard.Modifiers & ModifierKeys.Shift) == ModifierKeys.Shift)
            {
                MenuCloseAll_Click(this, new RoutedEventArgs());
            }
            else
            {
                MenuCloseDoc_Click(this, new RoutedEventArgs());
            }
            e.Handled = true;
            return;
        }

        // Ctrl+E: Editor de MenÃºs (VB6 ClÃ¡sico)
        if (e.Key == Key.E && Keyboard.Modifiers == ModifierKeys.Control)
        {
            OpenMenuEditor();
            e.Handled = true;
            return;
        }

        // F7: Ver CÃ³digo / Shift+F7: Ver DiseÃ±ador (Flujo Dual VB6)
        if (e.Key == Key.F7)
        {
            if (ActiveTab?.DesignSurface != null)
            {
                if ((Keyboard.Modifiers & ModifierKeys.Shift) == ModifierKeys.Shift)
                {
                    ActiveTab.SwitchToDesignerView();
                }
                else
                {
                    ActiveTab.SwitchToCodeView();
                }
                e.Handled = true;
                return;
            }
        }

        // IntelliSense: Ctrl+J (List Members), Ctrl+I (Parameter Info), Ctrl+Espacio (Complete Word)
        if (ActiveTab != null && !ActiveTab.IsDesignerActive)
        {
            if (Keyboard.Modifiers == ModifierKeys.Control && e.Key == Key.J)
            {
                ActiveTab.Editor.Focus();
                ActiveTab.IntelliSenseController.ShowCompletionWindow(explicitTrigger: true);
                e.Handled = true;
                return;
            }
            if (Keyboard.Modifiers == ModifierKeys.Control && e.Key == Key.I)
            {
                ActiveTab.Editor.Focus();
                ActiveTab.IntelliSenseController.ShowParameterInsight(explicitTrigger: true);
                e.Handled = true;
                return;
            }
            if (Keyboard.Modifiers == ModifierKeys.Control && e.Key == Key.Space)
            {
                ActiveTab.Editor.Focus();
                ActiveTab.IntelliSenseController.ShowCompletionWindow(explicitTrigger: true);
                e.Handled = true;
                return;
            }
        }

        // F4: Mostrar / Enfocar Ventana de Propiedades
        if (e.Key == Key.F4 && Keyboard.Modifiers == ModifierKeys.None)
        {
            if (RowProperties.Height.Value <= 30)
            {
                RowProperties.Height = new GridLength(_settings.PropertiesHeight);
                RowPropertiesSplitter.Height = new GridLength(4);
                MenuToggleProperties.IsChecked = true;
            }
            MainPropertyGridPanel.Focus();
            e.Handled = true;
            return;
        }

        // Ctrl+Alt+X: Alternar Caja de Herramientas (Toolbox)
        if (e.Key == Key.X && (Keyboard.Modifiers & (ModifierKeys.Control | ModifierKeys.Alt)) == (ModifierKeys.Control | ModifierKeys.Alt))
        {
            MenuToggleToolbox.IsChecked = !MenuToggleToolbox.IsChecked;
            ColToolbox.Width = MenuToggleToolbox.IsChecked ? new GridLength(_settings.ToolboxWidth) : new GridLength(0);
            e.Handled = true;
            return;
        }

        // Ctrl+Alt+M: Mostrar / Ocultar Ventana CodeMap
        if (e.Key == Key.M && (Keyboard.Modifiers & (ModifierKeys.Control | ModifierKeys.Alt)) == (ModifierKeys.Control | ModifierKeys.Alt))
        {
            SetCodeMapVisibility(!_settings.ShowCodeMap);
            e.Handled = true;
            return;
        }

        // Ctrl+T: Componentes ActiveX / OCX
        if (e.Key == Key.T && Keyboard.Modifiers == ModifierKeys.Control)
        {
            ShowComponentsDialog();
            e.Handled = true;
            return;
        }

        // 0. NavegaciÃ³n AtrÃ¡s / Adelante: Alt+Left o Ctrl+- / Alt+Right o Ctrl+Shift+-
        if ((e.Key == Key.Left && Keyboard.Modifiers == ModifierKeys.Alt) ||
            (e.Key == Key.OemMinus && Keyboard.Modifiers == ModifierKeys.Control))
        {
            NavigateBackward();
            e.Handled = true;
            return;
        }

        if ((e.Key == Key.Right && Keyboard.Modifiers == ModifierKeys.Alt) ||
            (e.Key == Key.OemMinus && (Keyboard.Modifiers & (ModifierKeys.Control | ModifierKeys.Shift)) == (ModifierKeys.Control | ModifierKeys.Shift)))
        {
            NavigateForward();
            e.Handled = true;
            return;
        }

        // Buscar todas las referencias: Shift+F12
        if (e.Key == Key.F12 && (Keyboard.Modifiers & ModifierKeys.Shift) == ModifierKeys.Shift)
        {
            FindReferencesForCurrentSymbol();
            e.Handled = true;
            return;
        }

        // Marcadores directos: Ctrl+F2 (alternar), F2 (siguiente), Shift+F2 (anterior), Ctrl+Shift+F2 (limpiar)
        if (e.Key == Key.F2)
        {
            if ((Keyboard.Modifiers & (ModifierKeys.Control | ModifierKeys.Shift)) == (ModifierKeys.Control | ModifierKeys.Shift))
            {
                ClearAllBookmarks();
                e.Handled = true;
                return;
            }
            if ((Keyboard.Modifiers & ModifierKeys.Control) == ModifierKeys.Control)
            {
                ToggleBookmarkAtCurrentLine();
                e.Handled = true;
                return;
            }
            if ((Keyboard.Modifiers & ModifierKeys.Shift) == ModifierKeys.Shift)
            {
                GoToPreviousBookmark();
                e.Handled = true;
                return;
            }
            if (Keyboard.Modifiers == ModifierKeys.None)
            {
                GoToNextBookmark();
                e.Handled = true;
                return;
            }
        }

        // 1. Invertir Asignaciones: Ctrl+Shift+R
        if (e.Key == Key.R && (Keyboard.Modifiers & (ModifierKeys.Control | ModifierKeys.Shift)) == (ModifierKeys.Control | ModifierKeys.Shift))
        {
            if (ActiveEditor != null)
            {
                EditorOperationsHelper.SwitchAssignment(ActiveEditor);
                SetStatusMessage("Asignaciones invertidas (A = B ? B = A).");
                e.Handled = true;
                return;
            }
        }

        // 2. Secuencia acorde Ctrl+K
        if (_isChordCtrlK)
        {
            _isChordCtrlK = false;
            if (e.Key == Key.D || e.Key == Key.F)
            {
                FormatActiveDocument();
                e.Handled = true;
                return;
            }
            if (e.Key == Key.C)
            {
                if (ActiveEditor != null)
                {
                    EditorOperationsHelper.CommentSelection(ActiveEditor);
                    SetStatusMessage("LÃ­neas comentadas.");
                }
                e.Handled = true;
                return;
            }
            if (e.Key == Key.U)
            {
                if (ActiveEditor != null)
                {
                    EditorOperationsHelper.UncommentSelection(ActiveEditor);
                    SetStatusMessage("LÃ­neas descomentadas.");
                }
                e.Handled = true;
                return;
            }
            if (e.Key == Key.K)
            {
                ToggleBookmarkAtCurrentLine();
                e.Handled = true;
                return;
            }
            if (e.Key == Key.N)
            {
                GoToNextBookmark();
                e.Handled = true;
                return;
            }
            if (e.Key == Key.P)
            {
                GoToPreviousBookmark();
                e.Handled = true;
                return;
            }
            if (e.Key == Key.L)
            {
                ClearAllBookmarks();
                e.Handled = true;
                return;
            }
            SetStatusMessage("CombinaciÃ³n Ctrl+K cancelada.");
        }
        else if (e.Key == Key.K && Keyboard.Modifiers == ModifierKeys.Control)
        {
            _isChordCtrlK = true;
            SetStatusMessage("Ctrl+K presionado. Esperando segunda tecla (D: Formatear, C: Comentar, U: Descomentar, K: Marcador, N: Siguiente, P: Anterior, L: Limpiar)...");
            e.Handled = true;
            return;
        }

        // 3. Portapapeles mÃºltiple: Ctrl+Shift+V
        if (e.Key == Key.V && (Keyboard.Modifiers & (ModifierKeys.Control | ModifierKeys.Shift)) == (ModifierKeys.Control | ModifierKeys.Shift))
        {
            OpenClipboardRingDialog();
            e.Handled = true;
            return;
        }
    }

    private void MenuToggleLineHighlight_Click(object sender, RoutedEventArgs e)
    {
        SetLineHighlightState(MenuToggleLineHighlight.IsChecked);
    }

    private void BtnToolbarToggleLineHighlight_Click(object sender, RoutedEventArgs e)
    {
        SetLineHighlightState(BtnToolbarToggleLineHighlight.IsChecked == true);
    }

    private void SetLineHighlightState(bool enabled)
    {
        _settings.EnableCurrentLineHighlight = enabled;
        MenuToggleLineHighlight.IsChecked = enabled;
        BtnToolbarToggleLineHighlight.IsChecked = enabled;

        foreach (var item in DocumentsTabControl.Items)
        {
            if (item is EditorTabItem tab)
            {
                tab.SetCurrentLineHighlightEnabled(enabled);
            }
        }

        SetStatusMessage(enabled ? "Resaltado de lÃ­nea activa activado." : "Resaltado de lÃ­nea activa desactivado.");
    }

    private void MenuToggleBranchLines_Click(object sender, RoutedEventArgs e)
    {
        SetBranchLinesState(MenuToggleBranchLines.IsChecked);
    }

    private void BtnToolbarToggleBranchLines_Click(object sender, RoutedEventArgs e)
    {
        SetBranchLinesState(BtnToolbarToggleBranchLines.IsChecked == true);
    }

    private void SetBranchLinesState(bool enabled)
    {
        _settings.EnableBranchLines = enabled;
        MenuToggleBranchLines.IsChecked = enabled;
        BtnToolbarToggleBranchLines.IsChecked = enabled;

        foreach (var item in DocumentsTabControl.Items)
        {
            if (item is EditorTabItem tab)
            {
                tab.SetBranchLinesEnabled(enabled);
            }
        }

        SetStatusMessage(enabled ? "GuÃ­as de bloques (Branch Lines) activadas." : "GuÃ­as de bloques desactivadas.");
    }

    private void MenuToggleEndOfLineDetails_Click(object sender, RoutedEventArgs e)
    {
        SetEndOfLineDetailsState(MenuToggleEndOfLineDetails.IsChecked);
    }

    private void BtnToolbarToggleEndOfLineDetails_Click(object sender, RoutedEventArgs e)
    {
        SetEndOfLineDetailsState(BtnToolbarToggleEndOfLineDetails.IsChecked == true);
    }

    private void SetEndOfLineDetailsState(bool enabled)
    {
        _settings.EnableEndOfLineDetails = enabled;
        MenuToggleEndOfLineDetails.IsChecked = enabled;
        BtnToolbarToggleEndOfLineDetails.IsChecked = enabled;

        foreach (var item in DocumentsTabControl.Items)
        {
            if (item is EditorTabItem tab)
            {
                tab.SetEndOfLineDetailsEnabled(enabled);
            }
        }

        SetStatusMessage(enabled ? "Detalles de fin de bloque (Inlay Hints) activados." : "Detalles de fin de bloque desactivados.");
    }

    private void MenuCommentBlock_Click(object sender, RoutedEventArgs e)
    {
        if (ActiveEditor != null)
        {
            EditorOperationsHelper.CommentSelection(ActiveEditor);
            SetStatusMessage("Bloque comentado exitosamente.");
        }
    }

    private void MenuUncommentBlock_Click(object sender, RoutedEventArgs e)
    {
        if (ActiveEditor != null)
        {
            EditorOperationsHelper.UncommentSelection(ActiveEditor);
            SetStatusMessage("Bloque descomentado exitosamente.");
        }
    }

    private void MenuSwitchAssignment_Click(object sender, RoutedEventArgs e)
    {
        if (ActiveEditor != null)
        {
            EditorOperationsHelper.SwitchAssignment(ActiveEditor);
            SetStatusMessage("Asignaciones invertidas exitosamente (A = B ? B = A).");
        }
    }

    private void MenuCaseUpper_Click(object sender, RoutedEventArgs e)
    {
        if (ActiveEditor != null)
        {
            EditorOperationsHelper.ConvertCase(ActiveEditor, ProjectModel.Advanced.TextCaseMode.Upper);
            SetStatusMessage("Texto convertido a MAYÃšSCULAS.");
        }
    }

    private void MenuCaseLower_Click(object sender, RoutedEventArgs e)
    {
        if (ActiveEditor != null)
        {
            EditorOperationsHelper.ConvertCase(ActiveEditor, ProjectModel.Advanced.TextCaseMode.Lower);
            SetStatusMessage("Texto convertido a minÃºsculas.");
        }
    }

    private void MenuCaseTitle_Click(object sender, RoutedEventArgs e)
    {
        if (ActiveEditor != null)
        {
            EditorOperationsHelper.ConvertCase(ActiveEditor, ProjectModel.Advanced.TextCaseMode.Title);
            SetStatusMessage("Texto convertido a Tipo TÃ­tulo.");
        }
    }

    private void MenuPropertyBuilder_Click(object sender, RoutedEventArgs e)
    {
        if (ActiveEditor == null)
        {
            MessageBox.Show("Debes abrir un archivo de cÃ³digo para usar el Asistente de Propiedades.",
                "Asistente de Propiedades", MessageBoxButton.OK, MessageBoxImage.Information);
            return;
        }

        string initialProp = ActiveEditor.SelectedText.Trim();
        var dlg = new PropertyBuilderDialog(initialProp) { Owner = this };
        if (dlg.ShowDialog() == true)
        {
            InsertCodeAtCaret(dlg.GeneratedCode, "Propiedad");
        }
    }

    private void MenuProcedureBuilder_Click(object sender, RoutedEventArgs e)
    {
        if (ActiveEditor == null)
        {
            MessageBox.Show("Debes abrir un archivo de cÃ³digo para usar el Asistente de Procedimientos.",
                "Asistente de Procedimientos", MessageBoxButton.OK, MessageBoxImage.Information);
            return;
        }

        string initialName = ActiveEditor.SelectedText.Trim();
        var dlg = new ProcedureBuilderDialog(initialName) { Owner = this };
        if (dlg.ShowDialog() == true)
        {
            InsertCodeAtCaret(dlg.GeneratedCode, "Procedimiento");
        }
    }

    private void MenuInsertSnippet_Click(object sender, RoutedEventArgs e)
    {
        if (ActiveEditor == null)
        {
            MessageBox.Show("Debes abrir un archivo de cÃ³digo para insertar snippets.",
                "Insertar Snippet", MessageBoxButton.OK, MessageBoxImage.Information);
            return;
        }

        var cm = new ContextMenu();
        foreach (var snip in SnippetManager.GetAllSnippets())
        {
            var mi = new MenuItem
            {
                Header = $"{snip.Title}  ({snip.Shortcut})",
                ToolTip = snip.Description,
                Tag = snip
            };
            mi.Click += (_, _) => InsertSnippetAtCaret(snip);
            cm.Items.Add(mi);
        }

        if (sender is FrameworkElement fe)
        {
            cm.PlacementTarget = fe;
            cm.Placement = System.Windows.Controls.Primitives.PlacementMode.Bottom;
        }
        cm.IsOpen = true;
    }

    private void InsertSnippetAtCaret(SnippetDefinition snippet)
    {
        if (ActiveEditor == null || ActiveEditor.Document == null) return;

        int caretOffset = ActiveEditor.CaretOffset;
        var line = ActiveEditor.Document.GetLineByOffset(caretOffset);
        string lineTextBeforeCaret = ActiveEditor.Document.GetText(line.Offset, caretOffset - line.Offset);

        int indentLen = 0;
        while (indentLen < lineTextBeforeCaret.Length && (lineTextBeforeCaret[indentLen] == ' ' || lineTextBeforeCaret[indentLen] == '\t'))
        {
            indentLen++;
        }
        string indent = lineTextBeforeCaret[..indentLen];

        if (SnippetManager.TryExpandSnippet(snippet.Shortcut, indent, out string expanded, out int relativeCaret))
        {
            ActiveEditor.Document.Insert(caretOffset, expanded);
            ActiveEditor.CaretOffset = caretOffset + relativeCaret;
            ActiveEditor.Focus();
            SetStatusMessage($"Snippet '{snippet.Title}' insertado.");
        }
    }

    private void MenuClipboardRing_Click(object sender, RoutedEventArgs e)
    {
        OpenClipboardRingDialog();
    }

    private void OpenClipboardRingDialog()
    {
        if (ActiveEditor == null)
        {
            MessageBox.Show("Debes abrir un archivo de cÃ³digo para pegar desde el portapapeles.",
                "Portapapeles MÃºltiple", MessageBoxButton.OK, MessageBoxImage.Information);
            return;
        }

        var dlg = new ClipboardRingDialog { Owner = this };
        if (dlg.ShowDialog() == true && !string.IsNullOrEmpty(dlg.SelectedText))
        {
            ActiveEditor.Document.Insert(ActiveEditor.CaretOffset, dlg.SelectedText);
            ActiveEditor.CaretOffset += dlg.SelectedText.Length;
            ActiveEditor.Focus();
            SetStatusMessage("Fragmento del portapapeles pegado.");
        }
    }

    private void InsertCodeAtCaret(string codeToInsert, string operationDesc)
    {
        if (ActiveEditor == null || ActiveEditor.Document == null || string.IsNullOrWhiteSpace(codeToInsert)) return;

        int caretOffset = ActiveEditor.CaretOffset;
        var line = ActiveEditor.Document.GetLineByOffset(caretOffset);
        string lineText = ActiveEditor.Document.GetText(line.Offset, line.Length);
        string prefix = (!string.IsNullOrWhiteSpace(lineText)) ? "\r\n\r\n" : "";
        string text = prefix + codeToInsert + "\r\n";

        ActiveEditor.Document.Insert(caretOffset, text);
        ActiveEditor.CaretOffset = caretOffset + text.Length;
        ActiveEditor.Focus();
        SetStatusMessage($"{operationDesc} insertado exitosamente.");
    }

    #region IntelliSense & Auto List Members
    private void MenuListMembers_Click(object sender, RoutedEventArgs e)
    {
        if (ActiveTab != null && !ActiveTab.IsDesignerActive)
        {
            ActiveTab.Editor.Focus();
            ActiveTab.IntelliSenseController.ShowCompletionWindow(explicitTrigger: true);
        }
    }

    private void MenuParameterInfo_Click(object sender, RoutedEventArgs e)
    {
        if (ActiveTab != null && !ActiveTab.IsDesignerActive)
        {
            ActiveTab.Editor.Focus();
            ActiveTab.IntelliSenseController.ShowParameterInsight(explicitTrigger: true);
        }
    }

    private void MenuCompleteWord_Click(object sender, RoutedEventArgs e)
    {
        if (ActiveTab != null && !ActiveTab.IsDesignerActive)
        {
            ActiveTab.Editor.Focus();
            ActiveTab.IntelliSenseController.ShowCompletionWindow(explicitTrigger: true);
        }
    }
    #endregion

    #region Fase 4: Formato, OrdenaciÃ³n, Diff y EstadÃ­sticas
    private void MenuFormatDocument_Click(object sender, RoutedEventArgs e)
    {
        FormatActiveDocument();
    }

    private void MenuAlignDeclarations_Click(object sender, RoutedEventArgs e)
    {
        AlignDeclarationsInActiveDocument();
    }

    private void MenuSortProcedures_Click(object sender, RoutedEventArgs e)
    {
        SortProceduresInActiveDocument();
    }

    private void MenuShowDiff_Click(object sender, RoutedEventArgs e)
    {
        ShowFileDiffForActiveDocument();
    }

    private void MenuCodeStatistics_Click(object sender, RoutedEventArgs e)
    {
        ShowCodeStatistics();
    }

    public void FormatActiveDocument()
    {
        if (ActiveEditor == null || ActiveEditor.Document == null)
        {
            SetStatusMessage("No hay ningÃºn documento activo para formatear.");
            return;
        }

        string currentText = ActiveEditor.Text;
        if (string.IsNullOrEmpty(currentText)) return;

        var options = new CodeFormatterOptions
        {
            IndentSize = _settings.TabSize > 0 ? _settings.TabSize : 4,
            UseTabs = false,
            MaxConsecutiveBlankLines = 1,
            EnsureBlankLineBetweenProcedures = true,
            AlignDeclarations = false
        };

        string formatted = CodeFormatter.FormatCode(currentText, options);
        if (!string.Equals(currentText, formatted, StringComparison.Ordinal))
        {
            int caretOffset = Math.Min(ActiveEditor.CaretOffset, formatted.Length);
            ActiveEditor.Document.BeginUpdate();
            try
            {
                ActiveEditor.Document.Text = formatted;
            }
            finally
            {
                ActiveEditor.Document.EndUpdate();
            }
            ActiveEditor.CaretOffset = caretOffset;
            SetStatusMessage("Documento formateado correctamente.");
        }
        else
        {
            SetStatusMessage("El documento ya se encuentra correctamente formateado.");
        }
    }

    public void AlignDeclarationsInActiveDocument()
    {
        if (ActiveEditor == null || ActiveEditor.Document == null)
        {
            SetStatusMessage("No hay ningÃºn documento activo.");
            return;
        }

        string currentText = ActiveEditor.Text;
        if (string.IsNullOrEmpty(currentText)) return;

        string aligned = CodeFormatter.AlignAsInDeclarations(currentText);
        if (!string.Equals(currentText, aligned, StringComparison.Ordinal))
        {
            ActiveEditor.Document.BeginUpdate();
            try
            {
                ActiveEditor.Document.Text = aligned;
            }
            finally
            {
                ActiveEditor.Document.EndUpdate();
            }
            SetStatusMessage("Declaraciones 'As' alineadas correctamente.");
        }
        else
        {
            SetStatusMessage("No se encontraron declaraciones contiguas para alinear.");
        }
    }

    public void SortProceduresInActiveDocument()
    {
        if (ActiveEditor == null || ActiveEditor.Document == null)
        {
            MessageBox.Show(this, "Debes abrir un archivo de cÃ³digo para ordenar sus procedimientos.", "Ordenar Procedimientos", MessageBoxButton.OK, MessageBoxImage.Information);
            return;
        }

        string currentText = ActiveEditor.Text;
        if (string.IsNullOrEmpty(currentText)) return;

        var dlg = new SortProceduresDialog(currentText)
        {
            Owner = this
        };

        if (dlg.ShowDialog() == true && !string.IsNullOrEmpty(dlg.ResultingCode))
        {
            if (!string.Equals(currentText, dlg.ResultingCode, StringComparison.Ordinal))
            {
                ActiveEditor.Document.BeginUpdate();
                try
                {
                    ActiveEditor.Document.Text = dlg.ResultingCode;
                }
                finally
                {
                    ActiveEditor.Document.EndUpdate();
                }
                SetStatusMessage("Procedimientos del mÃ³dulo reordenados exitosamente.");
            }
        }
    }

    public void ShowFileDiffForActiveDocument()
    {
        if (ActiveEditor == null || ActiveTab == null)
        {
            MessageBox.Show(this, "No hay ningÃºn documento activo para comparar diferencias.", "Visual Diff", MessageBoxButton.OK, MessageBoxImage.Information);
            return;
        }

        string filePath = ActiveTab.Document?.FilePath ?? string.Empty;
        string editorText = ActiveEditor.Text;
        string diskText = string.Empty;

        if (!string.IsNullOrEmpty(filePath) && File.Exists(filePath))
        {
            try
            {
                var doc = SafeFileStorage.LoadDocument(filePath);
                diskText = doc.Text;
            }
            catch
            {
                diskText = File.ReadAllText(filePath);
            }
        }

        var dlg = new FileDiffDialog(filePath, diskText, editorText, onSaveAction: () =>
        {
            MenuSave_Click(this, new RoutedEventArgs());
        })
        {
            Owner = this
        };

        dlg.ShowDialog();
    }

    public void ShowCodeStatistics()
    {
        ProjectStatisticsSummary summary;

        if (_currentProjectGroup != null && _currentProjectGroup.Projects.Count > 0)
        {
            summary = new ProjectStatisticsSummary
            {
                ProjectName = $"Grupo: {_currentProjectGroup.Name}"
            };
            foreach (var prj in _currentProjectGroup.Projects)
            {
                var prjSummary = ProjectStatistics.AnalyzeProject(prj);
                summary.Files.AddRange(prjSummary.Files);
            }
        }
        else if (_currentProject != null)
        {
            summary = ProjectStatistics.AnalyzeProject(_currentProject);
        }
        else if (ActiveEditor != null)
        {
            string filePath = ActiveTab?.Document?.FilePath ?? "Documento Activo";
            var fileStat = ProjectStatistics.AnalyzeText(ActiveEditor.Text, filePath);
            summary = new ProjectStatisticsSummary
            {
                ProjectName = Path.GetFileName(filePath),
                Files = new List<FileCodeStatistics> { fileStat }
            };
        }
        else
        {
            MessageBox.Show(this, "No hay ningÃºn proyecto ni documento abierto para calcular estadÃ­sticas.", "EstadÃ­sticas de CÃ³digo", MessageBoxButton.OK, MessageBoxImage.Information);
            return;
        }

        var dlg = new CodeStatisticsDialog(summary)
        {
            Owner = this
        };

        dlg.ShowDialog();
    }
    #endregion

    #region Fase 5: Manejo de Errores y Trazas (Tracing)
    private void MenuErrorHandler_Click(object sender, RoutedEventArgs e)
    {
        OpenErrorHandlerDialog();
    }

    private void MenuTracing_Click(object sender, RoutedEventArgs e)
    {
        OpenTracingDialog();
    }

    private void MenuRemoveTraces_Click(object sender, RoutedEventArgs e)
    {
        RemoveAllTracesFromActiveDocument();
    }

    public void OpenErrorHandlerDialog()
    {
        if (ActiveEditor == null || ActiveTab == null)
        {
            MessageBox.Show(this, "Debes abrir un archivo de cÃ³digo para gestionar el manejo de errores.", "Manejo de Errores", MessageBoxButton.OK, MessageBoxImage.Information);
            return;
        }

        string currentText = ActiveEditor.Text;
        if (string.IsNullOrEmpty(currentText)) return;

        string moduleName = Path.GetFileNameWithoutExtension(ActiveTab.Document?.FilePath ?? "") ?? "Module1";
        int caretLine = ActiveEditor.TextArea.Caret.Line;

        var dlg = new ErrorHandlerDialog(currentText, moduleName, caretLine)
        {
            Owner = this
        };

        if (dlg.ShowDialog() == true && !string.IsNullOrEmpty(dlg.ResultingCode))
        {
            if (!string.Equals(currentText, dlg.ResultingCode, StringComparison.Ordinal))
            {
                int caretOffset = Math.Min(ActiveEditor.CaretOffset, dlg.ResultingCode.Length);
                ActiveEditor.Document.BeginUpdate();
                try
                {
                    ActiveEditor.Document.Text = dlg.ResultingCode;
                }
                finally
                {
                    ActiveEditor.Document.EndUpdate();
                }
                ActiveEditor.CaretOffset = caretOffset;

                string actionDesc = dlg.IsRemoval ? "retirado de" : "aplicado a";
                SetStatusMessage($"Manejo de errores {actionDesc} {dlg.AffectedCount} procedimiento(s).");
            }
        }
    }

    public void OpenTracingDialog()
    {
        if (ActiveEditor == null || ActiveTab == null)
        {
            MessageBox.Show(this, "Debes abrir un archivo de cÃ³digo para inyectar o retirar trazas.", "InyecciÃ³n de Trazas", MessageBoxButton.OK, MessageBoxImage.Information);
            return;
        }

        string currentText = ActiveEditor.Text;
        if (string.IsNullOrEmpty(currentText)) return;

        string moduleName = Path.GetFileNameWithoutExtension(ActiveTab.Document?.FilePath ?? "") ?? "Module1";
        int caretLine = ActiveEditor.TextArea.Caret.Line;

        var dlg = new TracingDialog(currentText, moduleName, caretLine)
        {
            Owner = this
        };

        if (dlg.ShowDialog() == true && !string.IsNullOrEmpty(dlg.ResultingCode))
        {
            if (!string.Equals(currentText, dlg.ResultingCode, StringComparison.Ordinal))
            {
                int caretOffset = Math.Min(ActiveEditor.CaretOffset, dlg.ResultingCode.Length);
                ActiveEditor.Document.BeginUpdate();
                try
                {
                    ActiveEditor.Document.Text = dlg.ResultingCode;
                }
                finally
                {
                    ActiveEditor.Document.EndUpdate();
                }
                ActiveEditor.CaretOffset = caretOffset;

                string actionDesc = dlg.IsRemoval ? "retiradas de" : "inyectadas en";
                SetStatusMessage($"Trazas {actionDesc} {dlg.AffectedCount} procedimiento(s).");
            }
        }
    }

    public void RemoveAllTracesFromActiveDocument()
    {
        if (ActiveEditor == null || ActiveTab == null)
        {
            SetStatusMessage("No hay ningÃºn documento activo.");
            return;
        }

        string currentText = ActiveEditor.Text;
        if (string.IsNullOrEmpty(currentText)) return;

        string cleaned = TracingEngine.RemoveTracesFromModule(currentText, TracingOptions.DefaultTag, out int count);
        if (!string.Equals(currentText, cleaned, StringComparison.Ordinal))
        {
            int caretOffset = Math.Min(ActiveEditor.CaretOffset, cleaned.Length);
            ActiveEditor.Document.BeginUpdate();
            try
            {
                ActiveEditor.Document.Text = cleaned;
            }
            finally
            {
                ActiveEditor.Document.EndUpdate();
            }
            ActiveEditor.CaretOffset = caretOffset;
            SetStatusMessage($"Se retiraron todas las trazas de {count} procedimiento(s).");
        }
        else
        {
            SetStatusMessage("No se detectaron trazas inyectadas en el mÃ³dulo activo.");
        }
    }
    #endregion

    #region Fase 6: DiseÃ±adores y Analizador de Calidad
    private void MenuTabOrder_Click(object sender, RoutedEventArgs e)
    {
        OpenTabOrderDialog();
    }

    public void OpenTabOrderDialog()
    {
        if (ActiveTab == null || ActiveTab.Document == null)
        {
            MessageBox.Show(this, "Abre un formulario (.frm, .ctl, .pag) para gestionar el orden de tabulaciÃ³n.", "Orden de TabulaciÃ³n", MessageBoxButton.OK, MessageBoxImage.Information);
            return;
        }

        string header = ActiveTab.Document.Header ?? string.Empty;
        if (string.IsNullOrWhiteSpace(header))
        {
            MessageBox.Show(this, "El archivo actual no posee una definiciÃ³n visual de formulario/controles o es un mÃ³dulo estÃ¡ndar (.bas / .cls).", "Orden de TabulaciÃ³n", MessageBoxButton.OK, MessageBoxImage.Information);
            return;
        }

        string formName = Path.GetFileNameWithoutExtension(ActiveTab.Document.FilePath);
        var dlg = new TabOrderDialog(header, formName)
        {
            Owner = this
        };

        if (dlg.ShowDialog() == true && !string.IsNullOrEmpty(dlg.ResultingHeader))
        {
            if (!string.Equals(header, dlg.ResultingHeader, StringComparison.Ordinal))
            {
                ActiveTab.Document.Header = dlg.ResultingHeader;
                ActiveTab.Document.IsDirty = true;
                ActiveTab.UpdateHeaderDisplay();
                SetStatusMessage($"Orden de tabulaciÃ³n actualizado en '{formName}'.");
            }
        }
    }

    private void MenuHotkeys_Click(object sender, RoutedEventArgs e)
    {
        OpenHotkeyDialog();
    }

    public void OpenHotkeyDialog()
    {
        if (ActiveTab == null || ActiveTab.Document == null)
        {
            MessageBox.Show(this, "Abre un formulario (.frm, .ctl, .pag) para verificar las teclas rÃ¡pidas de acceso.", "Teclas RÃ¡pidas (Hotkeys)", MessageBoxButton.OK, MessageBoxImage.Information);
            return;
        }

        string header = ActiveTab.Document.Header ?? string.Empty;
        if (string.IsNullOrWhiteSpace(header))
        {
            MessageBox.Show(this, "El archivo actual no posee una definiciÃ³n visual de formulario/controles o es un mÃ³dulo estÃ¡ndar (.bas / .cls).", "Teclas RÃ¡pidas (Hotkeys)", MessageBoxButton.OK, MessageBoxImage.Information);
            return;
        }

        string formName = Path.GetFileNameWithoutExtension(ActiveTab.Document.FilePath);
        var dlg = new HotkeyDialog(header, formName)
        {
            Owner = this
        };

        if (dlg.ShowDialog() == true && !string.IsNullOrEmpty(dlg.ResultingHeader))
        {
            if (!string.Equals(header, dlg.ResultingHeader, StringComparison.Ordinal))
            {
                ActiveTab.Document.Header = dlg.ResultingHeader;
                ActiveTab.Document.IsDirty = true;
                ActiveTab.UpdateHeaderDisplay();
                SetStatusMessage($"Teclas rÃ¡pidas actualizadas en '{formName}'.");
            }
        }
    }

    private void MenuRunAnalysis_Click(object sender, RoutedEventArgs e)
    {
        RunCodeAnalysis();
    }

    private void BtnRunAnalysis_Click(object sender, RoutedEventArgs e)
    {
        RunCodeAnalysis();
    }

    private void BtnClearAnalysis_Click(object sender, RoutedEventArgs e)
    {
        LstAnalysis.ItemsSource = null;
        TxtAnalysisStatus.Text = "0 advertencias encontradas";
        SetStatusMessage("Lista de anÃ¡lisis de calidad limpiada.");
    }

    public void RunCodeAnalysis()
    {
        var issues = new List<AnalysisIssue>();

        if (_currentProject != null)
        {
            var projectFiles = GetSearchableFiles();
            var visited = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            foreach (var file in projectFiles)
            {
                if (visited.Add(file))
                {
                    string? openText = GetOpenDocumentText(file);
                    if (openText != null)
                    {
                        issues.AddRange(CodeAnalyzer.AnalyzeText(openText, file));
                    }
                    else
                    {
                        issues.AddRange(CodeAnalyzer.AnalyzeFile(file));
                    }
                }
            }
        }
        else if (ActiveTab != null && ActiveEditor != null)
        {
            issues.AddRange(CodeAnalyzer.AnalyzeText(ActiveEditor.Text, ActiveTab.Document.FilePath));
        }
        else
        {
            MessageBox.Show(this, "No hay ningÃºn proyecto ni archivo abierto para analizar.", "Analizador de CÃ³digo", MessageBoxButton.OK, MessageBoxImage.Information);
            return;
        }

        var sortedIssues = issues.OrderBy(i => i.Severity).ThenBy(i => i.FileName).ThenBy(i => i.LineNumber).ToList();
        LstAnalysis.ItemsSource = sortedIssues;
        TxtAnalysisStatus.Text = $"{sortedIssues.Count} advertencia(s) / sugerencia(s) encontradas";
        ShowBottomTab("Analysis");
        SetStatusMessage($"AnÃ¡lisis de calidad completado: {sortedIssues.Count} observaciÃ³n(es).");
    }

    private void LstAnalysis_MouseDoubleClick(object sender, MouseButtonEventArgs e)
    {
        if (LstAnalysis.SelectedItem is AnalysisIssue issue)
        {
            RecordCurrentNavigation();
            var tab = OpenFile(issue.FilePath);
            if (tab != null && issue.LineNumber > 0 && issue.LineNumber <= tab.Editor.Document.LineCount)
            {
                var lineObj = tab.Editor.Document.GetLineByNumber(issue.LineNumber);
                tab.Editor.CaretOffset = lineObj.Offset;
                tab.Editor.ScrollToLine(issue.LineNumber);
                tab.Editor.Focus();
                SetStatusMessage($"Navegando a advertencia: {issue.RuleId} en {Path.GetFileName(issue.FilePath)} (LÃ­nea {issue.LineNumber})");
            }
        }
    }
    #endregion

    #region NavegaciÃ³n e Historial (Alt+? / Alt+?)
    private void MenuNavBackward_Click(object sender, RoutedEventArgs e)
    {
        NavigateBackward();
    }

    private void MenuNavForward_Click(object sender, RoutedEventArgs e)
    {
        NavigateForward();
    }

    public void NavigateBackward()
    {
        string curFile = ActiveTab?.Document.FilePath ?? "";
        int curLine = ActiveEditor?.TextArea.Caret.Line ?? 1;
        int curCol = ActiveEditor?.TextArea.Caret.Column ?? 1;

        var target = NavigationHistory.Instance.NavigateBackward(curFile, curLine, curCol);
        if (target != null)
        {
            var tab = OpenFile(target.FilePath);
            if (tab != null && target.LineNumber > 0 && target.LineNumber <= tab.Editor.Document.LineCount)
            {
                var lineObj = tab.Editor.Document.GetLineByNumber(target.LineNumber);
                int targetOffset = Math.Min(lineObj.Offset + Math.Max(0, target.ColumnNumber - 1), lineObj.EndOffset);
                tab.Editor.CaretOffset = targetOffset;
                tab.Editor.ScrollToLine(target.LineNumber);
                tab.Editor.Focus();
                SetStatusMessage($"NavegaciÃ³n atrÃ¡s: {Path.GetFileName(target.FilePath)} (LÃ­nea {target.LineNumber})");
            }
        }
        else
        {
            SetStatusMessage("No hay mÃ¡s ubicaciones anteriores en el historial de navegaciÃ³n.");
        }
    }

    public void NavigateForward()
    {
        string curFile = ActiveTab?.Document.FilePath ?? "";
        int curLine = ActiveEditor?.TextArea.Caret.Line ?? 1;
        int curCol = ActiveEditor?.TextArea.Caret.Column ?? 1;

        var target = NavigationHistory.Instance.NavigateForward(curFile, curLine, curCol);
        if (target != null)
        {
            var tab = OpenFile(target.FilePath);
            if (tab != null && target.LineNumber > 0 && target.LineNumber <= tab.Editor.Document.LineCount)
            {
                var lineObj = tab.Editor.Document.GetLineByNumber(target.LineNumber);
                int targetOffset = Math.Min(lineObj.Offset + Math.Max(0, target.ColumnNumber - 1), lineObj.EndOffset);
                tab.Editor.CaretOffset = targetOffset;
                tab.Editor.ScrollToLine(target.LineNumber);
                tab.Editor.Focus();
                SetStatusMessage($"NavegaciÃ³n adelante: {Path.GetFileName(target.FilePath)} (LÃ­nea {target.LineNumber})");
            }
        }
        else
        {
            SetStatusMessage("No hay mÃ¡s ubicaciones posteriores en el historial de navegaciÃ³n.");
        }
    }
    #endregion

    #region Marcadores (Bookmarks)
    private void MenuToggleBookmark_Click(object sender, RoutedEventArgs e)
    {
        ToggleBookmarkAtCurrentLine();
    }

    private void MenuNextBookmark_Click(object sender, RoutedEventArgs e)
    {
        GoToNextBookmark();
    }

    private void MenuPrevBookmark_Click(object sender, RoutedEventArgs e)
    {
        GoToPreviousBookmark();
    }

    private void MenuClearBookmarks_Click(object sender, RoutedEventArgs e)
    {
        ClearAllBookmarks();
    }

    public void ToggleBookmarkAtCurrentLine()
    {
        if (ActiveTab == null) return;
        int line = ActiveTab.Editor.TextArea.Caret.Line;
        bool added = BookmarkManager.Instance.ToggleBookmark(ActiveTab.Document.FilePath, line);
        ActiveTab.BookmarkMargin?.InvalidateVisual();
        SetStatusMessage(added ? $"Marcador agregado en lÃ­nea {line}." : $"Marcador eliminado de lÃ­nea {line}.");
    }

    public void GoToNextBookmark()
    {
        string curFile = ActiveTab?.Document.FilePath ?? "";
        int curLine = ActiveEditor?.TextArea.Caret.Line ?? 0;

        var next = BookmarkManager.Instance.GetNextBookmark(curFile, curLine);
        if (next != null)
        {
            RecordCurrentNavigation();
            var tab = OpenFile(next.Value.FilePath);
            if (tab != null && next.Value.Line <= tab.Editor.Document.LineCount)
            {
                var lineObj = tab.Editor.Document.GetLineByNumber(next.Value.Line);
                tab.Editor.CaretOffset = lineObj.Offset;
                tab.Editor.ScrollToLine(next.Value.Line);
                tab.Editor.Focus();
                SetStatusMessage($"Marcador: {Path.GetFileName(next.Value.FilePath)} (LÃ­nea {next.Value.Line})");
            }
        }
        else
        {
            SetStatusMessage("No hay marcadores activos en el proyecto.");
        }
    }

    public void GoToPreviousBookmark()
    {
        string curFile = ActiveTab?.Document.FilePath ?? "";
        int curLine = ActiveEditor?.TextArea.Caret.Line ?? 0;

        var prev = BookmarkManager.Instance.GetPreviousBookmark(curFile, curLine);
        if (prev != null)
        {
            RecordCurrentNavigation();
            var tab = OpenFile(prev.Value.FilePath);
            if (tab != null && prev.Value.Line <= tab.Editor.Document.LineCount)
            {
                var lineObj = tab.Editor.Document.GetLineByNumber(prev.Value.Line);
                tab.Editor.CaretOffset = lineObj.Offset;
                tab.Editor.ScrollToLine(prev.Value.Line);
                tab.Editor.Focus();
                SetStatusMessage($"Marcador: {Path.GetFileName(prev.Value.FilePath)} (LÃ­nea {prev.Value.Line})");
            }
        }
        else
        {
            SetStatusMessage("No hay marcadores activos en el proyecto.");
        }
    }

    public void ClearAllBookmarks()
    {
        BookmarkManager.Instance.ClearAllBookmarks();
        foreach (var item in DocumentsTabControl.Items)
        {
            if (item is EditorTabItem tab)
            {
                tab.BookmarkMargin?.InvalidateVisual();
            }
        }
        SetStatusMessage("Todos los marcadores han sido borrados.");
    }
    #endregion

    #region BÃºsqueda de Referencias (Find References)
    private void MenuFindReferences_Click(object sender, RoutedEventArgs e)
    {
        FindReferencesForCurrentSymbol();
    }

    private void BtnSearchReferencesPrompt_Click(object sender, RoutedEventArgs e)
    {
        FindReferencesForCurrentSymbol();
    }

    private void BtnClearReferences_Click(object sender, RoutedEventArgs e)
    {
        LstReferences.ItemsSource = null;
        TxtReferencesStatus.Text = "BÃºsqueda limpiada.";
    }

    public void FindReferencesForCurrentSymbol()
    {
        string symbol = ActiveTab?.GetWordUnderCaret() ?? string.Empty;

        if (string.IsNullOrWhiteSpace(symbol))
        {
            var dlg = new InputPromptDialog("Buscar todas las referencias", "Ingresa el nombre del sÃ­mbolo, rutina o variable a buscar:")
            {
                Owner = this
            };
            if (dlg.ShowDialog() == true && !string.IsNullOrWhiteSpace(dlg.InputValue))
            {
                symbol = dlg.InputValue;
            }
            else
            {
                return;
            }
        }

        var projectFiles = GetSearchableFiles();
        if (projectFiles.Count == 0)
        {
            MessageBox.Show("Debes abrir un proyecto o archivo de cÃ³digo para buscar referencias.", "Buscar Referencias", MessageBoxButton.OK, MessageBoxImage.Information);
            return;
        }

        SetStatusMessage($"Buscando referencias de '{symbol}'...");

        var results = ReferenceFinder.FindReferences(symbol, projectFiles, path => GetOpenDocumentText(path));
        LstReferences.ItemsSource = results;
        int fileCount = results.Select(r => r.FilePath).Distinct().Count();
        TxtReferencesStatus.Text = $"Referencias de '{symbol}': {results.Count} coincidencia(s) encontrada(s) en {fileCount} archivo(s).";

        ShowBottomTab("References");
        SetStatusMessage($"Referencias de '{symbol}': {results.Count} encontrada(s).");
    }

    private void LstReferences_MouseDoubleClick(object sender, MouseButtonEventArgs e)
    {
        if (LstReferences.SelectedItem is ReferenceMatch match)
        {
            RecordCurrentNavigation();
            var tab = OpenFile(match.FilePath);
            if (tab != null && match.LineNumber > 0 && match.LineNumber <= tab.Editor.Document.LineCount)
            {
                var lineObj = tab.Editor.Document.GetLineByNumber(match.LineNumber);
                int tokenOffset = lineObj.Offset + Math.Max(0, match.ColumnNumber - 1);
                tab.Editor.CaretOffset = tokenOffset;
                tab.Editor.ScrollToLine(match.LineNumber);
                tab.Editor.Focus();
            }
        }
    }
    #endregion

    #region Explorador de Tareas (TODO Explorer)
    private List<TaskItem> _allTasks = [];

    private void BtnRefreshTasks_Click(object sender, RoutedEventArgs e)
    {
        RefreshTaskList();
    }

    private void CmbTaskFilter_SelectionChanged(object sender, SelectionChangedEventArgs e)
    {
        ApplyTaskFilter();
    }

    public void RefreshTaskList()
    {
        var projectFiles = GetSearchableFiles();
        if (projectFiles.Count == 0)
        {
            LstTasks.ItemsSource = null;
            TxtTasksStatus.Text = "No hay archivos de proyecto cargados.";
            return;
        }

        SetStatusMessage("Escaneando tareas en el proyecto...");
        _allTasks = TaskScanner.ScanTasks(projectFiles, path => GetOpenDocumentText(path));
        ApplyTaskFilter();
        SetStatusMessage($"Lista de tareas actualizada: {_allTasks.Count} tarea(s) encontrada(s).");
    }

    private void ApplyTaskFilter()
    {
        if (LstTasks == null || TxtTasksStatus == null) return;

        string filter = (CmbTaskFilter?.SelectedItem is ComboBoxItem cbi) ? (cbi.Content?.ToString() ?? "Todas") : "Todas";

        IEnumerable<TaskItem> filtered = _allTasks;
        if (filter != "Todas")
        {
            filtered = _allTasks.Where(t => string.Equals(t.Tag, filter, StringComparison.OrdinalIgnoreCase));
        }

        var list = filtered.ToList();
        LstTasks.ItemsSource = list;
        TxtTasksStatus.Text = $"{list.Count} tarea(s) visible(s) ({_allTasks.Count} en total).";
    }

    private void LstTasks_MouseDoubleClick(object sender, MouseButtonEventArgs e)
    {
        if (LstTasks.SelectedItem is TaskItem task)
        {
            RecordCurrentNavigation();
            var tab = OpenFile(task.FilePath);
            if (tab != null && task.LineNumber > 0 && task.LineNumber <= tab.Editor.Document.LineCount)
            {
                var lineObj = tab.Editor.Document.GetLineByNumber(task.LineNumber);
                tab.Editor.CaretOffset = lineObj.Offset;
                tab.Editor.ScrollToLine(task.LineNumber);
                tab.Editor.Focus();
            }
        }
    }
    #endregion

    #region Utilidades de NavegaciÃ³n y Documentos
    private List<string> GetSearchableFiles()
    {
        var files = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        if (_currentProjectGroup != null)
        {
            foreach (var proj in _currentProjectGroup.Projects)
            {
                foreach (var item in proj.Items)
                {
                    if (item.IsEditable && !string.IsNullOrWhiteSpace(item.AbsolutePath))
                    {
                        files.Add(item.AbsolutePath);
                    }
                }
            }
        }
        else if (_currentProject != null)
        {
            foreach (var item in _currentProject.Items)
            {
                if (item.IsEditable && !string.IsNullOrWhiteSpace(item.AbsolutePath))
                {
                    files.Add(item.AbsolutePath);
                }
            }
        }

        foreach (var item in DocumentsTabControl.Items)
        {
            if (item is EditorTabItem tab && !string.IsNullOrWhiteSpace(tab.Document.FilePath))
            {
                files.Add(tab.Document.FilePath);
            }
        }

        return files.ToList();
    }

    private string? GetOpenDocumentText(string filePath)
    {
        foreach (var item in DocumentsTabControl.Items)
        {
            if (item is EditorTabItem tab && string.Equals(Path.GetFullPath(tab.Document.FilePath), Path.GetFullPath(filePath), StringComparison.OrdinalIgnoreCase))
            {
                return tab.Editor.Text;
            }
        }
        return null;
    }

    private void RecordCurrentNavigation()
    {
        if (ActiveTab != null)
        {
            int line = ActiveEditor?.TextArea.Caret.Line ?? 1;
            int col = ActiveEditor?.TextArea.Caret.Column ?? 1;
            NavigationHistory.Instance.RecordNavigation(ActiveTab.Document.FilePath, line, col);
        }
    }

    public void CommentSelection()
    {
        if (ActiveEditor != null)
        {
            EditorOperationsHelper.CommentSelection(ActiveEditor);
            SetStatusMessage("LÃ­neas comentadas.");
        }
    }

    public void UncommentSelection()
    {
        if (ActiveEditor != null)
        {
            EditorOperationsHelper.UncommentSelection(ActiveEditor);
            SetStatusMessage("LÃ­neas descomentadas.");
        }
    }
    #endregion
    #endregion

    private void BtnCloseTab_Click(object sender, RoutedEventArgs e)
    {
        if (sender is Button btn && btn.Tag is EditorTabItem tabItem)
        {
            CloseTab(tabItem);
        }
    }

    #region EjecuciÃ³n en Caliente (Hot-Run / F5)

    private System.Windows.Threading.DispatcherFrame? _activeDebugFrame;

    private string? ResolveSourceFilePath(string? fileOrContainer)
    {
        if (string.IsNullOrWhiteSpace(fileOrContainer)) return null;

        if (File.Exists(fileOrContainer))
        {
            return fileOrContainer;
        }

        string cleanName = Path.GetFileNameWithoutExtension(fileOrContainer);

        // 1. Buscar en pestañas abiertas
        foreach (var item in DocumentsTabControl.Items)
        {
            if (item is EditorTabItem tab && !string.IsNullOrEmpty(tab.Document.FilePath))
            {
                if (string.Equals(tab.DesignModel?.Name, cleanName, StringComparison.OrdinalIgnoreCase) ||
                    string.Equals(Path.GetFileNameWithoutExtension(tab.Document.FilePath), cleanName, StringComparison.OrdinalIgnoreCase))
                {
                    return tab.Document.FilePath;
                }
            }
        }

        // 2. Buscar en proyecto actual o grupo
        var primary = _currentProjectGroup?.PrimaryProject ?? _currentProject;
        if (primary != null)
        {
            var form = primary.Forms.FirstOrDefault(f => f.Name.Equals(cleanName, StringComparison.OrdinalIgnoreCase) || Path.GetFileNameWithoutExtension(f.RelativePath).Equals(cleanName, StringComparison.OrdinalIgnoreCase));
            if (form != null && !string.IsNullOrEmpty(form.AbsolutePath) && File.Exists(form.AbsolutePath)) return form.AbsolutePath;

            var mod = primary.Modules.FirstOrDefault(m => m.Name.Equals(cleanName, StringComparison.OrdinalIgnoreCase) || Path.GetFileNameWithoutExtension(m.RelativePath).Equals(cleanName, StringComparison.OrdinalIgnoreCase));
            if (mod != null && !string.IsNullOrEmpty(mod.AbsolutePath) && File.Exists(mod.AbsolutePath)) return mod.AbsolutePath;

            var cls = primary.Classes.FirstOrDefault(c => c.Name.Equals(cleanName, StringComparison.OrdinalIgnoreCase) || Path.GetFileNameWithoutExtension(c.RelativePath).Equals(cleanName, StringComparison.OrdinalIgnoreCase));
            if (cls != null && !string.IsNullOrEmpty(cls.AbsolutePath) && File.Exists(cls.AbsolutePath)) return cls.AbsolutePath;

            var uc = primary.UserControls.FirstOrDefault(u => u.Name.Equals(cleanName, StringComparison.OrdinalIgnoreCase) || Path.GetFileNameWithoutExtension(u.RelativePath).Equals(cleanName, StringComparison.OrdinalIgnoreCase));
            if (uc != null && !string.IsNullOrEmpty(uc.AbsolutePath) && File.Exists(uc.AbsolutePath)) return uc.AbsolutePath;
        }

        // 3. Buscar en proyectos secundarios
        if (_currentProjectGroup != null)
        {
            foreach (var sec in _currentProjectGroup.SecondaryProjects)
            {
                var f = sec.Forms.FirstOrDefault(x => x.Name.Equals(cleanName, StringComparison.OrdinalIgnoreCase) || Path.GetFileNameWithoutExtension(x.RelativePath).Equals(cleanName, StringComparison.OrdinalIgnoreCase));
                if (f != null && !string.IsNullOrEmpty(f.AbsolutePath) && File.Exists(f.AbsolutePath)) return f.AbsolutePath;

                var m = sec.Modules.FirstOrDefault(x => x.Name.Equals(cleanName, StringComparison.OrdinalIgnoreCase) || Path.GetFileNameWithoutExtension(x.RelativePath).Equals(cleanName, StringComparison.OrdinalIgnoreCase));
                if (m != null && !string.IsNullOrEmpty(m.AbsolutePath) && File.Exists(m.AbsolutePath)) return m.AbsolutePath;

                var c = sec.Classes.FirstOrDefault(x => x.Name.Equals(cleanName, StringComparison.OrdinalIgnoreCase) || Path.GetFileNameWithoutExtension(x.RelativePath).Equals(cleanName, StringComparison.OrdinalIgnoreCase));
                if (c != null && !string.IsNullOrEmpty(c.AbsolutePath) && File.Exists(c.AbsolutePath)) return c.AbsolutePath;

                var u = sec.UserControls.FirstOrDefault(x => x.Name.Equals(cleanName, StringComparison.OrdinalIgnoreCase) || Path.GetFileNameWithoutExtension(x.RelativePath).Equals(cleanName, StringComparison.OrdinalIgnoreCase));
                if (u != null && !string.IsNullOrEmpty(u.AbsolutePath) && File.Exists(u.AbsolutePath)) return u.AbsolutePath;
            }
        }

        return null;
    }

    private bool HandleDebuggerPause()
    {
        // 0. Pausar toda la ejecución y procesos paralelos (temporizadores y ventanas de formularios en vivo)
        LiveFormWindow.PauseAllActiveForms();

        string? file = _liveExecutionHost?.Context.PausedFilePath;
        int line = _liveExecutionHost?.Context.PausedLineNumber ?? 0;

        Dispatcher.Invoke(() =>
        {
            string? resolvedPath = ResolveSourceFilePath(file);

            // 1. Abrir o activar pestaña correspondiente al archivo en pausa y cambiar a vista de código
            if (!string.IsNullOrEmpty(resolvedPath) && File.Exists(resolvedPath))
            {
                OpenFile(resolvedPath);

                if (ActiveTab != null)
                {
                    ActiveTab.SwitchToCodeView();
                }

                if (ActiveEditor != null && line > 0)
                {
                    int targetLine = Math.Min(line, ActiveEditor.Document.LineCount);
                    ActiveEditor.ScrollToLine(targetLine);
                    ActiveEditor.TextArea.Caret.Line = targetLine;
                    ActiveEditor.TextArea.Caret.Column = 1;
                }

                // 2. Mostrar puntero de ejecución (Flecha amarilla en margen + línea amarilla)
                BookmarkMargin.SetExecutionPointer(resolvedPath, line);
            }
            else
            {
                BookmarkMargin.SetExecutionPointer(file, line);
            }

            // 3. Pasar automáticamente el foco al IDE y al Editor de Código en la posición del breakpoint
            Activate();
            Topmost = true;
            Topmost = false;
            Focus();
            if (ActiveEditor != null)
            {
                ActiveEditor.Focus();
                Keyboard.Focus(ActiveEditor.TextArea);
            }

            // 4. Actualizar paneles de inspección (Variables Locales y Pila de Llamadas)
            RefreshLocalsWindow();
            RefreshCallStackWindow();
            ShowBottomTab("Locals");

            // 5. Actualizar botones de depuración
            MenuRunStart.IsEnabled = true;
            BtnToolbarRunStart.IsEnabled = true;
            MenuRunPause.IsEnabled = false;
            BtnToolbarRunPause.IsEnabled = false;
            MenuRunStop.IsEnabled = true;
            BtnToolbarRunStop.IsEnabled = true;

            SetStatusMessage($"Depuración en pausa: Línea {line} ({Path.GetFileName(resolvedPath ?? file)})");
        });

        // 6. Entrar en bucle modal para bombear mensajes de la UI del IDE mientras está en pausa
        _activeDebugFrame = new System.Windows.Threading.DispatcherFrame();
        System.Windows.Threading.Dispatcher.PushFrame(_activeDebugFrame);

        return _liveExecutionHost?.Context.State != ExecutionState.Stopped;
    }

    private void MenuRunStart_Click(object sender, RoutedEventArgs e)
    {
        if (_activeDebugFrame != null && _liveExecutionHost != null)
        {
            // Reanudar ejecución continua y procesos paralelos
            LiveFormWindow.ResumeAllActiveForms();
            _liveExecutionHost.Context.CurrentStepMode = StepMode.None;
            _liveExecutionHost.Context.State = ExecutionState.Running;
            BookmarkMargin.ClearExecutionPointer();
            SetStatusMessage("Ejecutando...");
            MenuRunStart.IsEnabled = false;
            BtnToolbarRunStart.IsEnabled = false;
            MenuRunPause.IsEnabled = true;
            BtnToolbarRunPause.IsEnabled = true;
            _activeDebugFrame.Continue = false;
            _activeDebugFrame = null;
            return;
        }

        StartHotRun();
    }

    private void MenuRunPause_Click(object sender, RoutedEventArgs e)
    {
        if (_liveExecutionHost != null)
        {
            _liveExecutionHost.Context.State = ExecutionState.Paused;
            SetStatusMessage("Ejecuci?n en pausa (Interrupci?n)");
            MenuRunStart.IsEnabled = true;
            BtnToolbarRunStart.IsEnabled = true;
            MenuRunPause.IsEnabled = false;
            BtnToolbarRunPause.IsEnabled = false;
        }
    }

    private void MenuRunStop_Click(object sender, RoutedEventArgs e)
    {
        if (_activeDebugFrame != null && _liveExecutionHost != null)
        {
            _liveExecutionHost.Context.State = ExecutionState.Stopped;
            BookmarkMargin.ClearExecutionPointer();
            _activeDebugFrame.Continue = false;
            _activeDebugFrame = null;
        }

        StopHotRun();
    }

    private void MenuStepInto_Click(object sender, RoutedEventArgs e)
    {
        if (_activeDebugFrame != null && _liveExecutionHost != null)
        {
            LiveFormWindow.ResumeAllActiveForms();
            _liveExecutionHost.Context.CurrentStepMode = StepMode.StepInto;
            _liveExecutionHost.Context.State = ExecutionState.Running;
            BookmarkMargin.ClearExecutionPointer();
            SetStatusMessage("Paso a paso por instrucciones (Step Into)");
            _activeDebugFrame.Continue = false;
            _activeDebugFrame = null;
            return;
        }

        if (_liveExecutionHost == null)
        {
            StartHotRun(StepMode.StepInto);
        }
        else
        {
            _liveExecutionHost.Context.CurrentStepMode = StepMode.StepInto;
            _liveExecutionHost.Context.State = ExecutionState.Running;
        }
    }

    private void MenuStepOver_Click(object sender, RoutedEventArgs e)
    {
        if (_activeDebugFrame != null && _liveExecutionHost != null)
        {
            LiveFormWindow.ResumeAllActiveForms();
            _liveExecutionHost.Context.CurrentStepMode = StepMode.StepOver;
            _liveExecutionHost.Context.StepOverFrameDepth = _liveExecutionHost.Context.CallStack.Count;
            _liveExecutionHost.Context.State = ExecutionState.Running;
            BookmarkMargin.ClearExecutionPointer();
            SetStatusMessage("Paso a paso por procedimientos (Step Over)");
            _activeDebugFrame.Continue = false;
            _activeDebugFrame = null;
            return;
        }

        if (_liveExecutionHost == null)
        {
            StartHotRun(StepMode.StepOver);
        }
        else
        {
            _liveExecutionHost.Context.CurrentStepMode = StepMode.StepOver;
            _liveExecutionHost.Context.StepOverFrameDepth = _liveExecutionHost.Context.CallStack.Count;
            _liveExecutionHost.Context.State = ExecutionState.Running;
        }
    }

    private void MenuToggleBreakpoint_Click(object sender, RoutedEventArgs e)
    {
        if (ActiveEditor != null && ActiveTab?.Document?.FilePath != null)
        {
            int line = ActiveEditor.TextArea.Caret.Line;
            string file = ActiveTab.Document.FilePath;
            if (_liveExecutionHost == null)
            {
                _liveExecutionHost = new LiveExecutionHost();
                MainImmediateWindowControl?.AttachHost(_liveExecutionHost);
            }

            bool added = BreakpointManager.Instance.ToggleBreakpoint(file, line);
            if (added)
            {
                _liveExecutionHost.Context.Breakpoints.Add((file, line));
                SetStatusMessage($"Punto de interrupci?n establecido en l?nea {line} ({Path.GetFileName(file)})");
            }
            else
            {
                _liveExecutionHost.Context.Breakpoints.Remove((file, line));
                SetStatusMessage($"Punto de interrupci?n eliminado en l?nea {line} ({Path.GetFileName(file)})");
            }
        }
    }

    private void MenuClearAllBreakpoints_Click(object sender, RoutedEventArgs e)
    {
        BreakpointManager.Instance.ClearAll();
        _liveExecutionHost?.Context.Breakpoints.Clear();
        SetStatusMessage("Todos los puntos de interrupci?n eliminados.");
    }

    private void OnGlobalBreakpointsChanged()
    {
        if (_liveExecutionHost != null)
        {
            _liveExecutionHost.Context.Breakpoints.Clear();
            foreach (var bp in BreakpointManager.Instance.GetAllBreakpoints())
            {
                _liveExecutionHost.Context.Breakpoints.Add(bp);
            }
        }
    }
    public void StartHotRun(StepMode initialStepMode = StepMode.None)
    {
        try
        {
            var primaryProject = _currentProjectGroup?.PrimaryProject ?? _currentProject;

            // 1. Determinar el formulario objetivo para ejecutar
            FormDesignModel? targetFormModel = null;
            string? targetFormCode = null;
            string? targetFormPath = null;

            // OpciÃ³n A: La pestaÃ±a activa tiene un diseÃ±ador de formulario abierto Y es un Formulario (.frm)
            // (Si es un UserControl .ctl, no es ejecutable de forma independiente; debe ejecutarse el formulario de inicio del proyecto principal)
            bool isActiveTabRunnableForm = ActiveTab?.DesignModel != null &&
                                          ActiveTab.Document.FilePath?.EndsWith(".frm", StringComparison.OrdinalIgnoreCase) == true;

            if (isActiveTabRunnableForm && ActiveTab != null)
            {
                bool belongsToPrimary = _currentProjectGroup == null ||
                                        primaryProject == null ||
                                        primaryProject.Forms.Any(f => string.Equals(f.AbsolutePath, ActiveTab.Document.FilePath, StringComparison.OrdinalIgnoreCase));

                if (belongsToPrimary)
                {
                    targetFormModel = ActiveTab.DesignModel;
                    targetFormCode = ActiveTab.Document.Text;
                    targetFormPath = ActiveTab.Document.FilePath;
                }
            }

            // OpciÃ³n B: Si no, buscar en el proyecto principal su formulario de inicio o el primer formulario
            if (targetFormModel == null && primaryProject != null)
            {
                var startupFormRef = primaryProject.Startup;
                var formItem = !string.IsNullOrEmpty(startupFormRef)
                    ? primaryProject.Forms.FirstOrDefault(f => f.Name.Equals(startupFormRef, StringComparison.OrdinalIgnoreCase) || Path.GetFileNameWithoutExtension(f.RelativePath).Equals(startupFormRef, StringComparison.OrdinalIgnoreCase))
                    : primaryProject.Forms.FirstOrDefault();

                if (formItem != null && !string.IsNullOrEmpty(formItem.AbsolutePath) && File.Exists(formItem.AbsolutePath))
                {
                    var doc = SafeFileStorage.LoadDocument(formItem.AbsolutePath);
                    if (!string.IsNullOrEmpty(doc.Header))
                    {
                        targetFormModel = FormDesignParser.Parse(doc.Header);
                        string? basePath = Path.GetDirectoryName(formItem.AbsolutePath);
                        if (!string.IsNullOrEmpty(basePath))
                        {
                            FormDesignParser.ResolveControlPictures(targetFormModel, basePath);
                        }
                    }
                    targetFormCode = doc.Text;
                    targetFormPath = formItem.AbsolutePath;
                }
            }

            // OpciÃ³n C: Buscar cualquier pestaÃ±a abierta que tenga diseÃ±ador de formulario .frm
            if (targetFormModel == null)
            {
                foreach (var item in DocumentsTabControl.Items)
                {
                    if (item is EditorTabItem tab && tab.DesignModel != null && tab.Document.FilePath?.EndsWith(".frm", StringComparison.OrdinalIgnoreCase) == true)
                    {
                        targetFormModel = tab.DesignModel;
                        targetFormCode = tab.Document.Text;
                        targetFormPath = tab.Document.FilePath;
                        string? tabDir = Path.GetDirectoryName(tab.Document.FilePath);
                        if (!string.IsNullOrEmpty(tabDir))
                        {
                            FormDesignParser.ResolveControlPictures(targetFormModel, tabDir);
                        }
                        break;
                    }
                }
            }

            // Opcion D: Si no hay formulario .frm pero la pestana activa o abierta es un UserControl (.ctl), ejecutarlo en su Contenedor de Pruebas (Test Container)
            if (targetFormModel == null && ActiveTab?.DesignModel != null &&
                (ActiveTab.DesignModel.IsUserControl || ActiveTab.Document.FilePath?.EndsWith(".ctl", StringComparison.OrdinalIgnoreCase) == true))
            {
                targetFormModel = ActiveTab.DesignModel;
                targetFormCode = ActiveTab.Editor.Text ?? ActiveTab.Document.Text;
                targetFormPath = ActiveTab.Document.FilePath;
                string? tabDir = Path.GetDirectoryName(targetFormPath);
                if (!string.IsNullOrEmpty(tabDir))
                {
                    FormDesignParser.ResolveControlPictures(targetFormModel, tabDir);
                }
            }

            if (targetFormModel == null)
            {
                foreach (var item in DocumentsTabControl.Items)
                {
                    if (item is EditorTabItem tab && tab.DesignModel != null &&
                        (tab.DesignModel.IsUserControl || tab.Document.FilePath?.EndsWith(".ctl", StringComparison.OrdinalIgnoreCase) == true))
                    {
                        targetFormModel = tab.DesignModel;
                        targetFormCode = tab.Editor.Text ?? tab.Document.Text;
                        targetFormPath = tab.Document.FilePath;
                        string? tabDir = Path.GetDirectoryName(targetFormPath);
                        if (!string.IsNullOrEmpty(tabDir))
                        {
                            FormDesignParser.ResolveControlPictures(targetFormModel, tabDir);
                        }
                        break;
                    }
                }
            }

            if (targetFormModel == null)
            {
                MessageBox.Show(
                    "No se encontrÃ³ ningÃºn formulario para iniciar la ejecuciÃ³n en caliente.\nAbra un formulario o agregue uno al proyecto principal.",
                    "EjecuciÃ³n en Caliente",
                    MessageBoxButton.OK,
                    MessageBoxImage.Information);
                return;
            }

            // 2. Preparar el LiveExecutionHost
            if (_liveExecutionHost == null)
            {
                _liveExecutionHost = new LiveExecutionHost();
            }
            else
            {
                _liveExecutionHost.Reset();
            }

            MainImmediateWindowControl?.AttachHost(_liveExecutionHost);

            // Configurar depurador interactivo
            _liveExecutionHost.Context.PauseHook = HandleDebuggerPause;
            _liveExecutionHost.Context.CurrentStepMode = initialStepMode;
            _liveExecutionHost.Context.Breakpoints.Clear();
            foreach (var bp in BreakpointManager.Instance.GetAllBreakpoints())
            {
                _liveExecutionHost.Context.Breakpoints.Add(bp);
            }
            if (primaryProject != null)
            {
                _liveExecutionHost.Context.Dialect = primaryProject.Dialect;
            }

            // 3. Si estamos en un grupo (.vbg), cargar primero los proyectos secundarios como subprocesos / componentes
            if (_currentProjectGroup != null)
            {
                foreach (var secProj in _currentProjectGroup.SecondaryProjects)
                {
                    // MÃ³dulos (.bas) del subproceso
                    foreach (var mod in secProj.Modules)
                    {
                        if (!string.IsNullOrEmpty(mod.AbsolutePath) && File.Exists(mod.AbsolutePath))
                        {
                            string modCode = File.ReadAllText(mod.AbsolutePath);
                            _liveExecutionHost.LoadSourceCode(modCode, mod.Name, mod.AbsolutePath);
                        }
                    }

                    // Clases (.cls) del subproceso
                    foreach (var cls in secProj.Classes)
                    {
                        if (!string.IsNullOrEmpty(cls.AbsolutePath) && File.Exists(cls.AbsolutePath))
                        {
                            var doc = SafeFileStorage.LoadDocument(cls.AbsolutePath);
                            _liveExecutionHost.LoadSourceCode(doc.Text, cls.Name, cls.AbsolutePath);
                        }
                    }

                    // UserControls (.ctl) del subproceso
                    foreach (var uc in secProj.UserControls)
                    {
                        if (!string.IsNullOrEmpty(uc.AbsolutePath) && File.Exists(uc.AbsolutePath))
                        {
                            var doc = SafeFileStorage.LoadDocument(uc.AbsolutePath);
                            _liveExecutionHost.LoadSourceCode(doc.Text, uc.Name, uc.AbsolutePath);
                        }
                    }
                }
            }

            // MÃ³dulos, clases y UserControls del proyecto principal
            if (primaryProject != null)
            {
                foreach (var mod in primaryProject.Modules)
                {
                    if (!string.IsNullOrEmpty(mod.AbsolutePath) && File.Exists(mod.AbsolutePath))
                    {
                        string modCode = File.ReadAllText(mod.AbsolutePath);
                        _liveExecutionHost.LoadSourceCode(modCode, mod.Name, mod.AbsolutePath);
                    }
                }

                foreach (var cls in primaryProject.Classes)
                {
                    if (!string.IsNullOrEmpty(cls.AbsolutePath) && File.Exists(cls.AbsolutePath))
                    {
                        var doc = SafeFileStorage.LoadDocument(cls.AbsolutePath);
                        _liveExecutionHost.LoadSourceCode(doc.Text, cls.Name, cls.AbsolutePath);
                    }
                }

                foreach (var uc in primaryProject.UserControls)
                {
                    if (!string.IsNullOrEmpty(uc.AbsolutePath) && File.Exists(uc.AbsolutePath))
                    {
                        var doc = SafeFileStorage.LoadDocument(uc.AbsolutePath);
                        _liveExecutionHost.LoadSourceCode(doc.Text, uc.Name, uc.AbsolutePath);
                    }
                }
            }

            // 4. Cargar el código del formulario en el host con su ruta de archivo real
            if (!string.IsNullOrEmpty(targetFormCode))
            {
                _liveExecutionHost.LoadSourceCode(targetFormCode, targetFormModel.Name, targetFormPath);
            }

            // 5. Configurar manejador de MsgBox y DoEvents del host para integrarlo con WPF
            _liveExecutionHost.Context.MsgBoxHandler = (prompt, buttons, title) =>
            {
                int buttonStyle = buttons & 0x07;
                int iconStyle = buttons & 0x70;

                MessageBoxImage icon = iconStyle switch
                {
                    16 => MessageBoxImage.Error,       // vbCritical
                    32 => MessageBoxImage.Question,    // vbQuestion
                    48 => MessageBoxImage.Warning,     // vbExclamation
                    64 => MessageBoxImage.Information, // vbInformation
                    _ => MessageBoxImage.None          // Sin icono en VB6 por defecto
                };

                MessageBoxButton btn = buttonStyle switch
                {
                    0 => MessageBoxButton.OK,          // vbOKOnly
                    1 => MessageBoxButton.OKCancel,    // vbOKCancel
                    2 => MessageBoxButton.OKCancel,    // vbAbortRetryIgnore (fallback estÃ¡ndar en WPF)
                    3 => MessageBoxButton.YesNoCancel, // vbYesNoCancel
                    4 => MessageBoxButton.YesNo,       // vbYesNo
                    5 => MessageBoxButton.OKCancel,    // vbRetryCancel (fallback estÃ¡ndar en WPF)
                    _ => MessageBoxButton.OK
                };

                string dialogTitle = !string.IsNullOrEmpty(title) ? title : targetFormModel.Caption;

                var mbr = MessageBox.Show(prompt, dialogTitle, btn, icon);
                return mbr switch
                {
                    MessageBoxResult.OK => 1,     // vbOK
                    MessageBoxResult.Cancel => 2, // vbCancel
                    MessageBoxResult.Yes => 6,    // vbYes
                    MessageBoxResult.No => 7,     // vbNo
                    _ => 1
                };
            };

            _liveExecutionHost.Context.DoEventsHandler = () =>
            {
                Dispatcher.Invoke(System.Windows.Threading.DispatcherPriority.Background, new Action(() => { }));
            };

            // 6. Instanciar la ventana en vivo (LiveFormWindow)
            Func<string, FormDesignModel?>? ucResolver = _currentProjectGroup != null
                ? typeName => _currentProjectGroup.GetUserControlDesignModel(typeName)
                : (primaryProject != null ? typeName => primaryProject.GetUserControlDesignModel(typeName) : null);

            _liveFormWindow = new LiveFormWindow(targetFormModel, _liveExecutionHost, targetFormCode, ucResolver)
            {
                Owner = this
            };

            _liveFormWindow.Closed += (s, ev) =>
            {
                OnLiveExecutionStopped();
            };

            // 7. Actualizar estado de la interfaz
            MenuRunStart.IsEnabled = false;
            BtnToolbarRunStart.IsEnabled = false;
            MenuRunPause.IsEnabled = true;
            BtnToolbarRunPause.IsEnabled = true;
            MenuRunStop.IsEnabled = true;
            BtnToolbarRunStop.IsEnabled = true;

            if (_currentProjectGroup != null)
            {
                string secNames = string.Join(", ", _currentProjectGroup.SecondaryProjects.Select(p => $"'{p.Name}'"));
                SetStatusMessage($"Ejecutando en caliente: Proyecto Principal '{primaryProject?.Name}' (Inicio) con subproceso {secNames}");
            }
            else
            {
                SetStatusMessage($"Ejecutando en caliente: {targetFormModel.Name}");
            }
            ShowBottomTab("Immediate");

            // 8. Mostrar la ventana y arrancar
            _liveFormWindow.Show();
        }
        catch (Exception ex)
        {
            AppLogger.Error($"Error al iniciar ejecuciÃ³n en caliente: {ex.Message}", ex);
            MessageBox.Show($"Error al iniciar la ejecuciÃ³n en caliente:\n{ex.Message}", "Error de EjecuciÃ³n", MessageBoxButton.OK, MessageBoxImage.Error);
            OnLiveExecutionStopped();
        }
    }

    public void StopHotRun()
    {
        LiveFormWindow.ResumeAllActiveForms();
        if (_liveFormWindow != null)
        {
            var win = _liveFormWindow;
            _liveFormWindow = null;
            try { win.Close(); } catch { }
        }

        OnLiveExecutionStopped();
    }

    private void OnLiveExecutionStopped()
    {
        LiveFormWindow.ResumeAllActiveForms();
        BookmarkMargin.ClearExecutionPointer();
        if (_activeDebugFrame != null)
        {
            _activeDebugFrame.Continue = false;
            _activeDebugFrame = null;
        }
        if (_liveExecutionHost != null)
        {
            _liveExecutionHost.Context.State = ExecutionState.Stopped;
        }

        _liveFormWindow = null;

        Dispatcher.Invoke(() =>
        {
            MenuRunStart.IsEnabled = true;
            BtnToolbarRunStart.IsEnabled = true;
            MenuRunPause.IsEnabled = false;
            BtnToolbarRunPause.IsEnabled = false;
            MenuRunStop.IsEnabled = false;
            BtnToolbarRunStop.IsEnabled = false;

            SetStatusMessage("Listo");
        });
    }

    #endregion
}
