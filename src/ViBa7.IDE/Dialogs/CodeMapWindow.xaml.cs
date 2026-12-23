using System;
using System.Windows;
using ViBa7.IDE.Editor;

namespace ViBa7.IDE.Dialogs;

/// <summary>
/// Ventana flotante independiente para CodeMap cuando el usuario decide desacoplarla del área central.
/// </summary>
public partial class CodeMapWindow : Window
{
    public event Action? RequestRedock;

    public CodeMapPanel Panel => FloatingCodeMapPanel;

    public CodeMapWindow()
    {
        InitializeComponent();
        FloatingCodeMapPanel.IsFloatingMode = true;
        FloatingCodeMapPanel.RequestToggleFloat += () => RequestRedock?.Invoke();
        FloatingCodeMapPanel.RequestClose += () => Close();
    }

    protected override void OnClosed(EventArgs e)
    {
        FloatingCodeMapPanel.DetachCurrentTab();
        base.OnClosed(e);
    }
}
