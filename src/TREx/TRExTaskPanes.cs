using ExcelDna.Integration;
using ExcelDna.Integration.CustomUI;
using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;
using System.Windows.Forms;

internal static class TRExTaskPanes
{
    private static CustomTaskPane SidePane;
    private static CustomTaskPane ConsolePane;

    internal static TRExSideTaskPane SideControl;
    internal static TRExBottomConsoleTaskPane ConsoleControl;

    internal static void ShowObjectBrowserPane()
    {
        ShowEnvironmentPane();
    }

    internal static void ShowStatusPane()
    {
        try
        {
            EnsureSidePaneVisible();
            if (SideControl != null)
                SideControl.ShowStatusTab();
        }
        catch (Exception ex)
        {
            ShowPaneError("Status Panel", ex);
        }
    }

    internal static void ShowConsolePane()
    {
        try
        {
            EnsureConsolePaneVisible();
            if (ConsoleControl != null)
                ConsoleControl.FocusInput();
        }
        catch (Exception ex)
        {
            ShowPaneError("R Console", ex);
        }
    }

    internal static void ToggleConsolePane()
    {
        try
        {
            if (ConsolePane != null && ConsolePane.Visible)
            {
                ConsolePane.Visible = false;
                return;
            }
            ShowConsolePane();
        }
        catch (Exception ex)
        {
            ShowPaneError("R Console", ex);
        }
    }

    internal static void ToggleEnvironmentPane()
    {
        try
        {
            if (SidePane != null && SidePane.Visible && SideControl != null && SideControl.IsEnvironmentTabActive)
            {
                SidePane.Visible = false;
                return;
            }
            ShowEnvironmentPane();
        }
        catch (Exception ex)
        {
            ShowPaneError("Environment", ex);
        }
    }

    internal static void ShowSettingsPane()
    {
        try
        {
            EnsureSidePaneVisible();
            if (SideControl != null)
                SideControl.ShowSettingsTab();
        }
        catch (Exception ex)
        {
            ShowPaneError("Settings", ex);
        }
    }

    internal static void ShowDependencyPane(bool showExecutionLog)
    {
        if (showExecutionLog)
            ShowHistoryPane();
        else
            ShowEnvironmentPane();
    }

    internal static void ShowEnvironmentPane()
    {
        try
        {
            EnsureSidePaneVisible();
            if (SideControl != null)
                SideControl.ShowEnvironmentTab();
        }
        catch (Exception ex)
        {
            ShowPaneError("Environment", ex);
        }
    }

    internal static void ShowHistoryPane()
    {
        try
        {
            EnsureSidePaneVisible();
            if (SideControl != null)
                SideControl.ShowHistoryTab();
        }
        catch (Exception ex)
        {
            ShowPaneError("History", ex);
        }
    }

    internal static void ShowPlotsPane()
    {
        try
        {
            EnsureSidePaneVisible();
            if (SideControl != null)
                SideControl.ShowPlotsTab();
        }
        catch (Exception ex)
        {
            ShowPaneError("Plots", ex);
        }
    }

    internal static void ShowPlotsPane(string plotPath)
    {
        try
        {
            EnsureSidePaneVisible();
            if (SideControl != null)
                SideControl.ShowPlot(plotPath);
        }
        catch (Exception ex)
        {
            ShowPaneError("Plots", ex);
        }
    }

    internal static void ShowHelpPane()
    {
        try
        {
            EnsureSidePaneVisible();
            if (SideControl != null)
                SideControl.ShowHelpTab();
        }
        catch (Exception ex)
        {
            ShowPaneError("Help", ex);
        }
    }

    internal static void ShowHelpPane(string topic, string helpText)
    {
        try
        {
            EnsureSidePaneVisible();
            if (SideControl != null)
                SideControl.ShowHelp(topic, helpText);
        }
        catch (Exception ex)
        {
            ShowPaneError("Help", ex);
        }
    }

    internal static void RefreshSidePane()
    {
        try
        {
            if (TRExFunctions.IsBridgeOfflineMode())
                return;

            if (SideControl != null)
                SideControl.RefreshVisibleTab();
        }
        catch
        {
            // Best-effort UI refresh only.
        }
    }

    internal static void NotifyBridgeConnectionState(bool online)
    {
        try
        {
            if (ConsoleControl != null)
                ConsoleControl.SetBridgePollingEnabled(online);
        }
        catch
        {
            // Best-effort UI notification only.
        }
    }

    private const int DockLeft = 0;
    private const int DockTop = 1;
    private const int DockRight = 2;
    private const int DockBottom = 3;

    private static void EnsureSidePaneVisible()
    {
        SidePane = EnsurePane(SidePane, typeof(TRExSideTaskPane), "T-REx", 460, 0, DockRight);
        ForceDockAndSize(SidePane, DockRight, width: 460, height: 0);
        SidePane.Visible = true;
        ForceDockAndSize(SidePane, DockRight, width: 460, height: 0);
    }

    private static void EnsureConsolePaneVisible()
    {
        ConsolePane = EnsurePane(ConsolePane, typeof(TRExBottomConsoleTaskPane), "T-REx Console", 0, 230, DockBottom);
        ForceDockAndSize(ConsolePane, DockBottom, width: 0, height: 230);
        ConsolePane.Visible = true;
        ForceDockAndSize(ConsolePane, DockBottom, width: 0, height: 230);
    }

    private static CustomTaskPane EnsurePane(CustomTaskPane pane, Type controlType, string title, int width, int height, int dockPosition)
    {
        if (pane == null)
        {
            object parent = null;
            try
            {
                dynamic app = ExcelDnaUtil.Application;
                parent = app.ActiveWindow;
            }
            catch
            {
                parent = null;
            }

            pane = parent == null
                ? CustomTaskPaneFactory.CreateCustomTaskPane(controlType, title)
                : CustomTaskPaneFactory.CreateCustomTaskPane(controlType, title, parent);

            SetDockPosition(pane, dockPosition);
            if (width > 0)
                pane.Width = width;
            if (height > 0)
                SetIntProperty(pane, "Height", height);
        }
        return pane;
    }

    private static void ForceDockAndSize(CustomTaskPane pane, int dockPosition, int width, int height)
    {
        if (pane == null) return;
        SetDockPosition(pane, dockPosition);
        if (width > 0)
            pane.Width = width;
        if (height > 0)
            SetIntProperty(pane, "Height", height);
    }

    private static void SetDockPosition(CustomTaskPane pane, int dockPosition)
    {
        if (pane == null) return;

        // Excel remembers task-pane placement. Set the requested docking more than one way
        // so a previously right-docked console pane can be moved back to the bottom.
        if (TrySetProperty(pane, "DockPosition", dockPosition)) return;

        try
        {
            dynamic dynPane = pane;
            dynPane.DockPosition = dockPosition;
            return;
        }
        catch
        {
            // Continue with possible wrapper/internal object below.
        }

        try
        {
            PropertyInfo inner = pane.GetType().GetProperty("CustomTaskPane");
            object innerPane = inner == null ? null : inner.GetValue(pane, null);
            if (innerPane != null)
                TrySetProperty(innerPane, "DockPosition", dockPosition);
        }
        catch
        {
            // Docking is best-effort. Excel can still show the pane if this fails.
        }
    }

    private static bool TrySetProperty(object target, string propertyName, int valueAsInt)
    {
        try
        {
            PropertyInfo prop = target.GetType().GetProperty(propertyName);
            if (prop == null || !prop.CanWrite) return false;

            object value = prop.PropertyType.IsEnum
                ? Enum.ToObject(prop.PropertyType, valueAsInt)
                : (object)valueAsInt;
            prop.SetValue(target, value, null);
            return true;
        }
        catch
        {
            return false;
        }
    }

    private static void SetIntProperty(CustomTaskPane pane, string propertyName, int value)
    {
        try
        {
            PropertyInfo prop = pane.GetType().GetProperty(propertyName);
            if (prop != null && prop.CanWrite)
                prop.SetValue(pane, value, null);
        }
        catch
        {
            // Size is best-effort.
        }
    }

    private static void ShowPaneError(string paneName, Exception ex)
    {
        MessageBox.Show(BuildPaneError(paneName, ex), "T-REx task pane failed", MessageBoxButtons.OK, MessageBoxIcon.Error);
    }

    private static string BuildPaneError(string paneName, Exception ex)
    {
        StringBuilder sb = new StringBuilder();
        sb.AppendLine("Could not show the TREx " + paneName + " pane.");
        sb.AppendLine();
        sb.AppendLine(ex.GetType().FullName + ": " + ex.Message);
        sb.AppendLine();
        sb.AppendLine("Close Excel completely, rebuild the packed .xll, and reload the newly built add-in from the publish folder.");
        return sb.ToString();
    }
}

[ComVisible(true)]
[Guid("0A345E69-111B-458D-A307-111111111201")]
[ProgId("TREx.SideTaskPane")]
public class TRExSideTaskPane : UserControl
{
    private readonly SplitContainer _split;
    private readonly TabControl _topTabs;
    private readonly TabControl _bottomTabs;

    private readonly ListView _objectsList;
    private readonly TextBox _objectsFilter;
    private readonly TextBox _objectPreviewBox;
    private object[,] _objectsTable;

    private readonly ListView _historyList;
    private readonly TextBox _statusBox;
    private readonly TextBox _settingsBox;

    private readonly PictureBox _plotBox;
    private readonly Label _plotPathLabel;
    private readonly List<string> _plotFiles = new List<string>();
    private int _currentPlotIndex = -1;
    private string _currentPlotPath = "";

    private readonly TextBox _helpTopicBox;
    private readonly TextBox _helpBox;

    public TRExSideTaskPane()
    {
        TRExTaskPanes.SideControl = this;
        Dock = DockStyle.Fill;

        _split = new SplitContainer
        {
            Dock = DockStyle.Fill,
            Orientation = Orientation.Horizontal,
            SplitterDistance = 320
        };

        _topTabs = new TabControl { Dock = DockStyle.Fill };
        _bottomTabs = new TabControl { Dock = DockStyle.Fill };

        _objectsList = new ListView
        {
            Dock = DockStyle.Fill,
            View = View.Details,
            FullRowSelect = true,
            GridLines = true,
            HideSelection = false
        };
        _objectsList.DoubleClick += delegate { InsertSelectedRGetFormula(); };
        _objectsList.SelectedIndexChanged += delegate { RefreshSelectedObjectPreview("head"); };
        _objectsFilter = new TextBox { Width = 120 };
        _objectsFilter.TextChanged += delegate { ApplyObjectFilter(); };
        _objectPreviewBox = new TextBox
        {
            Dock = DockStyle.Fill,
            Multiline = true,
            ReadOnly = true,
            ScrollBars = ScrollBars.Both,
            WordWrap = false,
            Font = new Font("Consolas", 8.5f)
        };

        SplitContainer envSplit = new SplitContainer
        {
            Dock = DockStyle.Fill,
            Orientation = Orientation.Horizontal,
            SplitterDistance = 170
        };
        envSplit.Panel1.Controls.Add(_objectsList);
        envSplit.Panel2.Controls.Add(_objectPreviewBox);

        TabPage envPage = new TabPage("Environment");
        envPage.Controls.Add(envSplit);
        envPage.Controls.Add(BuildEnvironmentToolbar());

        _historyList = new ListView
        {
            Dock = DockStyle.Fill,
            View = View.Details,
            FullRowSelect = true,
            GridLines = true,
            HideSelection = false
        };
        TabPage historyPage = new TabPage("History");
        historyPage.Controls.Add(_historyList);
        historyPage.Controls.Add(BuildHistoryToolbar());

        _statusBox = new TextBox
        {
            Dock = DockStyle.Fill,
            Multiline = true,
            ReadOnly = true,
            ScrollBars = ScrollBars.Both,
            WordWrap = false,
            Font = new Font("Consolas", 9.0f)
        };
        TabPage statusPage = new TabPage("Status");
        statusPage.Controls.Add(_statusBox);
        statusPage.Controls.Add(BuildStatusToolbar());

        _settingsBox = new TextBox
        {
            Dock = DockStyle.Fill,
            Multiline = true,
            ReadOnly = true,
            ScrollBars = ScrollBars.Both,
            WordWrap = false,
            Font = new Font("Consolas", 9.0f)
        };
        // Settings are now edited in a modal Project -> Settings window, not in the side pane.

        _topTabs.TabPages.Add(envPage);
        _topTabs.TabPages.Add(historyPage);
        _topTabs.TabPages.Add(statusPage);
        _topTabs.SelectedIndexChanged += delegate { RefreshVisibleTopTab(); };

        _plotBox = new PictureBox
        {
            Dock = DockStyle.Fill,
            BorderStyle = BorderStyle.FixedSingle,
            SizeMode = PictureBoxSizeMode.Zoom,
            BackColor = Color.White
        };
        _plotPathLabel = new Label
        {
            Dock = DockStyle.Bottom,
            Height = 38,
            Text = "No plot loaded.",
            AutoEllipsis = true
        };
        TabPage plotsPage = new TabPage("Plots");
        plotsPage.Controls.Add(_plotBox);
        plotsPage.Controls.Add(_plotPathLabel);
        plotsPage.Controls.Add(BuildPlotsToolbar());

        _helpTopicBox = new TextBox { Width = 130 };
        _helpBox = new TextBox
        {
            Dock = DockStyle.Fill,
            Multiline = true,
            ReadOnly = true,
            ScrollBars = ScrollBars.Both,
            WordWrap = false,
            Font = new Font("Consolas", 9.0f)
        };
        TabPage helpPage = new TabPage("Help");
        helpPage.Controls.Add(_helpBox);
        helpPage.Controls.Add(BuildHelpToolbar());

        _bottomTabs.TabPages.Add(plotsPage);
        _bottomTabs.TabPages.Add(helpPage);
        _bottomTabs.SelectedIndexChanged += delegate { RefreshVisibleBottomTab(); };

        _split.Panel1.Controls.Add(_topTabs);
        _split.Panel2.Controls.Add(_bottomTabs);
        Controls.Add(_split);

        // Do not contact the R bridge while constructing UI controls.
        // Tabs refresh lazily when selected or explicitly opened from the ribbon.
        _plotPathLabel.Text = "No plot loaded.";
    }

    public bool IsEnvironmentTabActive
    {
        get { return _topTabs != null && _topTabs.SelectedIndex == 0; }
    }

    public void ShowEnvironmentTab()
    {
        _topTabs.SelectedIndex = 0;
        RefreshObjects();
    }

    public void ShowHistoryTab()
    {
        _topTabs.SelectedIndex = 1;
        RefreshHistory();
    }

    public void ShowStatusTab()
    {
        _topTabs.SelectedIndex = 2;
        RefreshStatus();
    }

    public void ShowSettingsTab()
    {
        // Backward compatibility: the settings tab was replaced by Project -> Settings.
        ShowStatusTab();
    }

    public void ShowPlotsTab()
    {
        _bottomTabs.SelectedIndex = 0;
        RefreshPlot();
    }

    public void ShowPlot(string plotPath)
    {
        _bottomTabs.SelectedIndex = 0;
        if (!string.IsNullOrWhiteSpace(plotPath))
            RefreshPlotGallery(plotPath);
        else
            RefreshPlot();
    }

    public void ShowHelpTab()
    {
        _bottomTabs.SelectedIndex = 1;
    }

    public void ShowHelp(string topic, string helpText)
    {
        _bottomTabs.SelectedIndex = 1;
        _helpTopicBox.Text = topic ?? "";
        _helpBox.Text = NormalizeNewlines(CleanRHelpText(helpText ?? ""));
        _helpBox.SelectionStart = 0;
        _helpBox.ScrollToCaret();
    }

    public void RefreshVisibleTab()
    {
        RefreshVisibleTopTab();
        RefreshVisibleBottomTab();
    }

    private Control BuildEnvironmentToolbar()
    {
        FlowLayoutPanel bar = NewToolbar();
        bar.Controls.Add(new Label { Text = "Filter", AutoSize = true, Padding = new Padding(4, 8, 0, 0) });
        bar.Controls.Add(_objectsFilter);
        Button refresh = NewButton("Refresh", 65);
        refresh.Click += delegate { RefreshObjects(); };
        Button insert = NewButton("Insert", 60);
        insert.Click += delegate { InsertSelectedRGetFormula(); };
        Button full = NewButton("Full", 55);
        full.Click += delegate { OpenFullPreview(); };
        Button head = NewButton("Head", 55);
        head.Click += delegate { RefreshSelectedObjectPreview("head"); };
        Button tail = NewButton("Tail", 50);
        tail.Click += delegate { RefreshSelectedObjectPreview("tail"); };
        Button summary = NewButton("Summary", 75);
        summary.Click += delegate { RefreshSelectedObjectPreview("summary"); };
        Button str = NewButton("Structure", 80);
        str.Click += delegate { RefreshSelectedObjectPreview("structure"); };
        bar.Controls.Add(refresh);
        bar.Controls.Add(insert);
        bar.Controls.Add(full);
        bar.Controls.Add(head);
        bar.Controls.Add(tail);
        bar.Controls.Add(summary);
        bar.Controls.Add(str);
        return bar;
    }

    private Control BuildHistoryToolbar()
    {
        FlowLayoutPanel bar = NewToolbar();
        Button refresh = NewButton("Refresh", 70);
        refresh.Click += delegate { RefreshHistory(); };
        Button clear = NewButton("Clear History", 100);
        clear.Click += delegate { ClearHistory(); };
        Button deps = NewButton("Refresh R_GET", 105);
        deps.Click += delegate { RefreshDependents(); };
        bar.Controls.Add(refresh);
        bar.Controls.Add(clear);
        bar.Controls.Add(deps);
        return bar;
    }

    private Control BuildStatusToolbar()
    {
        FlowLayoutPanel bar = NewToolbar();
        Button refresh = NewButton("Refresh", 70);
        refresh.Click += delegate { RefreshStatus(); };
        bar.Controls.Add(refresh);
        return bar;
    }

    private Control BuildPlotsToolbar()
    {
        FlowLayoutPanel bar = NewToolbar();
        Button previous = NewButton("Previous", 75);
        previous.Click += delegate { PreviousPlot(); };
        Button next = NewButton("Next", 55);
        next.Click += delegate { NextPlot(); };
        Button refresh = NewButton("Refresh", 65);
        refresh.Click += delegate { RefreshPlot(); };
        Button save = NewButton("Save", 55);
        save.Click += delegate { SaveCurrentPlotAs(); };
        Button insert = NewButton("Insert", 60);
        insert.Click += delegate { InsertCurrentPlotIntoWorksheet(); };
        Button delete = NewButton("Delete", 60);
        delete.Click += delegate { DeleteCurrentPlot(); };
        Button copy = NewButton("Copy Path", 80);
        copy.Click += delegate { CopyCurrentPlotPath(); };
        Button open = NewButton("Open", 55);
        open.Click += delegate { OpenCurrentPlot(); };
        bar.Controls.Add(previous);
        bar.Controls.Add(next);
        bar.Controls.Add(refresh);
        bar.Controls.Add(save);
        bar.Controls.Add(insert);
        bar.Controls.Add(delete);
        bar.Controls.Add(copy);
        bar.Controls.Add(open);
        return bar;
    }

    private Control BuildHelpToolbar()
    {
        FlowLayoutPanel bar = NewToolbar();
        bar.Controls.Add(new Label { Text = "Topic", AutoSize = true, Padding = new Padding(4, 8, 0, 0) });
        bar.Controls.Add(_helpTopicBox);
        Button open = NewButton("Open Help", 85);
        open.Click += delegate { OpenHelpTopic(_helpTopicBox.Text); };
        bar.Controls.Add(open);
        return bar;
    }

    private Control BuildSettingsToolbar()
    {
        FlowLayoutPanel bar = NewToolbar();
        Button refresh = NewButton("Refresh", 65);
        refresh.Click += delegate { RefreshSettings(); };
        Button selectR = NewButton("Select R", 70);
        selectR.Click += delegate { SelectRExecutable(); };
        Button project = NewButton("Project", 70);
        project.Click += delegate { SelectProjectDirectory(); };
        Button auto = NewButton("Auto", 55);
        auto.Click += delegate { TRExFunctions.RSetMode("automatic"); RefreshSettings(); };
        Button manual = NewButton("Manual", 65);
        manual.Click += delegate { TRExFunctions.RSetMode("manual"); RefreshSettings(); };
        Button trust = NewButton("Trust", 55);
        trust.Click += delegate { TRExFunctions.RTrustWorkbook(); RefreshSettings(); };
        Button trustedOnly = NewButton("Trusted", 70);
        trustedOnly.Click += delegate { TRExFunctions.RSetExecutionPolicy("trusted_only"); RefreshSettings(); };
        Button allowAll = NewButton("Allow All", 75);
        allowAll.Click += delegate { TRExFunctions.RSetExecutionPolicy("allow_all"); RefreshSettings(); };
        Button depAutoOff = NewButton("Dep Auto Off", 95);
        depAutoOff.Click += delegate { TRExFunctions.RSetAutoRefresh("off"); RefreshSettings(); };
        Button depAutoOn = NewButton("Dep Auto On", 90);
        depAutoOn.Click += delegate { TRExFunctions.RSetAutoRefresh("on"); RefreshSettings(); };
        bar.Controls.Add(refresh);
        bar.Controls.Add(selectR);
        bar.Controls.Add(project);
        bar.Controls.Add(auto);
        bar.Controls.Add(manual);
        bar.Controls.Add(trust);
        bar.Controls.Add(trustedOnly);
        bar.Controls.Add(allowAll);
        bar.Controls.Add(depAutoOff);
        bar.Controls.Add(depAutoOn);
        return bar;
    }

    private static FlowLayoutPanel NewToolbar()
    {
        return new FlowLayoutPanel
        {
            Dock = DockStyle.Top,
            Height = 34,
            FlowDirection = FlowDirection.LeftToRight,
            WrapContents = false
        };
    }

    private static Button NewButton(string text, int width)
    {
        return new Button { Text = text, Width = width, Height = 26, Margin = new Padding(3, 4, 3, 3) };
    }

    private void RefreshVisibleTopTab()
    {
        if (_topTabs.SelectedIndex == 0) RefreshObjects();
        else if (_topTabs.SelectedIndex == 1) RefreshHistory();
        else if (_topTabs.SelectedIndex == 2) RefreshStatus();
    }

    private void RefreshVisibleBottomTab()
    {
        if (_bottomTabs.SelectedIndex == 0) RefreshPlot();
    }

    private void RefreshObjects()
    {
        object data = TRExFunctions.RObjects();
        _objectsTable = data as object[,];
        FillObjectList(data);
    }

    private void ApplyObjectFilter()
    {
        FillObjectList(_objectsTable);
    }

    private void FillObjectList(object data)
    {
        _objectsList.BeginUpdate();
        try
        {
            _objectsList.Clear();
            object[,] table = data as object[,];
            if (table == null)
            {
                _objectsList.Columns.Add("message", 360);
                _objectsList.Items.Add(data == null ? "" : Convert.ToString(data));
                return;
            }

            int rows = table.GetLength(0);
            int cols = table.GetLength(1);
            if (rows == 0 || cols == 0) return;

            for (int c = 0; c < cols; c++)
            {
                string header = Convert.ToString(table[0, c]) ?? ("V" + (c + 1));
                _objectsList.Columns.Add(header, c == 0 ? 150 : 95);
            }

            string filter = (_objectsFilter.Text ?? "").Trim().ToLowerInvariant();
            for (int r = 1; r < rows; r++)
            {
                string first = Convert.ToString(table[r, 0]) ?? "";
                if (!string.IsNullOrWhiteSpace(filter) && !first.ToLowerInvariant().Contains(filter))
                    continue;

                ListViewItem item = new ListViewItem(first);
                for (int c = 1; c < cols; c++)
                    item.SubItems.Add(Convert.ToString(table[r, c]) ?? "");
                _objectsList.Items.Add(item);
            }
        }
        finally
        {
            _objectsList.EndUpdate();
        }
        _objectPreviewBox.Text = _objectsList.Items.Count == 0
            ? "No R objects are currently visible in .GlobalEnv."
            : "Select an R object to preview it.";
    }

    private void RefreshHistory()
    {
        FillListView(_historyList, TRExFunctions.RHistory());
    }

    private void RefreshStatus()
    {
        _statusBox.Text = BuildStatusText();
    }

    private void RefreshPlot()
    {
        RefreshPlotGallery(null);
    }

    private void RefreshPlotGallery(string preferredPath)
    {
        _plotFiles.Clear();
        string[] paths = TRExFunctions.RPlotFilePaths();
        if (paths != null) _plotFiles.AddRange(paths);

        if (!string.IsNullOrWhiteSpace(preferredPath))
            _currentPlotIndex = _plotFiles.FindIndex(p => string.Equals(p, preferredPath, StringComparison.OrdinalIgnoreCase));
        else if (!string.IsNullOrWhiteSpace(_currentPlotPath))
            _currentPlotIndex = _plotFiles.FindIndex(p => string.Equals(p, _currentPlotPath, StringComparison.OrdinalIgnoreCase));

        if (_currentPlotIndex < 0 && _plotFiles.Count > 0)
            _currentPlotIndex = _plotFiles.Count - 1;

        if (_currentPlotIndex >= 0 && _currentPlotIndex < _plotFiles.Count)
            LoadPlot(_plotFiles[_currentPlotIndex]);
        else
            LoadPlot("");
    }

    private void LoadPlot(string path)
    {
        _currentPlotPath = path ?? "";
        if (_plotBox.Image != null)
        {
            System.Drawing.Image old = _plotBox.Image;
            _plotBox.Image = null;
            old.Dispose();
        }

        if (string.IsNullOrWhiteSpace(path) || !File.Exists(path))
        {
            _plotPathLabel.Text = string.IsNullOrWhiteSpace(path) ? "No plot loaded." : "Plot file not found: " + path;
            return;
        }

        try
        {
            using (FileStream stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
            using (System.Drawing.Image img = System.Drawing.Image.FromStream(stream))
            {
                _plotBox.Image = new Bitmap(img);
            }
            _plotPathLabel.Text = PlotCaption(path);
        }
        catch (Exception ex)
        {
            _plotPathLabel.Text = "Could not load plot: " + ex.Message;
        }
    }

    private string PlotCaption(string path)
    {
        string prefix = (_currentPlotIndex >= 0 && _plotFiles.Count > 0)
            ? ("Plot " + (_currentPlotIndex + 1).ToString() + " of " + _plotFiles.Count.ToString() + ": ")
            : "";
        return prefix + (path ?? "");
    }

    private void PreviousPlot()
    {
        if (_plotFiles.Count == 0) RefreshPlotGallery(null);
        if (_plotFiles.Count == 0) return;
        _currentPlotIndex = Math.Max(0, _currentPlotIndex - 1);
        LoadPlot(_plotFiles[_currentPlotIndex]);
    }

    private void NextPlot()
    {
        if (_plotFiles.Count == 0) RefreshPlotGallery(null);
        if (_plotFiles.Count == 0) return;
        _currentPlotIndex = Math.Min(_plotFiles.Count - 1, _currentPlotIndex + 1);
        LoadPlot(_plotFiles[_currentPlotIndex]);
    }

    private void SaveCurrentPlotAs()
    {
        if (string.IsNullOrWhiteSpace(_currentPlotPath) || !File.Exists(_currentPlotPath))
        {
            MessageBox.Show("No plot file is available to save.", "T-REx Plots", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }
        using (SaveFileDialog dialog = new SaveFileDialog())
        {
            dialog.Title = "Save current R plot";
            dialog.Filter = "PNG image|*.png|All files|*.*";
            dialog.FileName = Path.GetFileName(_currentPlotPath);
            if (dialog.ShowDialog() != DialogResult.OK) return;
            File.Copy(_currentPlotPath, dialog.FileName, true);
        }
    }

    private void DeleteCurrentPlot()
    {
        if (string.IsNullOrWhiteSpace(_currentPlotPath) || !File.Exists(_currentPlotPath)) return;
        DialogResult yes = MessageBox.Show("Delete this plot file?\r\n\r\n" + _currentPlotPath, "T-REx Plots", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);
        if (yes != DialogResult.Yes) return;
        try
        {
            File.Delete(_currentPlotPath);
            _currentPlotPath = "";
            _currentPlotIndex = -1;
            RefreshPlotGallery(null);
        }
        catch (Exception ex)
        {
            MessageBox.Show(ex.Message, "T-REx Plots", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }

    private void CopyCurrentPlotPath()
    {
        if (!string.IsNullOrWhiteSpace(_currentPlotPath))
            Clipboard.SetText(_currentPlotPath);
    }

    private void InsertCurrentPlotIntoWorksheet()
    {
        if (string.IsNullOrWhiteSpace(_currentPlotPath) || !File.Exists(_currentPlotPath))
        {
            MessageBox.Show("No plot file is available to insert.", "T-REx Plots", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }

        object result = TRExFunctions.InsertPictureAtActiveCell(_currentPlotPath);
        string text = Convert.ToString(result) ?? "";
        if (text.StartsWith("#R_", StringComparison.OrdinalIgnoreCase))
            MessageBox.Show(text + "\r\n\r\n" + Convert.ToString(TRExFunctions.RLastError()), "T-REx Plots", MessageBoxButtons.OK, MessageBoxIcon.Error);
    }

    private void OpenCurrentPlot()
    {
        try
        {
            if (string.IsNullOrWhiteSpace(_currentPlotPath) || !File.Exists(_currentPlotPath))
                return;
            System.Diagnostics.Process.Start(_currentPlotPath);
        }
        catch (Exception ex)
        {
            MessageBox.Show(ex.Message, "T-REx Plots", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }

    private void OpenHelpTopic(string topic)
    {
        topic = (topic ?? "").Trim();
        if (string.IsNullOrWhiteSpace(topic))
            return;

        string helpText = TRExFunctions.RHelpText(topic);
        ShowHelp(topic, helpText);
    }

    private void ClearHistory()
    {
        object result = TRExFunctions.RClearRHistory();
        string text = Convert.ToString(result) ?? "";
        if (text.StartsWith("#R_", StringComparison.OrdinalIgnoreCase))
            MessageBox.Show(text + "\r\n\r\n" + Convert.ToString(TRExFunctions.RLastError()), "T-REx History", MessageBoxButtons.OK, MessageBoxIcon.Error);
        RefreshHistory();
    }

    private void RefreshDependents()
    {
        object result = TRExFunctions.RRefreshDependents("");
        string text = Convert.ToString(result) ?? "";
        if (text.StartsWith("#R_", StringComparison.OrdinalIgnoreCase))
            MessageBox.Show(text + "\r\n\r\n" + Convert.ToString(TRExFunctions.RLastError()), "T-REx Dependencies", MessageBoxButtons.OK, MessageBoxIcon.Error);
        RefreshHistory();
    }

    private void InsertSelectedRGetFormula()
    {
        string name = SelectedObjectName();
        if (string.IsNullOrWhiteSpace(name))
        {
            MessageBox.Show("Select an R object first.", "T-REx Environment", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }

        string expr = "get(" + QuoteForR(name) + ", envir=.GlobalEnv)";
        string formula = "=R_GET(" + QuoteForExcelFormula(expr) + ")";
        InsertFormulaInActiveCell(formula);
    }

    private void InsertSelectedObjectInfoFormula()
    {
        string name = SelectedObjectName();
        if (string.IsNullOrWhiteSpace(name))
        {
            MessageBox.Show("Select an R object first.", "T-REx Environment", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }

        string formula = "=R_OBJECT_INFO(" + QuoteForExcelFormula(name) + ")";
        InsertFormulaInActiveCell(formula);
    }

    private void RefreshSelectedObjectPreview(string action)
    {
        string name = SelectedObjectName();
        if (string.IsNullOrWhiteSpace(name))
        {
            _objectPreviewBox.Text = "Select an R object to preview it.";
            return;
        }

        string text = TRExFunctions.RObjectPreviewText(name, action);
        _objectPreviewBox.Text = NormalizeNewlines(text);
        _objectPreviewBox.SelectionStart = 0;
        _objectPreviewBox.ScrollToCaret();
    }

    private void OpenFullPreview()
    {
        string name = SelectedObjectName();
        if (string.IsNullOrWhiteSpace(name))
        {
            MessageBox.Show("Select an R object first.", "T-REx Environment", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }

        string text = NormalizeNewlines(TRExFunctions.RObjectPreviewText(name, "full"));
        Form form = new Form
        {
            Text = "TREx Preview - " + name,
            Width = 900,
            Height = 650,
            StartPosition = FormStartPosition.CenterScreen
        };
        TextBox box = new TextBox
        {
            Dock = DockStyle.Fill,
            Multiline = true,
            ReadOnly = true,
            ScrollBars = ScrollBars.Both,
            WordWrap = false,
            Font = new Font("Consolas", 9.0f),
            Text = text
        };
        form.Controls.Add(box);
        form.Show();
    }

    private void RefreshSettings()
    {
        StringBuilder sb = new StringBuilder();
        AppendSection(sb, "R_EXE_PATH", TRExFunctions.RExePath());
        AppendSection(sb, "R_BRIDGE_ROOT", TRExFunctions.RBridgeRoot());
        AppendSection(sb, "R_PROJECT_DIR", TRExFunctions.GetConfiguredProjectDir());
        AppendSection(sb, "R_MODE", TRExFunctions.RMode());
        AppendSection(sb, "R_TRUST_STATUS", TRExFunctions.RTrustStatus());
        AppendSection(sb, "R_EXECUTION_POLICY", TRExFunctions.RExecutionPolicy());
        AppendSection(sb, "R_AUTO_REFRESH", TRExFunctions.RAutoRefresh());
        AppendSection(sb, "R_PLOT_STATUS", TRExFunctions.RPlotStatus());
        _settingsBox.Text = sb.ToString();
    }

    private void SelectRExecutable()
    {
        using (OpenFileDialog dialog = new OpenFileDialog())
        {
            dialog.Title = "Select R.exe or Rterm.exe";
            dialog.Filter = "R executable|R.exe;Rterm.exe|Executable files|*.exe|All files|*.*";
            dialog.CheckFileExists = true;
            string current = Convert.ToString(TRExFunctions.RExePath()) ?? "";
            if (!string.IsNullOrWhiteSpace(current) && File.Exists(current))
            {
                dialog.InitialDirectory = Path.GetDirectoryName(current);
                dialog.FileName = current;
            }
            if (dialog.ShowDialog() != DialogResult.OK) return;
            TRExFunctions.RSetRExePath(dialog.FileName);
            RefreshSettings();
        }
    }

    private void SelectProjectDirectory()
    {
        using (FolderBrowserDialog dialog = new FolderBrowserDialog())
        {
            dialog.Description = "Select the TREx project directory for this workbook";
            dialog.ShowNewFolderButton = true;
            string current = TRExFunctions.GetConfiguredProjectDir();
            if (!string.IsNullOrWhiteSpace(current) && Directory.Exists(current)) dialog.SelectedPath = current;
            if (dialog.ShowDialog() != DialogResult.OK) return;
            TRExFunctions.RSetProjectDir(dialog.SelectedPath);
            RefreshSettings();
        }
    }

    private string SelectedObjectName()
    {
        if (_objectsList.SelectedItems.Count == 0)
            return "";
        return _objectsList.SelectedItems[0].Text ?? "";
    }

    private static void InsertFormulaInActiveCell(string formula)
    {
        try
        {
            dynamic app = ExcelDnaUtil.Application;
            app.ActiveCell.Formula2 = formula;
        }
        catch (Exception ex)
        {
            MessageBox.Show(ex.Message, "T-REx", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }

    private static void FillListView(ListView list, object data)
    {
        list.BeginUpdate();
        try
        {
            list.Clear();
            object[,] table = data as object[,];
            if (table == null)
            {
                list.Columns.Add("message", 500);
                list.Items.Add(data == null ? "" : Convert.ToString(data));
                return;
            }

            int rows = table.GetLength(0);
            int cols = table.GetLength(1);
            if (rows == 0 || cols == 0) return;

            for (int c = 0; c < cols; c++)
            {
                string header = Convert.ToString(table[0, c]) ?? ("V" + (c + 1));
                int width = c == 0 ? 120 : 95;
                if (header == "code" || header == "last_code" || header == "error") width = 260;
                if (header == "timestamp") width = 135;
                list.Columns.Add(header, width);
            }

            for (int r = 1; r < rows; r++)
            {
                string first = Convert.ToString(table[r, 0]) ?? "";
                ListViewItem item = new ListViewItem(first);
                for (int c = 1; c < cols; c++)
                    item.SubItems.Add(Convert.ToString(table[r, c]) ?? "");
                list.Items.Add(item);
            }
        }
        finally
        {
            list.EndUpdate();
        }
    }

    private static string BuildStatusText()
    {
        StringBuilder sb = new StringBuilder();
        AppendSection(sb, "R_STATUS_TEXT", TRExFunctions.RStatusText());
        AppendSection(sb, "R_BRIDGE_STATUS", TRExFunctions.RBridgeStatus());
        AppendSection(sb, "R_PROJECT_STATUS", TRExFunctions.RProjectStatus());
        AppendSection(sb, "R_PLOT_STATUS", TRExFunctions.RPlotStatus());
        AppendSection(sb, "R_MODE", TRExFunctions.RMode());
        AppendSection(sb, "R_TRUST_STATUS", TRExFunctions.RTrustStatus());
        AppendSection(sb, "R_EXECUTION_POLICY", TRExFunctions.RExecutionPolicy());
        AppendSection(sb, "R_DEPENDENCY_STATUS", TRExFunctions.RDependencyStatus());
        AppendSection(sb, "R_LAST_ERROR", TRExFunctions.RLastError());
        AppendSection(sb, "R_LAST_R_ERROR", TRExFunctions.RLastRError());
        return sb.ToString();
    }

    private static void AppendSection(StringBuilder sb, string title, object value)
    {
        sb.AppendLine(title);
        sb.AppendLine(AsText(value));
        sb.AppendLine();
    }

    private static string AsText(object value)
    {
        if (value == null) return "";
        object[,] table = value as object[,];
        if (table == null) return Convert.ToString(value) ?? "";

        StringBuilder sb = new StringBuilder();
        int rows = table.GetLength(0);
        int cols = table.GetLength(1);
        for (int r = 0; r < rows; r++)
        {
            for (int c = 0; c < cols; c++)
            {
                if (c > 0) sb.Append("\t");
                sb.Append(Convert.ToString(table[r, c]) ?? "");
            }
            if (r < rows - 1) sb.AppendLine();
        }
        return sb.ToString();
    }

    private static string QuoteForR(string value)
    {
        return "\"" + value.Replace("\\", "\\\\").Replace("\"", "\\\"") + "\"";
    }

    private static string QuoteForExcelFormula(string value)
    {
        return "\"" + value.Replace("\"", "\"\"") + "\"";
    }

    private static string CleanRHelpText(string text)
    {
        if (string.IsNullOrEmpty(text)) return text ?? "";
        string s = text.Replace("_\b", "");
        s = System.Text.RegularExpressions.Regex.Replace(s, @"(.)\x08\1", "$1");
        s = s.Replace("\b", "");
        return s;
    }

    private static string NormalizeNewlines(string text)
    {
        if (text == null) return "";
        return text.Replace("\r\n", "\n").Replace("\r", "\n").Replace("\n", "\r\n");
    }
}

[ComVisible(true)]
[Guid("0A345E69-111B-458D-A307-111111111202")]
[ProgId("TREx.BottomConsoleTaskPane")]
public class TRExBottomConsoleTaskPane : UserControl
{
    private readonly TextBox _outputBox;
    private readonly TextBox _inputBox;
    private readonly Timer _refreshTimer;

    public TRExBottomConsoleTaskPane()
    {
        TRExTaskPanes.ConsoleControl = this;
        Dock = DockStyle.Fill;

        _outputBox = new TextBox
        {
            Dock = DockStyle.Fill,
            Multiline = true,
            ReadOnly = true,
            ScrollBars = ScrollBars.Both,
            WordWrap = false,
            Font = new Font("Consolas", 9.0f)
        };

        _inputBox = new TextBox
        {
            Dock = DockStyle.Bottom,
            Height = 70,
            Multiline = true,
            ScrollBars = ScrollBars.Vertical,
            Font = new Font("Consolas", 9.0f)
        };
        _inputBox.KeyDown += InputBoxKeyDown;

        FlowLayoutPanel buttons = new FlowLayoutPanel
        {
            Dock = DockStyle.Bottom,
            Height = 34,
            FlowDirection = FlowDirection.LeftToRight,
            WrapContents = false
        };

        Button run = new Button { Text = "Run", Width = 80, Height = 26, Margin = new Padding(3, 4, 3, 3) };
        run.Click += delegate { RunInput(); };
        Button clear = new Button { Text = "Clear", Width = 80, Height = 26, Margin = new Padding(3, 4, 3, 3) };
        clear.Click += delegate { _outputBox.Clear(); };
        Button refresh = new Button { Text = "Refresh", Width = 80, Height = 26, Margin = new Padding(3, 4, 3, 3) };
        refresh.Click += delegate { RefreshConsoleLog(); };
        Label hint = new Label
        {
            Text = "Ctrl+Enter runs code. ?topic opens Help. plot(...) updates Plots.",
            AutoSize = true,
            Padding = new Padding(8, 8, 0, 0)
        };

        buttons.Controls.Add(run);
        buttons.Controls.Add(clear);
        buttons.Controls.Add(refresh);
        buttons.Controls.Add(hint);

        Controls.Add(_outputBox);
        Controls.Add(buttons);
        Controls.Add(_inputBox);

        AppendOutput("# TREx Console ready. Submit R code with Ctrl+Enter or Run.\r\n");

        _refreshTimer = new Timer { Interval = 1500 };
        _refreshTimer.Tick += delegate
        {
            if (!TRExFunctions.IsBridgeOfflineMode())
                RefreshConsoleLog();
        };
        _refreshTimer.Enabled = !TRExFunctions.IsBridgeOfflineMode();
        if (!TRExFunctions.IsBridgeOfflineMode())
            RefreshConsoleLog();
    }

    public void FocusInput()
    {
        _inputBox.Focus();
    }

    public void SetBridgePollingEnabled(bool enabled)
    {
        if (_refreshTimer != null)
            _refreshTimer.Enabled = enabled;
    }

    private void InputBoxKeyDown(object sender, KeyEventArgs e)
    {
        if (e.Control && e.KeyCode == Keys.Enter)
        {
            e.SuppressKeyPress = true;
            RunInput();
        }
    }

    private void RunInput()
    {
        string code = _inputBox.Text;
        if (string.IsNullOrWhiteSpace(code)) return;
        _inputBox.Clear();

        string topic = TryParseHelpTopic(code);
        if (!string.IsNullOrWhiteSpace(topic))
        {
            string helpText = TRExFunctions.RHelpText(topic);
            AppendOutput("> " + code.Trim() + "\r\n# Help opened for: " + topic + "\r\n");
            TRExTaskPanes.ShowHelpPane(topic, helpText);
            return;
        }

        if (LooksLikePlotCode(code))
        {
            object pathObj = TRExFunctions.RPlotFile(code);
            string path = Convert.ToString(pathObj) ?? "";
            if (path.StartsWith("#R_", StringComparison.OrdinalIgnoreCase))
            {
                AppendOutput("> " + code.Trim() + "\r\n" + path + "\r\n" + Convert.ToString(TRExFunctions.RLastRError()) + "\r\n");
            }
            else
            {
                AppendOutput("> " + code.Trim() + "\r\n# Plot opened in Plots pane: " + path + "\r\n");
                TRExTaskPanes.ShowPlotsPane(path);
                TRExTaskPanes.RefreshSidePane();
            }
            RefreshConsoleLog();
            return;
        }

        string result = TRExFunctions.RConsoleRunText(code);
        if (result != null && result.StartsWith("#R_", StringComparison.OrdinalIgnoreCase))
        {
            AppendOutput(result);
            AppendOutput("\r\n");
        }
        RefreshConsoleLog();
        TRExTaskPanes.RefreshSidePane();
    }

    public void RefreshConsoleLog()
    {
        if (TRExFunctions.IsBridgeOfflineMode())
            return;

        string log = TRExFunctions.RConsoleLogText();
        if (string.IsNullOrWhiteSpace(log)) return;
        if (log.StartsWith("#R_", StringComparison.OrdinalIgnoreCase)) return;

        string normalized = NormalizeNewlines(log);
        if (_outputBox.Text != normalized)
        {
            _outputBox.Text = normalized;
            _outputBox.SelectionStart = _outputBox.TextLength;
            _outputBox.ScrollToCaret();
        }
    }

    private void AppendOutput(string text)
    {
        if (text == null) text = "";
        _outputBox.AppendText(NormalizeNewlines(text));
        _outputBox.SelectionStart = _outputBox.TextLength;
        _outputBox.ScrollToCaret();
    }

    private static string TryParseHelpTopic(string code)
    {
        string text = (code ?? "").Trim();
        if (text.StartsWith("?"))
        {
            string topic = text.TrimStart('?').Trim();
            if (topic.StartsWith("?")) topic = topic.TrimStart('?').Trim();
            return CleanTopic(topic);
        }

        if (text.StartsWith("help(", StringComparison.OrdinalIgnoreCase) && text.EndsWith(")"))
        {
            string inner = text.Substring(5, text.Length - 6).Trim();
            return CleanTopic(inner);
        }

        return "";
    }

    private static string CleanTopic(string topic)
    {
        topic = (topic ?? "").Trim();
        while (topic.StartsWith("?", StringComparison.Ordinal))
            topic = topic.Substring(1).Trim();
        while (topic.EndsWith("?", StringComparison.Ordinal))
            topic = topic.Substring(0, topic.Length - 1).Trim();
        if ((topic.StartsWith("\"") && topic.EndsWith("\"")) || (topic.StartsWith("'") && topic.EndsWith("'")))
            topic = topic.Substring(1, topic.Length - 2).Trim();
        return topic.Trim();
    }

    private static bool LooksLikePlotCode(string code)
    {
        string text = (code ?? "").ToLowerInvariant();
        return text.Contains("plot(") || text.Contains("ggplot(") || text.Contains("hist(") || text.Contains("boxplot(") || text.Contains("barplot(") || text.Contains("pairs(");
    }

    private static string NormalizeNewlines(string text)
    {
        if (text == null) return "";
        return text.Replace("\r\n", "\n").Replace("\r", "\n").Replace("\n", "\r\n");
    }
}
