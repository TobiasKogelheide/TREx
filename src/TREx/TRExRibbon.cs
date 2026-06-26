using ExcelDna.Integration;
using ExcelDna.Integration.CustomUI;
using System;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;
using System.Windows.Forms;

[ComVisible(true)]
public class TRExRibbon : ExcelRibbon
{
    private static Form ObjectBrowserForm;
    private static ListView ObjectBrowserList;
    private static Form StatusPanelForm;
    private static TextBox StatusPanelBox;

    public override string GetCustomUI(string ribbonId)
    {
        return @"
<customUI xmlns='http://schemas.microsoft.com/office/2009/07/customui'>
  <ribbon>
    <tabs>
      <tab id='TRExTab' label='T-REx'>
        <group id='TRExSessionGroup' label='Session'>
          <button id='TRExStartBridge' label='Start Bridge' imageMso='MacroPlay' size='large' onAction='StartBridge' screentip='Start the R bridge' supertip='Starts the managed R bridge process for the active workbook.' />
          <box id='TRExSessionActionsBox' boxStyle='vertical'>
            <button id='TRExStopBridge' label='Stop' imageMso='CancelRequest' size='normal' onAction='StopBridge' screentip='Stop bridge' supertip='Stops the R bridge and returns control to the R terminal.' />
            <button id='TRExRestartBridge' label='Restart' imageMso='Repeat' size='normal' onAction='RestartBridge' screentip='Restart bridge' supertip='Stops and starts the R bridge again.' />
          </box>
          <box id='TRExSessionInfoBox' boxStyle='vertical'>
            <button id='TRExCheckStatus' label='Status' imageMso='Info' size='normal' onAction='CheckStatus' screentip='Show status' supertip='Shows add-in status and bridge status in one dialog.' />
            <button id='TRExRebuildSession' label='Rebuild' imageMso='RefreshAll' size='normal' onAction='RebuildRSession' screentip='Rebuild R session' supertip='Clears user objects, reruns workbook R_RUN formulas, then refreshes R_GET cells.' />
          </box>
        </group>
        <group id='TRExRunGroup' label='Run'>
          <button id='TRExRunSelectedCell' label='Run Cell' getImage='GetRibbonImage' size='large' onAction='RunSelectedCell' screentip='Run selected R code' supertip='Runs plain R code from the selected cell or range.' />
          <box id='TRExRunActionsBox' boxStyle='vertical'>
            <button id='TRExRunSelectedOutput' label='Run + Output' imageMso='TableInsert' size='normal' onAction='RunSelectedInsertOutput' screentip='Run and insert output' supertip='Runs selected plain R code and inserts captured text output next to the selection.' />
            <button id='TRExInsertRMacro' label='Insert R Macro' imageMso='ControlsGallery' size='normal' onAction='InsertRMacroButton' screentip='Insert R macro button' supertip='Creates a worksheet Form Control button assigned to TREx_Button_RunCode and stores R code or script commands in the button Alternative Text.' />
          </box>
        </group>
        <group id='TRExPlotGroup' label='Plots'>
          <button id='TRExInsertPlotCell' label='Insert Plot' imageMso='PictureInsertFromFile' size='large' onAction='InsertPlotFromSelectedCell' screentip='Insert plot from selected cells' supertip='Runs plotting code from a selected cell or selected range and inserts the resulting image into the worksheet.' />
        </group>
        <group id='TRExPanesGroup' label='Panes'>
          <button id='TRExShowConsolePanel' label='Console' imageMso='VisualBasic' size='large' onAction='ShowBridgeConsole' screentip='Show console' supertip='Toggles the bottom T-REx Console pane.' />
          <box id='TRExPanesGrid' boxStyle='horizontal'>
            <box id='TRExPanesLeftColumn' boxStyle='vertical'>
              <button id='TRExShowObjects' label='Environment' imageMso='TablePropertiesDialog' size='normal' onAction='ShowObjectBrowser' screentip='Show environment' supertip='Opens the T-REx side pane and selects the Environment tab.' />
              <button id='TRExShowHistoryPanel' label='History' imageMso='Undo' size='normal' onAction='ShowHistoryPane' screentip='Show R history' supertip='Opens the T-REx side pane and selects the R command history tab.' />
            </box>
            <box id='TRExPanesRightColumn' boxStyle='vertical'>
              <button id='TRExShowHelpPanel' label='Help' imageMso='Help' size='normal' onAction='RibbonShowHelpPane' screentip='Show help' supertip='Opens the T-REx side pane and selects the R help tab.' />
              <button id='TRExShowPlotsPanel' label='Plots' imageMso='ChartInsert' size='normal' onAction='RibbonShowPlotsPane' screentip='Show plots' supertip='Opens the T-REx side pane and selects the plot gallery tab.' />
            </box>
          </box>
        </group>
        <group id='TRExProjectGroup' label='Project'>
          <menu id='TRExProjectMenu' label='Project' imageMso='Folder' size='large' screentip='Project commands' supertip='Project directory and add-in settings for the active workbook.'>
            <button id='TRExSetProjectDir' label='Project Dir' imageMso='Folder' onAction='SetProjectDirectory' screentip='Set project directory' supertip='Sets the project directory for this workbook.' />
            <button id='TRExOpenProjectDir' label='Open Dir' imageMso='FileOpen' onAction='OpenProjectDirectory' screentip='Open project directory' supertip='Opens the workbook project directory in Windows Explorer.' />
            <menuSeparator id='TRExProjectSettingsSeparator' />
            <button id='TRExSettingsWindow' label='Settings' imageMso='ControlsGallery' onAction='ShowSettingsWindow' screentip='Settings' supertip='Opens the T-REx settings dialog, including the R executable path.' />
          </menu>
        </group>
        <group id='TRExSecurityGroup' label='Security'>
          <menu id='TRExSecurityMenu' label='Security' imageMso='Lock' size='large' screentip='Security commands' supertip='Workbook trust and execution-policy commands.'>
            <button id='TRExTrustWorkbook' label='Trust' imageMso='Lock' onAction='TrustWorkbook' screentip='Trust workbook' supertip='Marks this workbook as trusted for R execution.' />
            <button id='TRExUntrustWorkbook' label='Untrust' imageMso='Unlock' onAction='UntrustWorkbook' screentip='Untrust workbook' supertip='Removes trust from this workbook.' />
            <button id='TRExTrustStatus' label='Status' imageMso='Info' onAction='ShowTrustStatus' screentip='Trust status' supertip='Shows workbook trust and execution policy.' />
            <menuSeparator id='TRExSecurityPolicySeparator' />
            <button id='TRExPolicyLocked' label='Locked' imageMso='Lock' onAction='SetPolicyLocked' screentip='Policy locked' supertip='Blocks active R execution.' />
          </menu>
        </group>
        <group id='TRExDiagnosticsGroup' label='Diagnostics'>
          <menu id='TRExDiagnosticsMenu' label='Diagnostics' imageMso='ErrorChecking' size='large' screentip='Diagnostics commands' supertip='Errors, dependencies, audit information, macro installation, and add-in information.'>
            <button id='TRExShowLastError' label='Last Error' imageMso='ErrorChecking' onAction='ShowLastError' screentip='Show last error' supertip='Shows the last .NET and R errors recorded by the add-in.' />
            <button id='TRExShowDependencyPane' label='Dependencies' imageMso='TraceDependents' onAction='ShowDependencyPane' screentip='Dependencies' supertip='Shows dependency and object-change diagnostics.' />
            <button id='TRExShowExecutionLog' label='Audit Log' imageMso='ReviewTrackChanges' onAction='ShowExecutionLog' screentip='Audit log' supertip='Opens audit logs in a separate window.' />
            <button id='TRExDependencyStatus' label='Dependency Status' imageMso='Info' onAction='ShowDependencyStatus' screentip='Dependency status' supertip='Shows the current dependency refresh settings and tracked cells.' />
            <button id='TRExToggleDiagnosticMode' label='Toggle Diagnostic Mode' imageMso='TraceDependents' onAction='ToggleDiagnosticMode' screentip='Toggle diagnostic mode' supertip='Switches between fast standard tracking and full diagnostic tracking. Diagnostic mode takes full environment snapshots and may be slower with large objects.' />
            <button id='TRExClearHistory' label='Clear Audit' imageMso='Delete' onAction='ClearHistory' screentip='Clear audit history' supertip='Clears audit and dependency history without deleting R objects.' />
            <menuSeparator id='TRExDiagnosticsToolsSeparator' />
            <button id='TRExInstallMacros' label='Install Macros' imageMso='MacroSecurity' onAction='InstallMacros' screentip='Install visible workbook macros' supertip='Installs visible VBA wrapper macros in the active workbook so they appear in Alt+F8 and can be assigned to worksheet buttons. This requires Trust access to the VBA project object model.' />
            <button id='TRExAbout' label='About' imageMso='Info' onAction='ShowAbout' screentip='About T-REx' supertip='Shows T-REx version and project information.' />
          </menu>
        </group>
      </tab>
    </tabs>
  </ribbon>
</customUI>";    }

    public void CheckStatus(IRibbonControl control)
    {
        StringBuilder sb = new StringBuilder();
        sb.AppendLine("Status");
        sb.AppendLine(AsText(TRExFunctions.RStatusText()));
        sb.AppendLine();
        sb.AppendLine("Bridge");
        sb.AppendLine(AsText(TRExFunctions.RBridgeStatus()));
        Info("T-REx status", sb.ToString());
    }

    public void StartBridge(IRibbonControl control)
    {
        using (Form wait = CreateWaitWindow("Connecting to the R session... Please wait"))
        {
            wait.Show();
            wait.Refresh();
            Application.DoEvents();

            object result = TRExFunctions.RStartBridge();
            string text = AsText(result);

            wait.Close();
            Application.DoEvents();

            if (text.StartsWith("#R_", StringComparison.OrdinalIgnoreCase))
                Error("TREx start bridge failed", text + "\r\n\r\n" + AsText(TRExFunctions.RLastError()));
            else
                Info("TREx start bridge", text);
        }
    }

    public void StopBridge(IRibbonControl control)
    {
        object result = TRExFunctions.RStopBridge();
        Info("TREx stop bridge", AsText(result));
    }

    public void RestartBridge(IRibbonControl control)
    {
        object result = TRExFunctions.RRestartBridge();
        string text = AsText(result);
        if (text.Contains("#R_"))
            Error("TREx restart bridge", text + "\n\n" + AsText(TRExFunctions.RLastError()));
        else
            Info("TREx restart bridge", text);
    }

    public void SelectRExe(IRibbonControl control)
    {
        try
        {
            using (OpenFileDialog dialog = new OpenFileDialog())
            {
                dialog.Title = "Select R.exe or Rterm.exe";
                dialog.Filter = "R executable|R.exe;Rterm.exe|Executable files|*.exe|All files|*.*";
                dialog.CheckFileExists = true;
                dialog.Multiselect = false;

                string current = AsText(TRExFunctions.RExePath());
                if (!string.IsNullOrWhiteSpace(current) && System.IO.File.Exists(current))
                {
                    dialog.InitialDirectory = System.IO.Path.GetDirectoryName(current);
                    dialog.FileName = current;
                }

                if (dialog.ShowDialog() != DialogResult.OK)
                    return;

                object result = TRExFunctions.RSetRExePath(dialog.FileName);
                string text = AsText(result);
                if (text.StartsWith("#R_", StringComparison.OrdinalIgnoreCase))
                    Error("TREx R executable", text + "\n\n" + AsText(TRExFunctions.RLastError()));
                else
                    Info("TREx R executable", "Configured R executable:\n" + text);
            }
        }
        catch (Exception ex)
        {
            Error("TREx R executable failed", ex.Message);
        }
    }

    public void ShowBridgeStatus(IRibbonControl control)
    {
        object result = TRExFunctions.RBridgeStatus();
        Info("TREx bridge status", AsText(result));
    }

    public void DisconnectBridge(IRibbonControl control)
    {
        object result = TRExFunctions.RDisconnect();
        Info("TREx disconnect", AsText(result));
    }

    public void SetAutomaticMode(IRibbonControl control)
    {
        object result = TRExFunctions.RSetMode("automatic");
        Info("TREx mode", "Mode set to: " + AsText(result));
    }

    public void SetManualMode(IRibbonControl control)
    {
        object result = TRExFunctions.RSetMode("manual");
        Info("TREx mode", "Mode set to: " + AsText(result));
    }

    public void InitializeWorkbook(IRibbonControl control)
    {
        object result = TRExFunctions.RInitWorkbook();
        Info("TREx workbook initialized", AsText(result));
    }

    public void SetProjectDirectory(IRibbonControl control)
    {
        try
        {
            using (FolderBrowserDialog dialog = new FolderBrowserDialog())
            {
                dialog.Description = "Select the TREx project directory for this workbook";
                dialog.ShowNewFolderButton = true;

                string current = TRExFunctions.GetConfiguredProjectDir();
                if (!string.IsNullOrWhiteSpace(current) && System.IO.Directory.Exists(current))
                    dialog.SelectedPath = current;

                if (dialog.ShowDialog() != DialogResult.OK)
                    return;

                object result = TRExFunctions.RSetProjectDir(dialog.SelectedPath);
                Info("TREx project directory", AsText(result));
            }
        }
        catch (Exception ex)
        {
            Error("TREx project directory failed", ex.Message);
        }
    }

    public void OpenProjectDirectory(IRibbonControl control)
    {
        object result = TRExFunctions.OpenProjectDirectory();
        string text = AsText(result);

        if (string.Equals(text, "#R_PROJECT_DIR_NOT_SET", StringComparison.OrdinalIgnoreCase))
        {
            Warning(
                "TREx project directory",
                "No project directory is set. Choose Project Dir to select one, " +
                "or start the bridge to create the default project directory.");
            return;
        }

        if (text.StartsWith("#R_", StringComparison.OrdinalIgnoreCase))
            Error("TREx open project directory failed", text + "\n" + AsText(TRExFunctions.RLastError()));
    }

    public void ShowWorkbookSettings(IRibbonControl control)
    {
        object result = TRExFunctions.RWorkbookSettings();
        Info("TREx workbook settings", AsText(result));
    }

    public void ShowProjectStatus(IRibbonControl control)
    {
        object result = TRExFunctions.RProjectStatus();
        Info("TREx project status", AsText(result));
    }

    public void RunSelectedCell(IRibbonControl control)
    {
        TRExCommands.RunSelection();
    }

    public void RunSelectedInsertOutput(IRibbonControl control)
    {
        TRExCommands.RunSelectionInsertOutput();
    }

    public void InsertRMacroButton(IRibbonControl control)
    {
        TRExCommands.ShowInsertRMacroDialog();
    }

    public void RunSelectedRange(IRibbonControl control)
    {
        TRExCommands.RunSelection();
    }

    public void RunActiveSheetRFormulas(IRibbonControl control)
    {
        try
        {
            string oldMode = AsText(TRExFunctions.RMode());
            TRExFunctions.RSetMode("automatic");

            dynamic app = ExcelDnaUtil.Application;
            dynamic sheet = app.ActiveSheet;
            sheet.Calculate();

            TRExFunctions.RSetMode(oldMode);
            Info("T-REx", "Active sheet recalculated with TREx automatic mode temporarily enabled.");
        }
        catch (Exception ex)
        {
            Error("TREx active sheet recalculation failed", ex.Message);
        }
    }

    public void RecalculateWorkbook(IRibbonControl control)
    {
        try
        {
            dynamic app = ExcelDnaUtil.Application;
            app.CalculateFull();
            Info("T-REx", "Workbook recalculation requested.");
        }
        catch (Exception ex)
        {
            Error("TREx workbook recalculation failed", ex.Message);
        }
    }

    public void RebuildRSession(IRibbonControl control)
    {
        DialogResult confirm = MessageBox.Show(
            "Rebuild the R session from this workbook?\r\n\r\nThis removes user-level R objects, reruns R_RUN/R_RUN_NOW formulas in workbook order, and refreshes R_GET cells.",
            "TREx rebuild R session",
            MessageBoxButtons.YesNo,
            MessageBoxIcon.Warning);
        if (confirm != DialogResult.Yes)
            return;

        object result = TRExFunctions.RebuildRSession();
        string text = AsText(result);
        if (text.StartsWith("#R_", StringComparison.OrdinalIgnoreCase))
            Error("TREx rebuild R session failed", text + "\r\n\r\n" + AsText(TRExFunctions.RLastError()) + "\r\n\r\n" + AsText(TRExFunctions.RLastRError()));
        else
            Info("TREx rebuild R session", text);
    }


    public void InsertPlotFromSelectedCell(IRibbonControl control)
    {
        string code = GetSelectionText();
        SaveAndInsertPlot(code, "selection");
    }

    public void InsertPlotFromSelectedRange(IRibbonControl control)
    {
        string code = GetSelectionText();
        SaveAndInsertPlot(code, "selected range");
    }

    public void InsertLastPlot(IRibbonControl control)
    {
        object path = TRExFunctions.RLastPlot();
        InsertPlotPathWithDialog(path, "last plot");
    }

    public void ShowPlotStatus(IRibbonControl control)
    {
        object result = TRExFunctions.RPlotStatus();
        Info("TREx plot status", AsText(result));
    }

    public void ShowObjectBrowser(IRibbonControl control)
    {
        try
        {
            TRExTaskPanes.ShowObjectBrowserPane();
        }
        catch (Exception ex)
        {
            Error("TREx object browser failed", ex.Message);
        }
    }

    public void ShowStatusPanel(IRibbonControl control)
    {
        try
        {
            TRExTaskPanes.ShowStatusPane();
        }
        catch (Exception ex)
        {
            Error("T-REx status panel failed", ex.Message);
        }
    }

    public void ShowBridgeConsole(IRibbonControl control)
    {
        try
        {
            TRExTaskPanes.ShowConsolePane();
        }
        catch (Exception ex)
        {
            Error("TREx bridge console failed", ex.Message);
        }
    }

    public void ShowSettingsWindow(IRibbonControl control)
    {
        ShowSettingsDialog();
    }

    public void InstallMacros(IRibbonControl control)
    {
        TRExCommands.InstallVisibleWorkbookMacros(showSuccess: true);
    }

    public void ShowSettingsPane(IRibbonControl control)
    {
        ShowSettingsDialog();
    }


    public void ShowHistoryPane(IRibbonControl control)
    {
        try
        {
            TRExTaskPanes.ShowHistoryPane();
        }
        catch (Exception ex)
        {
            Error("TREx history pane failed", ex.Message);
        }
    }

    public void RibbonShowPlotsPane(IRibbonControl control)
    {
        try
        {
            TRExTaskPanes.ShowPlotsPane();
        }
        catch (Exception ex)
        {
            Error("TREx plots pane failed", ex.Message);
        }
    }

    public void RibbonShowHelpPane(IRibbonControl control)
    {
        try
        {
            TRExTaskPanes.ShowHelpPane();
        }
        catch (Exception ex)
        {
            Error("TREx help pane failed", ex.Message);
        }
    }


    public void ShowDependencyPane(IRibbonControl control)
    {
        try
        {
            TRExTaskPanes.ShowDependencyPane(false);
        }
        catch (Exception ex)
        {
            Error("TREx dependency pane failed", ex.Message);
        }
    }

    public void ShowExecutionLog(IRibbonControl control)
    {
        ShowAuditLogWindow();
    }

    public void RefreshSelection(IRibbonControl control)
    {
        try
        {
            if (!SelectionContainsTRExFormula())
            {
                Info("TREx refresh", "Select a cell or range containing a T-REx worksheet formula such as R_GET(...), R_RUN(...), R_CALL(...), R_EVAL(...), R_PLOT_FILE(...), or R_CONSOLE_RUN(...). ");
                return;
            }

            object result = TRExFunctions.CalculateSelectedTRExFormulas(true);
            string text = AsText(result);
            if (text.StartsWith("#R_", StringComparison.OrdinalIgnoreCase))
                Error("TREx refresh failed", text + "\r\n\r\n" + AsText(TRExFunctions.RLastError()));
            else
                Info("TREx refresh", text);
        }
        catch (Exception ex)
        {
            Error("TREx refresh failed", ex.Message);
        }
    }

    public void RefreshDependents(IRibbonControl control)
    {
        RefreshSelection(control);
    }

    public void ShowDependencyStatus(IRibbonControl control)
    {
        Info("TREx dependency status", AsText(TRExFunctions.RDependencyStatus()));
    }

    public void ToggleDiagnosticMode(IRibbonControl control)
    {
        object result = TRExFunctions.RToggleDiagnosticMode();
        string text = AsText(result);
        if (text.StartsWith("#R_", StringComparison.OrdinalIgnoreCase))
            Error("TREx diagnostic mode failed", text + "\r\n\r\n" + AsText(TRExFunctions.RLastError()) + "\r\n\r\n" + AsText(TRExFunctions.RLastRError()));
        else
            Info("TREx diagnostic mode", text + "\r\n\r\nStandard mode avoids full workspace snapshots during normal execution. Diagnostic mode enables full environment snapshots and object-size metadata for troubleshooting.");
    }

    public void TrustWorkbook(IRibbonControl control)
    {
        DialogResult confirm = MessageBox.Show(
            "Trust this workbook for TREx code execution?\n\nOnly trust workbooks whose formulas and project scripts you have inspected.",
            "TREx trust workbook",
            MessageBoxButtons.YesNo,
            MessageBoxIcon.Warning);
        if (confirm != DialogResult.Yes)
            return;

        object result = TRExFunctions.RTrustWorkbook();
        Info("TREx trust workbook", AsText(result) + "\n\n" + AsText(TRExFunctions.RTrustStatus()));
    }

    public void UntrustWorkbook(IRibbonControl control)
    {
        object result = TRExFunctions.RUntrustWorkbook();
        Info("TREx trust workbook", AsText(result) + "\n\n" + AsText(TRExFunctions.RTrustStatus()));
    }

    public void ShowTrustStatus(IRibbonControl control)
    {
        Info("TREx trust status", AsText(TRExFunctions.RTrustStatus()));
    }

    public void SetPolicyTrustedOnly(IRibbonControl control)
    {
        object result = TRExFunctions.RSetExecutionPolicy("trusted_only");
        Info("TREx execution policy", "Policy set to: " + AsText(result));
    }

    public void SetPolicyLocked(IRibbonControl control)
    {
        object result = TRExFunctions.RSetExecutionPolicy("locked");
        Info("TREx execution policy", "Policy set to: " + AsText(result));
    }

    public void SetPolicyAllowAll(IRibbonControl control)
    {
        DialogResult confirm = MessageBox.Show(
            "Allow all TREx execution for this workbook, even if it is not trusted?\n\nUse this only for controlled local development.",
            "TREx execution policy",
            MessageBoxButtons.YesNo,
            MessageBoxIcon.Warning);
        if (confirm != DialogResult.Yes)
            return;

        object result = TRExFunctions.RSetExecutionPolicy("allow_all");
        Info("TREx execution policy", "Policy set to: " + AsText(result));
    }

    public void ClearHistory(IRibbonControl control)
    {
        object result = TRExFunctions.RClearHistory();
        string text = AsText(result);
        if (text.StartsWith("#R_", StringComparison.OrdinalIgnoreCase))
            Error("TREx clear history failed", text + "\n\n" + AsText(TRExFunctions.RLastError()));
        else
            Info("TREx audit history", text);
    }

    private static void ShowSettingsDialog()
    {
        try
        {
            using (Form form = new Form())
            {
                form.Text = "TREx Settings";
                form.Width = 820;
                form.Height = 470;
                form.StartPosition = FormStartPosition.CenterScreen;
                form.FormBorderStyle = FormBorderStyle.FixedDialog;
                form.MaximizeBox = false;
                form.MinimizeBox = false;

                TableLayoutPanel grid = new TableLayoutPanel();
                grid.Dock = DockStyle.Fill;
                grid.ColumnCount = 3;
                grid.RowCount = 8;
                grid.Padding = new Padding(12);
                grid.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 160));
                grid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
                grid.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 90));

                TextBox rExe = AddRExecutableSetting(grid, 0, AsText(TRExFunctions.RExePath()));
                TextBox bridgeRoot = AddTextSetting(grid, 1, "Bridge root", AsText(TRExFunctions.RBridgeRoot()));
                TextBox projectDir = AddTextSetting(grid, 2, "Project directory", TRExFunctions.GetConfiguredProjectDir());
                TextBox simScript = AddTextSetting(grid, 3, "Simulation script", AsText(TRExFunctions.RSimulationScript()));
                ComboBox mode = AddComboSetting(grid, 4, "Calculation mode", new[] { "automatic", "manual" }, AsText(TRExFunctions.RMode()));
                ComboBox policy = AddComboSetting(grid, 5, "Execution policy", new[] { "trusted_only", "locked", "allow_all" }, ExtractSettingValue(TRExFunctions.RTrustStatus(), "execution_policy", "trusted_only"));
                ComboBox autoRefresh = AddComboSetting(grid, 6, "Auto refresh", new[] { "off", "on" }, AsText(TRExFunctions.RAutoRefresh()));
                ComboBox runCache = AddComboSetting(grid, 7, "R_RUN cache", new[] { "on", "off" }, AsText(TRExFunctions.RRunCache()));

                FlowLayoutPanel buttons = new FlowLayoutPanel();
                buttons.FlowDirection = FlowDirection.RightToLeft;
                buttons.Dock = DockStyle.Bottom;
                buttons.Height = 48;
                buttons.Padding = new Padding(8);

                Button ok = new Button();
                ok.Text = "OK";
                ok.Width = 90;
                ok.DialogResult = DialogResult.OK;
                Button cancel = new Button();
                cancel.Text = "Cancel";
                cancel.Width = 90;
                cancel.DialogResult = DialogResult.Cancel;

                buttons.Controls.Add(ok);
                buttons.Controls.Add(cancel);
                form.Controls.Add(grid);
                form.Controls.Add(buttons);
                form.AcceptButton = ok;
                form.CancelButton = cancel;

                if (form.ShowDialog() != DialogResult.OK)
                    return;

                StringBuilder messages = new StringBuilder();
                if (!string.IsNullOrWhiteSpace(rExe.Text)) messages.AppendLine("R exe: " + AsText(TRExFunctions.RSetRExePath(rExe.Text.Trim())));
                if (!string.IsNullOrWhiteSpace(bridgeRoot.Text)) messages.AppendLine("Bridge root: " + AsText(TRExFunctions.RSetBridgeRoot(bridgeRoot.Text.Trim())));
                if (!string.IsNullOrWhiteSpace(projectDir.Text)) messages.AppendLine("Project dir: " + AsText(TRExFunctions.RSetProjectDir(projectDir.Text.Trim())));
                if (!string.IsNullOrWhiteSpace(simScript.Text)) messages.AppendLine("Simulation script: " + AsText(TRExFunctions.RSetSimulationScript(simScript.Text.Trim())));
                messages.AppendLine("Mode: " + AsText(TRExFunctions.RSetMode(Convert.ToString(mode.SelectedItem))));
                messages.AppendLine("Policy: " + AsText(TRExFunctions.RSetExecutionPolicy(Convert.ToString(policy.SelectedItem))));
                messages.AppendLine("Auto refresh: " + AsText(TRExFunctions.RSetAutoRefresh(Convert.ToString(autoRefresh.SelectedItem))));
                messages.AppendLine("R_RUN cache: " + AsText(TRExFunctions.RSetRunCache(Convert.ToString(runCache.SelectedItem))));

                Info("T-REx settings", messages.ToString());
            }
        }
        catch (Exception ex)
        {
            Error("T-REx settings failed", ex.Message);
        }
    }

    private static TextBox AddRExecutableSetting(TableLayoutPanel grid, int row, string value)
    {
        Label label = new Label();
        label.Text = "R executable";
        label.TextAlign = System.Drawing.ContentAlignment.MiddleLeft;
        label.Dock = DockStyle.Fill;

        TextBox box = new TextBox();
        box.Dock = DockStyle.Fill;
        box.Text = value ?? "";

        Button browse = new Button();
        browse.Text = "Browse...";
        browse.Dock = DockStyle.Fill;
        browse.Click += delegate
        {
            using (OpenFileDialog dialog = new OpenFileDialog())
            {
                dialog.Title = "Select R.exe or Rterm.exe";
                dialog.Filter = "R executable|R.exe;Rterm.exe|Executable files|*.exe|All files|*.*";
                dialog.CheckFileExists = true;
                dialog.Multiselect = false;

                string current = box.Text == null ? "" : box.Text.Trim();
                if (!string.IsNullOrWhiteSpace(current) && File.Exists(current))
                {
                    dialog.InitialDirectory = Path.GetDirectoryName(current);
                    dialog.FileName = current;
                }

                if (dialog.ShowDialog() == DialogResult.OK)
                    box.Text = dialog.FileName;
            }
        };

        grid.Controls.Add(label, 0, row);
        grid.Controls.Add(box, 1, row);
        grid.Controls.Add(browse, 2, row);
        return box;
    }

    private static TextBox AddTextSetting(TableLayoutPanel grid, int row, string label, string value)
    {
        Label l = new Label();
        l.Text = label;
        l.TextAlign = System.Drawing.ContentAlignment.MiddleLeft;
        l.Dock = DockStyle.Fill;
        TextBox box = new TextBox();
        box.Dock = DockStyle.Fill;
        box.Text = value ?? "";
        grid.Controls.Add(l, 0, row);
        grid.Controls.Add(box, 1, row);
        grid.SetColumnSpan(box, 2);
        return box;
    }

    private static ComboBox AddComboSetting(TableLayoutPanel grid, int row, string label, string[] values, string selected)
    {
        Label l = new Label();
        l.Text = label;
        l.TextAlign = System.Drawing.ContentAlignment.MiddleLeft;
        l.Dock = DockStyle.Fill;
        ComboBox combo = new ComboBox();
        combo.Dock = DockStyle.Fill;
        combo.DropDownStyle = ComboBoxStyle.DropDownList;
        combo.Items.AddRange(values);
        int idx = Array.IndexOf(values, selected ?? "");
        combo.SelectedIndex = idx >= 0 ? idx : 0;
        grid.Controls.Add(l, 0, row);
        grid.Controls.Add(combo, 1, row);
        grid.SetColumnSpan(combo, 2);
        return combo;
    }

    private static string ExtractSettingValue(object tableObj, string key, string fallback)
    {
        object[,] table = tableObj as object[,];
        if (table == null) return fallback;
        int rows = table.GetLength(0);
        for (int r = 0; r < rows; r++)
        {
            string k = Convert.ToString(table[r, 0]) ?? "";
            if (string.Equals(k, key, StringComparison.OrdinalIgnoreCase))
                return Convert.ToString(table[r, 1]) ?? fallback;
        }
        return fallback;
    }

    private static void SaveAndInsertPlot(string code, string sourceLabel)
    {
        if (string.IsNullOrWhiteSpace(code))
        {
            Warning("TREx plot", "No R plotting code found in the " + sourceLabel + ".");
            return;
        }

        object path = TRExFunctions.RPlotFile(code);
        InsertPlotPathWithDialog(path, sourceLabel);
    }

    private static void InsertPlotPathWithDialog(object path, string sourceLabel)
    {
        string pathText = AsText(path);
        if (pathText.StartsWith("#R_", StringComparison.OrdinalIgnoreCase))
        {
            Error("TREx plot failed", "Result: " + pathText + "\r\n\r\nR error:\r\n" + AsText(TRExFunctions.RLastRError()) + "\r\n\r\n.NET/add-in error:\r\n" + AsText(TRExFunctions.RLastError()));
            return;
        }

        object insert = TRExFunctions.InsertPictureAtActiveCell(pathText);
        string insertText = AsText(insert);
        if (insertText.StartsWith("#R_", StringComparison.OrdinalIgnoreCase))
        {
            Error("TREx insert plot failed", insertText + "\r\n\r\n" + AsText(TRExFunctions.RLastError()));
            return;
        }

        Info("TREx plot", "Inserted plot from " + sourceLabel + ":\r\n" + pathText);
    }

    private static void ShowObjectsDialog()
    {
        if (ObjectBrowserForm != null && !ObjectBrowserForm.IsDisposed)
        {
            RefreshObjectBrowserList();
            ObjectBrowserForm.Show();
            ObjectBrowserForm.Activate();
            return;
        }

        ObjectBrowserForm = new Form();
        ObjectBrowserForm.Text = "TREx Object Browser";
        ObjectBrowserForm.Width = 900;
        ObjectBrowserForm.Height = 560;
        ObjectBrowserForm.StartPosition = FormStartPosition.CenterScreen;
        ObjectBrowserForm.FormClosed += delegate
        {
            ObjectBrowserForm = null;
            ObjectBrowserList = null;
        };

        ObjectBrowserList = new ListView();
        ObjectBrowserList.View = View.Details;
        ObjectBrowserList.FullRowSelect = true;
        ObjectBrowserList.GridLines = true;
        ObjectBrowserList.Dock = DockStyle.Fill;

        FlowLayoutPanel buttons = new FlowLayoutPanel();
        buttons.Dock = DockStyle.Bottom;
        buttons.Height = 42;
        buttons.FlowDirection = FlowDirection.LeftToRight;

        Button insert = new Button();
        insert.Text = "Insert R_GET formula";
        insert.Width = 150;
        insert.Click += delegate
        {
            if (ObjectBrowserList == null || ObjectBrowserList.SelectedItems.Count == 0)
            {
                Warning("TREx object browser", "Select an R object first.");
                return;
            }

            string name = ObjectBrowserList.SelectedItems[0].Text;
            InsertRGetFormulaForObject(name);
        };

        Button refresh = new Button();
        refresh.Text = "Refresh";
        refresh.Width = 90;
        refresh.Click += delegate { RefreshObjectBrowserList(); };

        Button close = new Button();
        close.Text = "Close";
        close.Width = 90;
        close.Click += delegate { if (ObjectBrowserForm != null) ObjectBrowserForm.Close(); };

        buttons.Controls.Add(insert);
        buttons.Controls.Add(refresh);
        buttons.Controls.Add(close);
        ObjectBrowserForm.Controls.Add(ObjectBrowserList);
        ObjectBrowserForm.Controls.Add(buttons);

        RefreshObjectBrowserList();
        ObjectBrowserForm.Show();
    }

    private static void RefreshObjectBrowserList()
    {
        if (ObjectBrowserList == null)
            return;

        object data = TRExFunctions.RObjects();
        object[,] table = data as object[,];
        if (table == null)
        {
            ObjectBrowserList.Clear();
            ObjectBrowserList.Columns.Add("message", 500);
            ObjectBrowserList.Items.Add(AsText(data));
            return;
        }

        ObjectBrowserList.BeginUpdate();
        try
        {
            ObjectBrowserList.Clear();
            int rows = table.GetLength(0);
            int cols = table.GetLength(1);

            for (int c = 0; c < cols; c++)
            {
                string header = Convert.ToString(table[0, c]) ?? ("V" + (c + 1));
                ObjectBrowserList.Columns.Add(header, c == 0 ? 200 : 130);
            }

            for (int r = 1; r < rows; r++)
            {
                string first = Convert.ToString(table[r, 0]) ?? "";
                ListViewItem item = new ListViewItem(first);
                for (int c = 1; c < cols; c++)
                    item.SubItems.Add(Convert.ToString(table[r, c]) ?? "");
                ObjectBrowserList.Items.Add(item);
            }
        }
        finally
        {
            ObjectBrowserList.EndUpdate();
        }
    }

    private static void InsertRGetFormulaForObject(string objectName)
    {
        string expr = "get(" + QuoteForR(objectName) + ", envir=.GlobalEnv)";
        string formula = "=R_GET(" + QuoteForExcelFormula(expr) + ")";
        dynamic app = ExcelDnaUtil.Application;
        app.ActiveCell.FormulaLocal = formula;
    }

    private static string QuoteForR(string value)
    {
        return "\"" + value.Replace("\\", "\\\\").Replace("\"", "\\\"") + "\"";
    }

    private static string QuoteForExcelFormula(string value)
    {
        return "\"" + value.Replace("\"", "\"\"") + "\"";
    }

    private static void ShowStatusPanelDialog()
    {
        if (StatusPanelForm != null && !StatusPanelForm.IsDisposed)
        {
            if (StatusPanelBox != null)
                StatusPanelBox.Text = BuildStatusPanelText();
            StatusPanelForm.Show();
            StatusPanelForm.Activate();
            return;
        }

        StatusPanelForm = new Form();
        StatusPanelForm.Text = "TREx Status Panel";
        StatusPanelForm.Width = 900;
        StatusPanelForm.Height = 560;
        StatusPanelForm.StartPosition = FormStartPosition.CenterScreen;
        StatusPanelForm.FormClosed += delegate
        {
            StatusPanelForm = null;
            StatusPanelBox = null;
        };

        StatusPanelBox = new TextBox();
        StatusPanelBox.Multiline = true;
        StatusPanelBox.ReadOnly = true;
        StatusPanelBox.ScrollBars = ScrollBars.Both;
        StatusPanelBox.WordWrap = false;
        StatusPanelBox.Dock = DockStyle.Fill;

        Button refresh = new Button();
        refresh.Text = "Refresh";
        refresh.Dock = DockStyle.Bottom;
        refresh.Height = 36;
        refresh.Click += delegate { if (StatusPanelBox != null) StatusPanelBox.Text = BuildStatusPanelText(); };

        StatusPanelBox.Text = BuildStatusPanelText();
        StatusPanelForm.Controls.Add(StatusPanelBox);
        StatusPanelForm.Controls.Add(refresh);
        StatusPanelForm.Show();
    }

    private static string BuildStatusPanelText()
    {
        StringBuilder sb = new StringBuilder();
        sb.AppendLine("R_STATUS_TEXT");
        sb.AppendLine(AsText(TRExFunctions.RStatusText()));
        sb.AppendLine();
        sb.AppendLine("R_BRIDGE_STATUS");
        sb.AppendLine(AsText(TRExFunctions.RBridgeStatus()));
        sb.AppendLine();
        sb.AppendLine("R_PROJECT_STATUS");
        sb.AppendLine(AsText(TRExFunctions.RProjectStatus()));
        sb.AppendLine();
        sb.AppendLine("R_PLOT_STATUS");
        sb.AppendLine(AsText(TRExFunctions.RPlotStatus()));
        sb.AppendLine();
        sb.AppendLine("R_LAST_ERROR");
        sb.AppendLine(AsText(TRExFunctions.RLastError()));
        sb.AppendLine();
        sb.AppendLine("R_LAST_R_ERROR");
        sb.AppendLine(AsText(TRExFunctions.RLastRError()));
        return sb.ToString();
    }

    public void ShowLastError(IRibbonControl control)
    {
        string dotnetError = AsText(TRExFunctions.RLastError());
        string rError = AsText(TRExFunctions.RLastRError());

        if (string.IsNullOrWhiteSpace(dotnetError)) dotnetError = "<none>";
        if (string.IsNullOrWhiteSpace(rError)) rError = "<none>";

        Info("TREx last errors", ".NET/add-in error:\n" + dotnetError + "\n\nR-side error:\n" + rError);
    }

    private static void RunCodeWithDialog(string code, string sourceLabel)
    {
        if (string.IsNullOrWhiteSpace(code))
        {
            Warning("T-REx", "No R code found in the " + sourceLabel + ".");
            return;
        }

        string helpTopic = TryParseHelpTopic(code);
        if (!string.IsNullOrWhiteSpace(helpTopic))
        {
            string helpText = TRExFunctions.RHelpText(helpTopic);
            TRExTaskPanes.ShowHelpPane(helpTopic, helpText);
            return;
        }

        if (LooksLikePlotCode(code))
        {
            object plotPath = TRExFunctions.RPlotFile(code);
            string plotPathText = AsText(plotPath);
            if (plotPathText.StartsWith("#R_", StringComparison.OrdinalIgnoreCase))
            {
                string rError = AsText(TRExFunctions.RLastRError());
                string dotnetError = AsText(TRExFunctions.RLastError());
                Error("TREx plot execution failed", "Result: " + plotPathText + "\r\n\r\nR error:\r\n" + rError + "\r\n\r\n.NET/add-in error:\r\n" + dotnetError);
                return;
            }

            TRExTaskPanes.ShowPlotsPane(plotPathText);
            return;
        }

        object result = TRExFunctions.RRunNow(code);
        string resultText = AsText(result);

        TRExTaskPanes.RefreshSidePane();

        if (resultText.StartsWith("#R_", StringComparison.OrdinalIgnoreCase))
        {
            string rError = AsText(TRExFunctions.RLastRError());
            string dotnetError = AsText(TRExFunctions.RLastError());
            Error("TREx execution failed", "Result: " + resultText + "\r\n\r\nR error:\r\n" + rError + "\r\n\r\n.NET/add-in error:\r\n" + dotnetError);
            return;
        }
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
        if ((topic.StartsWith("\"") && topic.EndsWith("\"")) || (topic.StartsWith("'") && topic.EndsWith("'")))
            topic = topic.Substring(1, topic.Length - 2);
        return topic.Trim();
    }

    private static bool LooksLikePlotCode(string code)
    {
        string text = (code ?? "").ToLowerInvariant();
        return text.Contains("plot(") || text.Contains("ggplot(") || text.Contains("hist(") || text.Contains("boxplot(") || text.Contains("barplot(") || text.Contains("pairs(");
    }

    private static string GetActiveCellText()
    {
        dynamic app = ExcelDnaUtil.Application;
        object value = app.ActiveCell.Value2;
        return ValueToText(value, skipBlankRows: false);
    }

    private static string GetSelectionText()
    {
        dynamic app = ExcelDnaUtil.Application;
        object value = app.Selection.Value2;
        return ValueToText(value, skipBlankRows: true);
    }

    private static string ValueToText(object value, bool skipBlankRows)
    {
        if (value == null)
            return "";

        Array arr = value as Array;
        if (arr == null)
            return Convert.ToString(value) ?? "";

        if (arr.Rank != 2)
            return Convert.ToString(value) ?? "";

        int r0 = arr.GetLowerBound(0);
        int r1 = arr.GetUpperBound(0);
        int c0 = arr.GetLowerBound(1);
        int c1 = arr.GetUpperBound(1);

        StringBuilder sb = new StringBuilder();

        for (int r = r0; r <= r1; r++)
        {
            StringBuilder row = new StringBuilder();
            bool anyNonBlank = false;

            for (int c = c0; c <= c1; c++)
            {
                if (c > c0) row.Append('\t');

                object cellValue = arr.GetValue(r, c);
                string cellText = cellValue == null ? "" : Convert.ToString(cellValue) ?? "";
                if (!string.IsNullOrWhiteSpace(cellText)) anyNonBlank = true;
                row.Append(cellText);
            }

            if (!skipBlankRows || anyNonBlank)
            {
                if (sb.Length > 0) sb.AppendLine();
                sb.Append(row.ToString());
            }
        }

        return sb.ToString();
    }

    public object GetRibbonImage(IRibbonControl control)
    {
        try
        {
            if (control != null && string.Equals(control.Id, "TRExRunSelectedCell", StringComparison.OrdinalIgnoreCase))
                return LoadRLogoBitmap();
        }
        catch { }
        return null;
    }

    private static System.Drawing.Bitmap LoadRLogoBitmap()
    {
        try
        {
            Stream stream = Assembly.GetExecutingAssembly().GetManifestResourceStream("TREx.assets.Rlogo.png");
            if (stream == null) return null;
            using (stream)
            using (System.Drawing.Bitmap temp = new System.Drawing.Bitmap(stream))
            {
                return new System.Drawing.Bitmap(temp);
            }
        }
        catch
        {
            return null;
        }
    }

    private static Form CreateWaitWindow(string message)
    {
        Form form = new Form();
        form.Text = "T-REx";
        form.Width = 420;
        form.Height = 130;
        form.StartPosition = FormStartPosition.CenterScreen;
        form.FormBorderStyle = FormBorderStyle.FixedDialog;
        form.MaximizeBox = false;
        form.MinimizeBox = false;
        form.ControlBox = false;
        form.TopMost = true;

        Label label = new Label();
        label.Text = message;
        label.Dock = DockStyle.Fill;
        label.TextAlign = System.Drawing.ContentAlignment.MiddleCenter;
        label.Font = new System.Drawing.Font(label.Font.FontFamily, 10.0f, System.Drawing.FontStyle.Regular);
        form.Controls.Add(label);
        return form;
    }

    private static bool SelectionContainsTRExFormula()
    {
        try
        {
            dynamic app = ExcelDnaUtil.Application;
            dynamic selection = app.Selection;
            dynamic cells = null;
            try { cells = selection.Cells; } catch { cells = selection; }
            int total = 1;
            try { total = Convert.ToInt32(cells.Count); } catch { total = 1; }
            if (total <= 0) total = 1;

            for (int i = 1; i <= total; i++)
            {
                dynamic cell = null;
                try { cell = cells[i]; } catch { cell = selection; }
                bool hasFormula = false;
                try { hasFormula = Convert.ToBoolean(cell.HasFormula); } catch { hasFormula = false; }
                if (!hasFormula) continue;

                string formula = "";
                try { formula = Convert.ToString(cell.Formula2) ?? ""; } catch { }
                if (string.IsNullOrWhiteSpace(formula))
                {
                    try { formula = Convert.ToString(cell.Formula) ?? ""; } catch { }
                }
                if (LooksLikeTRExFormula(formula)) return true;
            }
        }
        catch { }
        return false;
    }

    private static bool LooksLikeTRExFormula(string formula)
    {
        if (string.IsNullOrWhiteSpace(formula)) return false;
        string f = formula.Trim().ToUpperInvariant();
        return f.Contains("R_RUN(") ||
               f.Contains("R_RUN_NOW(") ||
               f.Contains("R_GET(") ||
               f.Contains("R_EVAL(") ||
               f.Contains("R_CALL(") ||
               f.Contains("R_PLOT_FILE(") ||
               f.Contains("R_CONSOLE_RUN(") ||
               f.Contains("R_OBJECTS(") ||
               f.Contains("R_OBJECT_PREVIEW(") ||
               f.Contains("R_HELP(");
    }

    private static void ShowAuditLogWindow()
    {
        try
        {
            Form form = new Form();
            form.Text = "T-REx Audit Log";
            form.Width = 1050;
            form.Height = 650;
            form.StartPosition = FormStartPosition.CenterScreen;

            TextBox box = new TextBox();
            box.Multiline = true;
            box.ReadOnly = true;
            box.ScrollBars = ScrollBars.Both;
            box.WordWrap = false;
            box.Dock = DockStyle.Fill;
            box.Font = new System.Drawing.Font("Consolas", 9.0f);
            box.Text = AsText(TRExFunctions.RExecutionLog());

            FlowLayoutPanel buttons = new FlowLayoutPanel();
            buttons.Dock = DockStyle.Bottom;
            buttons.Height = 44;
            buttons.FlowDirection = FlowDirection.RightToLeft;
            buttons.Padding = new Padding(8, 6, 8, 6);

            Button close = new Button();
            close.Text = "Close";
            close.Width = 90;
            close.Click += delegate { form.Close(); };

            Button refresh = new Button();
            refresh.Text = "Refresh";
            refresh.Width = 90;
            refresh.Click += delegate { box.Text = AsText(TRExFunctions.RExecutionLog()); };

            buttons.Controls.Add(close);
            buttons.Controls.Add(refresh);
            form.Controls.Add(box);
            form.Controls.Add(buttons);
            form.Show();
        }
        catch (Exception ex)
        {
            Error("T-REx audit log failed", ex.Message);
        }
    }

    public void ShowAbout(IRibbonControl control)
    {
        try
        {
            Form form = new Form();
            form.Text = "About T-REx";
            form.Width = 780;
            form.Height = 620;
            form.StartPosition = FormStartPosition.CenterScreen;

            TextBox box = new TextBox();
            box.Multiline = true;
            box.ReadOnly = true;
            box.ScrollBars = ScrollBars.Both;
            box.WordWrap = false;
            box.Dock = DockStyle.Fill;
            box.Font = new System.Drawing.Font("Consolas", 9.5f);
            box.Text = LoadAboutText();

            Button close = new Button();
            close.Text = "Close";
            close.Dock = DockStyle.Bottom;
            close.Height = 36;
            close.Click += delegate { form.Close(); };

            form.Controls.Add(box);
            form.Controls.Add(close);
            form.ShowDialog();
        }
        catch (Exception ex)
        {
            Error("T-REx about failed", ex.Message);
        }
    }

    private static string LoadAboutText()
    {
        foreach (string path in CandidateAboutPaths())
        {
            try
            {
                if (!string.IsNullOrWhiteSpace(path) && File.Exists(path))
                    return NormalizeTextBoxNewlines(File.ReadAllText(path, Encoding.UTF8));
            }
            catch { }
        }

        return "T-REx\r\nTerminal-based R in Excel\r\n\r\nabout.txt was not found. Place about.txt in the T-REx project root to show the full About text.";
    }


    private static string NormalizeTextBoxNewlines(string text)
    {
        if (text == null) return "";
        return text.Replace("\r\n", "\n").Replace("\r", "\n").Replace("\n", "\r\n");
    }

    private static string[] CandidateAboutPaths()
    {
        string bridgeRoot = "";
        try { bridgeRoot = AsText(TRExFunctions.RBridgeRoot()); } catch { bridgeRoot = ""; }
        string baseDir = "";
        try { baseDir = AppDomain.CurrentDomain.BaseDirectory; } catch { baseDir = ""; }
        string currentDir = "";
        try { currentDir = Directory.GetCurrentDirectory(); } catch { currentDir = ""; }

        return new[]
        {
            Path.Combine(bridgeRoot ?? "", "about.txt"),
            Path.Combine(currentDir ?? "", "about.txt"),
            Path.Combine(baseDir ?? "", "about.txt"),
            Path.Combine(baseDir ?? "", "..", "..", "..", "about.txt"),
            Path.Combine(baseDir ?? "", "..", "..", "..", "..", "about.txt")
        };
    }

    private static string AsText(object value)
    {
        if (value == null)
            return "";

        object[,] table = value as object[,];
        if (table != null)
        {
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

        return Convert.ToString(value) ?? "";
    }

    private static void Info(string title, string message)
    {
        MessageBox.Show(message, title, MessageBoxButtons.OK, MessageBoxIcon.Information);
    }

    private static void Warning(string title, string message)
    {
        MessageBox.Show(message, title, MessageBoxButtons.OK, MessageBoxIcon.Warning);
    }

    private static void Error(string title, string message)
    {
        MessageBox.Show(message, title, MessageBoxButtons.OK, MessageBoxIcon.Error);
    }
}
