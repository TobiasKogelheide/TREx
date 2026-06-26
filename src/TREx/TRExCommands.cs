using ExcelDna.Integration;
using System;
using System.Globalization;
using System.Text;
using System.Windows.Forms;

public class TRExAddIn : IExcelAddIn
{
    public void AutoOpen()
    {
        TRExCommands.RegisterHotkeys();
        TRExCommands.TryRegisterMacroOptions();
    }

    public void AutoClose()
    {
        TRExCommands.UnregisterHotkeys();
    }
}

public static class TRExCommands
{
    internal static void RegisterHotkeys()
    {
        try
        {
            dynamic app = ExcelDnaUtil.Application;
            app.OnKey("^~", "TREx_RunSelection");
            app.OnKey("^+~", "TREx_RunSelectionInsertOutput");
            app.OnKey("^%r", "TREx_RefreshSelection");
            app.OnKey("^%c", "TREx_ToggleConsole");
            app.OnKey("^%e", "TREx_ToggleEnvironment");
        }
        catch { }
    }

    internal static void UnregisterHotkeys()
    {
        try
        {
            dynamic app = ExcelDnaUtil.Application;
            app.OnKey("^~");
            app.OnKey("^+~");
            app.OnKey("^%r");
            app.OnKey("^%c");
            app.OnKey("^%e");
        }
        catch { }
    }

    internal static void TryRegisterMacroOptions()
    {
        // Excel-DNA command macros are callable by name, but Excel often treats
        // XLL commands as private and does not list them in Alt+F8. These
        // MacroOptions calls improve discoverability where Excel allows it.
        // For guaranteed visible workbook macros, use Diagnostics -> Install Macros.
        try
        {
            dynamic app = ExcelDnaUtil.Application;
            TryMacroOption(app, "TREx_RunSelection", "T-REx: run selected R code");
            TryMacroOption(app, "TREx_RunSelectionInsertOutput", "T-REx: run selected R code and insert output");
            TryMacroOption(app, "TREx_RefreshSelection", "T-REx: recalculate selected T-REx formulas");
            TryMacroOption(app, "TREx_ToggleConsole", "T-REx: toggle console pane");
            TryMacroOption(app, "TREx_ToggleEnvironment", "T-REx: toggle environment pane");
            TryMacroOption(app, "TREx_StartBridge", "T-REx: start bridge");
            TryMacroOption(app, "TREx_StopBridge", "T-REx: stop bridge");
            TryMacroOption(app, "TREx_RebuildSession", "T-REx: rebuild R session");
            TryMacroOption(app, "TREx_RunButtonCode", "T-REx: run R code attached to worksheet button");
            TryMacroOption(app, "TREx_InsertRMacroButton", "T-REx: insert R macro button");
        }
        catch { }
    }

    private static void TryMacroOption(dynamic app, string macroName, string description)
    {
        try { app.MacroOptions(macroName, description, Type.Missing, Type.Missing, Type.Missing, Type.Missing, "T-REx"); }
        catch { }
    }

    [ExcelCommand(Name = "TREx_RunSelection", Description = "Run selected plain R cell or range.")]
    public static void RunSelection()
    {
        string code = GetSelectionPlainTextForRun();
        RunCodeToPanes(code, insertOutput: false);
    }

    [ExcelCommand(Name = "TREx_RunSelectionInsertOutput", Description = "Run selected plain R code and insert captured output next to the selection.")]
    public static void RunSelectionInsertOutput()
    {
        string code = GetSelectionPlainTextForRun();
        RunCodeToPanes(code, insertOutput: true);
    }

    [ExcelCommand(Name = "TREx_RefreshSelection", Description = "Refresh/recalculate the selected T-REx worksheet formula cell or range.")]
    public static void RefreshSelectionCommand()
    {
        object result = TRExFunctions.CalculateSelectedTRExFormulas(true);
        string text = AsText(result);
        if (text.StartsWith("#R_", StringComparison.OrdinalIgnoreCase))
            MessageBox.Show(text + "\r\n\r\n" + AsText(TRExFunctions.RLastError()), "TREx Refresh", MessageBoxButtons.OK, MessageBoxIcon.Error);
    }

    [ExcelCommand(Name = "TREx_RefreshRGetCells", Description = "Refresh R_GET cells in the active workbook.")]
    public static void RefreshRGetCells()
    {
        object result = TRExFunctions.RRefreshDependents("");
        string text = AsText(result);
        if (text.StartsWith("#R_", StringComparison.OrdinalIgnoreCase))
            MessageBox.Show(text + "\r\n\r\n" + AsText(TRExFunctions.RLastError()), "TREx Refresh R_GET", MessageBoxButtons.OK, MessageBoxIcon.Error);
    }

    [ExcelCommand(Name = "TREx_ToggleConsole", Description = "Toggle the TREx console pane.")]
    public static void ToggleConsole()
    {
        TRExTaskPanes.ToggleConsolePane();
    }

    [ExcelCommand(Name = "TREx_ToggleEnvironment", Description = "Toggle the TREx environment pane.")]
    public static void ToggleEnvironment()
    {
        TRExTaskPanes.ToggleEnvironmentPane();
    }

    [ExcelCommand(Name = "TREx_StartBridge", Description = "Start the managed T-REx R bridge.")]
    public static void StartBridgeCommand()
    {
        object result = TRExFunctions.RStartBridge();
        string text = AsText(result);
        if (text.StartsWith("#R_", StringComparison.OrdinalIgnoreCase))
            MessageBox.Show(text + "\r\n\r\n" + AsText(TRExFunctions.RLastError()), "TREx Start Bridge", MessageBoxButtons.OK, MessageBoxIcon.Error);
    }

    [ExcelCommand(Name = "TREx_StopBridge", Description = "Stop the T-REx R bridge.")]
    public static void StopBridgeCommand()
    {
        object result = TRExFunctions.RStopBridge();
        string text = AsText(result);
        if (text.StartsWith("#R_", StringComparison.OrdinalIgnoreCase))
            MessageBox.Show(text + "\r\n\r\n" + AsText(TRExFunctions.RLastError()), "TREx Stop Bridge", MessageBoxButtons.OK, MessageBoxIcon.Error);
    }

    [ExcelCommand(Name = "TREx_RebuildSession", Description = "Rebuild the R session from TREx workbook formulas.")]
    public static void RebuildSessionCommand()
    {
        object result = TRExFunctions.RebuildRSession();
        string text = AsText(result);
        if (text.StartsWith("#R_", StringComparison.OrdinalIgnoreCase))
            MessageBox.Show(text + "\r\n\r\n" + AsText(TRExFunctions.RLastError()) + "\r\n\r\n" + AsText(TRExFunctions.RLastRError()), "TREx Rebuild Session", MessageBoxButtons.OK, MessageBoxIcon.Error);
        else
            MessageBox.Show(text, "TREx Rebuild Session", MessageBoxButtons.OK, MessageBoxIcon.Information);
    }

    [ExcelCommand(Name = "TREx_StartSimulations", Description = "Run the workbook simulation script configured in T-REx settings.")]
    public static void StartSimulationsCommand()
    {
        object result = TRExFunctions.RStartSimulations();
        string text = AsText(result);
        if (text.StartsWith("#R_", StringComparison.OrdinalIgnoreCase))
            MessageBox.Show(text + "\r\n\r\n" + AsText(TRExFunctions.RLastError()) + "\r\n\r\n" + AsText(TRExFunctions.RLastRError()), "TREx Start Simulations", MessageBoxButtons.OK, MessageBoxIcon.Error);
        else
            MessageBox.Show(text, "TREx Start Simulations", MessageBoxButtons.OK, MessageBoxIcon.Information);
    }


    [ExcelCommand(Name = "TREx_InstallMacros", Description = "Install visible VBA wrapper macros in the active workbook.")]
    public static void InstallMacrosCommand()
    {
        InstallVisibleWorkbookMacros(showSuccess: true);
    }

    [ExcelCommand(Name = "TREx_InsertRMacroButton", Description = "Insert a worksheet Form Control button configured to run R code or source R scripts through T-REx.")]
    public static void InsertRMacroButtonCommand()
    {
        ShowInsertRMacroDialog();
    }

    internal static void ShowInsertRMacroDialog()
    {
        using (Form form = new Form())
        {
            form.Text = "Insert R Macro";
            form.StartPosition = FormStartPosition.CenterScreen;
            form.Width = 560;
            form.Height = 430;
            form.MinimizeBox = false;
            form.MaximizeBox = false;
            form.FormBorderStyle = FormBorderStyle.FixedDialog;
            form.ShowInTaskbar = false;

            Label captionLabel = new Label();
            captionLabel.Text = "Button text:";
            captionLabel.Left = 12;
            captionLabel.Top = 16;
            captionLabel.Width = 100;

            TextBox captionBox = new TextBox();
            captionBox.Left = 120;
            captionBox.Top = 12;
            captionBox.Width = 400;
            captionBox.Text = "Run R code";

            Label codeLabel = new Label();
            codeLabel.Text = "R code or script command(s):";
            codeLabel.Left = 12;
            codeLabel.Top = 50;
            codeLabel.Width = 250;

            TextBox codeBox = new TextBox();
            codeBox.Left = 12;
            codeBox.Top = 74;
            codeBox.Width = 508;
            codeBox.Height = 230;
            codeBox.Multiline = true;
            codeBox.AcceptsReturn = true;
            codeBox.AcceptsTab = true;
            codeBox.ScrollBars = ScrollBars.Both;
            codeBox.WordWrap = false;
            codeBox.Text = "script: scripts\\simulate_2.R";

            Label hintLabel = new Label();
            hintLabel.Left = 12;
            hintLabel.Top = 312;
            hintLabel.Width = 508;
            hintLabel.Height = 42;
            hintLabel.Text = "Examples: plain R code, one script line, or multiple lines such as script: scripts\\01_import.R followed by script: scripts\\02_model.R.";

            Button okButton = new Button();
            okButton.Text = "OK";
            okButton.Left = 348;
            okButton.Top = 358;
            okButton.Width = 80;
            okButton.DialogResult = DialogResult.OK;

            Button cancelButton = new Button();
            cancelButton.Text = "Cancel";
            cancelButton.Left = 440;
            cancelButton.Top = 358;
            cancelButton.Width = 80;
            cancelButton.DialogResult = DialogResult.Cancel;

            form.Controls.Add(captionLabel);
            form.Controls.Add(captionBox);
            form.Controls.Add(codeLabel);
            form.Controls.Add(codeBox);
            form.Controls.Add(hintLabel);
            form.Controls.Add(okButton);
            form.Controls.Add(cancelButton);
            form.AcceptButton = okButton;
            form.CancelButton = cancelButton;

            if (form.ShowDialog() != DialogResult.OK) return;

            string caption = captionBox.Text.Trim();
            string code = NormalizeNewlines(codeBox.Text).Trim();
            if (string.IsNullOrWhiteSpace(caption)) caption = "Run R code";
            if (string.IsNullOrWhiteSpace(code))
            {
                MessageBox.Show("Enter R code or at least one script: command.", "Insert R Macro", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            InsertRMacroWorksheetButton(caption, code);
        }
    }

    private static void InsertRMacroWorksheetButton(string caption, string codeOrDirective)
    {
        try
        {
            dynamic app = ExcelDnaUtil.Application;
            dynamic sheet = app.ActiveSheet;
            dynamic selection = app.Selection;
            if (sheet == null || selection == null)
            {
                MessageBox.Show("No active worksheet selection was found.", "Insert R Macro", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            double left = 0.0;
            double top = 0.0;
            try { left = Convert.ToDouble(selection.Left, CultureInfo.InvariantCulture); } catch { left = 20.0; }
            try { top = Convert.ToDouble(selection.Top, CultureInfo.InvariantCulture); } catch { top = 20.0; }

            string shapeName = GetUniqueWorksheetShapeName(sheet, "TREx_R_Macro");
            double width = Math.Max(120.0, Math.Min(260.0, 7.5 * Math.Max(12, caption.Length)));
            double height = 32.0;

            dynamic button = sheet.Buttons().Add(left, top, width, height);
            try { button.Name = shapeName; } catch { }
            try { button.Caption = caption; } catch { }
            try { button.Text = caption; } catch { }
            try { button.OnAction = "TREx_Button_RunCode"; } catch { }

            try
            {
                dynamic shape = sheet.Shapes.Item(shapeName);
                shape.AlternativeText = codeOrDirective.Replace("\n", "\r\n");
                try { shape.Title = "T-REx R macro"; } catch { }
                try { shape.TextFrame2.TextRange.Text = caption; } catch { }
            }
            catch
            {
                // Some Excel versions expose Form Control buttons through Buttons()
                // but not immediately through Shapes by the assigned name. The button
                // still works with <ButtonName>_RCode named ranges, so create one as a fallback.
                CreateOrReplaceButtonCodeName(app, shapeName, codeOrDirective);
            }

            MessageBox.Show(
                "Inserted R macro button.\r\n\r\n" +
                "Assigned macro: TREx_Button_RunCode\r\n" +
                "Button name: " + shapeName,
                "Insert R Macro",
                MessageBoxButtons.OK,
                MessageBoxIcon.Information);
        }
        catch (Exception ex)
        {
            MessageBox.Show(ex.Message, "Insert R Macro", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }

    private static string GetUniqueWorksheetShapeName(dynamic sheet, string baseName)
    {
        for (int i = 1; i < 10000; i++)
        {
            string candidate = baseName + "_" + i.ToString(CultureInfo.InvariantCulture);
            bool exists = false;
            try
            {
                dynamic ignored = sheet.Shapes.Item(candidate);
                exists = true;
            }
            catch { exists = false; }
            if (!exists) return candidate;
        }
        return baseName + "_" + DateTime.Now.Ticks.ToString(CultureInfo.InvariantCulture);
    }

    private static void CreateOrReplaceButtonCodeName(dynamic app, string shapeName, string codeOrDirective)
    {
        try
        {
            dynamic workbook = app.ActiveWorkbook;
            dynamic sheet = app.ActiveSheet;
            string name = MakeExcelNameSafe(shapeName) + "_RCode";
            dynamic hiddenCell = sheet.Range("XFD1048576");
            hiddenCell.Value2 = codeOrDirective.Replace("\n", "\r\n");
            try { workbook.Names.Item(name).Delete(); } catch { }
            workbook.Names.Add(name, hiddenCell);
        }
        catch { }
    }

    [ExcelCommand(Name = "TREx_RunButtonCodeForCaller", Description = "Run R code or source a script configured on a worksheet button, using an explicit button caller name.")]
    public static void RunButtonCodeForCallerCommand(string callerName)
    {
        RunButtonCodeCore(callerName);
    }

    [ExcelCommand(Name = "TREx_RunButtonCode", Description = "Run R code or source a script configured on a worksheet button.")]
    public static void RunButtonCodeCommand()
    {
        RunButtonCodeCore(null);
    }

    internal static void RunButtonCodeCore(string explicitCallerName)
    {
        string codeOrDirective = GetButtonCodeOrDirective(explicitCallerName);
        if (string.IsNullOrWhiteSpace(codeOrDirective))
        {
            MessageBox.Show(
                "No R code or script binding was found for this worksheet button.\r\n\r\n" +
                "Supported bindings:\r\n" +
                "1. Shape Alternative Text contains R code.\r\n" +
                "2. Shape Alternative Text starts with script: scripts\\simulate.R.\r\n" +
                "3. Workbook name <ButtonName>_RCode points to a cell/range with R code.\r\n" +
                "4. Workbook name TREx_ButtonCode points to a cell/range with R code.",
                "TREx worksheet button",
                MessageBoxButtons.OK,
                MessageBoxIcon.Information);
            return;
        }

        string text = codeOrDirective.Trim();
        string resultText = ExecuteButtonBindingText(text);
        if (resultText.StartsWith("#R_", StringComparison.OrdinalIgnoreCase))
        {
            MessageBox.Show(
                resultText + "\r\n\r\n" + AsText(TRExFunctions.RLastError()) + "\r\n\r\n" + AsText(TRExFunctions.RLastRError()),
                "TREx worksheet button",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error);
        }
    }

    private static string ExecuteButtonBindingText(string text)
    {
        if (string.IsNullOrWhiteSpace(text)) return "OK";

        string normalized = NormalizeNewlines(text);
        string[] lines = normalized.Split(new[] { '\n' }, StringSplitOptions.None);
        StringBuilder codeBlock = new StringBuilder();
        string lastResult = "OK";

        Action flushCode = () =>
        {
            string code = codeBlock.ToString().Trim();
            codeBlock.Length = 0;
            if (string.IsNullOrWhiteSpace(code)) return;

            object result = TRExFunctions.RRunCodeWithExcelCallbacks(
                code,
                code,
                "TREx_Button_RunCode");
            lastResult = AsText(result);
        };

        foreach (string rawLine in lines)
        {
            if (lastResult.StartsWith("#R_", StringComparison.OrdinalIgnoreCase)) break;
            string line = (rawLine ?? "").Trim();
            if (IsScriptDirective(line))
            {
                flushCode();
                if (lastResult.StartsWith("#R_", StringComparison.OrdinalIgnoreCase)) break;

                string scriptPath = GetDirectiveArgument(line);
                if (string.IsNullOrWhiteSpace(scriptPath))
                {
                    TRExFunctions.SetLastDotNetErrorForCommands("Empty script directive in worksheet button Alternative Text.");
                    return "#R_BAD_ARGUMENTS";
                }

                object result = TRExFunctions.RSourceWithExcelCallbacks(scriptPath);
                lastResult = AsText(result);
            }
            else
            {
                codeBlock.AppendLine(rawLine ?? "");
            }
        }

        if (!lastResult.StartsWith("#R_", StringComparison.OrdinalIgnoreCase))
            flushCode();

        TRExTaskPanes.RefreshSidePane();
        return string.IsNullOrWhiteSpace(lastResult) ? "OK" : lastResult;
    }

    private static bool IsScriptDirective(string line)
    {
        if (string.IsNullOrWhiteSpace(line)) return false;
        return line.StartsWith("script:", StringComparison.OrdinalIgnoreCase) ||
               line.StartsWith("source:", StringComparison.OrdinalIgnoreCase);
    }

    private static string GetDirectiveArgument(string line)
    {
        if (string.IsNullOrWhiteSpace(line)) return "";
        int colon = line.IndexOf(':');
        if (colon < 0 || colon >= line.Length - 1) return "";
        return line.Substring(colon + 1).Trim().Trim('\"').Trim('\'');
    }

    internal static void InstallVisibleWorkbookMacros(bool showSuccess)
    {
        try
        {
            dynamic app = ExcelDnaUtil.Application;
            dynamic workbook = app.ActiveWorkbook;
            if (workbook == null)
            {
                MessageBox.Show("No active workbook was found.", "TREx Install Macros", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            dynamic vbProject = workbook.VBProject;
            dynamic components = vbProject.VBComponents;

            for (int i = Convert.ToInt32(components.Count, CultureInfo.InvariantCulture); i >= 1; i--)
            {
                dynamic component = components.Item(i);
                string name = "";
                try { name = Convert.ToString(component.Name, CultureInfo.InvariantCulture) ?? ""; } catch { }
                if (string.Equals(name, "TREx_Macros", StringComparison.OrdinalIgnoreCase))
                    components.Remove(component);
            }

            dynamic module = components.Add(1); // vbext_ct_StdModule
            module.Name = "TREx_Macros";
            module.CodeModule.AddFromString(GetVisibleVbaMacroWrapperCode());

            if (showSuccess)
            {
                MessageBox.Show(
                    "Visible TREx VBA wrapper macros were installed in the active workbook.\r\n\r\n" +
                    "They should now appear in Alt+F8 / Assign Macro, for example:\r\n" +
                    "  TREx_Button_RunCode\r\n" +
                    "  TREx_Insert_R_Macro_Button\r\n" +
                    "  TREx_Run_Selected\r\n" +
                    "  TREx_Start_Bridge\r\n\r\n" +
                    "Save the workbook as .xlsm if you want to keep these wrapper macros.",
                    "TREx Install Macros",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information);
            }
        }
        catch (Exception ex)
        {
            MessageBox.Show(
                "TREx could not install visible workbook macros.\r\n\r\n" +
                "Excel-DNA/XLL macros are private to Excel and do not normally appear in Alt+F8. " +
                "This installer creates visible VBA wrapper macros in the active workbook.\r\n\r\n" +
                "To allow this, enable Trust Center -> Macro Settings -> Trust access to the VBA project object model, " +
                "then run Diagnostics -> Install Macros again.\r\n\r\n" +
                ex.Message,
                "TREx Install Macros",
                MessageBoxButtons.OK,
                MessageBoxIcon.Warning);
        }
    }

    private static string GetVisibleVbaMacroWrapperCode()
    {
        return
            "Option Explicit\r\n\r\n" +
            "Public Sub TREx_Button_RunCode()\r\n" +
            "    Application.Run \"TREx_RunButtonCodeForCaller\", CStr(Application.Caller)\r\n" +
            "End Sub\r\n\r\n" +
            "Public Sub TREx_Insert_R_Macro_Button()\r\n" +
            "    Application.Run \"TREx_InsertRMacroButton\"\r\n" +
            "End Sub\r\n\r\n" +
            "Public Sub TREx_Run_Selected()\r\n" +
            "    Application.Run \"TREx_RunSelection\"\r\n" +
            "End Sub\r\n\r\n" +
            "Public Sub TREx_Run_Selected_And_Insert_Output()\r\n" +
            "    Application.Run \"TREx_RunSelectionInsertOutput\"\r\n" +
            "End Sub\r\n\r\n" +
            "Public Sub TREx_Toggle_Console()\r\n" +
            "    Application.Run \"TREx_ToggleConsole\"\r\n" +
            "End Sub\r\n\r\n" +
            "Public Sub TREx_Toggle_Environment()\r\n" +
            "    Application.Run \"TREx_ToggleEnvironment\"\r\n" +
            "End Sub\r\n\r\n" +
            "Public Sub TREx_Start_Bridge()\r\n" +
            "    Application.Run \"TREx_StartBridge\"\r\n" +
            "End Sub\r\n\r\n" +
            "Public Sub TREx_Stop_Bridge()\r\n" +
            "    Application.Run \"TREx_StopBridge\"\r\n" +
            "End Sub\r\n\r\n" +
            "Public Sub TREx_Rebuild_Session()\r\n" +
            "    Application.Run \"TREx_RebuildSession\"\r\n" +
            "End Sub\r\n\r\n" +
            "Public Sub TREx_Start_Simulations()\r\n" +
            "    Application.Run \"TREx_StartSimulations\"\r\n" +
            "End Sub\r\n\r\n" +
            "Public Sub TREx_Refresh_Selection()\r\n" +
            "    Application.Run \"TREx_RefreshSelection\"\r\n" +
            "End Sub\r\n";
    }

    internal static void RunCodeToPanes(string code, bool insertOutput)
    {
        if (string.IsNullOrWhiteSpace(code))
        {
            MessageBox.Show("No R code found in the selected cell/range.", "T-REx", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }

        // Shortcut/ribbon execution is interactive. It must not trigger the
        // automatic workbook-wide dependency scan, because in some Excel states
        // that can re-enter formula calculation and repeatedly execute worksheet
        // R code. Users can still refresh R_GET cells explicitly with Ctrl+Alt+R
        // or the Refresh R_GET button.
        using (TRExFunctions.SuppressAutomaticDependentRefresh())
        {
            string topic = TryParseHelpTopic(code);
            if (!string.IsNullOrWhiteSpace(topic))
            {
                string helpText = TRExFunctions.RHelpText(topic);
                TRExTaskPanes.ShowHelpPane(topic, helpText);
                if (insertOutput) InsertTextOutput(helpText);
                return;
            }

            if (LooksLikePlotCode(code))
            {
                object plotPath = TRExFunctions.RPlotFile(code);
                string path = AsText(plotPath);
                if (path.StartsWith("#R_", StringComparison.OrdinalIgnoreCase))
                {
                    MessageBox.Show(path + "\r\n\r\n" + AsText(TRExFunctions.RLastRError()) + "\r\n\r\n" + AsText(TRExFunctions.RLastError()), "TREx Plot", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return;
                }
                TRExTaskPanes.ShowPlotsPane(path);
                if (insertOutput) InsertTextOutput(path);
                return;
            }

            string output = TRExFunctions.RConsoleRunText(code);
            if (insertOutput) InsertTextOutput(output);
            if (output != null && output.StartsWith("#R_", StringComparison.OrdinalIgnoreCase))
                MessageBox.Show(output + "\r\n\r\n" + AsText(TRExFunctions.RLastError()) + "\r\n\r\n" + AsText(TRExFunctions.RLastRError()), "TREx Run", MessageBoxButtons.OK, MessageBoxIcon.Error);

            TRExTaskPanes.RefreshSidePane();
        }
    }

    private static void InsertTextOutput(string text)
    {
        try
        {
            dynamic app = ExcelDnaUtil.Application;
            dynamic selection = app.Selection;
            int offsetColumns = 1;
            try { offsetColumns = Convert.ToInt32(selection.Columns.Count, CultureInfo.InvariantCulture); } catch { offsetColumns = 1; }
            dynamic target = selection.Cells[1, 1].Offset[0, offsetColumns];
            string[] lines = NormalizeNewlines(text).Split(new[] { '\n' }, StringSplitOptions.None);
            int rows = Math.Max(lines.Length, 1);
            object[,] values = new object[rows, 1];
            for (int i = 0; i < rows; i++) values[i, 0] = i < lines.Length ? lines[i].TrimEnd('\r') : "";
            target.Resize[rows, 1].Value2 = values;
        }
        catch (Exception ex)
        {
            MessageBox.Show(ex.Message, "TREx Insert Output", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }

    private static bool SelectionContainsTRExFormula()
    {
        try
        {
            dynamic app = ExcelDnaUtil.Application;
            dynamic selection = app.Selection;
            dynamic cells = selection.Cells;
            int total = 0;
            try { total = Convert.ToInt32(cells.Count, CultureInfo.InvariantCulture); } catch { total = 1; }
            if (total <= 0) total = 1;
            for (int i = 1; i <= total; i++)
            {
                dynamic cell = null;
                try { cell = cells[i]; } catch { cell = selection; }
                bool hasFormula = false;
                try { hasFormula = Convert.ToBoolean(cell.HasFormula, CultureInfo.InvariantCulture); } catch { hasFormula = false; }
                if (!hasFormula) continue;
                string formula = "";
                try { formula = Convert.ToString(cell.Formula2, CultureInfo.InvariantCulture) ?? ""; } catch { }
                if (string.IsNullOrWhiteSpace(formula))
                {
                    try { formula = Convert.ToString(cell.Formula, CultureInfo.InvariantCulture) ?? ""; } catch { }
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
        return f.Contains("R_RUN(") || f.Contains("R_RUN_NOW(") || f.Contains("R_GET(") || f.Contains("R_EVAL(") || f.Contains("R_CALL(") || f.Contains("R_PLOT_FILE(") || f.Contains("R_CONSOLE_RUN(");
    }

    private static string GetSelectionPlainTextForRun()
    {
        try
        {
            dynamic app = ExcelDnaUtil.Application;
            dynamic selection = app.Selection;
            bool hasFormula = false;
            try { hasFormula = Convert.ToBoolean(selection.HasFormula, CultureInfo.InvariantCulture); } catch { hasFormula = false; }
            if (hasFormula)
            {
                string formula = "";
                try { formula = Convert.ToString(selection.Formula2, CultureInfo.InvariantCulture) ?? ""; } catch { }
                if (string.IsNullOrWhiteSpace(formula))
                {
                    try { formula = Convert.ToString(selection.Formula, CultureInfo.InvariantCulture) ?? ""; } catch { }
                }
                if (!string.IsNullOrWhiteSpace(formula) && formula.TrimStart().StartsWith("=", StringComparison.Ordinal))
                {
                    MessageBox.Show(
                        "The selected cell contains an Excel formula, not plain R code.\r\n\r\n" +
                        "Run Cell now only executes plain R code from the worksheet. To recalculate a T-REx formula such as =R_GET(...) or =R_RUN(...), use normal Excel recalculation, for example F2 then Enter or Ctrl+Alt+F9.",
                        "TREx Run Cell",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Information);
                    return "";
                }
            }
        }
        catch { }
        return GetSelectionText();
    }

    private static string GetButtonCodeOrDirective(string explicitCallerName)
    {
        try
        {
            dynamic app = ExcelDnaUtil.Application;
            string caller = explicitCallerName ?? "";
            if (string.IsNullOrWhiteSpace(caller))
            {
                try { caller = Convert.ToString(app.Caller, CultureInfo.InvariantCulture) ?? ""; } catch { caller = ""; }
            }

            if (!string.IsNullOrWhiteSpace(caller))
            {
                string fromShape = TryGetShapeAlternativeText(app, caller);
                if (!string.IsNullOrWhiteSpace(fromShape)) return fromShape;

                string safeName = MakeExcelNameSafe(caller);
                string fromNamedRange = TryReadWorkbookNameText(app, safeName + "_RCode");
                if (!string.IsNullOrWhiteSpace(fromNamedRange)) return fromNamedRange;
            }

            string fallback = TryReadWorkbookNameText(app, "TREx_ButtonCode");
            if (!string.IsNullOrWhiteSpace(fallback)) return fallback;

            return "";
        }
        catch
        {
            return "";
        }
    }

    private static string TryGetShapeAlternativeText(dynamic app, string shapeName)
    {
        try
        {
            dynamic sheet = app.ActiveSheet;
            dynamic shape = sheet.Shapes.Item(shapeName);
            string alt = "";
            try { alt = Convert.ToString(shape.AlternativeText, CultureInfo.InvariantCulture) ?? ""; } catch { }
            if (string.IsNullOrWhiteSpace(alt))
            {
                try { alt = Convert.ToString(shape.TextFrame2.TextRange.Text, CultureInfo.InvariantCulture) ?? ""; } catch { }
            }
            return alt;
        }
        catch
        {
            return "";
        }
    }

    private static string TryReadWorkbookNameText(dynamic app, string name)
    {
        try
        {
            dynamic workbook = app.ActiveWorkbook;
            dynamic named = workbook.Names.Item(name);
            dynamic range = named.RefersToRange;
            object value = range.Value2;
            return ValueToText(value, skipBlankRows: true);
        }
        catch
        {
            return "";
        }
    }

    private static string MakeExcelNameSafe(string text)
    {
        StringBuilder sb = new StringBuilder();
        foreach (char ch in text ?? "")
        {
            if (char.IsLetterOrDigit(ch) || ch == '_') sb.Append(ch);
            else sb.Append('_');
        }
        string name = sb.ToString().Trim('_');
        return string.IsNullOrWhiteSpace(name) ? "Button" : name;
    }

    internal static string GetSelectionText()
    {
        try
        {
            dynamic app = ExcelDnaUtil.Application;
            object value = app.Selection.Value2;
            return ValueToText(value, skipBlankRows: true);
        }
        catch
        {
            return "";
        }
    }

    private static string ValueToText(object value, bool skipBlankRows)
    {
        if (value == null) return "";
        Array arr = value as Array;
        if (arr == null) return Convert.ToString(value, CultureInfo.InvariantCulture) ?? "";
        if (arr.Rank != 2) return Convert.ToString(value, CultureInfo.InvariantCulture) ?? "";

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
                string cellText = cellValue == null ? "" : Convert.ToString(cellValue, CultureInfo.InvariantCulture) ?? "";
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

    private static string TryParseHelpTopic(string code)
    {
        string text = (code ?? "").Trim();
        if (text.StartsWith("?")) return CleanTopic(text.TrimStart('?').TrimEnd('?'));
        if (text.StartsWith("help(", StringComparison.OrdinalIgnoreCase) && text.EndsWith(")"))
            return CleanTopic(text.Substring(5, text.Length - 6));
        return "";
    }

    private static string CleanTopic(string topic)
    {
        topic = (topic ?? "").Trim();
        if ((topic.StartsWith("\"") && topic.EndsWith("\"")) || (topic.StartsWith("'") && topic.EndsWith("'")))
            topic = topic.Substring(1, topic.Length - 2);
        return topic.Trim().Trim('?');
    }

    private static bool LooksLikePlotCode(string code)
    {
        string text = (code ?? "").ToLowerInvariant();
        return text.Contains("plot(") || text.Contains("ggplot(") || text.Contains("hist(") || text.Contains("boxplot(") || text.Contains("barplot(") || text.Contains("pairs(");
    }

    private static string NormalizeNewlines(string text)
    {
        if (text == null) return "";
        return text.Replace("\r\n", "\n").Replace("\r", "\n");
    }

    private static string AsText(object value)
    {
        if (value == null) return "";
        object[,] table = value as object[,];
        if (table == null) return Convert.ToString(value, CultureInfo.InvariantCulture) ?? "";
        StringBuilder sb = new StringBuilder();
        int rows = table.GetLength(0);
        int cols = table.GetLength(1);
        for (int r = 0; r < rows; r++)
        {
            for (int c = 0; c < cols; c++)
            {
                if (c > 0) sb.Append('\t');
                sb.Append(Convert.ToString(table[r, c], CultureInfo.InvariantCulture) ?? "");
            }
            if (r < rows - 1) sb.AppendLine();
        }
        return sb.ToString();
    }
}
