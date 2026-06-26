using ExcelDna.Integration;
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Net;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Web.Script.Serialization;

public static class TRExFunctions
{
    private static readonly object RLock = new object();

    private static string LastDotNetError = "";
    private static string LastRError = "";
    private static string CalculationMode = "automatic";

    private const string BaseUrl = "http://127.0.0.1:8765/";
    private const int TimeoutMilliseconds = 30 * 60 * 1000;
    private const string MarkerPrefix = "__TREX_JSON__";

    private const string NameWorkbookId = "TREx_WorkbookId";
    private const string NameProjectDir = "TREx_ProjectDir";
    private const string NameCalculationMode = "TREx_CalculationMode";
    private const string NameRExePath = "TREx_RExePath";
    private const string NameBridgeRoot = "TREx_BridgeRoot";
    private const string NameTrustStatus = "TREx_TrustStatus";
    private const string NameTrustWorkbookId = "TREx_TrustWorkbookId";
    private const string NameTrustPath = "TREx_TrustPath";
    private const string NameTrustDateUtc = "TREx_TrustDateUtc";
    private const string NameExecutionPolicy = "TREx_ExecutionPolicy";
    private const string NameSimulationScript = "TREx_SimulationScript";
    private const string NameRRunCacheMode = "TREx_RRunCache";
    private const int BridgePort = 8765;

    private static Process ManagedRProcess = null;
    private static string LastBridgeStartCommand = "";

    // When the user explicitly stops the bridge, avoid background panes/formulas
    // repeatedly polling 127.0.0.1 and slowing Excel down after every click.
    private static volatile bool BridgeOfflineMode = false;
    private const int QuickRequestTimeoutMilliseconds = 750;

    internal static bool IsBridgeOfflineMode()
    {
        return BridgeOfflineMode;
    }

    private static void MarkBridgeOffline()
    {
        BridgeOfflineMode = true;
        try { TRExTaskPanes.NotifyBridgeConnectionState(false); } catch { }
    }

    private static void MarkBridgeOnline()
    {
        BridgeOfflineMode = false;
        try { TRExTaskPanes.NotifyBridgeConnectionState(true); } catch { }
    }

    private static readonly JavaScriptSerializer Json = new JavaScriptSerializer { MaxJsonLength = int.MaxValue };

    internal static void SetLastDotNetErrorForCommands(string message)
    {
        LastDotNetError = message ?? "";
    }

    private class RGetCellRegistration
    {
        public string WorkbookName;
        public string WorksheetName;
        public string Address;
        public string FormulaExpression;
        public HashSet<string> ReadObjects;
        public DateTime LastRegisteredUtc;
    }

    private class RRunCacheEntry
    {
        public string InputFingerprint;
        public object Result;
        public DateTime LastRunUtc;
    }

    private static readonly object RRunCacheLock = new object();
    private static readonly Dictionary<string, RRunCacheEntry> RRunCacheByCell = new Dictionary<string, RRunCacheEntry>(StringComparer.OrdinalIgnoreCase);
    private static readonly HashSet<string> ForceRRunOnceKeys = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

    private static readonly object DependencyMapLock = new object();
    private static readonly Dictionary<string, RGetCellRegistration> RGetCellsByKey = new Dictionary<string, RGetCellRegistration>(StringComparer.OrdinalIgnoreCase);
    private static readonly Dictionary<string, HashSet<string>> RGetCellKeysByObject = new Dictionary<string, HashSet<string>>(StringComparer.OrdinalIgnoreCase);
    private static int DependentRefreshCounter = 0;
    private static string LastDependentRefreshSummary = "";
    private static int AutomaticDependentRefreshSuppressionDepth = 0;
    private static bool DependentRefreshInProgress = false;
    // Safety default: automatic recalculation of worksheet R_GET cells is OFF.
    // TREx still records dependency metadata, but dependent cells are refreshed
    // only by explicit user actions (Ctrl+Alt+R, Refresh R_GET, or R_REFRESH_DEPENDENTS).
    // This prevents startup/recalculation loops when workbooks contain executable R_RUN formulas.
    private static bool AutomaticDependentRefreshEnabled = false;

    internal static IDisposable SuppressAutomaticDependentRefresh()
    {
        return new AutomaticDependentRefreshScope();
    }

    private sealed class AutomaticDependentRefreshScope : IDisposable
    {
        private bool _disposed;

        public AutomaticDependentRefreshScope()
        {
            Interlocked.Increment(ref AutomaticDependentRefreshSuppressionDepth);
        }

        public void Dispose()
        {
            if (_disposed) return;
            _disposed = true;
            Interlocked.Decrement(ref AutomaticDependentRefreshSuppressionDepth);
        }
    }

    [ExcelFunction(
        Name = "R_PING",
        Description = "Return a scalar diagnostic value without contacting R.",
        IsVolatile = false,
        IsThreadSafe = false)]
    public static object RPing()
    {
        return "T-REx add-in loaded";
    }

    [ExcelFunction(
        Name = "R_ARRAY_TEST",
        Description = "Return a small 2x2 array to test whether this Excel instance spills Excel-DNA array results.",
        IsVolatile = false,
        IsThreadSafe = false)]
    public static object RArrayTest()
    {
        return new object[,]
        {
            { "a", "b" },
            { "c", "d" }
        };
    }

    [ExcelFunction(
        Name = "R_LAST_ERROR",
        Description = "Return the last .NET-side error captured by the T-REx add-in.",
        IsVolatile = true,
        IsThreadSafe = false)]
    public static object RLastError()
    {
        return string.IsNullOrWhiteSpace(LastDotNetError) ? "" : LastDotNetError;
    }

    [ExcelFunction(
        Name = "R_LAST_R_ERROR",
        Description = "Return the last R-side error captured by the local R bridge.",
        IsVolatile = true,
        IsThreadSafe = false)]
    public static object RLastRError()
    {
        try
        {
            lock (RLock)
            {
                Dictionary<string, object> root = GetJson("last_r_error");
                if (!IsOk(root))
                    return string.IsNullOrWhiteSpace(LastRError) ? "" : LastRError;

                LastRError = GetString(root, "last_r_error");
                LastDotNetError = "";
                return LastRError;
            }
        }
        catch (WebException ex)
        {
            LastDotNetError = WebExceptionToMessage(ex);
            return string.IsNullOrWhiteSpace(LastRError) ? "#R_NOT_CONNECTED" : LastRError;
        }
        catch (Exception ex)
        {
            LastDotNetError = ExceptionToMessage(ex);
            return string.IsNullOrWhiteSpace(LastRError) ? "#R_ERROR" : LastRError;
        }
    }

    [ExcelFunction(
        Name = "R_VERSION",
        Description = "Return the R version string reported by the local R bridge.",
        IsVolatile = true,
        IsThreadSafe = false)]
    public static object RVersion()
    {
        try
        {
            lock (RLock)
            {
                Dictionary<string, object> root = GetJson("status");
                if (!IsOk(root))
                    return "#R_BAD_RESPONSE";

                LastDotNetError = "";
                return GetString(root, "r_version");
            }
        }
        catch (WebException ex)
        {
            LastDotNetError = WebExceptionToMessage(ex);
            return "#R_NOT_CONNECTED";
        }
        catch (Exception ex)
        {
            LastDotNetError = ExceptionToMessage(ex);
            return "#R_ERROR";
        }
    }


    [ExcelFunction(
        Name = "R_HOME",
        Description = "Return R_HOME reported by the local R bridge.",
        IsVolatile = true,
        IsThreadSafe = false)]
    public static object RHome()
    {
        try
        {
            lock (RLock)
            {
                Dictionary<string, object> root = GetJson("status");
                if (!IsOk(root))
                    return "#R_BAD_RESPONSE";

                LastDotNetError = "";
                return GetString(root, "r_home");
            }
        }
        catch (WebException ex)
        {
            LastDotNetError = WebExceptionToMessage(ex);
            return "#R_NOT_CONNECTED";
        }
        catch (Exception ex)
        {
            LastDotNetError = ExceptionToMessage(ex);
            return "#R_ERROR";
        }
    }

    [ExcelFunction(
        Name = "R_EXE_PATH",
        Description = "Return the configured R.exe/Rterm.exe path for managed bridge startup. If missing, try to auto-detect it.",
        IsVolatile = false,
        IsThreadSafe = false)]
    public static object RExePath()
    {
        try
        {
            string path = EnsureRExePathSetting(allowAutodetect: true, saveIfDetected: true);
            LastDotNetError = "";
            return path;
        }
        catch (Exception ex)
        {
            LastDotNetError = ExceptionToMessage(ex);
            return "#R_EXE_NOT_SET";
        }
    }

    [ExcelFunction(
        Name = "R_SET_R_EXE_PATH",
        Description = "Set the workbook-specific R.exe/Rterm.exe path used for managed bridge startup.",
        IsVolatile = false,
        IsThreadSafe = false)]
    public static object RSetRExePath(string rExePath)
    {
        if (string.IsNullOrWhiteSpace(rExePath))
            return "#R_BAD_ARGUMENTS";

        try
        {
            string fullPath = Path.GetFullPath(Environment.ExpandEnvironmentVariables(rExePath.Trim()));
            if (!File.Exists(fullPath))
            {
                LastDotNetError = "R executable not found: " + fullPath;
                return "#R_EXE_NOT_FOUND";
            }

            string file = Path.GetFileName(fullPath).ToLowerInvariant();
            if (file != "r.exe" && file != "rterm.exe")
            {
                LastDotNetError = "Expected R.exe or Rterm.exe, got: " + fullPath;
                return "#R_BAD_ARGUMENTS";
            }

            SetWorkbookNameValue(NameRExePath, fullPath);
            LastDotNetError = "";
            return fullPath;
        }
        catch (Exception ex)
        {
            LastDotNetError = ExceptionToMessage(ex);
            return "#R_ERROR";
        }
    }

    [ExcelFunction(
        Name = "R_DETECT_R_EXE",
        Description = "Try to detect an installed R.exe/Rterm.exe and save it as the workbook R executable path.",
        IsVolatile = false,
        IsThreadSafe = false)]
    public static object RDetectRExe()
    {
        try
        {
            string detected = DetectRExePath();
            if (string.IsNullOrWhiteSpace(detected))
            {
                LastDotNetError = "Could not auto-detect R.exe. Open Project -> Settings and specify R.exe or Rterm.exe, or use R_SET_R_EXE_PATH(path).";
                return "#R_EXE_NOT_FOUND";
            }

            SetWorkbookNameValue(NameRExePath, detected);
            LastDotNetError = "";
            return detected;
        }
        catch (Exception ex)
        {
            LastDotNetError = ExceptionToMessage(ex);
            return "#R_ERROR";
        }
    }

    [ExcelFunction(
        Name = "R_BRIDGE_ROOT",
        Description = "Return the detected root folder containing r/start_bridge.R.",
        IsVolatile = false,
        IsThreadSafe = false)]
    public static object RBridgeRoot()
    {
        try
        {
            string root = EnsureBridgeRootSetting(saveIfDetected: true);
            LastDotNetError = "";
            return root;
        }
        catch (Exception ex)
        {
            LastDotNetError = ExceptionToMessage(ex);
            return "#R_BRIDGE_ROOT_NOT_FOUND";
        }
    }

    [ExcelFunction(
        Name = "R_BRIDGE_PORT",
        Description = "Return the fixed localhost port used by this bridge.",
        IsVolatile = false,
        IsThreadSafe = false)]
    public static object RBridgePort()
    {
        return BridgePort;
    }

    [ExcelFunction(
        Name = "R_BRIDGE_START_COMMAND",
        Description = "Return the last command/batch file used to start the managed R bridge.",
        IsVolatile = true,
        IsThreadSafe = false)]
    public static object RBridgeStartCommand()
    {
        return string.IsNullOrWhiteSpace(LastBridgeStartCommand) ? "" : LastBridgeStartCommand;
    }

    [ExcelFunction(
        Name = "R_START_BRIDGE",
        Description = "Start a managed R bridge using the configured or auto-detected R executable.",
        IsVolatile = false,
        IsThreadSafe = false)]
    public static object RStartBridge()
    {
        return RStartBridgeInternal(null);
    }

    [ExcelFunction(
        Name = "R_START_BRIDGE_PATH",
        Description = "Start a managed R bridge using the supplied R.exe/Rterm.exe path and save that path to the workbook.",
        IsVolatile = false,
        IsThreadSafe = false)]
    public static object RStartBridgePath(string rExePath)
    {
        return RStartBridgeInternal(rExePath);
    }

    [ExcelFunction(
        Name = "R_STOP_BRIDGE",
        Description = "Request the local R bridge to shut down. If managed by Excel, wait for the process to exit.",
        IsVolatile = false,
        IsThreadSafe = false)]
    public static object RStopBridge()
    {
        return RStopBridgeInternal();
    }

    [ExcelFunction(
        Name = "R_RESTART_BRIDGE",
        Description = "Stop and restart the managed R bridge using the configured R executable.",
        IsVolatile = false,
        IsThreadSafe = false)]
    public static object RRestartBridge()
    {
        object stop = RStopBridgeInternal();
        Thread.Sleep(750);
        object start = RStartBridgeInternal(null);
        return new object[,]
        {
            { "stop", Convert.ToString(stop, CultureInfo.InvariantCulture) ?? "" },
            { "start", Convert.ToString(start, CultureInfo.InvariantCulture) ?? "" }
        };
    }

    [ExcelFunction(
        Name = "R_BRIDGE_STATUS",
        Description = "Return Excel-side and R-side managed bridge status.",
        IsVolatile = true,
        IsThreadSafe = false)]
    public static object RBridgeStatus()
    {
        string connected = "FALSE";
        string rVersion = "";
        string rHome = "";
        string rPid = "";
        string wd = "";
        string bridgeVersion = "";

        try
        {
            Dictionary<string, object> root = GetJson("status");
            if (IsOk(root))
            {
                connected = "TRUE";
                rVersion = GetString(root, "r_version");
                rHome = GetString(root, "r_home");
                rPid = GetString(root, "process_id");
                wd = GetString(root, "working_directory");
                bridgeVersion = GetString(root, "bridge_version");
            }
        }
        catch
        {
            connected = "FALSE";
        }

        string managedProcessStatus = "not_started_by_excel";
        string managedPid = "";
        try
        {
            if (ManagedRProcess != null)
            {
                managedPid = ManagedRProcess.Id.ToString(CultureInfo.InvariantCulture);
                managedProcessStatus = ManagedRProcess.HasExited ? "exited" : "running";
            }
        }
        catch
        {
            managedProcessStatus = "unknown";
        }

        string rExe = GetWorkbookNameValue(NameRExePath);
        string bridgeRoot = GetWorkbookNameValue(NameBridgeRoot);

        return new object[,]
        {
            { "connected", connected },
            { "url", BaseUrl.TrimEnd('/') },
            { "managed_process", managedProcessStatus },
            { "managed_process_id", managedPid },
            { "configured_r_exe", rExe },
            { "last_start_command", LastBridgeStartCommand },
            { "bridge_root", bridgeRoot },
            { "bridge_version", bridgeVersion },
            { "r_process_id", rPid },
            { "r_version", rVersion },
            { "r_home", rHome },
            { "working_directory", wd }
        };
    }

    [ExcelFunction(
        Name = "R_INIT_WORKBOOK",
        Description = "Initialize the active workbook for TREx: create a persistent workbook ID and project directory, then sync the project directory to R if connected.",
        IsVolatile = false,
        IsThreadSafe = false)]
    public static object RInitWorkbook()
    {
        try
        {
            string workbookId = EnsureWorkbookId();
            string projectDir = GetWorkbookNameValue(NameProjectDir);
            if (string.IsNullOrWhiteSpace(projectDir))
            {
                projectDir = DefaultProjectDir(workbookId);
                SetWorkbookNameValue(NameProjectDir, projectDir);
            }

            CreateProjectDirectories(projectDir);
            SetWorkbookNameValue(NameCalculationMode, CalculationMode);

            string bridgeSync;
            try
            {
                bridgeSync = SyncProjectDirWithBridge(projectDir, sourceStartup: IsWorkbookTrusted());
                LastDotNetError = "";
            }
            catch (WebException ex)
            {
                LastDotNetError = WebExceptionToMessage(ex);
                bridgeSync = "#R_NOT_CONNECTED";
            }
            catch (Exception ex)
            {
                LastDotNetError = ExceptionToMessage(ex);
                bridgeSync = "#R_ERROR";
            }

            return new object[,]
            {
                { "workbook_id", workbookId },
                { "project_dir", projectDir },
                { "calculation_mode", CalculationMode },
                { "trusted", GetTrustInfo().IsTrusted.ToString() },
                { "execution_policy", EnsureExecutionPolicySetting() },
                { "bridge_sync", bridgeSync }
            };
        }
        catch (Exception ex)
        {
            LastDotNetError = ExceptionToMessage(ex);
            return "#R_ERROR";
        }
    }

    [ExcelFunction(
        Name = "R_WORKBOOK_ID",
        Description = "Return the persistent TREx workbook ID, creating it if missing.",
        IsVolatile = false,
        IsThreadSafe = false)]
    public static object RWorkbookId()
    {
        try
        {
            string workbookId = EnsureWorkbookId();
            LastDotNetError = "";
            return workbookId;
        }
        catch (Exception ex)
        {
            LastDotNetError = ExceptionToMessage(ex);
            return "#R_ERROR";
        }
    }

    [ExcelFunction(
        Name = "R_PROJECT_DIR",
        Description = "Return the workbook-specific TREx project directory, creating the workbook setting if missing.",
        IsVolatile = false,
        IsThreadSafe = false)]
    public static object RProjectDir()
    {
        try
        {
            string projectDir = EnsureProjectDirSetting(createDirectories: true);
            LastDotNetError = "";
            return projectDir;
        }
        catch (Exception ex)
        {
            LastDotNetError = ExceptionToMessage(ex);
            return "#R_ERROR";
        }
    }

    [ExcelFunction(
        Name = "R_SET_PROJECT_DIR",
        Description = "Set the workbook-specific TREx project directory and sync it to R if the bridge is connected.",
        IsVolatile = false,
        IsThreadSafe = false)]
    public static object RSetProjectDir(string projectDir)
    {
        if (string.IsNullOrWhiteSpace(projectDir))
            return "#R_BAD_ARGUMENTS";

        try
        {
            string fullPath = Path.GetFullPath(Environment.ExpandEnvironmentVariables(projectDir.Trim()));
            EnsureWorkbookId();
            SetWorkbookNameValue(NameProjectDir, fullPath);
            CreateProjectDirectories(fullPath);
            string bridgeSync = SyncProjectDirWithBridge(fullPath, sourceStartup: IsWorkbookTrusted());
            LastDotNetError = "";
            return "OK | " + fullPath + " | " + bridgeSync;
        }
        catch (WebException ex)
        {
            LastDotNetError = WebExceptionToMessage(ex);
            return "SAVED_LOCAL | #R_NOT_CONNECTED";
        }
        catch (Exception ex)
        {
            LastDotNetError = ExceptionToMessage(ex);
            return "#R_ERROR";
        }
    }

    [ExcelFunction(
        Name = "R_SYNC_PROJECT",
        Description = "Sync the workbook project directory to the R bridge, setting R's working directory and sourcing trex_startup.R if present.",
        IsVolatile = false,
        IsThreadSafe = false)]
    public static object RSyncProject()
    {
        try
        {
            string projectDir = EnsureProjectDirSetting(createDirectories: true);
            string bridgeSync = SyncProjectDirWithBridge(projectDir, sourceStartup: IsWorkbookTrusted());
            LastDotNetError = "";
            return bridgeSync;
        }
        catch (WebException ex)
        {
            LastDotNetError = WebExceptionToMessage(ex);
            return "#R_NOT_CONNECTED";
        }
        catch (Exception ex)
        {
            LastDotNetError = ExceptionToMessage(ex);
            return "#R_ERROR";
        }
    }

    [ExcelFunction(
        Name = "R_PROJECT_STATUS",
        Description = "Return local and bridge-side TREx project-directory status.",
        IsVolatile = true,
        IsThreadSafe = false)]
    public static object RProjectStatus()
    {
        string localWorkbookId = "";
        string localProjectDir = "";

        try
        {
            localWorkbookId = EnsureWorkbookId();
            localProjectDir = GetConfiguredProjectDir();
        }
        catch (Exception ex)
        {
            LastDotNetError = ExceptionToMessage(ex);
        }

        try
        {
            lock (RLock)
            {
                Dictionary<string, object> root = GetJson("project_status");
                if (!IsOk(root))
                    return "#R_BAD_RESPONSE";

                LastDotNetError = "";
                return new object[,]
                {
                    { "workbook_id", localWorkbookId },
                    { "local_project_dir", localProjectDir },
                    { "local_project_exists", Directory.Exists(localProjectDir).ToString() },
                    { "bridge_project_dir", GetString(root, "project_dir") },
                    { "bridge_working_directory", GetString(root, "working_directory") },
                    { "startup_script_exists", GetString(root, "startup_script_exists") },
                    { "startup_status", GetString(root, "startup_status") },
                    { "renv_exists", GetString(root, "renv_exists") }
                };
            }
        }
        catch (WebException ex)
        {
            LastDotNetError = WebExceptionToMessage(ex);
            return new object[,]
            {
                { "workbook_id", localWorkbookId },
                { "local_project_dir", localProjectDir },
                { "local_project_exists", Directory.Exists(localProjectDir).ToString() },
                { "bridge_status", "#R_NOT_CONNECTED" }
            };
        }
        catch (Exception ex)
        {
            LastDotNetError = ExceptionToMessage(ex);
            return "#R_ERROR";
        }
    }

    [ExcelFunction(
        Name = "R_WORKBOOK_SETTINGS",
        Description = "Return persisted TREx workbook settings.",
        IsVolatile = true,
        IsThreadSafe = false)]
    public static object RWorkbookSettings()
    {
        try
        {
            string workbookId = EnsureWorkbookId();
            string projectDir = GetConfiguredProjectDir();
            string storedMode = GetWorkbookNameValue(NameCalculationMode);
            LastDotNetError = "";

            return new object[,]
            {
                { "workbook_id", workbookId },
                { "project_dir", projectDir },
                { "calculation_mode_current", CalculationMode },
                { "calculation_mode_stored", storedMode },
                { "execution_policy", EnsureExecutionPolicySetting() },
                { "trusted", GetTrustInfo().IsTrusted.ToString() },
                { "trust_status", GetTrustInfo().StoredTrustStatus },
                { "r_run_cache", IsRRunCacheEnabled() ? "on" : "off" },
                { "simulation_script", GetWorkbookNameValue(NameSimulationScript) },
                { "project_exists", Directory.Exists(projectDir).ToString() }
            };
        }
        catch (Exception ex)
        {
            LastDotNetError = ExceptionToMessage(ex);
            return "#R_ERROR";
        }
    }

    [ExcelFunction(
        Name = "R_TRUST_STATUS",
        Description = "Return workbook trust and execution-policy status for TREx.",
        IsVolatile = true,
        IsThreadSafe = false)]
    public static object RTrustStatus()
    {
        try
        {
            TrustInfo info = GetTrustInfo();
            LastDotNetError = "";
            return new object[,]
            {
                { "workbook_id", info.WorkbookId },
                { "workbook_path", info.WorkbookPath },
                { "trust_status", info.StoredTrustStatus },
                { "trusted", info.IsTrusted.ToString() },
                { "trust_reason", info.Reason },
                { "trusted_workbook_id", info.TrustedWorkbookId },
                { "trusted_path", info.TrustedPath },
                { "trusted_at_utc", info.TrustedAtUtc },
                { "execution_policy", info.ExecutionPolicy }
            };
        }
        catch (Exception ex)
        {
            LastDotNetError = ExceptionToMessage(ex);
            return "#R_ERROR";
        }
    }

    [ExcelFunction(
        Name = "R_IS_TRUSTED",
        Description = "Return TRUE if the active workbook is trusted for TREx code execution.",
        IsVolatile = true,
        IsThreadSafe = false)]
    public static object RIsTrusted()
    {
        try
        {
            TrustInfo info = GetTrustInfo();
            LastDotNetError = "";
            return info.IsTrusted;
        }
        catch (Exception ex)
        {
            LastDotNetError = ExceptionToMessage(ex);
            return "#R_ERROR";
        }
    }

    [ExcelFunction(
        Name = "R_TRUST_WORKBOOK",
        Description = "Mark the active workbook as trusted for TREx code execution.",
        IsVolatile = false,
        IsThreadSafe = false)]
    public static object RTrustWorkbook()
    {
        try
        {
            string workbookId = EnsureWorkbookId();
            string path = CurrentWorkbookPathForTrust();
            SetWorkbookNameValue(NameTrustStatus, "trusted");
            SetWorkbookNameValue(NameTrustWorkbookId, workbookId);
            SetWorkbookNameValue(NameTrustPath, path);
            SetWorkbookNameValue(NameTrustDateUtc, DateTime.UtcNow.ToString("yyyy-MM-ddTHH:mm:ssZ", CultureInfo.InvariantCulture));
            EnsureExecutionPolicySetting();
            LastDotNetError = "";
            TryRecordPolicyEvent("R_TRUST_WORKBOOK", "Workbook trusted", "TRUSTED", "workbook_id=" + workbookId + "; path=" + path);
            return "TRUSTED";
        }
        catch (Exception ex)
        {
            LastDotNetError = ExceptionToMessage(ex);
            return "#R_ERROR";
        }
    }

    [ExcelFunction(
        Name = "R_UNTRUST_WORKBOOK",
        Description = "Mark the active workbook as untrusted for TREx code execution.",
        IsVolatile = false,
        IsThreadSafe = false)]
    public static object RUntrustWorkbook()
    {
        try
        {
            string workbookId = EnsureWorkbookId();
            SetWorkbookNameValue(NameTrustStatus, "untrusted");
            SetWorkbookNameValue(NameTrustWorkbookId, "");
            SetWorkbookNameValue(NameTrustPath, "");
            SetWorkbookNameValue(NameTrustDateUtc, DateTime.UtcNow.ToString("yyyy-MM-ddTHH:mm:ssZ", CultureInfo.InvariantCulture));
            LastDotNetError = "";
            TryRecordPolicyEvent("R_UNTRUST_WORKBOOK", "Workbook untrusted", "UNTRUSTED", "workbook_id=" + workbookId);
            return "UNTRUSTED";
        }
        catch (Exception ex)
        {
            LastDotNetError = ExceptionToMessage(ex);
            return "#R_ERROR";
        }
    }

    [ExcelFunction(
        Name = "R_EXECUTION_POLICY",
        Description = "Return the workbook TREx execution policy: trusted_only, locked, or allow_all.",
        IsVolatile = true,
        IsThreadSafe = false)]
    public static object RExecutionPolicy()
    {
        try
        {
            string policy = EnsureExecutionPolicySetting();
            LastDotNetError = "";
            return policy;
        }
        catch (Exception ex)
        {
            LastDotNetError = ExceptionToMessage(ex);
            return "#R_ERROR";
        }
    }

    [ExcelFunction(
        Name = "R_SET_EXECUTION_POLICY",
        Description = "Set workbook TREx execution policy. Accepted values: trusted_only, locked, allow_all.",
        IsVolatile = false,
        IsThreadSafe = false)]
    public static object RSetExecutionPolicy(string policy)
    {
        string normalized = NormalizeExecutionPolicy(policy);
        if (string.IsNullOrWhiteSpace(normalized))
            return "#R_BAD_ARGUMENTS";

        try
        {
            EnsureWorkbookId();
            SetWorkbookNameValue(NameExecutionPolicy, normalized);
            LastDotNetError = "";
            TryRecordPolicyEvent("R_SET_EXECUTION_POLICY", "Execution policy changed", "POLICY", normalized);
            return normalized;
        }
        catch (Exception ex)
        {
            LastDotNetError = ExceptionToMessage(ex);
            return "#R_ERROR";
        }
    }

    [ExcelFunction(
        Name = "R_MODE",
        Description = "Return the current TREx calculation mode: automatic or manual.",
        IsVolatile = true,
        IsThreadSafe = false)]
    public static object RMode()
    {
        return CalculationMode;
    }

    [ExcelFunction(
        Name = "R_SET_MODE",
        Description = "Set the TREx calculation mode. Accepted values: automatic/auto or manual/staged.",
        IsVolatile = false,
        IsThreadSafe = false)]
    public static object RSetMode(string mode)
    {
        string normalized = NormalizeMode(mode);
        if (string.IsNullOrWhiteSpace(normalized))
            return "#R_BAD_ARGUMENTS";

        CalculationMode = normalized;
        try
        {
            SetWorkbookNameValue(NameCalculationMode, CalculationMode);
        }
        catch
        {
            // Workbook settings are optional for formula-mode changes, especially if no workbook is active.
        }
        TrySyncModeWithBridge();
        return CalculationMode;
    }

    [ExcelFunction(
        Name = "R_STATUS_TEXT",
        Description = "Return a scalar connection diagnostic from the local R bridge.",
        IsVolatile = true,
        IsThreadSafe = false)]
    public static object RStatusText()
    {
        try
        {
            lock (RLock)
            {
                Dictionary<string, object> root = GetJson("status");
                if (!IsOk(root))
                    return "#R_BAD_RESPONSE";

                string rVersion = GetString(root, "r_version");
                string counter = GetString(root, "execution_counter");
                string bridgeMode = GetString(root, "calculation_mode", CalculationMode);
                string projectDir = GetString(root, "project_dir");
                LastDotNetError = "";
                return "OK | " + rVersion + " | execution_counter=" + counter + " | mode=" + CalculationMode + " | bridge_mode=" + bridgeMode + " | trusted=" + GetTrustInfo().IsTrusted + " | policy=" + EnsureExecutionPolicySetting() + " | project_dir=" + projectDir;
            }
        }
        catch (WebException ex)
        {
            LastDotNetError = WebExceptionToMessage(ex);
            return "#R_NOT_CONNECTED";
        }
        catch (Exception ex)
        {
            LastDotNetError = ExceptionToMessage(ex);
            return "#R_ERROR";
        }
    }

    [ExcelFunction(
        Name = "R_STATUS",
        Description = "Return status information from the local R bridge.",
        IsVolatile = true,
        IsThreadSafe = false)]
    public static object RStatus()
    {
        try
        {
            lock (RLock)
            {
                Dictionary<string, object> root = GetJson("status");

                if (!IsOk(root))
                    return "#R_BAD_RESPONSE";

                string status = GetString(root, "status", "UNKNOWN");
                string rVersion = GetString(root, "r_version");
                string rHome = GetString(root, "r_home");
                string wd = GetString(root, "working_directory");
                string counter = GetString(root, "execution_counter");
                string bridgeMode = GetString(root, "calculation_mode", CalculationMode);
                string projectDir = GetString(root, "project_dir");
                string lastRError = GetString(root, "last_r_error");

                LastDotNetError = "";
                LastRError = lastRError;

                return new object[,]
                {
                    { "status", status },
                    { "R", rVersion },
                    { "R_HOME", rHome },
                    { "R_process_id", GetString(root, "process_id") },
                    { "bridge_version", GetString(root, "bridge_version") },
                    { "working_directory", wd },
                    { "project_dir", projectDir },
                    { "execution_counter", counter },
                    { "calculation_mode", CalculationMode },
                    { "bridge_mode", bridgeMode },
                    { "trusted", GetTrustInfo().IsTrusted.ToString() },
                    { "execution_policy", EnsureExecutionPolicySetting() },
                    { "last_r_error", lastRError }
                };
            }
        }
        catch (WebException ex)
        {
            LastDotNetError = WebExceptionToMessage(ex);
            return "#R_NOT_CONNECTED";
        }
        catch (Exception ex)
        {
            LastDotNetError = ExceptionToMessage(ex);
            return "#R_ERROR";
        }
    }

    [ExcelFunction(
        Name = "R_DISCONNECT",
        Description = "Request the local R bridge to shut down and return control to the R terminal. Alias for R_STOP_BRIDGE.",
        IsVolatile = false,
        IsThreadSafe = false)]
    public static object RDisconnect()
    {
        return RStopBridgeInternal();
    }

    [ExcelFunction(
        Name = "R_RUN",
        Description = "Run R code in automatic mode. In manual mode, return PENDING without executing. Optional arguments are name/value pairs assigned in R before execution.",
        IsVolatile = false,
        IsThreadSafe = false)]
    public static object RRun(object code, params object[] args)
    {
        return RRunInternal(code, args, forceExecution: false);
    }

    [ExcelFunction(
        Name = "R_RUN_NOW",
        Description = "Run R code immediately, ignoring manual/staged mode. Optional arguments are name/value pairs assigned in R before execution.",
        IsVolatile = false,
        IsThreadSafe = false)]
    public static object RRunNow(object code, params object[] args)
    {
        return RRunInternal(code, args, forceExecution: true);
    }

    private static object RRunInternal(object code, object[] args, bool forceExecution)
    {
        string codeText = ToText(code);

        if (string.IsNullOrWhiteSpace(codeText))
            return "#R_EMPTY_CODE";

        if (!HasEvenNumberOfOptionalArgs(args))
            return "#R_BAD_ARGUMENTS";

        string allowed = EnsureExecutionAllowed(forceExecution ? "R_RUN_NOW" : "R_RUN", codeText);
        if (allowed != null)
            return allowed;

        if (!forceExecution && string.Equals(CalculationMode, "manual", StringComparison.OrdinalIgnoreCase))
        {
            LastDotNetError = "";
            return "PENDING";
        }

        string callerKey = GetCurrentCallerKey();
        bool forceOnce = ConsumeForceRRunOnce(callerKey);
        string inputFingerprint = "";
        Dictionary<string, object> inputsForPayload = null;

        try
        {
            inputsForPayload = BuildNamedInputs(args);
            inputFingerprint = BuildRRunInputFingerprint(codeText, inputsForPayload);
        }
        catch
        {
            inputsForPayload = null;
            inputFingerprint = codeText;
        }

        if (!forceExecution && !forceOnce && IsRRunCacheEnabled() && !string.IsNullOrWhiteSpace(callerKey))
        {
            object cached;
            if (TryGetCachedRRunResult(callerKey, inputFingerprint, out cached))
            {
                LastDotNetError = "";
                return cached;
            }
        }

        try
        {
            lock (RLock)
            {
                var payload = new Dictionary<string, object>();
                payload["code"] = codeText;
                payload["mode"] = CalculationMode;
                payload["force"] = forceExecution || forceOnce;

                Dictionary<string, object> inputs = inputsForPayload ?? BuildNamedInputs(args);
                if (inputs.Count > 0)
                    payload["inputs"] = inputs;

                Dictionary<string, object> root = PostJson("run", payload);

                if (!IsOk(root))
                    return MapRFailure(root);

                QueueDependentRefreshFromBridgeResponse(root, "R_RUN");

                LastDotNetError = "";
                LastRError = "";
                if (!forceExecution && IsRRunCacheEnabled() && !string.IsNullOrWhiteSpace(callerKey))
                    StoreCachedRRunResult(callerKey, inputFingerprint, "OK");
                return "OK";
            }
        }
        catch (WebException ex)
        {
            LastDotNetError = WebExceptionToMessage(ex);
            return "#R_NOT_CONNECTED";
        }
        catch (Exception ex)
        {
            LastDotNetError = ExceptionToMessage(ex);
            return "#R_ERROR";
        }
    }

    [ExcelFunction(
        Name = "R_GET",
        Description = "Evaluate an R expression and return a scalar, table, vector, or printed representation as a spill range. Supports options: rownames, colnames, max_rows.",
        IsVolatile = false,
        IsThreadSafe = false)]
    public static object RGet(string expression, params object[] dependenciesAndOptions)
    {
        if (string.IsNullOrWhiteSpace(expression))
            return "#R_EMPTY_EXPR";

        try
        {
            lock (RLock)
            {
                var payload = new Dictionary<string, object>();
                payload["expr"] = expression;

                Dictionary<string, object> options = BuildRGetOptions(dependenciesAndOptions);
                if (options.Count > 0)
                    payload["options"] = options;

                Dictionary<string, object> root = PostJson("get", payload);

                if (!IsOk(root))
                    return MapRFailure(root);

                object valuesObj;
                if (!root.TryGetValue("values", out valuesObj))
                {
                    LastDotNetError = "Bridge response did not contain a 'values' field.";
                    return "#R_BAD_RESPONSE";
                }

                RegisterRGetCaller(expression, root);

                LastDotNetError = "";
                LastRError = "";
                return JsonArrayToExcelArray(valuesObj);
            }
        }
        catch (WebException ex)
        {
            LastDotNetError = WebExceptionToMessage(ex);
            return "#R_NOT_CONNECTED";
        }
        catch (Exception ex)
        {
            LastDotNetError = ExceptionToMessage(ex);
            return "#R_ERROR";
        }
    }

    [ExcelFunction(
        Name = "R_EVAL",
        Description = "Evaluate an R expression and return the result. Alias for R_GET in Version 2.",
        IsVolatile = false,
        IsThreadSafe = false)]
    public static object REval(string expression, params object[] dependenciesAndOptions)
    {
        return RGet(expression, dependenciesAndOptions);
    }

    [ExcelFunction(
        Name = "R_CALL",
        Description = "Call an R function by name and return the result as a scalar, table, vector, or printed representation.",
        IsVolatile = false,
        IsThreadSafe = false)]
    public static object RCall(string functionName, params object[] args)
    {
        if (string.IsNullOrWhiteSpace(functionName))
            return "#R_EMPTY_EXPR";

        string allowed = EnsureExecutionAllowed("R_CALL", functionName);
        if (allowed != null)
            return allowed;

        try
        {
            lock (RLock)
            {
                var payload = new Dictionary<string, object>();
                payload["fun"] = functionName;

                object[] callArgs = new object[args == null ? 0 : args.Length];
                for (int i = 0; i < callArgs.Length; i++)
                    callArgs[i] = ExcelValueToJsonCompatible(args[i]);
                payload["args"] = callArgs;

                Dictionary<string, object> root = PostJson("call", payload);

                if (!IsOk(root))
                    return MapRFailure(root);

                object valuesObj;
                if (!root.TryGetValue("values", out valuesObj))
                {
                    LastDotNetError = "Bridge response did not contain a 'values' field.";
                    return "#R_BAD_RESPONSE";
                }

                QueueDependentRefreshFromBridgeResponse(root, "R_CALL");

                LastDotNetError = "";
                LastRError = "";
                return JsonArrayToExcelArray(valuesObj);
            }
        }
        catch (WebException ex)
        {
            LastDotNetError = WebExceptionToMessage(ex);
            return "#R_NOT_CONNECTED";
        }
        catch (Exception ex)
        {
            LastDotNetError = ExceptionToMessage(ex);
            return "#R_ERROR";
        }
    }

    [ExcelFunction(
        Name = "R_CONSOLE_RUN",
        Description = "Run R code through the bridge console and return captured console output as a one-column spill range.",
        IsVolatile = false,
        IsThreadSafe = false)]
    public static object RConsoleRun(object code)
    {
        string text = RConsoleRunText(ToText(code));
        return TextToExcelColumn(text);
    }

    internal static string RConsoleRunText(string code)
    {
        code = NormalizeConsoleInput(code);
        if (string.IsNullOrWhiteSpace(code))
            return "#R_EMPTY_CODE";

        string allowed = EnsureExecutionAllowed("R_CONSOLE_RUN", code);
        if (allowed != null)
            return allowed;

        try
        {
            lock (RLock)
            {
                bool usesExcelCallbacks = ContainsExcelCallbackReference(code);

                var payload = new Dictionary<string, object>();
                payload["code"] = code;
                if (usesExcelCallbacks)
                {
                    payload["prepare_excel_callbacks"] = true;
                    payload["excel_inputs"] = BuildExcelCallbackInputMap(code);
                    payload["excel_table_inputs"] = BuildExcelTableCallbackInputMap(code);
                }

                Dictionary<string, object> root = PostJson("console", payload);

                int actionCount = 0;
                if (usesExcelCallbacks)
                    actionCount = ApplyExcelActionsFromBridge(clear: true);

                QueueDependentRefreshFromBridgeResponse(root, "R_CONSOLE_RUN");

                string output = GetString(root, "text");
                string status = GetString(root, "status");
                string err = GetString(root, "error");

                if (!string.IsNullOrWhiteSpace(err))
                    LastRError = err;
                else if (string.Equals(status, "OK", StringComparison.OrdinalIgnoreCase))
                    LastRError = "";

                LastDotNetError = "";

                if (string.IsNullOrWhiteSpace(output) && !IsOk(root))
                    return MapRFailure(root);

                if (usesExcelCallbacks && actionCount > 0)
                    output = (output ?? "") + "\r\n# Excel actions applied: " + actionCount.ToString(CultureInfo.InvariantCulture);

                return output;
            }
        }
        catch (WebException ex)
        {
            LastDotNetError = WebExceptionToMessage(ex);
            return "#R_NOT_CONNECTED";
        }
        catch (Exception ex)
        {
            LastDotNetError = ExceptionToMessage(ex);
            return "#R_ERROR\r\n" + LastDotNetError;
        }
    }

    private static bool ContainsExcelCallbackReference(string code)
    {
        if (string.IsNullOrWhiteSpace(code))
            return false;

        return Regex.IsMatch(code, @"\bEXCEL_(GET|PUT|PLOT|TABLE_GET|TABLE_PUT)\s*\(", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
    }

    [ExcelFunction(
        Name = "R_CONSOLE_LOG",
        Description = "Return the shared bridge console log as a one-column spill range.",
        IsVolatile = true,
        IsThreadSafe = false)]
    public static object RConsoleLog()
    {
        return TextToExcelColumn(RConsoleLogText());
    }

    internal static string RConsoleLogText()
    {
        try
        {
            lock (RLock)
            {
                Dictionary<string, object> root = GetJson("console_log");
                if (!IsOk(root))
                    return MapRFailure(root);

                LastDotNetError = "";
                return CleanRHelpText(GetString(root, "text"));
            }
        }
        catch (WebException ex)
        {
            LastDotNetError = WebExceptionToMessage(ex);
            return "#R_NOT_CONNECTED";
        }
        catch (Exception ex)
        {
            LastDotNetError = ExceptionToMessage(ex);
            return "#R_ERROR\r\n" + LastDotNetError;
        }
    }



    [ExcelFunction(
        Name = "R_HELP",
        Description = "Return the R help page for a topic as a one-column spill range.",
        IsVolatile = true,
        IsThreadSafe = false)]
    public static object RHelp(object topic)
    {
        return TextToExcelColumn(RHelpText(ToText(topic)));
    }

    internal static string RHelpText(string topic)
    {
        topic = NormalizeHelpTopic(topic);
        if (string.IsNullOrWhiteSpace(topic))
            return "#R_EMPTY_EXPR";

        // Prefer the dedicated /help endpoint, but always fall back through the exact
        // console execution path used by the T-REx Console. This makes help robust
        // when an older bridge is running or when the /help endpoint is temporarily
        // unavailable, while ordinary console execution is still connected.
        try
        {
            lock (RLock)
            {
                var payload = new Dictionary<string, object>();
                payload["topic"] = topic;

                Dictionary<string, object> root = PostJson("help", payload);
                if (!IsOk(root))
                {
                    string fallback = RHelpTextViaConsole(topic);
                    return string.IsNullOrWhiteSpace(fallback) ? MapRFailure(root) : CleanRHelpText(fallback);
                }

                LastDotNetError = "";
                LastRError = "";
                return CleanRHelpText(GetString(root, "text"));
            }
        }
        catch (WebException ex)
        {
            string fallback = RHelpTextViaConsole(topic);
            if (!string.IsNullOrWhiteSpace(fallback) && !fallback.StartsWith("#R_", StringComparison.OrdinalIgnoreCase))
                return CleanRHelpText(fallback);
            LastDotNetError = WebExceptionToMessage(ex);
            return string.IsNullOrWhiteSpace(fallback) ? "#R_NOT_CONNECTED" : fallback;
        }
        catch (Exception ex)
        {
            string fallback = RHelpTextViaConsole(topic);
            if (!string.IsNullOrWhiteSpace(fallback) && !fallback.StartsWith("#R_", StringComparison.OrdinalIgnoreCase))
                return CleanRHelpText(fallback);
            LastDotNetError = ExceptionToMessage(ex);
            return "#R_ERROR\r\n" + LastDotNetError;
        }
    }

    private static string RHelpTextViaConsole(string topic)
    {
        try
        {
            topic = NormalizeHelpTopic(topic);
            if (string.IsNullOrWhiteSpace(topic))
                return "#R_EMPTY_EXPR";

            string safeTopic = QuoteForRString(topic);
            string code = @"local({
.topic <- " + safeTopic + @"
.cat_help <- function(x) cat(x, sep = '\n')
h <- utils::help(.topic)
if (length(h) == 0L) {
  .cat_help(paste0('No R help page found for: ', .topic))
} else {
  rd <- utils:::.getHelpFile(h)
  .cat_help(capture.output(tools::Rd2txt(rd)))
}
})";

            string text = RConsoleRunText(code);
            return StripHelpFallbackConsoleWrapper(text);
        }
        catch
        {
            return "";
        }
    }

    private static string NormalizeHelpTopic(string topic)
    {
        topic = (topic ?? "").Trim();
        while (topic.StartsWith("?", StringComparison.Ordinal))
            topic = topic.Substring(1).Trim();
        while (topic.EndsWith("?", StringComparison.Ordinal))
            topic = topic.Substring(0, topic.Length - 1).Trim();
        if ((topic.StartsWith("\"") && topic.EndsWith("\"")) || (topic.StartsWith("'") && topic.EndsWith("'")))
            topic = topic.Substring(1, topic.Length - 2).Trim();
        return topic;
    }

    private static string StripHelpFallbackConsoleWrapper(string text)
    {
        if (string.IsNullOrWhiteSpace(text)) return text;
        string[] lines = text.Replace("\r\n", "\n").Replace("\r", "\n").Split('\n');
        List<string> kept = new List<string>();
        bool skippingPromptBlock = true;
        foreach (string line in lines)
        {
            if (skippingPromptBlock)
            {
                if (line.StartsWith("# T-REx console execution", StringComparison.OrdinalIgnoreCase))
                    continue;
                if (line.StartsWith("> ", StringComparison.Ordinal))
                    continue;
                if (line.StartsWith("+ ", StringComparison.Ordinal))
                    continue;
                skippingPromptBlock = false;
            }
            kept.Add(line);
        }
        return CleanRHelpText(string.Join("\r\n", kept).Trim());
    }

    private static string CleanRHelpText(string text)
    {
        if (string.IsNullOrEmpty(text)) return text ?? "";

        // R text help uses terminal overstriking for bold/underline, e.g.
        // _\bF_\bi_\bt or F\bF. TextBox controls display those raw
        // characters, so remove the overstrike markup before showing help.
        string s = text.Replace("_\b", "");
        s = Regex.Replace(s, @"(.)\x08\1", "$1");
        s = s.Replace("\b", "");
        return s;
    }

    private static string NormalizeConsoleInput(string code)
    {
        if (code == null)
            return "";

        string normalized = code.Replace("\r\n", "\n").Replace("\r", "\n");
        string[] lines = normalized.Split('\n');
        for (int i = 0; i < lines.Length; i++)
        {
            string line = lines[i];
            string trimmedStart = line.TrimStart();
            int removed = line.Length - trimmedStart.Length;

            if (trimmedStart.StartsWith(">"))
            {
                string rest = trimmedStart.Substring(1);
                if (rest.StartsWith(" ")) rest = rest.Substring(1);
                lines[i] = line.Substring(0, removed) + rest;
            }
            else if (trimmedStart.StartsWith("+ "))
            {
                lines[i] = line.Substring(0, removed) + trimmedStart.Substring(2);
            }
        }
        return string.Join("\n", lines);
    }

    private static object[,] TextToExcelColumn(string text)
    {
        if (text == null)
            text = "";

        string normalized = text.Replace("\r\n", "\n").Replace("\r", "\n");
        string[] lines = normalized.Split(new[] { '\n' }, StringSplitOptions.None);

        if (lines.Length == 0)
            lines = new[] { "" };

        object[,] result = new object[lines.Length, 1];
        for (int i = 0; i < lines.Length; i++)
            result[i, 0] = lines[i];

        return result;
    }


    [ExcelFunction(
        Name = "R_PLOT_FILE",
        Description = "Evaluate R plotting code and save it as a PNG file in the workbook project plots directory. Returns the file path.",
        IsVolatile = false,
        IsThreadSafe = false)]
    public static object RPlotFile(string expression, params object[] options)
    {
        if (string.IsNullOrWhiteSpace(expression))
            return "#R_EMPTY_EXPR";

        string allowed = EnsureExecutionAllowed("R_PLOT_FILE", expression);
        if (allowed != null)
            return allowed;

        try
        {
            lock (RLock)
            {
                var payload = new Dictionary<string, object>();
                payload["expr"] = expression;

                Dictionary<string, object> plotOptions = BuildPlotOptions(options);
                if (plotOptions.Count > 0)
                    payload["options"] = plotOptions;

                Dictionary<string, object> root = PostJson("plot", payload);

                if (!IsOk(root))
                    return MapRFailure(root);

                QueueDependentRefreshFromBridgeResponse(root, "R_PLOT_FILE");

                string file = GetString(root, "file");
                if (string.IsNullOrWhiteSpace(file))
                {
                    LastDotNetError = "Bridge plot response did not contain a file path.";
                    return "#R_BAD_RESPONSE";
                }

                LastDotNetError = "";
                LastRError = "";
                return file;
            }
        }
        catch (WebException ex)
        {
            LastDotNetError = WebExceptionToMessage(ex);
            return "#R_NOT_CONNECTED";
        }
        catch (Exception ex)
        {
            LastDotNetError = ExceptionToMessage(ex);
            return "#R_ERROR";
        }
    }

    [ExcelFunction(
        Name = "R_LAST_PLOT",
        Description = "Return the file path of the last plot saved by R_PLOT_FILE or the plot ribbon commands.",
        IsVolatile = true,
        IsThreadSafe = false)]
    public static object RLastPlot()
    {
        try
        {
            lock (RLock)
            {
                Dictionary<string, object> root = GetJson("plot_status");
                if (!IsOk(root))
                    return "#R_BAD_RESPONSE";

                string file = GetString(root, "last_plot_file");
                LastDotNetError = "";
                return string.IsNullOrWhiteSpace(file) ? "#R_NO_PLOT" : file;
            }
        }
        catch (WebException ex)
        {
            LastDotNetError = WebExceptionToMessage(ex);
            return "#R_NOT_CONNECTED";
        }
        catch (Exception ex)
        {
            LastDotNetError = ExceptionToMessage(ex);
            return "#R_ERROR";
        }
    }

    [ExcelFunction(
        Name = "R_PLOTS_DIR",
        Description = "Return the active TREx plots directory used by the R bridge.",
        IsVolatile = true,
        IsThreadSafe = false)]
    public static object RPlotsDir()
    {
        try
        {
            lock (RLock)
            {
                Dictionary<string, object> root = GetJson("plot_status");
                if (!IsOk(root))
                    return "#R_BAD_RESPONSE";

                LastDotNetError = "";
                return GetString(root, "plots_dir");
            }
        }
        catch (WebException ex)
        {
            LastDotNetError = WebExceptionToMessage(ex);
            return "#R_NOT_CONNECTED";
        }
        catch (Exception ex)
        {
            LastDotNetError = ExceptionToMessage(ex);
            return "#R_ERROR";
        }
    }

    [ExcelFunction(
        Name = "R_PLOT_STATUS",
        Description = "Return plot-directory and last-plot status from the R bridge.",
        IsVolatile = true,
        IsThreadSafe = false)]
    public static object RPlotStatus()
    {
        try
        {
            lock (RLock)
            {
                Dictionary<string, object> root = GetJson("plot_status");
                if (!IsOk(root))
                    return "#R_BAD_RESPONSE";

                LastDotNetError = "";
                return new object[,]
                {
                    { "plots_dir", GetString(root, "plots_dir") },
                    { "last_plot_file", GetString(root, "last_plot_file") },
                    { "last_plot_exists", GetString(root, "last_plot_exists") },
                    { "plot_counter", GetString(root, "plot_counter") }
                };
            }
        }
        catch (WebException ex)
        {
            LastDotNetError = WebExceptionToMessage(ex);
            return "#R_NOT_CONNECTED";
        }
        catch (Exception ex)
        {
            LastDotNetError = ExceptionToMessage(ex);
            return "#R_ERROR";
        }
    }


    [ExcelFunction(
        Name = "R_PLOT_FILES",
        Description = "Return plot files currently available in the workbook project plots directory.",
        IsVolatile = true,
        IsThreadSafe = false)]
    public static object RPlotFiles()
    {
        return GetBridgeTable("plot_files", "Bridge plot-files response did not contain a 'values' field.");
    }

    internal static string[] RPlotFilePaths()
    {
        object data = RPlotFiles();
        object[,] table = data as object[,];
        if (table == null) return new string[0];
        int rows = table.GetLength(0);
        int cols = table.GetLength(1);
        int pathCol = -1;
        for (int c = 0; c < cols; c++)
        {
            string header = Convert.ToString(table[0, c], CultureInfo.InvariantCulture) ?? "";
            if (string.Equals(header, "path", StringComparison.OrdinalIgnoreCase))
            {
                pathCol = c;
                break;
            }
        }
        if (pathCol < 0) return new string[0];
        List<string> paths = new List<string>();
        for (int r = 1; r < rows; r++)
        {
            string path = Convert.ToString(table[r, pathCol], CultureInfo.InvariantCulture) ?? "";
            if (!string.IsNullOrWhiteSpace(path)) paths.Add(path);
        }
        return paths.ToArray();
    }

    [ExcelFunction(
        Name = "R_OBJECT_PREVIEW",
        Description = "Return a text preview for an R object. Action can be head, tail, summary, structure, or full.",
        IsVolatile = true,
        IsThreadSafe = false)]
    public static object RObjectPreview(string objectName, string action)
    {
        return TextToExcelColumn(RObjectPreviewText(objectName, action));
    }

    internal static string RObjectPreviewText(string objectName, string action)
    {
        if (string.IsNullOrWhiteSpace(objectName)) return "#R_EMPTY_EXPR";
        try
        {
            lock (RLock)
            {
                var payload = new Dictionary<string, object>();
                payload["name"] = objectName;
                payload["action"] = string.IsNullOrWhiteSpace(action) ? "head" : action;
                Dictionary<string, object> root = PostJson("object_preview", payload);
                if (!IsOk(root)) return MapRFailure(root);
                LastDotNetError = "";
                LastRError = "";
                return GetString(root, "text");
            }
        }
        catch (WebException ex)
        {
            LastDotNetError = WebExceptionToMessage(ex);
            return "#R_NOT_CONNECTED";
        }
        catch (Exception ex)
        {
            LastDotNetError = ExceptionToMessage(ex);
            return "#R_ERROR\r\n" + LastDotNetError;
        }
    }

    [ExcelFunction(
        Name = "R_REBUILD_SESSION",
        Description = "Reset user-level R objects and rerun R_RUN/R_RUN_NOW formulas in the active workbook, then refresh R_GET cells.",
        IsVolatile = false,
        IsThreadSafe = false)]
    public static object RRebuildSession()
    {
        return RebuildRSession();
    }

    internal static object RebuildRSession()
    {
        string allowed = EnsureExecutionAllowed("R_REBUILD_SESSION", "rebuild R session");
        if (allowed != null) return allowed;

        string oldMode = CalculationMode;
        int runFormulaCount = 0;
        string removed = "";
        string removedCount = "0";

        try
        {
            lock (RLock)
            {
                Dictionary<string, object> root = PostJson("rebuild_reset", new Dictionary<string, object>());
                if (!IsOk(root)) return MapRFailure(root);
                removed = GetString(root, "removed");
                removedCount = GetString(root, "removed_count", "0");
                LastDotNetError = "";
                LastRError = "";
            }

            using (SuppressAutomaticDependentRefresh())
            {
                ClearRRunCacheInternal();
                RSetMode("automatic");
                runFormulaCount = CalculateWorkbookRRunFormulas();
            }
            RecalculateRegisteredRGetCells(new HashSet<string>(StringComparer.OrdinalIgnoreCase), "rebuild", forceScanWorkbook: true);
            RSetMode(oldMode);
            return "OK | removed_objects=" + removedCount + " | R_RUN_cells=" + runFormulaCount.ToString(CultureInfo.InvariantCulture) + " | " + LastDependentRefreshSummary + (string.IsNullOrWhiteSpace(removed) ? "" : " | removed=" + removed);
        }
        catch (WebException ex)
        {
            RSetMode(oldMode);
            LastDotNetError = WebExceptionToMessage(ex);
            return "#R_NOT_CONNECTED";
        }
        catch (Exception ex)
        {
            RSetMode(oldMode);
            LastDotNetError = ExceptionToMessage(ex);
            return "#R_ERROR";
        }
    }

    [ExcelFunction(
        Name = "R_OBJECTS",
        Description = "Return an object browser table for objects currently present in the R global environment.",
        IsVolatile = true,
        IsThreadSafe = false)]
    public static object RObjects()
    {
        try
        {
            lock (RLock)
            {
                Dictionary<string, object> root = GetJson("objects");
                if (!IsOk(root))
                    return "#R_BAD_RESPONSE";

                object valuesObj;
                if (!root.TryGetValue("values", out valuesObj))
                {
                    LastDotNetError = "Bridge objects response did not contain a 'values' field.";
                    return "#R_BAD_RESPONSE";
                }

                LastDotNetError = "";
                LastRError = "";
                return JsonArrayToExcelArray(valuesObj);
            }
        }
        catch (WebException ex)
        {
            LastDotNetError = WebExceptionToMessage(ex);
            return "#R_NOT_CONNECTED";
        }
        catch (Exception ex)
        {
            LastDotNetError = ExceptionToMessage(ex);
            return "#R_ERROR";
        }
    }


    [ExcelFunction(
        Name = "R_DEPENDENCIES",
        Description = "Return R object dependency/audit metadata tracked by the local R bridge.",
        IsVolatile = true,
        IsThreadSafe = false)]
    public static object RDependencies()
    {
        return GetBridgeTable("dependencies", "Bridge dependency response did not contain a 'values' field.");
    }

    [ExcelFunction(
        Name = "R_EXECUTION_LOG",
        Description = "Return the recent TREx execution/audit log tracked by the local R bridge.",
        IsVolatile = true,
        IsThreadSafe = false)]
    public static object RExecutionLog()
    {
        return GetBridgeTable("execution_log", "Bridge execution-log response did not contain a 'values' field.");
    }

    [ExcelFunction(
        Name = "R_HISTORY",
        Description = "Return the R command history tracked by the local R bridge.",
        IsVolatile = true,
        IsThreadSafe = false)]
    public static object RHistory()
    {
        return GetBridgeTable("history", "Bridge R history response did not contain a 'values' field.");
    }

    [ExcelFunction(
        Name = "R_OBJECT_INFO",
        Description = "Return metadata and dependency/audit details for one R object.",
        IsVolatile = true,
        IsThreadSafe = false)]
    public static object RObjectInfo(string objectName)
    {
        if (string.IsNullOrWhiteSpace(objectName))
            return "#R_EMPTY_EXPR";

        try
        {
            lock (RLock)
            {
                var payload = new Dictionary<string, object>();
                payload["name"] = objectName;

                Dictionary<string, object> root = PostJson("object_info", payload);
                if (!IsOk(root))
                    return MapRFailure(root);

                object valuesObj;
                if (!root.TryGetValue("values", out valuesObj))
                {
                    LastDotNetError = "Bridge object-info response did not contain a 'values' field.";
                    return "#R_BAD_RESPONSE";
                }

                LastDotNetError = "";
                LastRError = "";
                return JsonArrayToExcelArray(valuesObj);
            }
        }
        catch (WebException ex)
        {
            LastDotNetError = WebExceptionToMessage(ex);
            return "#R_NOT_CONNECTED";
        }
        catch (Exception ex)
        {
            LastDotNetError = ExceptionToMessage(ex);
            return "#R_ERROR";
        }
    }

    [ExcelFunction(
        Name = "R_CLEAR_HISTORY",
        Description = "Clear the bridge-side dependency and execution history. Does not delete R objects.",
        IsVolatile = false,
        IsThreadSafe = false)]
    public static object RClearHistory()
    {
        try
        {
            lock (RLock)
            {
                Dictionary<string, object> root = PostJson("clear_history", new Dictionary<string, object>());
                if (!IsOk(root))
                    return MapRFailure(root);

                LastDotNetError = "";
                LastRError = "";
                return GetString(root, "status", "CLEARED");
            }
        }
        catch (WebException ex)
        {
            LastDotNetError = WebExceptionToMessage(ex);
            return "#R_NOT_CONNECTED";
        }
        catch (Exception ex)
        {
            LastDotNetError = ExceptionToMessage(ex);
            return "#R_ERROR";
        }
    }


    [ExcelFunction(
        Name = "R_DIAGNOSTIC_MODE",
        Description = "Return or set the bridge-side diagnostic tracking mode. Diagnostic mode enables full environment snapshots and object-size metadata during execution.",
        IsVolatile = true,
        IsThreadSafe = false)]
    public static object RDiagnosticMode(
        [ExcelArgument(Name = "enabled", Description = "Optional TRUE/FALSE. Omit to return the current diagnostic mode.")] object enabled)
    {
        try
        {
            lock (RLock)
            {
                Dictionary<string, object> root;

                if (IsMissing(enabled))
                {
                    root = GetJson("diagnostic_mode");
                }
                else
                {
                    Dictionary<string, object> payload = new Dictionary<string, object>();
                    payload["enabled"] = CoerceToBool(enabled);
                    root = PostJson("diagnostic_mode", payload);
                }

                if (!IsOk(root))
                    return MapRFailure(root);

                bool diagnosticMode = GetRootBool(root, "diagnostic_mode", false);
                string tracking = GetString(root, "tracking", diagnosticMode ? "diagnostic" : "standard");

                LastDotNetError = "";
                LastRError = "";
                return "diagnostic_mode=" + (diagnosticMode ? "ON" : "OFF") + " | tracking=" + tracking;
            }
        }
        catch (WebException ex)
        {
            LastDotNetError = WebExceptionToMessage(ex);
            return "#R_NOT_CONNECTED";
        }
        catch (Exception ex)
        {
            LastDotNetError = ExceptionToMessage(ex);
            return "#R_ERROR";
        }
    }

    public static object RToggleDiagnosticMode()
    {
        try
        {
            lock (RLock)
            {
                Dictionary<string, object> payload = new Dictionary<string, object>();
                payload["toggle"] = true;

                Dictionary<string, object> root = PostJson("diagnostic_mode", payload);
                if (!IsOk(root))
                    return MapRFailure(root);

                bool diagnosticMode = GetRootBool(root, "diagnostic_mode", false);
                string tracking = GetString(root, "tracking", diagnosticMode ? "diagnostic" : "standard");

                LastDotNetError = "";
                LastRError = "";
                return "diagnostic_mode=" + (diagnosticMode ? "ON" : "OFF") + " | tracking=" + tracking;
            }
        }
        catch (WebException ex)
        {
            LastDotNetError = WebExceptionToMessage(ex);
            return "#R_NOT_CONNECTED";
        }
        catch (Exception ex)
        {
            LastDotNetError = ExceptionToMessage(ex);
            return "#R_ERROR";
        }
    }


    [ExcelFunction(
        Name = "R_CLEAR_R_HISTORY",
        Description = "Clear the bridge-side R command history. Does not clear audit/dependency history or R objects.",
        IsVolatile = false,
        IsThreadSafe = false)]
    public static object RClearRHistory()
    {
        try
        {
            lock (RLock)
            {
                Dictionary<string, object> root = PostJson("clear_r_history", new Dictionary<string, object>());
                if (!IsOk(root))
                    return MapRFailure(root);

                LastDotNetError = "";
                LastRError = "";
                return GetString(root, "status", "CLEARED");
            }
        }
        catch (WebException ex)
        {
            LastDotNetError = WebExceptionToMessage(ex);
            return "#R_NOT_CONNECTED";
        }
        catch (Exception ex)
        {
            LastDotNetError = ExceptionToMessage(ex);
            return "#R_ERROR";
        }
    }


    [ExcelFunction(
        Name = "R_DEPENDENCY_STATUS",
        Description = "Return the Excel-side automatic R_GET dependency refresh map.",
        IsVolatile = true,
        IsThreadSafe = false)]
    public static object RDependencyStatus()
    {
        try
        {
            lock (DependencyMapLock)
            {
                int rows = RGetCellsByKey.Count + 4;
                object[,] result = new object[rows, 6];
                result[0, 0] = "property";
                result[0, 1] = "value";
                result[0, 2] = "";
                result[0, 3] = "";
                result[0, 4] = "";
                result[0, 5] = "";
                result[1, 0] = "auto_refresh";
                result[1, 1] = AutomaticDependentRefreshEnabled ? "on" : "off";
                result[1, 2] = "policy";
                result[1, 3] = "manual_refresh_recommended";
                result[1, 4] = "registered_R_GET_cells";
                result[1, 5] = RGetCellsByKey.Count.ToString(CultureInfo.InvariantCulture);
                result[2, 0] = "last_refresh";
                result[2, 1] = LastDependentRefreshSummary;
                result[2, 2] = "refresh_counter";
                result[2, 3] = DependentRefreshCounter.ToString(CultureInfo.InvariantCulture);
                result[2, 4] = "";
                result[2, 5] = "";

                if (rows > 3)
                {
                    result[3, 0] = "workbook";
                    result[3, 1] = "sheet";
                    result[3, 2] = "cell";
                    result[3, 3] = "reads";
                    result[3, 4] = "expression";
                    result[3, 5] = "last_registered_utc";
                }

                int r = 4;
                foreach (RGetCellRegistration reg in RGetCellsByKey.Values)
                {
                    if (r >= rows) break;
                    result[r, 0] = reg.WorkbookName;
                    result[r, 1] = reg.WorksheetName;
                    result[r, 2] = reg.Address;
                    result[r, 3] = JoinStrings(reg.ReadObjects);
                    result[r, 4] = reg.FormulaExpression;
                    result[r, 5] = reg.LastRegisteredUtc.ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture);
                    r++;
                }
                return result;
            }
        }
        catch (Exception ex)
        {
            LastDotNetError = ExceptionToMessage(ex);
            return "#R_ERROR";
        }
    }

    [ExcelFunction(
        Name = "R_AUTO_REFRESH",
        Description = "Return whether automatic R_GET dependency refresh is enabled. Default is off to avoid workbook calculation loops.",
        IsVolatile = true,
        IsThreadSafe = false)]
    public static object RAutoRefresh()
    {
        return AutomaticDependentRefreshEnabled ? "on" : "off";
    }

    [ExcelFunction(
        Name = "R_SET_AUTO_REFRESH",
        Description = "Set automatic R_GET dependency refresh to on/off. Off is recommended for workbooks containing R_RUN formulas.",
        IsVolatile = false,
        IsThreadSafe = false)]
    public static object RSetAutoRefresh(string mode)
    {
        string m = (mode ?? "").Trim().ToLowerInvariant();
        if (m == "on" || m == "true" || m == "1" || m == "yes")
        {
            AutomaticDependentRefreshEnabled = true;
            LastDependentRefreshSummary = DateTime.Now.ToString("HH:mm:ss", CultureInfo.InvariantCulture) + " | automatic_refresh=on";
            return "on";
        }
        if (m == "off" || m == "false" || m == "0" || m == "no" || m == "")
        {
            AutomaticDependentRefreshEnabled = false;
            LastDependentRefreshSummary = DateTime.Now.ToString("HH:mm:ss", CultureInfo.InvariantCulture) + " | automatic_refresh=off";
            return "off";
        }
        LastDotNetError = "Expected on/off for R_SET_AUTO_REFRESH.";
        return "#R_BAD_ARGUMENTS";
    }


    [ExcelFunction(
        Name = "R_RUN_CACHE",
        Description = "Return whether conservative same-input R_RUN caching is enabled. Default is on.",
        IsVolatile = true,
        IsThreadSafe = false)]
    public static object RRunCache()
    {
        return IsRRunCacheEnabled() ? "on" : "off";
    }

    [ExcelFunction(
        Name = "R_SET_RUN_CACHE",
        Description = "Set conservative same-input R_RUN caching to on/off.",
        IsVolatile = false,
        IsThreadSafe = false)]
    public static object RSetRunCache(string mode)
    {
        string m = (mode ?? "").Trim().ToLowerInvariant();
        if (m == "on" || m == "true" || m == "1" || m == "yes" || m == "")
        {
            SetWorkbookNameValue(NameRRunCacheMode, "on");
            return "on";
        }
        if (m == "off" || m == "false" || m == "0" || m == "no")
        {
            SetWorkbookNameValue(NameRRunCacheMode, "off");
            ClearRRunCacheInternal();
            return "off";
        }
        LastDotNetError = "Expected on/off for R_SET_RUN_CACHE.";
        return "#R_BAD_ARGUMENTS";
    }

    [ExcelFunction(
        Name = "R_CLEAR_RUN_CACHE",
        Description = "Clear the Excel-side same-input R_RUN cache.",
        IsVolatile = false,
        IsThreadSafe = false)]
    public static object RClearRunCache()
    {
        ClearRRunCacheInternal();
        return "OK";
    }

    [ExcelFunction(
        Name = "R_SOURCE_EXCEL",
        Description = "Source an R script with EXCEL_GET, EXCEL_PUT and EXCEL_PLOT callback helpers enabled. Intended for command/button workflows, not normal worksheet recalculation.",
        IsVolatile = false,
        IsThreadSafe = false)]
    public static object RSourceExcel(string scriptPath)
    {
        return RSourceWithExcelCallbacks(scriptPath);
    }

    internal static object RSourceWithExcelCallbacks(string scriptPath)
    {
        if (string.IsNullOrWhiteSpace(scriptPath))
            return "#R_BAD_ARGUMENTS";
        try
        {
            string fullPath = ResolveProjectPath(scriptPath.Trim());
            if (!File.Exists(fullPath))
            {
                LastDotNetError = "Script file not found: " + fullPath;
                return "#R_FILE_NOT_FOUND";
            }

            string scriptText = File.ReadAllText(fullPath, Encoding.UTF8);
            string code = "source(" + QuoteForRString(fullPath) + ", local = .GlobalEnv)";
            return RRunCodeWithExcelCallbacks(code, scriptText, "R_SOURCE_EXCEL");
        }
        catch (Exception ex)
        {
            LastDotNetError = ExceptionToMessage(ex);
            return "#R_ERROR";
        }
    }

    internal static object RRunCodeWithExcelCallbacks(string code, string inputScanText = null, string sourceLabel = "R_EXCEL_CALLBACK")
    {
        if (string.IsNullOrWhiteSpace(code))
            return "#R_EMPTY_CODE";

        string allowed = EnsureExecutionAllowed(sourceLabel, code);
        if (allowed != null)
            return allowed;

        try
        {
            lock (RLock)
            {
                var payload = new Dictionary<string, object>();
                payload["code"] = code;
                payload["mode"] = CalculationMode;
                payload["force"] = true;
                payload["prepare_excel_callbacks"] = true;
                payload["excel_inputs"] = BuildExcelCallbackInputMap(inputScanText ?? code);
                payload["excel_table_inputs"] = BuildExcelTableCallbackInputMap(inputScanText ?? code);

                Dictionary<string, object> root = PostJson("run", payload);
                if (!IsOk(root))
                    return MapRFailure(root);

                int actionCount = ApplyExcelActionsFromBridge(clear: true);

                QueueDependentRefreshFromBridgeResponse(root, sourceLabel);
                LastDotNetError = "";
                LastRError = "";
                return "OK | Excel actions=" + actionCount.ToString(CultureInfo.InvariantCulture);
            }
        }
        catch (WebException ex)
        {
            LastDotNetError = WebExceptionToMessage(ex);
            return "#R_NOT_CONNECTED";
        }
        catch (Exception ex)
        {
            LastDotNetError = ExceptionToMessage(ex);
            return "#R_ERROR";
        }
    }

    private class ExcelAddressRequest
    {
        public string Address;
        public string Sheet;
    }

    private class ExcelTableRequest
    {
        public string TableName;
        public string Sheet;
    }

    private static Dictionary<string, object> BuildExcelCallbackInputMap(string codeOrScriptText)
    {
        var result = new Dictionary<string, object>(StringComparer.OrdinalIgnoreCase);
        foreach (ExcelAddressRequest request in ExtractExcelGetRequests(codeOrScriptText))
        {
            try
            {
                object value = ReadExcelAddressValue(request.Address, request.Sheet);
                object jsonValue = ExcelRangeValueToCallbackJson(value);
                string key = NormalizeExcelAddressKey(request.Address, request.Sheet);
                result[key] = jsonValue;

                // Also include the raw key for simple active-sheet references.
                if (string.IsNullOrWhiteSpace(request.Sheet))
                    result[request.Address] = jsonValue;
            }
            catch (Exception ex)
            {
                result[NormalizeExcelAddressKey(request.Address, request.Sheet)] = "#EXCEL_GET_ERROR: " + ex.Message;
            }
        }
        return result;
    }

    private static List<ExcelAddressRequest> ExtractExcelGetRequests(string text)
    {
        var requests = new List<ExcelAddressRequest>();
        if (string.IsNullOrWhiteSpace(text))
            return requests;

        Regex rx = new Regex("EXCEL_GET\\s*\\(\\s*(?:\"([^\"]+)\"|'([^']+)')(?:\\s*,\\s*sheet\\s*=\\s*(?:\"([^\"]+)\"|'([^']+)'))?", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
        MatchCollection matches = rx.Matches(text);
        foreach (Match m in matches)
        {
            string address = m.Groups[1].Success ? m.Groups[1].Value : m.Groups[2].Value;
            string sheet = m.Groups[3].Success ? m.Groups[3].Value : (m.Groups[4].Success ? m.Groups[4].Value : "");
            address = (address ?? "").Trim();
            sheet = (sheet ?? "").Trim();
            if (string.IsNullOrWhiteSpace(address))
                continue;
            string key = NormalizeExcelAddressKey(address, sheet);
            if (!requests.Exists(x => string.Equals(NormalizeExcelAddressKey(x.Address, x.Sheet), key, StringComparison.OrdinalIgnoreCase)))
                requests.Add(new ExcelAddressRequest { Address = address, Sheet = sheet });
        }
        return requests;
    }

    private static Dictionary<string, object> BuildExcelTableCallbackInputMap(string codeOrScriptText)
    {
        var result = new Dictionary<string, object>(StringComparer.OrdinalIgnoreCase);
        foreach (ExcelTableRequest request in ExtractExcelTableGetRequests(codeOrScriptText))
        {
            try
            {
                object jsonValue = ReadExcelTableValue(request.TableName, request.Sheet);
                string key = NormalizeExcelTableKey(request.TableName, request.Sheet);
                result[key] = jsonValue;
                if (string.IsNullOrWhiteSpace(request.Sheet))
                    result[request.TableName] = jsonValue;
            }
            catch (Exception ex)
            {
                result[NormalizeExcelTableKey(request.TableName, request.Sheet)] = "#EXCEL_TABLE_GET_ERROR: " + ex.Message;
            }
        }
        return result;
    }

    private static List<ExcelTableRequest> ExtractExcelTableGetRequests(string text)
    {
        var requests = new List<ExcelTableRequest>();
        if (string.IsNullOrWhiteSpace(text))
            return requests;

        Regex rx = new Regex("EXCEL_TABLE_GET\\s*\\(\\s*(?:\"([^\"]+)\"|'([^']+)')(?:\\s*,\\s*sheet\\s*=\\s*(?:\"([^\"]+)\"|'([^']+)'))?", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
        MatchCollection matches = rx.Matches(text);
        foreach (Match m in matches)
        {
            string tableName = m.Groups[1].Success ? m.Groups[1].Value : m.Groups[2].Value;
            string sheet = m.Groups[3].Success ? m.Groups[3].Value : (m.Groups[4].Success ? m.Groups[4].Value : "");
            tableName = (tableName ?? "").Trim();
            sheet = (sheet ?? "").Trim();
            if (string.IsNullOrWhiteSpace(tableName))
                continue;
            string key = NormalizeExcelTableKey(tableName, sheet);
            if (!requests.Exists(x => string.Equals(NormalizeExcelTableKey(x.TableName, x.Sheet), key, StringComparison.OrdinalIgnoreCase)))
                requests.Add(new ExcelTableRequest { TableName = tableName, Sheet = sheet });
        }
        return requests;
    }

    private static string NormalizeExcelAddressKey(string address, string sheet)
    {
        string a = (address ?? "").Trim().Replace("$", "");
        string s = (sheet ?? "").Trim();
        if (!string.IsNullOrWhiteSpace(s) && a.IndexOf('!') < 0)
            a = s + "!" + a;
        return a.ToUpperInvariant();
    }

    private static string NormalizeExcelTableKey(string tableName, string sheet)
    {
        string t = (tableName ?? "").Trim();
        string s = (sheet ?? "").Trim();
        if (!string.IsNullOrWhiteSpace(s))
            return (s + "!" + t).ToUpperInvariant();
        return t.ToUpperInvariant();
    }

    private static object ReadExcelAddressValue(string address, string sheetName)
    {
        dynamic range = GetExcelRangeByAddress(address, sheetName);
        return range.Value2;
    }

    private static dynamic GetExcelRangeByAddress(string address, string sheetName)
    {
        dynamic app = ExcelDnaUtil.Application;
        dynamic workbook = app.ActiveWorkbook;
        string a = (address ?? "").Trim();
        string s = (sheetName ?? "").Trim();

        if (string.IsNullOrWhiteSpace(s))
        {
            int bang = a.LastIndexOf('!');
            if (bang >= 0)
            {
                s = a.Substring(0, bang).Trim();
                a = a.Substring(bang + 1).Trim();
                if ((s.StartsWith("'", StringComparison.Ordinal) && s.EndsWith("'", StringComparison.Ordinal)) ||
                    (s.StartsWith("\"", StringComparison.Ordinal) && s.EndsWith("\"", StringComparison.Ordinal)))
                    s = s.Substring(1, s.Length - 2).Replace("''", "'");
            }
        }

        if (!string.IsNullOrWhiteSpace(s))
        {
            dynamic sheet = workbook.Worksheets.Item(s);
            return sheet.Range[a];
        }
        else
        {
            dynamic sheet = app.ActiveSheet;
            return sheet.Range[a];
        }
    }

    private static dynamic GetExcelSheetByNameOrActive(string sheetName)
    {
        dynamic app = ExcelDnaUtil.Application;
        dynamic workbook = app.ActiveWorkbook;
        string s = (sheetName ?? "").Trim();
        if (!string.IsNullOrWhiteSpace(s))
            return workbook.Worksheets.Item(s);
        return app.ActiveSheet;
    }

    private static dynamic FindExcelTable(string tableName, string sheetName)
    {
        if (string.IsNullOrWhiteSpace(tableName))
            throw new InvalidOperationException("Excel table name is empty.");

        dynamic app = ExcelDnaUtil.Application;
        dynamic workbook = app.ActiveWorkbook;

        if (!string.IsNullOrWhiteSpace(sheetName))
        {
            dynamic sheet = workbook.Worksheets.Item(sheetName);
            return sheet.ListObjects.Item(tableName);
        }

        foreach (dynamic sheet in workbook.Worksheets)
        {
            try
            {
                return sheet.ListObjects.Item(tableName);
            }
            catch { }
        }

        throw new InvalidOperationException("Excel table not found: " + tableName);
    }

    private static object ReadExcelTableValue(string tableName, string sheetName)
    {
        dynamic table = FindExcelTable(tableName, sheetName);

        object headersObj = null;
        try { headersObj = table.HeaderRowRange.Value2; } catch { }
        object bodyObj = null;
        try { bodyObj = table.DataBodyRange == null ? null : table.DataBodyRange.Value2; } catch { }

        var marker = new Dictionary<string, object>(StringComparer.OrdinalIgnoreCase);
        marker["__trex_type"] = "excel_table";
        marker["name"] = tableName;
        marker["columns"] = ExcelHeaderRowToJson(headersObj);
        marker["rows"] = ExcelDataBodyToJsonRows(bodyObj);
        return marker;
    }

    private static object[] ExcelHeaderRowToJson(object headersObj)
    {
        object[,] array = headersObj as object[,];
        if (array == null)
        {
            if (headersObj == null) return new object[0];
            return new object[] { ExcelValueToJsonCompatible(headersObj) };
        }

        int r0 = array.GetLowerBound(0);
        int c0 = array.GetLowerBound(1);
        int c1 = array.GetUpperBound(1);
        object[] headers = new object[c1 - c0 + 1];
        for (int c = c0; c <= c1; c++)
            headers[c - c0] = ExcelValueToJsonCompatible(array[r0, c]);
        return headers;
    }

    private static object[] ExcelDataBodyToJsonRows(object bodyObj)
    {
        object[,] array = bodyObj as object[,];
        if (array == null)
        {
            if (bodyObj == null) return new object[0];
            return new object[] { new object[] { ExcelValueToJsonCompatible(bodyObj) } };
        }

        int r0 = array.GetLowerBound(0);
        int r1 = array.GetUpperBound(0);
        int c0 = array.GetLowerBound(1);
        int c1 = array.GetUpperBound(1);
        object[] rows = new object[r1 - r0 + 1];
        for (int r = r0; r <= r1; r++)
        {
            object[] row = new object[c1 - c0 + 1];
            for (int c = c0; c <= c1; c++)
                row[c - c0] = ExcelValueToJsonCompatible(array[r, c]);
            rows[r - r0] = row;
        }
        return rows;
    }

    private static int ApplyExcelActionsFromBridge(bool clear)
    {
        var payload = new Dictionary<string, object>();
        payload["clear"] = clear;
        Dictionary<string, object> root = PostJson("excel_actions", payload);
        if (!IsOk(root))
            throw new InvalidOperationException(GetString(root, "error", "Could not retrieve Excel callback actions from bridge."));

        object actionsObj;
        if (!root.TryGetValue("actions", out actionsObj) || actionsObj == null)
            return 0;

        object[] actions = actionsObj as object[];
        if (actions == null)
            return 0;

        int count = 0;
        foreach (object actionObj in actions)
        {
            Dictionary<string, object> action = actionObj as Dictionary<string, object>;
            if (action == null) continue;
            string type = GetString(action, "type").ToLowerInvariant();
            if (type == "put")
            {
                ApplyExcelPutAction(action);
                count++;
            }
            else if (type == "table_put")
            {
                ApplyExcelTablePutAction(action);
                count++;
            }
            else if (type == "plot")
            {
                ApplyExcelPlotAction(action);
                count++;
            }
        }
        return count;
    }

    private static void ApplyExcelPutAction(Dictionary<string, object> action)
    {
        string address = GetString(action, "address");
        string sheet = GetString(action, "sheet");
        if (string.IsNullOrWhiteSpace(address))
            throw new InvalidOperationException("EXCEL_PUT action did not specify an address.");

        object valuesObj;
        if (!action.TryGetValue("values", out valuesObj))
            throw new InvalidOperationException("EXCEL_PUT action did not contain values.");

        bool asTable = GetBool(action, "table", false);
        if (asTable)
        {
            ApplyExcelTablePutAction(action);
            return;
        }

        object[,] values = JsonArrayToExcelArray(valuesObj);
        int rows = values.GetLength(0);
        int cols = values.GetLength(1);
        dynamic target = GetExcelRangeByAddress(address, sheet);
        dynamic resized = target.Resize[rows, cols];
        if (GetBool(action, "clear", true))
        {
            try { resized.ClearContents(); } catch { }
        }
        resized.Value2 = values;
    }

    private static void ApplyExcelTablePutAction(Dictionary<string, object> action)
    {
        string address = GetString(action, "address");
        string sheet = GetString(action, "sheet");
        string tableName = GetString(action, "table_name");
        if (string.IsNullOrWhiteSpace(tableName))
            tableName = GetString(action, "name");

        object valuesObj;
        if (!action.TryGetValue("values", out valuesObj))
            throw new InvalidOperationException("EXCEL_TABLE_PUT action did not contain values.");

        object[,] values = JsonArrayToExcelArray(valuesObj);
        int rows = values.GetLength(0);
        int cols = values.GetLength(1);
        if (rows < 1 || cols < 1)
            throw new InvalidOperationException("EXCEL_TABLE_PUT has no values to write.");

        dynamic sheetObj = null;
        dynamic topLeft = null;
        dynamic targetRange = null;

        if (!string.IsNullOrWhiteSpace(address))
        {
            topLeft = GetExcelRangeByAddress(address, sheet);
            sheetObj = topLeft.Worksheet;
            targetRange = topLeft.Resize[rows, cols];
        }
        else if (!string.IsNullOrWhiteSpace(tableName))
        {
            dynamic existing = FindExcelTable(tableName, sheet);
            sheetObj = existing.Parent;
            topLeft = existing.Range.Cells[1, 1];
            targetRange = topLeft.Resize[rows, cols];
        }
        else
        {
            throw new InvalidOperationException("EXCEL_TABLE_PUT needs an address or table_name.");
        }

        bool replace = GetBool(action, "replace", true);
        if (!string.IsNullOrWhiteSpace(tableName) && replace)
        {
            try
            {
                dynamic existing = string.IsNullOrWhiteSpace(sheet) ? FindExcelTable(tableName, "") : FindExcelTable(tableName, sheet);
                existing.Unlist();
            }
            catch { }
        }

        try { targetRange.Clear(); } catch { }
        targetRange.Value2 = values;

        if (!string.IsNullOrWhiteSpace(tableName))
        {
            dynamic listObject = null;
            try
            {
                listObject = sheetObj.ListObjects.Add(1, targetRange, Type.Missing, 1);
                listObject.Name = MakeExcelTableSafeName(tableName);
            }
            catch
            {
                try
                {
                    listObject = FindExcelTable(tableName, sheet);
                    listObject.Resize(targetRange);
                }
                catch { }
            }
        }
    }

    private static void ApplyExcelPlotAction(Dictionary<string, object> action)
    {
        string address = GetString(action, "address");
        string sheet = GetString(action, "sheet");
        string file = GetString(action, "file");
        string name = GetString(action, "name");
        bool replace = GetBool(action, "replace", true);
        if (string.IsNullOrWhiteSpace(address))
            throw new InvalidOperationException("EXCEL_PLOT action did not specify an address.");
        InsertPictureAtAddress(file, address, sheet, name, replace);
    }

    private static bool GetBool(Dictionary<string, object> dict, string key, bool defaultValue)
    {
        object obj;
        if (dict == null || !dict.TryGetValue(key, out obj) || obj == null)
            return defaultValue;
        try { return Convert.ToBoolean(obj, CultureInfo.InvariantCulture); }
        catch { return defaultValue; }
    }

    private static string MakeExcelTableSafeName(string text)
    {
        string candidate = MakeShapeSafeName(text);
        if (string.IsNullOrWhiteSpace(candidate))
            candidate = "TRExTable";
        if (!char.IsLetter(candidate[0]) && candidate[0] != '_')
            candidate = "T_" + candidate;
        return candidate;
    }

    private static string MakeShapeSafeName(string text)
    {
        StringBuilder sb = new StringBuilder();
        foreach (char ch in text ?? "")
        {
            if (char.IsLetterOrDigit(ch) || ch == '_') sb.Append(ch);
            else sb.Append('_');
        }
        string value = sb.ToString().Trim('_');
        return string.IsNullOrWhiteSpace(value) ? "Plot" : value;
    }

    internal static object InsertPictureAtAddress(string pathValue, string address, string sheetName, string shapeName, bool replace)
    {
        string path = Convert.ToString(pathValue, CultureInfo.InvariantCulture) ?? "";
        if (string.IsNullOrWhiteSpace(path) || path.StartsWith("#R_", StringComparison.OrdinalIgnoreCase))
            return path;

        path = path.Replace('/', Path.DirectorySeparatorChar);
        path = Path.GetFullPath(path);
        if (!File.Exists(path))
        {
            LastDotNetError = "Plot file not found: " + path;
            return "#R_FILE_NOT_FOUND";
        }

        float widthPoints;
        float heightPoints;
        using (System.Drawing.Image img = System.Drawing.Image.FromFile(path))
        {
            float dpiX = img.HorizontalResolution <= 1 ? 96f : img.HorizontalResolution;
            float dpiY = img.VerticalResolution <= 1 ? 96f : img.VerticalResolution;
            widthPoints = img.Width * 72f / dpiX;
            heightPoints = img.Height * 72f / dpiY;
        }

        dynamic target = GetExcelRangeByAddress(address, sheetName);
        dynamic sheet = target.Worksheet;
        string finalName = string.IsNullOrWhiteSpace(shapeName)
            ? "TRExExcelPlot_" + MakeShapeSafeName(address)
            : MakeShapeSafeName(shapeName);

        if (replace)
        {
            try { sheet.Shapes.Item(finalName).Delete(); } catch { }
        }

        dynamic shape = sheet.Shapes.AddPicture(
            path,
            0,
            -1,
            Convert.ToSingle(target.Left),
            Convert.ToSingle(target.Top),
            widthPoints,
            heightPoints);
        try { shape.Name = finalName; } catch { }
        LastDotNetError = "";
        return "OK | " + path;
    }

    [ExcelFunction(
        Name = "R_SOURCE",
        Description = "Source an R script file, resolving relative paths against the workbook project directory.",
        IsVolatile = false,
        IsThreadSafe = false)]
    public static object RSource(string scriptPath)
    {
        if (string.IsNullOrWhiteSpace(scriptPath))
            return "#R_BAD_ARGUMENTS";
        try
        {
            string fullPath = ResolveProjectPath(scriptPath.Trim());
            if (!File.Exists(fullPath))
            {
                LastDotNetError = "Script file not found: " + fullPath;
                return "#R_FILE_NOT_FOUND";
            }
            string code = "source(" + QuoteForRString(fullPath) + ", local = .GlobalEnv)";
            return RRunInternal(code, new object[0], forceExecution: true);
        }
        catch (Exception ex)
        {
            LastDotNetError = ExceptionToMessage(ex);
            return "#R_ERROR";
        }
    }

    [ExcelFunction(
        Name = "R_SIMULATION_SCRIPT",
        Description = "Return the workbook simulation script path used by R_START_SIMULATIONS.",
        IsVolatile = false,
        IsThreadSafe = false)]
    public static object RSimulationScript()
    {
        return GetWorkbookNameValue(NameSimulationScript);
    }

    [ExcelFunction(
        Name = "R_SET_SIMULATION_SCRIPT",
        Description = "Set the workbook simulation script path used by R_START_SIMULATIONS.",
        IsVolatile = false,
        IsThreadSafe = false)]
    public static object RSetSimulationScript(string scriptPath)
    {
        if (string.IsNullOrWhiteSpace(scriptPath))
            return "#R_BAD_ARGUMENTS";
        SetWorkbookNameValue(NameSimulationScript, scriptPath.Trim());
        return scriptPath.Trim();
    }

    [ExcelFunction(
        Name = "R_START_SIMULATIONS",
        Description = "Source the workbook simulation script configured with R_SET_SIMULATION_SCRIPT.",
        IsVolatile = false,
        IsThreadSafe = false)]
    public static object RStartSimulations()
    {
        string script = GetWorkbookNameValue(NameSimulationScript);
        if (string.IsNullOrWhiteSpace(script))
        {
            LastDotNetError = "No simulation script is configured. Use R_SET_SIMULATION_SCRIPT(\"scripts\\simulate.R\") or Project -> Settings.";
            return "#R_SIMULATION_SCRIPT_NOT_SET";
        }
        return RSource(script);
    }

    [ExcelFunction(
        Name = "R_SET_BRIDGE_ROOT",
        Description = "Set the local root folder containing r\\start_bridge.R used by managed bridge startup.",
        IsVolatile = false,
        IsThreadSafe = false)]
    public static object RSetBridgeRoot(string bridgeRoot)
    {
        if (string.IsNullOrWhiteSpace(bridgeRoot))
            return "#R_BAD_ARGUMENTS";
        try
        {
            string fullPath = Path.GetFullPath(Environment.ExpandEnvironmentVariables(bridgeRoot.Trim()));
            if (!File.Exists(Path.Combine(fullPath, "r", "start_bridge.R")))
            {
                LastDotNetError = "Expected r\\start_bridge.R under: " + fullPath;
                return "#R_BRIDGE_ROOT_NOT_FOUND";
            }
            SetWorkbookNameValue(NameBridgeRoot, fullPath);
            return fullPath;
        }
        catch (Exception ex)
        {
            LastDotNetError = ExceptionToMessage(ex);
            return "#R_ERROR";
        }
    }

    [ExcelFunction(
        Name = "R_REFRESH_DEPENDENTS",
        Description = "Recalculate Excel cells that contain R_GET formulas. Optionally pass a changed R object name.",
        IsVolatile = false,
        IsThreadSafe = false)]
    public static object RRefreshDependents(params object[] changedObject)
    {
        try
        {
            string obj = (changedObject != null && changedObject.Length > 0) ? ToText(changedObject[0]).Trim() : "";
            HashSet<string> changed = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            if (!string.IsNullOrWhiteSpace(obj)) changed.Add(obj);
            RecalculateRegisteredRGetCells(changed, "manual", forceScanWorkbook: true);
            return string.IsNullOrWhiteSpace(LastDependentRefreshSummary) ? "OK" : LastDependentRefreshSummary;
        }
        catch (Exception ex)
        {
            LastDotNetError = ExceptionToMessage(ex);
            return "#R_ERROR";
        }
    }

    [ExcelFunction(
        Name = "R_CLEAR_DEPENDENCY_MAP",
        Description = "Clear the Excel-side R_GET dependency refresh map. Does not clear R objects or bridge history.",
        IsVolatile = false,
        IsThreadSafe = false)]
    public static object RClearDependencyMap()
    {
        lock (DependencyMapLock)
        {
            RGetCellsByKey.Clear();
            RGetCellKeysByObject.Clear();
            LastDependentRefreshSummary = "CLEARED";
        }
        return "CLEARED";
    }



    private static object GetBridgeTable(string endpoint, string missingValuesMessage)
    {
        try
        {
            lock (RLock)
            {
                Dictionary<string, object> root = GetJson(endpoint);
                if (!IsOk(root))
                    return MapRFailure(root);

                object valuesObj;
                if (!root.TryGetValue("values", out valuesObj))
                {
                    LastDotNetError = missingValuesMessage;
                    return "#R_BAD_RESPONSE";
                }

                LastDotNetError = "";
                LastRError = "";
                return JsonArrayToExcelArray(valuesObj);
            }
        }
        catch (WebException ex)
        {
            LastDotNetError = WebExceptionToMessage(ex);
            return "#R_NOT_CONNECTED";
        }
        catch (Exception ex)
        {
            LastDotNetError = ExceptionToMessage(ex);
            return "#R_ERROR";
        }
    }

    internal static object InsertPictureAtActiveCell(object pathValue)
    {
        string path = Convert.ToString(pathValue, CultureInfo.InvariantCulture) ?? "";
        if (string.IsNullOrWhiteSpace(path) || path.StartsWith("#R_", StringComparison.OrdinalIgnoreCase))
            return path;

        try
        {
            path = Path.GetFullPath(path);

            if (!File.Exists(path))
            {
                LastDotNetError = "Plot file not found: " + path;
                return "#R_FILE_NOT_FOUND";
            }

            float widthPoints;
            float heightPoints;
            using (System.Drawing.Image img = System.Drawing.Image.FromFile(path))
            {
                float dpiX = img.HorizontalResolution <= 1 ? 96f : img.HorizontalResolution;
                float dpiY = img.VerticalResolution <= 1 ? 96f : img.VerticalResolution;
                widthPoints = img.Width * 72f / dpiX;
                heightPoints = img.Height * 72f / dpiY;
            }

            dynamic app = ExcelDnaUtil.Application;
            dynamic sheet = app.ActiveSheet;
            dynamic cell = app.ActiveCell;

            // Use Shapes.AddPicture instead of Pictures.Insert.
            // Pictures.Insert is fragile in newer Excel versions and may fail with
            // "Die Insert-Eigenschaft des Picture-Objekts kann nicht zugeordnet werden."
            // Office MsoTriState values: msoFalse = 0, msoTrue = -1.
            dynamic shape = sheet.Shapes.AddPicture(
                path,
                0,
                -1,
                Convert.ToSingle(cell.Left),
                Convert.ToSingle(cell.Top),
                widthPoints,
                heightPoints);

            try { shape.Name = "TRExPlot_" + DateTime.Now.ToString("yyyyMMdd_HHmmss", CultureInfo.InvariantCulture); } catch { }

            LastDotNetError = "";
            return "OK | " + path;
        }
        catch (Exception ex)
        {
            LastDotNetError = ExceptionToMessage(ex);
            return "#R_ERROR";
        }
    }

    [ExcelFunction(
        Name = "R_DF",
        Description = "Wrap an Excel range as an explicit R data.frame input for R_RUN or R_CALL.",
        IsVolatile = false,
        IsThreadSafe = false)]
    public static object RDf(object range)
    {
        return MakeTypedMarker("data.frame", range);
    }

    [ExcelFunction(
        Name = "R_MATRIX",
        Description = "Wrap an Excel range as an explicit R matrix input for R_RUN or R_CALL.",
        IsVolatile = false,
        IsThreadSafe = false)]
    public static object RMatrix(object range)
    {
        return MakeTypedMarker("matrix", range);
    }

    [ExcelFunction(
        Name = "R_VECTOR",
        Description = "Wrap an Excel range as an explicit R vector input for R_RUN or R_CALL.",
        IsVolatile = false,
        IsThreadSafe = false)]
    public static object RVector(object range)
    {
        return MakeTypedMarker("vector", range);
    }

    private static string MakeTypedMarker(string type, object value)
    {
        var payload = new Dictionary<string, object>();
        payload["__trex_type"] = type;
        payload["values"] = ExcelValueToJsonCompatible(value);
        return MarkerPrefix + Json.Serialize(payload);
    }

    internal static object OpenProjectDirectory()
    {
        try
        {
            string projectDir = GetConfiguredProjectDir();
            if (string.IsNullOrWhiteSpace(projectDir))
            {
                LastDotNetError =
                    "No project directory is set for the active workbook. " +
                    "Choose Project Dir to select one, or start the bridge to create the default project directory.";
                return "#R_PROJECT_DIR_NOT_SET";
            }

            if (!Directory.Exists(projectDir))
            {
                LastDotNetError = "The configured project directory does not exist: " + projectDir;
                return "#R_PROJECT_DIR_NOT_FOUND";
            }

            Process.Start("explorer.exe", projectDir);
            LastDotNetError = "";
            return projectDir;
        }
        catch (Exception ex)
        {
            LastDotNetError = ExceptionToMessage(ex);
            return "#R_ERROR";
        }
    }


    private static string ResolveRConsoleExecutable(string rExePath)
    {
        if (string.IsNullOrWhiteSpace(rExePath))
            return rExePath;

        string fullPath = Path.GetFullPath(rExePath);
        string fileName = Path.GetFileName(fullPath);
        string dir = Path.GetDirectoryName(fullPath) ?? "";

        // For managed startup we prefer Rterm.exe because it has a visible console.
        // R.exe can be GUI-oriented in some installations, and Rscript.exe exits after running.
        if (string.Equals(fileName, "R.exe", StringComparison.OrdinalIgnoreCase) ||
            string.Equals(fileName, "Rscript.exe", StringComparison.OrdinalIgnoreCase))
        {
            string rterm = Path.Combine(dir, "Rterm.exe");
            if (File.Exists(rterm))
                return rterm;
        }

        return fullPath;
    }

    private static string CreateBridgeStartupBatch(string bridgeRoot, string rConsoleExe, string scriptPath)
    {
        string cacheDir = Path.Combine(bridgeRoot, "cache");
        Directory.CreateDirectory(cacheDir);

        string batchPath = Path.Combine(cacheDir, "start_trex_bridge.cmd");
        string content =
            "@echo off\r\n" +
            "title T-REx R Bridge\r\n" +
            "cd /d \"" + bridgeRoot + "\"\r\n" +
            "echo Starting T-REx bridge...\r\n" +
            "echo Bridge root: " + bridgeRoot + "\r\n" +
            "echo R console executable: " + rConsoleExe + "\r\n" +
            "echo Bridge script: " + scriptPath + "\r\n" +
            "echo.\r\n" +
            "\"" + rConsoleExe + "\" --vanilla -f \"" + scriptPath + "\"\r\n" +
            "set TREX_EXITCODE=%ERRORLEVEL%\r\n" +
            "echo.\r\n" +
            "echo T-REx bridge process exited with code %TREX_EXITCODE%.\r\n" +
            "if not \"%TREX_EXITCODE%\"==\"0\" pause\r\n";

        // Use the active Windows ANSI code page for .cmd compatibility.
        File.WriteAllText(batchPath, content, Encoding.Default);
        return batchPath;
    }

    private static object RStartBridgeInternal(string rExePathOverride)
    {
        try
        {
            string allowed = EnsureExecutionAllowed("R_START_BRIDGE", "managed bridge startup");
            if (allowed != null)
                return allowed;

            lock (RLock)
            {
                // A Start command is an explicit reconnect attempt, so allow status
                // probing even if Stop Bridge previously put T-REx into offline mode.
                BridgeOfflineMode = false;

                if (IsBridgeReachable())
                {
                    MarkBridgeOnline();
                    TrySyncModeWithBridge();
                    TrySyncProjectToExistingBridge();
                    LastDotNetError = "";
                    return "CONNECTED_EXISTING";
                }

                if (!string.IsNullOrWhiteSpace(rExePathOverride))
                {
                    object setResult = RSetRExePath(rExePathOverride);
                    string setText = Convert.ToString(setResult, CultureInfo.InvariantCulture) ?? "";
                    if (setText.StartsWith("#R_", StringComparison.OrdinalIgnoreCase))
                        return setText;
                }

                string rExe = EnsureRExePathSetting(allowAutodetect: true, saveIfDetected: true);
                if (string.IsNullOrWhiteSpace(rExe) || !File.Exists(rExe))
                {
                    LastDotNetError = "R executable is not configured and could not be auto-detected.";
                    return "#R_EXE_NOT_SET";
                }

                string bridgeRoot = EnsureBridgeRootSetting(saveIfDetected: true);
                string scriptPath = Path.Combine(bridgeRoot, "r", "start_bridge.R");
                if (!File.Exists(scriptPath))
                {
                    LastDotNetError = "Bridge script not found: " + scriptPath;
                    return "#R_BRIDGE_SCRIPT_NOT_FOUND";
                }

                string rConsoleExe = ResolveRConsoleExecutable(rExe);
                string batchPath = CreateBridgeStartupBatch(bridgeRoot, rConsoleExe, scriptPath);

                ProcessStartInfo psi = new ProcessStartInfo();
                psi.FileName = batchPath;
                psi.WorkingDirectory = bridgeRoot;
                psi.UseShellExecute = true;
                psi.CreateNoWindow = false;
                psi.WindowStyle = ProcessWindowStyle.Normal;

                LastBridgeStartCommand = batchPath;
                ManagedRProcess = Process.Start(psi);

                bool started = WaitForBridge(TimeSpan.FromSeconds(60));
                if (!started)
                {
                    LastDotNetError =
                        "Managed R process was started, but the bridge did not become reachable at " + BaseUrl +
                        " within the timeout. Startup batch: " + batchPath +
                        ". R console executable: " + rConsoleExe +
                        ". If a terminal window is open, inspect its error message. You can also run the batch file manually.";
                    return "#R_START_TIMEOUT";
                }

                MarkBridgeOnline();
                TrySyncModeWithBridge();
                TrySyncProjectToExistingBridge();
                LastDotNetError = "";
                return "STARTED | " + rExe;
            }
        }
        catch (Exception ex)
        {
            LastDotNetError = ExceptionToMessage(ex);
            return "#R_ERROR";
        }
    }

    private static object RStopBridgeInternal()
    {
        string requestResult = "";
        try
        {
            lock (RLock)
            {
                if (BridgeOfflineMode)
                {
                    requestResult = "ALREADY_DISCONNECTED";
                }
                else
                {
                    var payload = new Dictionary<string, object>();
                    payload["shutdown"] = true;
                    Dictionary<string, object> root = PostJson("shutdown", payload);
                    requestResult = IsOk(root) ? "SHUTDOWN_REQUESTED" : MapRFailure(root);
                }
            }
        }
        catch (WebException ex)
        {
            LastDotNetError = WebExceptionToMessage(ex);
            requestResult = "#R_NOT_CONNECTED";
        }
        catch (Exception ex)
        {
            LastDotNetError = ExceptionToMessage(ex);
            requestResult = "#R_ERROR";
        }

        try
        {
            if (ManagedRProcess != null)
            {
                if (!ManagedRProcess.HasExited)
                    ManagedRProcess.WaitForExit(5000);
                if (!ManagedRProcess.HasExited)
                    requestResult = requestResult + " | PROCESS_STILL_RUNNING";
                else
                    requestResult = requestResult + " | PROCESS_EXITED";
            }
        }
        catch (Exception ex)
        {
            LastDotNetError = ExceptionToMessage(ex);
        }

        MarkBridgeOffline();
        return requestResult;
    }

    private static bool IsBridgeReachable()
    {
        try
        {
            Dictionary<string, object> root = GetJson("status");
            return IsOk(root);
        }
        catch
        {
            return false;
        }
    }

    private static bool WaitForBridge(TimeSpan timeout)
    {
        DateTime deadline = DateTime.Now.Add(timeout);
        while (DateTime.Now < deadline)
        {
            if (IsBridgeReachable())
                return true;
            Thread.Sleep(500);
        }
        return false;
    }

    private static void TrySyncProjectToExistingBridge()
    {
        try
        {
            string projectDir = EnsureProjectDirSetting(createDirectories: true);
            SyncProjectDirWithBridge(projectDir, sourceStartup: true);
        }
        catch (Exception ex)
        {
            LastDotNetError = "Bridge started/reached, but project sync failed: " + ExceptionToMessage(ex);
        }
    }

    private static string EnsureRExePathSetting(bool allowAutodetect, bool saveIfDetected)
    {
        string path = GetWorkbookNameValue(NameRExePath);
        if (!string.IsNullOrWhiteSpace(path) && File.Exists(path))
            return path;

        if (!allowAutodetect)
            return "";

        string detected = DetectRExePath();
        if (!string.IsNullOrWhiteSpace(detected) && saveIfDetected)
            SetWorkbookNameValue(NameRExePath, detected);
        return detected;
    }

    private static string DetectRExePath()
    {
        string rHome = Environment.GetEnvironmentVariable("R_HOME");
        foreach (string candidate in RExeCandidatesFromHome(rHome))
            if (File.Exists(candidate)) return candidate;

        string programFiles = Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles);
        string rRoot = Path.Combine(programFiles, "R");
        string detected = DetectRExeUnderRoot(rRoot);
        if (!string.IsNullOrWhiteSpace(detected)) return detected;

        string programFilesX86 = Environment.GetFolderPath(Environment.SpecialFolder.ProgramFilesX86);
        rRoot = Path.Combine(programFilesX86, "R");
        detected = DetectRExeUnderRoot(rRoot);
        if (!string.IsNullOrWhiteSpace(detected)) return detected;

        return "";
    }

    private static IEnumerable<string> RExeCandidatesFromHome(string rHome)
    {
        if (string.IsNullOrWhiteSpace(rHome)) yield break;
        yield return Path.Combine(rHome, "bin", "x64", "R.exe");
        yield return Path.Combine(rHome, "bin", "x64", "Rterm.exe");
        yield return Path.Combine(rHome, "bin", "R.exe");
        yield return Path.Combine(rHome, "bin", "Rterm.exe");
    }

    private static string DetectRExeUnderRoot(string rRoot)
    {
        if (string.IsNullOrWhiteSpace(rRoot) || !Directory.Exists(rRoot))
            return "";

        string[] dirs = Directory.GetDirectories(rRoot, "R-*");
        Array.Sort(dirs, StringComparer.OrdinalIgnoreCase);
        Array.Reverse(dirs);

        foreach (string dir in dirs)
        {
            foreach (string candidate in RExeCandidatesFromHome(dir))
                if (File.Exists(candidate)) return candidate;
        }
        return "";
    }

    private static string EnsureBridgeRootSetting(bool saveIfDetected)
    {
        string stored = GetWorkbookNameValue(NameBridgeRoot);
        if (!string.IsNullOrWhiteSpace(stored) && File.Exists(Path.Combine(stored, "r", "start_bridge.R")))
            return stored;

        string detected = DetectBridgeRoot();
        if (!string.IsNullOrWhiteSpace(detected) && saveIfDetected)
            SetWorkbookNameValue(NameBridgeRoot, detected);
        if (!string.IsNullOrWhiteSpace(detected))
            return detected;

        throw new FileNotFoundException("Could not find r/start_bridge.R by searching upward from the .xll location.");
    }

    private static string DetectBridgeRoot()
    {
        string start = "";
        try
        {
            string xllPath = ExcelDnaUtil.XllPath;
            start = string.IsNullOrWhiteSpace(xllPath) ? AppDomain.CurrentDomain.BaseDirectory : Path.GetDirectoryName(xllPath);
        }
        catch
        {
            start = AppDomain.CurrentDomain.BaseDirectory;
        }

        if (string.IsNullOrWhiteSpace(start))
            start = Directory.GetCurrentDirectory();

        DirectoryInfo dir = new DirectoryInfo(start);
        for (int i = 0; i < 12 && dir != null; i++, dir = dir.Parent)
        {
            string candidate = Path.Combine(dir.FullName, "r", "start_bridge.R");
            if (File.Exists(candidate))
                return dir.FullName;
        }
        return "";
    }

    private class TrustInfo
    {
        public string WorkbookId;
        public string WorkbookPath;
        public string StoredTrustStatus;
        public string TrustedWorkbookId;
        public string TrustedPath;
        public string TrustedAtUtc;
        public string ExecutionPolicy;
        public bool IsTrusted;
        public string Reason;
    }

    private static TrustInfo GetTrustInfo()
    {
        string workbookId = EnsureWorkbookId();
        string workbookPath = CurrentWorkbookPathForTrust();
        string status = GetWorkbookNameValue(NameTrustStatus);
        string trustedId = GetWorkbookNameValue(NameTrustWorkbookId);
        string trustedPath = GetWorkbookNameValue(NameTrustPath);
        string trustedAt = GetWorkbookNameValue(NameTrustDateUtc);
        string policy = EnsureExecutionPolicySetting();

        if (string.IsNullOrWhiteSpace(status)) status = "untrusted";
        status = status.Trim().ToLowerInvariant();

        bool trusted = status == "trusted" && string.Equals(trustedId, workbookId, StringComparison.OrdinalIgnoreCase);
        string reason = trusted ? "trusted" : "not trusted";

        if (trusted && !string.IsNullOrWhiteSpace(trustedPath) && !string.Equals(trustedPath, workbookPath, StringComparison.OrdinalIgnoreCase))
        {
            trusted = false;
            reason = "workbook path differs from trusted path";
        }
        else if (!trusted && status == "trusted")
        {
            reason = "trusted workbook id does not match active workbook id";
        }

        return new TrustInfo
        {
            WorkbookId = workbookId,
            WorkbookPath = workbookPath,
            StoredTrustStatus = status,
            TrustedWorkbookId = trustedId,
            TrustedPath = trustedPath,
            TrustedAtUtc = trustedAt,
            ExecutionPolicy = policy,
            IsTrusted = trusted,
            Reason = reason
        };
    }

    private static bool IsWorkbookTrusted()
    {
        try { return GetTrustInfo().IsTrusted; }
        catch { return false; }
    }

    private static string CurrentWorkbookPathForTrust()
    {
        try
        {
            dynamic wb = ActiveWorkbook();
            string fullName = Convert.ToString(wb.FullName, CultureInfo.InvariantCulture) ?? "";
            if (string.IsNullOrWhiteSpace(fullName)) return "UNSAVED";
            return fullName;
        }
        catch
        {
            return "NO_ACTIVE_WORKBOOK";
        }
    }

    private static string EnsureExecutionPolicySetting()
    {
        string policy = NormalizeExecutionPolicy(GetWorkbookNameValue(NameExecutionPolicy));
        if (string.IsNullOrWhiteSpace(policy))
        {
            policy = "trusted_only";
            try { SetWorkbookNameValue(NameExecutionPolicy, policy); } catch { }
        }
        return policy;
    }

    private static string NormalizeExecutionPolicy(string policy)
    {
        if (string.IsNullOrWhiteSpace(policy)) return "";
        string p = policy.Trim().ToLowerInvariant().Replace("-", "_").Replace(" ", "_");
        if (p == "trusted" || p == "trusted_only" || p == "trust_required") return "trusted_only";
        if (p == "locked" || p == "off" || p == "block_all") return "locked";
        if (p == "allow" || p == "allow_all" || p == "development" || p == "dev") return "allow_all";
        return "";
    }

    private static string EnsureExecutionAllowed(string operation, string code)
    {
        TrustInfo trust;
        try { trust = GetTrustInfo(); }
        catch (Exception ex)
        {
            LastDotNetError = "T-REx execution blocked because workbook trust status could not be determined: " + ExceptionToMessage(ex);
            TryRecordPolicyEvent(operation, code, "BLOCKED", LastDotNetError);
            return "#R_UNTRUSTED_WORKBOOK";
        }

        string policy = trust.ExecutionPolicy;
        if (policy == "allow_all")
            return null;

        if (policy == "locked")
        {
            LastDotNetError = "T-REx execution blocked because execution_policy=locked. Use R_SET_EXECUTION_POLICY(\"trusted_only\") or R_SET_EXECUTION_POLICY(\"allow_all\") to change it.";
            TryRecordPolicyEvent(operation, code, "BLOCKED", LastDotNetError);
            return "#R_EXECUTION_BLOCKED";
        }

        if (!trust.IsTrusted)
        {
            LastDotNetError = "T-REx execution blocked because this workbook is not trusted. Run R_TRUST_WORKBOOK() or use the ribbon command Trust Workbook after inspecting the workbook. Trust reason: " + trust.Reason + ".";
            TryRecordPolicyEvent(operation, code, "BLOCKED", LastDotNetError);
            return "#R_UNTRUSTED_WORKBOOK";
        }

        return null;
    }

    private static void TryRecordPolicyEvent(string operation, string code, string status, string reason)
    {
        try
        {
            if (!IsBridgeReachable()) return;
            var payload = new Dictionary<string, object>();
            payload["operation"] = operation ?? "";
            payload["code"] = code ?? "";
            payload["status"] = status ?? "";
            payload["reason"] = reason ?? "";
            PostJson("policy_event", payload);
        }
        catch
        {
            // Policy-event logging must never cause the user-facing operation to fail.
        }
    }

    internal static string EnsureWorkbookId()
    {
        string workbookId = GetWorkbookNameValue(NameWorkbookId);
        if (string.IsNullOrWhiteSpace(workbookId))
        {
            workbookId = Guid.NewGuid().ToString("D");
            SetWorkbookNameValue(NameWorkbookId, workbookId);
        }
        return workbookId;
    }

    internal static string GetConfiguredProjectDir()
    {
        string projectDir = GetWorkbookNameValue(NameProjectDir);
        if (string.IsNullOrWhiteSpace(projectDir))
            return "";

        return Path.GetFullPath(
            Environment.ExpandEnvironmentVariables(projectDir.Trim()));
    }

    private static string EnsureProjectDirSetting(bool createDirectories)
    {
        string workbookId = EnsureWorkbookId();
        string projectDir = GetWorkbookNameValue(NameProjectDir);
        if (string.IsNullOrWhiteSpace(projectDir))
        {
            projectDir = DefaultProjectDir(workbookId);
            SetWorkbookNameValue(NameProjectDir, projectDir);
        }

        if (createDirectories)
            CreateProjectDirectories(projectDir);

        return projectDir;
    }

    private static string DefaultProjectDir(string workbookId)
    {
        string docs = Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments);
        if (string.IsNullOrWhiteSpace(docs))
            docs = Environment.GetFolderPath(Environment.SpecialFolder.UserProfile);
        return Path.Combine(docs, "TRExProjects", workbookId);
    }

    private static void CreateProjectDirectories(string projectDir)
    {
        Directory.CreateDirectory(projectDir);
        Directory.CreateDirectory(Path.Combine(projectDir, "data"));
        Directory.CreateDirectory(Path.Combine(projectDir, "output"));
        Directory.CreateDirectory(Path.Combine(projectDir, "plots"));
        Directory.CreateDirectory(Path.Combine(projectDir, "scripts"));
        Directory.CreateDirectory(Path.Combine(projectDir, "cache"));
    }

    private static string SyncProjectDirWithBridge(string projectDir, bool sourceStartup)
    {
        lock (RLock)
        {
            var payload = new Dictionary<string, object>();
            payload["project_dir"] = projectDir;
            payload["create"] = true;
            payload["source_startup"] = sourceStartup;
            Dictionary<string, object> root = PostJson("project", payload);

            if (!IsOk(root))
                return MapRFailure(root);

            return "BRIDGE_SYNCED";
        }
    }

    private static dynamic ActiveWorkbook()
    {
        dynamic app = ExcelDnaUtil.Application;
        if (app == null || app.ActiveWorkbook == null)
            throw new InvalidOperationException("No active Excel workbook is available.");
        return app.ActiveWorkbook;
    }

    private static string GetWorkbookNameValue(string name)
    {
        try
        {
            dynamic wb = ActiveWorkbook();
            dynamic n = wb.Names.Item(name);
            string refersTo = Convert.ToString(n.RefersTo, CultureInfo.InvariantCulture) ?? "";
            return ParseExcelStringFormula(refersTo);
        }
        catch
        {
            return "";
        }
    }

    private static void SetWorkbookNameValue(string name, string value)
    {
        dynamic wb = ActiveWorkbook();
        string refersTo = "=" + QuoteExcelString(value ?? "");

        try
        {
            dynamic n = wb.Names.Item(name);
            n.RefersTo = refersTo;
            try { n.Visible = false; } catch { }
        }
        catch
        {
            dynamic n = wb.Names.Add(name, refersTo);
            try { n.Visible = false; } catch { }
        }
    }

    private static string QuoteExcelString(string value)
    {
        return "\"" + (value ?? "").Replace("\"", "\"\"") + "\"";
    }

    private static string QuoteForRString(string value)
    {
        return "\"" + (value ?? "").Replace("\\", "\\\\").Replace("\"", "\\\"").Replace("\r", "\\r").Replace("\n", "\\n") + "\"";
    }

    private static string ParseExcelStringFormula(string refersTo)
    {
        if (string.IsNullOrWhiteSpace(refersTo))
            return "";

        string s = refersTo.Trim();
        if (s.StartsWith("=", StringComparison.Ordinal))
            s = s.Substring(1);

        if (s.Length >= 2 && s[0] == '"' && s[s.Length - 1] == '"')
        {
            s = s.Substring(1, s.Length - 2).Replace("\"\"", "\"");
        }

        return s;
    }

    private static string NormalizeMode(string mode)
    {
        if (string.IsNullOrWhiteSpace(mode))
            return "";

        string m = mode.Trim().ToLowerInvariant();

        if (m == "automatic" || m == "auto" || m == "a")
            return "automatic";

        if (m == "manual" || m == "staged" || m == "stage" || m == "m")
            return "manual";

        return "";
    }

    private static void TrySyncModeWithBridge()
    {
        try
        {
            var payload = new Dictionary<string, object>();
            payload["mode"] = CalculationMode;
            Dictionary<string, object> root = PostJson("mode", payload);

            if (!IsOk(root))
                LastDotNetError = GetString(root, "error", "Could not sync calculation mode with bridge.");
            else
                LastDotNetError = "";
        }
        catch (Exception ex)
        {
            // Mode is primarily an Excel-side calculation setting. If the bridge is not running yet,
            // keep the local mode and record the sync problem for diagnostics.
            LastDotNetError = "Mode was set locally, but could not be synced to the R bridge: " + ExceptionToMessage(ex);
        }
    }


    private static bool IsRRunCacheEnabled()
    {
        string mode = GetWorkbookNameValue(NameRRunCacheMode);
        if (string.IsNullOrWhiteSpace(mode))
            return true;
        mode = mode.Trim().ToLowerInvariant();
        return !(mode == "off" || mode == "false" || mode == "0" || mode == "no");
    }

    private static string BuildRRunInputFingerprint(string codeText, Dictionary<string, object> inputs)
    {
        string inputsJson = "{}";
        try { inputsJson = Json.Serialize(inputs ?? new Dictionary<string, object>()); } catch { }
        return codeText + "\n--inputs--\n" + inputsJson;
    }

    private static bool TryGetCachedRRunResult(string callerKey, string inputFingerprint, out object result)
    {
        result = null;
        lock (RRunCacheLock)
        {
            RRunCacheEntry entry;
            if (RRunCacheByCell.TryGetValue(callerKey, out entry) && string.Equals(entry.InputFingerprint, inputFingerprint, StringComparison.Ordinal))
            {
                result = entry.Result ?? "OK";
                return true;
            }
        }
        return false;
    }

    private static void StoreCachedRRunResult(string callerKey, string inputFingerprint, object result)
    {
        lock (RRunCacheLock)
        {
            RRunCacheByCell[callerKey] = new RRunCacheEntry
            {
                InputFingerprint = inputFingerprint ?? "",
                Result = result ?? "OK",
                LastRunUtc = DateTime.UtcNow
            };
        }
    }

    private static void ClearRRunCacheInternal()
    {
        lock (RRunCacheLock)
        {
            RRunCacheByCell.Clear();
            ForceRRunOnceKeys.Clear();
        }
    }

    private static bool ConsumeForceRRunOnce(string callerKey)
    {
        if (string.IsNullOrWhiteSpace(callerKey)) return false;
        lock (RRunCacheLock)
        {
            if (ForceRRunOnceKeys.Contains(callerKey))
            {
                ForceRRunOnceKeys.Remove(callerKey);
                return true;
            }
        }
        return false;
    }

    private static string GetCurrentCallerKey()
    {
        try
        {
            dynamic app = ExcelDnaUtil.Application;
            dynamic caller = app.Caller;
            if (caller == null) return "";
            return CellKey(caller);
        }
        catch { return ""; }
    }

    private static string CellKey(dynamic cell)
    {
        try
        {
            string workbookName = Convert.ToString(cell.Worksheet.Parent.Name, CultureInfo.InvariantCulture);
            string worksheetName = Convert.ToString(cell.Worksheet.Name, CultureInfo.InvariantCulture);
            string address = Convert.ToString(cell.Address(false, false), CultureInfo.InvariantCulture);
            return workbookName + "|" + worksheetName + "|" + address;
        }
        catch { return ""; }
    }

    internal static object CalculateSelectedTRExFormulas(bool forceRRun)
    {
        try
        {
            dynamic app = ExcelDnaUtil.Application;
            dynamic selection = app.Selection;
            if (selection == null) return "#R_NO_SELECTION";

            int marked = 0;
            int total = 0;
            dynamic cells = null;
            try { cells = selection.Cells; } catch { cells = selection; }
            try { total = Convert.ToInt32(cells.Count, CultureInfo.InvariantCulture); } catch { total = 1; }
            if (total <= 0) total = 1;

            if (forceRRun)
            {
                lock (RRunCacheLock)
                {
                    for (int i = 1; i <= total; i++)
                    {
                        dynamic cell = null;
                        try { cell = cells[i]; } catch { cell = selection; }
                        string key = CellKey(cell);
                        if (!string.IsNullOrWhiteSpace(key))
                        {
                            ForceRRunOnceKeys.Add(key);
                            marked++;
                        }
                    }
                }
            }

            selection.Calculate();
            return "OK | calculated_cells=" + total.ToString(CultureInfo.InvariantCulture) + " | forced_R_RUN_cells=" + marked.ToString(CultureInfo.InvariantCulture);
        }
        catch (Exception ex)
        {
            LastDotNetError = ExceptionToMessage(ex);
            return "#R_ERROR";
        }
    }

    private static string ResolveProjectPath(string path)
    {
        string p = Environment.ExpandEnvironmentVariables(path ?? "").Trim();
        if (string.IsNullOrWhiteSpace(p)) return p;
        if (Path.IsPathRooted(p)) return Path.GetFullPath(p);
        string projectDir = EnsureProjectDirSetting(createDirectories: true);
        return Path.GetFullPath(Path.Combine(projectDir, p));
    }

    private static void RegisterRGetCaller(string expression, Dictionary<string, object> root)
    {
        HashSet<string> readObjects = GetStringSet(root, "read_objects");
        if (readObjects.Count == 0)
            return;

        RGetCellRegistration reg = GetCurrentCallerRegistration(expression, readObjects);
        if (reg == null)
            return;

        lock (DependencyMapLock)
        {
            RGetCellRegistration old;
            if (RGetCellsByKey.TryGetValue(RegistrationKey(reg), out old))
            {
                foreach (string obj in old.ReadObjects)
                {
                    HashSet<string> keys;
                    if (RGetCellKeysByObject.TryGetValue(obj, out keys))
                    {
                        keys.Remove(RegistrationKey(old));
                        if (keys.Count == 0)
                            RGetCellKeysByObject.Remove(obj);
                    }
                }
            }

            string key = RegistrationKey(reg);
            RGetCellsByKey[key] = reg;

            foreach (string obj in reg.ReadObjects)
            {
                HashSet<string> keys;
                if (!RGetCellKeysByObject.TryGetValue(obj, out keys))
                {
                    keys = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                    RGetCellKeysByObject[obj] = keys;
                }
                keys.Add(key);
            }
        }
    }

    private static RGetCellRegistration GetCurrentCallerRegistration(string expression, HashSet<string> readObjects)
    {
        try
        {
            dynamic app = ExcelDnaUtil.Application;
            dynamic caller = app.Caller;
            if (caller == null)
                return null;

            string workbookName = Convert.ToString(caller.Worksheet.Parent.Name, CultureInfo.InvariantCulture);
            string worksheetName = Convert.ToString(caller.Worksheet.Name, CultureInfo.InvariantCulture);
            string address = Convert.ToString(caller.Address(false, false), CultureInfo.InvariantCulture);

            if (string.IsNullOrWhiteSpace(workbookName) || string.IsNullOrWhiteSpace(worksheetName) || string.IsNullOrWhiteSpace(address))
                return null;

            return new RGetCellRegistration
            {
                WorkbookName = workbookName,
                WorksheetName = worksheetName,
                Address = address,
                FormulaExpression = expression,
                ReadObjects = readObjects,
                LastRegisteredUtc = DateTime.UtcNow
            };
        }
        catch
        {
            return null;
        }
    }

    private static string RegistrationKey(RGetCellRegistration reg)
    {
        return reg.WorkbookName + "|" + reg.WorksheetName + "|" + reg.Address;
    }

    private static void QueueDependentRefreshFromBridgeResponse(Dictionary<string, object> root, string source)
    {
        HashSet<string> changed = GetStringSet(root, "changed_objects");
        if (changed.Count == 0)
            return;

        // Automatic refresh is deliberately OFF by default. The dependency map is
        // still recorded by R_GET, and users can refresh explicitly with Ctrl+Alt+R,
        // the Refresh R_GET ribbon command, or R_REFRESH_DEPENDENTS(). This avoids
        // startup and recalculation loops in workbooks that contain executable R_RUN
        // formulas, especially when Excel opens a workbook while the bridge is alive.
        if (!AutomaticDependentRefreshEnabled)
        {
            LastDependentRefreshSummary =
                DateTime.Now.ToString("HH:mm:ss", CultureInfo.InvariantCulture) +
                " | source=" + source +
                " | changed=" + JoinStrings(changed) +
                " | automatic_refresh=off_explicit_refresh_required";
            try { TRExTaskPanes.RefreshSidePane(); } catch { }
            return;
        }

        // Interactive shortcut/ribbon execution must not trigger a workbook-wide
        // formula scan. Without this guard, a hotkey can execute R code, queue an
        // automatic dependency refresh, calculate R_GET/R_EVAL formulas, and in
        // some Excel states re-enter command/formula execution repeatedly.
        if (Volatile.Read(ref AutomaticDependentRefreshSuppressionDepth) > 0)
        {
            LastDependentRefreshSummary =
                DateTime.Now.ToString("HH:mm:ss", CultureInfo.InvariantCulture) +
                " | source=" + source +
                " | changed=" + JoinStrings(changed) +
                " | automatic_refresh=skipped_interactive_command";
            return;
        }

        ExcelAsyncUtil.QueueAsMacro(delegate
        {
            RecalculateRegisteredRGetCells(changed, source, forceScanWorkbook: false);
        });
    }

    private static void RecalculateRegisteredRGetCells(HashSet<string> changedObjects, string source, bool forceScanWorkbook)
    {
        if (changedObjects == null)
            changedObjects = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        lock (DependencyMapLock)
        {
            if (DependentRefreshInProgress)
            {
                LastDependentRefreshSummary =
                    DateTime.Now.ToString("HH:mm:ss", CultureInfo.InvariantCulture) +
                    " | source=" + source +
                    " | changed=" + JoinStrings(changedObjects) +
                    " | automatic_refresh=skipped_reentrant";
                return;
            }
            DependentRefreshInProgress = true;
        }

        try
        {
            int mappedCount = 0;
            int scannedCount = 0;
            HashSet<string> mappedKeys = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            lock (DependencyMapLock)
            {
                foreach (string obj in changedObjects)
                {
                    HashSet<string> keys;
                    if (RGetCellKeysByObject.TryGetValue(obj, out keys))
                    {
                        foreach (string key in keys)
                            mappedKeys.Add(key);
                    }
                }
            }

            foreach (string key in mappedKeys)
            {
                RGetCellRegistration reg = null;
                lock (DependencyMapLock)
                {
                    RGetCellsByKey.TryGetValue(key, out reg);
                }
                if (reg != null && RecalculateRegisteredCell(reg))
                    mappedCount++;
            }

            // Safety net: scan only R_GET formulas, never R_EVAL or executable
            // formulas. R_EVAL may have side effects, and calculating it during
            // dependency refresh can create execution loops.
            if (forceScanWorkbook)
                scannedCount = RecalculateWorkbookRGetFormulas(mappedKeys);

            DependentRefreshCounter++;
            LastDependentRefreshSummary =
                DateTime.Now.ToString("HH:mm:ss", CultureInfo.InvariantCulture) +
                " | source=" + source +
                " | changed=" + JoinStrings(changedObjects) +
                " | mapped_cells=" + mappedCount.ToString(CultureInfo.InvariantCulture) +
                " | scanned_R_GET_cells=" + scannedCount.ToString(CultureInfo.InvariantCulture);

            try
            {
                TRExTaskPanes.RefreshSidePane();
            }
            catch { }
        }
        finally
        {
            lock (DependencyMapLock)
            {
                DependentRefreshInProgress = false;
            }
        }
    }

    private static bool RecalculateRegisteredCell(RGetCellRegistration reg)
    {
        try
        {
            dynamic app = ExcelDnaUtil.Application;
            dynamic wb = app.Workbooks[reg.WorkbookName];
            dynamic ws = wb.Worksheets[reg.WorksheetName];
            dynamic cell = ws.Range(reg.Address);
            cell.Calculate();
            return true;
        }
        catch
        {
            return false;
        }
    }

    private static int RecalculateWorkbookRGetFormulas(HashSet<string> alreadyRecalculatedKeys)
    {
        int count = 0;
        try
        {
            dynamic app = ExcelDnaUtil.Application;
            dynamic wb = app.ActiveWorkbook;
            if (wb == null)
                return 0;

            foreach (dynamic ws in wb.Worksheets)
            {
                dynamic used = null;
                try { used = ws.UsedRange; } catch { used = null; }
                if (used == null) continue;

                dynamic cells = null;
                try { cells = used.Cells; } catch { cells = null; }
                if (cells == null) continue;

                int total = 0;
                try { total = Convert.ToInt32(cells.Count, CultureInfo.InvariantCulture); } catch { total = 0; }
                if (total <= 0) continue;

                for (int i = 1; i <= total; i++)
                {
                    dynamic cell = null;
                    try { cell = cells[i]; } catch { continue; }

                    bool hasFormula = false;
                    try { hasFormula = Convert.ToBoolean(cell.HasFormula, CultureInfo.InvariantCulture); } catch { hasFormula = false; }
                    if (!hasFormula) continue;

                    string formula = "";
                    try { formula = Convert.ToString(cell.Formula2, CultureInfo.InvariantCulture) ?? ""; } catch { }
                    if (string.IsNullOrWhiteSpace(formula))
                    {
                        try { formula = Convert.ToString(cell.Formula, CultureInfo.InvariantCulture) ?? ""; } catch { }
                    }

                    if (!LooksLikeRGetFormula(formula))
                        continue;

                    string workbookName = "";
                    string worksheetName = "";
                    string address = "";
                    try
                    {
                        workbookName = Convert.ToString(cell.Worksheet.Parent.Name, CultureInfo.InvariantCulture);
                        worksheetName = Convert.ToString(cell.Worksheet.Name, CultureInfo.InvariantCulture);
                        address = Convert.ToString(cell.Address(false, false), CultureInfo.InvariantCulture);
                    }
                    catch { }

                    string key = workbookName + "|" + worksheetName + "|" + address;
                    if (alreadyRecalculatedKeys != null && alreadyRecalculatedKeys.Contains(key))
                        continue;

                    try
                    {
                        cell.Calculate();
                        count++;
                    }
                    catch { }
                }
            }
        }
        catch { }
        return count;
    }


    private static int CalculateWorkbookRRunFormulas()
    {
        int count = 0;
        try
        {
            dynamic app = ExcelDnaUtil.Application;
            dynamic wb = app.ActiveWorkbook;
            if (wb == null) return 0;

            foreach (dynamic ws in wb.Worksheets)
            {
                dynamic used = null;
                try { used = ws.UsedRange; } catch { used = null; }
                if (used == null) continue;

                dynamic cells = null;
                try { cells = used.Cells; } catch { cells = null; }
                if (cells == null) continue;

                int total = 0;
                try { total = Convert.ToInt32(cells.Count, CultureInfo.InvariantCulture); } catch { total = 0; }
                if (total <= 0) continue;

                for (int i = 1; i <= total; i++)
                {
                    dynamic cell = null;
                    try { cell = cells[i]; } catch { continue; }

                    bool hasFormula = false;
                    try { hasFormula = Convert.ToBoolean(cell.HasFormula, CultureInfo.InvariantCulture); } catch { hasFormula = false; }
                    if (!hasFormula) continue;

                    string formula = "";
                    try { formula = Convert.ToString(cell.Formula2, CultureInfo.InvariantCulture) ?? ""; } catch { }
                    if (string.IsNullOrWhiteSpace(formula))
                    {
                        try { formula = Convert.ToString(cell.Formula, CultureInfo.InvariantCulture) ?? ""; } catch { }
                    }
                    if (!LooksLikeRRunFormula(formula)) continue;

                    try
                    {
                        string key = CellKey(cell);
                        if (!string.IsNullOrWhiteSpace(key))
                        {
                            lock (RRunCacheLock)
                            {
                                ForceRRunOnceKeys.Add(key);
                            }
                        }
                        cell.Calculate();
                        count++;
                    }
                    catch { }
                }
            }
        }
        catch { }
        return count;
    }

    private static bool LooksLikeRRunFormula(string formula)
    {
        if (string.IsNullOrWhiteSpace(formula)) return false;
        string f = formula.Trim().ToUpperInvariant();
        return f.Contains("R_RUN(") || f.Contains("R_RUN_NOW(");
    }

    private static bool LooksLikeRGetFormula(string formula)
    {
        if (string.IsNullOrWhiteSpace(formula)) return false;
        string f = formula.ToUpperInvariant();
        return f.Contains("R_GET(");
    }

    private static HashSet<string> GetStringSet(Dictionary<string, object> root, string key)
    {
        HashSet<string> result = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        object obj;
        if (!root.TryGetValue(key, out obj) || obj == null)
            return result;

        AddStringsFromObject(result, obj);
        return result;
    }

    private static void AddStringsFromObject(HashSet<string> result, object obj)
    {
        if (obj == null) return;

        string str = obj as string;
        if (str != null)
        {
            string[] parts = str.Split(new[] { ',' }, StringSplitOptions.RemoveEmptyEntries);
            foreach (string part in parts)
            {
                string trimmed = part.Trim();
                if (!string.IsNullOrWhiteSpace(trimmed)) result.Add(trimmed);
            }
            return;
        }

        object[] arr = obj as object[];
        if (arr != null)
        {
            foreach (object item in arr) AddStringsFromObject(result, item);
            return;
        }

        Dictionary<string, object> dict = obj as Dictionary<string, object>;
        if (dict != null)
        {
            foreach (string k in dict.Keys)
                if (!string.IsNullOrWhiteSpace(k)) result.Add(k);
            return;
        }

        System.Collections.ArrayList list = obj as System.Collections.ArrayList;
        if (list != null)
        {
            foreach (object item in list) AddStringsFromObject(result, item);
            return;
        }

        string fallback = Convert.ToString(obj, CultureInfo.InvariantCulture);
        if (!string.IsNullOrWhiteSpace(fallback)) result.Add(fallback.Trim());
    }

    private static string JoinStrings(IEnumerable<string> values)
    {
        if (values == null) return "";
        StringBuilder sb = new StringBuilder();
        foreach (string value in values)
        {
            if (string.IsNullOrWhiteSpace(value)) continue;
            if (sb.Length > 0) sb.Append(", ");
            sb.Append(value.Trim());
        }
        return sb.ToString();
    }

    private static Dictionary<string, object> GetJson(string path)
    {
        return RequestJson("GET", path, null);
    }

    private static Dictionary<string, object> PostJson(string path, Dictionary<string, object> payload)
    {
        return RequestJson("POST", path, payload);
    }

    private static Dictionary<string, object> RequestJson(string method, string path, Dictionary<string, object> payload)
    {
        string normalizedPath = (path ?? "").TrimStart('/');

        if (BridgeOfflineMode && !IsReconnectProbePath(normalizedPath))
            throw new WebException("T-REx bridge is stopped/offline. Use Session -> Start Bridge to reconnect.", WebExceptionStatus.ConnectFailure);

        string url = BaseUrl + normalizedPath;
        HttpWebRequest request = (HttpWebRequest)WebRequest.Create(url);
        request.Method = method;
        request.Accept = "application/json";

        int timeout = IsQuickRequestPath(normalizedPath) ? QuickRequestTimeoutMilliseconds : TimeoutMilliseconds;
        request.Timeout = timeout;
        request.ReadWriteTimeout = timeout;

        if (payload != null)
        {
            string jsonPayload = Json.Serialize(payload);
            byte[] bytes = Encoding.UTF8.GetBytes(jsonPayload);
            request.ContentType = "application/json; charset=utf-8";
            request.ContentLength = bytes.Length;

            using (Stream requestStream = request.GetRequestStream())
            {
                requestStream.Write(bytes, 0, bytes.Length);
            }
        }

        try
        {
            using (HttpWebResponse response = (HttpWebResponse)request.GetResponse())
            using (Stream responseStream = response.GetResponseStream())
            using (StreamReader reader = new StreamReader(responseStream ?? Stream.Null, Encoding.UTF8))
            {
                string json = reader.ReadToEnd();
                MarkBridgeOnline();
                return DeserializeJsonObject(json);
            }
        }
        catch (WebException ex)
        {
            if (ex.Response != null)
            {
                using (Stream responseStream = ex.Response.GetResponseStream())
                using (StreamReader reader = new StreamReader(responseStream ?? Stream.Null, Encoding.UTF8))
                {
                    string responseText = reader.ReadToEnd();
                    if (!string.IsNullOrWhiteSpace(responseText))
                    {
                        try
                        {
                            return DeserializeJsonObject(responseText);
                        }
                        catch
                        {
                            // Not a JSON bridge error; rethrow the original connection error.
                        }
                    }
                }
            }
            throw;
        }
    }

    private static bool IsQuickRequestPath(string path)
    {
        string p = (path ?? "").Trim().TrimStart('/').ToLowerInvariant();
        return p == "status" ||
               p == "console_log" ||
               p == "plot_status" ||
               p == "plot_files" ||
               p == "objects" ||
               p == "dependencies" ||
               p == "execution_log" ||
               p == "history" ||
               p == "last_r_error" ||
               p == "mode" ||
               p == "diagnostic_mode" ||
               p == "project_status";
    }

    private static bool IsReconnectProbePath(string path)
    {
        // Keep this conservative: Start Bridge clears offline mode before probing.
        // Background status/timer calls should remain fast-offline after Stop.
        return false;
    }

    private static Dictionary<string, object> DeserializeJsonObject(string json)
    {
        object obj = Json.DeserializeObject(json);
        Dictionary<string, object> dict = obj as Dictionary<string, object>;
        if (dict == null)
            throw new InvalidOperationException("JSON response was not an object: " + json);
        return dict;
    }

    private static string MapRFailure(Dictionary<string, object> root)
    {
        string err = GetString(root, "error", "R returned ok=false");
        string type = GetString(root, "error_type", "runtime");

        LastRError = err;
        LastDotNetError = "";

        if (string.Equals(type, "parse", StringComparison.OrdinalIgnoreCase))
            return "#R_PARSE_ERROR";

        if (string.Equals(type, "timeout", StringComparison.OrdinalIgnoreCase))
            return "#R_TIMEOUT";

        return "#R_ERROR";
    }

    private static string WebExceptionToMessage(WebException ex)
    {
        try
        {
            if (ex.Response != null)
            {
                using (Stream responseStream = ex.Response.GetResponseStream())
                using (StreamReader reader = new StreamReader(responseStream ?? Stream.Null, Encoding.UTF8))
                {
                    string responseText = reader.ReadToEnd();
                    if (!string.IsNullOrWhiteSpace(responseText))
                    {
                        try
                        {
                            Dictionary<string, object> root = DeserializeJsonObject(responseText);
                            string bridgeError = GetString(root, "error");
                            if (!string.IsNullOrWhiteSpace(bridgeError))
                            {
                                LastRError = bridgeError;
                                return ex.GetType().FullName + ": " + ex.Message + " | " + bridgeError;
                            }
                        }
                        catch
                        {
                            // Fall back to raw response text.
                        }

                        return ex.GetType().FullName + ": " + ex.Message + " | " + responseText;
                    }
                }
            }
        }
        catch
        {
            // Ignore errors while formatting an error.
        }

        return ex.GetType().FullName + ": " + ex.Message;
    }

    private static string ExceptionToMessage(Exception ex)
    {
        return ex.GetType().FullName + ": " + ex.Message;
    }

    private static bool IsOk(Dictionary<string, object> root)
    {
        object ok;
        if (!root.TryGetValue("ok", out ok) || ok == null)
            return false;

        if (ok is bool)
            return (bool)ok;

        bool parsed;
        return bool.TryParse(Convert.ToString(ok, CultureInfo.InvariantCulture), out parsed) && parsed;
    }

    private static string GetString(Dictionary<string, object> root, string key, string fallback = "")
    {
        object value;
        if (!root.TryGetValue(key, out value) || value == null)
            return fallback;

        return Convert.ToString(value, CultureInfo.InvariantCulture) ?? fallback;
    }

    private static bool IsMissing(object value)
    {
        return value is ExcelMissing || value is ExcelEmpty;
    }

    private static bool GetRootBool(Dictionary<string, object> root, string key, bool defaultValue)
    {
        object value;
        if (!root.TryGetValue(key, out value) || value == null)
            return defaultValue;

        try { return Convert.ToBoolean(value, CultureInfo.InvariantCulture); }
        catch { return defaultValue; }
    }

    private static bool CoerceToBool(object value)
    {
        if (IsMissing(value) || value == null)
            return false;

        if (value is bool)
            return (bool)value;

        try
        {
            string text = Convert.ToString(value, CultureInfo.InvariantCulture);
            if (string.IsNullOrWhiteSpace(text))
                return false;

            text = text.Trim().ToLowerInvariant();
            if (text == "1" || text == "true" || text == "t" || text == "yes" || text == "y" || text == "on")
                return true;
            if (text == "0" || text == "false" || text == "f" || text == "no" || text == "n" || text == "off")
                return false;
        }
        catch
        {
            // Fall through to numeric conversion.
        }

        try { return Math.Abs(Convert.ToDouble(value, CultureInfo.InvariantCulture)) > Double.Epsilon; }
        catch { return false; }
    }

    private static object[,] JsonArrayToExcelArray(object valuesObj)
    {
        object[] rowsArray = valuesObj as object[];
        if (rowsArray == null)
            return new object[,] { { JsonValueToExcel(valuesObj) } };

        int rows = rowsArray.Length;
        if (rows == 0)
            return new object[,] { { "" } };

        int cols = 1;
        foreach (object rowObj in rowsArray)
        {
            object[] row = rowObj as object[];
            if (row != null && row.Length > cols)
                cols = row.Length;
        }

        object[,] result = new object[rows, cols];

        for (int i = 0; i < rows; i++)
        {
            object[] row = rowsArray[i] as object[];

            if (row == null)
            {
                result[i, 0] = JsonValueToExcel(rowsArray[i]);
                for (int j = 1; j < cols; j++) result[i, j] = "";
                continue;
            }

            for (int j = 0; j < cols; j++)
            {
                result[i, j] = j < row.Length ? JsonValueToExcel(row[j]) : "";
            }
        }

        return result;
    }

    private static object JsonValueToExcel(object value)
    {
        if (value == null)
            return "";

        if (value is bool || value is string)
            return value;

        if (value is int || value is long || value is short || value is byte || value is decimal || value is float || value is double)
            return Convert.ToDouble(value, CultureInfo.InvariantCulture);

        // Nested arrays/objects are returned as compact JSON strings.
        return Json.Serialize(value);
    }

    private static bool HasEvenNumberOfOptionalArgs(object[] args)
    {
        return args == null || args.Length % 2 == 0;
    }

    private static Dictionary<string, object> BuildNamedInputs(object[] args)
    {
        var inputs = new Dictionary<string, object>();

        if (args == null || args.Length == 0)
            return inputs;

        for (int i = 0; i < args.Length; i += 2)
        {
            string name = ToText(args[i]);

            if (string.IsNullOrWhiteSpace(name))
                continue;

            inputs[name] = ExcelValueToJsonCompatible(args[i + 1]);
        }

        return inputs;
    }


    private static Dictionary<string, object> BuildPlotOptions(object[] args)
    {
        var options = new Dictionary<string, object>(StringComparer.OrdinalIgnoreCase);
        if (args == null || args.Length < 2)
            return options;

        for (int i = 0; i < args.Length - 1; i++)
        {
            string key = ToText(args[i]).Trim().ToLowerInvariant();
            if (IsPlotOptionKey(key))
            {
                options[key] = ExcelValueToJsonCompatible(args[i + 1]);
                i++;
            }
        }

        return options;
    }

    private static bool IsPlotOptionKey(string key)
    {
        return key == "width" || key == "height" || key == "res" || key == "format";
    }

    private static Dictionary<string, object> BuildRGetOptions(object[] args)
    {
        var options = new Dictionary<string, object>(StringComparer.OrdinalIgnoreCase);
        if (args == null || args.Length < 2)
            return options;

        for (int i = 0; i < args.Length - 1; i++)
        {
            string key = ToText(args[i]).Trim().ToLowerInvariant();
            if (IsRGetOptionKey(key))
            {
                options[key] = ExcelValueToJsonCompatible(args[i + 1]);
                i++;
            }
        }

        return options;
    }

    private static bool IsRGetOptionKey(string key)
    {
        return key == "rownames" || key == "colnames" || key == "max_rows";
    }

    private static object ExcelRangeValueToCallbackJson(object value)
    {
        object[,] array = value as object[,];
        if (array == null)
            return ExcelValueToJsonCompatible(value);

        var marker = new Dictionary<string, object>(StringComparer.OrdinalIgnoreCase);
        marker["__trex_type"] = "excel_range";
        marker["values"] = ExcelValueToJsonCompatible(array);
        return marker;
    }

    private static object ExcelValueToJsonCompatible(object value)
    {
        if (value == null)
            return null;

        if (value is ExcelEmpty || value is ExcelMissing)
            return null;

        if (value is double || value is int || value is bool)
            return value;

        string stringValue = value as string;
        if (stringValue != null)
        {
            if (stringValue.StartsWith(MarkerPrefix, StringComparison.Ordinal))
            {
                string json = stringValue.Substring(MarkerPrefix.Length);
                object markerObject = Json.DeserializeObject(json);
                return markerObject;
            }

            return stringValue;
        }

        object[,] array = value as object[,];
        if (array != null)
        {
            int r0 = array.GetLowerBound(0);
            int r1 = array.GetUpperBound(0);
            int c0 = array.GetLowerBound(1);
            int c1 = array.GetUpperBound(1);
            int rows = r1 - r0 + 1;
            int cols = c1 - c0 + 1;
            object[] outer = new object[rows];

            for (int r = 0; r < rows; r++)
            {
                object[] inner = new object[cols];
                for (int c = 0; c < cols; c++)
                    inner[c] = ExcelValueToJsonCompatible(array[r0 + r, c0 + c]);
                outer[r] = inner;
            }

            return outer;
        }

        return Convert.ToString(value, CultureInfo.InvariantCulture);
    }

    private static string ToText(object value)
    {
        if (value == null)
            return "";

        if (value is ExcelEmpty || value is ExcelMissing)
            return "";

        object[,] array = value as object[,];
        if (array != null)
        {
            int rows = array.GetLength(0);
            int cols = array.GetLength(1);

            StringBuilder sb = new StringBuilder();
            for (int r = 0; r < rows; r++)
            {
                for (int c = 0; c < cols; c++)
                {
                    if (c > 0) sb.Append("\t");
                    sb.Append(Convert.ToString(array[r, c], CultureInfo.InvariantCulture));
                }
                if (r < rows - 1) sb.AppendLine();
            }
            return sb.ToString();
        }

        return Convert.ToString(value, CultureInfo.InvariantCulture) ?? "";
    }
}
