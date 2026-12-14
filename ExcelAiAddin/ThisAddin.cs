using System;
using System.Collections.Generic;
using System.Windows.Forms;
using ExcelAiAddin.Mcp;
using ExcelAiAddin.Config;
using ExcelAiAddin.Utils;
using ExcelAiAddin.TaskPane;
using ExcelAiAddin.Interop;
using ExcelAiAddin.Orchestrator;
using Office = Microsoft.Office.Core;

namespace ExcelAiAddin
{
    public partial class ThisAddIn
    {
        private ExcelMcpServer _mcpServer;
        private SelectionTracker _selectionTracker;
        internal ChatPanel ChatPanel;
        // All ChatPanels created (one per Excel window) so they can be disposed on
        // shutdown.
        private readonly List<ChatPanel> _chatPanels = new List<ChatPanel>();
        private string _lastSelectionAddress;
        private int _lastSelectionRows;
        private int _lastSelectionCols;
        private string _lastSelectionSheet;

        // Single authority mapping window key -> task pane. One pane per Excel
        // window; the key is the window caption (stable per open file), so no
        // duplicate panes are ever created and the ribbon button toggles the pane
        // of the active file.
        private readonly Dictionary<string, Microsoft.Office.Tools.CustomTaskPane> _panesByCaption =
            new Dictionary<string, Microsoft.Office.Tools.CustomTaskPane>();
        // Parallel mapping window key -> the ChatPanel hosted in that pane, so
        // selection changes are routed to the panel the user is looking at.
        private readonly Dictionary<string, ChatPanel> _panelsByKey =
            new Dictionary<string, ChatPanel>();

        protected override Office.IRibbonExtensibility CreateRibbonExtensibilityObject()
        {
            return new ExcelAiRibbon();
        }

        private UserControl CreateWpfHost(System.Windows.UIElement child)
        {
            var host = new System.Windows.Forms.Integration.ElementHost();
            host.Child = child;
            host.Dock = DockStyle.Fill;
            var wrapper = new UserControl();
            wrapper.Dock = DockStyle.Fill;
            wrapper.Controls.Add(host);
            return wrapper;
        }

        // Stable key for an Excel window: its caption (the window title, e.g.
        // "Report.xlsx - Excel"). Each open file has a distinct, stable caption,
        // so it reliably identifies which pane belongs to that file.
        private static string WindowKey(object window)
        {
            try
            {
                if (window is Microsoft.Office.Interop.Excel.Window w)
                {
                    var caption = w.Caption;
                    if (!string.IsNullOrEmpty(caption)) return "win:" + caption;
                }
            }
            catch { }
            return null;
        }

        // Finds the pane created for the given window (by caption), or null.
        internal Microsoft.Office.Tools.CustomTaskPane FindPaneForWindow(object window)
        {
            var key = WindowKey(window);
            if (key == null) return null;
            return _panesByCaption.TryGetValue(key, out var pane) ? pane : null;
        }

        // Creates (once) a task pane bound to the given window and returns it.
        // Each window gets its own pane; duplicates are impossible because the
        // caption-keyed map is the single authority. Never creates a windowless
        // pane (returns null when there is no real window).
        internal Microsoft.Office.Tools.CustomTaskPane GetOrCreatePaneForWindow(object window)
        {
            if (window == null) return null;
            var key = WindowKey(window);
            if (key == null) return null;

            if (_panesByCaption.TryGetValue(key, out var existing) && existing != null)
                return existing;

            var chatPanel = new ChatPanel();
            ChatPanel = chatPanel;
            _chatPanels.Add(chatPanel);
            var host = CreateWpfHost(chatPanel);

            var pane = this.CustomTaskPanes.Add(host, "Excel Cowork", window);
            pane.DockPosition = Office.MsoCTPDockPosition.msoCTPDockPositionRight;
            pane.Width = 400;
            pane.Visible = true;
            _panesByCaption[key] = pane;
            _panelsByKey[key] = chatPanel;
            LogManager.Info($"[Setup] Created Excel Cowork TaskPane for {key}");
            return pane;
        }

        private void ThisAddIn_Startup(object sender, System.EventArgs e)
        {
            LogManager.Info("Excel Cowork starting up");
            try
            {
                var xls = System.Diagnostics.Process.GetProcessesByName("EXCEL");
                var ids = string.Join(",", Array.ConvertAll(xls, p => p.Id));
                LogManager.Info($"[Startup] EXCEL.EXE processes running at startup: {xls.Length} ({ids})");
            }
            catch { }
            StaHelper.Initialize();

            try
            {
                var port = SettingsManager.LoadPort();
                _mcpServer = new ExcelMcpServer(port);
                if (_mcpServer.Start())
                {
                    LogManager.Info($"MCP Server started on port {port}");
                    BackendDiscovery.WriteConfig(port);
                    BackendDiscovery.RegisterWithOpenCode(port);
                    LogManager.Info("MCP config written to AppData");
                }
            }
            catch (Exception ex)
            {
                LogManager.Error("Failed to start MCP Server", ex);
                MessageBox.Show($"Failed to start MCP Server: {ex.Message}",
                    "Excel Cowork", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }

            SetupTaskPanes();
            SetupSelectionTracker();
            this.Application.WindowActivate += OnWindowActivate;
            this.Application.WorkbookActivate += OnWorkbookActivate;
            this.Application.WorkbookOpen += OnWorkbookOpen;
            this.Application.WorkbookBeforeClose += OnWorkbookBeforeClose;
        }

        // When the LAST workbook is closing, Excel is about to exit. Release the
        // addin's global Excel COM references (ExcelReader/Writer.App statics) and
        // tear down the WebView2 task panes NOW — before Excel's shutdown gets
        // blocked by them. Otherwise Excel leaves a windowless EXCEL.EXE residual
        // that swallows later workbook opens without loading the addin. (See
        // MS KB "Excel process still runs after quitting" + WebView2 OLE hosting.)
        private void OnWorkbookBeforeClose(Microsoft.Office.Interop.Excel.Workbook wb,
            ref bool cancel)
        {
            try
            {
                // Trigger when the last workbook OR the last visible window is
                // closing (hidden workbooks have no window, so Windows.Count is a
                // more reliable "about to exit" signal).
                int wbCount = 0, winCount = 0;
                try { wbCount = this.Application.Workbooks.Count; } catch { }
                try { winCount = this.Application.Windows.Count; } catch { }
                LogManager.Info($"[Shutdown] WorkbookBeforeClose: workbooks={wbCount} windows={winCount}");
                if (wbCount <= 1 || winCount <= 1)
                {
                    // Excel stays resident as a hidden automation server after the
                    // last workbook closes unless it considers itself
                    // user-controlled. Mark it so, then release the WebView2 panes.
                    try { this.Application.UserControl = true; } catch { }
                    var sw = System.Diagnostics.Stopwatch.StartNew();
                    foreach (var panel in _chatPanels)
                        panel.Shutdown();
                    foreach (Microsoft.Office.Tools.CustomTaskPane pane in this.CustomTaskPanes)
                    {
                        try { pane.Visible = false; } catch { }
                        try { pane.Dispose(); } catch { }
                    }
                    // Drop every reference to the ChatPanels so the GC can actually
                    // collect the WebView2 wrapper chain (ChatPanel -> ChatView ->
                    // CoreWebView2). Without this the native WebView2 OLE object is
                    // never finalized and Excel stays as a residual process.
                    _chatPanels.Clear();
                    _panelsByKey.Clear();
                    _panesByCaption.Clear();
                    try { GC.Collect(); GC.WaitForPendingFinalizers(); GC.Collect(); GC.WaitForPendingFinalizers(); } catch { }
                    sw.Stop();
                    LogManager.Info($"[Shutdown] Released task panes before quit in {sw.ElapsedMilliseconds}ms");
                }
            }
            catch { }
        }

        private void UpdateWorkbookDir()
        {
            try
            {
                var workbookPath = this.Application.ActiveWorkbook?.FullName;
                if (!string.IsNullOrEmpty(workbookPath))
                {
                    var dir = System.IO.Path.GetDirectoryName(workbookPath);
                    ChatPanel?.SetWorkingDirectory(dir);
                }
            }
            catch { }
        }

        private bool _initialSelectionRead;

        // Show the pane for the window that just became active, creating it on
        // first use so every open file gets its own visible "Excel Cowork" panel.
        // An existing pane is left alone (respects the user's toggle state).
        private void OnWindowActivate(Microsoft.Office.Interop.Excel.Workbook wb,
            Microsoft.Office.Interop.Excel.Window activeWin)
        {
            UpdateWorkbookDir();
            var pane = FindPaneForWindow(activeWin);
            if (pane == null)
            {
                pane = GetOrCreatePaneForWindow(activeWin);
                if (pane != null)
                    pane.Visible = true;
            }
        }

        private void OnWorkbookActivate(Microsoft.Office.Interop.Excel.Workbook wb)
        {
            UpdateWorkbookDir();
            if (!_initialSelectionRead)
            {
                _initialSelectionRead = true;
                var sel = this.Application.Selection;
                if (sel is Microsoft.Office.Interop.Excel.Range range)
                    _selectionTracker?.UpdateSelection(range);
            }
        }

        private void OnWorkbookOpen(Microsoft.Office.Interop.Excel.Workbook wb)
        {
            UpdateWorkbookDir();
        }

        public static void PauseSelectionTracker()
        {
            if (Globals.ThisAddIn?._selectionTracker != null)
                Globals.ThisAddIn._selectionTracker.Pause();
        }

        public static void ResumeSelectionTracker()
        {
            if (Globals.ThisAddIn?._selectionTracker != null)
                Globals.ThisAddIn._selectionTracker.Resume();
        }

        private void ThisAddIn_Shutdown(object sender, System.EventArgs e)
        {
            var swTotal = System.Diagnostics.Stopwatch.StartNew();
            LogManager.Info("Excel Cowork shutting down");
            // Ensure Excel quits instead of lingering as an automation server.
            try { this.Application.UserControl = true; } catch { }
            // Dispose the WebView2 controls FIRST, before the task pane / OLE
            // teardown. If the panes are disposed while the WebView2 is still
            // in-place active, Excel's OLE teardown can hang and leave EXCEL.EXE
            // as a windowless residual process that swallows later opens.
            var sw1 = System.Diagnostics.Stopwatch.StartNew();
            foreach (var panel in _chatPanels)
                panel.Shutdown();
            sw1.Stop();
            LogManager.Info($"[Shutdown] ChatPanel.Shutdown() took {sw1.ElapsedMilliseconds}ms for {_chatPanels.Count} panel(s)");
            try
            {
                foreach (Microsoft.Office.Tools.CustomTaskPane pane in this.CustomTaskPanes)
                    pane.Dispose();
            }
            catch { }
            _chatPanels.Clear();
            _panelsByKey.Clear();
            _panesByCaption.Clear();
            try { this.Application.WorkbookActivate -= OnWorkbookActivate; } catch { }
            try { this.Application.WorkbookOpen -= OnWorkbookOpen; } catch { }
            try { this.Application.WindowActivate -= OnWindowActivate; } catch { }
            try { this.Application.WorkbookBeforeClose -= OnWorkbookBeforeClose; } catch { }
            _mcpServer?.Stop();
            _selectionTracker?.Dispose();
            LogManager.Info("MCP Server stopped");
            CliOrchestrator.ShutdownServer();
            LogManager.Info("opencode serve stopped");
            // Release any lingering COM references to Excel objects so the process can
            // fully exit instead of lingering as a windowless residual process.
            var sw2 = System.Diagnostics.Stopwatch.StartNew();
            try { GC.Collect(); GC.WaitForPendingFinalizers(); GC.Collect(); GC.WaitForPendingFinalizers(); } catch { }
            sw2.Stop();
            swTotal.Stop();
            LogManager.Info($"[Shutdown] GC took {sw2.ElapsedMilliseconds}ms; total shutdown {swTotal.ElapsedMilliseconds}ms");
            // The WebView2 in-process OLE teardown keeps EXCEL.EXE alive for ~20s
            // after the last workbook closes (it even refuses COM Quit()). Arm a
            // detached watchdog that force-kills this windowless residual so the
            // next Excel launch is never swallowed by it. Armed only when WebView2
            // was actually used this session.
            if (ExcelAiAddin.TaskPane.ChatPanel.WebView2WasUsed)
            {
                try
                {
                    var pid = System.Diagnostics.Process.GetCurrentProcess().Id;
                    var psi = new System.Diagnostics.ProcessStartInfo
                    {
                        FileName = "powershell.exe",
                        Arguments = $"-NoProfile -WindowStyle Hidden -Command \"Start-Sleep -Seconds 8; $p = Get-Process -Id {pid} -ErrorAction SilentlyContinue; if ($p) {{ Stop-Process -Id {pid} -Force }}\"",
                        UseShellExecute = false,
                        CreateNoWindow = true
                    };
                    System.Diagnostics.Process.Start(psi);
                    LogManager.Info($"[Shutdown] Watchdog armed to clean residual EXCEL.EXE (pid {pid})");
                }
                catch (Exception ex) { LogManager.Error("[Shutdown] Watchdog spawn failed", ex); }
            }

            LogManager.Info("Excel Cowork shutdown complete");
        }

        internal void SetupTaskPanes()
        {
            // Create the pane only when a real window exists; otherwise
            // OnWindowActivate creates it when the first window is ready. This
            // avoids a windowless "default" pane that duplicates the real one.
            object win = null;
            try { win = this.Application.ActiveWindow; } catch { }
            if (win != null)
                GetOrCreatePaneForWindow(win);
            UpdateWorkbookDir();
        }

        private void SetupSelectionTracker()
        {
            _selectionTracker = new SelectionTracker(this.Application);
            _selectionTracker.SelectionChanged += (address, rows, cols, sheet) =>
            {
                _lastSelectionAddress = address;
                _lastSelectionRows = rows;
                _lastSelectionCols = cols;
                _lastSelectionSheet = sheet;

                // Route the selection to the panel of the active window, creating
                // it on demand. The pane may not exist yet when a selection event
                // fires early (pane creation is deferred to WindowActivate), so
                // ensure it exists before updating.
                object win = null;
                try { win = this.Application.ActiveWindow; } catch { }
                ChatPanel target = null;
                if (win != null)
                {
                    var key = WindowKey(win);
                    if (key != null && _panelsByKey.TryGetValue(key, out var p))
                        target = p;
                }
                if (target == null)
                {
                    GetOrCreatePaneForWindow(win);
                    target = ChatPanel;
                }
                if (target != null)
                    target.Dispatcher.Invoke(
                        new Action(() => target.UpdateSelection(address, rows, cols, sheet)));
            };
        }

        private void InternalStartup()
        {
            this.Startup += new System.EventHandler(ThisAddIn_Startup);
            this.Shutdown += new System.EventHandler(ThisAddIn_Shutdown);
        }
    }
}
