using System;
using System.IO;
using System.Reflection;
using ExcelAiAddin.Utils;
using Office = Microsoft.Office.Core;

namespace ExcelAiAddin
{
    public class ExcelAiRibbon : Office.IRibbonExtensibility
    {
        private Office.IRibbonUI _ribbon;

        public string GetCustomUI(string ribbonID)
        {
            var stream = Assembly.GetExecutingAssembly()
                .GetManifestResourceStream("ExcelAiAddin.Ribbon.xml");
            if (stream == null) return "";
            using (var reader = new StreamReader(stream))
                return reader.ReadToEnd();
        }

        public void OnLoad(Office.IRibbonUI ribbonUI)
        {
            _ribbon = ribbonUI;
        }

        public void OnToggleChat(Office.IRibbonControl control)
        {
            LogManager.Info("[Ribbon] OnToggleChat called");
            var addIn = Globals.ThisAddIn;
            if (addIn == null) { LogManager.Warn("[Ribbon] ThisAddIn is null"); return; }

            object win = null;
            try { win = addIn.Application.ActiveWindow; } catch { }
            if (win == null) { LogManager.Warn("[Ribbon] No active window, nothing to toggle"); return; }

            // There is one "AI Assistant" pane per Excel window (keyed by caption).
            // Reuse the pane for the active window; only create one if this window
            // has none yet.
            var pane = addIn.FindPaneForWindow(win);
            if (pane == null)
            {
                pane = addIn.GetOrCreatePaneForWindow(win);
                if (pane != null)
                    LogManager.Info($"[Ribbon] Created pane for active window visible={pane.Visible}");
                return;
            }

            pane.Visible = !pane.Visible;
            LogManager.Info($"[Ribbon] Toggle AI Chat visible={pane.Visible}");
        }
    }
}
