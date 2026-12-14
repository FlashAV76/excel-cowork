using System;
using Excel = Microsoft.Office.Interop.Excel;
using ExcelAiAddin.Utils;

namespace ExcelAiAddin.Interop
{
    public class SelectionTracker : IDisposable
    {
        private Excel.Application _app;
        private bool _paused;
        public event Action<string, int, int, string> SelectionChanged;

        public SelectionTracker(Excel.Application app)
        {
            _app = app;
            try
            {
                _app.SheetSelectionChange += OnSheetSelectionChange;
                LogManager.Info("SelectionTracker initialized");
            }
            catch (Exception ex)
            {
                LogManager.Error("Failed to initialize SelectionTracker", ex);
            }
        }

        public void Pause() { _paused = true; }
        public void Resume() { _paused = false; }

        private void OnSheetSelectionChange(object sh, Excel.Range target)
        {
            if (_paused) return;
            try
            {
                var address = target.Address;
                var rowCount = target.Rows.Count;
                var columnCount = target.Columns.Count;
                var sheetName = (sh as Excel.Worksheet)?.Name ?? "";
                SelectionChanged?.Invoke(address, rowCount, columnCount, sheetName);
            }
            catch (Exception ex)
            {
                LogManager.Error("SelectionTracker event error", ex);
            }
        }

        public void UpdateSelection(Excel.Range target)
        {
            var sheetName = target.Worksheet?.Name ?? "";
            OnSheetSelectionChange(target.Worksheet, target);
        }

        public void Dispose()
        {
            try
            {
                if (_app != null)
                    _app.SheetSelectionChange -= OnSheetSelectionChange;
            }
            catch { }
        }
    }
}
