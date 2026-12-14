using System;
using System.Collections.Generic;
using System.IO;
using Excel = Microsoft.Office.Interop.Excel;

namespace ExcelAiAddin.Interop
{
    public static class UndoManager
    {
        private static readonly Stack<string> _snapshotStack = new Stack<string>();
        private static string _originalWorkbookPath;

        private static string SnapshotDir
        {
            get
            {
                var dir = Path.Combine(
                    Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                    "ExcelAiAddin", "snapshots");
                Directory.CreateDirectory(dir);
                return dir;
            }
        }

        public static bool CanUndo => _snapshotStack.Count > 0;

        public static void SaveBeforePrompt(string rangeAddress)
        {
            try
            {
                var app = GetApp();
                var wb = app.ActiveWorkbook;
                if (wb == null) return;

                _originalWorkbookPath = wb.FullName;
                var snapshotPath = Path.Combine(SnapshotDir,
                    $"snapshot_{DateTime.Now:yyyyMMdd_HHmmss}_{Path.GetFileNameWithoutExtension(wb.Name)}_{Guid.NewGuid():N}.xlsx");

                wb.SaveCopyAs(snapshotPath);
                _snapshotStack.Push(snapshotPath);
            }
            catch (Exception ex)
            {
                Utils.LogManager.Error("[Undo] SaveCopyAs failed", ex);
            }
        }

        public static string Undo()
        {
            if (_snapshotStack.Count == 0)
                return "Nothing to undo";

            try
            {
                var snapshotPath = _snapshotStack.Pop();

                if (!File.Exists(snapshotPath))
                    return "Undo failed: snapshot file not found";

                var app = GetApp();
                var wb = app.ActiveWorkbook;
                if (wb == null) return "Undo failed: no active workbook";

                var currentName = wb.FullName;

                wb.Saved = true;
                wb.Close(false);

                app.Workbooks.Open(snapshotPath);

                try { File.Delete(snapshotPath); } catch { }

                return $"Undone: restored snapshot step. {_snapshotStack.Count} step(s) remaining.";
            }
            catch (Exception ex)
            {
                return $"Undo failed: {ex.Message}";
            }
        }

        private static Excel.Application GetApp()
        {
            try { return global::ExcelAiAddin.Globals.ThisAddIn?.Application; }
            catch { return null; }
        }
    }
}
