using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Diagnostics;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;
using System.Xml;
using System.Xml.Linq;
using OfficeDrawIo;
using OfficeDrawIoUtil;
using Word = Microsoft.Office.Interop.Word;

namespace OfficeDrawIoWord
{
    public partial class ThisAddIn
    {
        public EventHandler SelectionChanged;
        public SynchronizationContext TheWindowsFormsSynchronizationContext { get; private set; }
        public ShapeHolder SelectedShape => GetCurrentSelection().FirstOrDefault();

        private string _userTmpFilesDir;
        private SettingsAdapter _settings;
        private SettingsForm _sf;
        private FileSystemWatcher _watcher;
        private LinkedFileWatcher _linkedWatcher;
        private readonly BiDictionary<Guid, int> _editMap = new BiDictionary<Guid, int>();
        private readonly object _notifyChangedLockObj = new object();

        private void ThisAddIn_Startup(object sender, System.EventArgs e)
        {
#if DEBUG
            Trace.Listeners.Clear();
            Trace.Listeners.Add(new OfficeDrawIo.TraceListener());
#endif

            Trace.WriteLine("ThisAddIn_Startup()");

            _userTmpFilesDir = Path.Combine(Path.GetTempPath(), $"OfficeDrawIo.{Process.GetCurrentProcess().Id}");
            Trace.WriteLine(_userTmpFilesDir);
            _settings = new SettingsAdapter();
            _sf = new SettingsForm(_settings, () => Properties.Settings.Default.Reset());

            TheWindowsFormsSynchronizationContext = SynchronizationContext.Current ?? new WindowsFormsSynchronizationContext();            

            if (!Directory.Exists(_userTmpFilesDir))
                Directory.CreateDirectory(_userTmpFilesDir);

            Application.WindowBeforeDoubleClick += Application_WindowBeforeDoubleClick;
            Application.WindowSelectionChange += Application_WindowSelectionChange;

            EnsureStartFileWatcher();
            _linkedWatcher = new LinkedFileWatcher(OnLinkedFileChanged);
        }

        private void ThisAddIn_Shutdown(object sender, System.EventArgs e)
        {
            EnsureStopFileWatcher();
            _linkedWatcher?.Dispose();
            _linkedWatcher = null;

            try 
            {
                Trace.WriteLine($"ThisAddIn_Shutdown: Deleting {_userTmpFilesDir}");
                Directory.Delete(_userTmpFilesDir, true); 
            } catch { }
        }

        private void Application_WindowSelectionChange(Word.Selection sel)
        {
            var handler = SelectionChanged;
            handler?.Invoke(this, EventArgs.Empty);
        }

        private IEnumerable<ShapeHolder> GetCurrentSelection()
        {
            foreach (Word.InlineShape shape in ActiveDocument.InlineShapes)
            {
                if (shape.Range.InRange(Application.Selection.Range) 
                    && Util.IsDrawIoShapeTitle(shape.Title))
                {
                    yield return new ShapeHolder(shape);
                }
            }

            foreach (Word.Shape shape in Application.Selection.ShapeRange)
            {
                if (Util.IsDrawIoShapeTitle(shape.Title))
                    yield return new ShapeHolder(shape);
            }
        }

        private void Application_WindowBeforeDoubleClick(Word.Selection sel, ref bool cancel)
        {
            if (SelectedShape != null)
            {
                EditDiagramShape(SelectedShape);
                cancel = true;
            }
        }

        private ShapeHolder FindShape(Guid editId)
        {
            if (!_editMap.TryGetByFirst(editId, out var anchorId))
                return null;

            return FindShapeByAnchorId(anchorId);
        }

        private ShapeHolder FindShapeByAnchorId(int anchorId)
        {
            foreach (Word.InlineShape shape in ActiveDocument.InlineShapes)
                if (shape.AnchorID == anchorId)
                    return new ShapeHolder(shape);

            foreach (Word.Shape shape in ActiveDocument.Shapes)
                if (shape.AnchorID == anchorId)
                    return new ShapeHolder(shape);

            return null;
        }

        private void HousekeepEditMap()
        {
            foreach (var anchorId in _editMap.SecondKeys.ToList())
            {
                if (FindShapeByAnchorId(anchorId) == null)
                {
                    _editMap.TryRemoveBySecond(anchorId, out var editFileId);

                    var editFilePath = Path.Combine(_userTmpFilesDir, $"{editFileId}.png");
                    try 
                    {
                        Trace.WriteLine($"HousekeepEditMap: Deleting {editFilePath}");
                        File.Delete(editFilePath);
                    } catch { }
                }
            }
        }

        public void ImportDiagramOnDocument()
        {
            if (!ValidateDependencies())
                return;

            var linkedFilePath = Util.PromptSelectDrawIoFile("Import Draw.io File");
            if (linkedFilePath == null)
                return;

            try
            {
                using (new ScopedCursor(Cursors.WaitCursor))
                {
                    AddLinkedDiagramInlineShape(linkedFilePath, null, null);
                    _linkedWatcher?.WatchFile(linkedFilePath);
                }
            }
            catch (Exception m)
            {
                var msg = $"Failed to import Draw.io diagram. Error: {m.Message}";
                MessageBox.Show(msg, Application.ActiveWindow.Caption, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private ShapeHolder AddLinkedDiagramInlineShape(string linkedFilePath, Word.Range range, float? width)
        {
            if (range == null)
                range = ActiveDocument.Application.Selection.Range;

            var displayPngPath = Util.PrepareDisplayPng(_settings.DrawIoExePath, linkedFilePath, _userTmpFilesDir, out var isTransientPng);
            try
            {
                var shape = ActiveDocument.InlineShapes.AddPicture(FileName: displayPngPath, Range: range);
                shape.Title = Util.EncodeLinkedFile(linkedFilePath);
                shape.LockAspectRatio = Microsoft.Office.Core.MsoTriState.msoTrue;
                if (width.HasValue)
                    shape.Width = width.Value;
                return new ShapeHolder(shape);
            }
            finally
            {
                if (isTransientPng)
                {
                    try { File.Delete(displayPngPath); } catch { }
                }
            }
        }

        private ShapeHolder AddLinkedDiagramShape(string linkedFilePath, RectangleF rect)
        {
            var displayPngPath = Util.PrepareDisplayPng(_settings.DrawIoExePath, linkedFilePath, _userTmpFilesDir, out var isTransientPng);
            try
            {
                var shape = ActiveDocument.Shapes.AddPicture(FileName: displayPngPath, Left: rect.Left, Top: rect.Top);
                shape.Title = Util.EncodeLinkedFile(linkedFilePath);
                shape.LockAspectRatio = Microsoft.Office.Core.MsoTriState.msoTrue;
                shape.Width = rect.Width;
                return new ShapeHolder(shape);
            }
            finally
            {
                if (isTransientPng)
                {
                    try { File.Delete(displayPngPath); } catch { }
                }
            }
        }

        private void OnLinkedFileChanged(string linkedFilePath)
        {
            TheWindowsFormsSynchronizationContext.Send(d =>
            {
                using (new ScopedCursor(Cursors.WaitCursor))
                    LinkedFileNotifyChanged(linkedFilePath);
            }, null);
        }

        public void LinkedFileNotifyChanged(string linkedFilePath)
        {
            var lockTaken = false;
            try
            {
                Monitor.TryEnter(_notifyChangedLockObj, ref lockTaken);
                if (!lockTaken)
                    return;

                if (ActiveDocument == null || !File.Exists(linkedFilePath))
                    return;

                var normalizedTarget = Path.GetFullPath(linkedFilePath);

                var inlineMatches = new List<Word.InlineShape>();
                foreach (Word.InlineShape shape in ActiveDocument.InlineShapes)
                {
                    if (Util.IsLinkedPayload(shape.Title))
                    {
                        try
                        {
                            var shapePath = Path.GetFullPath(Util.DecodeLinkedFile(shape.Title));
                            if (string.Equals(shapePath, normalizedTarget, StringComparison.OrdinalIgnoreCase))
                                inlineMatches.Add(shape);
                        }
                        catch { }
                    }
                }

                foreach (var oldShape in inlineMatches)
                {
                    var range = oldShape.Range;
                    var width = oldShape.Width;
                    oldShape.Delete();
                    AddLinkedDiagramInlineShape(normalizedTarget, range, width);
                }

                var floatingMatches = new List<Word.Shape>();
                foreach (Word.Shape shape in ActiveDocument.Shapes)
                {
                    if (Util.IsLinkedPayload(shape.Title))
                    {
                        try
                        {
                            var shapePath = Path.GetFullPath(Util.DecodeLinkedFile(shape.Title));
                            if (string.Equals(shapePath, normalizedTarget, StringComparison.OrdinalIgnoreCase))
                                floatingMatches.Add(shape);
                        }
                        catch { }
                    }
                }

                foreach (var oldShape in floatingMatches)
                {
                    var rect = new RectangleF(oldShape.Left, oldShape.Top, oldShape.Width, oldShape.Height);
                    var rotation = oldShape.Rotation;
                    oldShape.Delete();
                    var newShape = AddLinkedDiagramShape(normalizedTarget, rect);
                    newShape.Shape.Rotation = rotation;
                }
            }
            catch (Exception m)
            {
                MessageBox.Show($"Something went wrong while refreshing linked Draw.io diagram.\r\nError details:\r\n{m.Message}",
                    Application.ActiveWindow.Caption, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (lockTaken)
                    Monitor.Exit(_notifyChangedLockObj);
            }
        }

        private void EditLinkedDiagramShape(ShapeHolder shape)
        {
            if (!ValidateDependencies())
                return;

            var linkedFilePath = Util.DecodeLinkedFile(shape.Title);
            if (!File.Exists(linkedFilePath))
            {
                MessageBox.Show($"Linked Draw.io file not found:\r\n{linkedFilePath}",
                    Application.ActiveWindow.Caption, MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }

            _linkedWatcher?.WatchFile(linkedFilePath);

            var wnd = NativeWindowHelper.FindWindow($"{Path.GetFileName(linkedFilePath)} - draw.io");
            if (wnd != IntPtr.Zero)
            {
                NativeWindowHelper.RestoreFromMinimized(wnd);
                NativeWindowHelper.SetForegroundWindow(wnd);
                return;
            }

            try
            {
                var process = new Process();
                process.StartInfo.FileName = _settings.DrawIoExePath;
                process.StartInfo.Arguments = $"\"{linkedFilePath}\"";
                process.StartInfo.WindowStyle = ProcessWindowStyle.Maximized;
                process.Start();
            }
            catch (Exception m)
            {
                var msg = $"Failed to start Draw.io Desktop application for file {linkedFilePath}. Error: {m}.";
                MessageBox.Show(msg, Application.ActiveWindow.Caption, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        public void EditDiagramShape(ShapeHolder shape)
        {
            if (Util.IsLinkedPayload(shape.Title))
            {
                EditLinkedDiagramShape(shape);
                return;
            }

            Trace.WriteLine($"EditDiagramShape: AnchorID: {shape.AnchorID}");
            if (shape.AnchorID == 0)
                return;

            if (!_editMap.TryGetBySecond(shape.AnchorID, out var editFileId))
            {
                editFileId = Guid.NewGuid();
                _editMap.AddOrUpdate(editFileId, shape.AnchorID);
            }

            var wnd = NativeWindowHelper.FindWindow($"{editFileId}.png - draw.io");
            if (wnd != IntPtr.Zero)
            {
                NativeWindowHelper.RestoreFromMinimized(wnd);
                NativeWindowHelper.SetForegroundWindow(wnd);

                return;
            }

            var editFilePath = Path.Combine(_userTmpFilesDir, $"{editFileId}.png");

            try
            {
                var pngBytes = Util.DecodePngFile(shape.Title);
                File.WriteAllBytes(editFilePath, pngBytes);

                var process = new Process();
                process.StartInfo.FileName = _settings.DrawIoExePath;
                process.StartInfo.Arguments = editFilePath;
                process.StartInfo.WindowStyle = ProcessWindowStyle.Maximized;

                process.Start();
            }
            catch (Exception m)
            {
                var msg = $"Failed to start Draw.io Desktop application for file {editFilePath}. Error: {m}.";
                MessageBox.Show(msg, Application.ActiveWindow.Caption, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        public void FileNotifyChanged(string id)
        {
            Trace.WriteLine($"FileNotifyChanged({id})");

            var lockTaken = false;
            try
            {
                Monitor.TryEnter(Globals.ThisAddIn._notifyChangedLockObj, ref lockTaken);

                if (lockTaken)
                {

                    if (!Guid.TryParse(id, out var editId))
                        return;

                    try
                    {
                        var oldShape = FindShape(editId);
                        if (oldShape == null)
                            return;

                        Trace.WriteLine($"FileNotifyChanged:oldShape.AnchorID: {oldShape.AnchorID}");

                        var editFilePath = Path.Combine(_userTmpFilesDir, $"{id}.png");
                        ShapeHolder newShape;
                        if (oldShape.IsInlineShape)
                        {
                            var range = oldShape.InlineShape.Range;
                            oldShape.Delete();
                            newShape = AddDiagramInlineShape(editFilePath, range);
                        }
                        else
                        {
                            var rect = new RectangleF(oldShape.Shape.Left, oldShape.Shape.Top, oldShape.Shape.Width, oldShape.Shape.Height);
                            var rotation = oldShape.Shape.Rotation;

                            oldShape.Delete();
                            newShape = AddDiagramShape(editFilePath, rect);
                            newShape.Shape.Rotation = rotation;
                        }

                        Trace.WriteLine($"FileNotifyChanged:newShape.AnchorID: {newShape.AnchorID}");

                        _editMap.AddOrUpdate(editId, newShape.AnchorID);
                    }
                    catch (Exception m)
                    {
                        MessageBox.Show($"Something went wrong while updating the the Draw.io diagram.\r\nError details:\r\n{m}",
                                    Application.ActiveWindow.Caption, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    }
                }
            }
            finally
            {
                if (lockTaken)
                    Monitor.Exit(_notifyChangedLockObj);
            }
        }

        private ShapeHolder AddDiagramInlineShape(string newPngFilePath, Word.Range range)
        {
            if (range == null)
                range = ActiveDocument.Application.Selection.Range;
            
            var shape = ActiveDocument.InlineShapes.AddPicture(FileName: newPngFilePath, Range: range);
            shape.Title = Util.EncodePngFile(newPngFilePath);
            shape.LockAspectRatio = Microsoft.Office.Core.MsoTriState.msoTrue;

            return new ShapeHolder(shape);
        }

        private ShapeHolder AddDiagramShape(string newPngFilePath, RectangleF rect)
        {
            var shape = ActiveDocument.Shapes.AddPicture(FileName: newPngFilePath, Left: rect.Left, Top: rect.Top);
            shape.Title = Util.EncodePngFile(newPngFilePath);
            shape.LockAspectRatio = Microsoft.Office.Core.MsoTriState.msoTrue;

            return new ShapeHolder(shape);
        }

        public void AddDiagramOnDocument()
        {            
            if (!ValidateDependencies())
                return;

            HousekeepEditMap();

            try
            {
                var newPngData = Helpers.LoadBinaryResource(Assembly.GetExecutingAssembly(), "Resources.new.png");
                var newPngFileName = "new.png";
                var newPngFilePath = Path.Combine(_userTmpFilesDir, newPngFileName);
                File.WriteAllBytes(newPngFilePath, newPngData);

                var shape = AddDiagramInlineShape(newPngFilePath, null);

                try { File.Delete(newPngFilePath); } catch { }
            }
            catch (Exception m)
            {
                var msg = $"Failed to add Draw.io diagram. Error: {m}.";
                MessageBox.Show(msg, Application.ActiveWindow.Caption, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        public void ExportDrawIoDiagram()
        {
            Trace.WriteLine("ExportDrawIoDiagram()");

            var sels = GetCurrentSelection().ToList();
            if (sels.Count == 0)
                return; // Nothing selected

            var dlg = new FolderBrowserDialog();
            if (dlg.ShowDialog() != DialogResult.OK) 
                return;

            try
            {
                var index = 1;
                foreach (var shape in sels)
                {
                    if (Util.IsLinkedPayload(shape.Title))
                    {
                        var srcPath = Util.DecodeLinkedFile(shape.Title);
                        if (File.Exists(srcPath))
                            File.Copy(srcPath, Path.Combine(dlg.SelectedPath, Path.GetFileName(srcPath)), true);
                    }
                    else
                    {
                        var filePath = Path.Combine(dlg.SelectedPath, $"{index++}.drawio.png");
                        var pngBytes = Util.DecodePngFile(shape.Title);
                        File.WriteAllBytes(filePath, pngBytes);
                    }
                }
            }
            catch (Exception m)
            {
                MessageBox.Show($@"Failed to export Draw.io document: {m.Message}.",
                    Application.ActiveWindow.Caption, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        public void Settings()
        {
            if (_sf.ShowDialog() == DialogResult.OK)
                _settings.Save();
        }

        public void About()
        {
            var dlg = new AboutBox();
            dlg.ShowDialog();
        }

        private Microsoft.Office.Tools.Word.Document ActiveDocument
        {
            get
            {
                if (Application.ActiveDocument == null)
                    return null;
                try
                {
                    return Globals.Factory.GetVstoObject(Application.ActiveDocument);
                }
                catch
                {
                }

                return null;
            }
        }        

        private void EnsureStartFileWatcher()
        {
            if (_watcher != null)
                return;

            _watcher = new FileSystemWatcher(_userTmpFilesDir);
            _watcher.NotifyFilter = NotifyFilters.LastAccess | NotifyFilters.LastWrite | NotifyFilters.FileName | NotifyFilters.DirectoryName;
            _watcher.Filter = "*.png";
            _watcher.IncludeSubdirectories = false;

            _watcher.Changed += OnFileChanged;

            _watcher.EnableRaisingEvents = true;
        }

        private void EnsureStopFileWatcher()
        {
            _watcher?.Dispose();
            _watcher = null;
        }

        private static void OnFileChanged(object source, FileSystemEventArgs e)
        {
            var id = Path.GetFileNameWithoutExtension(e.FullPath);

            Globals.ThisAddIn.TheWindowsFormsSynchronizationContext.Send(d =>
            {
                using (new ScopedCursor(Cursors.WaitCursor))
                    Globals.ThisAddIn.FileNotifyChanged(id);

            }, null);
        }  

        private bool ValidateDependencies()
        {
            if (!File.Exists(_settings.DrawIoExePath))
            {
                MessageBox.Show($"Draw.io Desktop not found. Please download and install it from {Properties.Settings.Default.DrawIoUrl}. If you believe it is installed, then please check the Add-In settings.",
                    Application.ActiveWindow.Caption, MessageBoxButtons.OK, MessageBoxIcon.Error);

                Process.Start(Properties.Settings.Default.DrawIoUrl);

                return false;
            }

            return true;
        }

#region VSTO generated code

        /// <summary>
        /// Required method for Designer support - do not modify
        /// the contents of this method with the code editor.
        /// </summary>
        private void InternalStartup()
        {
            this.Startup += ThisAddIn_Startup;
            this.Shutdown += ThisAddIn_Shutdown;
        }
        
#endregion
    }
}
