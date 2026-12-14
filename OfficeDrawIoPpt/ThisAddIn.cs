using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Text;
using System.Threading;
using System.Windows.Forms;
using System.Xml.Linq;
using PowerPoint = Microsoft.Office.Interop.PowerPoint;
using Office = Microsoft.Office.Core;
using Gma.System.MouseKeyHook;
using OfficeDrawIo;
using OfficeDrawIoUtil;

namespace OfficeDrawIoPpt
{
    public partial class ThisAddIn
    {
        private IKeyboardMouseEvents _globalHook;

        public EventHandler SelectionChanged;
        public SynchronizationContext TheWindowsFormsSynchronizationContext { get; private set; }
        public PowerPoint.Shape SelectedShape => GetCurrentSelection().FirstOrDefault();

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

            _globalHook = Hook.AppEvents();
            _globalHook.MouseDownExt += GlobalHook_MouseDownExt;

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
            }
            catch { }
        }

        private void Application_WindowSelectionChange(PowerPoint.Selection sel)
        {
            var handler = SelectionChanged;
            handler?.Invoke(this, EventArgs.Empty);
        }

        private void GlobalHook_MouseDownExt(object sender, MouseEventExtArgs e)
        {
            if (e.Clicks == 2)
            {
                Globals.ThisAddIn.TheWindowsFormsSynchronizationContext.Send(d =>
                {
                    if (SelectedShape != null)
                    {                        
                        EditDiagramShape(SelectedShape);

                        e.Handled = true;
                    }

                }, null);
            }
        }

        private IEnumerable<PowerPoint.Shape> GetCurrentSelection()
        {
            PowerPoint.ShapeRange shapeRange = null;
            try { shapeRange = Application.ActiveWindow.Selection.ShapeRange; } catch { }

            if (shapeRange == null)
                yield return null;

            foreach (PowerPoint.Shape shape in shapeRange)
            {
                if (Util.IsDrawIoShapeTitle(shape.Title))
                    yield return shape;
                
                yield return null;
            }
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

                var shape = AddDiagramShape(newPngFilePath);

                try { File.Delete(newPngFilePath); } catch { }
            }
            catch (Exception m)
            {
                var msg = $"Failed to add Draw.io diagram. Error: {m}.";
                MessageBox.Show(msg, Application.ActiveWindow.Caption, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private PowerPoint.Shape AddDiagramShape(string newPngFilePath, RectangleF? rect = null)
        {
            var slide = (PowerPoint.Slide)Application.ActiveWindow.View.Slide;

            PowerPoint.Shape shape;
            if (rect == null)
                shape = slide.Shapes.AddPicture(newPngFilePath, Office.MsoTriState.msoFalse, Office.MsoTriState.msoCTrue, 
                    0, 0);
            else
                shape = slide.Shapes.AddPicture(newPngFilePath, Office.MsoTriState.msoFalse, Office.MsoTriState.msoCTrue, 
                    rect.Value.Left, rect.Value.Top);

            shape.Title = Util.EncodePngFile(newPngFilePath);
            shape.LockAspectRatio = Office.MsoTriState.msoTrue;

            return shape;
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

                        Trace.WriteLine($"FileNotifyChanged:oldShape.Id: {oldShape.Id}");
                        Trace.WriteLine($"FileNotifyChanged:oldShape dimensions: {oldShape.Left}, {oldShape.Top}");

                        var rect = new RectangleF(oldShape.Left, oldShape.Top, oldShape.Width, oldShape.Height);
                        var rotation = oldShape.Rotation;

                        do
                        {
                            oldShape.Delete();
                            oldShape = FindShape(editId);
                        } while (oldShape != null);

                        var editFilePath = Path.Combine(_userTmpFilesDir, $"{editId}.png");
                        var newShape = AddDiagramShape(editFilePath, rect);
                        newShape.Rotation = rotation;

                        Trace.WriteLine($"FileNotifyChanged:newShape.Id: {newShape.Id}");

                        _editMap.AddOrUpdate(editId, newShape.Id);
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
                    var slide = (PowerPoint.Slide)Application.ActiveWindow.View.Slide;
                    AddLinkedDiagramShapeOnSlide(slide, linkedFilePath, null);
                    _linkedWatcher?.WatchFile(linkedFilePath);
                }
            }
            catch (Exception m)
            {
                var msg = $"Failed to import Draw.io diagram. Error: {m.Message}";
                MessageBox.Show(msg, Application.ActiveWindow.Caption, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private PowerPoint.Shape AddLinkedDiagramShapeOnSlide(PowerPoint.Slide slide, string linkedFilePath, RectangleF? rect)
        {
            var displayPngPath = Util.PrepareDisplayPng(_settings.DrawIoExePath, linkedFilePath, _userTmpFilesDir, out var isTransientPng);
            try
            {
                PowerPoint.Shape shape;
                if (rect == null)
                {
                    shape = slide.Shapes.AddPicture(displayPngPath, Office.MsoTriState.msoFalse, Office.MsoTriState.msoCTrue, 0, 0);
                }
                else
                {
                    shape = slide.Shapes.AddPicture(displayPngPath, Office.MsoTriState.msoFalse, Office.MsoTriState.msoCTrue,
                        rect.Value.Left, rect.Value.Top);
                    shape.LockAspectRatio = Office.MsoTriState.msoTrue;
                    shape.Width = rect.Value.Width;
                }

                shape.Title = Util.EncodeLinkedFile(linkedFilePath);
                shape.LockAspectRatio = Office.MsoTriState.msoTrue;
                return shape;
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

                if (Application.ActivePresentation == null || !File.Exists(linkedFilePath))
                    return;

                var normalizedTarget = Path.GetFullPath(linkedFilePath);
                var matches = new List<Tuple<PowerPoint.Slide, PowerPoint.Shape>>();
                foreach (PowerPoint.Slide slide in Application.ActivePresentation.Slides)
                {
                    foreach (PowerPoint.Shape shape in slide.Shapes)
                    {
                        if (Util.IsLinkedPayload(shape.Title))
                        {
                            try
                            {
                                var shapePath = Path.GetFullPath(Util.DecodeLinkedFile(shape.Title));
                                if (string.Equals(shapePath, normalizedTarget, StringComparison.OrdinalIgnoreCase))
                                    matches.Add(Tuple.Create(slide, shape));
                            }
                            catch { }
                        }
                    }
                }

                foreach (var match in matches)
                {
                    var slide = match.Item1;
                    var oldShape = match.Item2;
                    var rect = new RectangleF(oldShape.Left, oldShape.Top, oldShape.Width, oldShape.Height);
                    var rotation = oldShape.Rotation;

                    oldShape.Delete();
                    var newShape = AddLinkedDiagramShapeOnSlide(slide, normalizedTarget, rect);
                    newShape.Rotation = rotation;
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

        private void EditLinkedDiagramShape(PowerPoint.Shape shape)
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

        public void EditDiagramShape(PowerPoint.Shape shape)
        {
            if (Util.IsLinkedPayload(shape.Title))
            {
                EditLinkedDiagramShape(shape);
                return;
            }

            Trace.WriteLine($"EditDiagramShape: Id: {shape.Id}");

            if (!_editMap.TryGetBySecond(shape.Id, out var editFileId))
            {
                editFileId = Guid.NewGuid();
                _editMap.AddOrUpdate(editFileId, shape.Id);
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

        private PowerPoint.Shape FindShape(Guid editId)
        {
            if (!_editMap.TryGetByFirst(editId, out var id))
                return null;

            return FindShapeById(id);
        }

        private PowerPoint.Shape FindShapeById(int id)
        {
            foreach (PowerPoint.Slide slide in Application.ActivePresentation.Slides)
            {
                foreach (PowerPoint.Shape shape in slide.Shapes)
                {
                    if (shape.Id == id)
                        return shape;
                }
            }

            return null;
        }

        private void HousekeepEditMap()
        {
            foreach (var anchorId in _editMap.SecondKeys.ToList())
            {
                if (FindShapeById(anchorId) == null)
                {
                    _editMap.TryRemoveBySecond(anchorId, out var editFileId);

                    var editFilePath = Path.Combine(_userTmpFilesDir, $"{editFileId}.png");
                    try
                    {
                        Trace.WriteLine($"HousekeepEditMap: Deleting {editFilePath}");
                        File.Delete(editFilePath);
                    }
                    catch { }
                }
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

        private static void OnFileChanged(object source, FileSystemEventArgs e)
        {
            var id = Path.GetFileNameWithoutExtension(e.FullPath);

            Globals.ThisAddIn.TheWindowsFormsSynchronizationContext.Send(d =>
            {
                using (new ScopedCursor(Cursors.WaitCursor))
                    Globals.ThisAddIn.FileNotifyChanged(id);

            }, null);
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
            this.Startup += new System.EventHandler(ThisAddIn_Startup);
            this.Shutdown += new System.EventHandler(ThisAddIn_Shutdown);
        }
        
        #endregion
    }
}
