using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using Word = Microsoft.Office.Interop.Word;
using Office = Microsoft.Office.Core;
using Microsoft.Office.Tools;

namespace VstoTocNavigation
{
    public partial class ThisAddIn
    {
        private readonly Dictionary<int, WindowPane> windowPanes = new Dictionary<int, WindowPane>();
        private Office.MsoCTPDockPosition paneDockPosition = Office.MsoCTPDockPosition.msoCTPDockPositionRight;
        private int paneWidth = 360;
        private System.Windows.Forms.Timer paneVisibilityTimer;
        private bool synchronizingPanes;
        private bool started;
        private readonly HashSet<Word.Document> documentsToInitialize = new HashSet<Word.Document>();

        private sealed class WindowPane
        {
            public Word.Document Document;
            public NavigationPaneControl Control;
            public CustomTaskPane Pane;
        }

        private void ThisAddIn_Startup(object sender, EventArgs e)
        {
            bool clickOnceInstalled = System.Deployment.Application.ApplicationDeployment.IsNetworkDeployed;
            if (!ShouldStartAddIn(System.Diagnostics.Debugger.IsAttached, clickOnceInstalled))
            {
                PaneFocusDiagnostics.RecordLifecycle("addin_skipped_uninstalled_debug_build_without_debugger");
                return;
            }
            started = true;
            PaneFocusDiagnostics.RecordLifecycle("addin_startup clickOnceInstalled=" + clickOnceInstalled);
            Application.DocumentChange += Application_DocumentChange;
            Application.WindowActivate += Application_WindowActivate;
            Application.DocumentBeforeClose += Application_DocumentBeforeClose;
            Application.DocumentOpen += Application_DocumentOpened;
            Application.WindowSelectionChange += Application_WindowSelectionChange;
            ((Word.ApplicationEvents4_Event)Application).NewDocument += Application_DocumentOpened;
            paneVisibilityTimer = new System.Windows.Forms.Timer { Interval = 1000 };
            paneVisibilityTimer.Tick += (timerSender, args) => SynchronizeWindowPanes();
            paneVisibilityTimer.Start();
            SynchronizeWindowPanes();
            PaneFocusDiagnostics.RecordLifecycle("addin_startup_complete");
        }

        private static bool ShouldStartAddIn(bool debuggerAttached, bool clickOnceInstalled)
        {
#if DEBUG
            // VSTO build registration survives Stop Debugging and subsequent standalone Word launches.
            return debuggerAttached || clickOnceInstalled;
#else
            return true;
#endif
        }

        private void ThisAddIn_Shutdown(object sender, EventArgs e)
        {
            if (!started)
                return;
            started = false;
            Application.DocumentChange -= Application_DocumentChange;
            Application.WindowActivate -= Application_WindowActivate;
            Application.DocumentBeforeClose -= Application_DocumentBeforeClose;
            Application.DocumentOpen -= Application_DocumentOpened;
            Application.WindowSelectionChange -= Application_WindowSelectionChange;
            ((Word.ApplicationEvents4_Event)Application).NewDocument -= Application_DocumentOpened;
            if (paneVisibilityTimer != null)
            {
                paneVisibilityTimer.Stop();
                paneVisibilityTimer.Dispose();
            }
            documentsToInitialize.Clear();
            // VSTO disposes its pane collection before Shutdown.
            windowPanes.Clear();
        }

        private WindowPane EnsurePane(Word.Document document, Word.Window window, bool initialize)
        {
            int handle = window.Hwnd;
            bool visible = false;
            WindowPane entry;
            if (windowPanes.TryGetValue(handle, out entry) && !ReferenceEquals(entry.Document, document))
            {
                RemovePane(handle);
                entry = null;
            }
            if (entry != null)
            {
                bool disposed = entry.Control.IsDisposed;
                try { if (!disposed) visible = entry.Pane.Visible; }
                catch (ObjectDisposedException) { disposed = true; }
                if (disposed)
                {
                    RemovePane(handle);
                    entry = null;
                }
            }
            if (entry == null)
            {
                PaneFocusDiagnostics.RecordLifecycle("pane_create_begin window=" + handle);
                NavigationPaneControl control;
                try { control = new NavigationPaneControl(Application, window); }
                catch (Exception error)
                {
                    PaneFocusDiagnostics.RecordLifecycle("pane_control_failed window=" + handle, error);
                    throw;
                }
                CustomTaskPane pane = null;
                try
                {
                    pane = CustomTaskPanes.Add(control, "TOC / Headings", window);
                    pane.DockPosition = paneDockPosition;
                    pane.Width = paneWidth;
                    pane.DockPositionChanged += (sender, args) =>
                    {
                        paneDockPosition = pane.DockPosition;
                        paneWidth = pane.Width;
                    };
                }
                catch (Exception error)
                {
                    PaneFocusDiagnostics.RecordLifecycle("pane_host_failed window=" + handle, error);
                    if (pane != null)
                    {
                        try { CustomTaskPanes.Remove(pane); }
                        catch (COMException) { }
                        catch (ObjectDisposedException) { }
                    }
                    control.Dispose();
                    throw;
                }
                entry = new WindowPane { Document = document, Control = control, Pane = pane };
                windowPanes.Add(handle, entry);
                initialize = true;
            }

            if (initialize)
                entry.Control.InitializeDocument(document);
            if (!visible)
                entry.Pane.Visible = true;
            if (initialize)
                PaneFocusDiagnostics.RecordLifecycle("pane_visible window=" + handle);
            return entry;
        }

        private void SynchronizeWindowPanes()
        {
            if (synchronizingPanes)
                return;
            synchronizingPanes = true;
            try
            {
                HashSet<int> openHandles = new HashSet<int>();
                List<Word.Window> windows = new List<Word.Window>();
                bool completeWindowList = true;
                try
                {
                    foreach (Word.Window window in Application.Windows)
                        windows.Add(window);
                }
                catch (COMException) { completeWindowList = false; }

                HashSet<Word.Document> initialized = new HashSet<Word.Document>();
                HashSet<Word.Document> failed = new HashSet<Word.Document>();
                foreach (Word.Window window in windows)
                {
                    Word.Document document = null;
                    try
                    {
                        openHandles.Add(window.Hwnd);
                        document = window.Document;
                        // Read-only documents use the same window and pane path.
                        EnsurePane(document, window, documentsToInitialize.Contains(document));
                        initialized.Add(document);
                    }
                    catch (COMException)
                    {
                        if (document != null)
                            failed.Add(document);
                        else
                            completeWindowList = false;
                        // One busy/opening window must not prevent panes in other windows.
                    }
                }
                if (completeWindowList)
                {
                    foreach (int handle in new List<int>(windowPanes.Keys))
                        if (!openHandles.Contains(handle))
                            RemovePane(handle);
                    initialized.ExceptWith(failed);
                    documentsToInitialize.ExceptWith(initialized);
                }
            }
            catch (COMException)
            {
                // Opening windows can temporarily reject calls; the timer retries.
            }
            finally
            {
                synchronizingPanes = false;
            }
        }

        private void RemovePane(int handle)
        {
            WindowPane entry;
            if (!windowPanes.TryGetValue(handle, out entry))
                return;
            windowPanes.Remove(handle);
            try
            {
                CustomTaskPanes.Remove(entry.Pane);
            }
            catch (ObjectDisposedException)
            {
                // Word/VSTO may already have removed a closed window's pane.
            }
            finally
            {
                entry.Control.Dispose();
            }
        }

        private void Application_DocumentChange()
        {
            SynchronizeWindowPanes();
        }

        private void Application_WindowActivate(Word.Document document, Word.Window window)
        {
            if (synchronizingPanes)
                return;
            synchronizingPanes = true;
            try
            {
                // Use the event's window even before Application.Windows has caught up.
                EnsurePane(document, window, documentsToInitialize.Contains(document));
            }
            catch (COMException)
            {
                // The visibility timer retries when Word finishes opening the window.
            }
            finally
            {
                synchronizingPanes = false;
            }
        }

        private void Application_DocumentBeforeClose(Word.Document document, ref bool cancel)
        {
            if (!cancel)
            {
                documentsToInitialize.Remove(document);
                foreach (WindowPane entry in windowPanes.Values)
                    entry.Control.RemoveDocumentCache(document);
            }
        }

        private void Application_DocumentOpened(Word.Document document)
        {
            documentsToInitialize.Add(document);
            SynchronizeWindowPanes();
        }

        private void Application_WindowSelectionChange(Word.Selection selection)
        {
            try
            {
                WindowPane pane;
                if (windowPanes.TryGetValue(Application.ActiveWindow.Hwnd, out pane))
                    pane.Control.DocumentSelectionChanged(selection.Range);
            }
            catch (COMException)
            {
                // The next watcher tick also checks the current selection.
            }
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
