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
        private readonly HashSet<Word.Document> documentsToInitialize = new HashSet<Word.Document>();

        private sealed class WindowPane
        {
            public Word.Document Document;
            public NavigationPaneControl Control;
            public CustomTaskPane Pane;
        }

        private void ThisAddIn_Startup(object sender, EventArgs e)
        {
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
        }

        private void ThisAddIn_Shutdown(object sender, EventArgs e)
        {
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
            WindowPane entry;
            if (windowPanes.TryGetValue(handle, out entry) && !ReferenceEquals(entry.Document, document))
            {
                RemovePane(handle);
                entry = null;
            }
            if (entry == null)
            {
                NavigationPaneControl control = new NavigationPaneControl(Application, window);
                CustomTaskPane pane;
                try
                {
                    pane = CustomTaskPanes.Add(control, "TOC / Headings", window);
                }
                catch
                {
                    control.Dispose();
                    throw;
                }
                pane.DockPosition = paneDockPosition;
                pane.Width = paneWidth;
                entry = new WindowPane { Document = document, Control = control, Pane = pane };
                windowPanes.Add(handle, entry);
                pane.DockPositionChanged += (sender, args) =>
                {
                    paneDockPosition = pane.DockPosition;
                    paneWidth = pane.Width;
                };
                initialize = true;
            }

            if (initialize)
                entry.Control.InitializeDocument(document);
            if (!entry.Pane.Visible)
                entry.Pane.Visible = true;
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
                foreach (Word.Window window in Application.Windows)
                {
                    windows.Add(window);
                    openHandles.Add(window.Hwnd);
                }

                foreach (Word.Window window in windows)
                {
                    Word.Document document = window.Document;
                    // Read-only documents use the same window and pane path.
                    EnsurePane(document, window, documentsToInitialize.Contains(document));
                }
                foreach (int handle in new List<int>(windowPanes.Keys))
                    if (!openHandles.Contains(handle))
                        RemovePane(handle);
                documentsToInitialize.Clear();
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
            SynchronizeWindowPanes();
        }

        private void Application_DocumentBeforeClose(Word.Document document, ref bool cancel)
        {
            if (!cancel)
                foreach (WindowPane entry in windowPanes.Values)
                    entry.Control.RemoveDocumentCache(document);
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
