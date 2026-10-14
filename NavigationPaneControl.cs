using System.Windows.Forms;
using System.Windows.Forms.Integration;
using Word = Microsoft.Office.Interop.Word;

namespace VstoTocNavigation
{
    // VSTO requires a WinForms control; all task pane UI lives in the WPF view.
    public sealed class NavigationPaneControl : UserControl
    {
        private readonly NavigationPaneView view;
        private readonly ElementHost host;

        public NavigationPaneControl(Word.Application wordApplication)
            : this(wordApplication, null)
        {
        }

        public NavigationPaneControl(Word.Application wordApplication, Word.Window wordWindow)
        {
            view = new NavigationPaneView(wordApplication, wordWindow);
            host = new ElementHost
            {
                Dock = DockStyle.Fill,
                BackColorTransparent = false,
                Child = view
            };
            Controls.Add(host);
            view.PaneFocusRequested += (sender, args) =>
            {
                if (!IsDisposed && !host.IsDisposed)
                {
                    ActiveControl = host;
                    host.Select();
                    bool focused = host.Focus();
                    PaneFocusDiagnostics.Record(view, "host_focus=" + focused);
                }
            };
        }

        public void RefreshTree()
        {
            if (!IsDisposed)
                view.RefreshTree();
        }

        public void RemoveDocumentCache(Word.Document document)
        {
            view.RemoveDocumentCache(document);
        }

        public void DocumentSelectionChanged(Word.Range range)
        {
            if (!IsDisposed)
            {
                view.TrackHeadingEditRange(range);
                view.SynchronizeDocumentSelection(range);
            }
        }

        public void InitializeDocument(Word.Document document)
        {
            if (!IsDisposed)
                view.InitializeDocument(document);
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
                view.StopWatchingDocument();
            base.Dispose(disposing);
        }
    }
}
