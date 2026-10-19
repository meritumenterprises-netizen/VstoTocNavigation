using System;
using System.Collections.Generic;
using System.IO;
using System.Diagnostics;
using System.Globalization;
using System.Threading;
using System.Threading.Tasks;
using System.Runtime.InteropServices;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Documents;
using System.Windows.Input;
using System.Windows.Interop;
using System.Windows.Media;
using System.Windows.Threading;
using Word = Microsoft.Office.Interop.Word;

namespace VstoTocNavigation
{
    public partial class NavigationPaneView : UserControl
    {
        private readonly Word.Application wordApplication;
        private readonly Word.Window wordWindow;
        private readonly List<TreeViewItem> nodes = new List<TreeViewItem>();
        private readonly DispatcherTimer documentRefreshTimer;
        private readonly DispatcherTimer headingRebuildTimer;
        private readonly DispatcherTimer headingCountdownTimer;
        private bool headingChangesPending;
        private DateTime headingRebuildDueUtc;
        private CancellationTokenSource headingRebuildCancellation;
        private bool scrollPending;
        private int focusRequestVersion;
        private int highlightVersion;
        private bool highlightRequestPending;
        private bool highlightScrollRequested;
        private HwndSource diagnosticSource;
        private Word.Document displayedDocument;
        private bool displayedHeadings;
        private CancellationTokenSource refreshCancellation;
        private bool renderIncomplete;
        private bool stopped;
        private bool refreshRequestPending;
        private bool forceRefreshRequested;
        private Word.Document scanningDocument;
        private bool scanningHeadings;
        private int displayedTocCount;
        private CancellationTokenSource monitorCancellation;
        private readonly Dictionary<Word.Document, NavigationTreeCache> headingCaches = new Dictionary<Word.Document, NavigationTreeCache>();
        private readonly Dictionary<Word.Document, NavigationTreeCache> tocCaches = new Dictionary<Word.Document, NavigationTreeCache>();
        private Word.Document contextDocument;
        private bool hasDocumentContext;
        private List<TocRangeSnapshot> tocRangeSnapshots = new List<TocRangeSnapshot>();
        private readonly List<Word.Range> headingEditRanges = new List<Word.Range>();
        private string[] headingStyleNames;
        private Word.Range pendingDocumentSelection;
        private Word.Document pendingSelectionDocument;
        private bool documentSelectionSyncPending;
        private bool pendingSelectionHeadings;
        private bool navigatingToEntry;
        private string cacheDirectory = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "VstoTocNavigation");

        private sealed class TocRangeSnapshot
        {
            public string Text;
        }

        private sealed class TocTreeSnapshot
        {
            public List<NavigationEntry> Entries = new List<NavigationEntry>();
            public List<TocRangeSnapshot> Ranges = new List<TocRangeSnapshot>();
        }

        private sealed class NavigationTreeCache
        {
            public Word.Document Document;
            public bool Headings;
            public int TocCount;
            public List<TocRangeSnapshot> TocSnapshots;
            public List<TreeViewItem> Roots;
            public List<TreeViewItem> Nodes;
            public double ScrollOffset;
            public string SearchText;
            public TreeViewItem SelectedNode;
        }

        public NavigationPaneView(Word.Application wordApplication)
            : this(wordApplication, null)
        {
        }

        public NavigationPaneView(Word.Application wordApplication, Word.Window wordWindow)
        {
            this.wordApplication = wordApplication;
            this.wordWindow = wordWindow;
            InitializeComponent();
            documentRefreshTimer = new DispatcherTimer(DispatcherPriority.Background, Dispatcher)
            {
                Interval = TimeSpan.FromMilliseconds(750)
            };
            documentRefreshTimer.Tick += DocumentRefreshTimer_Tick;
            headingRebuildTimer = new DispatcherTimer(DispatcherPriority.Background, Dispatcher);
            headingRebuildTimer.Tick += HeadingRebuildTimer_Tick;
            headingCountdownTimer = new DispatcherTimer(DispatcherPriority.Background, Dispatcher)
            {
                Interval = TimeSpan.FromSeconds(1)
            };
            headingCountdownTimer.Tick += HeadingCountdownTimer_Tick;
            UpdateRebuildCountdown();
            Loaded += (sender, args) =>
            {
                PaneFocusDiagnostics.Record(this, "pane_loaded");
                diagnosticSource = PresentationSource.FromVisual(this) as HwndSource;
                diagnosticSource?.AddHook(DiagnosticWindowProc);
                UpdateDocumentWatcher();
                RefreshTree();
                QueueScrollToFirstMatch();
            };
            Unloaded += (sender, args) =>
            {
                if (diagnosticSource != null && !diagnosticSource.IsDisposed)
                    diagnosticSource.RemoveHook(DiagnosticWindowProc);
                diagnosticSource = null;
                documentRefreshTimer.Stop();
                CancelRefresh();
            };
            IsVisibleChanged += (sender, args) => UpdateDocumentWatcher();
            PreviewMouseDown += (sender, args) =>
            {
                focusRequestVersion++;
                PaneFocusDiagnostics.Record(this, "mouse_down source=" + args.OriginalSource.GetType().Name);
            };
            PreviewKeyDown += (sender, args) =>
            {
                focusRequestVersion++;
                PaneFocusDiagnostics.Record(this, "wpf_key_down readOnly=" + SearchTextBox.IsReadOnly);
            };
            PreviewTextInput += (sender, args) => PaneFocusDiagnostics.Record(this, "wpf_text_input");
        }

        public void RefreshTree()
        {
            QueueRefresh(false);
        }

        private IntPtr DiagnosticWindowProc(IntPtr window, int message, IntPtr wParam, IntPtr lParam, ref bool handled)
        {
            string category = null;
            switch (message)
            {
                case 0x0100: category = "native_key_down"; break;
                case 0x0101: category = "native_key_up"; break;
                case 0x0102: category = "native_char"; break;
                case 0x0104: category = "native_sys_key_down"; break;
                case 0x0106: category = "native_sys_char"; break;
                case 0x010D: category = "native_ime_start"; break;
                case 0x010E: category = "native_ime_end"; break;
                case 0x010F: category = "native_ime_composition"; break;
            }
            if (category != null)
                PaneFocusDiagnostics.Record(this, category);
            return IntPtr.Zero;
        }

        public void InitializeDocument(Word.Document document)
        {
            if (stopped || (hasDocumentContext && ReferenceEquals(document, contextDocument)))
                return;
            headingCaches.Clear();
            tocCaches.Clear();
            ResetDocumentState();
            contextDocument = document;
            hasDocumentContext = true;
            QueueRefresh(false);
        }

        private void ResetDocumentState()
        {
            CancelRefresh();
            ClearHeadingChanges();
            refreshCancellation = null;
            monitorCancellation = null;
            ClearDisplayedTree();
            nodes.Clear();
            displayedDocument = null;
            scanningDocument = null;
            displayedTocCount = 0;
            tocRangeSnapshots = new List<TocRangeSnapshot>();
            headingEditRanges.Clear();
            headingStyleNames = null;
            pendingDocumentSelection = null;
            pendingSelectionDocument = null;
            displayedHeadings = false;
            scanningHeadings = false;
            renderIncomplete = false;
            ScanProgress.Value = 0;
            ScanPercentage.Text = "0%";
            ScanStatus.Visibility = Visibility.Collapsed;
        }

        private void QueueRefresh(bool force)
        {
            if (ResultsTree == null || stopped)
                return;
            forceRefreshRequested |= force;
            if (refreshRequestPending)
                return;
            refreshRequestPending = true;
            // Merge opening, Loaded, DocumentChange, and WindowActivate notifications.
            Dispatcher.BeginInvoke(DispatcherPriority.Background, new Action(ProcessRefreshRequest));
        }

        private void ProcessRefreshRequest()
        {
            refreshRequestPending = false;
            bool force = forceRefreshRequested;
            forceRefreshRequested = false;
            if (stopped)
                return;
            Word.Document document = GetActiveDocument();
            if (!hasDocumentContext || !ReferenceEquals(document, contextDocument))
            {
                SaveDisplayedTreeCache();
                ResetDocumentState();
                contextDocument = document;
                hasDocumentContext = true;
            }
            bool headings = ModeSwitch.IsChecked == true;
            if (!force && refreshCancellation != null && ReferenceEquals(document, scanningDocument) && headings == scanningHeadings)
                return;
            if (!force && refreshCancellation == null && !renderIncomplete && ReferenceEquals(document, displayedDocument) && headings == displayedHeadings)
                return;
            SaveDisplayedTreeCache();
            CancelRefresh();
            NavigationTreeCache cached;
            Dictionary<Word.Document, NavigationTreeCache> caches = headings ? headingCaches : tocCaches;
            if (!force && document != null && caches.TryGetValue(document, out cached))
            {
                refreshCancellation = null;
                RestoreTreeCache(cached);
                return;
            }
            CancellationTokenSource cancellation = new CancellationTokenSource();
            refreshCancellation = cancellation;
            scanningDocument = document;
            scanningHeadings = headings;
            UpdateRebuildButton();
            SetScanProgress("Scanning document", 0);
            RunRefresh(cancellation, document, headings, force);
        }

        private async void RunRefresh(CancellationTokenSource cancellation, Word.Document document, bool headings, bool force)
        {
            CancellationToken token = cancellation.Token;
            try
            {
                token.ThrowIfCancellationRequested();
                if (document == null)
                {
                    ClearDisplayedTree();
                    nodes.Clear();
                    displayedDocument = null;
                    renderIncomplete = false;
                    ResultsTree.Items.Add(new TreeViewItem { Header = "No active Word document" });
                    return;
                }

                NavigationTreeCache stored = force ? null : await LoadStoredTreeAsync(document, headings, token);
                if (stored != null)
                {
                    (headings ? headingCaches : tocCaches)[document] = stored;
                    RestoreTreeCache(stored);
                    await InitializeTreeCachesAsync(document, token, true);
                    return;
                }

                if (!headings && document.TablesOfContents.Count == 0)
                {
                    ShowNoTableOfContents(document);
                    await SaveStoredTreeAsync(tocCaches[document], token);
                    await InitializeTreeCachesAsync(document, token, true);
                    return;
                }

                List<NavigationEntry> entries = await GetEntriesAsync(document, headings, token);
                token.ThrowIfCancellationRequested();
                SetScanProgress("Building tree", 100);
                if (!renderIncomplete && ReferenceEquals(document, displayedDocument) && headings == displayedHeadings)
                    await SynchronizeEntriesAsync(entries, token);
                else
                    await RenderEntriesAsync(entries, token);
                token.ThrowIfCancellationRequested();
                displayedDocument = document;
                displayedHeadings = headings;
                displayedTocCount = headings ? 0 : document.TablesOfContents.Count;
                SaveDisplayedTreeCache();
                await SaveStoredTreeAsync((headings ? headingCaches : tocCaches)[document], token);
                if (headings)
                    ClearHeadingChanges();
                await InitializeTreeCachesAsync(document, token, true);
            }
            catch (OperationCanceledException)
            {
                // The user changed mode/documents or closed the pane.
            }
            catch (COMException)
            {
                // Word may be updating a field; the next watcher tick retries.
            }
            finally
            {
                if (ReferenceEquals(refreshCancellation, cancellation))
                {
                    refreshCancellation = null;
                    ScanStatus.Visibility = Visibility.Collapsed;
                    QueueDocumentSelectionSync();
                    UpdateRebuildButton();
                    if (headingChangesPending && !headingRebuildTimer.IsEnabled)
                        ScheduleHeadingRebuild();
                }
                cancellation.Dispose();
            }
        }

        private void CancelRefresh()
        {
            if (refreshCancellation != null)
                refreshCancellation.Cancel();
            if (monitorCancellation != null)
                monitorCancellation.Cancel();
            if (headingRebuildCancellation != null)
                headingRebuildCancellation.Cancel();
        }

        private async Task InitializeTreeCachesAsync(Word.Document document, CancellationToken token, bool reportProgress)
        {
            foreach (bool headings in new[] { false, true })
            {
                token.ThrowIfCancellationRequested();
                Dictionary<Word.Document, NavigationTreeCache> caches = headings ? headingCaches : tocCaches;
                if (caches.ContainsKey(document))
                    continue;
                NavigationTreeCache stored = await LoadStoredTreeAsync(document, headings, token);
                if (stored != null)
                {
                    caches[document] = stored;
                    continue;
                }
                NavigationTreeCache cache = new NavigationTreeCache
                {
                    Document = document,
                    Headings = headings,
                    Nodes = new List<TreeViewItem>(),
                    Roots = new List<TreeViewItem>()
                };
                if (headings)
                {
                    List<NavigationEntry> entries = await GetHeadingsByStyleAsync(document, token, reportProgress);
                    await UpdateCachedNodesAsync(cache, entries, token, true);
                }
                else
                {
                    TocTreeSnapshot snapshot = await ReadTocSnapshotAsync(document, token, reportProgress);
                    await UpdateCachedTocAsync(cache, snapshot, token);
                }
                token.ThrowIfCancellationRequested();
                caches[document] = cache;
                await SaveStoredTreeAsync(cache, token);
            }
        }

        private static string GetCacheDocumentPath(Word.Document document)
        {
            // Word gives untitled documents a Name, but no stable identity until their first save.
            return string.IsNullOrEmpty(document.Path) ? null : document.FullName;
        }

        private async Task<NavigationTreeCache> LoadStoredTreeAsync(Word.Document document, bool headings,
            CancellationToken token)
        {
            string path = GetCacheDocumentPath(document);
            if (path == null)
                return null;
            StoredNavigationTree stored = await NavigationCacheStore.ReadAsync(cacheDirectory, path, headings, token);
            if (stored == null)
                return null;
            List<NavigationEntry> entries = new List<NavigationEntry>();
            int documentEnd = headings ? document.Content.End : 0;
            foreach (StoredNavigationEntry entry in stored.Entries)
            {
                token.ThrowIfCancellationRequested();
                StoredNavigationEntry item = entry;
                // Bind headings to live ranges before publishing, so subsequent normal edits move them with Word.
                entries.Add(headings
                    ? new NavigationEntry(item.Text, item.Level,
                        document.Range(Math.Min(item.Start, documentEnd), Math.Min(item.End, documentEnd)))
                    : NavigationEntry.ForToc(item.Text, item.Level,
                        () => document.TablesOfContents[item.TocIndex].Range.Paragraphs[item.ParagraphIndex].Range.Duplicate,
                        item.TocIndex, item.ParagraphIndex));
                if (entries.Count % 16 == 0)
                    await PauseForInputAsync(token);
            }
            NavigationTreeCache cache = new NavigationTreeCache
            {
                Document = document, Headings = headings,
                Nodes = new List<TreeViewItem>(), Roots = new List<TreeViewItem>(),
                TocCount = stored.TocTexts.Count, TocSnapshots = new List<TocRangeSnapshot>()
            };
            foreach (string text in stored.TocTexts)
                cache.TocSnapshots.Add(new TocRangeSnapshot { Text = text });
            await UpdateCachedNodesAsync(cache, entries, token, headings);
            if (!headings && stored.TocTexts.Count == 0)
                cache.Roots.Add(new TreeViewItem { Header = "No table of contents in this document" });
            token.ThrowIfCancellationRequested();
            return cache;
        }

        private async Task SaveStoredTreeAsync(NavigationTreeCache cache, CancellationToken token)
        {
            try
            {
                string path = GetCacheDocumentPath(cache.Document);
                if (path == null)
                    return;
                StoredNavigationTree stored = new StoredNavigationTree { DocumentPath = path, Headings = cache.Headings };
                if (!cache.Headings)
                    foreach (TocRangeSnapshot toc in cache.TocSnapshots)
                        stored.TocTexts.Add(toc.Text);
                Stopwatch batch = Stopwatch.StartNew();
                foreach (TreeViewItem node in cache.Nodes)
                {
                    token.ThrowIfCancellationRequested();
                    NavigationEntry entry = (NavigationEntry)node.Tag;
                    StoredNavigationEntry item = new StoredNavigationEntry { Text = entry.Text, Level = entry.Level };
                    if (cache.Headings)
                    {
                        Word.Range range = entry.Range;
                        item.Start = range.Start;
                        item.End = range.End;
                    }
                    else
                    {
                        item.TocIndex = entry.TocIndex;
                        item.ParagraphIndex = entry.TocParagraphIndex;
                    }
                    stored.Entries.Add(item);
                    if (stored.Entries.Count % 16 == 0 || batch.ElapsedMilliseconds >= 4)
                    {
                        await PauseForInputAsync(token);
                        batch.Restart();
                    }
                }
                if (!await NavigationCacheStore.WriteAsync(cacheDirectory, stored, token))
                    PaneFocusDiagnostics.RecordLifecycle("cache_write_failed");
            }
            catch (COMException error)
            {
                // Persistence failure must not discard a successfully rebuilt in-memory tree.
                PaneFocusDiagnostics.RecordLifecycle("cache_snapshot_failed", error);
            }
        }

        private void ShowNoTableOfContents(Word.Document document)
        {
            ClearDisplayedTree();
            nodes.Clear();
            ResultsTree.Items.Add(new TreeViewItem { Header = "No table of contents in this document" });
            displayedDocument = document;
            displayedHeadings = false;
            displayedTocCount = 0;
            tocRangeSnapshots = new List<TocRangeSnapshot>();
            renderIncomplete = false;
            ScanStatus.Visibility = Visibility.Collapsed;
            SaveDisplayedTreeCache();
        }

        private void ClearDisplayedTree()
        {
            highlightVersion++;
            highlightScrollRequested = false;
            ResultsTree.ItemsSource = null;
            ResultsTree.Items.Clear();
        }

        private NavigationTreeCache CaptureTreeCache()
        {
            List<TreeViewItem> roots = new List<TreeViewItem>();
            foreach (TreeViewItem root in ResultsTree.Items)
                roots.Add(root);
            ScrollViewer viewer = FindVisualChild<ScrollViewer>(ResultsTree);
            return new NavigationTreeCache
            {
                Document = displayedDocument,
                Headings = displayedHeadings,
                TocCount = displayedTocCount,
                TocSnapshots = tocRangeSnapshots,
                Roots = roots,
                Nodes = new List<TreeViewItem>(nodes),
                ScrollOffset = viewer == null ? 0 : viewer.VerticalOffset,
                SearchText = SearchTextBox.Text,
                SelectedNode = nodes.Find(node => node.IsSelected)
            };
        }

        private void SaveDisplayedTreeCache()
        {
            if (displayedDocument != null && !renderIncomplete)
            {
                Dictionary<Word.Document, NavigationTreeCache> caches = displayedHeadings ? headingCaches : tocCaches;
                caches[displayedDocument] = CaptureTreeCache();
            }
        }

        private void RestoreTreeCache(NavigationTreeCache cache)
        {
            ClearDisplayedTree();
            nodes.Clear();
            nodes.AddRange(cache.Nodes);
            // Reuse the existing nodes; virtualization realizes only the visible rows.
            ResultsTree.ItemsSource = cache.Roots;
            if (cache.SelectedNode != null)
                cache.SelectedNode.IsSelected = true;
            displayedDocument = cache.Document;
            displayedHeadings = cache.Headings;
            displayedTocCount = cache.TocCount;
            tocRangeSnapshots = cache.TocSnapshots;
            renderIncomplete = false;
            ScanStatus.Visibility = Visibility.Collapsed;
            UpdateHighlights(false);
            Dispatcher.BeginInvoke(DispatcherPriority.Loaded, new Action(() =>
            {
                if (ReferenceEquals(displayedDocument, cache.Document) && displayedHeadings == cache.Headings && !renderIncomplete)
                {
                    ScrollViewer viewer = FindVisualChild<ScrollViewer>(ResultsTree);
                    if (viewer != null)
                        viewer.ScrollToVerticalOffset(cache.ScrollOffset);
                }
            }));
            QueueDocumentSelectionSync();
        }

        public void RemoveDocumentCache(Word.Document document)
        {
            headingCaches.Remove(document);
            tocCaches.Remove(document);
            if (ReferenceEquals(document, displayedDocument) || ReferenceEquals(document, scanningDocument))
                CancelRefresh();
        }

        private void SetScanProgress(string status, int percentage)
        {
            ScanStatusText.Text = status;
            ScanProgress.Value = Math.Max(0, Math.Min(100, percentage));
            ScanPercentage.Text = ((int)ScanProgress.Value) + "%";
            ScanStatus.Visibility = Visibility.Visible;
        }

        private static async Task PauseForInputAsync(CancellationToken token)
        {
            // Leave time for native Word input as well as WPF input/rendering.
            await Task.Delay(10, token);
            token.ThrowIfCancellationRequested();
        }

        private async Task RenderEntriesAsync(List<NavigationEntry> entries, CancellationToken token,
            bool preserveState = false, int selectedIndex = -1)
        {
            ScrollViewer viewer = preserveState ? FindVisualChild<ScrollViewer>(ResultsTree) : null;
            double offset = viewer == null ? 0 : viewer.VerticalOffset;
            token.ThrowIfCancellationRequested();
            List<TreeViewItem> roots = new List<TreeViewItem>();
            List<TreeViewItem> replacement = new List<TreeViewItem>();
            await BuildNodesAsync(entries, token, roots.Add, replacement, ModeSwitch.IsChecked == true);
            token.ThrowIfCancellationRequested();

            if (selectedIndex >= 0 && selectedIndex < replacement.Count)
                replacement[selectedIndex].IsSelected = true;
            // Publish only complete trees; cancellation leaves the displayed snapshot untouched.
            ClearDisplayedTree();
            nodes.Clear();
            nodes.AddRange(replacement);
            ResultsTree.ItemsSource = roots;
            if (viewer != null)
                viewer.ScrollToVerticalOffset(offset);
            renderIncomplete = false;
            if (!preserveState)
                QueueScrollToFirstMatch();
        }

        private async Task BuildNodesAsync(List<NavigationEntry> entries, CancellationToken token,
            Action<TreeViewItem> addRoot, List<TreeViewItem> targetNodes, bool headings)
        {
            Stopwatch batch = Stopwatch.StartNew();
            int processed = 0;
            TreeViewItem[] levelNodes = new TreeViewItem[4];
            foreach (NavigationEntry entry in entries)
            {
                token.ThrowIfCancellationRequested();
                TextBlock header = new TextBlock
                {
                    MinHeight = 24,
                    Padding = new Thickness(0, 3, 0, 3),
                    Text = entry.Text
                };
                TreeViewItem node = new TreeViewItem { Header = header, Tag = entry, IsExpanded = true };
                header.MouseLeftButtonUp += (sender, args) =>
                {
                    node.IsSelected = true;
                    NavigateToEntry((NavigationEntry)node.Tag);
                    args.Handled = true;
                };
                node.KeyDown += (sender, args) =>
                {
                    if (args.Key == Key.Enter && node.IsSelected)
                    {
                        NavigateToEntry((NavigationEntry)node.Tag);
                        args.Handled = true;
                    }
                };

                TreeViewItem parent = entry.Level == 1 ? null : levelNodes[entry.Level - 2];
                if (parent == null && headings)
                    for (int level = entry.Level - 3; level >= 0 && parent == null; level--)
                        parent = levelNodes[level];
                if (parent == null)
                    addRoot(node);
                else
                    parent.Items.Add(node);

                HighlightNode(node);
                targetNodes.Add(node);
                levelNodes[entry.Level - 1] = node;
                for (int index = entry.Level; index < levelNodes.Length; index++)
                    levelNodes[index] = null;
                if (++processed % 16 == 0 || batch.ElapsedMilliseconds >= 4)
                {
                    await PauseForInputAsync(token);
                    batch.Restart();
                }
            }

        }

        private void RebuildButton_Click(object sender, RoutedEventArgs e)
        {
            if (!RebuildButton.IsEnabled)
                return;
            QueueRefresh(true);
        }

        private void UpdateRebuildButton()
        {
            if (RebuildButton != null)
                RebuildButton.IsEnabled = !stopped && contextDocument != null && refreshCancellation == null &&
                    headingRebuildCancellation == null;
            UpdateRebuildCountdown();
        }

        private void HeadingCountdownTimer_Tick(object sender, EventArgs e)
        {
            UpdateRebuildCountdown();
        }

        private void UpdateRebuildCountdown()
        {
            if (RebuildCountdown == null)
                return;
            int seconds = headingChangesPending
                ? (int)Math.Max(0, Math.Ceiling((headingRebuildDueUtc - DateTime.UtcNow).TotalSeconds)) : 0;
            RebuildCountdown.Text = string.Format(CultureInfo.InvariantCulture, "{0:00}:{1:00}", seconds / 60, seconds % 60);
            RebuildCountdown.Foreground = headingChangesPending ? Foreground : SystemColors.GrayTextBrush;
            if (headingChangesPending && !stopped)
                headingCountdownTimer?.Start();
            else
                headingCountdownTimer?.Stop();
        }

        private void ClearHeadingChanges()
        {
            headingChangesPending = false;
            headingRebuildDueUtc = default(DateTime);
            headingRebuildTimer?.Stop();
            UpdateRebuildButton();
        }

        private void ScheduleHeadingRebuild()
        {
            if (!headingChangesPending || stopped)
                return;
            TimeSpan remaining = headingRebuildDueUtc - DateTime.UtcNow;
            headingRebuildTimer.Interval = remaining > TimeSpan.Zero ? remaining : TimeSpan.FromSeconds(5);
            headingRebuildTimer.Start();
        }

        private async void HeadingRebuildTimer_Tick(object sender, EventArgs e)
        {
            headingRebuildTimer.Stop();
            if (!headingChangesPending || stopped)
                return;
            if (DateTime.UtcNow < headingRebuildDueUtc || refreshCancellation != null ||
                monitorCancellation != null || refreshRequestPending || headingRebuildCancellation != null)
            {
                ScheduleHeadingRebuild();
                return;
            }
            if (ModeSwitch.IsChecked == true)
            {
                QueueRefresh(true);
                return;
            }
            CancellationTokenSource cancellation = new CancellationTokenSource();
            headingRebuildCancellation = cancellation;
            UpdateRebuildButton();
            try
            {
                Word.Document document = contextDocument;
                NavigationTreeCache cache;
                if (document != null && headingCaches.TryGetValue(document, out cache))
                {
                    List<NavigationEntry> entries = await GetHeadingsByStyleAsync(document, cancellation.Token, false);
                    await UpdateCachedNodesAsync(cache, entries, cancellation.Token, true);
                    await SaveStoredTreeAsync(cache, cancellation.Token);
                    cancellation.Token.ThrowIfCancellationRequested();
                    ClearHeadingChanges();
                }
            }
            catch (OperationCanceledException) { }
            catch (COMException) { }
            finally
            {
                if (ReferenceEquals(headingRebuildCancellation, cancellation))
                    headingRebuildCancellation = null;
                cancellation.Dispose();
                UpdateRebuildButton();
                ScheduleHeadingRebuild();
            }
        }

        private void ModeSwitch_Changed(object sender, RoutedEventArgs e)
        {
            pendingDocumentSelection = null;
            pendingSelectionDocument = null;
            QueueRefresh(false);
            UpdateDocumentWatcher();
            UpdateRebuildButton();
        }

        private void UpdateDocumentWatcher()
        {
            if (documentRefreshTimer == null)
                return;
            if (stopped)
                return;
            if (IsLoaded && IsVisible)
                documentRefreshTimer.Start();
            else
            {
                documentRefreshTimer.Stop();
                CancelRefresh();
            }
        }

        public void StopWatchingDocument()
        {
            stopped = true;
            headingRebuildTimer.Stop();
            headingRebuildTimer.Tick -= HeadingRebuildTimer_Tick;
            headingCountdownTimer.Stop();
            headingCountdownTimer.Tick -= HeadingCountdownTimer_Tick;
            CancelRefresh();
            documentRefreshTimer.Stop();
            documentRefreshTimer.Tick -= DocumentRefreshTimer_Tick;
            headingCaches.Clear();
            tocCaches.Clear();
            headingEditRanges.Clear();
            pendingDocumentSelection = null;
            pendingSelectionDocument = null;
        }

        private void DocumentRefreshTimer_Tick(object sender, EventArgs e)
        {
            if (IsVisible && refreshCancellation == null && headingRebuildCancellation == null && monitorCancellation == null && !refreshRequestPending && !stopped)
                MonitorDocumentChanges();
        }

        public void TrackHeadingEditRange(Word.Range range)
        {
            if (stopped || headingChangesPending || contextDocument == null || !headingCaches.ContainsKey(contextDocument) ||
                range.StoryType != Word.WdStoryType.wdMainTextStory)
                return;
            Word.Range tracked = range.Duplicate;
            tracked.Expand(Word.WdUnits.wdParagraph);
            if (headingEditRanges.Count > 0)
            {
                Word.Range last = headingEditRanges[headingEditRanges.Count - 1];
                if (last.Start <= tracked.Start && last.End >= tracked.End)
                    return;
            }
            // Keep live ranges so an edit is still checked if the user immediately moves elsewhere.
            headingEditRanges.Add(tracked);
        }

        public void SynchronizeDocumentSelection(Word.Range range)
        {
            if (stopped || navigatingToEntry ||
                range.StoryType != Word.WdStoryType.wdMainTextStory)
                return;
            // A document click supersedes an older queued task-pane focus restoration.
            focusRequestVersion++;
            pendingDocumentSelection = range.Duplicate;
            pendingSelectionDocument = contextDocument;
            pendingSelectionHeadings = ModeSwitch.IsChecked == true;
            QueueDocumentSelectionSync();
        }

        private void QueueDocumentSelectionSync()
        {
            if (documentSelectionSyncPending || pendingDocumentSelection == null || stopped)
                return;
            documentSelectionSyncPending = true;
            Dispatcher.BeginInvoke(DispatcherPriority.Background, new Action(() =>
            {
                documentSelectionSyncPending = false;
                if (stopped || (ModeSwitch.IsChecked == true) != pendingSelectionHeadings ||
                    displayedHeadings != pendingSelectionHeadings || renderIncomplete ||
                    refreshCancellation != null || refreshRequestPending ||
                    !ReferenceEquals(pendingSelectionDocument, displayedDocument) || pendingDocumentSelection == null)
                    return;
                try
                {
                    Word.Paragraph paragraph = pendingDocumentSelection.Paragraphs.First;
                    int position = paragraph.Range.Start;
                    if (!displayedHeadings && !IsInsideTableOfContents(position))
                        return;
                    int low = 0;
                    int high = nodes.Count - 1;
                    while (low <= high)
                    {
                        int middle = low + (high - low) / 2;
                        TreeViewItem node = nodes[middle];
                        NavigationEntry entry = (NavigationEntry)node.Tag;
                        int start = entry.Range.Start;
                        if (start < position)
                            low = middle + 1;
                        else if (start > position)
                            high = middle - 1;
                        else
                        {
                            if (displayedHeadings)
                            {
                                EnsureHeadingStyleNames(displayedDocument);
                                if (GetHeadingLevel(paragraph) != entry.Level)
                                    return;
                            }
                            node.IsSelected = true;
                            NavigationTreeCache cache;
                            Dictionary<Word.Document, NavigationTreeCache> caches = displayedHeadings ? headingCaches : tocCaches;
                            if (caches.TryGetValue(displayedDocument, out cache))
                                cache.SelectedNode = node;
                            if (IsLoaded)
                            {
                                for (TreeViewItem parent = LogicalTreeHelper.GetParent(node) as TreeViewItem;
                                     parent != null; parent = LogicalTreeHelper.GetParent(parent) as TreeViewItem)
                                    parent.IsExpanded = true;
                                RealizeNode(node);
                                ((TextBlock)node.Header).BringIntoView();
                            }
                            return;
                        }
                    }
                }
                catch (COMException)
                {
                    // Word may be editing the range; never navigate or rebuild from a selection event.
                }
            }));
        }

        private bool IsInsideTableOfContents(int position)
        {
            Word.TablesOfContents tocs = displayedDocument.TablesOfContents;
            for (int index = 1; index <= tocs.Count; index++)
            {
                Word.Range range = tocs[index].Range;
                if (position >= range.Start && position < range.End)
                    return true;
            }
            return false;
        }

        private void EnsureHeadingStyleNames(Word.Document document)
        {
            if (headingStyleNames == null)
                headingStyleNames = new[]
                {
                    document.Styles[Word.WdBuiltinStyle.wdStyleHeading1].NameLocal,
                    document.Styles[Word.WdBuiltinStyle.wdStyleHeading2].NameLocal,
                    document.Styles[Word.WdBuiltinStyle.wdStyleHeading3].NameLocal,
                    document.Styles[Word.WdBuiltinStyle.wdStyleHeading4].NameLocal
                };
        }

        private int GetHeadingLevel(Word.Paragraph paragraph)
        {
            Word.Style style = paragraph.get_Style() as Word.Style;
            if (style == null || !style.BuiltIn)
                return 0;
            string name = style.NameLocal;
            for (int index = 0; index < headingStyleNames.Length; index++)
                if (string.Equals(name, headingStyleNames[index], StringComparison.Ordinal))
                    return index + 1;
            return 0;
        }

        private void MarkHeadingChanges()
        {
            headingEditRanges.Clear();
            if (!headingChangesPending)
            {
                headingChangesPending = true;
                headingRebuildDueUtc = DateTime.UtcNow.AddMinutes(10);
                ScheduleHeadingRebuild();
            }
            UpdateRebuildButton();
        }

        private async Task MonitorHeadingCacheAsync(Word.Document document, CancellationToken token)
        {
            NavigationTreeCache cache;
            if (!headingCaches.TryGetValue(document, out cache))
                return;
            if (headingChangesPending)
                return;
            EnsureHeadingStyleNames(document);

            Dictionary<int, int> knownHeadings = new Dictionary<int, int>();
            Stopwatch batch = Stopwatch.StartNew();
            TreeViewItem[] snapshot = (displayedHeadings ? nodes : cache.Nodes).ToArray();
            for (int index = 0; index < snapshot.Length; index++)
            {
                token.ThrowIfCancellationRequested();
                TreeViewItem node = snapshot[index];
                NavigationEntry entry = (NavigationEntry)node.Tag;
                Word.Range range = entry.Range;
                if (range.End <= range.Start)
                {
                    MarkHeadingChanges();
                    return;
                }
                Word.Paragraph paragraph = range.Paragraphs.First;
                Word.Range paragraphRange = paragraph.Range;
                int start = paragraphRange.Start;
                if (GetHeadingLevel(paragraph) != entry.Level || knownHeadings.ContainsKey(start))
                {
                    MarkHeadingChanges();
                    return;
                }
                knownHeadings.Add(start, entry.Level);
                string text = (paragraphRange.Text ?? string.Empty).Replace("\r", string.Empty)
                    .Replace("\a", string.Empty).Trim();
                if (text != entry.Text)
                {
                    MarkHeadingChanges();
                    return;
                }
                if (range.End != paragraphRange.End)
                {
                    node.Tag = new NavigationEntry(text, entry.Level, paragraphRange.Duplicate);
                }
                if (index % 8 == 7 || batch.ElapsedMilliseconds >= 4)
                {
                    await PauseForInputAsync(token);
                    batch.Restart();
                }
            }

            Word.Selection selection = wordWindow != null ? wordWindow.Selection : wordApplication?.Selection;
            if (selection != null)
                TrackHeadingEditRange(selection.Range);
            Word.Range[] edits = headingEditRanges.ToArray();
            int processed = 0;
            foreach (Word.Range edit in edits)
            {
                foreach (Word.Paragraph paragraph in edit.Paragraphs)
                {
                    token.ThrowIfCancellationRequested();
                    int level = GetHeadingLevel(paragraph);
                    if (level > 0)
                    {
                        Word.Range range = paragraph.Range;
                        int previousLevel;
                        if (!knownHeadings.TryGetValue(range.Start, out previousLevel) || previousLevel != level)
                        {
                            if (!string.IsNullOrWhiteSpace((range.Text ?? string.Empty).Trim('\r', '\a')))
                            {
                                MarkHeadingChanges();
                                return;
                            }
                        }
                    }
                    if (++processed % 8 == 0 || batch.ElapsedMilliseconds >= 4)
                    {
                        await PauseForInputAsync(token);
                        batch.Restart();
                    }
                }
            }
            headingEditRanges.RemoveRange(0, Math.Min(edits.Length, headingEditRanges.Count));
        }

        private async Task<bool> MonitorTocCacheAsync(Word.Document document, CancellationToken token)
        {
            NavigationTreeCache cache;
            int count = document.TablesOfContents.Count;
            bool hasCache = tocCaches.TryGetValue(document, out cache);
            if (!hasCache && count == 0)
                return false;
            bool changed = !hasCache || count != cache.TocCount || count != cache.TocSnapshots.Count;
            for (int index = 0; !changed && index < count; index++)
            {
                token.ThrowIfCancellationRequested();
                changed = document.TablesOfContents[index + 1].Range.Text != cache.TocSnapshots[index].Text;
                if (index % 4 == 3)
                    await PauseForInputAsync(token);
            }
            if (!changed)
                return false;
            if (!displayedHeadings)
            {
                QueueRefresh(true);
                return true;
            }

            // Insertion also initializes a hidden TOC cache if this mode has never been opened.
            TocTreeSnapshot snapshot = await ReadTocSnapshotAsync(document, token, false);
            if (!hasCache)
                cache = new NavigationTreeCache
                {
                    Document = document,
                    Nodes = new List<TreeViewItem>(),
                    Roots = new List<TreeViewItem>()
                };
            await UpdateCachedTocAsync(cache, snapshot, token);
            tocCaches[document] = cache;
            await SaveStoredTreeAsync(cache, token);
            return false;
        }

        private async Task UpdateCachedTocAsync(NavigationTreeCache cache, TocTreeSnapshot snapshot,
            CancellationToken token)
        {
            await UpdateCachedNodesAsync(cache, snapshot.Entries, token, false);
            if (snapshot.Ranges.Count == 0)
                cache.Roots.Add(new TreeViewItem { Header = "No table of contents in this document" });
            cache.TocCount = snapshot.Ranges.Count;
            cache.TocSnapshots = snapshot.Ranges;
        }

        private async Task UpdateCachedNodesAsync(NavigationTreeCache cache, List<NavigationEntry> entries,
            CancellationToken token, bool headings)
        {
            int previousIndex = cache.SelectedNode == null ? -1 : cache.Nodes.IndexOf(cache.SelectedNode);
            if (previousIndex < 0)
                previousIndex = cache.Nodes.FindIndex(node => node.IsSelected);
            NavigationEntry selected = previousIndex < 0 ? null : (NavigationEntry)cache.Nodes[previousIndex].Tag;
            int selectedIndex = FindSelectionIndex(entries, selected, previousIndex, headings);
            bool sameStructure = cache.Nodes.Count == entries.Count;
            for (int index = 0; sameStructure && index < cache.Nodes.Count; index++)
                sameStructure = ((NavigationEntry)cache.Nodes[index].Tag).Level == entries[index].Level;

            List<TreeViewItem> updatedNodes = cache.Nodes;
            List<TreeViewItem> roots = cache.Roots;
            if (updatedNodes.Count == 0)
                roots = new List<TreeViewItem>();
            if (sameStructure)
            {
                List<Inline[]> headers = await PrepareHeadersAsync(entries, token);
                token.ThrowIfCancellationRequested();
                ApplyPreparedHeaders(updatedNodes, entries, headers);
            }
            else
            {
                updatedNodes = new List<TreeViewItem>();
                roots = new List<TreeViewItem>();
                await BuildNodesAsync(entries, token, roots.Add, updatedNodes, headings);
            }
            token.ThrowIfCancellationRequested();
            foreach (TreeViewItem node in updatedNodes)
                node.IsSelected = false;
            if (selectedIndex >= 0)
                updatedNodes[selectedIndex].IsSelected = true;
            cache.Nodes = updatedNodes;
            cache.Roots = roots;
            cache.SelectedNode = selectedIndex < 0 ? null : updatedNodes[selectedIndex];
            cache.SearchText = SearchTextBox.Text;
        }

        private async void MonitorDocumentChanges()
        {
            CancellationTokenSource cancellation = new CancellationTokenSource();
            monitorCancellation = cancellation;
            CancellationToken token = cancellation.Token;
            try
            {
                Word.Document document = GetActiveDocument();
                if (!ReferenceEquals(document, displayedDocument) || displayedHeadings != (ModeSwitch.IsChecked == true))
                {
                    QueueRefresh(false);
                    return;
                }
                if (document == null)
                    return;
                // Retry any initial cache population interrupted by a mode switch or a busy Word call.
                await InitializeTreeCachesAsync(document, token, false);
                if (await MonitorTocCacheAsync(document, token))
                    return;
                await MonitorHeadingCacheAsync(document, token);
            }
            catch (OperationCanceledException)
            {
            }
            catch (COMException)
            {
                // Editing/busy ranges are retried without invalidating either cache.
            }
            finally
            {
                if (ReferenceEquals(monitorCancellation, cancellation))
                    monitorCancellation = null;
                cancellation.Dispose();
            }
        }

        private async Task SynchronizeEntriesAsync(List<NavigationEntry> entries, CancellationToken token)
        {
            bool sameStructure = entries.Count == nodes.Count;
            for (int index = 0; sameStructure && index < entries.Count; index++)
            {
                sameStructure = entries[index].Level == ((NavigationEntry)nodes[index].Tag).Level;
                if (index % 64 == 63)
                    await PauseForInputAsync(token);
            }

            int previousSelection = nodes.FindIndex(node => node.IsSelected);
            NavigationEntry selected = previousSelection < 0 ? null : (NavigationEntry)nodes[previousSelection].Tag;
            int selectedIndex = FindSelectionIndex(entries, selected, previousSelection, ModeSwitch.IsChecked == true);
            if (selectedIndex < 0 && sameStructure && ModeSwitch.IsChecked == true)
                selectedIndex = previousSelection;

            if (!sameStructure)
            {
                await RenderEntriesAsync(entries, token, true, selectedIndex);
                return;
            }

            List<Inline[]> headers = await PrepareHeadersAsync(entries, token);
            token.ThrowIfCancellationRequested();
            // No dispatcher yield during publication: Word never displays a half-updated snapshot.
            ApplyPreparedHeaders(nodes, entries, headers);
            if (nodes.FindIndex(node => node.IsSelected) == previousSelection)
            {
                if (previousSelection >= 0 && previousSelection != selectedIndex)
                    nodes[previousSelection].IsSelected = false;
                if (selectedIndex >= 0)
                    nodes[selectedIndex].IsSelected = true;
            }
        }


        private int FindSelectionIndex(List<NavigationEntry> entries, NavigationEntry selected, int previousIndex, bool headings)
        {
            if (selected == null)
                return -1;

            // TOC updates can change page numbers and replace ranges; match the title first.
            string title = GetSelectionTitle(selected.Text, headings);
            int best = -1;
            int bestScore = 0;
            for (int index = 0; index < entries.Count; index++)
            {
                if (entries[index].Level != selected.Level || GetSelectionTitle(entries[index].Text, headings) != title)
                    continue;
                int score = entries[index].Text == selected.Text ? 2 : 1;
                if (score > bestScore || (score == bestScore && Math.Abs(index - previousIndex) < Math.Abs(best - previousIndex)))
                {
                    best = index;
                    bestScore = score;
                }
            }
            if (best >= 0)
                return best;

            try
            {
                if (selected.Range != null)
                    return entries.FindIndex(entry => entry.Level == selected.Level &&
                        entry.Range != null && entry.Range.Start == selected.Range.Start);
            }
            catch (COMException)
            {
                // A regenerated TOC can invalidate its old ranges.
            }
            return -1;
        }

        private static string GetSelectionTitle(string text, bool headings)
        {
            int pageSeparator = headings ? -1 : text.LastIndexOf('\t');
            return (pageSeparator < 0 ? text : text.Substring(0, pageSeparator)).Trim();
        }

        internal event EventHandler PaneFocusRequested;

        private void SearchTextBox_PreviewMouseUp(object sender, MouseButtonEventArgs e)
        {
            if (e.ChangedButton != MouseButton.Left)
                return;

            PaneFocusDiagnostics.Record(this, "search_mouse_up");
            RequestPaneFocus(SearchTextBox, DispatcherPriority.Input);
        }

        private void RequestPaneFocus(FrameworkElement target, DispatcherPriority priority)
        {
            int version = ++focusRequestVersion;
            Dispatcher.BeginInvoke(priority, new Action(() =>
            {
                if (version != focusRequestVersion || !target.IsLoaded || !target.IsVisible)
                    return;
                if (target.IsKeyboardFocused && PaneFocusDiagnostics.HasNativeFocus(target))
                    return;

                TextBox textBox = target as TextBox;
                int selectionStart = textBox?.SelectionStart ?? 0;
                int selectionLength = textBox?.SelectionLength ?? 0;
                int caretIndex = textBox?.CaretIndex ?? 0;
                PaneFocusDiagnostics.Record(this, "focus_before target=" + target.GetType().Name + ":" + target.Name);
                PaneFocusRequested?.Invoke(this, EventArgs.Empty);
                // Word can retain a native focus owner while WPF still remembers the previous element.
                Keyboard.ClearFocus();
                bool focused = target.Focus();
                if (focused && textBox != null)
                {
                    if (selectionLength == 0 && textBox.CaretIndex != caretIndex)
                        textBox.CaretIndex = caretIndex;
                    else if (selectionLength > 0 &&
                        (textBox.SelectionStart != selectionStart || textBox.SelectionLength != selectionLength))
                        textBox.Select(selectionStart, selectionLength);
                }
                PaneFocusDiagnostics.Record(this, "focus_after success=" + focused);
            }));
        }

        private void SearchTextBox_TextChanged(object sender, TextChangedEventArgs e)
        {
            PaneFocusDiagnostics.Record(this, "search_text_changed");
            if (ResultsTree != null)
                UpdateHighlights();
        }

        private void SearchTextBox_PreviewKeyDown(object sender, KeyEventArgs e)
        {
            if (e.Key == Key.Enter)
            {
                UpdateHighlights();
                e.Handled = true;
            }
        }

        private void UpdateHighlights(bool scrollToMatch = true)
        {
            highlightVersion++;
            highlightScrollRequested |= scrollToMatch;
            if (highlightRequestPending)
                return;
            highlightRequestPending = true;
            Dispatcher.BeginInvoke(DispatcherPriority.Background, new Action(() =>
            {
                highlightRequestPending = false;
                bool scroll = highlightScrollRequested;
                highlightScrollRequested = false;
                HighlightBatch(nodes.ToArray(), 0, highlightVersion, SearchTextBox.Text.Trim(), scroll);
            }));
        }

        private void HighlightBatch(TreeViewItem[] snapshot, int index, int version, string query, bool scrollToMatch)
        {
            if (version != highlightVersion)
                return;
            Stopwatch batch = Stopwatch.StartNew();
            int processed = 0;
            while (index < snapshot.Length)
            {
                HighlightNode(snapshot[index++], query);
                if (++processed >= 16 || batch.ElapsedMilliseconds >= 4)
                    break;
            }
            if (index < snapshot.Length)
            {
                // Let input and caret rendering run before the next group of tree labels.
                Dispatcher.BeginInvoke(DispatcherPriority.Background,
                    new Action(() => HighlightBatch(snapshot, index, version, query, scrollToMatch)));
            }
            else if (scrollToMatch)
                QueueScrollToFirstMatch();
        }

        private void HighlightNode(TreeViewItem node)
        {
            HighlightNode(node, SearchTextBox.Text.Trim());
        }

        private void HighlightNode(TreeViewItem node, string query)
        {
            HighlightHeader((TextBlock)node.Header, ((NavigationEntry)node.Tag).Text, query);
        }

        private async Task<List<Inline[]>> PrepareHeadersAsync(List<NavigationEntry> entries, CancellationToken token)
        {
            List<Inline[]> headers = new List<Inline[]>(entries.Count);
            Stopwatch batch = Stopwatch.StartNew();
            foreach (NavigationEntry entry in entries)
            {
                token.ThrowIfCancellationRequested();
                TextBlock header = new TextBlock();
                HighlightHeader(header, entry.Text, SearchTextBox.Text.Trim());
                Inline[] inlines = new Inline[header.Inlines.Count];
                header.Inlines.CopyTo(inlines, 0);
                header.Inlines.Clear();
                headers.Add(inlines);
                if (headers.Count % 16 == 0 || batch.ElapsedMilliseconds >= 4)
                {
                    await PauseForInputAsync(token);
                    batch.Restart();
                }
            }
            return headers;
        }

        private static void ApplyPreparedHeaders(List<TreeViewItem> targetNodes, List<NavigationEntry> entries,
            List<Inline[]> headers)
        {
            for (int index = 0; index < entries.Count; index++)
            {
                targetNodes[index].Tag = entries[index];
                TextBlock header = (TextBlock)targetNodes[index].Header;
                header.Text = entries[index].Text;
                header.Inlines.Clear();
                header.Inlines.AddRange(headers[index]);
            }
        }

        private static void HighlightHeader(TextBlock header, string text, string query)
        {
            header.Text = text;
            header.Inlines.Clear();
            int start = 0;
            while (query.Length > 0)
            {
                int match = text.IndexOf(query, start, StringComparison.CurrentCultureIgnoreCase);
                if (match < 0)
                    break;
                header.Inlines.Add(new Run(text.Substring(start, match - start)));
                header.Inlines.Add(new Run(text.Substring(match, query.Length))
                {
                    Background = Brushes.Yellow,
                    Foreground = Brushes.Black
                });
                start = match + query.Length;
            }
            header.Inlines.Add(new Run(text.Substring(start)));
        }

        private void QueueScrollToFirstMatch()
        {
            if (scrollPending)
                return;
            scrollPending = true;
            Dispatcher.BeginInvoke(DispatcherPriority.Loaded, new Action(() =>
            {
                scrollPending = false;
                ScrollToFirstMatch();
            }));
        }

        private void ScrollToFirstMatch()
        {
            string query = SearchTextBox.Text.Trim();
            if (query.Length == 0 || !IsLoaded)
                return;

            TreeViewItem match = nodes.Find(node =>
                ((NavigationEntry)node.Tag).Text.IndexOf(query, StringComparison.CurrentCultureIgnoreCase) >= 0);
            if (match == null)
                return;

            ResultsTree.UpdateLayout();
            ScrollViewer viewer = FindVisualChild<ScrollViewer>(ResultsTree);
            ScrollContentPresenter viewport = viewer == null ? null : FindVisualChild<ScrollContentPresenter>(viewer);
            if (viewport == null || viewport.ActualHeight <= 0)
                return;

            TextBlock header = (TextBlock)match.Header;
            if (header.IsVisible)
            {
                double visibleY = header.TranslatePoint(new Point(), viewport).Y;
                if (visibleY >= 0 && visibleY + header.ActualHeight <= viewport.ActualHeight)
                    return;
            }

            for (TreeViewItem parent = LogicalTreeHelper.GetParent(match) as TreeViewItem;
                 parent != null; parent = LogicalTreeHelper.GetParent(parent) as TreeViewItem)
                parent.IsExpanded = true;
            RealizeNode(match);
            ResultsTree.UpdateLayout();

            // A parent TreeViewItem's bounds include children, so use its header bounds.
            TreeViewItem last = match;
            int following = 0;
            for (int index = nodes.IndexOf(match) + 1; index < nodes.Count && following < 2; index++)
            {
                if (!IsExpandedPath(nodes[index]))
                    continue;
                last = nodes[index];
                following++;
            }
            RealizeNode(last);
            ResultsTree.UpdateLayout();
            double y = header.TranslatePoint(new Point(), viewport).Y;
            TextBlock lastHeader = (TextBlock)last.Header;
            double contextHeight = lastHeader.TranslatePoint(new Point(), viewport).Y + lastHeader.ActualHeight - y;
            double target = viewer.VerticalOffset + y - Math.Max(0, viewport.ActualHeight - contextHeight);
            viewer.ScrollToVerticalOffset(Math.Max(0, target));
        }

        private static bool IsExpandedPath(TreeViewItem node)
        {
            for (TreeViewItem parent = LogicalTreeHelper.GetParent(node) as TreeViewItem;
                 parent != null; parent = LogicalTreeHelper.GetParent(parent) as TreeViewItem)
                if (!parent.IsExpanded)
                    return false;
            return true;
        }

        private void RealizeNode(TreeViewItem node)
        {
            Stack<TreeViewItem> path = new Stack<TreeViewItem>();
            for (TreeViewItem current = node; current != null;
                 current = LogicalTreeHelper.GetParent(current) as TreeViewItem)
                path.Push(current);
            ItemsControl owner = ResultsTree;
            while (path.Count > 0)
            {
                TreeViewItem child = path.Pop();
                owner.UpdateLayout();
                NavigationItemsPanel panel = FindVisualChild<NavigationItemsPanel>(owner);
                if (panel != null)
                    panel.ShowIndex(owner.Items.IndexOf(child));
                owner.UpdateLayout();
                if (path.Count > 0)
                    child.IsExpanded = true;
                owner = child;
            }
        }

        private static T FindVisualChild<T>(DependencyObject parent) where T : DependencyObject
        {
            for (int index = 0; index < VisualTreeHelper.GetChildrenCount(parent); index++)
            {
                DependencyObject child = VisualTreeHelper.GetChild(parent, index);
                T match = child as T ?? FindVisualChild<T>(child);
                if (match != null)
                    return match;
            }
            return null;
        }

        private Word.Document GetActiveDocument()
        {
            try
            {
                if (wordWindow != null)
                    return wordWindow.Document;
                return wordApplication != null && wordApplication.Documents.Count > 0
                    ? wordApplication.ActiveDocument : null;
            }
            catch
            {
                return null;
            }
        }

        private async Task<List<NavigationEntry>> GetEntriesAsync(Word.Document document, bool headings,
            CancellationToken token)
        {
            if (headings)
                return await GetHeadingsByStyleAsync(document, token);

            TocTreeSnapshot snapshot = await ReadTocSnapshotAsync(document, token, true);
            tocRangeSnapshots = snapshot.Ranges;
            return snapshot.Entries;
        }

        private async Task<TocTreeSnapshot> ReadTocSnapshotAsync(Word.Document document, CancellationToken token,
            bool reportProgress)
        {
            TocTreeSnapshot result = new TocTreeSnapshot();
            Word.TablesOfContents tocs = document.TablesOfContents;
            int count = tocs.Count;
            if (reportProgress)
                SetScanProgress("Reading table of contents", 0);
            for (int index = 1; index <= count; index++)
            {
                token.ThrowIfCancellationRequested();
                Word.Range range = tocs[index].Range;
                string text = range.Text;
                string xml = range.WordOpenXML;
                // Only managed XML parsing runs on a worker; Word stays on its UI thread.
                TocXmlSnapshot snapshot = await Task.Run(() => TocXmlParser.Parse(xml, token), token);
                token.ThrowIfCancellationRequested();
                result.Ranges.Add(new TocRangeSnapshot { Text = text });
                int tocIndex = index;
                foreach (TocXmlEntry entry in snapshot.Entries)
                {
                    int paragraphIndex = entry.ParagraphIndex;
                    result.Entries.Add(NavigationEntry.ForToc(entry.Text, entry.Level,
                        () => document.TablesOfContents[tocIndex].Range.Paragraphs[paragraphIndex].Range.Duplicate,
                        tocIndex, paragraphIndex));
                }
                if (reportProgress)
                    SetScanProgress("Reading table of contents", index * 100 / Math.Max(1, count));
            }
            return result;
        }

        private async Task<List<NavigationEntry>> GetHeadingsByStyleAsync(Word.Document document,
            CancellationToken token, bool reportProgress = true)
        {
            headingStyleNames = null;
            Word.Range content = document.Content;
            int start = content.Start;
            int end = content.End;
            Word.WdBuiltinStyle[] styles =
            {
                Word.WdBuiltinStyle.wdStyleHeading1,
                Word.WdBuiltinStyle.wdStyleHeading2,
                Word.WdBuiltinStyle.wdStyleHeading3,
                Word.WdBuiltinStyle.wdStyleHeading4
            };
            SortedDictionary<int, NavigationEntry> entries = new SortedDictionary<int, NavigationEntry>();
            if (reportProgress) SetScanProgress("Scanning headings", 0);

            for (int pass = 0; pass < styles.Length; pass++)
            {
                token.ThrowIfCancellationRequested();
                await PauseForInputAsync(token);
                Word.Range searchRange = content.Duplicate;
                searchRange.SetRange(start, end);
                Word.Find find = searchRange.Find;
                find.ClearFormatting();
                object style = styles[pass];
                find.set_Style(ref style);
                int cursor = start;
                int matches = 0;
                Stopwatch batch = Stopwatch.StartNew();

                while (cursor < end)
                {
                    token.ThrowIfCancellationRequested();
                    bool found = find.Execute(FindText: string.Empty, MatchCase: false,
                        MatchWholeWord: false, MatchWildcards: false, MatchSoundsLike: false,
                        MatchAllWordForms: false, Forward: true, Wrap: Word.WdFindWrap.wdFindStop,
                        Format: true, Replace: Word.WdReplace.wdReplaceNone);
                    if (!found)
                        break;

                    // A formatting match can span adjacent headings; advance one paragraph at a time.
                    Word.Range paragraph = searchRange.Paragraphs.First.Range;
                    int position = paragraph.Start;
                    int next = Math.Min(paragraph.End, end);
                    if (next <= cursor)
                        break;
                    string text = (paragraph.Text ?? string.Empty).Replace("\r", string.Empty)
                        .Replace("\a", string.Empty).Trim();
                    if (text.Length > 0)
                        entries[position] = new NavigationEntry(text, pass + 1, paragraph.Duplicate);

                    cursor = next;
                    int passPercent = end == start ? 100 : (int)(100L * (cursor - start) / (end - start));
                    if (reportProgress) SetScanProgress("Scanning headings", (pass * 100 + passPercent) / styles.Length);
                    searchRange.SetRange(cursor, end);
                    if (++matches % 16 == 0 || batch.ElapsedMilliseconds >= 8)
                    {
                        await PauseForInputAsync(token);
                        batch.Restart();
                    }
                }
                if (reportProgress) SetScanProgress("Scanning headings", (pass + 1) * 100 / styles.Length);
            }
            return new List<NavigationEntry>(entries.Values);
        }

        private void NavigateToEntry(NavigationEntry entry)
        {
            navigatingToEntry = true;
            pendingDocumentSelection = null;
            pendingSelectionDocument = null;
            try
            {
                FrameworkElement paneTarget = Keyboard.FocusedElement as FrameworkElement;
                if (paneTarget == null || !IsKeyboardFocusWithin)
                    paneTarget = nodes.Find(node => node.IsSelected) ?? (FrameworkElement)SearchTextBox;
                Word.Range range = entry.Range;
                PaneFocusDiagnostics.Record(this, "navigate_before_select");
                range.Select();
                PaneFocusDiagnostics.Record(this, "navigate_after_select");
                Word.Window window = wordWindow ?? wordApplication.ActiveWindow;
                Word.Range scrollRange = range;
                if (ModeSwitch.IsChecked == true)
                {
                    // A visible short range may not move; a longer range requests start alignment.
                    scrollRange = range.Duplicate;
                    scrollRange.SetRange(range.Start, window.Document.Content.End);
                }
                window.ScrollIntoView(scrollRange, true);
                PaneFocusDiagnostics.Record(this, "navigate_after_scroll");
                RequestPaneFocus(paneTarget, DispatcherPriority.ContextIdle);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, "Unable to navigate", MessageBoxButton.OK, MessageBoxImage.Warning);
            }
            finally
            {
                navigatingToEntry = false;
            }
        }
    }
}
