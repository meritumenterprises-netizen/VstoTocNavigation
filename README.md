# TOC / Headings Navigation for Word

A Windows desktop Microsoft Word VSTO add-in with a dockable navigation task
pane. It displays the document's table of contents or headings as an indented,
expandable tree and lets you jump to the corresponding text in Word.

## Task Pane

The **TOC / Headings** pane opens automatically for each regular Word document
window, including documents opened read-only. It initially docks on the right
and can be moved to the left using Word's task-pane docking controls.

The pane contains:

- A toggle with **TOC** on the left and **Headings** on the right. TOC is the
  default mode.
- A **Rebuild** button to the right of the toggle.
- A **Search for** text box.
- A tree that fills the remaining space.
- An in-pane progress indicator while a structure is being retrieved and built.

Each document window has its own pane and navigation state. Opening or creating
a different document initializes fresh TOC and Headings structures; entries from
the previous document are not carried over. The add-in keeps panes visible, so
closing a pane does not permanently hide it while the add-in is running.
Activation shows that window's pane immediately; a one-second visibility check
retries windows that are still opening or temporarily busy. A busy document does
not prevent other documents' panes from opening. Panes disposed by Word are
recreated for windows that remain open, without restarting scans in healthy panes.

## Navigation Modes

| Mode | Included styles | Clicking a node navigates to |
| --- | --- | --- |
| TOC | Word's built-in TOC 1, TOC 2, TOC 3, and TOC 4 styles inside actual table-of-contents objects | That entry inside the document's table of contents |
| Headings | Word's built-in Heading 1, Heading 2, Heading 3, and Heading 4 styles in the main document body | The heading itself in the document |

Nodes appear in document order, with lower levels nested beneath their parent
level. In Headings mode, when Heading 2 is absent beneath a Heading 1, following
Heading 3 nodes are grouped directly under that Heading 1. A Heading 2, when
present, remains the parent of subsequent Heading 3 nodes. Heading 4 normally
nests under Heading 3; missing intermediate heading levels fall back to the
nearest preceding lower-level heading. Branches are initially
expanded and can be collapsed. TOC entries retain
their displayed text, including page numbers when present. Multiple tables of
contents are read in document order.

In TOC mode, a document without a table-of-contents object displays
**No table of contents in this document**. The add-in does not search the entire
document for TOC styles when no such object exists.

Click a node's text to select its Word range and scroll that document window to
it. In Headings mode, navigation requests that the heading appear at the top of
the document view, rather than merely making it visible. Word's scroll limits
still apply near the end of the document. The pane restores its keyboard focus
after navigation without clearing the
Word selection. Clicking **Search for** restores editing focus only if needed,
without resetting an already focused editor or its caret/selection.
You can also press **Enter** on a selected tree node. TOC navigation stays within
the TOC rather than following its hyperlink to the corresponding heading.

In Headings mode, clicking a Heading 1, Heading 2, Heading 3, or Heading 4 in Word selects
and highlights its matching tree node. Collapsed ancestors expand and offscreen
nodes are brought into view. Matching uses document positions, not titles, so
duplicate heading texts remain distinct. This does not move Word's selection,
scroll Word again, steal keyboard focus, change the search query, or rebuild a
cache. Ordinary text and higher heading levels leave the tree selection unchanged.

In TOC mode, clicking an entry inside Word's table of contents likewise highlights
and reveals its matching tree node, expanding parents as needed. Clicking a
heading or ordinary text outside the TOC does not change the TOC tree selection.
This synchronization preserves Word focus, the search query, and the existing cache.

## Search

- Matching substrings are highlighted in yellow as you type, including repeated
  matches within the same node.
- Highlight updates are queued in small UI batches so editing and caret rendering
  do not wait for a full tree redraw; newer queries replace unfinished updates.
- Matching is case-insensitive and uses the current culture. Leading and
  trailing spaces in the query are ignored.
- Search highlights the tree; it does not filter out nonmatching nodes.
- An empty search box shows the entire tree without search highlights.
- Press **Enter** in the search box to repeat the current search, including
  revealing the first matching node if you have scrolled away from it.
- If the first matching node is outside the visible tree area, the pane scrolls
  to reveal it near the bottom, with up to two following visible nodes beneath
  it. Its ancestors are expanded as needed.
- Searching does not select text in Word or move the document's current selection.

## Caching And Rebuild

Opening a document initializes both TOC and Headings trees. Each tree is loaded
from its XML cache when available; only missing, unreadable, or invalid caches
are rebuilt from Word. The selected view is populated first, followed by the
other mode's hidden cache.
Switching modes, including the first switch, reuses the prepared nodes rather
than running another full scan. Cached trees retain their selection, expansion state,
and scroll position; the current search query is applied when they are shown.

**Rebuild** bypasses the cache for the currently selected mode only. In TOC mode
it rereads existing TOC entries; in Headings mode it reruns heading-style
searches. It does **not** generate or update Word's table-of-contents field and
does not modify document content. Use Word's own TOC update command to regenerate
the table first.

Rebuild is enabled in both modes once a document is ready, including immediately
after opening and after a completed rebuild. It is disabled while building or
when no document is available. A detected addition, removal, level change,
or text edit involving Heading 1-4 starts a ten-minute countdown
from the first detected change. The tree stays unchanged during that wait;
further edits do not restart the countdown. The `mm:ss` display beside Rebuild updates once per second
from that same deadline, starting at `10:00`. It shows `00:00` when idle or when
the deadline has elapsed, and resets after a successful rebuild. You may rebuild Headings manually
before the deadline. A successful Headings rebuild stops the countdown and leaves
Rebuild enabled; a later heading edit starts a new countdown.
If TOC is displayed when the deadline arrives, only the hidden Headings cache is
rebuilt, without changing modes. Rebuilding TOC manually does not clear pending
heading changes. Failed or canceled rebuilds keep the pending changes for retry.

### Persistent XML Caches

Caches for saved documents are stored in
`%APPDATA%\VstoTocNavigation` (the user's Roaming AppData folder). For a document
named `Report.docx`, the files are `Report.docx.toc.xml` and
`Report.docx.heading.xml`. Each file contains node text and level plus navigation
locations; TOC entries retain their TOC/paragraph identifiers and Headings retain
their Word range positions. These are plain XML files containing document titles
and heading text, so treat them as document-related data.

Initial builds and completed manual/automatic rebuilds write the corresponding
file, including automatic TOC updates while Headings is displayed and delayed
Headings rebuilds while TOC is displayed. Manual Rebuild bypasses the disk cache
for the selected mode. Files are prepared in the background and replaced
atomically; cancellation does not publish a partial file. Disk access failures
leave the in-memory trees usable.

The full document path is checked inside each file before loading it. Documents
with identical filenames in different folders share a filename slot, but never
load each other's cached structures; opening the other document rebuilds and
replaces that slot. Unsaved documents use only in-memory caches until they have
a saved path; their next rebuild can then write XML. Closing a document clears
its in-memory trees but does not delete its XML files.

Existing XML is preferred on reopening, not invalidated solely by a document's
modification timestamp. If a document was changed outside the current session,
cached text/positions can be stale; use Rebuild to retrieve its current structure.

## Automatic Updates

While the pane is loaded and visible, it checks the displayed mode for changes
approximately every 750 milliseconds:

- **Headings:** changes mark the cached structure as pending rather than updating
  its text or nodes immediately. Applying Heading 1,
  Heading 2, Heading 3, or Heading 4 to current/recently selected paragraphs, changing a
  cached heading's level, removing a cached heading, or editing its text
  schedules the ten-minute refresh described above.
  Normal-content edits, including inserted/deleted normal paragraphs,
  do not rebuild or invalidate either tree cache.
- **TOC:** inserting/removing a TOC or updating its displayed text in Word triggers
  an automatic refresh, without waiting for the Headings countdown. After Word
  updates a TOC, the add-in attempts to retain the selected
  entry by matching its level and title, even if its page number changed.
  The TOC cache is also created or refreshed while Headings is displayed,
  without switching modes or rescanning Headings. Documents without a TOC do not
  require a TOC-style scan.

Both structures are loaded or built on opening, even if their mode is never selected.
Interrupted initialization is retried by the document watcher. Pending changes retain an inactive Headings
cache until the manual or delayed rebuild replaces it. Use **Rebuild** for changes made
outside tracked editing ranges by external automation, or TOC formatting-only
changes that leave its displayed text unchanged. Selection preservation is
best-effort when entries are removed, renamed, or duplicated.

## Scanning And Rendering

Heading discovery uses Word's native style-search API in four passes instead
of inspecting every document paragraph. TOC discovery reads each TOC object's
range as a bulk Word Open XML snapshot and parses it outside Word's UI thread.
Word ranges for TOC nodes are resolved when navigation is requested.

Tree population is batched and virtualized. Replacement trees and labels are
prepared off-screen; the current tree stays unchanged until the complete result
is published in one UI update. Initial builds stay empty until ready. Cancelled
builds leave the previous tree intact. Work yields between preparation batches so
Word and the pane can process input. Switching modes or documents cancels obsolete
work. Individual Word COM calls still run on Word's UI thread and can take time
for large or busy documents.

Progress appears inside the pane, not in a separate modal dialog. The percentage
describes structure retrieval: document-position progress across the four
heading searches, or completed TOC snapshots. Tree construction can continue
after this reaches 100%; the progress area disappears when the refresh finishes.

The UI is WPF, hosted in the WinForms control required by VSTO. Text uses Segoe
UI, Display formatting, ClearType, layout rounding, and pixel snapping on an
opaque background. Office host DPI scaling can still affect appearance,
particularly across monitors with different scaling settings.

## Scope And Limitations

- Requires Windows desktop Word; this is not a Word web add-in.
- Includes levels 1-4 only. Custom styles and higher heading or TOC levels are
  not included.
- Headings outside the main document body are not searched.
- Ordinary read-only documents are supported. Protected View is a separate
  security mode and has not been validated.
- The add-in is a navigation tool, not a document editor or a TOC generator.

## Development And Verification

The solution targets **.NET Framework 4.8** and uses **VSTO 4.0**, Word COM
interop, and WPF. Build with Visual Studio/MSBuild and the Office/VSTO tooling.
Manifest signing is enabled in the project, so a usable signing certificate must
be configured on the build machine.

Visual Studio's VSTO build registers the add-in with Word even without publishing
or running an installer. Stopping debugging does not remove that registration.
Debug builds therefore initialize the pane when a debugger is attached at
startup (F5), or when running as an installed ClickOnce add-in. Published and
installed Debug builds work in standalone Word just like Release builds; the
runtime's `ApplicationDeployment.IsNetworkDeployed` identifies the ClickOnce
installation even when installed from a local folder rather than a website.
A Debug assembly loaded only through leftover development registration skips
pane creation, document events, and timers without a debugger. Start Without
Debugging (Ctrl+F5) also skips initialization for that uninstalled development
copy. Attaching a debugger later does not activate an already skipped add-in;
launch a fresh debugging session instead. Use Visual Studio's Clean command to
remove development registration entirely.

After building the Debug configuration, run the checks from the project root:

```powershell
powershell.exe -NoProfile -STA -File .\tests\Verify-WpfPane.ps1
powershell.exe -NoProfile -STA -File .\tests\Verify-PaneFocus.ps1
powershell.exe -NoProfile -STA -File .\tests\Verify-DocumentEdits.ps1
powershell.exe -NoProfile -STA -File .\tests\Verify-HeadingSelection.ps1
powershell.exe -NoProfile -STA -File .\tests\Verify-TextRendering.ps1
powershell.exe -NoProfile -STA -File .\tests\Verify-PersistentCaches.ps1
```

These checks use Windows PowerShell and .NET Framework. They cover WPF tree
behavior, search highlights, caching, mode-specific Rebuild, TOC XML parsing,
native heading-search behavior, document/window lifecycle, search focus recovery
after navigation, native character input, ordinary-edit cache preservation,
heading-style edits, visible/hidden TOC refreshes, persistent XML round trips,
scan-free reopening, cache corruption and I/O failures, and offscreen text
rendering. Word interactions are tested with COM-interface mocks; these checks
do not replace live Word testing or verify monitor-specific Office DPI scaling.

For diagnosing Office focus handoffs, the add-in writes up to 400 metadata-only
records per process to `%TEMP%\VstoTocNavigation-focus-<process-id>.log`. Records
include the loaded build ID, window handles, focused control types, and mouse
capture state; document content and search text are not recorded.
Log writes run in the background rather than inside keyboard/edit handlers.
