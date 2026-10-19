$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase
[Threading.SynchronizationContext]::SetSynchronizationContext(
    [Windows.Threading.DispatcherSynchronizationContext]::new([Windows.Threading.Dispatcher]::CurrentDispatcher))
$projectRoot = Split-Path $PSScriptRoot -Parent
$null = [Reflection.Assembly]::LoadFrom((Join-Path $projectRoot 'obj\Debug\Interop.Microsoft.Office.Interop.Word.dll'))
Add-Type -Path @((Join-Path $PSScriptRoot 'NativeHeadingSearchProbe.cs'), (Join-Path $PSScriptRoot 'WindowPaneLifecycleProbe.cs')) -ReferencedAssemblies @(
    (Join-Path $projectRoot 'obj\Debug\Interop.Microsoft.Office.Interop.Word.dll'), 'System', 'System.Core')
$assembly = [Reflection.Assembly]::LoadFrom((Join-Path $projectRoot 'bin\Debug\VstoTocNavigation.dll'))
$parserType = $assembly.GetType('VstoTocNavigation.TocXmlParser', $true)
$parserMethod = $parserType.GetMethod('Parse')
$parserArguments = New-Object object[] 2
$parserArguments[0] = (Get-Content (Join-Path $PSScriptRoot 'TocSnapshot.xml') -Raw).PSObject.BaseObject
$parserArguments[1] = [Threading.CancellationToken]::None
$parsed = $parserMethod.Invoke($null, $parserArguments)
if ($parsed.ParagraphCount -ne 9 -or $parsed.Entries.Count -ne 5 -or
    $parsed.Entries[0].Text -ne "Repeated title`t4" -or $parsed.Entries[0].Level -ne 1 -or $parsed.Entries[0].ParagraphIndex -ne 2 -or
    $parsed.Entries[1].Text -ne "A & B`t5" -or $parsed.Entries[1].Level -ne 2 -or
    $parsed.Entries[2].Text -ne "Repeated title`t9" -or $parsed.Entries[2].ParagraphIndex -ne 6 -or
    $parsed.Entries[3].Text -ne "Fourth level`t10" -or $parsed.Entries[3].Level -ne 4 -or $parsed.Entries[3].ParagraphIndex -ne 7 -or
    $parsed.Entries[4].Text -ne "Fourth level alias`t11" -or $parsed.Entries[4].Level -ne 4 -or $parsed.Entries[4].ParagraphIndex -ne 8) {
    throw 'Bulk TOC parsing failed localized styles, hyperlinks, field results, deleted text, duplicate titles or paragraph indexing.'
}
$viewType = $assembly.GetType('VstoTocNavigation.NavigationPaneView', $true)
$entryType = $assembly.GetType('VstoTocNavigation.NavigationEntry', $true)
$flags = [Reflection.BindingFlags]'Instance, NonPublic'
$view = [Activator]::CreateInstance($viewType, [object[]]@($null))
$tree = $viewType.GetField('ResultsTree', $flags).GetValue($view)
$search = $viewType.GetField('SearchTextBox', $flags).GetValue($view)
$switch = $viewType.GetField('ModeSwitch', $flags).GetValue($view)
$nodes = $viewType.GetField('nodes', $flags).GetValue($view)
if ([Windows.Media.TextOptions]::GetTextFormattingMode($view) -ne [Windows.Media.TextFormattingMode]::Display -or
    [Windows.Media.TextOptions]::GetTextRenderingMode($view) -ne [Windows.Media.TextRenderingMode]::ClearType -or
    -not $view.UseLayoutRounding -or -not $view.SnapsToDevicePixels) {
    throw 'The pane must use screen-oriented text formatting and pixel-aligned layout.'
}

function Assert($condition, $message) {
    if (-not $condition) { throw $message }
}

function Press-SearchEnter {
    $key = [Windows.Input.KeyEventArgs]::new([Windows.Input.Keyboard]::PrimaryDevice,
        [Windows.PresentationSource]::FromVisual($search), [Environment]::TickCount, [Windows.Input.Key]::Enter)
    $key.RoutedEvent = [Windows.UIElement]::PreviewKeyDownEvent
    $search.RaiseEvent($key)
    Assert ($key.Handled) 'Search Enter must be handled without forwarding it to Word.'
    Pump-Layout
}

function Pump-Layout {
    $view.UpdateLayout()
    $frame = New-Object System.Windows.Threading.DispatcherFrame
    $callback = [Action]{ $frame.Continue = $false }.GetNewClosure()
    $null = $view.Dispatcher.BeginInvoke([Windows.Threading.DispatcherPriority]::ApplicationIdle, $callback)
    [Windows.Threading.Dispatcher]::PushFrame($frame)
    $view.UpdateLayout()
}

function Find-Visual($parent, $type) {
    for ($index = 0; $index -lt [Windows.Media.VisualTreeHelper]::GetChildrenCount($parent); $index++) {
        $child = [Windows.Media.VisualTreeHelper]::GetChild($parent, $index)
        if ($type.IsInstanceOfType($child)) { return $child }
        $found = Find-Visual $child $type
        if ($null -ne $found) { return $found }
    }
}

function Assert-Context($index) {
    $header = $nodes[$index].Header
    $last = $nodes[[Math]::Min($index + 2, $nodes.Count - 1)].Header
    Assert ($header.IsVisible -and $header.ActualHeight -gt 0 -and $last.IsVisible -and $last.ActualHeight -gt 0) 'Matching and context rows must actually be realized.'
    $top = $header.TranslatePoint([Windows.Point]::new(0, 0), $viewport).Y
    $bottom = $last.TranslatePoint([Windows.Point]::new(0, 0), $viewport).Y + $last.ActualHeight
    Assert ($top -ge -0.5 -and $bottom -le $viewport.ActualHeight + 0.5) 'Match and following rows must fit in the viewport.'
}

function Wait-Task($task) {
    $timeout = [Diagnostics.Stopwatch]::StartNew()
    while (-not $task.IsCompleted) {
        Pump-Layout
        if ($timeout.Elapsed.TotalSeconds -gt 30) { throw 'Timed out waiting for the UI operation.' }
        Start-Sleep -Milliseconds 5
    }
    $null = $task.GetAwaiter().GetResult()
    Pump-Layout
}

function Invoke-Snapshot($snapshot) {
    $arguments = New-Object object[] 2
    $arguments[0] = $snapshot
    $arguments[1] = [Threading.CancellationToken]::None
    Wait-Task ($syncMethod.Invoke($view, $arguments))
}

function Start-Render($snapshot, $token) {
    $arguments = New-Object object[] 4
    $arguments[0] = $snapshot
    $arguments[1] = $token
    $arguments[2] = $false
    $arguments[3] = -1
    return $renderMethod.Invoke($view, $arguments)
}

function Invoke-Render($snapshot) {
    Wait-Task (Start-Render $snapshot ([Threading.CancellationToken]::None))
}

function Wait-Refresh($target) {
    $timeout = [Diagnostics.Stopwatch]::StartNew()
    while ($viewType.GetField('refreshRequestPending', $flags).GetValue($target) -or
           $null -ne $viewType.GetField('refreshCancellation', $flags).GetValue($target)) {
        Pump-Layout
        if ($timeout.Elapsed.TotalSeconds -gt 30) { throw 'Timed out waiting for refresh.' }
        Start-Sleep -Milliseconds 5
    }
}

# A hidden native host exercises real WPF templates and scrolling without opening Word.
$parameters = New-Object Windows.Interop.HwndSourceParameters('WPF verification')
$parameters.Width = 360
$parameters.Height = 480
$parameters.WindowStyle = [int]::MinValue
$source = New-Object Windows.Interop.HwndSource($parameters)
try {
    $source.RootVisual = $view
    Pump-Layout
    Assert ($switch.IsChecked -eq $false) 'TOC must be the default mode.'
    $switch.IsChecked = $true
    Pump-Layout
    $timer = $viewType.GetField('documentRefreshTimer', $flags).GetValue($view)
    Assert ($timer.IsEnabled) 'Headings mode must enable automatic refresh.'
    $thumb = $switch.Template.FindName('Thumb', $switch)
    Assert ($thumb.HorizontalAlignment -eq 'Right') 'Headings must put the thumb on the right.'
    $switch.IsChecked = $false
    Pump-Layout
    Assert ($timer.IsEnabled) 'TOC mode must also enable automatic refresh.'
    Assert ($thumb.HorizontalAlignment -eq 'Left') 'TOC must put the thumb on the left.'
    $switch.IsChecked = $true
    Pump-Layout
    $timer.Stop()

    $tree.Items.Clear()
    for ($number = 1; $number -le 60; $number++) {
        $text = 'Item {0}' -f $number
        if ($number -eq 35) { $text += ' / Item 35' }
        $level = (($number - 1) % 3) + 1
        $entry = [Activator]::CreateInstance($entryType, [object[]]@($text, $level, $null))
        $header = New-Object Windows.Controls.TextBlock
        $header.MinHeight = 24
        $header.Padding = [Windows.Thickness]::new(0, 3, 0, 3)
        $header.Text = $text
        $node = New-Object Windows.Controls.TreeViewItem
        $node.Header = $header
        $node.Tag = $entry
        $node.IsExpanded = $true
        if ($level -eq 1) { $null = $tree.Items.Add($node); $root = $node }
        else { $null = $root.Items.Add($node) }
        $nodes.Add($node)
    }
    Pump-Layout
    Assert ([Windows.Media.TextOptions]::GetTextFormattingMode($nodes[0].Header) -eq [Windows.Media.TextFormattingMode]::Display) 'Tree labels must inherit screen text formatting.'
    Assert ([Windows.Media.TextOptions]::GetTextRenderingMode($nodes[0].Header) -eq [Windows.Media.TextRenderingMode]::ClearType) 'Tree labels must inherit ClearType rendering.'
    $viewer = Find-Visual $tree ([Windows.Controls.ScrollViewer])
    $viewport = Find-Visual $viewer ([Windows.Controls.ScrollContentPresenter])
    Assert ($viewport.ActualHeight -gt 0) 'WPF viewport must be laid out.'

    $search.Text = 'Item 35'
    Pump-Layout
    Assert-Context 34
    $yellowRuns = @($nodes[34].Header.Inlines | Where-Object { $_.Background -eq [Windows.Media.Brushes]::Yellow })
    Assert ($yellowRuns.Count -eq 2) 'All occurrences should be highlighted.'
    $search.Text = 'Item 5'
    $yellowRuns = @($nodes[34].Header.Inlines | Where-Object { $_.Background -eq [Windows.Media.Brushes]::Yellow })
    Assert ($yellowRuns.Count -eq 2) 'TextChanged must return before repainting tree labels.'
    $search.Text = 'Item 40'
    Pump-Layout
    Assert (@($nodes[4].Header.Inlines | Where-Object { $_.Background -eq [Windows.Media.Brushes]::Yellow }).Count -eq 0) 'A superseded query must not leave stale highlights.'
    Assert (@($nodes[39].Header.Inlines | Where-Object { $_.Background -eq [Windows.Media.Brushes]::Yellow }).Count -eq 1) 'Only the latest queued query must finish highlighting.'
    $search.Text = 'Item 35'
    Pump-Layout
    $offset = $viewer.VerticalOffset
    $search.Text = 'ITEM 35'
    Pump-Layout
    Assert ([Math]::Abs($viewer.VerticalOffset - $offset) -lt 0.5) 'Visible matches must preserve scrolling.'
    Press-SearchEnter
    Assert ([Math]::Abs($viewer.VerticalOffset - $offset) -lt 0.5) 'Enter on a visible match must preserve scrolling.'
    $viewer.ScrollToEnd()
    Pump-Layout
    Assert ($viewer.VerticalOffset -gt $offset) 'Repeated-search test must first scroll away from the matching node.'
    Press-SearchEnter
    Assert ($search.Text -eq 'ITEM 35') 'Enter must repeat the unchanged query.'
    Assert-Context 34
    $offset = $viewer.VerticalOffset
    $search.Text = ''
    Pump-Layout
    Assert ([Math]::Abs($viewer.VerticalOffset - $offset) -lt 0.5) 'Empty searches must preserve scrolling.'
    Press-SearchEnter
    Assert ([Math]::Abs($viewer.VerticalOffset - $offset) -lt 0.5) 'Enter on an empty query must preserve scrolling.'
    $search.Text = 'missing text'
    Pump-Layout
    Assert ([Math]::Abs($viewer.VerticalOffset - $offset) -lt 0.5) 'Unmatched searches must preserve scrolling.'
    Press-SearchEnter
    Assert ([Math]::Abs($viewer.VerticalOffset - $offset) -lt 0.5) 'Enter on an unmatched query must preserve scrolling.'
    $search.Text = 'Item 5'
    Pump-Layout
    Assert-Context 4
    $nodes[33].IsExpanded = $false
    Pump-Layout
    $search.Text = 'Item 35'
    Pump-Layout
    Assert ($nodes[33].IsExpanded) 'Searching a collapsed branch must expand its parent.'
    Assert-Context 34
    $search.Text = 'Item 60'
    Pump-Layout
    Assert-Context 59

    $search.Text = 'Item 35'
    Pump-Layout
    $bitmap = New-Object Windows.Media.Imaging.RenderTargetBitmap(360, 480, 96, 96, ([Windows.Media.PixelFormats]::Pbgra32))
    $bitmap.Render($view)
    $encoder = New-Object Windows.Media.Imaging.PngBitmapEncoder
    $encoder.Frames.Add([Windows.Media.Imaging.BitmapFrame]::Create($bitmap))
    $stream = [IO.File]::Create((Join-Path $projectRoot 'bin\Debug\wpf-pane-verification.png'))
    try { $encoder.Save($stream) } finally { $stream.Dispose() }

    $view.Width = 220
    $view.Height = 300
    $search.Text = ''
    $viewer.ScrollToTop()
    Pump-Layout
    $countdown = $viewType.GetField('RebuildCountdown', $flags).GetValue($view)
    $rebuildButton = $viewType.GetField('RebuildButton', $flags).GetValue($view)
    $countdownPosition = $countdown.TranslatePoint([Windows.Point]::new(0, 0), $view)
    $buttonPosition = $rebuildButton.TranslatePoint([Windows.Point]::new(0, 0), $view)
    $searchPosition = $search.TranslatePoint([Windows.Point]::new(0, 0), $view)
    Assert ($countdownPosition.X -ge $buttonPosition.X + $rebuildButton.ActualWidth - 0.5 -and
            $countdownPosition.X + $countdown.ActualWidth -le $view.ActualWidth -and
            $countdownPosition.Y + $countdown.ActualHeight -le $searchPosition.Y) 'The countdown must remain next to Rebuild and inside a narrow pane without overlapping Search.'
    $search.Text = 'Item 35'
    Pump-Layout
    Assert-Context 34
    $bitmap = New-Object Windows.Media.Imaging.RenderTargetBitmap(220, 300, 96, 96, ([Windows.Media.PixelFormats]::Pbgra32))
    $drawing = New-Object Windows.Media.DrawingVisual
    $context = $drawing.RenderOpen()
    try {
        $brush = New-Object Windows.Media.VisualBrush($view)
        $context.DrawRectangle($brush, $null, [Windows.Rect]::new(0, 0, 220, 300))
    } finally { $context.Close() }
    $bitmap.Render($drawing)
    $encoder = New-Object Windows.Media.Imaging.PngBitmapEncoder
    $encoder.Frames.Add([Windows.Media.Imaging.BitmapFrame]::Create($bitmap))
    $stream = [IO.File]::Create((Join-Path $projectRoot 'bin\Debug\wpf-pane-narrow-verification.png'))
    try { $encoder.Save($stream) } finally { $stream.Dispose() }

    $syncMethod = $viewType.GetMethod('SynchronizeEntriesAsync', $flags)
    $renderMethod = $viewType.GetMethod('RenderEntriesAsync', $flags)
    $snapshotType = $syncMethod.GetParameters()[0].ParameterType
    $snapshot = [Activator]::CreateInstance($snapshotType)
    foreach ($item in $nodes) { $snapshot.Add($item.Tag) }
    $originalNode = $nodes[34]
    $originalNode.IsSelected = $true
    $nodes[39].IsExpanded = $false
    Pump-Layout
    $originalOffset = $viewer.VerticalOffset
    $snapshot[34] = [Activator]::CreateInstance($entryType, [object[]]@('Updated Item 35 heading', 2, $null))
    Invoke-Snapshot $snapshot
    Pump-Layout
    Assert ([object]::ReferenceEquals($nodes[34], $originalNode)) 'Heading text edits must reuse the tree node.'
    Assert ($nodes[34].Header.Text -eq 'Updated Item 35 heading') ('Edited heading text must appear in the tree. Header: {0}; entry: {1}' -f $nodes[34].Header.Text, $nodes[34].Tag.Text)
    Assert ($nodes[34].IsSelected) 'Heading text edits must preserve selection.'
    Assert (-not $nodes[39].IsExpanded) 'Heading text edits must preserve collapsed branches.'
    Assert ([Math]::Abs($viewer.VerticalOffset - $originalOffset) -lt 0.5) 'Heading text edits must preserve scrolling.'
    $yellowRuns = @($nodes[34].Header.Inlines | Where-Object { $_.Background -eq [Windows.Media.Brushes]::Yellow })
    Assert ($yellowRuns.Count -eq 1) 'Edited heading text must keep search highlighting current.'
    Invoke-Snapshot $snapshot
    Pump-Layout
    Assert ([object]::ReferenceEquals($nodes[34], $originalNode)) 'Unchanged heading snapshots must reuse nodes.'
    $snapshot.Add([Activator]::CreateInstance($entryType, [object[]]@('New heading', 1, $null)))
    Invoke-Snapshot $snapshot
    Pump-Layout
    Assert ($nodes.Count -eq 61 -and $nodes[60].Header.Text -eq 'New heading') 'New headings must appear automatically.'
    $snapshot.RemoveAt(60)
    Invoke-Snapshot $snapshot
    Pump-Layout
    Assert ($nodes.Count -eq 60) 'Deleted headings must disappear automatically.'
    $switch.IsChecked = $false
    Pump-Layout
    $timer.Stop()
    $toc = [Activator]::CreateInstance($snapshotType)
    foreach ($text in @("Introduction`t1", "Methods`t3", "Methods`t5", "Conclusion`t8")) {
        $toc.Add([Activator]::CreateInstance($entryType, [object[]]@($text, 1, $null)))
    }
    Invoke-Render $toc
    Pump-Layout
    $nodes[2].IsSelected = $true
    $toc[2] = [Activator]::CreateInstance($entryType, [object[]]@("Methods`t7", 1, $null))
    Invoke-Snapshot $toc
    Assert ($nodes[2].IsSelected -and $nodes[2].Header.Text -eq "Methods`t7") 'Page-number changes must preserve the selected duplicate TOC entry.'
    $toc.Insert(0, [Activator]::CreateInstance($entryType, [object[]]@("Preface`t1", 1, $null)))
    Invoke-Snapshot $toc
    Assert ($nodes[3].IsSelected) 'TOC insertion must preserve the selected duplicate entry.'
    $toc.RemoveAt(0)
    Invoke-Snapshot $toc
    Assert ($nodes[2].IsSelected) 'TOC deletion must preserve the selected entry.'
    $selected = $toc[2]
    $toc.RemoveAt(2)
    $toc.Insert(0, $selected)
    Invoke-Snapshot $toc
    Assert ($nodes[0].IsSelected) 'Reordered TOC entries must preserve selection.'

    $switch.IsChecked = $true
    Pump-Layout
    $timer.Stop()
    $gaps = [Activator]::CreateInstance($snapshotType)
    foreach ($level in @(3, 1, 3, 3, 2, 3, 1, 3, 3)) {
        $gaps.Add([Activator]::CreateInstance($entryType, [object[]]@(('Heading level {0}' -f $level), $level, $null)))
    }
    Invoke-Render $gaps
    Assert ($tree.Items.Count -eq 3) 'Only an orphan Heading 3 and the two Heading 1 nodes should be roots.'
    Assert ([object]::ReferenceEquals([Windows.LogicalTreeHelper]::GetParent($nodes[2]), $nodes[1]) -and
            [object]::ReferenceEquals([Windows.LogicalTreeHelper]::GetParent($nodes[3]), $nodes[1])) 'Consecutive Heading 3 nodes without Heading 2 must be siblings under the preceding Heading 1.'
    Assert ([object]::ReferenceEquals([Windows.LogicalTreeHelper]::GetParent($nodes[5]), $nodes[4])) 'Heading 3 must still use Heading 2 when one exists.'
    Assert ([object]::ReferenceEquals([Windows.LogicalTreeHelper]::GetParent($nodes[7]), $nodes[6]) -and
            [object]::ReferenceEquals([Windows.LogicalTreeHelper]::GetParent($nodes[8]), $nodes[6])) 'A new Heading 1 must reset the previous Heading 2 parent.'
    Assert ($nodes[2].Tag.Level -eq 3 -and $nodes[7].Tag.Level -eq 3) 'Grouping must preserve the original heading style levels.'
    $fourLevelGaps = [Activator]::CreateInstance($snapshotType)
    foreach ($level in @(1, 2, 3, 4, 4, 1, 4, 2, 4)) {
        $fourLevelGaps.Add([Activator]::CreateInstance($entryType, [object[]]@(('Fourth-level hierarchy {0}' -f $level), $level, $null)))
    }
    Invoke-Render $fourLevelGaps
    Assert ([object]::ReferenceEquals([Windows.LogicalTreeHelper]::GetParent($nodes[3]), $nodes[2]) -and
            [object]::ReferenceEquals([Windows.LogicalTreeHelper]::GetParent($nodes[4]), $nodes[2])) 'Consecutive Heading 4 nodes must be siblings under Heading 3.'
    Assert ([object]::ReferenceEquals([Windows.LogicalTreeHelper]::GetParent($nodes[6]), $nodes[5]) -and
            [object]::ReferenceEquals([Windows.LogicalTreeHelper]::GetParent($nodes[8]), $nodes[7])) 'Heading 4 must use Heading 1 or Heading 2 when deeper parents are missing.'
    $switch.IsChecked = $false
    Pump-Layout
    $timer.Stop()
    Invoke-Render $gaps
    Assert ($tree.Items.Contains($nodes[2]) -and $tree.Items.Contains($nodes[7])) 'The Heading-only fallback must not change TOC grouping.'

    $large = [Activator]::CreateInstance($snapshotType)
    for ($number = 0; $number -lt 600; $number++) {
        $large.Add([Activator]::CreateInstance($entryType, [object[]]@(('Large heading {0}' -f $number), 1, $null)))
    }
    $previousNodes = @($nodes)
    $previousRoots = @($tree.Items)
    $task = Start-Render $large ([Threading.CancellationToken]::None)
    Assert (-not $task.IsCompleted) 'Large tree generation must yield to input.'
    Assert ($nodes.Count -eq $previousNodes.Count -and [object]::ReferenceEquals($nodes[0], $previousNodes[0]) -and [object]::ReferenceEquals($tree.Items[0], $previousRoots[0])) 'Building must leave the previous tree attached and unchanged.'
    $probe = @{ Ran = $false; Partial = $false }
    $callback = [Action]{
        $probe.Ran = $true
        $probe.Partial = $nodes.Count -eq $previousNodes.Count -and [object]::ReferenceEquals($nodes[0], $previousNodes[0])
    }.GetNewClosure()
    $null = $view.Dispatcher.BeginInvoke([Windows.Threading.DispatcherPriority]::Input, $callback)
    Wait-Task $task
    Assert ($probe.Ran -and $probe.Partial -and $nodes.Count -eq 600) 'Input must run while the list is being built.'
    $replacementText = [Activator]::CreateInstance($snapshotType)
    for ($number = 0; $number -lt 600; $number++) {
        $replacementText.Add([Activator]::CreateInstance($entryType, [object[]]@(('Replacement heading {0}' -f $number), 1, $null)))
    }
    $originalFirstNode = $nodes[0]
    $cancelText = New-Object Threading.CancellationTokenSource
    $textTask = $syncMethod.Invoke($view, [object[]]@($replacementText, $cancelText.Token))
    Assert (-not $textTask.IsCompleted -and $nodes[0].Tag.Text -eq 'Large heading 0' -and $nodes[0].Header.Text -eq 'Large heading 0') 'Text refreshes must not publish their first batch early.'
    $cancelText.Cancel()
    while (-not $textTask.IsCompleted) { Pump-Layout; Start-Sleep -Milliseconds 5 }
    Assert ($textTask.IsCanceled -and $nodes[0].Tag.Text -eq 'Large heading 0' -and $nodes[599].Tag.Text -eq 'Large heading 599') 'Cancelling a text refresh must retain all original entries.'
    $cancelText.Dispose()
    Invoke-Snapshot $replacementText
    Assert ([object]::ReferenceEquals($nodes[0], $originalFirstNode) -and $nodes[0].Header.Text -eq 'Replacement heading 0' -and $nodes[599].Header.Text -eq 'Replacement heading 599') ('A finished text refresh must publish all labels while preserving node identity. Same node: {0}; first: {1}; last: {2}; tag: {3}; inlines: {4}' -f [object]::ReferenceEquals($nodes[0], $originalFirstNode), $nodes[0].Header.Text, $nodes[599].Header.Text, $nodes[599].Tag.Text, (@($nodes[599].Header.Inlines | ForEach-Object {$_.Text}) -join '|'))
    Invoke-Snapshot $large
    $search.Text = 'Large heading'
    $highlightProbe = @{ Partial = $false; InputRan = $false }
    $duringHighlights = [Action]{
        $highlighted = @($nodes | Where-Object {
            @($_.Header.Inlines | Where-Object { $_.Background -eq [Windows.Media.Brushes]::Yellow }).Count -gt 0
        }).Count
        $highlightProbe.Partial = $highlighted -gt 0 -and $highlighted -lt 600
        $newQuery = [Action]{
            $highlightProbe.InputRan = $true
            $search.Text = 'Large heading 599'
        }.GetNewClosure()
        $null = $view.Dispatcher.BeginInvoke([Windows.Threading.DispatcherPriority]::Input, $newQuery)
    }.GetNewClosure()
    $null = $view.Dispatcher.BeginInvoke([Windows.Threading.DispatcherPriority]::Background, $duringHighlights)
    Pump-Layout
    Assert ($highlightProbe.Partial -and $highlightProbe.InputRan) 'Highlighting must yield between batches and allow a new query before finishing.'
    $highlighted = @($nodes | Where-Object {
        @($_.Header.Inlines | Where-Object { $_.Background -eq [Windows.Media.Brushes]::Yellow }).Count -gt 0
    })
    Assert ($highlighted.Count -eq 1 -and [object]::ReferenceEquals($highlighted[0], $nodes[599])) 'A query typed mid-pass must cancel stale work and finish only its own highlights.'
    $cancellation = New-Object Threading.CancellationTokenSource
    $task = Start-Render $large $cancellation.Token
    $cancellation.Cancel()
    while (-not $task.IsCompleted) { Pump-Layout; Start-Sleep -Milliseconds 5 }
    Assert ($task.IsCanceled) 'Cancelled builds must stop.'
    Assert ($nodes.Count -eq 600 -and [object]::ReferenceEquals($nodes[0], $originalFirstNode)) 'Cancelling a structural build must keep the complete previous tree.'
    $cancellation.Dispose()
    Invoke-Render $toc
    Assert ($nodes.Count -eq 4) 'A fresh build must replace cancelled work.'
    $viewType.GetMethod('ClearDisplayedTree', $flags).Invoke($view, $null)
    $nodes.Clear()
    $task = Start-Render $large ([Threading.CancellationToken]::None)
    Assert (-not $task.IsCompleted -and $nodes.Count -eq 0 -and $tree.Items.Count -eq 0) 'An initial build must remain empty until the full tree is ready.'
    Wait-Task $task
    Assert ($nodes.Count -eq 600 -and $tree.Items.Count -eq 600) 'An initial build must publish the whole tree at completion.'

    $nativeTask = [NativeHeadingSearchProbe]::Start($view, [Threading.CancellationToken]::None)
    Wait-Task $nativeTask
    [NativeHeadingSearchProbe]::Verify($nativeTask)
    $nativeCancellation = New-Object Threading.CancellationTokenSource
    $nativeCancellation.Cancel()
    $nativeTask = [NativeHeadingSearchProbe]::Start($view, $nativeCancellation.Token)
    Assert ($nativeTask.IsCanceled -and [NativeHeadingSearchProbe]::ExecuteCount -eq 0) 'Cancelled native scans must not execute a style search.'
    $nativeCancellation.Dispose()

    $progressMethod = $viewType.GetMethod('SetScanProgress', $flags)
    $null = $progressMethod.Invoke($view, [object[]]@('Scanning headings', 37))
    Pump-Layout
    $percent = $viewType.GetField('ScanPercentage', $flags).GetValue($view)
    $bar = $viewType.GetField('ScanProgress', $flags).GetValue($view)
    $status = $viewType.GetField('ScanStatus', $flags).GetValue($view)
    Assert ($status.IsVisible -and $percent.Text -eq '37%' -and $bar.Value -eq 37) 'Progress must be visible inside the task pane.'
    $null = $progressMethod.Invoke($view, [object[]]@('Building tree', 100))
    Assert ($percent.Text -eq '100%') 'Completed scanning must display 100%.'
    $bitmap = New-Object Windows.Media.Imaging.RenderTargetBitmap(220, 300, 96, 96, ([Windows.Media.PixelFormats]::Pbgra32))
    $drawing = New-Object Windows.Media.DrawingVisual
    $context = $drawing.RenderOpen()
    try {
        $brush = New-Object Windows.Media.VisualBrush($view)
        $context.DrawRectangle($brush, $null, [Windows.Rect]::new(0, 0, 220, 300))
    } finally { $context.Close() }
    $bitmap.Render($drawing)
    $encoder = New-Object Windows.Media.Imaging.PngBitmapEncoder
    $encoder.Frames.Add([Windows.Media.Imaging.BitmapFrame]::Create($bitmap))
    $stream = [IO.File]::Create((Join-Path $projectRoot 'bin\\Debug\\pane-progress-verification.png'))
    try { $encoder.Save($stream) } finally { $stream.Dispose() }
    $view.RefreshTree()
    Assert ($viewType.GetField('refreshRequestPending', $flags).GetValue($view)) 'Refresh must queue its Word access.'
    Pump-Layout

    $activeField = $viewType.GetField('refreshCancellation', $flags)
    $active = New-Object Threading.CancellationTokenSource
    $activeField.SetValue($view, $active)
    $viewType.GetField('scanningHeadings', $flags).SetValue($view, $false)
    $null = $progressMethod.Invoke($view, [object[]]@('Scanning table of contents', 37))
    1..4 | ForEach-Object { $view.RefreshTree() }
    Pump-Layout
    Assert ([object]::ReferenceEquals($activeField.GetValue($view), $active) -and -not $active.IsCancellationRequested) 'Repeated document events must not restart an active scan.'
    Assert ($bar.Value -eq 37) 'Repeated document events must not reset scan progress.'
    $activeField.SetValue($view, $null)
    $active.Dispose()
    $status.Visibility = [Windows.Visibility]::Collapsed
    $tickMethod = $viewType.GetMethod('DocumentRefreshTimer_Tick', $flags)
    $tickArguments = New-Object object[] 2
    $tickArguments[0] = $null
    $tickArguments[1] = [EventArgs]::Empty
    1..4 | ForEach-Object {
        $null = $tickMethod.Invoke($view, $tickArguments)
        Pump-Layout
    }
    Assert (-not $viewType.GetField('refreshRequestPending', $flags).GetValue($view) -and $null -eq $activeField.GetValue($view)) 'Watcher ticks must not queue full scans without a document change.'
    Assert ($status.Visibility -eq [Windows.Visibility]::Collapsed) 'Idle watcher ticks must keep progress hidden.'
    $emptyArguments = New-Object object[] 1
    $emptyArguments[0] = $null
    $null = $viewType.GetMethod('ShowNoTableOfContents', $flags).Invoke($view, $emptyArguments)
    Assert ($nodes.Count -eq 0 -and $tree.Items.Count -eq 1 -and $tree.Items[0].Header -eq 'No table of contents in this document') 'A document without a TOC must show the empty state.'
    Assert ($status.Visibility -eq [Windows.Visibility]::Collapsed -and $viewType.GetField('displayedTocCount', $flags).GetValue($view) -eq 0) 'The no-TOC state must not show scanning progress.'
    Invoke-Render $snapshot
    $cachedNode = $nodes[34]
    $cachedNode.IsSelected = $true
    $nodes[39].IsExpanded = $false
    Pump-Layout
    $cache = $viewType.GetMethod('CaptureTreeCache', $flags).Invoke($view, $null)
    Invoke-Render $toc
    $cacheArguments = New-Object object[] 1
    $cacheArguments[0] = $cache.PSObject.BaseObject
    $cacheWatch = [Diagnostics.Stopwatch]::StartNew()
    $null = $viewType.GetMethod('RestoreTreeCache', $flags).Invoke($view, $cacheArguments)
    $cacheWatch.Stop()
    Assert ($cacheWatch.ElapsedMilliseconds -lt 100 -and [object]::ReferenceEquals($nodes[34], $cachedNode)) 'Heading cache must restore existing nodes immediately without rebuilding.'
    Assert ($cachedNode.IsSelected -and -not $nodes[39].IsExpanded) 'Cached headings must preserve selection and collapsed branches.'
    Assert ($status.Visibility -eq [Windows.Visibility]::Collapsed -and $null -eq $activeField.GetValue($view)) 'Restoring heading cache must not start a scan or show progress.'
    $snapshot[34] = [Activator]::CreateInstance($entryType, [object[]]@('Edited cached heading', 2, $null))
    Invoke-Snapshot $snapshot
    Assert ($nodes[34].Tag.Text -eq 'Edited cached heading') 'Cached heading nodes must remain editable by the change watcher.'
    $search.Text = 'Edited'
    Pump-Layout
    Assert (@($nodes[34].Header.Inlines | Where-Object { $_.Background -eq [Windows.Media.Brushes]::Yellow }).Count -eq 1) 'Search highlighting must continue working on cached headings.'
    $snapshot.Add([Activator]::CreateInstance($entryType, [object[]]@('Added cached heading', 1, $null)))
    Invoke-Snapshot $snapshot
    Assert ($nodes.Count -eq 61 -and $null -ne $tree.ItemsSource) 'Structural edits must atomically replace a restored cache without an ItemsSource error.'
    $previousDocument = [NativeHeadingSearchProbe]::CreateDocument()
    $nextDocument = [NativeHeadingSearchProbe]::CreateDocument()
    $viewType.GetField('displayedDocument', $flags).SetValue($view, $previousDocument.PSObject.BaseObject)
    $viewType.GetField('contextDocument', $flags).SetValue($view, $previousDocument.PSObject.BaseObject)
    $viewType.GetField('hasDocumentContext', $flags).SetValue($view, $true)
    $viewType.GetField('displayedHeadings', $flags).SetValue($view, $true)
    $null = $viewType.GetMethod('SaveDisplayedTreeCache', $flags).Invoke($view, $null)
    $caches = $viewType.GetField('headingCaches', $flags).GetValue($view)
    Assert ($caches.Count -eq 1) 'Test setup must include headings cached for the previous document.'
    $oldWork = New-Object Threading.CancellationTokenSource
    $oldTask = Start-Render $large $oldWork.Token
    $activeField.SetValue($view, $oldWork)
    $oldMonitor = New-Object Threading.CancellationTokenSource
    $viewType.GetField('monitorCancellation', $flags).SetValue($view, $oldMonitor)
    $documentArguments = New-Object object[] 1
    $documentArguments[0] = $nextDocument.PSObject.BaseObject
    $initializeMethod = $viewType.GetMethod('InitializeDocument')
    $null = $initializeMethod.Invoke($view, $documentArguments)
    Assert ($nodes.Count -eq 0 -and $tree.Items.Count -eq 0 -and $caches.Count -eq 0) 'Opening a new document must clear visible TOC/heading nodes and cached headings immediately.'
    Assert ($oldWork.IsCancellationRequested -and $oldMonitor.IsCancellationRequested) 'Opening a new document must cancel previous scans and monitoring.'
    Assert ($bar.Value -eq 0 -and $status.Visibility -eq [Windows.Visibility]::Collapsed) 'A new document must reset old scan progress.'
    $null = $initializeMethod.Invoke($view, $documentArguments)
    Assert ($viewType.GetField('refreshRequestPending', $flags).GetValue($view)) 'Repeated open/activate events must share one pending initialization.'
    while (-not $oldTask.IsCompleted) { Pump-Layout; Start-Sleep -Milliseconds 5 }
    Assert ($oldTask.IsCanceled -and $nodes.Count -eq 0) 'Cancelled work must not repopulate the new document with old nodes.'
    $oldWork.Dispose()
    $oldMonitor.Dispose()
    [WindowPaneLifecycleProbe]::Verify($assembly)
    Pump-Layout
    $cacheDocument = [NativeHeadingSearchProbe]::CreateNavigationDocument()
    $cacheWindow = [NativeHeadingSearchProbe]::CreateWindow($cacheDocument)
    $constructorArguments = New-Object object[] 2
    $constructorArguments[0] = $null
    $constructorArguments[1] = $cacheWindow.PSObject.BaseObject
    $cacheConstructor = $viewType.GetConstructors() | Where-Object { $_.GetParameters().Count -eq 2 }
    $cacheView = $cacheConstructor.Invoke($constructorArguments)
    try {
        $cacheSwitch = $viewType.GetField('ModeSwitch', $flags).GetValue($cacheView)
        $cacheNodes = $viewType.GetField('nodes', $flags).GetValue($cacheView)
        $cacheStatus = $viewType.GetField('ScanStatus', $flags).GetValue($cacheView)
        $rebuild = $viewType.GetField('RebuildButton', $flags).GetValue($cacheView)
        $cacheView.RefreshTree()
        Wait-Refresh $cacheView
        Assert ($viewType.GetField('headingCaches', $flags).GetValue($cacheView).Count -eq 1 -and $viewType.GetField('tocCaches', $flags).GetValue($cacheView).Count -eq 1) 'Document opening must populate both tree caches.'
        $initialHeadingReads = [NativeHeadingSearchProbe]::ExecuteCount
        Assert ($cacheNodes.Count -eq 4 -and $cacheNodes[3].Tag.Level -eq 4) 'First TOC scan must populate all four levels.'
        Assert ([NativeHeadingSearchProbe]::TocParagraphLookupCount -eq 0) 'Bulk TOC scanning must not fetch individual Word paragraphs.'
        Assert ([NativeHeadingSearchProbe]::ReadEntryStart($cacheNodes[1].Tag) -eq 40 -and [NativeHeadingSearchProbe]::TocParagraphLookupCount -eq 1) 'TOC navigation must resolve the clicked paragraph lazily.'
        $firstTocNode = $cacheNodes[1]
        $firstTocNode.IsSelected = $true
        $tocReads = [NativeHeadingSearchProbe]::TocReadCount
        $cacheSwitch.IsChecked = $true
        Wait-Refresh $cacheView
        Assert ([NativeHeadingSearchProbe]::ExecuteCount -eq $initialHeadingReads) 'The first Headings view must use its prebuilt cache, not run a new scan.'
        Assert ($cacheNodes.Count -eq 7 -and $cacheNodes[6].Tag.Level -eq 4) 'First Headings scan must populate its own cache including Heading 4.'
        Assert ([object]::ReferenceEquals([Windows.LogicalTreeHelper]::GetParent($cacheNodes[1]), $cacheNodes[0])) 'Native Heading 3 matches without Heading 2 must be grouped under Heading 1.'
        $firstHeadingNode = $cacheNodes[0]
        $headingReads = [NativeHeadingSearchProbe]::ExecuteCount
        1..3 | ForEach-Object {
            $cacheSwitch.IsChecked = $false
            Wait-Refresh $cacheView
            Assert ([object]::ReferenceEquals($cacheNodes[1], $firstTocNode) -and $firstTocNode.IsSelected) 'Switching to TOC must restore cached nodes and selection.'
            $cacheSwitch.IsChecked = $true
            Wait-Refresh $cacheView
            Assert ([object]::ReferenceEquals($cacheNodes[0], $firstHeadingNode)) 'Switching to Headings must restore cached nodes.'
        }
        Assert ([NativeHeadingSearchProbe]::TocReadCount -eq $tocReads -and [NativeHeadingSearchProbe]::ExecuteCount -eq $headingReads) 'Mode switches must not rescan either cached structure.'
        Assert ($cacheStatus.Visibility -eq [Windows.Visibility]::Collapsed) 'Cached mode switching must not show scan progress.'
        $cacheSwitch.IsChecked = $false
        Wait-Refresh $cacheView
        Assert ($rebuild.IsEnabled) 'Rebuild must be enabled after initial loading and unchanged mode switches.'
        $null = $viewType.GetMethod('MarkHeadingChanges', $flags).Invoke($cacheView, $null)
        Assert ($rebuild.IsEnabled) 'A detected heading change must enable Rebuild.'
        $rebuild.RaiseEvent([Windows.RoutedEventArgs]::new([Windows.Controls.Button]::ClickEvent))
        Wait-Refresh $cacheView
        Assert ([NativeHeadingSearchProbe]::TocReadCount -eq $tocReads + 1 -and [NativeHeadingSearchProbe]::ExecuteCount -eq $headingReads) 'Rebuild in TOC mode must rescan only TOC.'
        $cacheSwitch.IsChecked = $true
        Wait-Refresh $cacheView
        Assert ([object]::ReferenceEquals($cacheNodes[0], $firstHeadingNode)) 'Rebuilding TOC must preserve the other cached tree.'
        $rebuild.RaiseEvent([Windows.RoutedEventArgs]::new([Windows.Controls.Button]::ClickEvent))
        Wait-Refresh $cacheView
        Assert ([NativeHeadingSearchProbe]::TocReadCount -eq $tocReads + 1 -and [NativeHeadingSearchProbe]::ExecuteCount -gt $headingReads) 'Rebuild in Headings mode must rescan only Headings.'
        Assert ($rebuild.IsEnabled) 'A successful Headings rebuild must leave Rebuild enabled.'
        $cacheSwitch.IsChecked = $false
        Wait-Refresh $cacheView
        Assert ($firstTocNode.IsSelected) 'Rebuilding Headings must preserve the cached TOC selection.'
        $lookupCount = [NativeHeadingSearchProbe]::TocParagraphLookupCount
        $viewType.GetMethod('MonitorDocumentChanges', $flags).Invoke($cacheView, $null)
        Assert ([NativeHeadingSearchProbe]::TocParagraphLookupCount -eq $lookupCount) 'TOC monitoring must compare bulk text instead of reading individual entries.'
        $viewType.GetMethod('RemoveDocumentCache').Invoke($cacheView, [object[]](,$cacheDocument.PSObject.BaseObject))
        Assert ($viewType.GetField('headingCaches', $flags).GetValue($cacheView).Count -eq 0 -and $viewType.GetField('tocCaches', $flags).GetValue($cacheView).Count -eq 0) 'Closing a document must clear both caches.'
    } finally { $cacheView.StopWatchingDocument() }
    $view.StopWatchingDocument()
    Assert (-not $timer.IsEnabled) 'Disposing the pane must stop heading refresh.'
    Write-Output 'PASS: native heading search; bulk TOC snapshot without paragraph inspection; lazy TOC navigation; bulk monitoring; document/window lifecycle; both caches; mode-specific Rebuild.'
} finally {
    $source.Dispose()
}
