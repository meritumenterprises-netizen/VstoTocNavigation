$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase
[Threading.SynchronizationContext]::SetSynchronizationContext(
    [Windows.Threading.DispatcherSynchronizationContext]::new([Windows.Threading.Dispatcher]::CurrentDispatcher))
$root = Split-Path $PSScriptRoot -Parent
$interop = Join-Path $root 'obj\Debug\Interop.Microsoft.Office.Interop.Word.dll'
$null = [Reflection.Assembly]::LoadFrom($interop)
Add-Type -Path @((Join-Path $PSScriptRoot 'NativeHeadingSearchProbe.cs'), (Join-Path $PSScriptRoot 'EditingChangeProbe.cs')) -ReferencedAssemblies @(
    $interop, 'System', 'System.Core', 'System.Xml', 'System.Xml.Linq')
$assembly = [Reflection.Assembly]::LoadFrom((Join-Path $root 'bin\Debug\VstoTocNavigation.dll'))
$type = $assembly.GetType('VstoTocNavigation.NavigationPaneView', $true)
$flags = [Reflection.BindingFlags]'Instance,NonPublic'
$probe = [EditingChangeProbe]::new()
$constructor = $type.GetConstructors() | Where-Object { $_.GetParameters().Count -eq 2 }
$view = $constructor.Invoke([object[]]@($null, $probe.Window.PSObject.BaseObject))
function Field($name) { ,$type.GetField($name, $flags).GetValue($view) }
function Assert($condition, $message) { if (-not $condition) { throw $message } }
function Pump {
    $frame = [Windows.Threading.DispatcherFrame]::new()
    $callback = [Action]{ $frame.Continue = $false }.GetNewClosure()
    $null = $view.Dispatcher.BeginInvoke([Windows.Threading.DispatcherPriority]::ApplicationIdle, $callback)
    [Windows.Threading.Dispatcher]::PushFrame($frame)
}
function Wait-Idle {
    $watch = [Diagnostics.Stopwatch]::StartNew()
    do {
        Pump
        if ($watch.Elapsed.TotalSeconds -gt 30) { throw 'Document edit verification timed out.' }
        Start-Sleep -Milliseconds 5
    } while ((Field 'refreshRequestPending') -or $null -ne (Field 'refreshCancellation') -or $null -ne (Field 'monitorCancellation') -or $null -ne (Field 'headingRebuildCancellation'))
}
function Monitor {
    $null = $type.GetMethod('MonitorDocumentChanges', $flags).Invoke($view, $null)
    Wait-Idle
}
function Auto-Rebuild {
    $type.GetField('headingRebuildDueUtc', $flags).SetValue($view, [DateTime]::UtcNow.AddSeconds(-1))
    $null = $type.GetMethod('HeadingRebuildTimer_Tick', $flags).Invoke($view, [object[]]@($null, [EventArgs]::Empty))
    Wait-Idle
}
function Manual-Rebuild {
    (Field 'RebuildButton').RaiseEvent([Windows.RoutedEventArgs]::new([Windows.Controls.Button]::ClickEvent))
    Wait-Idle
}
try {
    Assert (-not (Field 'RebuildButton').IsEnabled) 'Rebuild must be disabled immediately after startup.'
    Assert ((Field 'RebuildCountdown').Text -eq '00:00' -and -not (Field 'headingCountdownTimer').IsEnabled) 'The countdown must start at 00:00 with no display timer running.'
    $view.RefreshTree()
    Wait-Idle
    $switch = Field 'ModeSwitch'
    $nodes = Field 'nodes'
    $tocCaches = Field 'tocCaches'
    $headingCaches = Field 'headingCaches'
    Assert ((Field 'RebuildButton').IsEnabled) 'Rebuild must be available in TOC mode after opening an unchanged document.'
    Assert ($tocCaches.Count -eq 1 -and $headingCaches.Count -eq 1 -and @($headingCaches.Values)[0].Nodes.Count -eq 1) 'Opening a document must populate both TOC and Headings caches before the first mode switch.'
    $initialFinds = $probe.HeadingFindCalls
    $tocCache = @($tocCaches.Values)[0]
    $tocCache.Nodes[1].IsSelected = $true
    $switch.IsChecked = $true
    Wait-Idle
    Assert ((Field 'RebuildButton').IsEnabled) 'Rebuild must also be available immediately in Headings mode.'
    Assert ($probe.HeadingFindCalls -eq $initialFinds) 'The first switch to Headings must use its prebuilt cache without scanning.'
    $tocCache = @($tocCaches.Values)[0]
    Assert ($nodes.Count -eq 1) ('Initial heading discovery must include only Heading 1-4. Count: {0}; Find calls: {1}' -f $nodes.Count, $probe.HeadingFindCalls)
    $firstNode = $nodes[0]
    $firstNode.IsSelected = $true
    $headingCache = @($headingCaches.Values)[0]
    $finds = $probe.HeadingFindCalls
    $tocReads = $probe.TocXmlReads

    $probe.Paragraphs[0].Text = 'Ordinary content edited'
    $normal = [EditingChangeProbe+ParagraphState]::new()
    $normal.Start = 50
    $normal.Text = 'Inserted normal paragraph'
    $probe.Paragraphs.Insert(1, $normal)
    foreach ($paragraph in $probe.Paragraphs | Where-Object { $_.Start -ge 100 }) { $paragraph.Start += 20 }
    Monitor
    $null = $probe.Paragraphs.Remove($normal)
    Monitor
    Assert ($probe.HeadingFindCalls -eq $finds -and $probe.TocXmlReads -eq $tocReads) 'Normal text edits and paragraph insertion/deletion must not rescan either structure.'
    Assert ([object]::ReferenceEquals($nodes[0], $firstNode) -and [object]::ReferenceEquals(@($headingCaches.Values)[0], $headingCache) -and [object]::ReferenceEquals(@($tocCaches.Values)[0], $tocCache)) 'Normal edits must keep both caches and existing nodes.'
    $position = [NativeHeadingSearchProbe]::ReadEntryStart($nodes[0].Tag)
    Assert ($firstNode.IsSelected -and $position -eq 120) ('Normal insertion must retain heading selection and live navigation positions. Selected: {0}; position: {1}' -f $firstNode.IsSelected, $position)
    $probe.RejectHeadingStyles = $true
    $type.GetField('headingStyleNames', $flags).SetValue($view, $null)
    Monitor
    Assert ($probe.HeadingFindCalls -eq $finds -and $probe.TocXmlReads -eq $tocReads -and [object]::ReferenceEquals($nodes[0], $firstNode)) 'A busy Word call during ordinary editing must not discard caches or trigger a scan.'
    $probe.RejectHeadingStyles = $false

    $probe.Paragraphs[1].Text = 'Renamed first heading'
    Monitor
    Assert ($probe.HeadingFindCalls -eq $finds -and $nodes[0].Tag.Text -eq 'First heading' -and (Field 'RebuildButton').IsEnabled) 'Heading text edits must enable Rebuild without changing the tree or scanning.'
    $due = Field 'headingRebuildDueUtc'
    Assert ((Field 'RebuildCountdown').Text -eq '10:00' -and (Field 'headingCountdownTimer').IsEnabled) 'The first heading edit must show 10:00 and start the one-second countdown display.'
    $type.GetField('headingRebuildDueUtc', $flags).SetValue($view, [DateTime]::UtcNow.AddSeconds(125))
    $null = $type.GetMethod('UpdateRebuildCountdown', $flags).Invoke($view, $null)
    Assert ((Field 'RebuildCountdown').Text -eq '02:05') 'The display must use zero-padded mm:ss from the existing deadline.'
    $type.GetField('headingRebuildDueUtc', $flags).SetValue($view, [DateTime]::UtcNow.AddSeconds(2.2))
    $null = $type.GetMethod('UpdateRebuildCountdown', $flags).Invoke($view, $null)
    $beforeTick = (Field 'RebuildCountdown').Text
    Start-Sleep -Milliseconds 1200
    Pump
    Assert ((Field 'RebuildCountdown').Text -ne $beforeTick) 'The display must tick without another document edit.'
    $type.GetField('headingRebuildDueUtc', $flags).SetValue($view, [DateTime]::UtcNow.AddSeconds(-1))
    $null = $type.GetMethod('UpdateRebuildCountdown', $flags).Invoke($view, $null)
    Assert ((Field 'RebuildCountdown').Text -eq '00:00') 'An expired deadline must never display a negative countdown.'
    $type.GetField('headingRebuildDueUtc', $flags).SetValue($view, $due)
    $null = $type.GetMethod('UpdateRebuildCountdown', $flags).Invoke($view, $null)
    Assert (($due - [DateTime]::UtcNow).TotalSeconds -gt 590 -and ($due - [DateTime]::UtcNow).TotalSeconds -le 600) 'The first change must start a ten-minute deadline.'
    $probe.Paragraphs[1].Text = 'Renamed first heading again'
    Monitor
    Assert ((Field 'headingRebuildDueUtc') -eq $due) 'Later heading edits must not restart the ten-minute countdown.'
    $null = $type.GetMethod('HeadingRebuildTimer_Tick', $flags).Invoke($view, [object[]]@($null, [EventArgs]::Empty))
    Wait-Idle
    Assert ($probe.HeadingFindCalls -eq $finds) 'An early timer tick must not rebuild before ten minutes.'
    Manual-Rebuild
    Assert ($probe.HeadingFindCalls -gt $finds -and $nodes[0].Tag.Text -eq 'Renamed first heading again' -and (Field 'RebuildButton').IsEnabled -and -not (Field 'headingRebuildTimer').IsEnabled) 'Manual rebuild must apply pending text, clear the timer, and leave Rebuild available.'
    Assert ((Field 'RebuildCountdown').Text -eq '00:00' -and -not (Field 'headingCountdownTimer').IsEnabled) 'Manual rebuild must reset the countdown and stop its display timer.'
    $finds = $probe.HeadingFindCalls
    $probe.SelectionIndexes = @(2, 3)
    $null = $type.GetMethod('TrackHeadingEditRange').Invoke($view, [object[]]@($probe.SelectionRange.PSObject.BaseObject))
    $probe.Paragraphs[2].Level = 2
    $probe.Paragraphs[3].Level = 3
    $probe.SelectionIndexes = @(0)
    Monitor
    Assert ($nodes.Count -eq 1 -and (Field 'RebuildButton').IsEnabled -and $probe.HeadingFindCalls -eq $finds) 'Adding heading styles must leave the cached tree unchanged until the deadline.'
    Auto-Rebuild
    Assert ($probe.HeadingFindCalls -gt $finds -and $nodes.Count -eq 3 -and $nodes[1].Tag.Level -eq 2 -and $nodes[2].Tag.Level -eq 3) 'Applying Heading 2/3 must refresh the tree even after the selection moves away.'
    Assert ((Field 'RebuildButton').IsEnabled) 'Automatic rebuild must leave Rebuild available.'
    Assert ((Field 'RebuildCountdown').Text -eq '00:00' -and -not (Field 'headingCountdownTimer').IsEnabled) 'Automatic rebuild must reset the countdown and stop its display timer.'
    $finds = $probe.HeadingFindCalls
    $probe.Paragraphs[2].Level = 1
    Monitor
    Assert ((Field 'RebuildButton').IsEnabled) 'A later heading change must re-enable Rebuild.'
    Auto-Rebuild
    Assert ($probe.HeadingFindCalls -gt $finds -and $nodes[1].Tag.Level -eq 1) 'Changing a heading level must refresh hierarchy.'
    $finds = $probe.HeadingFindCalls
    $probe.Paragraphs[2].Level = 0
    Monitor
    Assert ($nodes.Count -eq 3 -and $probe.HeadingFindCalls -eq $finds) 'Removing a heading must not immediately rebuild the tree.'
    Auto-Rebuild
    Assert ($probe.HeadingFindCalls -gt $finds -and $nodes.Count -eq 2) 'Removing a heading style must remove its node.'
    $finds = $probe.HeadingFindCalls
    $probe.Paragraphs[2].Level = 5
    $probe.SelectionIndexes = @(2)
    Monitor
    $probe.Paragraphs[2].Level = 2
    $probe.Paragraphs[2].CustomStyle = $true
    Monitor
    Assert ($probe.HeadingFindCalls -eq $finds -and $nodes.Count -eq 2) 'Heading 5 and custom styles must not invalidate the Heading 1-4 cache.'
    $probe.Paragraphs[2].CustomStyle = $false
    $probe.Paragraphs[2].Level = 4
    Monitor
    Auto-Rebuild
    Assert ($probe.HeadingFindCalls -gt $finds -and $nodes.Count -eq 3 -and $nodes[1].Tag.Level -eq 4) 'Applying Heading 4 must refresh the structure and include its node.'
    $finds = $probe.HeadingFindCalls
    $fourthLevelNode = $nodes[1]
    $probe.Paragraphs[2].Text = 'Edited fourth-level heading'
    Monitor
    Assert ($probe.HeadingFindCalls -eq $finds -and [object]::ReferenceEquals($nodes[1], $fourthLevelNode) -and $nodes[1].Tag.Text -ne 'Edited fourth-level heading' -and (Field 'RebuildButton').IsEnabled) 'Heading 4 text edits must wait for rebuild without changing their node.'
    Auto-Rebuild
    Assert ($nodes[1].Tag.Text -eq 'Edited fourth-level heading' -and (Field 'RebuildButton').IsEnabled) 'Delayed rebuild must apply Heading 4 text and leave Rebuild available.'
    $probe.Paragraphs[2].Text = 'Heading changed before a failed rebuild'
    Monitor
    $probe.RejectHeadingFind = $true
    Auto-Rebuild
    Assert ((Field 'RebuildButton').IsEnabled -and (Field 'headingChangesPending') -and (Field 'headingRebuildTimer').IsEnabled -and $nodes[1].Tag.Text -eq 'Edited fourth-level heading') 'A failed automatic rebuild must retain the stale tree, pending flag, enabled button and retry timer.'
    $probe.RejectHeadingFind = $false
    Auto-Rebuild
    Assert ((Field 'RebuildButton').IsEnabled -and $nodes[1].Tag.Text -eq 'Heading changed before a failed rebuild') 'A successful retry must apply the text and leave Rebuild available.'
    $finds = $probe.HeadingFindCalls

    $headingNode = $nodes[0]
    $probe.TocRows[1] = "Second heading`t9"
    Monitor
    Assert ($probe.TocXmlReads -eq $tocReads + 1 -and $probe.HeadingFindCalls -eq $finds -and [object]::ReferenceEquals($nodes[0], $headingNode)) 'A Word TOC update must refresh its hidden cache without rebuilding Headings.'
    Assert ($tocCache.Nodes[1].Tag.Text -eq "Second heading`t9" -and $tocCache.Nodes[1].IsSelected) ('Hidden TOC page-number updates must preserve the selected title. Text: {0}; selected: {1}' -f $tocCache.Nodes[1].Tag.Text, $tocCache.Nodes[1].IsSelected)
    $tocReads = $probe.TocXmlReads
    Monitor
    Assert ($probe.TocXmlReads -eq $tocReads) 'An unchanged TOC must not repeatedly rebuild its cache.'
    $probe.TocRows.Insert(0, "Hidden inserted TOC title`t1")
    Monitor
    Assert ($tocCache.Nodes.Count -eq 3 -and $tocCache.Nodes[2].IsSelected -and [object]::ReferenceEquals($nodes[0], $headingNode)) 'A hidden TOC structural update must preserve its selection without touching the displayed heading nodes.'
    $probe.TocRows.RemoveAt(0)
    Monitor
    $tocReads = $probe.TocXmlReads
    $switch.IsChecked = $false
    Wait-Idle
    Assert ($nodes[1].Tag.Text -eq "Second heading`t9" -and $nodes[1].IsSelected -and $probe.TocXmlReads -eq $tocReads) 'Switching to TOC must display its already updated cache without a scan.'
    $probe.TocRows.Insert(0, "Inserted TOC title`t1")
    Monitor
    Assert ($nodes.Count -eq 3 -and $nodes[2].IsSelected -and $nodes[2].Tag.Text -eq "Second heading`t9") 'A visible Word TOC update must refresh structure and preserve the selected entry.'
    $tocReads = $probe.TocXmlReads
    $probe.Paragraphs[2].CustomStyle = $false
    $probe.Paragraphs[2].Level = 2
    Monitor
    Assert ($headingCaches.Count -eq 1 -and $nodes.Count -eq 3 -and $probe.TocXmlReads -eq $tocReads -and $probe.HeadingFindCalls -eq $finds -and (Field 'RebuildButton').IsEnabled) 'A heading edit in TOC mode must retain the stale Heading cache and enable Rebuild without scanning.'
    Auto-Rebuild
    Assert ($probe.HeadingFindCalls -gt $finds -and $nodes.Count -eq 3 -and $probe.TocXmlReads -eq $tocReads -and (Field 'RebuildButton').IsEnabled -and $switch.IsChecked -eq $false) 'The deadline must refresh the hidden Heading cache without changing TOC mode or its cache.'
    $finds = $probe.HeadingFindCalls
    $switch.IsChecked = $true
    Wait-Idle
    Assert ($nodes.Count -eq 3 -and $probe.HeadingFindCalls -eq $finds -and $nodes[1].Tag.Level -eq 2) 'Revisiting Headings must show the already rebuilt hidden cache without rescanning.'
    $finds = $probe.HeadingFindCalls
    $headingNode = $nodes[0]
    $probe.HasToc = $false
    Monitor
    $switch.IsChecked = $false
    Wait-Idle
    Assert ($nodes.Count -eq 0 -and (Field 'ResultsTree').Items.Count -eq 1) 'Removing a TOC must replace its hidden cache with the no-TOC state.'
    Assert ($probe.HeadingFindCalls -eq $finds) 'TOC changes must never rescan Heading styles.'
    $probe.HasToc = $true
    $tocReads = $probe.TocXmlReads
    Monitor
    Assert ($nodes.Count -eq $probe.TocRows.Count -and $probe.TocXmlReads -eq $tocReads + 1) 'Inserting a TOC into a document without one must automatically populate the visible tree.'
    $tocReads = $probe.TocXmlReads
    Monitor
    Assert ($probe.TocXmlReads -eq $tocReads) 'TOC insertion must trigger one rebuild, not an endless refresh loop.'
    $probe.TocRows[0] = "Updated inserted TOC`t11"
    Monitor
    Assert ($nodes[0].Tag.Text -eq "Updated inserted TOC`t11" -and $probe.TocXmlReads -eq $tocReads + 1) 'Updating the newly inserted TOC must automatically refresh its displayed tree.'
    $switch.IsChecked = $true
    Wait-Idle
    $probe.HasToc = $false
    Monitor
    $tocCaches.Clear()
    $tocReads = $probe.TocXmlReads
    Monitor
    Assert ($tocCaches.Count -eq 1 -and @($tocCaches.Values)[0].Nodes.Count -eq 0 -and $probe.TocXmlReads -eq $tocReads) 'A missing TOC must initialize an empty hidden cache without scanning TOC styles.'
    $probe.HasToc = $true
    Monitor
    Assert ($tocCaches.Count -eq 1 -and $probe.TocXmlReads -eq $tocReads + 1 -and $switch.IsChecked) 'TOC insertion must initialize an absent cache without switching away from Headings.'
    $tocReads = $probe.TocXmlReads
    $switch.IsChecked = $false
    Wait-Idle
    Assert ($nodes[0].Tag.Text -eq "Updated inserted TOC`t11" -and $probe.TocXmlReads -eq $tocReads) 'Opening TOC mode after insertion must reuse the automatically populated cache.'
    Assert ($probe.ParagraphCountReads -eq 0 -and $probe.OrdinaryTextReads -eq 0) 'Monitoring must not inspect document paragraph counts or scan ordinary paragraph text.'
    $switch.IsChecked = $true
    Wait-Idle
    $probe.Paragraphs[1].Text = 'Final pending edit'
    Monitor
    Assert ((Field 'headingRebuildTimer').IsEnabled) 'A fresh edit must arm a new deadline after the previous rebuild.'
    $view.StopWatchingDocument()
    Assert (-not (Field 'headingRebuildTimer').IsEnabled) 'Closing the pane must stop its delayed rebuild timer.'
    Assert (-not (Field 'headingCountdownTimer').IsEnabled) 'Closing the pane must stop the countdown display timer.'
    foreach ($startsInHeadings in @($false, $true)) {
        foreach ($hasToc in @($false, $true)) {
            $probe = [EditingChangeProbe]::new()
            $probe.HasToc = $hasToc
            $view = $constructor.Invoke([object[]]@($null, $probe.Window.PSObject.BaseObject))
            (Field 'ModeSwitch').IsChecked = $startsInHeadings
            $null = $type.GetMethod('InitializeDocument').Invoke($view, [object[]]@($probe.Document.PSObject.BaseObject))
            Wait-Idle
            Assert ((Field 'headingCaches').Count -eq 1 -and (Field 'tocCaches').Count -eq 1) 'Opening must build both caches regardless of initial mode or TOC presence.'
            Assert ((Field 'RebuildButton').IsEnabled -and -not (Field 'headingChangesPending') -and (Field 'RebuildCountdown').Text -eq '00:00') 'Opening must leave Rebuild enabled without arming the edit countdown.'
            $initialFinds = $probe.HeadingFindCalls
            $initialTocReads = $probe.TocXmlReads
            (Field 'ModeSwitch').IsChecked = -not $startsInHeadings
            Wait-Idle
            Assert ($probe.HeadingFindCalls -eq $initialFinds -and $probe.TocXmlReads -eq $initialTocReads -and (Field 'RebuildButton').IsEnabled) 'First mode switch must reuse the prebuilt tree and leave Rebuild enabled.'
            if (-not $hasToc) { Assert ($probe.TocXmlReads -eq 0) 'No TOC XML scan should run when the document has no TOC.' }
            $view.StopWatchingDocument()
        }
    }
    Write-Output 'PASS: both caches populated on opening in either mode, with/without TOC; first mode switch without scan; Rebuild available in both modes; deferred H1-H4 edits; fixed ten-minute deadline; manual/automatic reset; hidden Heading cache rebuild; normal edits and TOC auto-updates preserved. Word calls and elapsed deadline are simulated.'
}
finally { $view.StopWatchingDocument() }
