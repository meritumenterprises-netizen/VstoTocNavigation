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
    } while ((Field 'refreshRequestPending') -or $null -ne (Field 'refreshCancellation') -or $null -ne (Field 'monitorCancellation'))
}
function Monitor {
    $null = $type.GetMethod('MonitorDocumentChanges', $flags).Invoke($view, $null)
    Wait-Idle
}
try {
    $view.RefreshTree()
    Wait-Idle
    $switch = Field 'ModeSwitch'
    $nodes = Field 'nodes'
    $tocCaches = Field 'tocCaches'
    $headingCaches = Field 'headingCaches'
    $tocCache = @($tocCaches.Values)[0]
    $tocCache.Nodes[1].IsSelected = $true
    $switch.IsChecked = $true
    Wait-Idle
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
    Assert ($probe.HeadingFindCalls -eq $finds -and [object]::ReferenceEquals($nodes[0], $firstNode) -and $nodes[0].Tag.Text -eq 'Renamed first heading') 'Heading text edits must update the node in place without a scan.'
    $probe.SelectionIndexes = @(2, 3)
    $null = $type.GetMethod('TrackHeadingEditRange').Invoke($view, [object[]]@($probe.SelectionRange.PSObject.BaseObject))
    $probe.Paragraphs[2].Level = 2
    $probe.Paragraphs[3].Level = 3
    $probe.SelectionIndexes = @(0)
    Monitor
    Assert ($probe.HeadingFindCalls -gt $finds -and $nodes.Count -eq 3 -and $nodes[1].Tag.Level -eq 2 -and $nodes[2].Tag.Level -eq 3) 'Applying Heading 2/3 must refresh the tree even after the selection moves away.'
    $finds = $probe.HeadingFindCalls
    $probe.Paragraphs[2].Level = 1
    Monitor
    Assert ($probe.HeadingFindCalls -gt $finds -and $nodes[1].Tag.Level -eq 1) 'Changing a heading level must refresh hierarchy.'
    $finds = $probe.HeadingFindCalls
    $probe.Paragraphs[2].Level = 0
    Monitor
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
    Assert ($probe.HeadingFindCalls -gt $finds -and $nodes.Count -eq 3 -and $nodes[1].Tag.Level -eq 4) 'Applying Heading 4 must refresh the structure and include its node.'
    $finds = $probe.HeadingFindCalls
    $fourthLevelNode = $nodes[1]
    $probe.Paragraphs[2].Text = 'Edited fourth-level heading'
    Monitor
    Assert ($probe.HeadingFindCalls -eq $finds -and [object]::ReferenceEquals($nodes[1], $fourthLevelNode) -and $nodes[1].Tag.Text -eq 'Edited fourth-level heading') 'Heading 4 text edits must update in place without rescanning.'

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
    Assert ($headingCaches.Count -eq 0 -and $nodes.Count -eq 3 -and $probe.TocXmlReads -eq $tocReads -and $probe.HeadingFindCalls -eq $finds) 'A heading-style edit in TOC mode must invalidate only the inactive Heading cache, without rescanning TOC or Headings immediately.'
    $switch.IsChecked = $true
    Wait-Idle
    Assert ($nodes.Count -eq 3 -and $probe.HeadingFindCalls -gt $finds) 'Revisiting Headings must retrieve the changed heading structure.'
    $finds = $probe.HeadingFindCalls
    $headingNode = $nodes[0]
    $probe.HasToc = $false
    Monitor
    $switch.IsChecked = $false
    Wait-Idle
    Assert ($nodes.Count -eq 0 -and (Field 'ResultsTree').Items.Count -eq 1) 'Removing a TOC must replace its hidden cache with the no-TOC state.'
    Assert ($probe.HeadingFindCalls -eq $finds) 'TOC changes must never rescan Heading styles.'
    Assert ($probe.ParagraphCountReads -eq 0 -and $probe.OrdinaryTextReads -eq 0) 'Monitoring must not inspect document paragraph counts or scan ordinary paragraph text.'
    Write-Output 'PASS: ordinary edits preserve both caches; heading-style changes trigger refresh; heading text updates in place; visible/hidden Word TOC updates retain selection and avoid Headings scans. Word calls are mocked.'
}
finally { $view.StopWatchingDocument() }
