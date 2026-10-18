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
for ($number = 0; $number -lt 90; $number++) {
    $paragraph = [EditingChangeProbe+ParagraphState]::new()
    $paragraph.Start = 400 + 80 * $number
    $paragraph.Level = ($number % 4) + 1
    $paragraph.Text = 'Repeated heading'
    $probe.Paragraphs.Add($paragraph)
}
$constructor = $type.GetConstructors() | Where-Object { $_.GetParameters().Count -eq 2 }
$view = $constructor.Invoke([object[]]@($null, $probe.Window.PSObject.BaseObject))
function Field($name) { ,$type.GetField($name, $flags).GetValue($view) }
function Assert($condition, $message) { if (-not $condition) { throw $message } }
function Pump {
    $view.UpdateLayout()
    $frame = [Windows.Threading.DispatcherFrame]::new()
    $callback = [Action]{ $frame.Continue = $false }.GetNewClosure()
    $null = $view.Dispatcher.BeginInvoke([Windows.Threading.DispatcherPriority]::ApplicationIdle, $callback)
    [Windows.Threading.Dispatcher]::PushFrame($frame)
    $view.UpdateLayout()
}
function Wait-Idle {
    $watch = [Diagnostics.Stopwatch]::StartNew()
    do {
        Pump
        if ($watch.Elapsed.TotalSeconds -gt 30) { throw 'Heading selection verification timed out.' }
        Start-Sleep -Milliseconds 5
    } while ((Field 'refreshRequestPending') -or $null -ne (Field 'refreshCancellation') -or $null -ne (Field 'monitorCancellation'))
}
function Click-DocumentHeading($index) {
    $probe.SelectionIndexes = @($index)
    $null = $type.GetMethod('SynchronizeDocumentSelection').Invoke($view, [object[]]@($probe.SelectionRange.PSObject.BaseObject))
    Pump
}
function Find-Visual($parent, $targetType) {
    for ($index = 0; $index -lt [Windows.Media.VisualTreeHelper]::GetChildrenCount($parent); $index++) {
        $child = [Windows.Media.VisualTreeHelper]::GetChild($parent, $index)
        if ($targetType.IsInstanceOfType($child)) { return $child }
        $found = Find-Visual $child $targetType
        if ($null -ne $found) { return $found }
    }
}
$parameters = [Windows.Interop.HwndSourceParameters]::new('Heading selection verification')
$parameters.Width = 360
$parameters.Height = 480
$parameters.WindowStyle = [int]::MinValue
$source = [Windows.Interop.HwndSource]::new($parameters)
try {
    $source.RootVisual = $view
    Wait-Idle
    $switch = Field 'ModeSwitch'
    $switch.IsChecked = $true
    Wait-Idle
    (Field 'documentRefreshTimer').Stop()
    $nodes = Field 'nodes'
    $search = Field 'SearchTextBox'
    $search.Text = 'Repeated'
    Pump
    $finds = $probe.HeadingFindCalls
    $tocReads = $probe.TocXmlReads
    foreach ($number in @(80, 81, 82, 83)) {
        $nodeIndex = $number + 1
        $paragraphIndex = $number + 4
        $target = $nodes[$nodeIndex]
        for ($parent = [Windows.LogicalTreeHelper]::GetParent($target); $parent -is [Windows.Controls.TreeViewItem]; $parent = [Windows.LogicalTreeHelper]::GetParent($parent)) {
            $parent.IsExpanded = $false
        }
        Click-DocumentHeading $paragraphIndex
        Assert ($target.IsSelected -and @($nodes | Where-Object IsSelected).Count -eq 1) 'Clicking a Heading 1/2/3/4 must highlight exactly the matching node, including duplicate titles.'
        $viewer = Find-Visual (Field 'ResultsTree') ([Windows.Controls.ScrollViewer])
        $viewport = Find-Visual $viewer ([Windows.Controls.ScrollContentPresenter])
        $header = $target.Header
        $y = $header.TranslatePoint([Windows.Point]::new(0, 0), $viewport).Y
        Assert ($header.IsVisible -and $y -ge -0.5 -and $y + $header.ActualHeight -le $viewport.ActualHeight + 0.5) 'The selected node must also be visible, even when its ancestors were collapsed or it was virtualized.'
    }
    $selected = $nodes[84]
    Click-DocumentHeading 0
    Assert ($selected.IsSelected) 'Clicking ordinary text must not select an unrelated heading.'
    $probe.Paragraphs[0].Level = 5
    Click-DocumentHeading 0
    Assert ($selected.IsSelected) 'Heading 5 must not change the Heading 1-4 selection.'
    Assert ($search.Text -eq 'Repeated' -and $probe.HeadingFindCalls -eq $finds -and $probe.TocXmlReads -eq $tocReads) 'Document clicks must preserve Search and never rescan either cache.'
    $probe.SelectionIndexes = @(4)
    $null = $type.GetMethod('SynchronizeDocumentSelection').Invoke($view, [object[]]@($probe.SelectionRange.PSObject.BaseObject))
    Click-DocumentHeading 87
    Assert ($nodes[84].IsSelected) 'Rapid clicks must coalesce to the latest heading, not an older queued selection.'
    $switch.IsChecked = $false
    Wait-Idle
    $tocNode = $nodes[0]
    $tocNode.IsSelected = $true
    Click-DocumentHeading 4
    Assert ($tocNode.IsSelected -and $nodes.Count -eq 2) 'Document heading clicks in TOC mode must not alter the TOC selection or mode.'
    $probe.TocRows.Clear()
    for ($number = 0; $number -lt 90; $number++) {
        $probe.TocRows.Add("Repeated TOC title`t$number")
        $probe.TocLevels.Add(($number % 4) + 1)
    }
    $null = $type.GetMethod('MonitorDocumentChanges', $flags).Invoke($view, $null)
    Wait-Idle
    Assert ($nodes.Count -eq 90) 'TOC synchronization tests must use a large cached hierarchy.'
    $tocReads = $probe.TocXmlReads
    $finds = $probe.HeadingFindCalls
    $lookups = $probe.TocParagraphLookups
    foreach ($index in @(80, 81, 82, 83)) {
        $target = $nodes[$index]
        for ($parent = [Windows.LogicalTreeHelper]::GetParent($target); $parent -is [Windows.Controls.TreeViewItem]; $parent = [Windows.LogicalTreeHelper]::GetParent($parent)) {
            $parent.IsExpanded = $false
        }
        $null = $type.GetMethod('SynchronizeDocumentSelection').Invoke($view, [object[]]@($probe.TocSelectionRange($index).PSObject.BaseObject))
        Pump
        Assert ($target.IsSelected -and @($nodes | Where-Object IsSelected).Count -eq 1) 'TOC 1/2/3/4 document clicks must highlight only the corresponding cached entry, not another duplicate title.'
        $viewer = Find-Visual (Field 'ResultsTree') ([Windows.Controls.ScrollViewer])
        $viewport = Find-Visual $viewer ([Windows.Controls.ScrollContentPresenter])
        $y = $target.Header.TranslatePoint([Windows.Point]::new(0, 0), $viewport).Y
        Assert ($target.Header.IsVisible -and $y -ge -0.5 -and $y + $target.Header.ActualHeight -le $viewport.ActualHeight + 0.5) 'A selected TOC node must scroll into view and expand its collapsed parents.'
    }
    Click-DocumentHeading 0
    Click-DocumentHeading 4
    Assert ($nodes[83].IsSelected) 'Ordinary text and headings outside the actual TOC must not change its tree selection.'
    $null = $type.GetMethod('SynchronizeDocumentSelection').Invoke($view, [object[]]@($probe.TocSelectionRange(2).PSObject.BaseObject))
    $null = $type.GetMethod('SynchronizeDocumentSelection').Invoke($view, [object[]]@($probe.TocSelectionRange(80).PSObject.BaseObject))
    Pump
    Assert ($nodes[80].IsSelected) 'Rapid TOC clicks must synchronize the latest entry.'
    Assert ($probe.TocXmlReads -eq $tocReads -and $probe.HeadingFindCalls -eq $finds -and $search.Text -eq 'Repeated') 'TOC synchronization must not rebuild caches, rescan styles or change Search.'
    Assert ($probe.TocParagraphLookups - $lookups -le 40) 'TOC synchronization must resolve only logarithmically many entries, not inspect the entire TOC.'
    Write-Output 'PASS: heading/TOC document-to-tree highlighting, duplicate-title identity, collapsed/offscreen realization, latest-click wins, body/mode guards, lazy TOC lookup, no rescans. Word calls are mocked.'
}
finally { $view.StopWatchingDocument(); $source.Dispose() }
