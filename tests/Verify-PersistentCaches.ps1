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
$constructor = $type.GetConstructors() | Where-Object { $_.GetParameters().Count -eq 2 }
$directory = Join-Path ([IO.Path]::GetTempPath()) ('VstoTocNavigation-cache-tests-' + [Guid]::NewGuid().ToString('N'))
$documentPath = 'C:\CacheTests\A\Example & document.docx'
$view = $null
function Assert($condition, $message) { if (-not $condition) { throw $message } }
function Field($name) { ,$type.GetField($name, $flags).GetValue($script:view) }
function Pump {
    $frame = [Windows.Threading.DispatcherFrame]::new()
    $callback = [Action]{ $frame.Continue = $false }.GetNewClosure()
    $null = $script:view.Dispatcher.BeginInvoke([Windows.Threading.DispatcherPriority]::ApplicationIdle, $callback)
    [Windows.Threading.Dispatcher]::PushFrame($frame)
}
function Wait-Idle {
    $watch = [Diagnostics.Stopwatch]::StartNew()
    do {
        Pump
        if ($watch.Elapsed.TotalSeconds -gt 30) { throw 'Persistent cache verification timed out.' }
        Start-Sleep -Milliseconds 5
    } while ((Field 'refreshRequestPending') -or $null -ne (Field 'refreshCancellation') -or
        $null -ne (Field 'monitorCancellation') -or $null -ne (Field 'headingRebuildCancellation'))
}
function Open-View($path, $hasToc = $true) {
    if ($null -ne $script:view) { $script:view.StopWatchingDocument() }
    $script:probe = [EditingChangeProbe]::new()
    $script:probe.DocumentFilePath = $path
    $script:probe.HasToc = $hasToc
    $script:view = $constructor.Invoke([object[]]@($null, $script:probe.Window.PSObject.BaseObject))
    $type.GetField('cacheDirectory', $flags).SetValue($script:view, $directory)
    $script:view.RefreshTree()
    Wait-Idle
}
function Switch-Mode($headings) { (Field 'ModeSwitch').IsChecked = $headings; Wait-Idle }
function Rebuild {
    Assert ((Field 'RebuildButton').IsEnabled) 'Rebuild must be available.'
    (Field 'RebuildButton').RaiseEvent([Windows.RoutedEventArgs]::new([Windows.Controls.Button]::ClickEvent))
    Wait-Idle
}
function Monitor {
    $null = $type.GetMethod('MonitorDocumentChanges', $flags).Invoke($view, $null)
    Wait-Idle
}
function Cache-Path($headings) {
    $suffix = if ($headings) { '.heading.xml' } else { '.toc.xml' }
    Join-Path $directory ([IO.Path]::GetFileName($documentPath) + $suffix)
}
try {
    Open-View $documentPath
    $tocPath = Cache-Path $false
    $headingPath = Cache-Path $true
    Assert ((Test-Path -LiteralPath $tocPath) -and (Test-Path -LiteralPath $headingPath)) 'Initial building must create both document-named XML files.'
    [xml]$toc = Get-Content -LiteralPath $tocPath -Raw
    [xml]$heading = Get-Content -LiteralPath $headingPath -Raw
    Assert ($toc.navigation.mode -eq 'toc' -and $toc.navigation.document -eq $documentPath -and
        @($toc.navigation.entries.entry).Count -eq 2 -and @($heading.navigation.entries.entry).Count -eq 1) 'XML must retain document identity, mode, texts and entry counts.'
    Assert ($probe.TocXmlReads -eq 1 -and $probe.HeadingFindCalls -gt 0 -and $probe.TocParagraphLookups -eq 0) 'Initial persistence must not resolve every TOC paragraph.'
    Open-View $documentPath
    Assert ($probe.TocXmlReads -eq 0 -and $probe.HeadingFindCalls -eq 0 -and $probe.TocParagraphLookups -eq 0) 'Reopening must load both XML files without scans or TOC paragraph lookups.'
    Monitor
    Assert ($probe.TocXmlReads -eq 0 -and $probe.HeadingFindCalls -eq 0 -and -not (Field 'headingChangesPending')) 'Monitoring unchanged loaded caches must not trigger a rebuild due to XML newline normalization.'
    Assert ((Field 'nodes').Count -eq 2 -and (Field 'nodes')[1].Tag.Text -eq "Second heading`t2") 'Cached TOC labels must appear immediately.'
    Assert ([NativeHeadingSearchProbe]::ReadEntryStart((Field 'nodes')[1].Tag) -eq 8080 -and $probe.TocParagraphLookups -eq 1) 'A loaded TOC node must lazily resolve its own paragraph.'
    Switch-Mode $true
    Assert ((Field 'nodes')[0].Tag.Text -eq 'First heading' -and [NativeHeadingSearchProbe]::ReadEntryStart((Field 'nodes')[0].Tag) -eq 100) 'Loaded Headings must retain working Word range navigation.'
    $probe.Paragraphs[1].Text = 'Manual heading rebuild & XML escaping'
    $tocBefore = [IO.File]::ReadAllText($tocPath)
    Rebuild
    [xml]$heading = Get-Content -LiteralPath $headingPath -Raw
    Assert ($heading.navigation.entries.entry.text -eq 'Manual heading rebuild & XML escaping' -and [IO.File]::ReadAllText($tocPath) -eq $tocBefore) 'Manual Headings rebuild must rewrite only the heading file.'
    Switch-Mode $false
    $probe.TocRows[0] = "Manual TOC title`t17"
    $headingsBefore = [IO.File]::ReadAllText($headingPath)
    Rebuild
    [xml]$toc = Get-Content -LiteralPath $tocPath -Raw
    Assert ($toc.navigation.entries.entry[0].text -eq "Manual TOC title`t17" -and [IO.File]::ReadAllText($headingPath) -eq $headingsBefore) 'Manual TOC rebuild must rewrite only the TOC file.'
    $probe.Paragraphs[1].Text = 'Automatic hidden heading rebuild'
    Monitor
    Assert ((Field 'headingChangesPending')) 'Heading changes must still arm the delayed rebuild after XML loading.'
    $type.GetField('headingRebuildDueUtc', $flags).SetValue($view, [DateTime]::UtcNow.AddSeconds(-1))
    $null = $type.GetMethod('HeadingRebuildTimer_Tick', $flags).Invoke($view, [object[]]@($null, [EventArgs]::Empty))
    Wait-Idle
    [xml]$heading = Get-Content -LiteralPath $headingPath -Raw
    Assert ($heading.navigation.entries.entry.text -eq 'Automatic hidden heading rebuild') 'The delayed rebuild must persist the hidden Heading cache.'
    Switch-Mode $true
    $probe.TocRows[0] = "Automatic hidden TOC update`t23"
    Monitor
    [xml]$toc = Get-Content -LiteralPath $tocPath -Raw
    Assert ($toc.navigation.entries.entry[0].text -eq "Automatic hidden TOC update`t23") 'Word TOC updates must persist the hidden TOC cache too.'
    $probe.TocRows[0] = "Final visible TOC update`t24"
    Switch-Mode $false
    Monitor
    [xml]$toc = Get-Content -LiteralPath $tocPath -Raw
    Assert ($toc.navigation.entries.entry[0].text -eq "Final visible TOC update`t24") 'Word TOC updates must persist the visible TOC cache.'
    [IO.File]::WriteAllText($headingPath, '<invalid')
    Open-View $documentPath
    Assert ($probe.TocXmlReads -eq 0 -and $probe.HeadingFindCalls -gt 0) 'Corrupt XML must rebuild only that structure, not the other valid cache.'
    [xml]$heading = Get-Content -LiteralPath $headingPath -Raw
    Assert ($heading.navigation.entries.entry.text -eq 'First heading') 'A completed fallback build must replace the corrupt XML.'
    Open-View 'C:\CacheTests\B\Example & document.docx'
    Assert ($probe.TocXmlReads -eq 1 -and $probe.HeadingFindCalls -gt 0) 'Different documents with the same filename must not load each other''s cache.'
    $beforeUntitled = [IO.File]::ReadAllText($headingPath)
    Open-View $null
    Assert ($probe.HeadingFindCalls -gt 0 -and [IO.File]::ReadAllText($headingPath) -eq $beforeUntitled) 'Untitled documents must build in memory without overwriting named-document files.'
    $documentPath = 'C:\CacheTests\Empty.docx'
    Open-View $documentPath $false
    Open-View $documentPath $false
    Assert ($probe.TocXmlReads -eq 0 -and $probe.HeadingFindCalls -eq 0 -and (Field 'nodes').Count -eq 0) 'Empty TOC caches must round-trip without triggering heading or TOC scans.'
    $documentPath = 'C:\CacheTests\Four levels.docx'
    Open-View $documentPath
    $probe.Paragraphs[2].Level = 3
    $probe.Paragraphs[3].Level = 4
    Switch-Mode $true
    Rebuild
    Open-View $documentPath
    Switch-Mode $true
    $loaded = Field 'nodes'
    Assert ($loaded.Count -eq 3 -and $loaded[1].Tag.Level -eq 3 -and $loaded[2].Tag.Level -eq 4 -and
        [object]::ReferenceEquals([Windows.LogicalTreeHelper]::GetParent($loaded[1]), $loaded[0]) -and
        [object]::ReferenceEquals([Windows.LogicalTreeHelper]::GetParent($loaded[2]), $loaded[1])) 'XML loading must preserve Heading 3/4 hierarchy including missing Heading 2 fallback.'
    $store = $assembly.GetType('VstoTocNavigation.NavigationCacheStore', $true)
    $staticFlags = [Reflection.BindingFlags]'Static,NonPublic'
    $read = $store.GetMethod('ReadAsync', $staticFlags).Invoke($null, [object[]]@($directory.PSObject.BaseObject, $documentPath.PSObject.BaseObject, $true, [Threading.CancellationToken]::None))
    $storedTree = $read.GetAwaiter().GetResult()
    $firstStoredEntry = $storedTree.Entries[0]
    $specialText = "Manual break$([char]11) & <Unicode: $([char]0x141)>"
    $firstStoredEntry.Text = $specialText
    $write = $store.GetMethod('WriteAsync', $staticFlags).Invoke($null, [object[]]@($directory.PSObject.BaseObject, $storedTree.PSObject.BaseObject, [Threading.CancellationToken]::None))
    Assert ($write.GetAwaiter().GetResult()) 'Word control characters must not prevent XML cache writing.'
    $read = $store.GetMethod('ReadAsync', $staticFlags).Invoke($null, [object[]]@($directory.PSObject.BaseObject, $documentPath.PSObject.BaseObject, $true, [Threading.CancellationToken]::None))
    $roundTrip = $read.GetAwaiter().GetResult()
    Assert ($roundTrip.Entries[0].Text -eq $specialText) 'Control characters, Unicode and XML metacharacters must round-trip exactly.'
    $headingPath = Cache-Path $true
    $beforeCancelledWrite = [IO.File]::ReadAllText($headingPath)
    $cancel = [Threading.CancellationTokenSource]::new()
    $cancel.Cancel()
    $write = $store.GetMethod('WriteAsync', $staticFlags).Invoke($null, [object[]]@($directory.PSObject.BaseObject, $storedTree.PSObject.BaseObject, $cancel.Token))
    while (-not $write.IsCompleted) { Start-Sleep -Milliseconds 5 }
    Assert ($write.IsCanceled -and [IO.File]::ReadAllText($headingPath) -eq $beforeCancelledWrite) 'A cancelled disk write must retain the previous complete XML file.'
    $cancel.Dispose()
    Assert (@(Get-ChildItem -LiteralPath $directory -Filter '*.tmp').Count -eq 0) 'Completed writes must not leave temporary files.'
    $workingDirectory = $directory
    $directory = Join-Path $workingDirectory 'not-a-directory'
    [IO.File]::WriteAllText($directory, 'Blocks directory creation for an I/O failure test.')
    Open-View 'C:\CacheTests\Inaccessible cache.docx'
    Assert ((Field 'tocCaches').Count -eq 1 -and (Field 'headingCaches').Count -eq 1 -and (Field 'RebuildButton').IsEnabled) 'Disk access failures must not prevent building or using both in-memory trees.'
    $directory = $workingDirectory
    Write-Output "PASS: persistent XML round trips; scan-free reopen; lazy TOC/range navigation; manual and automatic visible/hidden writes; corrupt-file fallback; same-name isolation; unsaved documents; empty TOCs. Test output: $directory"
}
finally { if ($null -ne $view) { $view.StopWatchingDocument() } }
