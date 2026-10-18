$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase, System.Windows.Forms, WindowsFormsIntegration
[Threading.SynchronizationContext]::SetSynchronizationContext(
    [Windows.Threading.DispatcherSynchronizationContext]::new([Windows.Threading.Dispatcher]::CurrentDispatcher))
$root = Split-Path $PSScriptRoot -Parent
$interop = Join-Path $root 'obj\Debug\Interop.Microsoft.Office.Interop.Word.dll'
$null = [Reflection.Assembly]::LoadFrom($interop)
Add-Type -Path (Join-Path $PSScriptRoot 'NativeHeadingSearchProbe.cs') -ReferencedAssemblies @($interop, 'System', 'System.Core')
Add-Type @'
using System;
using System.Runtime.InteropServices;
public static class PaneFocusNative {
    [DllImport("user32.dll")] public static extern IntPtr SetFocus(IntPtr hwnd);
    [DllImport("user32.dll")] public static extern IntPtr GetFocus();
    [DllImport("user32.dll")] public static extern bool GetKeyboardState(byte[] state);
    [DllImport("user32.dll")] public static extern bool SetKeyboardState(byte[] state);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)]
    public static extern IntPtr SendMessage(IntPtr hwnd, int message, IntPtr wParam, IntPtr lParam);
}
'@
$assembly = [Reflection.Assembly]::LoadFrom((Join-Path $root 'bin\Debug\VstoTocNavigation.dll'))
$controlType = $assembly.GetType('VstoTocNavigation.NavigationPaneControl', $true)
$viewType = $assembly.GetType('VstoTocNavigation.NavigationPaneView', $true)
$flags = [Reflection.BindingFlags]'Instance,NonPublic'

function Assert($condition, $message) { if (-not $condition) { throw $message } }
function Pump {
    [Windows.Forms.Application]::DoEvents()
    $frame = New-Object Windows.Threading.DispatcherFrame
    $callback = [Action]{ $frame.Continue = $false }.GetNewClosure()
    $null = [Windows.Threading.Dispatcher]::CurrentDispatcher.BeginInvoke([Windows.Threading.DispatcherPriority]::ApplicationIdle, $callback)
    [Windows.Threading.Dispatcher]::PushFrame($frame)
}
function Wait-Task($task) {
    $watch = [Diagnostics.Stopwatch]::StartNew()
    while (-not $task.IsCompleted) {
        Pump
        if ($watch.Elapsed.TotalSeconds -gt 30) { throw 'Focus test timed out.' }
        Start-Sleep -Milliseconds 5
    }
    $null = $task.GetAwaiter().GetResult()
    Pump
}
function Request-SearchFocus {
    $null = $viewType.GetMethod('RequestPaneFocus', $flags).Invoke($view,
        [object[]]@($search, [Windows.Threading.DispatcherPriority]::Input))
    Pump
}
function Click-Element($element) {
    $savedKeys = New-Object byte[] 256
    $null = [PaneFocusNative]::GetKeyboardState($savedKeys)
    $keys = $savedKeys.Clone()
    try {
        $keys[1] = 0x80
        $null = [PaneFocusNative]::SetKeyboardState($keys)
        foreach ($event in @([Windows.Input.Mouse]::PreviewMouseDownEvent, [Windows.Input.Mouse]::MouseDownEvent)) {
            $args = [Windows.Input.MouseButtonEventArgs]::new([Windows.Input.Mouse]::PrimaryDevice, [Environment]::TickCount, [Windows.Input.MouseButton]::Left)
            $args.RoutedEvent = $event
            $element.RaiseEvent($args)
        }
        $keys[1] = 0
        $null = [PaneFocusNative]::SetKeyboardState($keys)
        foreach ($event in @([Windows.Input.Mouse]::PreviewMouseUpEvent, [Windows.Input.Mouse]::MouseUpEvent)) {
            $args = [Windows.Input.MouseButtonEventArgs]::new([Windows.Input.Mouse]::PrimaryDevice, [Environment]::TickCount, [Windows.Input.MouseButton]::Left)
            $args.RoutedEvent = $event
            $element.RaiseEvent($args)
        }
        Pump
    }
    finally { $null = [PaneFocusNative]::SetKeyboardState($savedKeys) }
}

# Real native/WPF focus with a mock Word surface; keep the test window offscreen.
$form = New-Object Windows.Forms.Form
$form.StartPosition = 'Manual'
$form.Location = [Drawing.Point]::new(-32000, -32000)
$form.Size = [Drawing.Size]::new(360, 480)
$form.ShowInTaskbar = $false
$wordSurface = New-Object Windows.Forms.TextBox
$wordSurface.Dock = 'Bottom'
$document = [NativeHeadingSearchProbe]::CreateNavigationDocument()
$window = [NativeHeadingSearchProbe]::CreateWindow($document)
$selectionProbe = @{ FocusReachedWord = $false }
$onSelect = [Action]{
    $null = [PaneFocusNative]::SetFocus($wordSurface.Handle)
    $selectionProbe.FocusReachedWord = [PaneFocusNative]::GetFocus() -eq $wordSurface.Handle
}.GetNewClosure()
$application = [NativeHeadingSearchProbe]::CreateNavigationApplication($window, $onSelect)
$constructor = $controlType.GetConstructors() | Where-Object { $_.GetParameters().Count -eq 2 }
$control = $constructor.Invoke([object[]]@($application.PSObject.BaseObject, $window.PSObject.BaseObject))
$control.Dock = 'Fill'
$view = $controlType.GetField('view', $flags).GetValue($control)
$view.StopWatchingDocument()
$search = $viewType.GetField('SearchTextBox', $flags).GetValue($view)
$switch = $viewType.GetField('ModeSwitch', $flags).GetValue($view)
$nodes = $viewType.GetField('nodes', $flags).GetValue($view)
$paneHost = $controlType.GetField('host', $flags).GetValue($control)
$nativeChild = New-Object Windows.Forms.TextBox
$nativeChild.Location = [Drawing.Point]::new(-100, -100)
$paneHost.Controls.Add($nativeChild)
$form.Controls.Add($control)
$form.Controls.Add($wordSurface)
try {
    $form.Show()
    Pump
    $focusRequests = @{ Count = 0 }
    $focusObserver = [EventHandler]{ $focusRequests.Count++ }.GetNewClosure()
    $viewType.GetEvent('PaneFocusRequested', $flags).GetAddMethod($true).Invoke($view, [object[]]@($focusObserver))
    foreach ($headings in @($true, $false)) {
        $switch.IsChecked = $headings
        $getEntries = $viewType.GetMethod('GetEntriesAsync', $flags)
        $entriesTask = $getEntries.Invoke($view, [object[]]@($document.PSObject.BaseObject, $headings, [Threading.CancellationToken]::None))
        Wait-Task $entriesTask
        $entries = $entriesTask.GetType().GetProperty('Result').GetValue($entriesTask, $null)
        $render = $viewType.GetMethod('RenderEntriesAsync', $flags)
        Wait-Task ($render.Invoke($view, [object[]]@($entries, [Threading.CancellationToken]::None, $false, -1)))
        $search.Text = 'entry'
        $null = $paneHost.Focus()
        $null = $search.Focus()
        Pump
        & {
            $viewType.GetField('stopped', $flags).SetValue($view, $false)
            $viewType.GetField('displayedHeadings', $flags).SetValue($view, $headings)
            $viewType.GetField('displayedDocument', $flags).SetValue($view, $document.PSObject.BaseObject)
            $viewType.GetField('contextDocument', $flags).SetValue($view, $document.PSObject.BaseObject)
            $null = [PaneFocusNative]::SetFocus($wordSurface.Handle)
            $scrollsBeforeSync = [NativeHeadingSearchProbe]::ScrollCount
            $selectionsBeforeSync = [NativeHeadingSearchProbe]::SelectCount
            $documentClick = $nodes[2].Tag.GetType().GetProperty('Range').GetValue($nodes[2].Tag, $null)
            $null = $viewType.GetMethod('SynchronizeDocumentSelection').Invoke($view, [object[]]@($documentClick.PSObject.BaseObject))
            Pump
            Assert ($nodes[2].IsSelected) 'Clicking a heading or TOC entry in Word must select its matching tree node.'
            Assert ([PaneFocusNative]::GetFocus() -eq $wordSurface.Handle) 'Document-to-tree synchronization must not steal native focus from Word.'
            Assert ([NativeHeadingSearchProbe]::ScrollCount -eq $scrollsBeforeSync -and [NativeHeadingSearchProbe]::SelectCount -eq $selectionsBeforeSync) 'Selecting a tree node from Word must not navigate back into Word.'
            $viewType.GetField('stopped', $flags).SetValue($view, $true)
            $null = $paneHost.Focus()
            $null = $search.Focus()
            Pump
        }
        $before = [NativeHeadingSearchProbe]::ScrollCount
        $selectedBefore = [NativeHeadingSearchProbe]::SelectCount
        $source = [Windows.PresentationSource]::FromVisual($search)
        $navigationNode = $nodes[$nodes.Count - 1]
        Assert ($navigationNode.Tag.Level -eq 4) 'Navigation tests must include level 4 in both modes.'
        $header = $navigationNode.Header
        Click-Element $header
        Assert ([NativeHeadingSearchProbe]::ScrollCount -eq $before + 1) 'Mouse release must scroll to the document range.'
        Assert ([NativeHeadingSearchProbe]::LastScrolledStart -eq [NativeHeadingSearchProbe]::ReadEntryStart($navigationNode.Tag)) 'Scroll-only navigation must still target the clicked heading or TOC entry.'
        $entryEnd = [NativeHeadingSearchProbe]::ReadEntryEnd($navigationNode.Tag)
        if ($headings) {
            Assert ([NativeHeadingSearchProbe]::LastScrolledEnd -eq 100000) 'Headings navigation must extend the separate scroll range to the document end to request top alignment.'
        } else {
            Assert ([NativeHeadingSearchProbe]::LastScrolledEnd -eq $entryEnd) 'TOC navigation must keep scrolling only its original entry range.'
        }
        Assert ([NativeHeadingSearchProbe]::LastSelectedEnd -eq $entryEnd -and [NativeHeadingSearchProbe]::ReadEntryEnd($navigationNode.Tag) -eq $entryEnd) 'Top alignment must not expand the selected heading or modify its cached navigation range.'
        Assert ([NativeHeadingSearchProbe]::SelectCount -eq $selectedBefore + 1) 'Tree navigation must highlight its Word range.'
        Assert ($selectionProbe.FocusReachedWord) 'Test must reproduce Word taking focus when its range is selected.'
        Assert ([PaneFocusNative]::GetFocus() -eq $source.Handle) 'Navigation must restore the pane after Word takes native focus, without clearing Word selection.'
        Assert ([NativeHeadingSearchProbe]::ActivateCount -eq 0) 'Navigation must not explicitly activate Word.'
        Click-Element $search
        Pump
        Assert ($paneHost.ContainsFocus -and $search.IsKeyboardFocused) 'Clicking search must restore native and WPF keyboard focus.'
        Assert ([PaneFocusNative]::GetFocus() -eq $source.Handle) 'Native focus must target the WPF input window, not its WinForms wrapper.'
        $search.CaretIndex = $search.Text.Length
        $null = [PaneFocusNative]::SendMessage([PaneFocusNative]::GetFocus(), 0x0102, [IntPtr][int][char]'z', [IntPtr]::Zero)
        Pump
        Assert ($search.Text -eq 'entryz') 'Native character input must edit search after document navigation.'
        $null = [PaneFocusNative]::SetFocus($wordSurface.Handle)
        Click-Element $search
        Pump
        Assert ($search.IsKeyboardFocused -and [PaneFocusNative]::GetFocus() -eq $source.Handle) 'Search must also recover after a separate click in the document.'
        $search.CaretIndex = $search.Text.Length
        $null = [PaneFocusNative]::SendMessage([PaneFocusNative]::GetFocus(), 0x0102, [IntPtr][int][char]'w', [IntPtr]::Zero)
        Pump
        Assert ($search.Text -eq 'entryzw') 'Search must accept native input after returning from the document.'
        $null = [PaneFocusNative]::SetFocus($nativeChild.Handle)
        Assert ($paneHost.ContainsFocus -and [PaneFocusNative]::GetFocus() -eq $nativeChild.Handle) 'Test must reproduce native focus inside the host but outside WPF.'
        Click-Element $search
        Pump
        Assert ($search.IsKeyboardFocused -and [PaneFocusNative]::GetFocus() -eq $source.Handle) 'Search must recover even when ContainsFocus was already true.'
        $search.CaretIndex = $search.Text.Length
        $null = [PaneFocusNative]::SendMessage([PaneFocusNative]::GetFocus(), 0x0102, [IntPtr][int][char]'x', [IntPtr]::Zero)
        Pump
        Assert ($search.Text -eq 'entryzwx') 'Search must accept native input after focus leaves WPF but remains inside the host.'
        $search.Text = 'abcdef'
        $search.CaretIndex = 3
        Pump
        $requestsBefore = $focusRequests.Count
        Request-SearchFocus
        Assert ($focusRequests.Count -eq $requestsBefore) 'An already focused Search must not reactivate the host.'
        Assert ($search.CaretIndex -eq 3) 'An unnecessary focus request must not move the caret.'
        $null = [PaneFocusNative]::SendMessage([PaneFocusNative]::GetFocus(), 0x0102, [IntPtr][int][char]'X', [IntPtr]::Zero)
        Pump
        Assert ($search.Text -eq 'abcXdef' -and $search.CaretIndex -eq 4) 'Native input must insert at the preserved middle caret position.'
        [Windows.Documents.EditingCommands]::Backspace.Execute($null, $search)
        Pump
        Assert ($search.Text -eq 'abcdef' -and $search.CaretIndex -eq 3) 'Backspace must remove one character, not insert a space or move the caret.'
        [Windows.Documents.EditingCommands]::Backspace.Execute($null, $search)
        Pump
        Assert ($search.Text -eq 'abdef' -and $search.CaretIndex -eq 2) 'Repeated Backspace must continue deleting at the caret.'
        $search.Select(1, 3)
        Request-SearchFocus
        Assert ($search.SelectionStart -eq 1 -and $search.SelectionLength -eq 3) 'Repeated focus requests must preserve a selected text range.'
        $null = [PaneFocusNative]::SetFocus($wordSurface.Handle)
        Request-SearchFocus
        Assert ($search.IsKeyboardFocused -and [PaneFocusNative]::GetFocus() -eq $source.Handle) 'Necessary native-focus recovery must still work.'
        Assert ($search.SelectionStart -eq 1 -and $search.SelectionLength -eq 3) 'Necessary host recovery must preserve the text selection.'
        $search.Text = 'entryzwx'
        Pump
        $searchKey = [Windows.Input.KeyEventArgs]::new([Windows.Input.Keyboard]::PrimaryDevice,
            $source, [Environment]::TickCount, [Windows.Input.Key]::Enter)
        $searchKey.RoutedEvent = [Windows.UIElement]::PreviewKeyDownEvent
        $search.RaiseEvent($searchKey)
        Pump
        Assert ($searchKey.Handled -and $search.Text -eq 'entryzwx') 'Enter in Search must rerun the current query without changing it.'
        Assert ($search.IsKeyboardFocused -and [PaneFocusNative]::GetFocus() -eq $source.Handle) 'Repeating a search must keep keyboard focus in Search.'
        Assert ([NativeHeadingSearchProbe]::ScrollCount -eq $before + 1 -and [NativeHeadingSearchProbe]::SelectCount -eq $selectedBefore + 1) 'Search Enter must not navigate or change Word selection.'
        $key = [Windows.Input.KeyEventArgs]::new([Windows.Input.Keyboard]::PrimaryDevice, [Windows.PresentationSource]::FromVisual($header), [Environment]::TickCount, [Windows.Input.Key]::Enter)
        $key.RoutedEvent = [Windows.UIElement]::KeyDownEvent
        $navigationNode.RaiseEvent($key)
        Assert ([NativeHeadingSearchProbe]::ScrollCount -eq $before + 2 -and [NativeHeadingSearchProbe]::SelectCount -eq $selectedBefore + 2) 'Enter must scroll to and highlight the selected node in Word.'
        Assert ([NativeHeadingSearchProbe]::LastScrolledEnd -eq $(if ($headings) { 100000 } else { $entryEnd })) 'Keyboard navigation must use the same mode-specific scroll alignment as clicking.'
    }
    Assert ([NativeHeadingSearchProbe]::ScrollCount -eq 4) 'Mouse and keyboard navigation must still scroll Word in both modes.'
    Write-Output 'PASS: heading/TOC navigation with Word range selection; search-focus recovery; caret/selection preservation; middle insertion and repeated Backspace; search Enter preserves document selection. Word calls are mocked.'
}
finally { $form.Dispose() }
