$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase
$root = Split-Path $PSScriptRoot -Parent
$assembly = [Reflection.Assembly]::LoadFrom((Join-Path $root 'bin\Debug\VstoTocNavigation.dll'))
$type = $assembly.GetType('VstoTocNavigation.NavigationPaneView', $true)
$flags = [Reflection.BindingFlags]'Instance,NonPublic'
foreach ($scale in @(1.0, 1.25, 1.5, 2.0)) {
    $view = [Activator]::CreateInstance($type, [object[]]@($null))
    $view.StopWatchingDocument()
    $tree = $type.GetField('ResultsTree', $flags).GetValue($view)
    $headers = New-Object 'Collections.Generic.List[Windows.Controls.TextBlock]'
    foreach ($text in @('Introduction', 'Detailed heading text', 'Search match and page 123')) {
        $header = New-Object Windows.Controls.TextBlock
        $header.Text = $text
        $header.MinHeight = 24
        $header.Padding = [Windows.Thickness]::new(0, 3, 0, 3)
        $headers.Add($header)
        $node = New-Object Windows.Controls.TreeViewItem
        $node.Header = $header
        $null = $tree.Items.Add($node)
    }
    $headers[2].Inlines.Clear()
    $run = New-Object Windows.Documents.Run('Search match')
    $run.Background = [Windows.Media.Brushes]::Yellow
    $headers[2].Inlines.Add($run)
    $headers[2].Inlines.Add((New-Object Windows.Documents.Run(' and page 123')))
    $view.Measure([Windows.Size]::new(360, 260))
    $view.Arrange([Windows.Rect]::new(0, 0, 360, 260))
    $view.UpdateLayout()
    # Update DPI after template-generated visuals exist; this is not an Office-host DPI test.
    [Windows.Media.VisualTreeHelper]::SetRootDpi($view, [Windows.DpiScale]::new($scale, $scale))
    $view.Measure([Windows.Size]::new(360, 260))
    $view.Arrange([Windows.Rect]::new(0, 0, 360, 260))
    $view.UpdateLayout()
    foreach ($header in $headers) {
        if ($header.ActualHeight -le 0 -or
            [Windows.Media.TextOptions]::GetTextFormattingMode($header) -ne [Windows.Media.TextFormattingMode]::Display -or
            [Windows.Media.TextOptions]::GetTextRenderingMode($header) -ne [Windows.Media.TextRenderingMode]::ClearType -or
            -not $header.UseLayoutRounding -or -not $header.SnapsToDevicePixels -or
            [Math]::Abs([Windows.Media.VisualTreeHelper]::GetDpi($header).DpiScaleY - $scale) -gt 0.01) {
            throw ('Text rendering settings were lost at scale {0}.' -f $scale)
        }
    }
    $bitmap = New-Object Windows.Media.Imaging.RenderTargetBitmap([int](360 * $scale), [int](260 * $scale), (96 * $scale), (96 * $scale), ([Windows.Media.PixelFormats]::Pbgra32))
    $bitmap.Render($view)
    $encoder = New-Object Windows.Media.Imaging.PngBitmapEncoder
    $encoder.Frames.Add([Windows.Media.Imaging.BitmapFrame]::Create($bitmap))
    $path = Join-Path $root ('bin\Debug\text-rendering-{0}.png' -f [int]($scale * 100))
    $stream = [IO.File]::Create($path)
    try { $encoder.Save($stream) } finally { $stream.Dispose() }
}
Write-Output 'PASS: Display/ClearType, layout-rounding and pixel-snapping inheritance; offscreen rendering at 100%, 125%, 150%, and 200% DPI. Office host scaling is not covered.'
