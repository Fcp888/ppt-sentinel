$ErrorActionPreference='Stop'
Set-Location -LiteralPath (Split-Path -Parent $PSScriptRoot)
Add-Type -AssemblyName PresentationFramework,PresentationCore,WindowsBase
$view=[Windows.Markup.XamlReader]::Parse([IO.File]::ReadAllText((Resolve-Path 'assets\Logo.xaml')))
$ico=[IO.BinaryWriter]::new([IO.File]::Create((Join-Path (Get-Location) 'assets\sentinel.ico')))
try {
    [int[]]$sizes=16,24,32,48,64,128,256
    $ico.Write([uint16]0)
    $ico.Write([uint16]1)
    $ico.Write([uint16]$sizes.Length)
    $offset=6+16*$sizes.Length
    $images=[Collections.Generic.List[byte[]]]::new()
    foreach($s in $sizes) {
        $view.Measure([Windows.Size]::new($s,$s))
        $view.Arrange([Windows.Rect]::new(0,0,$s,$s))
        $view.UpdateLayout()
        $bmp=[Windows.Media.Imaging.RenderTargetBitmap]::new($s,$s,96,96,[Windows.Media.PixelFormats]::Pbgra32)
        $bmp.Render($view)
        $png=[Windows.Media.Imaging.PngBitmapEncoder]::new()
        $png.Frames.Add([Windows.Media.Imaging.BitmapFrame]::Create($bmp))
        $ms=[IO.MemoryStream]::new()
        $png.Save($ms)
        $images.Add($ms.ToArray())
        $ico.Write([byte]($s%256))
        $ico.Write([byte]($s%256))
        $ico.Write([uint16]0)
        $ico.Write([uint16]1)
        $ico.Write([uint16]32)
        $ico.Write([uint32]$ms.Length)
        $ico.Write([uint32]$offset)
        $offset+=$ms.Length
        $ms.Dispose()
    }
    foreach($arr in $images) {$ico.Write([byte[]]$arr)}
} finally {$ico.Dispose()}
