param(
    [switch]$SkipPowerPoint,
    [switch]$SkipBrowser,
    [switch]$KeepArtifacts,
    [switch]$UpdateSnapshots
)
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
Set-Location -LiteralPath $root

try {
    Write-Host '[1/6] Generating synthetic PowerPoint & media fixtures...'
    & python .\tests\fixtures.py
    if ($LASTEXITCODE -ne 0) { throw "fixtures.py failed ($LASTEXITCODE)" }

    Write-Host '[2/6] Rendering application icon & compiling binaries...'
    & powershell -NoProfile -ExecutionPolicy Bypass -File .\scripts\icon.ps1
    if ($LASTEXITCODE -ne 0) { throw "icon.ps1 failed ($LASTEXITCODE)" }
    & powershell -NoProfile -ExecutionPolicy Bypass -File .\scripts\build.ps1 -Test
    if ($LASTEXITCODE -ne 0) { throw "build.ps1 -Test failed ($LASTEXITCODE)" }
    & powershell -NoProfile -ExecutionPolicy Bypass -File .\scripts\build.ps1
    if ($LASTEXITCODE -ne 0) { throw "build.ps1 release failed ($LASTEXITCODE)" }

    Write-Host '[3/6] Running core & security regression checks...'
    & .\build\Verify.exe check
    if ($LASTEXITCODE -ne 0) { throw "Verify.exe check failed ($LASTEXITCODE)" }

    & .\build\Verify.exe ui en
    if ($LASTEXITCODE -ne 0) { throw 'English UI failed' }
    if ($UpdateSnapshots) {
        foreach($name in 'home','help','findings','batch','small-home','small-risk'){
            Copy-Item -LiteralPath "qa/en-$name.png" -Destination "docs/images/en-$name.png"
        }
    }
    if ($SkipPowerPoint) {
        Write-Host '[4/6] Running WPF UI automation (static mode, -SkipPowerPoint)...'
        & .\build\Verify.exe ui
        if ($LASTEXITCODE -ne 0) { throw "Verify.exe ui failed ($LASTEXITCODE)" }
    } else {
        Write-Host '[4/6] Running WPF UI automation + live PowerPoint rehearsals + cancel check...'
        $legacy = Join-Path $root 'qa\legacy.ppt'
        if (Get-Process POWERPNT -ErrorAction SilentlyContinue) { throw 'Legacy fixture needs idle PowerPoint' }
        $app = New-Object -ComObject PowerPoint.Application
        try {
            $doc = $app.Presentations.Add(0)
            try {
                $slide = $doc.Slides.Add(1,12)
                $doc.SaveAs($legacy,1)
                foreach($x in 50,300) {
                    $shape=$slide.Shapes.AddShape(1,$x,80,180,120)
                    $effect=$slide.TimeLine.MainSequence.AddEffect($shape,1,0,1)
                }
                $doc.SaveAs((Join-Path $root 'qa\animation.pptx'),24)
                $doc.Password='FixtureOnly'
                $doc.SaveAs((Join-Path $root 'qa\locked.pptx'),24)
                $shape=$effect=$null
            } finally { $doc.Close() }
        } finally {
            if ($app.Presentations.Count -eq 0 -and $app.ProtectedViewWindows.Count -eq 0) { $app.Quit() }
            $slide=$doc=$app=$null
            [GC]::Collect()
            [GC]::WaitForPendingFinalizers()
        }
        & .\build\Verify.exe legacy
        if ($LASTEXITCODE -ne 0) { throw 'Legacy conversion failed' }
        & .\build\Verify.exe probe
        if ($LASTEXITCODE -ne 0) { throw 'Animation preview failed' }
        & .\build\Verify.exe ui play
        if ($LASTEXITCODE -ne 0) { throw "Verify.exe ui play failed ($LASTEXITCODE)" }
        & .\build\Verify.exe full assets/Sample.pptx qa/short.pptx qa/mp3-cbr-id3.pptx qa/transition.pptx
        if ($LASTEXITCODE -ne 0) { throw "Verify.exe full failed ($LASTEXITCODE)" }
    }

    if (-not $SkipBrowser) {
        Write-Host '[5/6] Validating offline HTML CSP, 390px mobile viewport & A4 print PDF...'
        & python .\tests\report_check.py
        if ($LASTEXITCODE -ne 0) { throw "report_check.py failed ($LASTEXITCODE)" }
    } else {
        Write-Host '[5/6] Skipped browser/PDF check (-SkipBrowser).'
    }

    Write-Host '[6/6] Verifying standalone single-file EXE in an isolated temp folder...'
    $isoDir = Join-Path (Join-Path ([IO.Path]::GetTempPath()) 'PptSentinel') ('PptSentinel-Verify-' + [Guid]::NewGuid().ToString('N'))
    New-Item -ItemType Directory -Path $isoDir | Out-Null
    try {
        $isoExe = Join-Path $isoDir 'PPT Sentinel.exe'
        Copy-Item -LiteralPath '.\dist\PPT Sentinel.exe' -Destination $isoExe
        if ($SkipPowerPoint) {
            & powershell -NoProfile -ExecutionPolicy Bypass -File .\tests\portable.ps1 -Exe $isoExe
        } else {
            & powershell -NoProfile -ExecutionPolicy Bypass -File .\tests\portable.ps1 -Exe $isoExe -Playback
        }
        if ($LASTEXITCODE -ne 0) { throw "portable.ps1 failed ($LASTEXITCODE)" }
        $cliOut = & $isoExe --cli --lang zh '.\assets\Sample.pptx' | Out-String
        if ($LASTEXITCODE -ne 0 -or $cliOut -notmatch 'Sample\.pptx') { throw "CLI smoke check failed ($LASTEXITCODE): $cliOut" }
        foreach($arg in '--help','.\assets\Sample.pptx') {
            $output = & $isoExe --cli --lang en $arg | Out-String
            if ($LASTEXITCODE -ne 0 -or $output -match '[一-龥]' -or $output -notmatch 'Usage:|slides') {throw "English CLI failed: $output"}
        }
        Write-Host 'PASS CLI headless check'
    } finally {
        Remove-Item -LiteralPath $isoDir -Recurse -Force -ErrorAction SilentlyContinue
    }

    $shots=@{help='help';home='home';batch='batch';results='findings';played='stage-played';preview='slide-preview';gallery='slides-gallery';export='export-usb';report='offline-report'}
    if ($UpdateSnapshots) {
        if (!$SkipPowerPoint) {
            foreach($name in 'stage-played','slide-preview','export-usb'){
                Copy-Item -LiteralPath "qa/en-$name.png" -Destination "docs/images/en-$name.png"
            }
        }
        if (!$SkipBrowser -and !$SkipPowerPoint) {
            foreach($key in $shots.Keys){Copy-Item -LiteralPath "qa/$key.png" -Destination ("docs/images/"+$shots[$key]+".png")}
        }
    }
    Write-Host 'ALL CHECKS PASSED.'
} finally {
    if (-not $KeepArtifacts) {
        Remove-Item -LiteralPath '.\qa' -Recurse -Force -ErrorAction SilentlyContinue
        Remove-Item -LiteralPath '.\build' -Recurse -Force -ErrorAction SilentlyContinue
    }
}
