param([switch]$Zip)
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
Set-Location -LiteralPath $root

& powershell -NoProfile -ExecutionPolicy Bypass -File .\scripts\icon.ps1
if ($LASTEXITCODE -ne 0) { throw "icon.ps1 failed ($LASTEXITCODE)" }

& powershell -NoProfile -ExecutionPolicy Bypass -File .\scripts\build.ps1
if ($LASTEXITCODE -ne 0) { throw "build.ps1 failed ($LASTEXITCODE)" }

$exePath = Resolve-Path -LiteralPath '.\dist\PPT Sentinel.exe'
$hash = (Get-FileHash -LiteralPath $exePath -Algorithm SHA256).Hash.ToLowerInvariant()
$size = (Get-Item -LiteralPath $exePath).Length
$sumLine = "$hash  PPT Sentinel.exe"
$utf8NoBom = New-Object System.Text.UTF8Encoding($false)
[System.IO.File]::WriteAllText((Join-Path $root 'dist\SHA256SUMS.txt'), "$sumLine`r`n", $utf8NoBom)

Write-Host "Built: dist\PPT Sentinel.exe ($size bytes)"
Write-Host "SHA256: $hash"

if ($Zip) {
    $stageDir = Join-Path (Join-Path ([IO.Path]::GetTempPath()) 'PptSentinel') ('PptSentinel-Release-' + [Guid]::NewGuid().ToString('N'))
    New-Item -ItemType Directory -Path $stageDir | Out-Null
    try {
        Copy-Item -LiteralPath '.\dist\PPT Sentinel.exe' -Destination $stageDir
        Copy-Item -LiteralPath '.\dist\SHA256SUMS.txt' -Destination $stageDir
        if (Test-Path -LiteralPath '.\README.md') { Copy-Item -LiteralPath '.\README.md' -Destination $stageDir }
        Copy-Item -LiteralPath '.\README_EN.md' -Destination $stageDir
        if (Test-Path -LiteralPath '.\LICENSE') { Copy-Item -LiteralPath '.\LICENSE' -Destination $stageDir }
        $zipOut = Join-Path $root 'dist\PPT-Sentinel-v0.4.0-win-x64.zip'
        if (Test-Path -LiteralPath $zipOut) { Remove-Item -LiteralPath $zipOut -Force }
        Compress-Archive -Path (Join-Path $stageDir '*') -DestinationPath $zipOut
        $zipHash = (Get-FileHash -LiteralPath $zipOut -Algorithm SHA256).Hash.ToLowerInvariant()
        Write-Host "Archive: dist\PPT-Sentinel-v0.4.0-win-x64.zip"
        [System.IO.File]::AppendAllText((Join-Path $root 'dist\SHA256SUMS.txt'), "$zipHash  $([IO.Path]::GetFileName($zipOut))"+[Environment]::NewLine, $utf8NoBom)
        Write-Host "Archive SHA256: $zipHash"
    } finally {
        Remove-Item -LiteralPath $stageDir -Recurse -Force -ErrorAction SilentlyContinue
    }
}
