param([switch]$Zip,[switch]$AllWindows,
    [ValidateSet('x64','x86','arm64')][string]$Arch='x64',
    [ValidatePattern('^v[0-9]+\.[0-9]+\.[0-9]+$')][string]$Tag='v0.6.0')
$ErrorActionPreference='Stop'
$root=Split-Path -Parent $PSScriptRoot
Set-Location -LiteralPath $root
& "$PSScriptRoot\icon.ps1"
$utf8=New-Object System.Text.UTF8Encoding($false)
$targets=if($AllWindows){'x64','x86','arm64'}else{$Arch}
$lines=foreach($target in $targets) {
    & "$PSScriptRoot\build.ps1" -Arch $target | Out-Host
    $dir=if($target -eq 'x64'){'dist'}else{"dist/win-$target"}
    $exe=Join-Path $dir 'PPT Sentinel.exe'
    & "$PSScriptRoot\verify-pe.ps1" -Exe $exe -Arch $target | Out-Host
    $hash=(Get-FileHash -LiteralPath $exe -Algorithm SHA256).Hash.ToLowerInvariant()
    $relative=if($target -eq 'x64'){'PPT Sentinel.exe'}else{"win-$target/PPT Sentinel.exe"}
    "$hash  $relative"
    if($Zip -or $AllWindows) {
        $stage=Join-Path $root ('dist/stage-'+[guid]::NewGuid().ToString('N'))
        New-Item -ItemType Directory -Path $stage | Out-Null
        try {
            Copy-Item -LiteralPath $exe,'README.md','README_EN.md','LICENSE','ATTRIBUTIONS.md' -Destination $stage
            New-Item -ItemType Directory "$stage/addin" | Out-Null
            Copy-Item src/Addin/*.cmd,src/Addin/*.ps1,src/Addin/*.txt "$stage/addin"
            Copy-Item "$dir/PPTSentinel.Addin.dll" "$stage/addin"
            [IO.File]::WriteAllText((Join-Path $stage 'SHA256SUMS.txt'),"$hash  PPT Sentinel.exe`r`n",$utf8)
            $file="PPT-Sentinel-$Tag-win-$target.zip"
            Compress-Archive -Path "$stage\*" -DestinationPath "dist/$file" -Force
            "$((Get-FileHash -LiteralPath "dist/$file" -Algorithm SHA256).Hash.ToLowerInvariant())  $file"
        } finally {
            if((Split-Path -Parent (Resolve-Path -LiteralPath $stage).Path) -eq (Resolve-Path dist).Path){
                Remove-Item -LiteralPath $stage -Recurse -Force
            }
        }
    }
}
[IO.File]::WriteAllLines((Join-Path $root 'dist/SHA256SUMS.txt'),[string[]]$lines,$utf8)
$lines
