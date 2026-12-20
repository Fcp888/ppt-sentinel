param([switch]$Test)
$ErrorActionPreference='Stop'
Set-Location -LiteralPath (Split-Path -Parent $PSScriptRoot)
$fx=Join-Path $env:WINDIR 'Microsoft.NET\Framework64\v4.0.30319'
$csc=Join-Path $fx 'csc.exe'
$references=@('System','System.Core','System.Xml','System.Xml.Linq','System.IO.Compression','System.IO.Compression.FileSystem','Microsoft.CSharp','System.Xaml','System.Web.Extensions','System.Drawing','System.Runtime.Serialization','System.Security','System.Windows.Forms')
$flags=@('/nologo','/codepage:65001','/platform:x64','/optimize+','/warn:4','/warnaserror+','/utf8output','/nowarn:1701')
foreach($ref in $references) { $flags+="/reference:$fx\$ref.dll" }
foreach($ref in 'PresentationCore','PresentationFramework','WindowsBase') { $flags+="/reference:$fx\WPF\$ref.dll" }
$folders=if($Test){@('build','dist','qa')}else{@('dist')}
foreach($folder in $folders) { if(!(Test-Path -LiteralPath $folder)){ New-Item -ItemType Directory -Path $folder | Out-Null } }
$files=@(Get-ChildItem -Path .\src -Recurse -File -Filter '*.cs' | Sort-Object FullName | ForEach-Object {$_.FullName})
foreach($asset in @(Get-ChildItem -LiteralPath 'assets' -File)) { $flags+="/resource:$($asset.FullName),$($asset.Name)" }
if(Test-Path -LiteralPath 'assets\sentinel.ico') {$flags+='/win32icon:assets\sentinel.ico'}
if(Test-Path -LiteralPath 'src\app.manifest') {$flags+='/win32manifest:src\app.manifest'}
if($Test) {
    $files+=@(Get-ChildItem -LiteralPath tests -File -Filter '*.cs' | ForEach-Object {$_.FullName})
    $flags+='/target:exe','/out:build\Verify.exe','/main:Sentinel.Verify','/define:VERIFY'
} else {
    $flags+='/target:winexe','/out:dist\PPT Sentinel.exe','/main:Sentinel.Program'
}
& $csc @flags @files
if($LASTEXITCODE -ne 0){throw "Compilation failed ($LASTEXITCODE)"}
