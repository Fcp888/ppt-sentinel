param([switch]$TestWps)
$ErrorActionPreference='Stop'
$dll=(Resolve-Path -LiteralPath "$PSScriptRoot\PPTSentinel.Addin.dll").Path
$name=[Reflection.AssemblyName]::GetAssemblyName($dll)
$view=if($name.ProcessorArchitecture -eq 'X86'){'Registry32'}else{'Default'}
$user=[Microsoft.Win32.RegistryKey]::OpenBaseKey('CurrentUser',$view)
$id='PPTSentinel.Addin'
$clsid='{DBC766F0-EAC3-4804-9506-904B1903D70B}'
function Write-AddinValues($path,$values) {
    $key=$user.CreateSubKey($path)
    try {foreach($item in $values.GetEnumerator()) {$key.SetValue($item.Key,$item.Value)}} finally {$key.Dispose()}
}
try {
    Write-AddinValues "Software\Classes\CLSID\$clsid\InprocServer32" @{
        ''='mscoree.dll';ThreadingModel='Both';RuntimeVersion='v4.0.30319';Class='Sentinel.Addin'
        Assembly=$name.FullName;CodeBase=[uri]::UnescapeDataString(([uri]$dll).AbsoluteUri)
    }
    Write-AddinValues "Software\Classes\CLSID\$clsid\ProgID" @{''=$id}
    Write-AddinValues "Software\Classes\$id\CLSID" @{''=$clsid}
    Write-AddinValues "Software\Microsoft\Office\PowerPoint\Addins\$id" @{
        LoadBehavior=3;FriendlyName='PPT Sentinel';Description='Inspect the active presentation'
    }
    if($TestWps -and (Test-Path 'HKCU:\Software\Kingsoft\Office\WPP\AddinsWL')) {
        Write-AddinValues 'Software\Kingsoft\Office\WPP\AddinsWL' @{$id=''}
    }
} catch { & "$PSScriptRoot\Uninstall-Addin.ps1";throw }
finally {$user.Dispose()}
