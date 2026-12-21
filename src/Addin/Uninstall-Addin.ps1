$ErrorActionPreference='Stop'
$id='PPTSentinel.Addin'
foreach($view in 'Registry32','Default') {
    $user=[Microsoft.Win32.RegistryKey]::OpenBaseKey('CurrentUser',$view)
    try {
        foreach($path in "Software\Microsoft\Office\PowerPoint\Addins\$id","Software\Classes\$id",'Software\Classes\CLSID\{DBC766F0-EAC3-4804-9506-904B1903D70B}') {
            $user.DeleteSubKeyTree($path,$false)
        }
        $wl=$user.OpenSubKey('Software\Kingsoft\Office\WPP\AddinsWL',$true)
        if($wl){try {$wl.DeleteValue($id,$false)} finally {$wl.Dispose()}}
    } finally {$user.Dispose()}
}
