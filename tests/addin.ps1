param([string]$Folder='dist',[switch]$WpsOnly)
$ErrorActionPreference='Stop'
if (-not (Test-Path -LiteralPath (Join-Path $Folder 'PPTSentinel.Addin.dll'))) {
    throw "Missing PPTSentinel.Addin.dll in '$Folder'. Run scripts/package.ps1 -Zip first and pass -Folder <extracted-zip>/addin."
}
if(Get-Process POWERPNT,wpp -ErrorAction SilentlyContinue){throw 'Close PowerPoint and WPS first.'}
if(Test-Path HKCU:\Software\Classes\PPTSentinel.Addin){throw 'Existing add-in registration.'}
Add-Type -AssemblyName UIAutomationClient,UIAutomationTypes
$ui=[Windows.Automation.AutomationElement]
$tree=[Windows.Automation.TreeScope]
$condition=New-Object Windows.Automation.PropertyCondition($ui::NameProperty,'PPT Sentinel')
try {
    & "$Folder\Install-Addin.ps1" -TestWps
    $hosts=if($WpsOnly){'KWPP.Application'}else{'PowerPoint.Application','PowerPoint.Application','KWPP.Application'}
    foreach($prog in $hosts) {
        $app=$null
        $deck=$null
        try {
            $app=New-Object -ComObject $prog
            $app.Visible=-1
            $deck=$app.Presentations.Open((Resolve-Path assets/Sample.pptx).Path,-1,0,-1)
            Start-Sleep -Seconds 3
            $connected=$false
            foreach($plugin in $app.COMAddIns){if($plugin.ProgId -eq 'PPTSentinel.Addin'){$connected=$plugin.Connect}}
            $found=$false
            foreach($process in (Get-Process POWERPNT,wpp,wps -ErrorAction SilentlyContinue)){
                if($process.MainWindowHandle -eq [IntPtr]::Zero){continue}
                $root=$ui::FromHandle($process.MainWindowHandle)
                $button=$root.FindFirst($tree::Descendants,$condition)
                if($button){
                    $found=$true
                    if($button.Current.ControlType -eq [Windows.Automation.ControlType]::Button -and !(Get-Process 'PPT Sentinel' -ErrorAction SilentlyContinue)){
                        $button.GetCurrentPattern([Windows.Automation.InvokePattern]::Pattern).Invoke()
                        Start-Sleep -Seconds 3
                        $child=Get-Process 'PPT Sentinel' -ErrorAction SilentlyContinue
                        if($child){ "Launch $($child.MainWindowTitle)";[void]$child.CloseMainWindow() }
                    }
                }
            }
            $behavior=(Get-ItemProperty HKCU:\Software\Microsoft\Office\PowerPoint\Addins\PPTSentinel.Addin).LoadBehavior
            "$prog $($app.Version) connected=$connected ribbon=$found LoadBehavior=$behavior"
        } catch {Write-Warning "$prog $_"}
        finally {
            if($deck){$deck.Close();[void][Runtime.InteropServices.Marshal]::ReleaseComObject($deck)}
            if($app -and !$app.Presentations.Count){$app.Quit();[void][Runtime.InteropServices.Marshal]::ReleaseComObject($app)}
            $plugin=$null
            [GC]::Collect()
            [GC]::WaitForPendingFinalizers()
            Start-Sleep -Seconds 2
        }
    }
} finally { & "$Folder\Uninstall-Addin.ps1" }
