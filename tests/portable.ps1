# Verify controls in an independently launched release process without interacting with any other window.
param([string]$Exe = '.\dist\PPT Sentinel.exe', [switch]$Playback)
$ErrorActionPreference = 'Stop'
$path = (Resolve-Path -LiteralPath $Exe).Path
Add-Type -AssemblyName UIAutomationClient,UIAutomationTypes
$root = [Windows.Automation.AutomationElement]::RootElement
$proc = Start-Process -FilePath $path -ArgumentList '--lang zh --sample' -PassThru -WindowStyle Hidden
$byProcess = [Windows.Automation.PropertyCondition]::new([Windows.Automation.AutomationElement]::ProcessIdProperty, $proc.Id)
function Find-SentinelWindow {
    $root.FindFirst([Windows.Automation.TreeScope]::Children, $byProcess)
}
function Find-SentinelItem([string]$Name, [int]$Seconds=12) {
    $byName = [Windows.Automation.PropertyCondition]::new([Windows.Automation.AutomationElement]::NameProperty, $Name)
    $watch=[Diagnostics.Stopwatch]::StartNew()
    while ($watch.Elapsed.TotalSeconds -lt $Seconds) {
        if ($proc.HasExited) { throw "Release exited unexpectedly with code $($proc.ExitCode)" }
        $window=Find-SentinelWindow
        if ($window) {
            $item=$window.FindFirst([Windows.Automation.TreeScope]::Descendants,$byName)
            if ($item -and $item.Current.IsEnabled) {return $item}
        }
        Start-Sleep -Milliseconds 125
    }
    throw "No enabled control: $Name"
}
function Invoke-SentinelButton([string]$Name) {
    $b = Find-SentinelItem $Name
    $b.GetCurrentPattern([Windows.Automation.InvokePattern]::Pattern).Invoke()
    Write-Output "PASS $Name"
}
try {
    Invoke-SentinelButton '幻灯片'
    Invoke-SentinelButton '音视频'
    Invoke-SentinelButton '自动彩排'
    if ($Playback) {
        Invoke-SentinelButton '快速彩排'
        $null=Find-SentinelItem '快速彩排完成' 85
        $null=Find-SentinelItem '自动播放'
        $null=Find-SentinelItem '主动试播'
        Write-Output 'PASS stage in shipping executable'
    }
    Invoke-SentinelButton '现场确认'
    Invoke-SentinelButton '检查结果'
    Invoke-SentinelButton '返回首页'
    $null=Find-SentinelItem '选择文稿'
    $cliText = & $Exe --cli --lang zh --engine auto --password FixtureOnly '.\qa\standard.pptx' | Out-String
    if ($cliText -match 'FixtureOnly' -or $cliText -notmatch 'standard\.pptx \| 6') { throw 'Protected CLI scan failed' }
    Write-Output 'PASS protected CLI scan'
    Write-Output 'PASS independent EXE and embedded sample'
} finally {
    if (!$proc.HasExited) {
        $wnd=Find-SentinelWindow
        if ($wnd) { $wnd.GetCurrentPattern([Windows.Automation.WindowPattern]::Pattern).Close() }
        if (!$proc.WaitForExit(12000)) {throw "Release did not quit cleanly. PID $($proc.Id)"}
    }
}
