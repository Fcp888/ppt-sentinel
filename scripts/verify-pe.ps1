param([string]$Exe,[string]$Arch)
$ErrorActionPreference='Stop'
$data=[IO.File]::ReadAllBytes((Resolve-Path -LiteralPath $Exe).Path)
function Read-Word([int]$offset){[BitConverter]::ToUInt16($data,$offset)}
function Read-Dword([int]$offset){[BitConverter]::ToUInt32($data,$offset)}
$pe=Read-Dword 60
$machine=Read-Word ($pe+4)
$opt=$pe+24
$magic=Read-Word $opt
$directory=if($magic -eq 0x20b){112}else{96}
$rva=Read-Dword ($opt+$directory+14*8)
$section=$opt+(Read-Word ($pe+20))
$flags=0
for($i=0;$i -lt (Read-Word ($pe+6));$i++){
    $va=Read-Dword ($section+12)
    if($rva -ge $va -and $rva -lt ($va+(Read-Dword ($section+16)))){
        $flags=Read-Dword ((Read-Dword ($section+20))+$rva-$va+16)
        break
    }
    $section+=40
}
$expected=if($Arch -eq 'x64'){@(0x8664,0x20b,1)}elseif($Arch -eq 'x86'){@(0x14c,0x10b,3)}else{@(0x14c,0x10b,1)}
if($machine -ne $expected[0] -or $magic -ne $expected[1] -or ($flags -band 0x20003) -ne $expected[2]){throw "Bad PE for $Arch machine=$machine flags=$flags"}
foreach($arg in '--help','.\assets\Sample.pptx'){
    $result=& $Exe --cli --lang en $arg | Out-String
    if($LASTEXITCODE -ne 0 -or $result -notmatch 'Usage:|6 slides'){throw "Smoke failed $Arch $result"}
}
Write-Host ('PASS {0} machine=0x{1:X4} magic=0x{2:X} flags=0x{3:X} help + scan' -f $Arch,$machine,$magic,$flags)
