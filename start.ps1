#Requires -Version 7.0
param([switch]$Verify,[switch]$Samples)
$ErrorActionPreference='Stop'
$python=Join-Path $PSScriptRoot '.venv\Scripts\python.exe'
if (!(Test-Path -LiteralPath $python -PathType Leaf)) { throw '请先运行 setup.ps1' }
if($Verify -or $Samples){
    $modes=if($Samples){@('samples')}else{@('smoke','reopen')}
    & $python -I -B -X utf8 (Join-Path $PSScriptRoot 'verify.py') @modes
}else{
    & $python -I -B -X utf8 (Join-Path $PSScriptRoot 'server.py')
}
exit $LASTEXITCODE
