#Requires -Version 7.0
[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$ResearchRoot,
    [string]$PythonPath = 'python.exe',
    [string]$Wheelhouse
)
$ErrorActionPreference = 'Stop'
if (!$IsWindows) { throw 'Office MCP 需要 Windows 桌面版 Office。' }
if ($ResearchRoot -notmatch '^[A-Za-z]:[\\/]' -or $ResearchRoot -match '(^|[\\/])\.\.([\\/]|$)') {
    throw '请传入已有科研目录的本机绝对路径。'
}
$root = Get-Item -LiteralPath $ResearchRoot -Force
if (!$root.PSIsContainer -or !$root.Parent) { throw '科研根目录必须是独立文件夹。' }
for ($dir = $root; $dir; $dir = $dir.Parent) {
    if ($dir.Attributes -band [IO.FileAttributes]::ReparsePoint) { throw '科研目录不能经过链接或联接。' }
}
$settings = Join-Path $PSScriptRoot 'office.local.json'
if (Test-Path -LiteralPath $settings) {
    $existing = Get-Content -LiteralPath $settings -Raw -Encoding utf8 | ConvertFrom-Json
    if ($existing.research_root -ne $root.FullName) { throw '现有科研目录不同，请先检查 office.local.json。' }
}
$venv = Join-Path $PSScriptRoot '.venv'
$python = Join-Path $venv 'Scripts\python.exe'
if (!(Test-Path -LiteralPath $venv)) {
    & $PythonPath -I -B -c "import sys,struct; sys.exit(0 if sys.version_info[:2]==(3,13) and struct.calcsize('P')==8 else 1)"
    if ($LASTEXITCODE) { throw '请用 -PythonPath 指定 CPython 3.13 x64。' }
    & $PythonPath -I -B -m venv $venv
    if ($LASTEXITCODE) { throw '创建虚拟环境失败。' }
    $source = @()
    if ($Wheelhouse) { $source = @('--no-index','--find-links',(Get-Item -LiteralPath $Wheelhouse).FullName) }
    & $python -I -B -m pip --isolated --disable-pip-version-check install --only-binary=:all: @source -r (Join-Path $PSScriptRoot 'requirements.lock')
    if ($LASTEXITCODE) { throw '依赖安装失败，请检查包源和未完成的 .venv。' }
} elseif (!(Test-Path -LiteralPath $python -PathType Leaf)) {
    throw '已有 .venv 不完整，请先检查或移走该目录。'
}
& $python -I -B -m pip --disable-pip-version-check check
if ($LASTEXITCODE) { throw '依赖冲突。' }
# Check the COM client without initializing its per-user generated cache.
& $python -I -B -c "import sys,struct,pythoncom,importlib.util,defusedxml,mcp.server.fastmcp; sys.exit(0 if sys.version_info[:2]==(3,13) and struct.calcsize('P')==8 and importlib.util.find_spec('win32com.client') else 1)"
if ($LASTEXITCODE) { throw '请核对 Python 架构及 Office MCP 依赖。' }
if (!(Test-Path -LiteralPath $settings)) {
    @{research_root=$root.FullName} | ConvertTo-Json | Out-File -LiteralPath $settings -Encoding utf8NoBOM -NoClobber
}
Write-Output "Office MCP ready: $python"
