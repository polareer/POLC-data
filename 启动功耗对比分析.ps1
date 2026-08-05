$ErrorActionPreference = 'Stop'
$programDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$pythonExe = 'C:\应用\soft\Python310\pythonw.exe'
$appFile = Join-Path $programDir 'power_analysis_app.py'

if (-not (Test-Path -LiteralPath $pythonExe)) {
    throw "未找到运行环境：$pythonExe"
}

& $pythonExe $appFile
