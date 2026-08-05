$ErrorActionPreference = 'Stop'
$programDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$pythonExe = 'C:\Users\zzr\.cache\codex-runtimes\codex-primary-runtime\dependencies\python\python.exe'
$scriptFile = Join-Path $programDir '统一时间显示.py'

if (-not (Test-Path -LiteralPath $pythonExe)) {
    throw "未找到运行环境：$pythonExe"
}

& $pythonExe $scriptFile @args
if ($LASTEXITCODE -ne 0) {
    throw "时间格式处理失败，退出代码：$LASTEXITCODE"
}

Write-Host ''
Write-Host '处理完成，结果位于：' -ForegroundColor Green
Write-Host (Join-Path $programDir 'outputs\统一时间显示')
