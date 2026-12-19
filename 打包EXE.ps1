# 轻阅 · PPT 阅读器 —— 打包成单文件 EXE
# 用法：右键此文件 -> 使用 PowerShell 运行
#       或：powershell -ExecutionPolicy Bypass -File 打包EXE.ps1

$ErrorActionPreference = 'Stop'
Set-Location -LiteralPath $PSScriptRoot

function Find-Python {
    foreach ($c in @('python', 'py')) {
        $p = Get-Command $c -ErrorAction SilentlyContinue
        if ($p) { return $p.Source }
    }
    $guess = Join-Path $env:LOCALAPPDATA 'Programs\Python\Python314\python.exe'
    if (Test-Path $guess) { return $guess }
    throw '没有找到 Python，请先安装 Python 3.9 以上版本。'
}

$py = Find-Python
Write-Host "使用 Python：$py"

# 没装 PyInstaller 才装
& $py -c "import PyInstaller" 2>$null
if ($LASTEXITCODE -ne 0) {
    Write-Host '正在安装 PyInstaller…'
    & $py -m pip install pyinstaller
}

Write-Host '开始打包（第一次会慢一点）…'
& $py -m PyInstaller --noconfirm --clean --onefile --windowed `
    --name '轻阅' `
    --distpath 'dist' --workpath 'build' --specpath 'build' `
    'pptreader.py'

if ($LASTEXITCODE -ne 0) { throw '打包失败，请看上面的报错信息。' }

$exe = Join-Path $PSScriptRoot 'dist\轻阅.exe'
if (Test-Path $exe) {
    $mb = [math]::Round((Get-Item $exe).Length / 1MB, 2)
    Write-Host ''
    Write-Host "完成：$exe（$mb MB）" -ForegroundColor Green
    Write-Host '这个 exe 是单文件，可以直接拷到别的电脑上用，不需要装 Python。'
} else {
    throw '没有找到生成的 exe。'
}
