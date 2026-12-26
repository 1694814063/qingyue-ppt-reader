# 轻阅 · PPT 阅读器 —— 一次打出全部发布形态
# 用法（右键此文件 -> 使用 PowerShell 运行）：
#   .\打包EXE.ps1                出「安装程序 + 便携版」
#   .\打包EXE.ps1 -Single        再加上单文件 exe
#   .\打包EXE.ps1 -NoInstaller   只出便携版（没装 Inno Setup 时用）
#
# 产物都在 dist\ 下：
#   qingyue-v3.6.0-setup.exe    装到 %LOCALAPPDATA%\Programs\轻阅，免管理员
#   qingyue-v3.6.0-portable.zip 解压即用，不写注册表
#   qingyue-single.exe          可选，塞 U 盘按一下就能跑
#
# 发版时版本号要改三处：这里、pptreader\__init__.py、安装程序.iss 里的 #define

param(
    [switch]$Single,
    [switch]$NoInstaller
)

$ErrorActionPreference = 'Stop'
Set-Location -LiteralPath $PSScriptRoot

$Version = '3.6.0'
$Name = '轻阅'

function Find-Python {
    # 先用手上已知的安装路径：商店版 python 别名（WindowsApps）没有 Source，会让后面 $py 为空
    $guess = Join-Path $env:LOCALAPPDATA 'Programs\Python\Python314\python.exe'
    if (Test-Path $guess) { return $guess }
    foreach ($c in @('python3', 'python', 'py')) {
        $p = Get-Command $c -ErrorAction SilentlyContinue
        if ($p -and $p.Source -and (Test-Path $p.Source)) { return $p.Source }
    }
    throw '没有找到 Python，请先安装 Python 3.9 以上版本。'
}

function Find-ISCC {
    $cands = @(
        (Join-Path $env:LOCALAPPDATA 'Programs\Inno Setup 6\ISCC.exe'),
        (Join-Path ${env:ProgramFiles(x86)} 'Inno Setup 6\ISCC.exe'),
        (Join-Path $env:ProgramFiles 'Inno Setup 6\ISCC.exe')
    )
    foreach ($c in $cands) { if ($c -and (Test-Path $c)) { return $c } }
    return $null
}

$py = Find-Python
Write-Host "使用 Python：$py"

& $py -c "import PyInstaller" 2>$null
if ($LASTEXITCODE -ne 0) {
    Write-Host '正在安装 PyInstaller…'
    & $py -m pip install pyinstaller
}

# 1) onedir —— 安装包与便携版共用这一份
Write-Host ''
Write-Host '[1/4] 打包 onedir 文件夹…'
& $py -m PyInstaller --noconfirm --clean --windowed --name $Name `
    --distpath dist --workpath build --specpath build `
    --hidden-import pptreader --collect-submodules pptreader `
    pptreader.py
if ($LASTEXITCODE -ne 0) { throw 'onedir 打包失败。' }

$appDir = Join-Path $PSScriptRoot "dist\$Name"
foreach ($f in @('THIRD-PARTY-NOTICES.txt', 'README.md', '使用说明.txt')) {
    if (Test-Path $f) { Copy-Item $f $appDir -Force }
}

# 2) 安装程序
$setup = Join-Path $PSScriptRoot "dist\qingyue-v$Version-setup.exe"
if ($NoInstaller) {
    Write-Host '[2/4] 跳过安装程序（-NoInstaller）'
} else {
    $iscc = Find-ISCC
    if (-not $iscc) {
        Write-Host '[2/4] 没找到 Inno Setup 6，跳过安装程序（只出便携版）' -ForegroundColor Yellow
        Write-Host '      装一下 Inno Setup 6 就能出安装包：https://jrsoftware.org/isdl.php'
    } else {
        Write-Host '[2/4] 编译安装程序…'
        & $iscc '安装程序.iss'
        if ($LASTEXITCODE -ne 0) { throw '安装程序编译失败。' }
    }
}

# 3) 便携版 zip
Write-Host '[3/4] 打便携版 zip…'
$zip = Join-Path $PSScriptRoot "dist\qingyue-v$Version-portable.zip"
if (Test-Path $zip) { Remove-Item $zip -Force }
Compress-Archive -Path $appDir -DestinationPath $zip -CompressionLevel Optimal

# 4) 可选单文件
if ($Single) {
    Write-Host '[4/4] 打包单文件 exe…'
    & $py -m PyInstaller --noconfirm --clean --onefile --windowed --name "${Name}单文件" `
        --distpath dist --workpath build\onefile --specpath build\onefile `
        --hidden-import pptreader --collect-submodules pptreader `
        pptreader.py
    if ($LASTEXITCODE -ne 0) { throw '单文件打包失败。' }
} else {
    Write-Host '[4/4] 跳过单文件（需要就加 -Single）'
}

Write-Host ''
Write-Host '完成，产物在 dist\' -ForegroundColor Green
Get-ChildItem (Join-Path $PSScriptRoot 'dist') |
    Where-Object { -not $_.PSIsContainer } |
    ForEach-Object { '  {0}  {1:N1} MB' -f $_.Name, ($_.Length / 1MB) }
