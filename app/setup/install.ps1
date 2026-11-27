# 竞品筛选系统 · 安装运行环境
# 在系统文件夹里放一个独立的 Python（python\ 子文件夹），不需要管理员权限，不改动电脑上的其他设置。
# 装好后整个「竞品筛选系统」文件夹拷到别的电脑也能直接用，不用再装。
param([string]$Root = (Split-Path -Parent (Split-Path -Parent $PSScriptRoot)))

$ErrorActionPreference = 'Continue'   # 外部程序(pip)往 stderr 输出警告时不当作致命错误；需要严格的命令单独加 -ErrorAction Stop
$ProgressPreference = 'SilentlyContinue'   # 关掉进度条，下载快很多
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12

$PyVer = '3.12.8'
$Zip = "python-$PyVer-embed-amd64.zip"
$PyUrls = @(
    "https://mirrors.huaweicloud.com/python/$PyVer/$Zip",
    "https://registry.npmmirror.com/-/binary/python/$PyVer/$Zip",
    "https://www.python.org/ftp/python/$PyVer/$Zip"
)
$PipUrls = @('https://bootstrap.pypa.io/get-pip.py', 'https://bootstrap.pypa.io/pip/get-pip.py')   # 国内镜像的 get-pip.py 版本旧，不支持 Python 3.12
$Indexes = @('https://mirrors.aliyun.com/pypi/simple/', 'https://pypi.tuna.tsinghua.edu.cn/simple/', 'https://pypi.org/simple/')
# 与开发时测试通过的版本一致
$Pkgs = @('openpyxl==3.1.5', 'pillow==11.0.0', 'requests==2.32.3', 'flask==3.1.0')
$Check = 'import openpyxl, PIL, requests, flask'   # 不要在里面写双引号：PowerShell 5.1 传给外部程序时会把它吃掉

$PyDir = Join-Path $Root 'python'
$PyExe = Join-Path $PyDir 'python.exe'
$Tmp = Join-Path $env:TEMP 'jingpin_setup'

function Say($msg, $color = 'White') { Write-Host $msg -ForegroundColor $color }

function Get-File($urls, $out) {
    foreach ($u in $urls) {
        for ($i = 1; $i -le 2; $i++) {
            try {
                Say "  下载：$u"
                Invoke-WebRequest -Uri $u -OutFile $out -UseBasicParsing -TimeoutSec 120 -ErrorAction Stop
                if ((Get-Item $out).Length -gt 1000) { return }
            } catch { Say "  失败（第 $i 次）：$($_.Exception.Message)" 'DarkYellow'; Start-Sleep 2 }
        }
    }
    throw "所有下载地址都失败了，请检查网络后重新运行。"
}

function Test-Env {
    if (-not (Test-Path $PyExe)) { return $false }
    & $PyExe -c $Check *> $null
    return ($LASTEXITCODE -eq 0)
}

Say '============================================================' 'Cyan'
Say ' 竞品筛选系统 · 安装运行环境' 'Cyan'
Say " 安装位置：$PyDir" 'Cyan'
Say '============================================================' 'Cyan'

if ($env:PROCESSOR_ARCHITECTURE -eq 'x86' -and -not $env:PROCESSOR_ARCHITEW6432) {
    throw '这台电脑是 32 位 Windows，不支持。需要 64 位 Windows 10/11。'
}

if (Test-Env) { Say "`n运行环境已经装好了，不需要重复安装。直接双击「启动.bat」即可。" 'Green'; exit 0 }

New-Item -ItemType Directory -Force -Path $Tmp | Out-Null

# 1. Python 本体
if (-not (Test-Path $PyExe)) {
    Say "`n[1/3] 下载 Python $PyVer（约 11MB）..." 'Yellow'
    $zp = Join-Path $Tmp $Zip
    Get-File $PyUrls $zp
    New-Item -ItemType Directory -Force -Path $PyDir | Out-Null
    Expand-Archive -Path $zp -DestinationPath $PyDir -Force -ErrorAction Stop
    # 嵌入版默认不加载第三方库，打开 import site
    $pth = Get-ChildItem $PyDir -Filter 'python*._pth' -ErrorAction Stop | Select-Object -First 1
    (Get-Content $pth.FullName) -replace '^#\s*import site', 'import site' | Set-Content $pth.FullName -Encoding ASCII
    Say '  Python 已解压。' 'Green'
} else { Say "`n[1/3] Python 已存在，跳过。" 'Green' }

# 2. pip
& $PyExe -m pip --version *> $null
if ($LASTEXITCODE -ne 0) {
    Say "`n[2/3] 安装 pip ..." 'Yellow'
    $gp = Join-Path $Tmp 'get-pip.py'
    Get-File $PipUrls $gp
    $ok = $false
    foreach ($ix in $Indexes) {
        & $PyExe $gp --no-warn-script-location -i $ix
        if ($LASTEXITCODE -eq 0) { $ok = $true; break }
        Say "  用 $ix 安装失败，换下一个源..." 'DarkYellow'
    }
    if (-not $ok) { throw 'pip 安装失败，请检查网络后重新运行。' }
} else { Say "`n[2/3] pip 已存在，跳过。" 'Green' }

# 3. 依赖库
Say "`n[3/3] 安装依赖库：$($Pkgs -join '  ') ..." 'Yellow'
$ok = $false
foreach ($ix in $Indexes) {
    Say "  使用源：$ix"
    & $PyExe -m pip install --no-warn-script-location --disable-pip-version-check -i $ix @Pkgs
    if ($LASTEXITCODE -eq 0) { $ok = $true; break }
    Say '  失败，换下一个源...' 'DarkYellow'
}
if (-not $ok) { throw '依赖库安装失败，请检查网络后重新运行。' }

if (-not (Test-Env)) { throw '安装完成但检查没通过，请把这个窗口的内容截图发给维护人。' }
Remove-Item $Tmp -Recurse -Force -ErrorAction SilentlyContinue
Say "`n============================================================" 'Green'
Say ' 安装完成！现在双击「启动.bat」就能打开系统。' 'Green'
Say '============================================================' 'Green'
