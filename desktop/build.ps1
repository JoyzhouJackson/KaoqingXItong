[CmdletBinding()]
param(
    [string]$PythonPath = 'python',
    [string]$ZipPath = ''
)

$ErrorActionPreference = 'Stop'
$appName = '考勤审核助手'
$webRoot = Split-Path -Parent $PSScriptRoot
$appRoot = Split-Path -Parent $webRoot
$enginePath = Join-Path $webRoot 'engine'
$launcher = Join-Path $PSScriptRoot 'launcher.py'
if ($env:OS -ne 'Windows_NT') { throw 'Windows 便携版需要在 Windows 上构建。' }
if (-not (Test-Path -LiteralPath $launcher -PathType Leaf)) { throw "找不到启动程序：$launcher" }

$python = (Get-Command -Name $PythonPath -CommandType Application -ErrorAction Stop).Source
& $python -c 'import platform, PyInstaller, openpyxl; print(platform.machine(), PyInstaller.__version__, openpyxl.__version__)'
if ($LASTEXITCODE -ne 0) { throw '指定的 Python 缺少 PyInstaller 或 openpyxl，请传入已准备的构建环境。' }

if (-not $ZipPath) { $ZipPath = Join-Path $appRoot "$appName-Windows.zip" }
$destination = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($ZipPath)
if ([IO.Path]::GetExtension($destination) -ne '.zip') { throw '发布文件应使用 .zip 扩展名。' }
$destinationFolder = [IO.Path]::GetDirectoryName($destination)
[void][IO.Directory]::CreateDirectory($destinationFolder)

$tempParent = [IO.Path]::GetFullPath([IO.Path]::GetTempPath()).TrimEnd('\', '/')
$buildId = [Guid]::NewGuid().ToString('N')
$scratch = Join-Path $tempParent "attendance-desktop-build-$buildId"
$stage = Join-Path $scratch 'site'
$distribution = Join-Path $scratch 'dist'
$temporaryZip = Join-Path $destinationFolder ".$buildId.attendance.partial"

try {
    [void][IO.Directory]::CreateDirectory($stage)
    $sourceIndex = Join-Path $webRoot 'index.html'
    $page = [IO.File]::ReadAllText($sourceIndex, [Text.Encoding]::UTF8)
    $page = $page.Replace('数据保存在当前浏览器', '数据保存在当前电脑')
    $page = $page.Replace('更换浏览器或清理浏览器数据之前请下载备份。', '换电脑或清理本机考勤数据前请下载备份。')
    $page = $page.Replace('浏览器清理后可用备份恢复。', '重新安装或更换电脑后可用备份恢复。')
    [IO.File]::WriteAllText((Join-Path $stage 'index.html'), $page, [Text.UTF8Encoding]::new($false))
    foreach ($name in @('app.js', 'styles.css')) {
        Copy-Item -LiteralPath (Join-Path $webRoot $name) -Destination $stage
    }
    Copy-Item -LiteralPath (Join-Path $PSScriptRoot 'client.js') -Destination $stage

    $buildArguments = @(
        '-m', 'PyInstaller', '--noconfirm', '--noupx', '--onedir', '--console',
        '--name', $appName, '--paths', $enginePath, '--add-data', "${stage}:site",
        '--distpath', $distribution, '--workpath', (Join-Path $scratch 'work'),
        '--specpath', $scratch, $launcher
    )
    & $python @buildArguments
    if ($LASTEXITCODE -ne 0) { throw "Windows 打包失败，退出码 $LASTEXITCODE。" }

    $appFolder = Join-Path $distribution $appName
    if (-not (Test-Path -LiteralPath (Join-Path $appFolder "$appName.exe") -PathType Leaf)) {
        throw '打包未生成可执行文件。'
    }
    Copy-Item -LiteralPath (Join-Path $PSScriptRoot '使用说明.txt') -Destination $appFolder
    $notices = Join-Path $appFolder '第三方许可'
    [void][IO.Directory]::CreateDirectory($notices)
    $packageNotices = Join-Path $webRoot 'runtime/pyodide-0.28.3'
    foreach ($name in @('openpyxl-LICENCE.rst', 'et_xmlfile-LICENCE.rst', 'et_xmlfile-LICENCE.python', 'et_xmlfile-AUTHORS.txt')) {
        Copy-Item -LiteralPath (Join-Path $packageNotices $name) -Destination $notices
    }
    $pythonLicense = & $python -c 'import sys; from pathlib import Path; print(Path(sys.base_prefix) / "LICENSE.txt")'
    if (Test-Path -LiteralPath $pythonLicense -PathType Leaf) {
        Copy-Item -LiteralPath $pythonLicense -Destination (Join-Path $notices 'CPython-LICENSE.txt')
    }
    $installerLicense = & $python -c 'from importlib.metadata import files; print(next((p.locate() for p in files("PyInstaller") or [] if p.name == "COPYING.txt"), ""))'
    if ($installerLicense -and (Test-Path -LiteralPath $installerLicense -PathType Leaf)) {
        Copy-Item -LiteralPath $installerLicense -Destination (Join-Path $notices 'PyInstaller-COPYING.txt')
    }
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    [IO.Compression.ZipFile]::CreateFromDirectory($appFolder, $temporaryZip, [IO.Compression.CompressionLevel]::Optimal, $true)
    Move-Item -LiteralPath $temporaryZip -Destination $destination -Force
    Get-Item -LiteralPath $destination
} finally {
    if (Test-Path -LiteralPath $temporaryZip -PathType Leaf) {
        Remove-Item -LiteralPath $temporaryZip -Force
    }
    if (Test-Path -LiteralPath $scratch -PathType Container) {
        $resolved = (Resolve-Path -LiteralPath $scratch).ProviderPath
        $actualParent = [IO.Path]::GetDirectoryName($resolved)
        if ($actualParent -ieq $tempParent -and [IO.Path]::GetFileName($resolved) -eq "attendance-desktop-build-$buildId") {
            Remove-Item -LiteralPath $resolved -Recurse -Force
        }
    }
}
