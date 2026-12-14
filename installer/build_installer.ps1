# 发布源码构建的桌面版、命令行版和安装包。
param([string]$Python = 'python')
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
$dist = Join-Path $root 'dist'
$installerDist = Join-Path $root '安装包'
$stage = Join-Path $root ('.build\release-' + [guid]::NewGuid().ToString('N'))
$csc = Join-Path $env:WINDIR 'Microsoft.NET\Framework64\v4.0.30319\csc.exe'
$icon = Join-Path $root 'assets\app.ico'
$name = 'Excel合并助手'
$cli = "$name-命令行"
$installer = "$name-安装程序.exe"
$payload = Join-Path $stage 'payload.zip'
$stub = Join-Path $stage 'uninstall.exe'
$shared = Join-Path $PSScriptRoot 'InstalledFiles.cs'
if (-not (Test-Path -LiteralPath $csc)) { throw "找不到 C# 编译器：$csc" }

Push-Location -LiteralPath $root
try {
    $version = & $Python -c 'from excel_merger import __version__; print(__version__)'
    if ($LASTEXITCODE -ne 0 -or $version -notmatch '^\d+\.\d+\.\d+$') { throw '读取发布版本失败' }
    $versionSource = Get-Content -Raw -Encoding UTF8 -LiteralPath (Join-Path $PSScriptRoot 'Setup.cs')
    if (-not $versionSource.Contains('Version = "' + $version + '"')) { throw '安装器与应用版本不一致' }
    $null = New-Item -ItemType Directory -Path $stage,$installerDist,$dist -Force
    $binary = Join-Path $stage 'binary'
    $common = @('--noconfirm', '--onedir', '--distpath', $binary, '--specpath', $stage,
                '--icon', $icon, '--exclude-module', 'numpy', '--exclude-module', 'lxml',
                '--exclude-module', 'PIL', '--exclude-module', 'pandas', '--exclude-module', 'matplotlib')
    Write-Host '[1/4] 构建桌面版和命令行版…'
    & $Python -m PyInstaller @common --workpath (Join-Path $stage 'gui-work') --windowed --name $name --add-data "$icon;assets" (Join-Path $root 'main.pyw')
    if ($LASTEXITCODE -ne 0) { throw '桌面版打包失败' }
    & $Python -m PyInstaller @common --workpath (Join-Path $stage 'cli-work') --console --name $cli (Join-Path $root 'main_cli.py')
    if ($LASTEXITCODE -ne 0) { throw '命令行版打包失败' }

    $appDir = Join-Path $binary $name
    $cliDir = Join-Path $binary $cli
    $publicFiles = @(
        'templates\课时费表单模板.json', 'templates\示例数据模板.json', 'templates\示例-订单汇总.json',
        'samples\示例数据\01_华东分公司_2024Q1销售订单.xlsx',
        'samples\示例数据\02_华北分公司_2024Q1销售订单.xlsx',
        'samples\示例数据\03_华南分公司_2024Q1销售订单.xlsx',
        'samples\示例数据\04_西南分公司_2024Q1销售订单.xlsx',
        'samples\示例数据\说明.txt',
        'samples\表单示例\01_培训一科_1条.xlsx',
        'samples\表单示例\02_培训二科_3条.xlsx',
        'samples\表单示例\03_培训三科_2条.xlsx'
    )
    foreach ($file in $publicFiles) {
        $destination = Join-Path $appDir $file
        $null = New-Item -ItemType Directory -Force -Path (Split-Path -Parent $destination)
        Copy-Item -LiteralPath (Join-Path $root $file) -Destination $destination
    }
    Copy-Item -LiteralPath (Join-Path $root 'assets\使用说明.txt') -Destination $appDir
    Copy-Item -LiteralPath (Join-Path $root 'assets\使用说明.txt') -Destination $cliDir
    $license = Join-Path $root 'LICENSE'
    if (Test-Path -LiteralPath $license -PathType Leaf) {
        Copy-Item -LiteralPath $license -Destination $appDir
        Copy-Item -LiteralPath $license -Destination $cliDir
    }

    Write-Host '[2/4] 生成发行压缩包…'
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $portableZip = Join-Path $stage "$name-v$version.zip"
    $cliZip = Join-Path $stage "$cli-v$version.zip"
    [IO.Compression.ZipFile]::CreateFromDirectory($appDir, $payload, [IO.Compression.CompressionLevel]::Optimal, $false)
    [IO.Compression.ZipFile]::CreateFromDirectory($appDir, $portableZip, [IO.Compression.CompressionLevel]::Optimal, $true)
    [IO.Compression.ZipFile]::CreateFromDirectory($cliDir, $cliZip, [IO.Compression.CompressionLevel]::Optimal, $true)

    Write-Host '[3/4] 编译安装及卸载程序…'
    & $csc /nologo /codepage:65001 /target:winexe /optimize+ /out:$stub /win32icon:$icon /r:System.Windows.Forms.dll (Join-Path $PSScriptRoot 'Uninstaller.cs') $shared
    if ($LASTEXITCODE -ne 0) { throw '卸载程序编译失败' }
    $out = Join-Path $stage $installer
    $resources = @("/resource:$payload,payload.zip", "/resource:$stub,uninstall.exe")
    $references = @('/r:System.Windows.Forms.dll', '/r:System.Drawing.dll', '/r:System.IO.Compression.dll', '/r:System.IO.Compression.FileSystem.dll')
    & $csc /nologo /codepage:65001 /target:winexe /optimize+ /out:$out /win32icon:$icon @resources @references (Join-Path $PSScriptRoot 'Setup.cs') $shared
    if ($LASTEXITCODE -ne 0) { throw '安装程序编译失败' }

    Write-Host '[4/4] 发布…'
    Copy-Item -LiteralPath $out -Destination $installerDist -Force
    foreach ($file in @($portableZip, $cliZip)) {
        Copy-Item -LiteralPath $file -Destination $dist -Force
    }
    Write-Host "完成，版本 $version。安装包：$installerDist。免安装版和命令行版：$dist"
}
finally {
    Pop-Location
    $expected = [IO.Path]::GetFullPath((Join-Path $root '.build')) + [IO.Path]::DirectorySeparatorChar
    $resolved = [IO.Path]::GetFullPath($stage)
    if ($resolved.StartsWith($expected, [StringComparison]::OrdinalIgnoreCase) -and (Test-Path -LiteralPath $resolved)) {
        Remove-Item -LiteralPath $resolved -Recurse -Force
    }
}
