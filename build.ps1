param(
    [ValidateSet('Release', 'Debug')]
    [string]$Configuration = 'Release',
    [switch]$Register,
    [switch]$SkipInstaller
)

$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $MyInvocation.MyCommand.Path
$proj = Join-Path $root 'src\NovaOffice\NovaOffice.csproj'
$exe  = Join-Path $root 'bin\NovaOffice.exe'
$x86  = Join-Path $root 'bin\x86\NovaOffice.exe'
$x64  = Join-Path $root 'bin\x64\NovaOffice.exe'

function Find-MSBuild {
    $vswhere = Join-Path ${env:ProgramFiles(x86)} 'Microsoft Visual Studio\Installer\vswhere.exe'
    if (Test-Path $vswhere) {
        $path = & $vswhere -latest -products * -requires Microsoft.Component.MSBuild -find 'MSBuild\**\Bin\MSBuild.exe' 2>$null | Select-Object -First 1
        if ($path -and (Test-Path $path)) { return $path }
    }
    $candidates = @(
        'C:\Program Files\Microsoft Visual Studio\18\Professional\MSBuild\Current\Bin\MSBuild.exe',
        'C:\Program Files\Microsoft Visual Studio\2022\Professional\MSBuild\Current\Bin\MSBuild.exe',
        'C:\Program Files\Microsoft Visual Studio\2022\Community\MSBuild\Current\Bin\MSBuild.exe',
        'C:\Program Files\Microsoft Visual Studio\2022\Enterprise\MSBuild\Current\Bin\MSBuild.exe',
        'C:\Windows\Microsoft.NET\Framework64\v4.0.30319\MSBuild.exe'
    )
    foreach ($c in $candidates) { if (Test-Path $c) { return $c } }
    throw '未找到 MSBuild，请安装 Visual Studio 或 .NET Framework 4.8 开发工具包。'
}

$msbuild = Find-MSBuild
Write-Output "MSBuild : $msbuild"
Write-Output "Project : $proj"
Write-Output "Config  : $Configuration"

foreach ($platform in @('AnyCPU', 'x86', 'x64')) {
    Write-Output "=== Build $platform ==="
    & $msbuild $proj /p:Configuration=$Configuration /p:Platform=$platform /v:m /nologo
    if ($LASTEXITCODE -ne 0) { throw "编译失败：$platform（ExitCode=$LASTEXITCODE）" }
}

if (-not (Test-Path $exe)) { throw "未生成可执行文件：$exe" }
if (-not (Test-Path $x86)) { throw "未生成 x86 可执行文件：$x86" }
if (-not (Test-Path $x64)) { throw "未生成 x64 可执行文件：$x64" }

# 可独立运行的目录也补齐模板；安装器仍然使用根目录 bin\Templates。
foreach ($dir in @((Join-Path $root 'bin\x86'), (Join-Path $root 'bin\x64'))) {
    $templates = Join-Path $dir 'Templates'
    if (-not (Test-Path $templates)) { Copy-Item (Join-Path $root 'bin\Templates') $templates -Recurse -Force }
}

if ($Register) {
    & $exe --register-silent
    Write-Output '已刷新桌面右键“新建”菜单注册。'
}

if (-not $SkipInstaller) {
    & (Join-Path $root 'installer\build-installer.ps1') -Configuration $Configuration
}

$size = (Get-Item $exe).Length
Write-Output ''
Write-Output "AnyCPU：$exe  ($([math]::Round($size / 1KB, 1)) KB)"
Write-Output "x86   ：$x86  ($([math]::Round((Get-Item $x86).Length / 1KB, 1)) KB)"
Write-Output "x64   ：$x64  ($([math]::Round((Get-Item $x64).Length / 1KB, 1)) KB)"
Write-Output '直接双击 bin\NovaOffice.exe 运行；安装器位于 dist\NOVA_OFFICE_Setup.exe。'
