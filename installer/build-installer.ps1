param(
    [string]$Configuration = 'Release'
)

$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
$bin = Join-Path $root 'bin'
$dist = Join-Path $root 'dist'
$csc = 'C:\Windows\Microsoft.NET\Framework64\v4.0.30319\csc.exe'

foreach ($arch in @('x86', 'x64')) {
    $exe = Join-Path $bin ($arch + '\NovaOffice.exe')
    if (-not (Test-Path $exe)) { throw "缺少 $arch 程序，请先运行 build.ps1。$exe" }
}

$templates = Join-Path $bin 'Templates'
if (-not (Test-Path $templates)) { throw "缺少模板目录：$templates" }

$stageRoot = Join-Path $env:TEMP ('nova-installer-' + [guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Force $stageRoot | Out-Null
$x86Zip = Join-Path $stageRoot 'payload-x86.zip'
$x64Zip = Join-Path $stageRoot 'payload-x64.zip'

function New-Payload([string]$arch, [string]$zipPath) {
    $stage = Join-Path $stageRoot ($arch + '-files')
    New-Item -ItemType Directory -Force $stage | Out-Null
    Copy-Item (Join-Path $bin ($arch + '\NovaOffice.exe')) (Join-Path $stage 'NovaOffice.exe')
    Copy-Item $templates (Join-Path $stage 'Templates') -Recurse
    Copy-Item (Join-Path $root 'LICENSE') $stage
    Copy-Item (Join-Path $root 'NOTICE.md') $stage
    Copy-Item (Join-Path $root 'README.md') $stage
    Copy-Item (Join-Path $root 'lang') (Join-Path $stage 'lang') -Recurse
    Copy-Item -LiteralPath (Join-Path $dist '启动说明.txt') $stage
    if (Test-Path $zipPath) { Remove-Item -LiteralPath $zipPath -Force }
    [System.IO.Compression.ZipFile]::CreateFromDirectory($stage, $zipPath, [System.IO.Compression.CompressionLevel]::Optimal, $false)
}
Add-Type -AssemblyName System.IO.Compression.FileSystem
New-Payload 'x86' $x86Zip
New-Payload 'x64' $x64Zip

$setup = Join-Path $bin 'NovaOfficeSetup.exe'
if (Test-Path $setup) { Remove-Item -LiteralPath $setup -Force }

$cscArgs = @(
    '/nologo',
    '/target:winexe',
    '/platform:x86',
    '/optimize+',
    '/langversion:5',
    ('/win32icon:' + (Join-Path $root 'src\NovaOffice\app.ico')),
    ('/win32manifest:' + (Join-Path $root 'installer\app.manifest')),
    ('/out:' + $setup),
    '/r:System.dll',
    '/r:System.Core.dll',
    '/r:System.Drawing.dll',
    '/r:System.Windows.Forms.dll',
    '/r:System.IO.Compression.dll',
    '/r:System.IO.Compression.FileSystem.dll',
    ('/resource:' + $x86Zip + ',NovaOffice.Payload.x86.zip'),
    ('/resource:' + $x64Zip + ',NovaOffice.Payload.x64.zip'),
    (Join-Path $root 'installer\Installer.cs'),
    (Join-Path $root 'installer\Program.cs'),
    (Join-Path $root 'installer\SetupForm.cs'),
    (Join-Path $root 'installer\SetupLang.cs')
)
& $csc @cscArgs
if ($LASTEXITCODE -ne 0) { throw "安装器编译失败（ExitCode=$LASTEXITCODE）" }
if (-not (Test-Path $setup)) { throw "未生成安装器：$setup" }

New-Item -ItemType Directory -Force $dist | Out-Null
$setupOut = Join-Path $dist 'NOVA_OFFICE_Setup.exe'
Copy-Item $setup $setupOut -Force
Remove-Item $stageRoot -Recurse -Force

$size = (Get-Item $setupOut).Length
Write-Output ''
Write-Output "安装器已生成：$setupOut ($([math]::Round($size / 1MB, 2)) MB)"
Write-Output 'x86 与 x64 程序包均已内嵌；安装器本身为 x86，可在 32/64 位 Windows 运行。'
