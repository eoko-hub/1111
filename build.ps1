param()
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'tools\common.ps1')
$framework = Get-FrameworkDirectory
$compiler = Join-Path $framework 'csc.exe'
$app = New-RepositoryDirectory 'stage\OfficeAssistant4_交付包'
$tasks = New-RepositoryDirectory 'stage\OfficeAssistant4_交付包\runtime\tasks'
$previous = Set-RepositoryEnvironment 'build'
try {
    $common = @('/r:System.Core.dll', '/r:System.Drawing.dll', '/r:System.Xml.Linq.dll', '/r:System.IO.Compression.dll', '/r:System.IO.Compression.FileSystem.dll', '/r:System.Web.Extensions.dll')
    # [OCR] Windows 系统 OCR 需要 WinRT 元数据与异步互操作程序集
    $winmd = 'C:\Program Files (x86)\Windows Kits\10\UnionMetadata\10.0.19041.0\Windows.winmd'
    $winrtRefs = @()
    if (Test-Path -LiteralPath $winmd) {
        $winrtRefs += ('/r:' + $winmd)
        $winrtRefs += ('/r:' + (Join-Path $framework 'System.Runtime.dll'))
        $winrtRefs += ('/r:' + (Join-Path $framework 'System.Runtime.WindowsRuntime.dll'))
        $winrtRefs += ('/r:' + (Join-Path $framework 'System.Runtime.InteropServices.WindowsRuntime.dll'))
    }
    $core = @(Get-ChildItem -LiteralPath (Join-Path $PSScriptRoot 'src') -Filter '*.cs' -File | Where-Object { $_.Name -notlike 'Ui*' } | Sort-Object Name | ForEach-Object { $_.FullName })
    & $compiler /nologo /warn:4 /target:library /platform:x64 ('/out:' + (Join-Path $app 'OfficeAssistant.Core.dll')) @common @winrtRefs @core
    if ($LASTEXITCODE -ne 0) { throw '业务核心编译失败。' }
    $ui = @(Get-ChildItem -LiteralPath (Join-Path $PSScriptRoot 'src') -Filter 'Ui*.cs' -File | Sort-Object Name | ForEach-Object { $_.FullName })
    $references = @('/r:System.Xaml.dll', '/r:System.Windows.Forms.dll', ('/r:' + (Join-Path $framework 'WPF\WindowsBase.dll')), ('/r:' + (Join-Path $framework 'WPF\PresentationCore.dll')), ('/r:' + (Join-Path $framework 'WPF\PresentationFramework.dll')), ('/r:' + (Join-Path $app 'OfficeAssistant.Core.dll')))
    & $compiler /nologo /warn:4 /target:winexe /platform:x64 ('/out:' + (Join-Path $app 'OfficeAssistant4.exe')) ('/win32manifest:' + (Join-Path $PSScriptRoot 'src\app.manifest')) @common @references (Join-Path $PSScriptRoot 'src\AssemblyInfo.cs') @ui
    if ($LASTEXITCODE -ne 0) { throw '桌面界面编译失败。' }
    Get-ChildItem -LiteralPath (Join-Path $PSScriptRoot 'src\runtime') -Filter '*.py' -File | Copy-Item -Destination $tasks
    Write-Output ('PASS build 4.0.4: ' + $app)
    Write-Output '完整运行还需要单独提供 runtime 中的模型、推理引擎、办公组件和 Python。'
} finally {
    Restore-RepositoryEnvironment $previous
}
