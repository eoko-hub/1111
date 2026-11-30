param(
    [ValidateSet('Cross', 'Core', 'Model', 'UI', 'Release')]
    [string]$Suite = 'Cross',
    [string]$ComponentRoot = ''
)
$ErrorActionPreference = 'Stop'
# Some hosts define both HTTP_PROXY and http_proxy; Start-Process then fails with
# duplicate environment keys. Tests are local, so keep only one spelling.
$env:http_proxy = $null; $env:https_proxy = $null; $env:all_proxy = $null
. (Join-Path $PSScriptRoot 'common.ps1')
$app = Get-RepositoryPath 'stage\OfficeAssistant4_交付包'
if (-not (Test-Path -LiteralPath (Join-Path $app 'OfficeAssistant.Core.dll'))) {
    throw '请先在源码根目录运行 .\build.ps1。'
}
if ($ComponentRoot -eq '') { $ComponentRoot = $app }
$ComponentRoot = [IO.Path]::GetFullPath($ComponentRoot).TrimEnd('\')
$required = switch ($Suite) {
    'Core' { @('office\program\soffice.exe') }
    'Model' { @('inference\llama-cli.exe', 'models\assistant-qwen3-4b-q4_k_m.gguf') }
    'Release' { @('office\program\soffice.exe', 'python\python.exe') }
    default { @() }
}
foreach ($relative in $required) {
    if (-not (Test-Path -LiteralPath (Join-Path $ComponentRoot ('runtime\' + $relative)))) {
        throw ('缺少测试组件 ' + $relative + '；请用 -ComponentRoot 指定包含完整 runtime 的交付包目录。')
    }
}
$names = @{ Cross = 'Cross404'; Core = 'Regression402'; Model = 'CrossReal404'; UI = 'Ui402'; Release = 'Probe402' }
$name = $names[$Suite]
$stamp = Get-Date -Format 'yyyyMMdd-HHmmss-fff'
$relativeRun = 'qa\' + $Suite.ToLowerInvariant() + '-' + $stamp
$run = New-RepositoryDirectory $relativeRun
$harness = New-RepositoryDirectory ($relativeRun + '\harness')
$previous = Set-RepositoryEnvironment ('test-' + $Suite.ToLowerInvariant())
try {
    Copy-Item -LiteralPath (Join-Path $app 'OfficeAssistant.Core.dll') -Destination $harness
    $framework = Get-FrameworkDirectory
    $references = @('/r:System.Core.dll', '/r:System.Drawing.dll', '/r:System.Xml.Linq.dll', '/r:System.IO.Compression.dll', '/r:System.IO.Compression.FileSystem.dll', ('/r:' + (Join-Path $harness 'OfficeAssistant.Core.dll')))
    if ($Suite -eq 'UI') {
        Copy-Item -LiteralPath (Join-Path $app 'OfficeAssistant4.exe') -Destination $harness
        $references += @('/r:System.Xaml.dll', ('/r:' + (Join-Path $harness 'OfficeAssistant4.exe')), ('/r:' + (Join-Path $framework 'WPF\WindowsBase.dll')), ('/r:' + (Join-Path $framework 'WPF\PresentationCore.dll')), ('/r:' + (Join-Path $framework 'WPF\PresentationFramework.dll')))
    }
    $executable = Join-Path $harness ($name + '.exe')
    & (Join-Path $framework 'csc.exe') /nologo /target:exe /platform:x64 ('/out:' + $executable) @references (Join-Path $script:RepositoryRoot ('tests\' + $name + '.cs'))
    if ($LASTEXITCODE -ne 0) { throw '测试程序编译失败。' }
    $arguments = @(('"' + $run + '"'), ('"' + $ComponentRoot + '"'))
    $process = Start-Process -FilePath $executable -ArgumentList $arguments -WorkingDirectory $run -WindowStyle Hidden -PassThru -RedirectStandardOutput (Join-Path $run 'stdout.txt') -RedirectStandardError (Join-Path $run 'stderr.txt')
    $process.WaitForExit()
    Get-Content -LiteralPath (Join-Path $run 'stdout.txt') -Encoding UTF8
    # Some PowerShell hosts return a null ExitCode for child processes; use the
    # result marker written by the test itself as a reliable fallback.
    $markerName = switch ($Suite) { 'Cross' { 'cross-result.txt' } 'Core' { 'core-result.txt' } 'Model' { 'cross-real-result.txt' } 'UI' { 'ui-result.txt' } default { 'probe-result.txt' } }
    $passed = Test-Path -LiteralPath (Join-Path $run $markerName)
    if ($null -ne $process.ExitCode) { $passed = $passed -and $process.ExitCode -eq 0 }
    if (-not $passed) {
        Get-Content -LiteralPath (Join-Path $run 'stderr.txt') -Encoding UTF8
        throw ($Suite + ' 测试失败，记录位于 ' + $run)
    }
    Write-Output ('PASS ' + $Suite + ': ' + $run)
} finally {
    Restore-RepositoryEnvironment $previous
}
