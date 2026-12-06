param(
    [ValidateSet('Cross', 'Core', 'Model', 'UI', 'Release', 'Payment', 'Department', 'DepartmentUi', 'Required', 'RequiredUi', 'Correction', 'CorrectionUi', 'Reference', 'ReferenceUi', 'Integration', 'Styles', 'OcrProbe')]
    [string]$Suite = 'Cross',
    [string]$ComponentRoot = ''
)
$ErrorActionPreference = 'Stop'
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
$names = @{ Cross = 'Cross404'; Core = 'Regression402'; Model = 'CrossReal404'; UI = 'Ui402'; Release = 'Probe402'; Payment = 'PaymentCheck'; Department = 'DepartmentSummary'; DepartmentUi = 'DepartmentUi' }
# [第四单]
$names['Required'] = 'RequiredFields'
$names['RequiredUi'] = 'RequiredFieldsUi'
# [第五单]
$names['Reference'] = 'ReferenceSearch'
$names['ReferenceUi'] = 'ReferenceSearchUi'
# [第六单]
$names['Correction'] = 'CorrectionExperience'
$names['CorrectionUi'] = 'CorrectionExperienceUi'
# 合入后的串联验收（第四/五/六单同页共存）
$names['Integration'] = 'Integration456'
$names['Styles'] = 'StylePreferences'
$names['OcrProbe'] = 'OcrProbe'
$name = $names[$Suite]
$stamp = Get-Date -Format 'yyyyMMdd-HHmmss-fff'
$relativeRun = 'qa\' + $Suite.ToLowerInvariant() + '-' + $stamp
$run = New-RepositoryDirectory $relativeRun
$harness = New-RepositoryDirectory ($relativeRun + '\harness')
if ($Suite -in @('UI', 'Department', 'DepartmentUi')) {
    $demo = New-RepositoryDirectory ($relativeRun + '\examples')
    Copy-Item -LiteralPath (Join-Path (Get-RepositoryPath 'examples\部门汇总') '付款表.xlsx') -Destination $demo
}
if ($Suite -eq 'UI' -or $Suite -in @('Correction', 'CorrectionUi')) { # [第六单] 经验套件复用付款核对样例
    $demo = New-RepositoryDirectory ($relativeRun + '\examples')
    Copy-Item -LiteralPath (Join-Path (Get-RepositoryPath 'examples\payment-check') '批准单.docx') -Destination $demo
    Copy-Item -LiteralPath (Join-Path (Get-RepositoryPath 'examples\payment-check') '付款明细.xlsx') -Destination $demo
}
if ($Suite -in @('Required', 'RequiredUi')) { # [第四单] 必填项检查样例
    $demo = New-RepositoryDirectory ($relativeRun + '\examples')
    Copy-Item -LiteralPath (Join-Path (Get-RepositoryPath 'examples\required-fields') '采购申请.docx') -Destination $demo
}
if ($Suite -in @('Reference', 'ReferenceUi', 'Integration')) { # [第五单] 学习库检索样例
    $demo = New-RepositoryDirectory ($relativeRun + '\examples')
    Copy-Item -LiteralPath (Join-Path (Get-RepositoryPath 'examples\reference-search') '采购支付规定.txt') -Destination $demo
    Copy-Item -LiteralPath (Join-Path (Get-RepositoryPath 'examples\reference-search') '发票抬头说明.txt') -Destination $demo
}
$previous = Set-RepositoryEnvironment ('test-' + $Suite.ToLowerInvariant())
try {
    Copy-Item -LiteralPath (Join-Path $app 'OfficeAssistant.Core.dll') -Destination $harness
    $framework = Get-FrameworkDirectory
    $references = @('/r:System.Core.dll', '/r:System.Drawing.dll', '/r:System.Xml.Linq.dll', '/r:System.IO.Compression.dll', '/r:System.IO.Compression.FileSystem.dll', ('/r:' + (Join-Path $harness 'OfficeAssistant.Core.dll')))
    if ($Suite -in @('UI', 'DepartmentUi', 'RequiredUi', 'CorrectionUi', 'ReferenceUi', 'Integration')) { # [第四单][第五单][第六单] 界面套件需要 WPF 引用
        Copy-Item -LiteralPath (Join-Path $app 'OfficeAssistant4.exe') -Destination $harness
        $references += @('/r:System.Xaml.dll', ('/r:' + (Join-Path $harness 'OfficeAssistant4.exe')), ('/r:' + (Join-Path $framework 'WPF\WindowsBase.dll')), ('/r:' + (Join-Path $framework 'WPF\PresentationCore.dll')), ('/r:' + (Join-Path $framework 'WPF\PresentationFramework.dll')))
    }
    $executable = Join-Path $harness ($name + '.exe')
    & (Join-Path $framework 'csc.exe') /nologo /target:exe /platform:x64 ('/out:' + $executable) @references (Join-Path $script:RepositoryRoot ('tests\' + $name + '.cs'))
    if ($LASTEXITCODE -ne 0) { throw '测试程序编译失败。' }
    $arguments = @(('"' + $run + '"'), ('"' + $ComponentRoot + '"'))
    if ($Suite -in @('Department', 'DepartmentUi', 'Required', 'RequiredUi', 'Correction', 'CorrectionUi', 'Reference', 'ReferenceUi', 'Integration')) { # [第四单][第五单][第六单] 这些套件需要 examples 目录参数
        $arguments += ('"' + (Join-Path $run 'examples') + '"')
    }
    $info = New-Object System.Diagnostics.ProcessStartInfo
    $info.FileName = $executable
    $info.Arguments = ($arguments -join ' ')
    $info.WorkingDirectory = $run
    $info.UseShellExecute = $false
    $info.CreateNoWindow = $true
    $info.RedirectStandardOutput = $true
    $info.RedirectStandardError = $true
    $info.StandardOutputEncoding = New-Object System.Text.UTF8Encoding($false)
    $info.StandardErrorEncoding = New-Object System.Text.UTF8Encoding($false)
    $process = [System.Diagnostics.Process]::Start($info)
    $standardOutput = $process.StandardOutput.ReadToEnd()
    $standardError = $process.StandardError.ReadToEnd()
    $process.WaitForExit()
    [IO.File]::WriteAllText((Join-Path $run 'stdout.txt'), $standardOutput, (New-Object System.Text.UTF8Encoding($true)))
    [IO.File]::WriteAllText((Join-Path $run 'stderr.txt'), $standardError, (New-Object System.Text.UTF8Encoding($true)))
    Write-Output $standardOutput
    if ($process.ExitCode -ne 0) {
        if ($standardError.Length -gt 0) { Write-Output $standardError }
        throw ($Suite + ' 测试失败，记录位于 ' + $run)
    }
    Write-Output ('PASS ' + $Suite + ': ' + $run)
} finally {
    Restore-RepositoryEnvironment $previous
}
