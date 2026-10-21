$script:RepositoryRoot = [IO.Path]::GetFullPath((Split-Path -Parent $PSScriptRoot))

function Get-RepositoryPath([string]$Relative) {
    $target = [IO.Path]::GetFullPath((Join-Path $script:RepositoryRoot $Relative))
    $prefix = $script:RepositoryRoot.TrimEnd('\') + '\'
    if (-not $target.StartsWith($prefix, [StringComparison]::OrdinalIgnoreCase)) {
        throw '输出路径必须位于源码目录内。'
    }
    return $target
}

function New-RepositoryDirectory([string]$Relative) {
    $target = Get-RepositoryPath $Relative
    New-Item -ItemType Directory -Path $target -Force | Out-Null
    return $target
}

function Get-FrameworkDirectory {
    if ($env:OS -ne 'Windows_NT') { throw '当前桌面应用需要 Windows x64。' }
    $framework = Join-Path $env:WINDIR 'Microsoft.NET\Framework64\v4.0.30319'
    if (-not (Test-Path -LiteralPath (Join-Path $framework 'csc.exe'))) {
        throw '未找到 Windows 的 .NET Framework x64 编译器。请准备相应开发环境后重试。'
    }
    return $framework
}

function Set-RepositoryEnvironment([string]$Label) {
    $cache = New-RepositoryDirectory ('.cache\' + $Label)
    $values = @{
        TEMP = $cache
        TMP = $cache
        APPDATA = (New-RepositoryDirectory ('.cache\' + $Label + '\roaming'))
        LOCALAPPDATA = (New-RepositoryDirectory ('.cache\' + $Label + '\local'))
        PYTHONDONTWRITEBYTECODE = '1'
        PYTHONUTF8 = '1'
    }
    $previous = @{}
    foreach ($key in $values.Keys) {
        $previous[$key] = [Environment]::GetEnvironmentVariable($key, 'Process')
        [Environment]::SetEnvironmentVariable($key, $values[$key], 'Process')
    }
    return $previous
}

function Restore-RepositoryEnvironment([hashtable]$Previous) {
    foreach ($key in $Previous.Keys) {
        [Environment]::SetEnvironmentVariable($key, $Previous[$key], 'Process')
    }
}
