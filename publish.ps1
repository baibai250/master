<#
.SYNOPSIS
    按各工程 csproj 里的 <Version> 发布两个软件（单文件、框架依赖）。

.DESCRIPTION
    版本号只有一个来源：csproj 里的 <Version>。本脚本只负责「读版本 → 发布 → 输出到 dist\<软件名>-<版本>\」，
    不会修改任何文件，因此可以在任何时候安全地重复执行。

.EXAMPLE
    pwsh ./publish.ps1

    两个软件都发布。

.EXAMPLE
    pwsh ./publish.ps1 -App merge

    只发布文件合并工具。
#>
[CmdletBinding()]
param(
    [ValidateSet('all', 'merge', 'outlier')]
    [string]$App = 'all',

    [string]$Configuration = 'Release'
)

$ErrorActionPreference = 'Stop'
$root = $PSScriptRoot

$apps = @(
    [pscustomobject]@{ Key = 'merge'; Name = '文件合并工具'; Project = 'src/MergeTool/MergeTool.csproj' }
    [pscustomobject]@{ Key = 'outlier'; Name = '离群值处理工具'; Project = 'src/OutlierTool/OutlierTool.csproj' }
)

function Get-AppVersion {
    param([string]$ProjectPath)

    [xml]$xml = Get-Content -LiteralPath $ProjectPath
    $version = $xml.Project.PropertyGroup.Version | Where-Object { $_ } | Select-Object -First 1
    if (-not $version) {
        throw "在 $ProjectPath 里找不到 <Version>，请先在 csproj 里补上。"
    }
    return $version.ToString().Trim()
}

foreach ($item in $apps) {
    if ($App -ne 'all' -and $App -ne $item.Key) {
        continue
    }

    $project = Join-Path $root $item.Project
    $version = Get-AppVersion -ProjectPath $project
    $outDir = Join-Path $root ("dist\{0}-{1}" -f $item.Name, $version)

    Write-Host "==> $($item.Name) v$version" -ForegroundColor Cyan

    if (Test-Path -LiteralPath $outDir) {
        Remove-Item -LiteralPath $outDir -Recurse -Force
    }

    dotnet publish $project -c $Configuration -r win-x64 --self-contained false -o $outDir --nologo
    if ($LASTEXITCODE -ne 0) {
        throw "发布失败：$($item.Name)"
    }

    $exe = Join-Path $outDir "$($item.Name).exe"
    if (-not (Test-Path -LiteralPath $exe)) {
        throw "没有生成 $exe"
    }

    $file = Get-Item -LiteralPath $exe
    $size = [math]::Round($file.Length / 1MB, 1)
    Write-Host "    $exe" -ForegroundColor Green
    Write-Host "    $size MB · FileVersion $($file.VersionInfo.FileVersion)"
}

Write-Host "完成。产物在 dist\ 下。" -ForegroundColor Cyan
