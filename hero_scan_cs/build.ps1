# 一键 NativeAOT 编译 hero_scan_cs.exe（输出到仓库根目录，编译后自动清理 bin / obj）
# 会自动在 PATH 中挑选带有 .NET 10 SDK 的 dotnet，系统里同时装了多个版本的 .NET 也能正确编译。
param(
    [switch]$NoAot
)

$ErrorActionPreference = "Stop"
$Root = Split-Path -Parent $MyInvocation.MyCommand.Path
$RepoRoot = Split-Path -Parent $Root
$Proj = Join-Path $Root "hero_scan_cs.csproj"
$RequiredMajor = 10

function Find-DotnetWithSdk([int]$major) {
    $candidates = @()
    if ($env:DOTNET_ROOT) { $candidates += (Join-Path $env:DOTNET_ROOT "dotnet.exe") }
    $candidates += (Get-Command dotnet -All -ErrorAction SilentlyContinue | ForEach-Object { $_.Source })
    foreach ($exe in ($candidates | Where-Object { $_ -and (Test-Path $_) } | Select-Object -Unique)) {
        $sdks = & $exe --list-sdks 2>$null
        if ($sdks | Where-Object { $_ -match "^$major\." }) { return $exe }
    }
    return $null
}

$Dotnet = Find-DotnetWithSdk $RequiredMajor
if (-not $Dotnet) {
    throw "未找到 .NET $RequiredMajor SDK。请安装 .NET $RequiredMajor SDK（https://dotnet.microsoft.com/download），或把其安装目录加入 PATH / 设置 DOTNET_ROOT。"
}
Write-Host "使用 .NET SDK: $(& $Dotnet --version)"

$TmpOut = Join-Path $Root "_tmp_publish"
$extra = @()
if ($NoAot) { $extra = @("-p:PublishAot=false", "-p:PublishSingleFile=true", "-p:SelfContained=true") }

try {
    & $Dotnet publish $Proj -c Release -r win-x64 -o $TmpOut @extra
    if ($LASTEXITCODE -ne 0) { throw "hero_scan_cs 编译失败" }
    Copy-Item (Join-Path $TmpOut "hero_scan_cs.exe") (Join-Path $RepoRoot "hero_scan_cs.exe") -Force
}
finally {
    Remove-Item -Recurse -Force $TmpOut, (Join-Path $Root "bin"), (Join-Path $Root "obj") -ErrorAction SilentlyContinue
}

Get-Item (Join-Path $RepoRoot "hero_scan_cs.exe") | Select-Object Name, @{Name="SizeMB";Expression={[math]::Round($_.Length / 1MB, 2)}}, LastWriteTime | Format-Table -AutoSize
