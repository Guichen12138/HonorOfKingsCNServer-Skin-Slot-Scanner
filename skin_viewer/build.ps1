param(
    [string]$Version = "",
    [string]$ExcelSource = ""
)

$ErrorActionPreference = "Stop"
$Root = Split-Path -Parent $MyInvocation.MyCommand.Path
if ([string]::IsNullOrWhiteSpace($ExcelSource)) {
    $ExcelSource = Join-Path (Split-Path -Parent $Root) "hero_skin_scan.xlsx"
}

# net48 工程用任意 .NET SDK（8 / 9 / 10）均可编译；优先挑选 PATH / DOTNET_ROOT 中版本最新的 SDK
function Find-NewestDotnet {
    $candidates = @()
    if ($env:DOTNET_ROOT) { $candidates += (Join-Path $env:DOTNET_ROOT "dotnet.exe") }
    $candidates += (Get-Command dotnet -All -ErrorAction SilentlyContinue | ForEach-Object { $_.Source })
    $best = $null; $bestVer = [version]"0.0"
    foreach ($exe in ($candidates | Where-Object { $_ -and (Test-Path $_) } | Select-Object -Unique)) {
        foreach ($line in (& $exe --list-sdks 2>$null)) {
            if ($line -match '^(\d+\.\d+\.\d+)') {
                $v = [version]$Matches[1]
                if ($v -gt $bestVer) { $bestVer = $v; $best = $exe }
            }
        }
    }
    if (-not $best) { throw "未找到任何 .NET SDK，请先安装 .NET SDK（https://dotnet.microsoft.com/download）" }
    return $best
}
$Dotnet = Find-NewestDotnet

$UninstProj = Join-Path $Root "Uninstaller/Uninstaller.csproj"
$ViewerProj = Join-Path $Root "SkinViewer/SkinViewer.csproj"

# 未显式传入 -Version 时，以 SkinViewer.csproj 中的 <Version> 为唯一版本来源
if ([string]::IsNullOrWhiteSpace($Version)) {
    $Version = ([xml](Get-Content -Raw -Encoding UTF8 $ViewerProj)).Project.PropertyGroup.Version | Where-Object { $_ } | Select-Object -First 1
    if ([string]::IsNullOrWhiteSpace($Version)) { throw "无法从 SkinViewer.csproj 读取 <Version>" }
}
if ($Version -notmatch '^\d+\.\d+\.\d+$') { throw "版本号格式应为 X.Y.Z，当前为: $Version" }

$AssetsDir  = Join-Path $Root "SkinViewer/Assets"
$DistDir    = Join-Path $Root "dist"
$TmpOut     = Join-Path $Root "_tmp_build"

Write-Host "=== [1/4] 准备构建目录 (v$Version · .NET Framework 4.8 超轻量单文件) ==="
Remove-Item -Recurse -Force $AssetsDir, $TmpOut, $DistDir -ErrorAction SilentlyContinue
New-Item -ItemType Directory -Force -Path $AssetsDir, $TmpOut, $DistDir | Out-Null

if (-not (Test-Path $ExcelSource)) {
    throw "找不到初始 Excel 文件: $ExcelSource"
}
Copy-Item $ExcelSource (Join-Path $AssetsDir "hero_skin_scan.xlsx") -Force

Write-Host "=== [2/4] 编译轻量卸载程序 Uninstall.exe ==="
$UninstOut = Join-Path $TmpOut "uninst"
& $Dotnet build $UninstProj -c Release -o $UninstOut
if ($LASTEXITCODE -ne 0) { throw "Uninstaller 编译失败" }
$BuiltUninst = Join-Path $AssetsDir "Uninstall.exe"
Copy-Item (Join-Path $UninstOut "Uninstall.exe") $BuiltUninst -Force

Write-Host "=== [3/4] 编译独立单文件查看器与安装向导 ==="
$ViewerOut = Join-Path $TmpOut "viewer"
& $Dotnet build $ViewerProj -c Release -p:Version=$Version -o $ViewerOut
if ($LASTEXITCODE -ne 0) { throw "SkinViewer 编译失败" }

# 校验输出目录无额外第三方 DLL 依赖（确保真正的零附加 DLL 单文件）
$ExtraDlls = Get-ChildItem $ViewerOut -Filter "*.dll" -ErrorAction SilentlyContinue
if ($ExtraDlls) {
    throw "检测到非预期的外部 DLL 依赖: $($ExtraDlls.Name -join ', ')"
}

$BuiltExe = Join-Path $ViewerOut "王者荣耀皮肤格子查看器.exe"
$SetupExe = Join-Path $DistDir "SkinViewer_Setup_v$Version.exe"
$UpdateZip = Join-Path $DistDir "SkinViewer_v$Version.zip"

Copy-Item $BuiltExe $SetupExe -Force
Compress-Archive -Path $BuiltExe, $BuiltUninst -DestinationPath $UpdateZip -CompressionLevel Optimal -Force

Write-Host "=== [4/4] 清理所有编译中间文件 (bin / obj / Assets / _tmp_build) ==="
Remove-Item -Recurse -Force `
    $AssetsDir, `
    $TmpOut, `
    (Join-Path $Root "Uninstaller/bin"), `
    (Join-Path $Root "Uninstaller/obj"), `
    (Join-Path $Root "SkinViewer/bin"), `
    (Join-Path $Root "SkinViewer/obj") `
    -ErrorAction SilentlyContinue

Write-Host "`n构建完成！产物位于: $DistDir"
Get-ChildItem $DistDir | Select-Object Name, @{Name="SizeKB";Expression={[math]::Round($_.Length / 1KB, 1)}}, LastWriteTime | Format-Table -AutoSize
