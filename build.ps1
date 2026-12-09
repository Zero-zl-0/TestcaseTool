#requires -Version 5.1
[CmdletBinding()]
param(
    [switch]$SkipTests,
    [switch]$SkipZip
)

$ErrorActionPreference = "Stop"
$root = $PSScriptRoot
$appName = "XMind测试用例转换器"
$exePath = Join-Path $root "dist\$appName.exe"

Push-Location $root
try {
    Write-Host "==> 运行自动化测试" -ForegroundColor Cyan
    if (-not $SkipTests) {
        python -m pytest -q
        if ($LASTEXITCODE -ne 0) {
            throw "自动化测试未通过，已停止打包。"
        }
    }

    Write-Host "==> 生成应用图标" -ForegroundColor Cyan
    python tools\create_icon.py
    if ($LASTEXITCODE -ne 0) {
        throw "图标生成失败。"
    }

    Write-Host "==> 使用 PyInstaller 打包单文件 exe" -ForegroundColor Cyan
    $iconPath = Join-Path $root "assets\app.ico"
    $assetData = "$(Join-Path $root 'assets');assets"
    $versionFile = Join-Path $root "version_info.txt"
    python -m PyInstaller `
        --noconfirm `
        --clean `
        --onefile `
        --windowed `
        --name $appName `
        --icon $iconPath `
        --add-data $assetData `
        --version-file $versionFile `
        --exclude-module numpy `
        --exclude-module PIL `
        --exclude-module pandas `
        --distpath (Join-Path $root "dist") `
        --workpath (Join-Path $root "build") `
        --specpath (Join-Path $root "build") `
        (Join-Path $root "app.py")
    if ($LASTEXITCODE -ne 0) {
        throw "PyInstaller 打包失败。"
    }

    if (-not (Test-Path $exePath)) {
        throw "没有找到打包产物：$exePath"
    }

    $sizeMb = [math]::Round((Get-Item $exePath).Length / 1MB, 1)
    Write-Host "==> 打包完成：$exePath（$sizeMb MB）" -ForegroundColor Green

    if (-not $SkipZip) {
        Write-Host "==> 生成发布压缩包" -ForegroundColor Cyan
        $releaseDir = Join-Path $root "release"
        $stage = Join-Path $releaseDir "stage"
        $zipPath = Join-Path $releaseDir "${appName}_v1.2.0_win64.zip"
        if (Test-Path $stage) { Remove-Item $stage -Recurse -Force }
        if (Test-Path $zipPath) { Remove-Item $zipPath -Force }
        New-Item -ItemType Directory -Path $stage -Force | Out-Null

        Copy-Item $exePath $stage
        Copy-Item (Join-Path $root "README.md") $stage
        New-Item -ItemType Directory -Path (Join-Path $stage "samples") -Force | Out-Null
        Copy-Item (Join-Path $root "samples\*.xmind") (Join-Path $stage "samples")
        Copy-Item (Join-Path $root "samples\*.xlsx") (Join-Path $stage "samples")
        New-Item -ItemType Directory -Path (Join-Path $stage "docs") -Force | Out-Null
        Copy-Item (Join-Path $root "docs\*.png") (Join-Path $stage "docs")

        Compress-Archive -Path (Join-Path $stage "*") -DestinationPath $zipPath
        Remove-Item $stage -Recurse -Force
        Write-Host "==> 发布包：$zipPath" -ForegroundColor Green
    }
}
finally {
    Pop-Location
}
