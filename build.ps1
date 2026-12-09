#requires -Version 5.1
[CmdletBinding()]
param(
    [switch]$SkipTests,
    [switch]$SkipZip
)

$ErrorActionPreference = "Stop"
# GitHub Actions 会捕获原生命令的 stderr；显式关闭 PowerShell 7 的原生命令错误联动，
# 避免 PyInstaller 的正常日志被当成终止错误。
$PSNativeCommandUseErrorActionPreference = $false
# GitHub Actions 的非中文 Windows 控制台可能使用 cp1252，Python 输出中文会直接抛错。
$env:PYTHONUTF8 = "1"
$env:PYTHONIOENCODING = "utf-8"
$root = $PSScriptRoot
$appName = "XMind测试用例转换器"
$exePath = Join-Path $root "dist\$appName.exe"

function Invoke-NativeCommand {
    param(
        [Parameter(Mandatory = $true)]
        [scriptblock]$Command
    )
    $previousErrorAction = $ErrorActionPreference
    $ErrorActionPreference = "Continue"
    try {
        & $Command 2>&1 | ForEach-Object { Write-Host $_ }
        return $LASTEXITCODE
    }
    finally {
        $ErrorActionPreference = $previousErrorAction
    }
}

Push-Location $root
try {
    Write-Host "==> 运行自动化测试" -ForegroundColor Cyan
    if (-not $SkipTests) {
        $testExitCode = Invoke-NativeCommand { python -m pytest -q }
        if ($testExitCode -ne 0) {
            throw "自动化测试未通过，已停止打包。"
        }
    }

    Write-Host "==> 生成应用图标" -ForegroundColor Cyan
    $iconExitCode = Invoke-NativeCommand { python tools\create_icon.py }
    if ($iconExitCode -ne 0) {
        throw "图标生成失败。"
    }

    Write-Host "==> 使用 PyInstaller 打包单文件 exe" -ForegroundColor Cyan
    $iconPath = Join-Path $root "assets\app.ico"
    $assetData = "$(Join-Path $root 'assets');assets"
    $versionFile = Join-Path $root "version_info.txt"
    $pyInstallerExitCode = Invoke-NativeCommand {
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
    }
    if ($pyInstallerExitCode -ne 0) {
        throw "PyInstaller 打包失败（退出码 $pyInstallerExitCode）。"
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
catch {
    $message = "构建失败：$($_.Exception.Message)`n$($_.ScriptStackTrace)"
    Write-Host $message -ForegroundColor Red
    try {
        $message | Set-Content -Path (Join-Path $root "build-error.log") -Encoding UTF8
    }
    catch {
        # 错误日志写入失败不应覆盖原始错误
    }
    throw
}
finally {
    Pop-Location
}
