param(
    [switch]$Prepare,
    [switch]$CheckInputs,
    [switch]$StageOnly,
    [string]$OutputDir,
    [string]$WorkDir,
    [string]$CrtDir,
    [string]$ShellBinary
)

$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8

$scriptDir = $PSScriptRoot
$projectDir = Split-Path -Parent (Split-Path -Parent $scriptDir)
$defaultRoot = if ($env:LOCALAPPDATA) {
    Join-Path $env:LOCALAPPDATA 'r2wx-v4-build'
} else {
    Join-Path $env:TEMP 'r2wx-v4-build'
}
$resolvedWork = if ($WorkDir) { $WorkDir } else { $defaultRoot }
$resolvedOutput = if ($OutputDir) { $OutputDir } else { Join-Path $resolvedWork 'dist' }

New-Item -ItemType Directory -Force -Path $resolvedWork | Out-Null
New-Item -ItemType Directory -Force -Path $resolvedOutput | Out-Null

$env:PYTHONDONTWRITEBYTECODE = '1'
$env:PYTHONUTF8 = '1'
$env:CARGO_TARGET_DIR = Join-Path $resolvedWork 'cargo-target-shared'

if (-not (Get-Command python -ErrorAction SilentlyContinue)) {
    throw 'Python 3.12 x64 not found on PATH.'
}
if (-not $CheckInputs -and -not $StageOnly -and -not $ShellBinary) {
    if (-not (Get-Command cargo -ErrorAction SilentlyContinue)) {
        $cargoBin = Join-Path $env:USERPROFILE '.cargo\bin'
        if (Test-Path -LiteralPath (Join-Path $cargoBin 'cargo.exe')) {
            $env:PATH = "$cargoBin;$env:PATH"
        } else {
            throw 'Rust toolchain (cargo) not found. Install rustup with MSVC toolchain first.'
        }
    }
}

$pyArgs = @('-B', (Join-Path $scriptDir 'build_package.py'), '--work-dir', $resolvedWork, '--output-dir', $resolvedOutput)
if ($Prepare) { $pyArgs += '--prepare' }
if ($CheckInputs) { $pyArgs += '--check-inputs' }
if ($StageOnly) { $pyArgs += '--stage-only' }
if ($CrtDir) { $pyArgs += @('--crt-dir', $CrtDir) }
if ($ShellBinary) { $pyArgs += @('--shell-binary', $ShellBinary) }

& python @pyArgs
if ($LASTEXITCODE -ne 0) {
    throw "Windows packaging failed with exit code $LASTEXITCODE."
}
