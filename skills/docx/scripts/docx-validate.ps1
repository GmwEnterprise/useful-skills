#!/usr/bin/env pwsh
$ErrorActionPreference = "Stop"

$ScriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$PackageDir = Join-Path (Split-Path $ScriptDir -Parent) "packages\docx"
$OriginalPwd = Get-Location

if ($args.Count -eq 0) {
    Write-Host "Usage: docx-validate.ps1 <file.docx> [--json] [--strict]"
    exit 1
}

$DocxFile = $args[0]
if (-not [System.IO.Path]::IsPathRooted($DocxFile)) {
    $DocxFile = Join-Path $OriginalPwd $DocxFile
}

$remaining = if ($args.Count -gt 1) { $args[1..($args.Count - 1)] } else { @() }

Push-Location $PackageDir

if (-not (Get-Command uv -ErrorAction SilentlyContinue)) {
    Write-Error "Error: uv is not installed. Please install uv first:"
    Write-Error "  irm https://astral.sh/uv/install.ps1 | iex"
    Pop-Location
    exit 1
}

uv sync --quiet
uv run python main.py validate $DocxFile @remaining
$code = $LASTEXITCODE
Pop-Location
exit $code
