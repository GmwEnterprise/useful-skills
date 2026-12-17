#!/usr/bin/env pwsh
$ErrorActionPreference = "Stop"

$ScriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$PackageDir = Join-Path (Split-Path $ScriptDir -Parent) "packages\docx"
$OriginalPwd = Get-Location

if ($args.Count -eq 0) {
    Write-Host "Usage: docx-fill.ps1 <template.docx> [output.docx] [--data values.json] [--set KEY=VALUE]"
    exit 1
}

$InputDocx = $args[0]
if (-not [System.IO.Path]::IsPathRooted($InputDocx)) {
    $InputDocx = Join-Path $OriginalPwd $InputDocx
}

$remaining = if ($args.Count -gt 1) { $args[1..($args.Count - 1)] } else { @() }
$OutputDocx = ""
if ($remaining.Count -gt 0 -and -not $remaining[0].StartsWith("--")) {
    $OutputDocx = $remaining[0]
    if (-not [System.IO.Path]::IsPathRooted($OutputDocx)) {
        $OutputDocx = Join-Path $OriginalPwd $OutputDocx
    }
    $remaining = if ($remaining.Count -gt 1) { $remaining[1..($remaining.Count - 1)] } else { @() }
}

$extraArgs = @()
for ($i = 0; $i -lt $remaining.Count; $i++) {
    $arg = $remaining[$i]
    if ($arg -eq "--data") {
        if ($i + 1 -ge $remaining.Count) {
            Write-Error "Error: --data requires a JSON file path"
            exit 1
        }
        $extraArgs += $arg
        $dataPath = $remaining[$i + 1]
        if (-not [System.IO.Path]::IsPathRooted($dataPath)) {
            $dataPath = Join-Path $OriginalPwd $dataPath
        }
        $extraArgs += $dataPath
        $i++
        continue
    }
    $extraArgs += $arg
}

Push-Location $PackageDir

if (-not (Get-Command uv -ErrorAction SilentlyContinue)) {
    Write-Error "Error: uv is not installed. Please install uv first:"
    Write-Error "  irm https://astral.sh/uv/install.ps1 | iex"
    Pop-Location
    exit 1
}

uv sync --quiet
if ($OutputDocx) {
    uv run python main.py fill $InputDocx $OutputDocx @extraArgs
} else {
    uv run python main.py fill $InputDocx @extraArgs
}
$code = $LASTEXITCODE
Pop-Location
exit $code
