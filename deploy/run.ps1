<#
.SYNOPSIS
  Copy two input decks into workspace/ and run the formatter.

.DESCRIPTION
  Copies the reference template to workspace/reference.pptx and the deck to
  workspace/messy.pptx, then formats it. -Engine api runs the Python pipeline
  directly; -Engine claudecode drives the workflow through `claude -p /format-deck`.

.EXAMPLE
  .\deploy\run.ps1 -Reference brand.pptx -Deck draft.pptx
  .\deploy\run.ps1 -Reference brand.pptx -Deck draft.pptx -Engine claudecode
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$Reference,   # template .pptx (the look)
    [Parameter(Mandatory)][string]$Deck,         # content .pptx (preserved)
    [ValidateSet("api", "claudecode")][string]$Engine = "api"
)

$ErrorActionPreference = "Stop"
$Root = Split-Path $PSScriptRoot -Parent
$VenvPy = Join-Path $Root ".venv\Scripts\python.exe"
$Workspace = Join-Path $Root "workspace"

if (-not (Test-Path $VenvPy)) { throw "venv missing. Run deploy\setup.ps1 first." }
foreach ($f in @($Reference, $Deck)) {
    if (-not (Test-Path $f)) { throw "Input file not found: $f" }
}

New-Item -ItemType Directory -Force -Path $Workspace | Out-Null
$refDest = Join-Path $Workspace "reference.pptx"
$deckDest = Join-Path $Workspace "messy.pptx"
Copy-Item $Reference $refDest -Force
Copy-Item $Deck $deckDest -Force
Write-Host "Copied inputs -> $refDest, $deckDest"

if ([string]::IsNullOrWhiteSpace($env:ANTHROPIC_API_KEY)) {
    Write-Warning "ANTHROPIC_API_KEY is not set; the planning step will fail."
}

$out = Join-Path $Workspace "out.pptx"

switch ($Engine) {
    "api" {
        Write-Host "Running Python pipeline (api planner) ..."
        & $VenvPy (Join-Path $Root "engine\format_deck.py") `
            --template $refDest `
            --deck $deckDest `
            --out $out `
            --workdir (Join-Path $Workspace "work") `
            --planner api
        if ($LASTEXITCODE -ne 0) { throw "format_deck.py failed." }
    }
    "claudecode" {
        # Ensure node/claude are reachable (known PATH quirk on this machine).
        if (Test-Path "C:\Program Files\nodejs") {
            $env:PATH = "C:\Program Files\nodejs;$env:PATH"
        }
        if (-not (Get-Command claude -ErrorAction SilentlyContinue)) {
            throw "claude CLI not found. Install with: deploy\setup.ps1 -InstallClaudeCode"
        }
        Write-Host "Running Claude Code workflow (/format-deck) ..."
        Push-Location $Root
        try {
            claude -p "/format-deck"
        } finally {
            Pop-Location
        }
    }
}

if (Test-Path $out) {
    Write-Host "Done -> $out" -ForegroundColor Green
} else {
    Write-Warning "Expected output not found at $out."
}
