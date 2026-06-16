<#
.SYNOPSIS
  Set up the deck-formatter dev environment: create the venv, install
  requirements, optionally install the Claude Code CLI, and check for the
  ANTHROPIC_API_KEY.

.EXAMPLE
  .\deploy\setup.ps1
  .\deploy\setup.ps1 -Python "C:\Users\me\anaconda3\python.exe" -InstallClaudeCode
#>
[CmdletBinding()]
param(
    # Path to a base Python interpreter to build the venv from. Auto-detected if omitted.
    [string]$Python,
    # Also install the Claude Code CLI globally via npm.
    [switch]$InstallClaudeCode
)

$ErrorActionPreference = "Stop"
$Root = Split-Path $PSScriptRoot -Parent
$Venv = Join-Path $Root ".venv"
$VenvPy = Join-Path $Venv "Scripts\python.exe"

function Find-Python {
    param([string]$Preferred)
    $candidates = @(
        $Preferred,
        "$env:LOCALAPPDATA\Programs\Python\Python311\python.exe",
        "$env:USERPROFILE\anaconda3\python.exe",
        "python"
    ) | Where-Object { $_ }
    foreach ($c in $candidates) {
        try {
            $v = & $c --version 2>&1
            if ($LASTEXITCODE -eq 0 -and $v -match "Python 3") {
                Write-Host "Using Python: $c ($v)"
                return $c
            }
        } catch { }
    }
    throw "No working Python 3 interpreter found. Pass one with -Python <path>."
}

# 1. Create the venv (skip if it already has an interpreter).
if (Test-Path $VenvPy) {
    Write-Host ".venv already exists -> $VenvPy"
} else {
    $base = Find-Python -Preferred $Python
    Write-Host "Creating venv at $Venv ..."
    & $base -m venv $Venv
    if ($LASTEXITCODE -ne 0) { throw "venv creation failed." }
}

# 2. Install requirements.
Write-Host "Upgrading pip and installing requirements ..."
& $VenvPy -m pip install --upgrade pip --quiet
& $VenvPy -m pip install -r (Join-Path $Root "requirements.txt")
if ($LASTEXITCODE -ne 0) { throw "pip install failed." }

# 3. Optional Claude Code CLI.
if ($InstallClaudeCode) {
    # Ensure node/npm are reachable (known PATH quirk on this machine).
    if (Test-Path "C:\Program Files\nodejs") {
        $env:PATH = "C:\Program Files\nodejs;$env:PATH"
    }
    if (Get-Command npm -ErrorAction SilentlyContinue) {
        Write-Host "Installing Claude Code CLI (npm i -g @anthropic-ai/claude-code) ..."
        npm install -g "@anthropic-ai/claude-code"
    } else {
        Write-Warning "npm not found on PATH; skipping Claude Code CLI install."
    }
}

# 4. Warn if the API key is missing (needed by the api planner).
if ([string]::IsNullOrWhiteSpace($env:ANTHROPIC_API_KEY)) {
    Write-Warning "ANTHROPIC_API_KEY is not set. The api planner and /format will fail until you set it:"
    Write-Warning '  $env:ANTHROPIC_API_KEY = "sk-ant-..."'
} else {
    Write-Host "ANTHROPIC_API_KEY is set."
}

Write-Host "Setup complete." -ForegroundColor Green
