<#
.SYNOPSIS
  Run the FastAPI app locally with uvicorn.

.EXAMPLE
  .\deploy\serve.ps1
  .\deploy\serve.ps1 -BindHost 0.0.0.0 -Port 8080 -Reload
#>
[CmdletBinding()]
param(
    [string]$BindHost = "127.0.0.1",
    [int]$Port = 8000,
    [switch]$Reload      # auto-reload on code changes (dev convenience)
)

$ErrorActionPreference = "Stop"
$Root = Split-Path $PSScriptRoot -Parent
$VenvPy = Join-Path $Root ".venv\Scripts\python.exe"

if (-not (Test-Path $VenvPy)) { throw "venv missing. Run deploy\setup.ps1 first." }
if ([string]::IsNullOrWhiteSpace($env:ANTHROPIC_API_KEY)) {
    Write-Warning "ANTHROPIC_API_KEY is not set; POST /format will fail until you set it."
}

$uvicornArgs = @(
    "-m", "uvicorn", "app:app",
    "--app-dir", (Join-Path $Root "web"),
    "--host", $BindHost,
    "--port", $Port
)
if ($Reload) { $uvicornArgs += "--reload" }

Write-Host "Serving on http://$BindHost`:$Port  (Ctrl+C to stop)"
& $VenvPy @uvicornArgs
