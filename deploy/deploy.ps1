<#
.SYNOPSIS
  Deploy the FastAPI app to Azure App Service (Linux, Python 3.11) via zip deploy.

.DESCRIPTION
  Creates the resource group, a Linux App Service plan, and the web app; sets the
  uvicorn startup command and the ANTHROPIC_API_KEY app setting; then zip-deploys
  web/, engine/, and requirements.txt (Oryx installs deps on the server).

  Requires the Azure CLI (az) and an active `az login`.

.EXAMPLE
  .\deploy\deploy.ps1 -ResourceGroup deckfmt-rg -AppName my-deck-formatter
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$ResourceGroup,
    [Parameter(Mandatory)][string]$AppName,          # must be globally unique
    [string]$Location = "eastus",
    [string]$PlanName = "$AppName-plan",
    [string]$Sku = "B1",
    [string]$AnthropicApiKey = $env:ANTHROPIC_API_KEY
)

$ErrorActionPreference = "Stop"
$Root = Split-Path $PSScriptRoot -Parent

if (-not (Get-Command az -ErrorAction SilentlyContinue)) {
    throw "Azure CLI (az) not found. Install it and run 'az login' first."
}
if ([string]::IsNullOrWhiteSpace($AnthropicApiKey)) {
    Write-Warning "No ANTHROPIC_API_KEY provided (param or env). The deployed app's planner will fail until you set it."
}

# Bind to the platform-provided port; --app-dir lets uvicorn import app.py from web/.
$startup = "python -m uvicorn app:app --app-dir web --host 0.0.0.0 --port 8000"

Write-Host "== Resource group: $ResourceGroup ($Location) =="
az group create --name $ResourceGroup --location $Location --output none

Write-Host "== App Service plan: $PlanName ($Sku, Linux) =="
az appservice plan create --name $PlanName --resource-group $ResourceGroup `
    --sku $Sku --is-linux --output none

Write-Host "== Web app: $AppName (PYTHON:3.11) =="
az webapp create --name $AppName --resource-group $ResourceGroup `
    --plan $PlanName --runtime "PYTHON:3.11" --output none

Write-Host "== Configure startup command =="
az webapp config set --name $AppName --resource-group $ResourceGroup `
    --startup-file $startup --output none

Write-Host "== App settings (build on deploy + API key) =="
$settings = @("SCM_DO_BUILD_DURING_DEPLOYMENT=true")
if (-not [string]::IsNullOrWhiteSpace($AnthropicApiKey)) {
    $settings += "ANTHROPIC_API_KEY=$AnthropicApiKey"
}
az webapp config appsettings set --name $AppName --resource-group $ResourceGroup `
    --settings $settings --output none

# Build the deployment zip (only what the server needs).
$zip = Join-Path $Root "build.zip"
if (Test-Path $zip) { Remove-Item $zip -Force }
Write-Host "== Packaging web/, engine/, requirements.txt -> build.zip =="
$items = @(
    (Join-Path $Root "web"),
    (Join-Path $Root "engine"),
    (Join-Path $Root "requirements.txt")
)
Compress-Archive -Path $items -DestinationPath $zip -Force

Write-Host "== Zip deploy =="
az webapp deploy --name $AppName --resource-group $ResourceGroup `
    --src-path $zip --type zip --output none

$url = "https://$AppName.azurewebsites.net"
Write-Host "Deployed -> $url" -ForegroundColor Green
Write-Host "First request may take ~30s while Oryx installs dependencies."
