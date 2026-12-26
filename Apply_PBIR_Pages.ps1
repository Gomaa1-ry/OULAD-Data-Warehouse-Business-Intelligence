# Supported PBIP fallback: export the ORIGINAL PBIX to PBIP first and close Power BI.
# Run from PowerShell: .\Apply_PBIR_Pages.ps1 -ReportFolder "C:\Projects\Oulad.Report"
param([Parameter(Mandatory=$true)][string]$ReportFolder)
$ErrorActionPreference = 'Stop'
$definition = Join-Path $ReportFolder 'definition'
$pages = Join-Path $definition 'pages'
$source = Join-Path $PSScriptRoot 'PBIR_Pages'
if (!(Test-Path (Join-Path $definition 'version.json'))) { throw 'This is not a PBIR Report folder. Save the original PBIX as a PBIP with PBIR enabled.' }
if (!(Test-Path (Join-Path $source 'pages.json'))) { throw 'Missing supplied PBIR_Pages.' }
if (!(Test-Path $pages)) { throw 'Original Report definition/pages is missing.' }
$backup = Join-Path (Split-Path $ReportFolder -Parent) ('OULAD_Pages_Backup_' + (Get-Date -Format 'yyyyMMdd_HHmmss'))
Copy-Item -LiteralPath $pages -Destination $backup -Recurse
try {
  Remove-Item -LiteralPath $pages -Recurse -Force
  Copy-Item -LiteralPath $source -Destination $pages -Recurse
  Write-Host "Installed four report pages. Original backup: $backup"
  Write-Host 'Open the PBIP in Power BI Desktop, validate all visuals, and Save As PBIX.'
} catch {
  if (Test-Path $pages) { Remove-Item -LiteralPath $pages -Recurse -Force }
  Copy-Item -LiteralPath $backup -Destination $pages -Recurse
  throw
}
