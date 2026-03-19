<# 
Exports resolved members of a Dynamic Distribution Group to Excel
and includes a Summary worksheet.

Prereqs:
- PowerShell 7+
- ExchangeOnlineManagement module
- ImportExcel module

Usage:
.\Export-DynamicDGMembers.ps1 "All Users"
#>

param (
  [Parameter(Mandatory)]
  [string]$GroupName
)

$ErrorActionPreference = 'Stop'

# ---------------- Connect ----------------
if (-not (Get-ConnectionInformation)) {
  Connect-ExchangeOnline
}

# ---------------- Output paths ----------------
$OutputFolder = Join-Path $PSScriptRoot 'out'

if (-not (Test-Path $OutputFolder)) {
  New-Item -Path $OutputFolder -ItemType Directory | Out-Null
}

$TimeStamp = Get-Date -Format "yyyyMMdd_HHmmss"
$ExcelPath = Join-Path $OutputFolder "DDG_${GroupName}_Members_$TimeStamp.xlsx"

# ---------------- Get DDG ----------------
$DDG = Get-DynamicDistributionGroup -Identity $GroupName

if (-not $DDG.RecipientFilter) {
  throw "Group '$GroupName' does not have a RecipientFilter."
}

# ---------------- Resolve members ----------------
$Members = Get-Recipient `
  -RecipientPreviewFilter $DDG.RecipientFilter `
  -ResultSize Unlimited |
Select-Object DisplayName, PrimarySmtpAddress, RecipientTypeDetails |
Sort-Object DisplayName

if (-not $Members -or $Members.Count -eq 0) {
  throw "No members resolved for group '$GroupName'."
}

# ---------------- Write Members worksheet ----------------
$Members | Export-Excel `
  -Path $ExcelPath `
  -WorksheetName 'Members' `
  -BoldTopRow `
  -AutoSize

# ---------------- Build Summary worksheet ----------------
$Summary = [PSCustomObject]@{
  GroupName   = $DDG.DisplayName
  Type        = $DDG.RecipientTypeDetails
  Source      = if ($DDG.RecipientTypeDetails -eq 'DynamicDistributionGroup') { 'Exchange' } else { 'Unknown' }
  MemberCount = $Members.Count
}

$Summary | Export-Excel `
  -Path $ExcelPath `
  -WorksheetName 'Summary' `
  -BoldTopRow `
  -AutoSize `
  -Append

# ---------------- Done ----------------
Write-Host "Exported Dynamic Distribution Group report to:" -ForegroundColor Green
Write-Host "  $ExcelPath"
Write-Host "Members resolved: $($Members.Count)"
