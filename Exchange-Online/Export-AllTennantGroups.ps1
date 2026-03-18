<# 
Prereqs:
- PowerShell 7+
- Install-Module ImportExcel -Scope CurrentUser
- Install-Module ExchangeOnlineManagement
#>

Import-Module ImportExcel -ErrorAction Stop

# ---------------- Config ----------------

# Script-relative output folder
$OutputPath = Join-Path $PSScriptRoot 'out'

# Ensure folder exists
if (-not (Test-Path $OutputPath)) {
  New-Item -Path $OutputPath -ItemType Directory | Out-Null
}

$TimeStamp = Get-Date -Format "yyyyMMdd_HHmmss"

# Final Excel path
$ExcelPath = Join-Path $OutputPath "AllGroupsWithMembers_$TimeStamp.xlsx"

# ImportExcel cannot AutoSize on macOS/Linux
$AutoSize = $IsWindows

# Start fresh
if (Test-Path $ExcelPath) {
  Remove-Item $ExcelPath -Force
}

# ---------------- Connect ----------------
# Uncomment if not already connected
# Connect-ExchangeOnline

# ---------------- Get groups ----------------

# Microsoft 365 Groups (authoritative)
$M365Groups = Get-UnifiedGroup -ResultSize Unlimited

# Distribution lists & mail-enabled security groups
$MailGroups = Get-Recipient -ResultSize Unlimited -RecipientTypeDetails `
  MailUniversalDistributionGroup,
  MailUniversalSecurityGroup,
  DynamicDistributionGroup

# Normalize groups
$AllGroups = @()

foreach ($g in $M365Groups) {
  $AllGroups += [PSCustomObject]@{
    Source               = 'M365'
    DisplayName          = $g.DisplayName
    Identity             = $g.Identity
    RecipientTypeDetails = 'GroupMailbox'
    Notes                = $g.Notes
    Guid                 = $g.ExternalDirectoryObjectId
    RecipientFilter      = $null
  }
}

foreach ($g in $MailGroups) {
  $AllGroups += [PSCustomObject]@{
    Source               = 'Exchange'
    DisplayName          = $g.DisplayName
    Identity             = $g.Identity
    RecipientTypeDetails = $g.RecipientTypeDetails
    Notes                = $g.Notes
    Guid                 = $g.Guid
    RecipientFilter      = $g.RecipientFilter
  }
}

# ---------------- Helpers ----------------
$usedSheetNames = [System.Collections.Generic.HashSet[string]]::new()

function Get-SafeSheetName {
  param ([string]$Name, [string]$FallbackId)

  if ([string]::IsNullOrWhiteSpace($Name)) {
    $Name = "Group_$($FallbackId.Substring(0,8))"
  }

  $Name = $Name -replace '[:\\/*?\[\]]', ''
  $Name = $Name.Trim()

  if ($Name.Length -gt 31) {
    $Name = $Name.Substring(0, 31)
  }

  if (-not $usedSheetNames.Add($Name)) {
    $i = 1
    $base = $Name
    while ($true) {
      $candidate = if ($base.Length -ge 29) { $base.Substring(0, 29) } else { $base }
      $candidate = "${candidate}_$i"
      if ($usedSheetNames.Add($candidate)) {
        $Name = $candidate
        break
      }
      $i++
    }
  }

  return $Name
}

function Get-GroupMembers {
  param ($Group)

  try {
    switch ($Group.RecipientTypeDetails) {

      'GroupMailbox' {
        return @(Get-UnifiedGroupLinks -Identity $Group.Identity -LinkType Members |
          Select-Object DisplayName, PrimarySmtpAddress)
      }

      'MailUniversalDistributionGroup' {
        return @(Get-DistributionGroupMember -Identity $Group.Identity -ResultSize Unlimited |
          Select-Object DisplayName, PrimarySmtpAddress)
      }

      'MailUniversalSecurityGroup' {
        return @(Get-DistributionGroupMember -Identity $Group.Identity -ResultSize Unlimited |
          Select-Object DisplayName, PrimarySmtpAddress)
      }

      'DynamicDistributionGroup' {
        return @([PSCustomObject]@{
            DisplayName        = '(Dynamic Group – no static members)'
            PrimarySmtpAddress = "Filter: $($Group.RecipientFilter)"
          })
      }

      default {
        return @([PSCustomObject]@{
            DisplayName        = '(Unsupported group type)'
            PrimarySmtpAddress = $Group.RecipientTypeDetails
          })
      }
    }
  }
  catch {
    return @([PSCustomObject]@{
        DisplayName        = "(Error: $($_.Exception.Message))"
        PrimarySmtpAddress = ''
      })
  }
}

# ---------------- Main ----------------
$Summary = @()

foreach ($g in $AllGroups) {

  Write-Host "Processing $($g.DisplayName)" -ForegroundColor Green

  $Members = @(Get-GroupMembers -Group $g)

  if (-not $Members -or $Members.Count -eq 0) {
    $Members = @([PSCustomObject]@{
        DisplayName        = '(No members found)'
        PrimarySmtpAddress = ''
      })
  }

  $Summary += [PSCustomObject]@{
    GroupName   = $g.DisplayName
    Type        = $g.RecipientTypeDetails
    Source      = $g.Source
    MemberCount = $Members.Count
  }

  $HeaderRow = [PSCustomObject]@{
    DisplayName        = 'Group Description'
    PrimarySmtpAddress = $g.Notes
  }

  $SheetData = @($HeaderRow) + $Members

  $SheetName = Get-SafeSheetName -Name $g.DisplayName -FallbackId $g.Guid.ToString()

  $null = $SheetData | Export-Excel `
    -Path $ExcelPath `
    -WorksheetName $SheetName `
    -Append `
    -BoldTopRow `
    -AutoSize:$AutoSize
}

# ---------------- Summary ----------------
$Summary | Export-Excel `
  -Path $ExcelPath `
  -WorksheetName 'Summary' `
  -BoldTopRow `
  -AutoSize:$AutoSize
