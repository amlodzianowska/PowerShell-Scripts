param(
  [Parameter(Mandatory = $true)]
  [string]$GroupId,

  [Parameter(Mandatory = $true)]
  [string]$CsvFile
)

# Validate file exists
if (-not (Test-Path $CsvFile)) {
  Write-Error "CSV file not found: $CsvFile"
  exit 1
}

# Import CSV
$membersToRemove = Import-Csv -Path $CsvFile

if (-not $membersToRemove) {
  Write-Warning "CSV file is empty."
  exit 0
}

# Connect to Exchange Online
Import-Module ExchangeOnlineManagement
Connect-ExchangeOnline

# Remove members
foreach ($row in $membersToRemove) {
  $email = $row.Email

  if ([string]::IsNullOrWhiteSpace($email)) {
    Write-Warning "Skipping row with empty Email value."
    continue
  }

  try {
    Remove-DistributionGroupMember -Identity $GroupId -Member $email -Confirm:$false -ErrorAction Stop
    Write-Host "Removed: $email"
  }
  catch {
    Write-Warning "Could not remove ${email}: $($_.Exception.Message)"
  }
}

# Show updated group membership
Write-Host ""
Write-Host "Updated members in group: $GroupId"
Get-DistributionGroupMember -Identity $GroupId |
Select-Object DisplayName, PrimarySmtpAddress |
Sort-Object PrimarySmtpAddress |
Format-Table -AutoSize
