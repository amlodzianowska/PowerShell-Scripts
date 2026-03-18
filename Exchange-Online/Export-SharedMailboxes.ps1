<# 
Prereqs:
- PowerShell 7+
- Install-Module ImportExcel -Scope CurrentUser
- Install-Module ExchangeOnlineManagement
#>


$sharedMailboxes = Get-Mailbox -RecipientTypeDetails SharedMailbox -ResultSize Unlimited

$report = foreach ($mailbox in $sharedMailboxes) {

  $mailboxAddress = $mailbox.PrimarySmtpAddress.ToString()

  # ---------- FULL ACCESS ----------
  Write-Host "Processing $($mailboxAddress) Full Access" -ForegroundColor Green
  Get-MailboxPermission -Identity $mailbox.Identity |
  Where-Object {
    $_.Deny -eq $false -and
    $_.User -ne 'NT AUTHORITY\SELF'
  } |
  ForEach-Object {
    [PSCustomObject]@{
      Mailbox = $mailboxAddress
      Member  = $_.User.ToString()
    }
  }

  # ---------- SEND AS ----------
  
  Write-Host "Processing $($mailboxAddress) Send As" -ForegroundColor Green
  Get-RecipientPermission $mailbox.Identity |
  Select-Object Trustee, AccessRights |
  Where-Object {
    $_.User -ne 'NT AUTHORITY\SELF'
  } |
  ForEach-Object {
    [PSCustomObject]@{
      Mailbox = $mailboxAddress
      Member  = $_.Trustee.ToString()
    }
  }

  # ---------- SEND ON BEHALF ----------
  foreach ($delegate in $mailbox.GrantSendOnBehalfTo) {
    [PSCustomObject]@{
      Mailbox = $mailboxAddress
      Member  = $delegate.ToString()
    }
  }

  [PSCustomObject]@{
    Mailbox = "---------------------------------------"
    Member  = $null
  }
  Write-Host "----------------------------------------" -ForegroundColor Yellow
}



# Optional: remove exact duplicates
$report = $report | Sort-Object Mailbox, Member -Unique

# ---------- EXPORT ----------
$OutputPath = Join-Path $PSScriptRoot 'out'
if (-not (Test-Path $OutputPath)) {
  New-Item -Path $OutputPath -ItemType Directory | Out-Null
}

$TimeStamp = Get-Date -Format "yyyyMMdd_HHmmss"
$ExcelPath = Join-Path $OutputPath "SharedMailboxMembers_$TimeStamp.xlsx"

$report | Export-Excel -Path $ExcelPath -AutoSize -FreezeTopRow
