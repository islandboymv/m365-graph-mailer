<#
.SYNOPSIS
    Restrict an Entra app registration to sending as one mailbox only.

.DESCRIPTION
    Mail.Send as an APPLICATION permission is tenant-wide by default: the app could
    send as anybody in the organisation. An Exchange Application Access Policy fences
    it to a single mailbox, which is what makes this credential safe to keep on a web
    server.

    Previews by default. Pass -Apply to make the change.

.EXAMPLE
    pwsh -File Set-GraphMailerPolicy.ps1 -AppId 00000000-0000-0000-0000-000000000000
    pwsh -File Set-GraphMailerPolicy.ps1 -AppId 00000000-0000-0000-0000-000000000000 -Apply
#>

[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [string] $AppId,

    [Parameter(Mandatory)] [string] $Mailbox,   # e.g. shop@example.com

    [switch] $Apply
)

$ErrorActionPreference = 'Stop'

function Say([string]$Text, [string]$Colour = 'Gray') { Write-Host $Text -ForegroundColor $Colour }

Import-Module ExchangeOnlineManagement -ErrorAction Stop

if (-not (Get-ConnectionInformation -ErrorAction SilentlyContinue)) {
    Say 'Signing in to Exchange Online (a browser window will open)...' Cyan
    Connect-ExchangeOnline -ShowBanner:$false
}
Say "Connected as $((Get-ConnectionInformation | Select-Object -First 1).UserPrincipalName)`n" Green

# --- sanity: the mailbox must exist ------------------------------------
$box = Get-Mailbox -Identity $Mailbox -ErrorAction SilentlyContinue
if (-not $box) {
    throw "Mailbox '$Mailbox' not found. Nothing to scope the policy to."
}
Say "Mailbox : $($box.DisplayName) <$($box.PrimarySmtpAddress)>  [$($box.RecipientTypeDetails)]"
Say "App ID  : $AppId`n"

# --- already scoped? ---------------------------------------------------
$existing = Get-ApplicationAccessPolicy -ErrorAction SilentlyContinue |
            Where-Object { $_.AppId -eq $AppId }

if ($existing) {
    Say 'A policy already exists for this app:' Yellow
    $existing | Select-Object AppId, PolicyScopeGroupId, AccessRight, Description |
        Format-List | Out-String | Write-Host
    Say 'Remove it first if you need to change the scope:' DarkGray
    Say "  Get-ApplicationAccessPolicy | Where-Object AppId -eq $AppId | Remove-ApplicationAccessPolicy" DarkGray
    return
}

if (-not $Apply) {
    Say 'PREVIEW — would run:' Cyan
    Say "  New-ApplicationAccessPolicy -AppId $AppId ``"
    Say "      -PolicyScopeGroupId $Mailbox ``"
    Say '      -AccessRight RestrictAccess ``'
    Say "      -Description 'WordPress mailer - $Mailbox only'"
    Say "`nRe-run with -Apply to create it.`n" Cyan
    return
}

# --- create ------------------------------------------------------------
Say 'Creating the access policy...' Cyan
$policy = New-ApplicationAccessPolicy `
    -AppId $AppId `
    -PolicyScopeGroupId $Mailbox `
    -AccessRight RestrictAccess `
    -Description "WordPress mailer - $Mailbox only"

$policy | Select-Object AppId, PolicyScopeGroupId, AccessRight | Format-List | Out-String | Write-Host
Say 'Created.' Green

# --- verify: allowed on the shop mailbox, denied elsewhere -------------
Say "`nVerifying (policy changes can take up to 30 minutes to propagate)..." Cyan

$allowed = Test-ApplicationAccessPolicy -Identity $Mailbox -AppId $AppId
Say "  $Mailbox -> $($allowed.AccessCheckResult)" $(if ($allowed.AccessCheckResult -eq 'Granted') { 'Green' } else { 'Yellow' })

$other = Get-Mailbox -ResultSize 10 |
         Where-Object { $_.PrimarySmtpAddress -ne $box.PrimarySmtpAddress } |
         Select-Object -First 1

if ($other) {
    $denied = Test-ApplicationAccessPolicy -Identity $other.PrimarySmtpAddress -AppId $AppId
    $colour = if ($denied.AccessCheckResult -eq 'Denied') { 'Green' } else { 'Red' }
    Say "  $($other.PrimarySmtpAddress) -> $($denied.AccessCheckResult)  (expected Denied)" $colour
} else {
    Say '  No second mailbox available to prove the restriction.' DarkGray
}

Say "`nDone.`n" Green
