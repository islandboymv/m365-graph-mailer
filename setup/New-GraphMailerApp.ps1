<#
.SYNOPSIS
    Create the Entra app registration for Graph Mailer for Microsoft 365, consent it, scope it to a
    single mailbox, and write the credentials to a local file.

.DESCRIPTION
    Does the whole job in one authenticated session, because Exchange and Graph tokens do
    not survive between shells:

      1. registers the application (no redirect URI - there is no browser flow)
      2. adds Microsoft Graph Mail.Send as an APPLICATION permission
      3. grants admin consent
      4. creates a client secret
      5. fences the app to one mailbox with an Exchange Application Access Policy
      6. writes tenant/client/secret to a 0600 file for the WordPress side

    The secret is written to that file and never printed to the console.

    You will be asked to sign in twice: once for Microsoft Graph (steps 1-4) and once for
    Exchange Online (step 5). Sign in as a Global Administrator both times.

.EXAMPLE
    pwsh -File New-GraphMailerApp.ps1 -Mailbox shop@example.com
    pwsh -File New-GraphMailerApp.ps1 -Mailbox shop@example.com -Apply
#>

[CmdletBinding()]
param(
    [string] $DisplayName = 'WordPress Graph Mailer',
    [Parameter(Mandatory)] [string] $Mailbox,   # e.g. shop@example.com
    [string] $OutFile     = "$HOME/graph-mailer-credentials.json",
    [int]    $SecretYears = 2,
    [switch] $Apply
)

$ErrorActionPreference = 'Stop'

function Say([string]$Text, [string]$Colour = 'Gray') { Write-Host $Text -ForegroundColor $Colour }
function Step([string]$Text) { Write-Host "`n$Text" -ForegroundColor Cyan }

$GraphAppId = '00000003-0000-0000-c000-000000000000'   # Microsoft Graph, same in every tenant

if (-not $Apply) {
    Say @"
PREVIEW — this script would:

  1. Register an app called '$DisplayName' (single tenant, no redirect URI)
  2. Add Microsoft Graph 'Mail.Send' as an APPLICATION permission
  3. Grant admin consent for it
  4. Create a client secret valid for $SecretYears years
  5. Create an Exchange Application Access Policy limiting the app to $Mailbox ONLY
  6. Write tenant id / client id / secret to $OutFile (permissions 0600)

Nothing has been changed. Re-run with -Apply to do it:

  pwsh -File `$HOME/Downloads/New-GraphMailerApp.ps1 -Apply

"@ Yellow
    return
}

# --- modules ------------------------------------------------------------
Step '0/6  Checking modules'
foreach ($m in 'Microsoft.Graph.Applications', 'ExchangeOnlineManagement') {
    if (Get-Module -ListAvailable -Name $m) {
        Say "  $m present"
    } else {
        Say "  installing $m (current user only)..." Yellow
        Install-Module -Name $m -Scope CurrentUser -Force -AllowClobber
    }
}

Import-Module Microsoft.Graph.Applications -ErrorAction Stop

# --- 1. register --------------------------------------------------------
Step '1/6  Signing in to Microsoft Graph'
Connect-MgGraph -Scopes 'Application.ReadWrite.All', 'AppRoleAssignment.ReadWrite.All' -NoWelcome
$context = Get-MgContext
Say "  signed in as $($context.Account)  |  tenant $($context.TenantId)" Green

# Resolve the Mail.Send application role from the directory rather than hardcoding a
# GUID, so this cannot silently target the wrong permission.
$graphSp = Get-MgServicePrincipal -Filter "appId eq '$GraphAppId'"
$role = $graphSp.AppRoles |
        Where-Object { $_.Value -eq 'Mail.Send' -and $_.AllowedMemberTypes -contains 'Application' }

if (-not $role) { throw 'Could not find the Mail.Send application role on Microsoft Graph.' }
Say "  Mail.Send (Application) role id: $($role.Id)"

$existing = Get-MgApplication -Filter "displayName eq '$DisplayName'" -ErrorAction SilentlyContinue
if ($existing) {
    throw "An app called '$DisplayName' already exists (appId $($existing.AppId)). Delete it or pass -DisplayName something else."
}

Step "2/6  Registering '$DisplayName'"
$app = New-MgApplication -DisplayName $DisplayName -SignInAudience 'AzureADMyOrg' -RequiredResourceAccess @(
    @{
        ResourceAppId  = $GraphAppId
        ResourceAccess = @(@{ Id = $role.Id; Type = 'Role' })
    }
)
Say "  application (client) id: $($app.AppId)" Green

# --- 3. consent ---------------------------------------------------------
Step '3/6  Granting admin consent'
$sp = New-MgServicePrincipal -AppId $app.AppId
Start-Sleep -Seconds 5   # the service principal is not always immediately assignable

New-MgServicePrincipalAppRoleAssignment `
    -ServicePrincipalId $sp.Id `
    -PrincipalId $sp.Id `
    -ResourceId $graphSp.Id `
    -AppRoleId $role.Id | Out-Null
Say '  consented' Green

# --- 4. secret ----------------------------------------------------------
Step '4/6  Creating a client secret'
$cred = Add-MgApplicationPassword -ApplicationId $app.Id -PasswordCredential @{
    DisplayName = 'wordpress'
    EndDateTime = (Get-Date).AddYears($SecretYears)
}
Say "  created, expires $($cred.EndDateTime.ToString('yyyy-MM-dd'))  (value not shown - it goes to the file)" Green

# --- 5. fence to one mailbox -------------------------------------------
Step '5/6  Restricting the app to a single mailbox'
Import-Module ExchangeOnlineManagement -ErrorAction Stop
if (-not (Get-ConnectionInformation -ErrorAction SilentlyContinue)) {
    Say '  signing in to Exchange Online...' Yellow
    Connect-ExchangeOnline -ShowBanner:$false
}

$box = Get-Mailbox -Identity $Mailbox -ErrorAction SilentlyContinue
if (-not $box) { throw "Mailbox '$Mailbox' not found." }

New-ApplicationAccessPolicy `
    -AppId $app.AppId `
    -PolicyScopeGroupId $Mailbox `
    -AccessRight RestrictAccess `
    -Description "WordPress mailer - $Mailbox only" | Out-Null
Say "  policy created for $Mailbox" Green

Say '  verifying...'
$granted = Test-ApplicationAccessPolicy -Identity $Mailbox -AppId $app.AppId
Say "    $Mailbox -> $($granted.AccessCheckResult)" $(if ($granted.AccessCheckResult -eq 'Granted') { 'Green' } else { 'Yellow' })

$other = Get-Mailbox -ResultSize 10 |
         Where-Object { $_.PrimarySmtpAddress -ne $box.PrimarySmtpAddress } |
         Select-Object -First 1
if ($other) {
    # PrimarySmtpAddress is an SmtpAddress object, not a string; passing it unconverted
    # makes Test-ApplicationAccessPolicy fail with "Unrecognized Guid format".
    $otherAddress = [string] $other.PrimarySmtpAddress
    try {
        $denied = Test-ApplicationAccessPolicy -Identity $otherAddress -AppId $app.AppId
        $colour = if ($denied.AccessCheckResult -eq 'Denied') { 'Green' } else { 'Red' }
        Say "    $otherAddress -> $($denied.AccessCheckResult)  (expected Denied)" $colour
    } catch {
        # Never let a verification nicety destroy the run: the secret is still unsaved
        # at this point and cannot be retrieved again.
        Say "    could not verify against $otherAddress : $($_.Exception.Message)" Yellow
    }
}

# --- 6. hand off --------------------------------------------------------
Step '6/6  Writing credentials'
[ordered]@{
    tenant_id     = $context.TenantId
    client_id     = $app.AppId
    client_secret = $cred.SecretText
    from_address  = $Mailbox
    app_object_id = $app.Id
    created       = (Get-Date).ToString('s')
} | ConvertTo-Json | Set-Content -Path $OutFile -Encoding utf8

if ($IsMacOS -or $IsLinux) { chmod 600 $OutFile }

Say "  written to $OutFile (readable only by you)" Green

Say @"

Done.

  Application (client) id : $($app.AppId)
  Tenant id               : $($context.TenantId)
  Sends as                : $Mailbox
  Secret                  : in $OutFile - do not paste it into chat

Access policy changes can take up to 30 minutes to take effect, so an immediate
test send may fail with ErrorAccessDenied. That is expected; retry shortly.

"@ Green
