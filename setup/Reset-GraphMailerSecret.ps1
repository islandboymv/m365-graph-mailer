<#
.SYNOPSIS
    Issue a fresh client secret for an existing Graph Mailer app and write the
    credentials file.

.DESCRIPTION
    Recovery for a run that created the app but lost the secret (Entra returns a secret
    value exactly once). Safe to re-run: it removes previous secrets named 'wordpress'
    before issuing a new one, so orphaned credentials do not pile up.

    Does not touch the app registration, its permissions, or the access policy.

.EXAMPLE
    pwsh -File Reset-GraphMailerSecret.ps1 -AppId <application-id> -Mailbox shop@example.com
#>

[CmdletBinding()]
param(
    [Parameter(Mandatory)] [string] $AppId,     # Application (client) ID
    [Parameter(Mandatory)] [string] $Mailbox,   # e.g. shop@example.com
    [string] $OutFile     = "$HOME/graph-mailer-credentials.json",
    [string] $SecretName  = 'wordpress',
    [int]    $SecretYears = 2
)

$ErrorActionPreference = 'Stop'

function Say([string]$Text, [string]$Colour = 'Gray') { Write-Host $Text -ForegroundColor $Colour }
function Step([string]$Text) { Write-Host "`n$Text" -ForegroundColor Cyan }

Import-Module Microsoft.Graph.Applications -ErrorAction Stop

Step '1/4  Signing in to Microsoft Graph'
Connect-MgGraph -Scopes 'Application.ReadWrite.All' -NoWelcome
$context = Get-MgContext
Say "  signed in as $($context.Account)  |  tenant $($context.TenantId)" Green

Step '2/4  Locating the application'
$app = Get-MgApplication -Filter "appId eq '$AppId'"
if (-not $app) { throw "No application with appId $AppId in this tenant." }
Say "  $($app.DisplayName)  (object id $($app.Id))" Green

# Confirm the permission survived from the earlier run.
$hasMailSend = $app.RequiredResourceAccess |
               Where-Object { $_.ResourceAppId -eq '00000003-0000-0000-c000-000000000000' } |
               ForEach-Object { $_.ResourceAccess } |
               Where-Object { $_.Type -eq 'Role' }
Say "  application permissions present: $(if ($hasMailSend) { 'yes' } else { 'NO - re-check consent' })" $(if ($hasMailSend) { 'Green' } else { 'Red' })

Step '3/4  Replacing the client secret'
$stale = $app.PasswordCredentials | Where-Object { $_.DisplayName -eq $SecretName }
foreach ($old in $stale) {
    Remove-MgApplicationPassword -ApplicationId $app.Id -KeyId $old.KeyId
    Say "  removed orphaned secret from $($old.StartDateTime.ToString('yyyy-MM-dd'))" Yellow
}

$cred = Add-MgApplicationPassword -ApplicationId $app.Id -PasswordCredential @{
    DisplayName = $SecretName
    EndDateTime = (Get-Date).AddYears($SecretYears)
}
Say "  new secret created, expires $($cred.EndDateTime.ToString('yyyy-MM-dd'))" Green

Step '4/4  Writing credentials'
[ordered]@{
    tenant_id     = $context.TenantId
    client_id     = $AppId
    client_secret = $cred.SecretText
    from_address  = $Mailbox
    app_object_id = $app.Id
    created       = (Get-Date).ToString('s')
} | ConvertTo-Json | Set-Content -Path $OutFile -Encoding utf8

if ($IsMacOS -or $IsLinux) { chmod 600 $OutFile }
Say "  written to $OutFile (readable only by you)" Green

Say "`nDone. The secret is in the file, not on screen.`n" Green
