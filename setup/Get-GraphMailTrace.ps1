<#
.SYNOPSIS
    Show what Exchange did with mail sent from the shop mailbox.

.DESCRIPTION
    Graph returning 202 only means "accepted for delivery". This asks Exchange what
    actually happened afterwards — Delivered, Failed, FilteredAsSpam — which is the
    only way to confirm delivery to a recipient whose inbox you cannot see.

    Read-only.

.EXAMPLE
    pwsh -File Get-GraphMailTrace.ps1 -Sender shop@example.com
    pwsh -File Get-GraphMailTrace.ps1 -Sender shop@example.com -Hours 24
#>

[CmdletBinding()]
param(
    [Parameter(Mandatory)] [string] $Sender,   # the sending mailbox
    [int]    $Hours  = 6
)

$ErrorActionPreference = 'Stop'

function Say([string]$Text, [string]$Colour = 'Gray') { Write-Host $Text -ForegroundColor $Colour }

Import-Module ExchangeOnlineManagement -ErrorAction Stop

if (-not (Get-ConnectionInformation -ErrorAction SilentlyContinue)) {
    Say 'Signing in to Exchange Online (a browser window will open)...' Cyan
    Connect-ExchangeOnline -ShowBanner:$false
}
Say "Connected as $((Get-ConnectionInformation | Select-Object -First 1).UserPrincipalName)`n" Green

$start = (Get-Date).AddHours(-$Hours)
$end   = (Get-Date).AddMinutes(5)

Say "Messages from $Sender in the last $Hours hour(s):`n" Cyan

# Get-MessageTrace is being retired in favour of Get-MessageTraceV2; use whichever exists.
$results = $null
if (Get-Command Get-MessageTraceV2 -ErrorAction SilentlyContinue) {
    $results = Get-MessageTraceV2 -SenderAddress $Sender -StartDate $start -EndDate $end -ErrorAction SilentlyContinue
} else {
    $results = Get-MessageTrace -SenderAddress $Sender -StartDate $start -EndDate $end -ErrorAction SilentlyContinue
}

if (-not $results) {
    Say '  Nothing found. Traces can lag a few minutes behind; try again shortly.' Yellow
    return
}

$results |
    Sort-Object Received |
    Select-Object @{ n = 'Time'; e = { $_.Received.ToString('HH:mm:ss') } },
                  RecipientAddress,
                  Status,
                  @{ n = 'Subject'; e = { if ($_.Subject.Length -gt 46) { $_.Subject.Substring(0, 43) + '...' } else { $_.Subject } } } |
    Format-Table -AutoSize | Out-String | Write-Host

Say 'Status meanings:' DarkGray
Say '  Delivered      handed to the recipient server' DarkGray
Say '  Failed         rejected - the detail explains why' DarkGray
Say '  FilteredAsSpam accepted, then binned - a DKIM/DMARC signal' DarkGray
Say '  Expanded/Pending  still in flight' DarkGray

$failed = $results | Where-Object { $_.Status -notin 'Delivered', 'Resolved' }
if ($failed) {
    Say "`nNon-delivered messages — detail:" Yellow
    foreach ($m in $failed) {
        Say "  $($m.RecipientAddress) : $($m.Status)"
        $detail = Get-MessageTraceDetail -MessageTraceId $m.MessageTraceId -RecipientAddress $m.RecipientAddress -ErrorAction SilentlyContinue
        $detail | Select-Object Event, Detail | Format-Table -AutoSize | Out-String | Write-Host
    }
}

Say ''
