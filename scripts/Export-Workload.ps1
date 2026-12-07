#requires -Version 7.0
<#
.SYNOPSIS
Read-only export of Exchange Online / Defender for Office 365 or Teams configuration to JSON files.
Only Get- cmdlets are run. One file is written per cmdlet. Cmdlets the service does not offer this tenant
(an unlicensed feature) are listed in _export-skipped.json, cmdlets that fail are listed in
_export-issues.json, and the export continues either way.
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)][ValidateSet('Exchange', 'Teams')][string]$Workload,
    [Parameter(Mandatory)][string]$OutPath,
    [ValidateSet('Global', 'USGov', 'USGovDoD')][string]$Cloud = 'Global',
    # The tenant chosen in the app. The export stops if the account you sign in with belongs to another tenant.
    [Parameter(Mandatory)][guid]$TenantId
)
$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'
# This console exists so the Microsoft sign-in window has something to attach to. Output goes to the app.
try { $Host.UI.RawUI.WindowTitle = "M365 Baseline - $Workload sign-in helper (closes by itself)" } catch { }

$exchangeCommands = @(
    'Get-OrganizationConfig', 'Get-AcceptedDomain', 'Get-RemoteDomain', 'Get-TransportConfig', 'Get-TransportRule',
    'Get-InboundConnector', 'Get-OutboundConnector', 'Get-SharingPolicy', 'Get-DkimSigningConfig', 'Get-AdminAuditLogConfig',
    'Get-ExternalInOutlook', 'Get-OwaMailboxPolicy', 'Get-MobileDeviceMailboxPolicy',
    'Get-AntiPhishPolicy', 'Get-AntiPhishRule', 'Get-HostedContentFilterPolicy', 'Get-HostedContentFilterRule',
    'Get-HostedOutboundSpamFilterPolicy', 'Get-HostedOutboundSpamFilterRule', 'Get-HostedConnectionFilterPolicy',
    'Get-MalwareFilterPolicy', 'Get-MalwareFilterRule', 'Get-SafeLinksPolicy', 'Get-SafeLinksRule',
    'Get-SafeAttachmentPolicy', 'Get-SafeAttachmentRule', 'Get-AtpPolicyForO365',
    'Get-EOPProtectionPolicyRule', 'Get-ATPProtectionPolicyRule', 'Get-QuarantinePolicy'
)
$teamsCommands = @(
    'Get-CsTenantFederationConfiguration', 'Get-CsTeamsClientConfiguration', 'Get-CsTeamsMeetingConfiguration',
    'Get-CsTeamsMeetingPolicy', 'Get-CsTeamsMeetingBroadcastPolicy', 'Get-CsTeamsMessagingPolicy', 'Get-CsTeamsCallingPolicy',
    'Get-CsTeamsChannelsPolicy', 'Get-CsTeamsAppPermissionPolicy', 'Get-CsTeamsAppSetupPolicy', 'Get-CsExternalAccessPolicy',
    'Get-CsTeamsGuestMeetingConfiguration', 'Get-CsTeamsGuestMessagingConfiguration', 'Get-CsTeamsGuestCallingConfiguration'
)

$module = if ($Workload -eq 'Exchange') { 'ExchangeOnlineManagement' } else { 'MicrosoftTeams' }
if (-not (Get-Module -ListAvailable -Name $module)) {
    Write-Output "The $module PowerShell module is not installed for PowerShell 7. Install it with: Install-Module $module -Scope CurrentUser"
    exit 3
}
Import-Module $module
# Say which copy of the module was loaded, and use it only if Microsoft signed it.
. (Join-Path $PSScriptRoot 'ModuleSignature.ps1')
try { Assert-ModuleSignature -Name $module -Microsoft }
catch {
    Write-Output $_.Exception.Message
    exit 5
}

$issues = [System.Collections.Generic.List[string]]::new()
$skipped = [System.Collections.Generic.List[string]]::new()
$connected = $false
try {
    Write-Output "Signing in to $Workload. Complete the sign-in window if one opens."
    if ($Workload -eq 'Exchange') {
        $environment = @{ Global = 'O365Default'; USGov = 'O365USGovGCCHigh'; USGovDoD = 'O365USGovDoD' }[$Cloud]
        Connect-ExchangeOnline -ShowBanner:$false -ExchangeEnvironmentName $environment
        $connected = $true
        $signedInTenant = (Get-ConnectionInformation | Select-Object -First 1).TenantID
        $commands = $exchangeCommands
    } else {
        $environment = @{ USGov = 'TeamsGCCH'; USGovDoD = 'TeamsDOD' }[$Cloud]
        $connection = if ($environment) { Connect-MicrosoftTeams -TenantId $TenantId -TeamsEnvironmentName $environment } else { Connect-MicrosoftTeams -TenantId $TenantId }
        $connected = $true
        $signedInTenant = $connection.TenantId
        $commands = $teamsCommands
    }
    $parsedTenant = [guid]::Empty
    if (-not [guid]::TryParse([string]$signedInTenant, [ref]$parsedTenant) -or $parsedTenant -ne $TenantId) {
        throw "The $Workload sign-in is for tenant '$signedInTenant', not the tenant selected in the app ($TenantId). Nothing was exported."
    }
    foreach ($command in $commands) {
        # The service only offers the cmdlets for features the tenant has. A missing one (for example the
        # Safe Links and Safe Attachments cmdlets without Defender for Office 365) is a skip, not a failure.
        if (-not (Get-Command $command -ErrorAction SilentlyContinue)) {
            $skipped.Add("${command}: skipped, not available in this tenant. $Workload does not offer this cmdlet to this tenant or account, which normally means the feature is not licensed.")
            Write-Output "Not available: $command"
            continue
        }
        try {
            $data = @(& $command -ErrorAction Stop)
            $file = Join-Path $OutPath (($command -replace '^Get-', '') + '.json')
            ConvertTo-Json -InputObject $data -Depth 8 | Set-Content -LiteralPath $file -Encoding utf8NoBOM
            Write-Output "Exported $command ($($data.Count))"
        } catch {
            $issues.Add("${command}: not exported. $($_.Exception.Message)")
            Write-Output "Skipped $command"
        }
    }
} catch {
    $issues.Add("${Workload}: sign-in or export failed. $($_.Exception.Message)")
    Write-Output "Failed: $($_.Exception.Message)"
} finally {
    if ($connected) {
        try { if ($Workload -eq 'Exchange') { Disconnect-ExchangeOnline -Confirm:$false } else { Disconnect-MicrosoftTeams | Out-Null } } catch { }
    }
    ConvertTo-Json -InputObject ([string[]]$issues) | Set-Content -LiteralPath (Join-Path $OutPath '_export-issues.json') -Encoding utf8NoBOM
    ConvertTo-Json -InputObject ([string[]]$skipped) | Set-Content -LiteralPath (Join-Path $OutPath '_export-skipped.json') -Encoding utf8NoBOM
}
exit 0
