#requires -Version 5.1
<#
.SYNOPSIS
Runs CISA ScubaGear against the tenant you sign in to and writes its reports under OutPath.
ScubaGear only reads configuration. It requires Windows PowerShell 5.1.
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$OutPath,
    [Parameter(Mandatory)][string]$ProductNames,
    [ValidateSet('commercial', 'gcc', 'gcchigh', 'dod')][string]$M365Environment = 'commercial',
    # Optional: sign in as ScubaGear's service principal with a certificate from Cert:\CurrentUser\My. No prompts.
    # ScubaGear requires all three together.
    [string]$AppId,
    [ValidatePattern('^([0-9A-Fa-f]{40})?$')][string]$CertificateThumbprint,
    [ValidatePattern('^([A-Za-z0-9-]+(\.[A-Za-z0-9-]+)+)?$')][string]$Organization
)
$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'
# This console exists so the Microsoft sign-in windows have something to attach to. Output goes to the app.
try { $Host.UI.RawUI.WindowTitle = 'M365 Baseline - ScubaGear sign-in helper (closes by itself)' } catch { }
$allowed = 'aad', 'securitysuite', 'exo', 'sharepoint', 'teams', 'powerplatform', 'powerbi'
$products = @($ProductNames -split ',' | ForEach-Object { $_.Trim() } | Where-Object { $_ })
if ($products.Count -eq 0 -or @($products | Where-Object { $allowed -notcontains $_ }).Count -gt 0) {
    Write-Output 'Unknown product name.'
    exit 2
}
if (-not (Get-Module -ListAvailable -Name ScubaGear)) {
    Write-Output 'ScubaGear is not installed for Windows PowerShell 5.1. In a Windows PowerShell window run: Install-Module -Name ScubaGear -Scope CurrentUser, then Install-ScubaDependencies'
    exit 3
}
try {
    Import-Module ScubaGear
    # Say which copy of the module was loaded; refuse one changed since it was signed, and warn about an unsigned one.
    . (Join-Path $PSScriptRoot 'ModuleSignature.ps1')
    Assert-ModuleSignature -Name ScubaGear
    if ($AppId -or $CertificateThumbprint -or $Organization) {
        $appGuid = [guid]::Empty
        if (-not [guid]::TryParse($AppId, [ref]$appGuid) -or -not $CertificateThumbprint -or -not $Organization) {
            Write-Output 'Certificate sign-in needs the application ID, the certificate thumbprint and the organization together.'
            exit 2
        }
        if (-not (Test-Path -LiteralPath "Cert:\CurrentUser\My\$CertificateThumbprint")) {
            Write-Output "No certificate with thumbprint $CertificateThumbprint is in your personal certificate store (Cert:\CurrentUser\My). It must be installed for the Windows account running this app."
            exit 4
        }
        Write-Output "Running ScubaGear for: $($products -join ', ') as its service principal $appGuid in $Organization. No sign-in prompts are expected."
        Invoke-SCuBA -ProductNames $products -M365Environment $M365Environment -OutPath $OutPath -Quiet -AppID $appGuid.ToString() -CertificateThumbprint $CertificateThumbprint -Organization $Organization
        Write-Output 'ScubaGear finished.'
        exit 0
    }
    Write-Output "Running ScubaGear for: $($products -join ', ') ($M365Environment). Complete each sign-in window that opens."
    Invoke-SCuBA -ProductNames $products -M365Environment $M365Environment -OutPath $OutPath -Quiet
    Write-Output 'ScubaGear finished.'
    exit 0
} catch {
    Write-Output "ScubaGear failed: $($_.Exception.Message)"
    exit 1
}
