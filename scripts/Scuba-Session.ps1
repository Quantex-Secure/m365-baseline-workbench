#requires -Version 5.1
<#
.SYNOPSIS
Keeps one ScubaGear session open for M365 Baseline Workbench, so sign-ins are reused between comparisons.

.DESCRIPTION
Reads one JSON request per line from standard input: { "products": [...], "environment": "...", "outPath": "..." }.
Runs Invoke-SCuBA for it and then writes the line ##M365BASELINE-DONE <marker> <exit code>##.

The first run for a set of products signs in (one prompt per product). The session is kept
(-DisconnectOnExit:$false), and a later run for products already signed in passes -LogIn $false so
ScubaGear reuses those sign-ins. ScubaGear documents that the Security Suite may ask again regardless.
Everything is disconnected when this process ends.
#>
param(
    # Chosen by the app for this session. Only the end-of-run line carries it, so ScubaGear's output cannot pose as that line.
    [Parameter(Mandatory)][ValidatePattern('^[0-9A-F]{32}$')][string]$Marker
)
$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'
# This console exists so the Microsoft sign-in windows have something to attach to. Output goes to the app.
try { $Host.UI.RawUI.WindowTitle = 'M365 Baseline - ScubaGear session (keep open to stay signed in)' } catch { }

$allowedProducts = 'aad', 'securitysuite', 'exo', 'sharepoint', 'teams', 'powerplatform', 'powerbi'
$allowedEnvironments = 'commercial', 'gcc', 'gcchigh', 'dod'
$signedInEnvironment = $null
$signedInProducts = @()
$moduleLoaded = $false
. (Join-Path $PSScriptRoot 'ModuleSignature.ps1')

while ($true) {
    $line = [Console]::In.ReadLine()
    if ($null -eq $line) { break }
    if ([string]::IsNullOrWhiteSpace($line)) { continue }
    $code = 1
    try {
        $request = $line | ConvertFrom-Json
        $products = @($request.products | ForEach-Object { [string]$_ })
        $environment = [string]$request.environment
        $outPath = [string]$request.outPath
        if ($products.Count -eq 0 -or @($products | Where-Object { $allowedProducts -notcontains $_ }).Count -gt 0 -or
            $allowedEnvironments -notcontains $environment -or [string]::IsNullOrWhiteSpace($outPath)) {
            Write-Output 'The request was not valid.'
            $code = 2
        } elseif (-not $moduleLoaded -and -not (Get-Module -ListAvailable -Name ScubaGear)) {
            Write-Output 'ScubaGear is not installed for Windows PowerShell 5.1. In a Windows PowerShell window run: Install-Module -Name ScubaGear, then Install-ScubaDependencies'
            $code = 3
        } else {
            if (-not $moduleLoaded) {
                Import-Module ScubaGear
                # Say which copy of the module was loaded; refuse one changed since it was signed, and warn about an unsigned one.
                Assert-ModuleSignature -Name ScubaGear
                $moduleLoaded = $true
            }
            if ($signedInEnvironment -and $signedInEnvironment -ne $environment) {
                Write-Output 'Tenant type changed; signing out of the earlier session first.'
                try { Disconnect-SCuBATenant } catch { }
                $signedInProducts = @()
            }
            $reuse = $signedInProducts.Count -gt 0 -and @($products | Where-Object { $signedInProducts -notcontains $_ }).Count -eq 0
            if ($reuse) { Write-Output "Reusing the earlier sign-in for: $($products -join ', ')." }
            else { Write-Output "Signing in for: $($products -join ', ') ($environment). Complete each sign-in window that opens." }
            Invoke-SCuBA -ProductNames $products -M365Environment $environment -OutPath $outPath -Quiet -LogIn (-not $reuse) -DisconnectOnExit:$false
            $signedInEnvironment = $environment
            $signedInProducts = @($signedInProducts + $products | Sort-Object -Unique)
            Write-Output 'ScubaGear finished.'
            $code = 0
        }
    } catch {
        Write-Output "ScubaGear failed: $($_.Exception.Message)"
        # After a failure the state of the sign-ins is unknown, so the next run signs in again.
        $signedInProducts = @()
        $code = 1
    }
    Write-Output "##M365BASELINE-DONE $Marker $code##"
}
if ($moduleLoaded) { try { Disconnect-SCuBATenant } catch { } }
