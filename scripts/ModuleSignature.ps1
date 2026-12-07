#requires -Version 5.1
<#
.SYNOPSIS
Checks the signature of a PowerShell module that one of the bundled scripts has just loaded.

.DESCRIPTION
Dot-sourced by Export-Workload.ps1, Invoke-Scuba.ps1 and Scuba-Session.ps1; it defines one function and runs nothing.
The signature, not the folder, is what is checked: a module installed with Install-Module -Scope CurrentUser is as
validly signed as one installed for all users, while an unsigned copy can be placed in either.
#>

function Assert-ModuleSignature {
    <#
    .SYNOPSIS
    Says which copy of the module was loaded and refuses one that is not signed as expected.
    .PARAMETER Microsoft
    The module's root file must be validly signed by Microsoft Corporation. Without it, only a file changed since it
    was signed is refused, and one that is unsigned or cannot be verified is reported on a WARNING line.
    #>
    param(
        [Parameter(Mandatory)][string]$Name,
        [switch]$Microsoft
    )
    $loaded = Get-Module -Name $Name | Select-Object -First 1
    if (-not $loaded -or -not $loaded.Path) { throw "The $Name module did not load, so its signature could not be checked." }
    $check = Get-AuthenticodeSignature -LiteralPath $loaded.Path
    $status = [string]$check.Status
    $signer = if ($check.SignerCertificate) { $check.SignerCertificate.Subject } else { 'none' }
    Write-Output "Using $Name $($loaded.Version) from $($loaded.ModuleBase) (signature: $status; signer: $signer)."
    if ($status -eq 'HashMismatch') {
        throw "The $Name module at $($loaded.Path) has been changed since it was signed, so it was not used. Reinstall it with: Install-Module $Name -Force"
    }
    if ($Microsoft) {
        if ($status -ne 'Valid' -or $signer -notmatch '(^|,\s*)O=Microsoft Corporation(\s*,|$)') {
            throw "The $Name module at $($loaded.Path) is not validly signed by Microsoft (signature: $status; signer: $signer), so it was not used. Remove that copy, then reinstall the module with: Install-Module $Name -Force"
        }
    } elseif ($status -ne 'Valid') {
        Write-Output "WARNING: The $Name module at $($loaded.Path) is not validly signed (signature: $status). It was used anyway; check that it is the copy you installed."
    }
}
