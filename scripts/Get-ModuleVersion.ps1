#requires -Version 5.1
# Prints the newest installed version of a module, or exits 1 when it is not installed.
param([Parameter(Mandatory)][ValidatePattern('^[A-Za-z0-9.]+$')][string]$Name)
$module = Get-Module -ListAvailable -Name $Name | Sort-Object Version -Descending | Select-Object -First 1
if (-not $module) { exit 1 }
Write-Output $module.Version.ToString()
exit 0
