#requires -Version 5.1
<#
.SYNOPSIS
    Builds the customer installer: tests, a self-contained copy of the app, then the MSI.
.DESCRIPTION
    Output goes to dist\: the MSI, its SHA-256 hash, and dist\app (the files inside the MSI).
    The app copy includes .NET, so the customer installs nothing else to start it.
    Needs the .NET 10 SDK. The WiX Toolset is restored from NuGet by the installer project.
.PARAMETER Manufacturer
    Publisher name shown in Windows "Installed apps". Defaults to the value in Directory.Build.props.
.PARAMETER SkipTests
    Build the installer without running the tests first.
.EXAMPLE
    ./build/Build-Installer.ps1 -Manufacturer "Contoso Ltd"
.EXAMPLE
    ./build/Build-Installer.ps1 -Manufacturer "Contoso Ltd" -CertificateThumbprint 0123456789ABCDEF0123456789ABCDEF01234567
#>
[CmdletBinding()]
param(
    [ValidatePattern('^[^;"<>]{1,60}$')][string]$Manufacturer,
    # Thumbprint of a code-signing certificate in your Windows certificate store (Current User or Local Machine,
    # "Personal"). When given, the bundled scripts, the app's own EXE and DLLs and the MSI are all signed.
    [ValidatePattern('^[0-9A-Fa-f ]{40,59}$')][string]$CertificateThumbprint,
    # Sign with Azure Artifact Signing instead, using the account and certificate profile in build\signing.json.
    # Sign in first with "az login" as an account that has the Artifact Signing Certificate Profile Signer role.
    # Needs the Windows SDK's signtool.exe and the Artifact Signing Client Tools
    # (winget install -e --id Microsoft.Azure.ArtifactSigningClientTools).
    [switch]$ArtifactSigning,
    # Proves when the signature was made, so it stays valid after the certificate expires. Leave empty to skip.
    [string]$TimestampServer = 'http://timestamp.digicert.com',
    [switch]$SkipTests
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$certificate = $null
if ($CertificateThumbprint) {
    $thumbprint = $CertificateThumbprint -replace ' ', ''
    $certificate = Get-ChildItem Cert:\CurrentUser\My, Cert:\LocalMachine\My -CodeSigningCert | Where-Object Thumbprint -eq $thumbprint | Select-Object -First 1
    if (-not $certificate) { throw "No code-signing certificate with thumbprint $thumbprint is in the Personal store of this user or this computer. List the ones that are with: Get-ChildItem Cert:\CurrentUser\My, Cert:\LocalMachine\My -CodeSigningCert" }
    if (-not $certificate.HasPrivateKey) { throw "The certificate '$($certificate.Subject)' has no private key on this computer, so it cannot sign." }
    if ($certificate.NotAfter -lt (Get-Date)) { throw "The certificate '$($certificate.Subject)' expired on $($certificate.NotAfter.ToString('yyyy-MM-dd'))." }
    Write-Host "Signing as: $($certificate.Subject) (issued by $($certificate.Issuer))"
}

$signtool = $null
if ($ArtifactSigning) {
    if ($CertificateThumbprint) { throw 'Use -ArtifactSigning or -CertificateThumbprint, not both.' }
    # The Artifact Signing dlib is x64, so it needs the x64 signtool.
    $signtool = Get-ChildItem "${env:ProgramFiles(x86)}\Windows Kits\10\bin\*\x64\signtool.exe" -ErrorAction SilentlyContinue |
        Sort-Object { [version]$_.Directory.Parent.Name } | Select-Object -Last 1 -ExpandProperty FullName
    if (-not $signtool) { throw 'signtool.exe was not found. Install the Windows SDK signing tools.' }
    $dlib = @(
        "$env:LOCALAPPDATA\Microsoft\MicrosoftArtifactSigningClientTools\Azure.CodeSigning.Dlib.dll",
        "$env:LOCALAPPDATA\Microsoft\MicrosoftTrustedSigningClientTools\Azure.CodeSigning.Dlib.dll"
    ) | Where-Object { Test-Path $_ } | Select-Object -First 1
    if (-not $dlib) { throw 'Artifact Signing Client Tools were not found. Run: winget install -e --id Microsoft.Azure.ArtifactSigningClientTools' }
    $signArguments = '/fd', 'SHA256', '/tr', 'http://timestamp.acs.microsoft.com', '/td', 'SHA256', '/dlib', $dlib, '/dmdf', (Join-Path $PSScriptRoot 'signing.json')
    Write-Host 'Signing with Azure Artifact Signing.'
}
$signing = $certificate -or $ArtifactSigning

function Add-Signature([string[]]$Path) {
    if ($ArtifactSigning) {
        & $signtool sign /q @signArguments @Path
        if ($LASTEXITCODE -ne 0) { throw "Artifact Signing failed (signtool exit code $LASTEXITCODE). Check that 'az login' is current and the account has the Artifact Signing Certificate Profile Signer role." }
        foreach ($file in $Path) {
            $check = Get-AuthenticodeSignature $file
            if ($check.Status -ne 'Valid') { throw "$file is not validly signed after signing ($($check.Status))." }
        }
        return
    }
    foreach ($file in $Path) {
        $arguments = @{ FilePath = $file; Certificate = $certificate; HashAlgorithm = 'SHA256'; IncludeChain = 'NotRoot' }
        if ($TimestampServer) { $arguments.TimestampServer = $TimestampServer }
        $result = Set-AuthenticodeSignature @arguments
        if ($result.Status -ne 'Valid') { throw "Signing failed for $file`: $($result.Status) $($result.StatusMessage)" }
    }
}

$root = Split-Path -Parent $PSScriptRoot
$dist = Join-Path $root 'dist'
$app = Join-Path $dist 'app'
$properties = @()
if ($Manufacturer) { $properties += "-p:Company=$Manufacturer" }

function Invoke-Step([string]$Name, [scriptblock]$Action) {
    Write-Host "== $Name" -ForegroundColor Cyan
    & $Action
    if ($LASTEXITCODE -ne 0) { throw "$Name failed (exit code $LASTEXITCODE)." }
}

if (-not $SkipTests) {
    Invoke-Step 'Test' { dotnet test (Join-Path $root 'M365Baseline.sln') -c Release --nologo -v quiet }
}

# Empty the folder rather than remove it: a shell or Explorer window open in it would block the removal.
if (Test-Path $dist) { Get-ChildItem $dist -Force | Remove-Item -Recurse -Force }

Invoke-Step 'Publish app' {
    dotnet publish (Join-Path $root 'src\M365Baseline.Desktop\M365Baseline.Desktop.csproj') -c Release -r win-x64 --self-contained true `
        -p:PublishSingleFile=false -p:DebugType=none -o $app --nologo -v quiet @properties
}

foreach ($required in 'M365Baseline.Desktop.exe', 'scripts\Export-Workload.ps1', 'scripts\Invoke-Scuba.ps1', 'scripts\New-AppRegistration.ps1', 'scripts\ModuleSignature.ps1') {
    if (-not (Test-Path (Join-Path $app $required))) { throw "The published app is missing $required." }
}

if ($signing) {
    Write-Host '== Sign app files' -ForegroundColor Cyan
    # The app's own files only. The .NET and Microsoft libraries beside them are already signed by Microsoft.
    Add-Signature (@(Get-ChildItem (Join-Path $app 'scripts') -Filter '*.ps1') + @(Get-ChildItem $app -Filter 'M365Baseline.*' | Where-Object Extension -in '.exe', '.dll')).FullName
}

# The installer project also builds its custom action (installer\InstallerActions), which is embedded in the MSI and
# so covered by the MSI's signature below.
Invoke-Step 'Build installer' {
    dotnet build (Join-Path $root 'installer\M365Baseline.Installer.wixproj') -c Release "-p:PublishDir=$app\" "-p:OutputPath=$dist\" --nologo -v quiet @properties
}

$msi = Get-ChildItem $dist -Filter '*.msi' | Select-Object -First 1
if (-not $msi) { throw 'No MSI was produced.' }
if ($signing) {
    Write-Host '== Sign installer' -ForegroundColor Cyan
    Add-Signature $msi.FullName
}
$hash = (Get-FileHash $msi.FullName -Algorithm SHA256).Hash
Set-Content -Path "$($msi.FullName).sha256" -Value "$hash  $($msi.Name)" -Encoding ascii
Get-ChildItem $dist -Filter '*.wixpdb' | Remove-Item -Force
Copy-Item (Join-Path $root 'README.md'), (Join-Path $root 'CHANGELOG.md'), (Join-Path $root 'THIRD-PARTY-NOTICES.txt'), (Join-Path $root 'installer\License.rtf') -Destination $dist

# The source this installer was built from, for a customer's security review. Only the kinds of file the source is
# made of are taken, so a key, certificate or settings file left in the tree can never ship; build\ contributes only
# this script (its signing.json names the signing account). Everything needed to rebuild the app unsigned is included.
Write-Host '== Package source' -ForegroundColor Cyan
$version = ([xml](Get-Content (Join-Path $root 'Directory.Build.props'))).Project.PropertyGroup.Version
$sourceZip = Join-Path $dist "M365BaselineWorkbench-$version-source.zip"
$sourceStage = Join-Path $dist 'source'
$sourceExtensions = '.cs', '.csproj', '.wixproj', '.wxs', '.xaml', '.ps1', '.rtf', '.ico', '.config'
$sourceFiles = @(Get-ChildItem $root -File | Where-Object Name -in 'M365Baseline.sln', 'Directory.Build.props', 'README.md', 'CHANGELOG.md', 'THIRD-PARTY-NOTICES.txt', '.gitignore') +
    @('src', 'scripts', 'tests', 'installer' | ForEach-Object { Get-ChildItem (Join-Path $root $_) -Recurse -File } |
        Where-Object { $_.FullName -notmatch '\\(bin|obj|TestResults)\\' -and $_.Extension -in $sourceExtensions }) +
    @(Get-Item (Join-Path $PSScriptRoot 'Build-Installer.ps1'))
foreach ($file in $sourceFiles) {
    $target = Join-Path $sourceStage $file.FullName.Substring($root.Length + 1)
    New-Item -ItemType Directory -Path (Split-Path $target -Parent) -Force | Out-Null
    Copy-Item $file.FullName $target
}
Compress-Archive -Path (Join-Path $sourceStage '*') -DestinationPath $sourceZip -CompressionLevel Optimal
Remove-Item $sourceStage -Recurse -Force
$sourceHash = (Get-FileHash $sourceZip -Algorithm SHA256).Hash
Set-Content -Path "$sourceZip.sha256" -Value "$sourceHash  $(Split-Path $sourceZip -Leaf)" -Encoding ascii
Write-Host "Source:    $sourceZip ($($sourceFiles.Count) files)"

$signature = Get-AuthenticodeSignature $msi.FullName
Write-Host ''
Write-Host "Installer: $($msi.FullName) ($([math]::Round($msi.Length / 1MB, 1)) MB)"
Write-Host "SHA-256:   $hash"
if ($signature.Status -eq 'Valid') {
    Write-Host "Signed by: $($signature.SignerCertificate.Subject)"
} else {
    Write-Warning 'The installer is not code-signed. Windows SmartScreen will warn the customer, and a script policy of AllSigned will block the bundled scripts. Run again with -ArtifactSigning (or -CertificateThumbprint) to sign the scripts, the app and the MSI.'
}
