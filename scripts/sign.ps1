<#
.SYNOPSIS
  Authenticode-signs Rubix Forensics Windows EXEs with Azure Artifact Signing.

  Microsoft holds the key and issues a short-lived (3-day) publicly trusted
  certificate per request, so a signature MUST be timestamped to stay valid.
  Signs via SignTool + the Artifact Signing dlib (DefaultAzureCredential;
  an `az login` session is enough).

.NOTES
  Prerequisites:
    winget install -e --id Microsoft.Azure.ArtifactSigningClientTools
    Windows SDK SignTool 10.0.22621+ (the 20348 SDK is NOT supported by the dlib)
    Role: Artifact Signing Certificate Profile Signer on the account/profile

  electron-builder calls this through scripts/win-sign.js for the unpacked app
  exe, elevate.exe, the NSIS installer and the portable exe. You can also point
  it at already-built files in dist/.

.EXAMPLE
  .\scripts\sign.ps1 -Path .\dist\Rubix-Forensics-1.0.3-setup.exe
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)]
    [Alias('Exe')]
    [string[]]$Path,

    [string]$AccountName = $(if ($env:RUBIX_SIGN_ACCOUNT) { $env:RUBIX_SIGN_ACCOUNT } else { $null }),
    [string]$ProfileName = $(if ($env:RUBIX_SIGN_PROFILE) { $env:RUBIX_SIGN_PROFILE } else { $null }),
    [string]$Endpoint = $(if ($env:RUBIX_SIGN_ENDPOINT) { $env:RUBIX_SIGN_ENDPOINT } else { 'https://eus.codesigning.azure.net' }),
    [string]$Dlib,
    [string]$SignTool,
    [string]$Timestamp = 'http://timestamp.acs.microsoft.com',
    [string]$Description = 'Rubix Forensics',
    [string]$DescriptionUrl = 'https://hub.rubixtechnology.com',
    [switch]$AllowUntrusted
)

$ErrorActionPreference = 'Stop'

if (-not $AccountName -or -not $ProfileName) {
    throw 'Set RUBIX_SIGN_ACCOUNT and RUBIX_SIGN_PROFILE (or pass -AccountName and -ProfileName) to your Azure Artifact Signing account and certificate profile.'
}

# Wrap in @() — a one-item foreach unwraps to a string, and splatting a string
# feeds SignTool one character at a time ("File not found: D", ":", "\" ...).
$files = @(foreach ($p in $Path) {
    if (-not (Test-Path -LiteralPath $p)) { throw "File not found: $p" }
    (Resolve-Path -LiteralPath $p).Path
})
if ($files.Count -eq 0) { throw 'No files to sign.' }

function Resolve-SignTool {
    param([string]$Explicit)
    if ($Explicit) {
        if (-not (Test-Path -LiteralPath $Explicit)) { throw "SignTool not found: $Explicit" }
        return $Explicit
    }
    # Highest-versioned x64 SignTool from the installed Windows SDKs. The 20348 SDK
    # is incompatible with the Artifact Signing dlib, so it is excluded.
    $found = Get-ChildItem 'C:\Program Files (x86)\Windows Kits\10\bin' -Directory -ErrorAction SilentlyContinue |
        Where-Object { $_.Name -match '^10\.' -and $_.Name -notmatch '^10\.0\.20348' } |
        Sort-Object { [version]$_.Name } -Descending |
        ForEach-Object { Join-Path $_.FullName 'x64\signtool.exe' } |
        Where-Object { Test-Path $_ } |
        Select-Object -First 1
    if (-not $found) {
        throw 'SignTool (x64) was not found. Install the Windows SDK signing tools, or pass -SignTool <path>.'
    }
    return $found
}

function Resolve-Dlib {
    param([string]$Explicit)
    if ($Explicit) {
        if (-not (Test-Path -LiteralPath $Explicit)) { throw "Dlib not found: $Explicit" }
        return $Explicit
    }
    $roots = @(
        (Join-Path $env:LOCALAPPDATA 'Microsoft\MicrosoftArtifactSigningClientTools'),
        'C:\Program Files\Microsoft\MicrosoftArtifactSigningClientTools'
    )
    foreach ($r in $roots) {
        foreach ($rel in @('x64\Azure.CodeSigning.Dlib.dll', 'Azure.CodeSigning.Dlib.dll')) {
            $c = Join-Path $r $rel
            if (Test-Path $c) { return $c }
        }
    }
    throw 'Azure.CodeSigning.Dlib.dll was not found. Install it with: winget install -e --id Microsoft.Azure.ArtifactSigningClientTools'
}

$signtoolPath = Resolve-SignTool -Explicit $SignTool
$dlibPath     = Resolve-Dlib -Explicit $Dlib
$metadata     = Join-Path ([System.IO.Path]::GetTempPath()) "rubix-forensics-signing-$PID.json"
@{
    Endpoint               = $Endpoint
    CodeSigningAccountName = $AccountName
    CertificateProfileName = $ProfileName
} | ConvertTo-Json | Set-Content -LiteralPath $metadata -Encoding utf8

Write-Host "SignTool : $signtoolPath" -ForegroundColor DarkGray
Write-Host "Dlib     : $dlibPath" -ForegroundColor DarkGray
Write-Host "Endpoint : $Endpoint ($AccountName / $ProfileName)" -ForegroundColor DarkGray
foreach ($f in $files) { Write-Host "  Signing $f" -ForegroundColor DarkGray }

try {
    $signArgs = @(
        'sign', '/v', '/fd', 'SHA256',
        '/tr', $Timestamp, '/td', 'SHA256',
        '/d', $Description, '/du', $DescriptionUrl,
        '/dlib', $dlibPath, '/dmdf', $metadata
    ) + $files
    & $signtoolPath @signArgs
    if ($LASTEXITCODE -ne 0) { throw "SignTool failed (exit $LASTEXITCODE)." }
}
finally {
    Remove-Item -LiteralPath $metadata -Force -ErrorAction SilentlyContinue
}

$untrustedRoot = 'terminated in a root certificate which is not trusted'
foreach ($f in $files) {
    $sig = Get-AuthenticodeSignature -LiteralPath $f
    $onlyUntrusted = $AllowUntrusted -and $sig.SignerCertificate -and $sig.StatusMessage -match $untrustedRoot
    if ($sig.Status -ne 'Valid' -and -not $onlyUntrusted) {
        throw "Signature check failed for $f : $($sig.Status) - $($sig.StatusMessage)"
    }
    $colour = if ($sig.Status -eq 'Valid') { 'Green' } else { 'Yellow' }
    Write-Host ("{0,-8} {1}" -f $sig.Status, $f) -ForegroundColor $colour
    Write-Host ("         signer: {0}" -f $sig.SignerCertificate.Subject) -ForegroundColor DarkGray
    if (-not $sig.TimeStamperCertificate) {
        Write-Warning "No timestamp on $f - an Artifact Signing signature WILL break in 3 days without one."
    }
}
