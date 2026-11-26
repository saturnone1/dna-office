# Migration-only cleanup. Does not create certificates, catalogs, listeners or policy values.
param([string]$InstallRoot = (Join-Path $env:LOCALAPPDATA 'AgentOffice'))
$ErrorActionPreference = 'Stop'
function Get-LegacyRegistration([string]$Id) {
    $key = 'HKCU:\Software\Microsoft\Office\16.0\WEF\Developer'
    if (Test-Path -LiteralPath $key) { return (Get-Item -LiteralPath $key).GetValue($Id, $null) }
}
function Remove-LegacyRegistration([string]$Id) {
    Remove-ItemProperty -LiteralPath 'HKCU:\Software\Microsoft\Office\16.0\WEF\Developer' -Name $Id -ErrorAction Stop
}
function Get-LegacyCertificate([string]$Thumbprint) { Get-Item -LiteralPath "Cert:\CurrentUser\My\$Thumbprint" -ErrorAction SilentlyContinue }
function Remove-LegacyCertificate([string]$Thumbprint) {
    $store = [Security.Cryptography.X509Certificates.X509Store]::new('Root','CurrentUser')
    try {
        $store.Open('ReadWrite')
        foreach ($certificate in $store.Certificates.Find('FindByThumbprint', $Thumbprint, $false)) { $store.Remove($certificate) }
    } finally { $store.Close() }
    if (Test-Path -LiteralPath "Cert:\CurrentUser\My\$Thumbprint") { Remove-Item -LiteralPath "Cert:\CurrentUser\My\$Thumbprint" -Force }
}
function Invoke-LegacyWebCleanup([string]$Root, [string]$DataDirectory) {
    $statePath = Join-Path $DataDirectory 'officejs-installation.json'
    if (-not (Test-Path -LiteralPath $statePath)) { return }
    $state = Get-Content -LiteralPath $statePath -Raw | ConvertFrom-Json
    if (-not $state -or $state.schemaVersion -ne 1) { throw 'Unrecognized legacy installation ownership record; no cleanup performed.' }
    $entries = @(
        @{ id='4507a456-212a-4e17-a16a-91c60448883b'; file='manifest.xml'; owned=($state.registryOwned -eq $true); recorded=$state.manifest },
        @{ id='5507a456-212a-4e17-a16a-91c60448883b'; file='manifest-excel.xml' },
        @{ id='6507a456-212a-4e17-a16a-91c60448883b'; file='manifest-word.xml' }
    )
    foreach ($entry in $entries) {
        $expected = [IO.Path]::GetFullPath((Join-Path $Root ('ui\officejs\' + $entry.file)))
        if ($entry.id -ne '4507a456-212a-4e17-a16a-91c60448883b') {
            $records = @($state.registrations | Where-Object { $_.id -eq $entry.id -and $_.owned -eq $true -and $_.manifest -eq $expected })
            $entry.owned = $records.Count -gt 0
            $entry.recorded = $expected
        }
        if ($entry.owned -and $entry.recorded -eq $expected -and (Get-LegacyRegistration $entry.id) -eq $expected) { Remove-LegacyRegistration $entry.id }
    }
    $thumbprint = [string]$state.certificateThumbprint
    if ($state.certificateOwned -eq $true -and $thumbprint -match '^[a-fA-F0-9]{40}$') {
        $certificate = Get-LegacyCertificate $thumbprint
        if (-not $certificate -or $certificate.FriendlyName -eq 'DnA Office localhost HTTPS (installer)') {
            Remove-LegacyCertificate $thumbprint
            $pointer = Join-Path $DataDirectory 'officejs-certificate.txt'
            if ((Test-Path -LiteralPath $pointer) -and (Get-Content -LiteralPath $pointer -Raw).Trim() -eq $thumbprint) { Remove-Item -LiteralPath $pointer -Force }
        }
    }
    Remove-Item -LiteralPath $statePath -Force
}
if ($MyInvocation.InvocationName -ne '.') {
    try { Invoke-LegacyWebCleanup $InstallRoot (Join-Path $env:LOCALAPPDATA 'AgentOffice') }
    catch { Write-Error ('Legacy web add-in cleanup incomplete: ' + $_.Exception.Message); exit 1 }
}
