# MSI-integrated local development setup; manual certificate options remain available.
[CmdletBinding(DefaultParameterSetName='Existing')]
param(
    [Parameter(Mandatory,ParameterSetName='Existing')][string]$CertificateThumbprint,
    [Parameter(Mandatory,ParameterSetName='Create')][switch]$CreateLocalCertificate,
    [Parameter(ParameterSetName='Create')][switch]$TrustLocalCertificate,
    [Parameter(Mandatory,ParameterSetName='Install')][switch]$Install,
    [Parameter(Mandatory,ParameterSetName='Uninstall')][switch]$Uninstall,
    [Parameter(ParameterSetName='Install')][Parameter(ParameterSetName='Uninstall')][string]$InstallRoot = (Join-Path $env:LOCALAPPDATA 'AgentOffice')
)
$ErrorActionPreference = 'Stop'
if ($Install -or $Uninstall) {
    Import-Module (Join-Path $PSScriptRoot 'OfficeJs-Installation.psm1') -Force
    $dataDirectory = Join-Path $env:LOCALAPPDATA 'AgentOffice'
    if ($Uninstall) { Uninstall-OfficeJsLocal $InstallRoot $dataDirectory; exit 0 }
    $state = Install-OfficeJsLocal $InstallRoot $dataDirectory
    if (-not $state.success) { Write-Error $state.error; exit 1 }
    exit 0
}
if ($CreateLocalCertificate) {
    $certificate = New-SelfSignedCertificate -DnsName 'localhost' -CertStoreLocation 'Cert:\CurrentUser\My' `
        -FriendlyName 'DnA Office localhost HTTPS' -NotAfter (Get-Date).AddYears(1) `
        -KeyAlgorithm RSA -KeyLength 2048 -KeyExportPolicy NonExportable -Type SSLServerAuthentication
    if ($TrustLocalCertificate) {
        $rootStore = [System.Security.Cryptography.X509Certificates.X509Store]::new('Root','CurrentUser')
        try {
            $rootStore.Open('ReadWrite')
            # Public certificate only; the private key remains non-exportable in My.
            $publicCertificate = [System.Security.Cryptography.X509Certificates.X509Certificate2]::new($certificate.RawData)
            $rootStore.Add($publicCertificate)
        } finally { $rootStore.Close() }
    }
} else {
    $CertificateThumbprint = $CertificateThumbprint.Replace(' ','')
    if ($CertificateThumbprint -notmatch '^[0-9a-fA-F]{40}$') { throw 'Invalid certificate thumbprint.' }
    $certificate = Get-Item -LiteralPath "Cert:\CurrentUser\My\$CertificateThumbprint"
}
if (-not $certificate.HasPrivateKey -or $certificate.NotAfter -le (Get-Date)) { throw 'Certificate needs a private key and must not be expired.' }
$dnsNames = @($certificate.DnsNameList | ForEach-Object { $_.Unicode })
if ($dnsNames -notcontains 'localhost') { throw 'The certificate must cover localhost.' }
$directory = Join-Path $env:LOCALAPPDATA 'AgentOffice'
New-Item -ItemType Directory -Path $directory -Force | Out-Null
[System.IO.File]::WriteAllText((Join-Path $directory 'officejs-certificate.txt'), $certificate.Thumbprint)
Write-Host "Configured certificate: $($certificate.Thumbprint)"
Write-Host 'Choose Office.js in DnA Office settings. Load officejs/manifest.xml (PowerPoint), manifest-excel.xml or manifest-word.xml through your approved Office add-in catalog.'
if ($CreateLocalCertificate -and -not $TrustLocalCertificate) { Write-Host 'Certificate trust has NOT been added. Have your administrator approve/trust the public certificate before use.' }
