# Per-user local DEVELOPMENT registration, matching OfficeDev/Office-Addin-Scripts.
# Never writes Office policy keys or enables debugging globally.
$script:AddinId = '4507a456-212a-4e17-a16a-91c60448883b'
$script:DeveloperKey = 'HKCU:\Software\Microsoft\Office\16.0\WEF\Developer'
$script:CertificateName = 'DnA Office localhost HTTPS (installer)'

function Read-OfficeJsState([string]$Directory) {
    $file = Join-Path $Directory 'officejs-installation.json'
    if (Test-Path -LiteralPath $file) {
        return Get-Content -LiteralPath $file -Raw | ConvertFrom-Json
    }
    return [pscustomobject]@{ schemaVersion = 1; success = $false; registered = $false; registrationMode = 'local-development'; registryOwned = $false; certificateOwned = $false; certificateThumbprint = ''; manifest = ''; error = '' }
}
function Save-OfficeJsState([string]$Directory, $State) {
    New-Item -ItemType Directory -Path $Directory -Force | Out-Null
    $path = Join-Path $Directory 'officejs-installation.json'
    $temporary = "$path.$([guid]::NewGuid().ToString('N')).tmp"
    try {
        [IO.File]::WriteAllText($temporary, ($State | ConvertTo-Json -Depth 6), [Text.Encoding]::UTF8)
        Move-Item -LiteralPath $temporary -Destination $path -Force
    } finally { if (Test-Path -LiteralPath $temporary) { Remove-Item -LiteralPath $temporary -Force } }
}
function Get-OfficeJsRegistration([string]$Id = $script:AddinId) {
    if (-not (Test-Path -LiteralPath $script:DeveloperKey)) { return $null }
    return (Get-Item -LiteralPath $script:DeveloperKey).GetValue($Id, $null)
}
function Set-OfficeJsRegistration([string]$Manifest, [string]$Id = $script:AddinId) {
    # Registry New-Item -Force recreates an existing key and deletes ALL its values.
    # Keep the shared Office catalog intact when adding each application.
    if (-not (Test-Path -LiteralPath $script:DeveloperKey)) { New-Item -Path $script:DeveloperKey -Force | Out-Null }
    New-ItemProperty -LiteralPath $script:DeveloperKey -Name $Id -Value $Manifest -PropertyType String -Force | Out-Null
}
function Remove-OfficeJsRegistration([string]$Id = $script:AddinId) {
    Remove-ItemProperty -LiteralPath $script:DeveloperKey -Name $Id -ErrorAction Stop
}
function Get-OfficeJsCertificate([string]$Thumbprint) {
    if ($Thumbprint -notmatch '^[0-9a-fA-F]{40}$') { return $null }
    return Get-Item -LiteralPath "Cert:\CurrentUser\My\$Thumbprint" -ErrorAction SilentlyContinue
}
function Test-OfficeJsCertificate($Certificate) {
    return $Certificate -and $Certificate.HasPrivateKey -and $Certificate.NotAfter -gt (Get-Date) -and
        $Certificate.NotBefore -le (Get-Date) -and @($Certificate.DnsNameList | ForEach-Object { $_.Unicode }) -contains 'localhost'
}
function New-OfficeJsCertificate {
    return New-SelfSignedCertificate -DnsName 'localhost' -CertStoreLocation 'Cert:\CurrentUser\My' `
        -FriendlyName $script:CertificateName -NotAfter (Get-Date).AddYears(1) `
        -KeyAlgorithm RSA -KeyLength 2048 -KeyExportPolicy NonExportable -Type SSLServerAuthentication
}
function Trust-OfficeJsCertificate($Certificate) {
    $store = [Security.Cryptography.X509Certificates.X509Store]::new('Root','CurrentUser')
    try {
        $store.Open('ReadWrite')
        $public = [Security.Cryptography.X509Certificates.X509Certificate2]::new($Certificate.RawData)
        try { $store.Add($public) } finally { $public.Dispose() }
    } finally { $store.Close() }
}
function Test-OfficeJsCertificateTrust($Certificate) {
    $chain = [Security.Cryptography.X509Certificates.X509Chain]::new()
    try { $chain.ChainPolicy.RevocationMode = 'NoCheck'; return $chain.Build($Certificate) }
    finally { $chain.Dispose() }
}
function Remove-OwnedOfficeJsCertificate([string]$Thumbprint) {
    # Only certificates both recorded as owned and bearing our installer marker.
    $certificate = Get-OfficeJsCertificate $Thumbprint
    if ($Thumbprint -notmatch '^[0-9a-fA-F]{40}$') { return }
    if ($certificate -and $certificate.FriendlyName -ne $script:CertificateName) { return }
    # My may have been removed already (e.g. an interrupted cleanup). The
    # recorded owned thumbprint must still be removed from Root on retry.
    Remove-OfficeJsRootCertificate $Thumbprint
    if ($certificate) { Remove-OfficeJsMyCertificate $Thumbprint }
}
function Remove-OfficeJsRootCertificate([string]$Thumbprint) {
    $store = [Security.Cryptography.X509Certificates.X509Store]::new('Root','CurrentUser')
    try {
        $store.Open('ReadWrite')
        foreach ($certificate in $store.Certificates.Find('FindByThumbprint', $Thumbprint, $false)) { $store.Remove($certificate) }
    } finally { $store.Close() }
}
function Remove-OfficeJsMyCertificate([string]$Thumbprint) {
    Remove-Item -LiteralPath "Cert:\CurrentUser\My\$Thumbprint" -Force
}
function Get-OfficeJsExtraManifests([string]$InstallRoot) {
    return @(
        @{ id = '5507a456-212a-4e17-a16a-91c60448883b'; file = 'manifest-excel.xml'; port = 49378; host = 'Workbook'; api = 'ExcelApi' },
        @{ id = '6507a456-212a-4e17-a16a-91c60448883b'; file = 'manifest-word.xml'; port = 49379; host = 'Document'; api = 'WordApi' }
    ) | ForEach-Object {
        $entry = $_
        $entry.manifest = [IO.Path]::GetFullPath((Join-Path $InstallRoot ('ui\officejs\' + $entry.file)))
        [pscustomobject]$entry
    }
}
function Install-OfficeJsLocal([string]$InstallRoot, [string]$DataDirectory) {
    $state = Read-OfficeJsState $DataDirectory
    try {
        $manifest = [IO.Path]::GetFullPath((Join-Path $InstallRoot 'ui\officejs\manifest.xml'))
        [xml]$xml = Get-Content -LiteralPath $manifest -Raw
        if ($xml.OfficeApp.Id -ne $script:AddinId -or $xml.OfficeApp.DefaultSettings.SourceLocation.DefaultValue -ne 'https://localhost:49377/officejs.html') { throw 'Unexpected DnA Office manifest.' }
        $extras = @(Get-OfficeJsExtraManifests $InstallRoot)
        foreach ($entry in $extras) {
            [xml]$extraXml = Get-Content -LiteralPath $entry.manifest -Raw
            if ($extraXml.OfficeApp.Id -ne $entry.id -or $extraXml.OfficeApp.DefaultSettings.SourceLocation.DefaultValue -ne "https://localhost:$($entry.port)/officejs.html" -or $extraXml.OfficeApp.Hosts.Host.Name -ne $entry.host -or $extraXml.OfficeApp.Requirements.Sets.Set.Name -ne $entry.api) { throw 'Unexpected Office host manifest.' }
            $existing = Get-OfficeJsRegistration $entry.id
            if ($existing -and -not [string]::Equals($existing, $entry.manifest, [StringComparison]::OrdinalIgnoreCase)) { throw 'A different registration already uses this add-in ID. Existing registration was preserved.' }
        }
        $registered = Get-OfficeJsRegistration
        if ($registered -and -not [string]::Equals($registered, $manifest, [StringComparison]::OrdinalIgnoreCase)) { throw 'A different registration already uses this add-in ID. Existing registration was preserved.' }
        $thumbprintFile = Join-Path $DataDirectory 'officejs-certificate.txt'
        $thumbprint = if (Test-Path -LiteralPath $thumbprintFile) { (Get-Content -LiteralPath $thumbprintFile -Raw).Trim() } else { '' }
        # A failed trust operation can leave an owned certificate before the
        # pointer was written. Reuse it instead of generating a new key each repair.
        if (-not $thumbprint -and $state.certificateOwned) { $thumbprint = $state.certificateThumbprint }
        $certificate = Get-OfficeJsCertificate $thumbprint
        if (-not (Test-OfficeJsCertificate $certificate)) {
            if ($thumbprint -and -not ($state.certificateOwned -and $state.certificateThumbprint -eq $thumbprint)) { throw 'The configured certificate is invalid or expired. An externally managed certificate was not replaced.' }
            # Do not accumulate trusted certificates during renewal.
            if ($state.certificateOwned) { Remove-OwnedOfficeJsCertificate $state.certificateThumbprint }
            $certificate = New-OfficeJsCertificate
            $state.certificateThumbprint = $certificate.Thumbprint
            $state.certificateOwned = $true
            Save-OfficeJsState $DataDirectory $state
            [IO.File]::WriteAllText($thumbprintFile, $certificate.Thumbprint)
        }
        if (-not (Test-OfficeJsCertificateTrust $certificate) -and $state.certificateOwned -and $state.certificateThumbprint -eq $certificate.Thumbprint) { Trust-OfficeJsCertificate $certificate }
        if (-not (Test-OfficeJsCertificateTrust $certificate)) { throw 'The localhost certificate is not trusted. Certificate trust may be blocked by company policy.' }
        [IO.File]::WriteAllText($thumbprintFile, $certificate.Thumbprint)
        if (-not $registered) {
            $state.registryOwned = $true
            $state.manifest = $manifest
            Save-OfficeJsState $DataDirectory $state
            Set-OfficeJsRegistration $manifest
        }
        if (-not $state.PSObject.Properties['registrations']) { $state | Add-Member -NotePropertyName registrations -NotePropertyValue @() }
        foreach ($entry in $extras) {
            $existing = Get-OfficeJsRegistration $entry.id
            $record = @($state.registrations | Where-Object { $_.id -eq $entry.id })
            if (-not $existing) {
                $state.registrations = @($state.registrations | Where-Object { $_.id -ne $entry.id }) + @([pscustomobject]@{ id = $entry.id; manifest = $entry.manifest; owned = $true })
                Save-OfficeJsState $DataDirectory $state
                Set-OfficeJsRegistration $entry.manifest $entry.id
            } elseif (-not $record.Count) {
                $state.registrations += [pscustomobject]@{ id = $entry.id; manifest = $entry.manifest; owned = $false }
            }
        }
        $state.manifest = $manifest
        $state.registered = $true
        $state.success = $true
        $state.error = ''
        Save-OfficeJsState $DataDirectory $state
        return $state
    } catch {
        $state.success = $false
        $state.registered = $false
        $state.error = $_.Exception.Message
        Save-OfficeJsState $DataDirectory $state
        return $state
    }
}
function Uninstall-OfficeJsLocal([string]$InstallRoot, [string]$DataDirectory) {
    $state = Read-OfficeJsState $DataDirectory
    $expected = [IO.Path]::GetFullPath((Join-Path $InstallRoot 'ui\officejs\manifest.xml'))
    if ($state.registryOwned -and $state.manifest -eq $expected -and (Get-OfficeJsRegistration) -eq $expected) { Remove-OfficeJsRegistration }
    foreach ($entry in @(Get-OfficeJsExtraManifests $InstallRoot)) {
        foreach ($record in @($state.registrations | Where-Object { $_.id -eq $entry.id -and $_.owned -and $_.manifest -eq $entry.manifest })) {
            if ((Get-OfficeJsRegistration $entry.id) -eq $entry.manifest) { Remove-OfficeJsRegistration $entry.id }
        }
    }
    if ($state.certificateOwned) {
        Remove-OwnedOfficeJsCertificate $state.certificateThumbprint
        $thumbprintFile = Join-Path $DataDirectory 'officejs-certificate.txt'
        if ((Test-Path -LiteralPath $thumbprintFile) -and (Get-Content -LiteralPath $thumbprintFile -Raw).Trim() -eq $state.certificateThumbprint) { Remove-Item -LiteralPath $thumbprintFile -Force }
    }
    $stateFile = Join-Path $DataDirectory 'officejs-installation.json'
    if (Test-Path -LiteralPath $stateFile) { Remove-Item -LiteralPath $stateFile -Force }
}
Export-ModuleMember -Function Install-OfficeJsLocal,Uninstall-OfficeJsLocal
