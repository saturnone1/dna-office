#Requires -Version 5.1
# Real filesystem/state logic with mocked certificate/registry adapters. No trust or Office changes.
$ErrorActionPreference = 'Stop'
$repo = (Resolve-Path "$PSScriptRoot\..").Path
$module = Import-Module "$PSScriptRoot\OfficeJs-Installation.psm1" -Force -PassThru
$passed = 0
function Assert($Condition, [string]$Name) { if (-not $Condition) { throw $Name }; $script:passed++ }
function Fixture {
    $directory = Join-Path $repo ('tools\officejs-test\setup-' + [guid]::NewGuid().ToString('N'))
    New-Item -ItemType Directory -Path "$directory\ui\officejs" -Force | Out-Null
    Copy-Item "$repo\ui\public\officejs\manifest*.xml" "$directory\ui\officejs\"
    & $module {
        $script:Registration = $null
        $script:ExtraRegistrations = @{}
        $script:Certificates = @{}
        $script:Created = 0
        $script:Trusted = 0
        $script:Removed = @()
        $script:RootsRemoved = @()
        $script:TrustDenied = $false
        $script:IsTrusted = $false
        function script:Get-OfficeJsRegistration([string]$Id = $script:AddinId) { if ($Id -eq $script:AddinId) { return $script:Registration }; return $script:ExtraRegistrations[$Id] }
        function script:Set-OfficeJsRegistration([string]$Manifest, [string]$Id = $script:AddinId) { if ($Id -eq $script:AddinId) { $script:Registration = $Manifest } else { $script:ExtraRegistrations[$Id] = $Manifest } }
        function script:Remove-OfficeJsRegistration([string]$Id = $script:AddinId) { if ($Id -eq $script:AddinId) { $script:Registration = $null } else { $script:ExtraRegistrations.Remove($Id) } }
        function script:Get-OfficeJsCertificate([string]$Thumbprint) { return $script:Certificates[$Thumbprint] }
        function script:New-OfficeJsCertificate {
            $script:Created++
            $certificate = [pscustomobject]@{ Thumbprint = ('A' * 40); HasPrivateKey = $true; NotBefore = (Get-Date).AddDays(-1); NotAfter = (Get-Date).AddYears(1); DnsNameList = @([pscustomobject]@{ Unicode = 'localhost' }); FriendlyName = 'DnA Office localhost HTTPS (installer)' }
            $script:Certificates[$certificate.Thumbprint] = $certificate
            return $certificate
        }
        function script:Trust-OfficeJsCertificate($Certificate) { $script:Trusted++; $script:IsTrusted = -not $script:TrustDenied }
        function script:Test-OfficeJsCertificateTrust($Certificate) { return $script:IsTrusted }
        function script:Remove-OfficeJsRootCertificate([string]$Thumbprint) { $script:RootsRemoved += $Thumbprint }
        function script:Remove-OfficeJsMyCertificate([string]$Thumbprint) { $script:Removed += $Thumbprint; $script:Certificates.Remove($Thumbprint) }
    }
    return $directory
}
# Exercise the REAL registry writer in an isolated, non-Office HKCU test key.
# Mocks cannot detect destructive New-Item -Force behavior in the registry provider.
& $module {
    $savedDeveloperKey = $script:DeveloperKey
    $registryTestPath = 'HKCU:\Software\DnAOfficeTests\' + [guid]::NewGuid().ToString('N')
    try {
        $script:DeveloperKey = $registryTestPath
        New-Item -Path $registryTestPath -Force | Out-Null
        New-ItemProperty -LiteralPath $registryTestPath -Name 'foreign-entry' -Value 'preserve-me' -PropertyType String | Out-Null
        Set-OfficeJsRegistration 'ppt.xml'
        Set-OfficeJsRegistration 'excel.xml' '5507a456-212a-4e17-a16a-91c60448883b'
        Set-OfficeJsRegistration 'word.xml' '6507a456-212a-4e17-a16a-91c60448883b'
        $key = Get-Item -LiteralPath $registryTestPath
        if ($key.GetValue('foreign-entry') -ne 'preserve-me' -or $key.GetValueNames().Count -ne 4) { throw 'Real registry writer erased existing catalog values' }
        if ((Get-OfficeJsRegistration) -ne 'ppt.xml') { throw 'PowerPoint registration was overwritten' }
        if ((Get-OfficeJsRegistration '5507a456-212a-4e17-a16a-91c60448883b') -ne 'excel.xml') { throw 'Excel registration was overwritten' }
    } finally {
        $script:DeveloperKey = $savedDeveloperKey
        if ($registryTestPath -notmatch '^HKCU:\\Software\\DnAOfficeTests\\[a-f0-9]{32}$') { throw 'Unsafe registry test cleanup target' }
        Remove-Item -LiteralPath $registryTestPath -Recurse -Force
    }
}
$passed += 3
$directory = Fixture
$state = Install-OfficeJsLocal $directory $directory
Assert $state.success 'fresh install succeeds'
Assert $state.registered 'fresh install registers the manifest'
Assert ($state.registrationMode -eq 'local-development') 'registration is accurately labelled development'
Assert $state.certificateOwned 'generated certificate ownership recorded'
Assert $state.registryOwned 'registry ownership recorded'
$again = Install-OfficeJsLocal $directory $directory
Assert $again.success 'repair is idempotent'
Assert ((& $module { $script:Created }) -eq 1) 'repair reuses the certificate'
Uninstall-OfficeJsLocal $directory $directory
Assert (-not (& $module { $script:Registration })) 'uninstall removes its own registration'
Assert ((& $module { $script:Removed.Count }) -eq 1) 'uninstall removes its owned certificate'
Assert (-not (Test-Path "$directory\officejs-certificate.txt")) 'owned certificate pointer cleaned up'

$directory = Fixture
& $module { $script:Registration = 'C:\Managed\manifest.xml' }
$state = Install-OfficeJsLocal $directory $directory
Assert (-not $state.success) 'foreign registration collision is reported'
Assert ((& $module { $script:Registration }) -eq 'C:\Managed\manifest.xml') 'foreign registration preserved'
Assert ((& $module { $script:Created }) -eq 0) 'collision creates no certificate'

$directory = Fixture
& $module {
    $script:Certificates[('B' * 40)] = [pscustomobject]@{ Thumbprint = ('B' * 40); HasPrivateKey = $true; NotBefore = (Get-Date).AddDays(-1); NotAfter = (Get-Date).AddYears(1); DnsNameList = @([pscustomobject]@{ Unicode = 'localhost' }); FriendlyName = 'Company-managed localhost' }
    $script:IsTrusted = $true
}
[IO.File]::WriteAllText("$directory\officejs-certificate.txt", ('B' * 40))
$state = Install-OfficeJsLocal $directory $directory
Assert $state.success 'valid company certificate reused'
Assert (-not $state.certificateOwned) 'company certificate never claimed as owned'
Assert ((& $module { $script:Created + $script:Trusted }) -eq 0) 'company trust is not modified'
Uninstall-OfficeJsLocal $directory $directory
Assert ((& $module { $script:Removed.Count }) -eq 0) 'company certificate preserved on uninstall'
Assert (Test-Path "$directory\officejs-certificate.txt") 'company certificate pointer preserved'

$directory = Fixture
& $module { $script:TrustDenied = $true }
$state = Install-OfficeJsLocal $directory $directory
Assert (-not $state.success) 'trust denial is not reported as ready'
Assert (-not $state.registered) 'trust denial is not reported as registered'
Assert ($state.error -match 'not trusted') 'trust failure has actionable diagnostic'
$again = Install-OfficeJsLocal $directory $directory
Assert (-not $again.success) 'repeated trust failure remains an explicit failure'
Assert ((& $module { $script:Created }) -eq 1) 'trust failure repair reuses its owned key'
& $module { $script:TrustDenied = $false }
$repaired = Install-OfficeJsLocal $directory $directory
Assert $repaired.success 'repair recovers after trust is allowed'
Assert ((& $module { $script:Created }) -eq 1) 'successful repair does not generate another certificate'
$trustOperations = & $module { $script:Trusted }
[void](Install-OfficeJsLocal $directory $directory)
Assert ((& $module { $script:Trusted }) -eq $trustOperations) 'repair does not re-import an already trusted root'
Uninstall-OfficeJsLocal $directory $directory
Assert ((& $module { $script:Removed.Count }) -eq 1) 'failed setup retains ownership for cleanup'

$directory = Fixture
[IO.File]::WriteAllText("$directory\officejs-certificate.txt", ('B' * 40))
$state = Install-OfficeJsLocal $directory $directory
Assert (-not $state.success) 'missing externally configured certificate is reported'
Assert ((& $module { $script:Created }) -eq 0) 'externally configured certificate never silently replaced'

$directory = Fixture
[void](Install-OfficeJsLocal $directory $directory)
& $module { $script:Registration = 'C:\NewCompanyDeployment\manifest.xml' }
Uninstall-OfficeJsLocal $directory $directory
Assert ((& $module { $script:Registration }) -eq 'C:\NewCompanyDeployment\manifest.xml') 'uninstall preserves a later external registration'

$directory = Fixture
[void](Install-OfficeJsLocal $directory $directory)
& $module { $script:Certificates.Clear() }
Uninstall-OfficeJsLocal $directory $directory
Assert ((& $module { $script:RootsRemoved.Count }) -eq 1) 'owned Root is cleaned even when My was already removed'
Assert ((& $module { $script:Removed.Count }) -eq 0) 'missing My certificate is not removed again'

$directory = Fixture
& $module { $script:TrustDenied = $true }
[void](Install-OfficeJsLocal $directory $directory)
Remove-Item -LiteralPath "$directory\officejs-certificate.txt"
[void](Install-OfficeJsLocal $directory $directory)
Assert ((& $module { $script:Created }) -eq 1) 'missing pointer after failed setup reuses ownership metadata'

$directory = Fixture
$state = Install-OfficeJsLocal $directory $directory
Assert ($state.registrations.Count -eq 2) 'Excel and Word ownership recorded independently'
Assert ((& $module { $script:ExtraRegistrations.Count }) -eq 2) 'all three hosts registered'
[void](Install-OfficeJsLocal $directory $directory)
Assert ((& $module { $script:ExtraRegistrations.Count }) -eq 2) 'multi-host repair is idempotent'
Uninstall-OfficeJsLocal $directory $directory
Assert ((& $module { $script:ExtraRegistrations.Count }) -eq 0) 'both extra registrations removed on uninstall'

$directory = Fixture
& $module { $script:ExtraRegistrations['5507a456-212a-4e17-a16a-91c60448883b'] = 'C:\Managed\excel.xml' }
$state = Install-OfficeJsLocal $directory $directory
Assert (-not $state.success) 'Excel registration collision prevents partial setup'
Assert ((& $module { $script:Created }) -eq 0) 'extra host collision checked before creating a certificate'
Assert (-not (& $module { $script:Registration })) 'collision does not register PowerPoint first'

$directory = Fixture
& $module { param($dir) $script:ExtraRegistrations['6507a456-212a-4e17-a16a-91c60448883b'] = "$dir\ui\officejs\manifest-word.xml" } $directory
$state = Install-OfficeJsLocal $directory $directory
Assert $state.success 'matching external Word registration can coexist'
Uninstall-OfficeJsLocal $directory $directory
Assert ((& $module { $script:ExtraRegistrations.ContainsKey('6507a456-212a-4e17-a16a-91c60448883b') })) 'matching external Word registration ownership is preserved'

$directory = Fixture
Remove-Item -LiteralPath "$directory\ui\officejs\manifest-word.xml"
$state = Install-OfficeJsLocal $directory $directory
Assert (-not $state.success) 'missing Word manifest fails explicitly'
Assert ((& $module { $script:Created }) -eq 0) 'missing manifest detected before certificate changes'

$directory = Fixture
& $module {
    function script:Set-OfficeJsRegistration([string]$Manifest, [string]$Id = $script:AddinId) {
        if ($Id -eq '6507a456-212a-4e17-a16a-91c60448883b') { throw 'simulated registry write failure' }
        if ($Id -eq $script:AddinId) { $script:Registration = $Manifest } else { $script:ExtraRegistrations[$Id] = $Manifest }
    }
}
$state = Install-OfficeJsLocal $directory $directory
Assert (-not $state.success) 'partial registry failure is never reported ready'
Assert ($state.registrations.Count -eq 2) 'ownership is saved before each attempted registry write'
Uninstall-OfficeJsLocal $directory $directory
Assert (-not (& $module { $script:Registration })) 'partial setup PowerPoint registration cleaned'
Assert ((& $module { $script:ExtraRegistrations.Count }) -eq 0) 'partial setup Excel registration cleaned'
Assert ((& $module { $script:Removed.Count }) -eq 1) 'partial setup owned certificate cleaned'

Write-Host "$passed Office.js installation checks passed; certificate/Office stores mocked; real registry writer checked in an isolated HKCU test key."
