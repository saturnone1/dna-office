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
    Copy-Item "$repo\ui\public\officejs\manifest.xml" "$directory\ui\officejs\manifest.xml"
    & $module {
        $script:Registration = $null
        $script:Certificates = @{}
        $script:Created = 0
        $script:Trusted = 0
        $script:Removed = @()
        $script:RootsRemoved = @()
        $script:TrustDenied = $false
        $script:IsTrusted = $false
        function script:Get-OfficeJsRegistration { return $script:Registration }
        function script:Set-OfficeJsRegistration([string]$Manifest) { $script:Registration = $Manifest }
        function script:Remove-OfficeJsRegistration { $script:Registration = $null }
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
Write-Host "$passed Office.js installation checks passed; certificate and registry stores were mocked."
