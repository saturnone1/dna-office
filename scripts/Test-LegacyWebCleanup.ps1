$ErrorActionPreference='Stop'
. "$PSScriptRoot\Remove-LegacyWebAddin.ps1"
$passed=0
function Assert($Condition,$Label) { if (-not $Condition) { throw $Label }; $script:passed++ }
function Fixture {
 $dir=Join-Path ([IO.Path]::GetTempPath()) ('DnA-cleanup-'+[guid]::NewGuid().ToString('N'))
 New-Item -ItemType Directory -Path $dir | Out-Null
 $script:catalog=@{ 'foreign-id'='C:\Company\external.xml' };$script:removedCerts=@();$script:certificate=$null
 $entries=@()
 foreach($pair in @(@('4507a456-212a-4e17-a16a-91c60448883b','manifest.xml'),@('5507a456-212a-4e17-a16a-91c60448883b','manifest-excel.xml'),@('6507a456-212a-4e17-a16a-91c60448883b','manifest-word.xml'))) {
  $path=[IO.Path]::GetFullPath((Join-Path $dir ('ui\officejs\'+$pair[1])))
  $script:catalog[$pair[0]]=$path
  $entries+=@{ id=$pair[0];manifest=$path;owned=$true }
 }
 $state=@{ schemaVersion=1;registryOwned=$true;manifest=$entries[0].manifest;registrations=$entries[1..2];certificateOwned=$true;certificateThumbprint=('A'*40) }
 $state|ConvertTo-Json -Depth 5|Set-Content (Join-Path $dir 'officejs-installation.json') -Encoding utf8
 'important-provider-settings'|Set-Content (Join-Path $dir 'settings.json')
 ('A'*40)|Set-Content (Join-Path $dir 'officejs-certificate.txt')
 return $dir
}
function Get-LegacyRegistration([string]$Id) { $script:catalog[$Id] }
function Remove-LegacyRegistration([string]$Id) { $script:catalog.Remove($Id) }
function Get-LegacyCertificate([string]$Thumbprint) { $script:certificate }
function Remove-LegacyCertificate([string]$Thumbprint) { $script:removedCerts+=$Thumbprint }
$dirs=@()
try {
 $d=Fixture;$dirs+=$d
 Invoke-LegacyWebCleanup $d $d
 Assert ($catalog.Count -eq 1) 'all three owned registrations removed'
 Assert ($catalog['foreign-id'] -eq 'C:\Company\external.xml') 'shared catalog unrelated entry preserved'
 Assert ($removedCerts.Count -eq 1) 'recorded owned certificate removed even if My already absent'
 Assert (-not(Test-Path (Join-Path $d 'officejs-certificate.txt'))) 'owned pointer removed'
 Assert ((Get-Content (Join-Path $d 'settings.json')).Trim() -eq 'important-provider-settings') 'provider settings preserved'
 Invoke-LegacyWebCleanup $d $d
 Assert ($removedCerts.Count -eq 1) 'cleanup idempotent'
 $d=Fixture;$dirs+=$d
 $catalog['5507a456-212a-4e17-a16a-91c60448883b']='C:\Company\managed.xml'
 $certificate=[pscustomobject]@{FriendlyName='Company certificate'}
 Invoke-LegacyWebCleanup $d $d
 Assert ($catalog['5507a456-212a-4e17-a16a-91c60448883b'] -eq 'C:\Company\managed.xml') 'later company registration preserved'
 Assert ($removedCerts.Count -eq 0) 'company certificate preserved'
 Assert (Test-Path (Join-Path $d 'officejs-certificate.txt')) 'company certificate pointer preserved'
 $d=Fixture;$dirs+=$d
 '{broken'|Set-Content (Join-Path $d 'officejs-installation.json')
 try { Invoke-LegacyWebCleanup $d $d;throw 'expected ownership parse failure' } catch { Assert ($catalog.Count -eq 4) 'corrupt ownership cannot delete registrations' }
} finally {
 foreach($d in $dirs) { foreach($file in Get-ChildItem -LiteralPath $d -File) { Remove-Item -LiteralPath $file.FullName -Force }; Remove-Item -LiteralPath $d }
}
Write-Host "$passed legacy cleanup checks passed (certificate and Office registry adapters mocked)."
