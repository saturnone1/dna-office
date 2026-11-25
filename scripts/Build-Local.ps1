# Personal build, without installing or registering an Office add-in.
# Requires Windows, PowerShell 7, Python 3, Node/pnpm, MSBuild, Office PIAs,
# .NET Framework 4.8 and Windows SDK's mage.exe.
[CmdletBinding()]
param()
$ErrorActionPreference = 'Stop'
$repo = (Resolve-Path "$PSScriptRoot\..").Path
$upstream = Join-Path $repo 'tools\upstream-1.1.0'
$payload = Join-Path $upstream 'payload'
$references = Join-Path $repo 'tools\vsto-reference'
$manifests = Join-Path $repo 'tools\local-manifests'
New-Item -ItemType Directory -Force $upstream,$payload,$references,$manifests | Out-Null
function Run-Checked([string]$program, [string[]]$arguments) {
    & $program @arguments
    if ($LASTEXITCODE -ne 0) { throw "$program failed ($LASTEXITCODE)" }
}
function Download-Verified($url, $file, $sha256) {
    if (-not (Test-Path -LiteralPath $file)) { Invoke-WebRequest $url -OutFile $file }
    if ((Get-FileHash -LiteralPath $file -Algorithm SHA256).Hash -ne $sha256) {
        throw "Unexpected SHA-256 for $file"
    }
}
$msi = Join-Path $upstream 'AgentOffice-1.1.0.msi'
Download-Verified 'https://github.com/blazzbyte/agent-office/releases/download/v1.1.0/AgentOffice-1.1.0.msi' $msi `
    '05543801C58057900354AD803A21DC056FC48325F710C7B70AAAA20AA9DD3F48'
Run-Checked 'python' @((Join-Path $PSScriptRoot 'Extract-Release.py'), $msi, $upstream)
Run-Checked 'expand.exe' @((Join-Path $upstream 'cab1.cab'), '-F:*', $payload)
Copy-Item -LiteralPath "$payload\VstoCommonUtilitiesFile" -Destination "$references\Microsoft.Office.Tools.Common.v4.0.Utilities.dll" -Force
Copy-Item -LiteralPath "$payload\VstoExcelUtilitiesFile" -Destination "$references\Microsoft.Office.Tools.Excel.v4.0.Utilities.dll" -Force
foreach ($dll in Get-ChildItem $references -Filter '*.dll') {
    if ((Get-AuthenticodeSignature $dll.FullName).Status -ne 'Valid') { throw "Invalid Microsoft runtime signature: $($dll.Name)" }
}
$vswhere = "${env:ProgramFiles(x86)}\Microsoft Visual Studio\Installer\vswhere.exe"
$msbuild = & $vswhere -latest -products '*' -requires Microsoft.Component.MSBuild -find MSBuild\**\Bin\MSBuild.exe | Select-Object -First 1
if (-not $msbuild) { throw 'MSBuild not found.' }
$mage = "${env:ProgramFiles(x86)}\Microsoft SDKs\Windows\v10.0A\bin\NETFX 4.8 Tools\mage.exe"
if (-not (Test-Path $mage)) { throw 'Windows SDK .NET 4.8 mage.exe not found.' }
Push-Location $repo
try {
    Run-Checked 'pnpm' @('--dir', 'ui', 'build')
    Copy-Item -LiteralPath "$repo\OFFICEJS-SETUP.md" -Destination "$repo\ui\dist\officejs\OFFICEJS-SETUP.md" -Force
    Copy-Item -LiteralPath "$repo\scripts\Setup-OfficeJs.ps1" -Destination "$repo\ui\dist\officejs\Setup-OfficeJs.ps1" -Force
    Copy-Item -LiteralPath "$repo\scripts\OfficeJs-Installation.psm1" -Destination "$repo\ui\dist\officejs\OfficeJs-Installation.psm1" -Force
    Run-Checked $msbuild @('AgentOffice.sln', '/p:Configuration=Release', '/p:SignManifests=false',
        '/p:RegisterForComInterop=false', "/p:VSTORefDir=$references", '/v:m', '/nologo')
    # The pinned upstream templates preserve VSTO entry points and host metadata.
    # All dependencies and hashes are regenerated from this local build.
    $application = Join-Path $manifests 'AgentOffice.dll.manifest'
    $deployment = Join-Path $manifests 'AgentOffice.vsto'
    Copy-Item "$payload\DeploymentManifestFile" $application -Force
    Copy-Item "$payload\VstoFile" $deployment -Force
    # Mage updates dependent assemblies, but does not update the VSTO-specific
    # startup entry point. Its version must match the rebuilt managed DLL.
    $applicationXml = [xml](Get-Content $application -Raw)
    foreach ($name in $applicationXml.SelectNodes('//*[local-name()="friendlyName"]')) {
        $name.InnerText = 'DnA Office'
    }
    foreach ($description in $applicationXml.SelectNodes('//*[local-name()="description"]')) {
        $description.InnerText = $description.InnerText.Replace('Agent Office', 'DnA Office')
    }
    foreach ($identity in $applicationXml.SelectNodes('//*[local-name()="entryPoint"]/*[local-name()="assemblyIdentity"]')) {
        if ($identity.name -eq 'AgentOffice') { $identity.SetAttribute('version', '1.1.6.0') }
    }
    $applicationXml.Save($application)
    $deploymentXml = [xml](Get-Content $deployment -Raw)
    $description = $deploymentXml.SelectSingleNode('/*[local-name()="assembly"]/*[local-name()="description"]')
    $description.SetAttribute('product', 'urn:schemas-microsoft-com:asm.v2', 'DnA Office') | Out-Null
    $deploymentXml.Save($deployment)
    $key = Join-Path $manifests 'dna-local-signing.pfx'
    if (-not (Test-Path $key)) {
        $rsa = [Security.Cryptography.RSA]::Create(2048)
        $request = [Security.Cryptography.X509Certificates.CertificateRequest]::new(
            'CN=DnA Office (personal local build)', $rsa,
            [Security.Cryptography.HashAlgorithmName]::SHA256, [Security.Cryptography.RSASignaturePadding]::Pkcs1)
        $eku = [Security.Cryptography.OidCollection]::new()
        [void]$eku.Add([Security.Cryptography.Oid]::new('1.3.6.1.5.5.7.3.3'))
        $request.CertificateExtensions.Add([Security.Cryptography.X509Certificates.X509EnhancedKeyUsageExtension]::new($eku, $false))
        $cert = $request.CreateSelfSigned([DateTimeOffset]::Now.AddDays(-1), [DateTimeOffset]::Now.AddYears(2))
        [IO.File]::WriteAllBytes($key, $cert.Export([Security.Cryptography.X509Certificates.X509ContentType]::Pfx, ''))
        $cert.Dispose(); $rsa.Dispose()
    }
    $bin = Join-Path $repo 'src\bin\Release'
    # Do not rescan old generated manifests into the application payload.
    $stage = Join-Path $repo 'tools\manifest-payload'
    New-Item -ItemType Directory -Force $stage | Out-Null
    Get-ChildItem $bin -Filter '*.dll' | Copy-Item -Destination $stage -Force
    Copy-Item "$bin\runtimes" $stage -Recurse -Force
    Run-Checked $mage @('-Update', $application, '-FromDirectory', $stage, '-Version', '1.1.6.0', '-CertFile', $key, '-Algorithm', 'sha256RSA')
    Run-Checked $mage @('-Update', $deployment, '-AppManifest', $application, '-AppCodeBase', 'AgentOffice.dll.manifest',
        '-Version', '1.1.6.0', '-CertFile', $key, '-Algorithm', 'sha256RSA')
    Run-Checked $mage @('-Verify', $application)
    Run-Checked $mage @('-Verify', $deployment)
    Copy-Item $application,$deployment $bin -Force
    $wixZip = Join-Path $repo 'tools\wix314-binaries.zip'
    Download-Verified 'https://github.com/wixtoolset/wix3/releases/download/wix3141rtm/wix314-binaries.zip' $wixZip `
        '6AC824E1642D6F7277D0ED7EA09411A508F6116BA6FAE0AA5F2C7DAA2FF43D31'
    Expand-Archive $wixZip (Join-Path $repo 'tools\wix314') -Force
    & "$repo\installer\Build-Msi.ps1" -ProductVersion '1.1.6'
} finally { Pop-Location }
