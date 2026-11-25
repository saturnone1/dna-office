#Requires -Version 7.0
# HTTPS integration test: a temporary file certificate, no trust-store changes.
$ErrorActionPreference = 'Stop'
$repo = (Resolve-Path "$PSScriptRoot\..").Path
$testDirectory = Join-Path $repo 'tools\officejs-test'
New-Item -ItemType Directory -Force $testDirectory | Out-Null
$rsa = [Security.Cryptography.RSA]::Create(2048)
try {
    $request = [Security.Cryptography.X509Certificates.CertificateRequest]::new('CN=localhost', $rsa,
        [Security.Cryptography.HashAlgorithmName]::SHA256, [Security.Cryptography.RSASignaturePadding]::Pkcs1)
    $names = [Security.Cryptography.X509Certificates.SubjectAlternativeNameBuilder]::new()
    $names.AddDnsName('localhost')
    $request.CertificateExtensions.Add($names.Build())
    $eku = [Security.Cryptography.OidCollection]::new()
    [void]$eku.Add([Security.Cryptography.Oid]::new('1.3.6.1.5.5.7.3.1'))
    $request.CertificateExtensions.Add([Security.Cryptography.X509Certificates.X509EnhancedKeyUsageExtension]::new($eku, $false))
    $cert = $request.CreateSelfSigned([DateTimeOffset]::Now.AddDays(-1), [DateTimeOffset]::Now.AddDays(1))
    try { [IO.File]::WriteAllBytes((Join-Path $testDirectory 'localhost.pfx'), $cert.Export([Security.Cryptography.X509Certificates.X509ContentType]::Pfx, '')) }
    finally { $cert.Dispose() }
} finally { $rsa.Dispose() }
$compiler = Join-Path $env:WINDIR 'Microsoft.NET\Framework64\v4.0.30319\csc.exe'
if (-not (Test-Path $compiler)) { $compiler = Join-Path $env:WINDIR 'Microsoft.NET\Framework\v4.0.30319\csc.exe' }
$exe = Join-Path $testDirectory 'RelaySmoke.exe'
& $compiler /nologo /r:System.Web.Extensions.dll "/out:$exe" (Join-Path $repo 'tests\OfficeJsRelaySmoke.cs')
if ($LASTEXITCODE -ne 0) { throw 'HTTPS smoke-test compilation failed.' }
foreach ($officeHost in @('powerpoint', 'excel', 'word')) {
    & $exe (Join-Path $repo 'src\bin\Release\AgentOffice.dll') (Join-Path $testDirectory 'localhost.pfx') $officeHost
    if ($LASTEXITCODE -ne 0) { throw "HTTPS smoke test failed: $officeHost" }
}
