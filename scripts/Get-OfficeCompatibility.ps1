# Read-only prerequisite check; does not start Office, read documents/settings,
# change registry, or make a network request. Optional JSON output stays local.
[CmdletBinding()]
param([string]$OutputPath)
$ErrorActionPreference = 'Stop'
function Read-Registry($path) { Get-ItemProperty -LiteralPath $path -ErrorAction SilentlyContinue }
$clickToRun = Read-Registry 'HKLM:\SOFTWARE\Microsoft\Office\ClickToRun\Configuration'
$appPath = Read-Registry 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\POWERPNT.EXE'
$candidates = @(
    $appPath.'(default)',
    "$env:ProgramFiles\Microsoft Office\root\Office16\POWERPNT.EXE",
    "$env:ProgramFiles\Microsoft Office\Office16\POWERPNT.EXE",
    "${env:ProgramFiles(x86)}\Microsoft Office\root\Office16\POWERPNT.EXE",
    "${env:ProgramFiles(x86)}\Microsoft Office\Office16\POWERPNT.EXE")
$powerPoint = $candidates | Where-Object { $_ -and (Test-Path -LiteralPath $_) } | Select-Object -First 1
$bits = $null
$version = $null
if ($powerPoint) {
    $version = (Get-Item -LiteralPath $powerPoint).VersionInfo
    $reader = [IO.BinaryReader]::new([IO.File]::OpenRead($powerPoint))
    try {
        [void]$reader.BaseStream.Seek(0x3c, 'Begin')
        $header = $reader.ReadInt32()
        [void]$reader.BaseStream.Seek($header + 4, 'Begin')
        $machine = $reader.ReadUInt16()
        $bits = switch ($machine) { 0x8664 { 'x64' } 0x14c { 'x86' } 0xaa64 { 'ARM64' } default { 'Unknown' } }
    } finally { $reader.Dispose() }
}
$webview = @(
    'HKLM:\SOFTWARE\WOW6432Node\Microsoft\EdgeUpdate\Clients\{F3017226-FE2A-4295-8BDF-00C3A9A7E4C5}',
    'HKLM:\SOFTWARE\Microsoft\EdgeUpdate\Clients\{F3017226-FE2A-4295-8BDF-00C3A9A7E4C5}',
    'HKCU:\Software\Microsoft\EdgeUpdate\Clients\{F3017226-FE2A-4295-8BDF-00C3A9A7E4C5}') |
    ForEach-Object { (Read-Registry $_).pv } | Where-Object { $_ -and $_ -ne '0.0.0.0' } | Select-Object -First 1
$vsto = @('HKLM:\SOFTWARE\Microsoft\VSTO Runtime Setup\v4R',
    'HKLM:\SOFTWARE\WOW6432Node\Microsoft\VSTO Runtime Setup\v4R',
    'HKLM:\SOFTWARE\Microsoft\VSTO Runtime Setup\v4',
    'HKLM:\SOFTWARE\WOW6432Node\Microsoft\VSTO Runtime Setup\v4') |
    ForEach-Object { (Read-Registry $_).Version } | Where-Object { $_ } | Select-Object -First 1
$net = (Read-Registry 'HKLM:\SOFTWARE\Microsoft\NET Framework Setup\NDP\v4\Full').Release
$registration = Read-Registry 'HKCU:\Software\Microsoft\Office\PowerPoint\Addins\AgentOffice'
$result = [ordered]@{
    PowerPointFound = [bool]$powerPoint
    ProductName = $version.ProductName
    FileVersion = $version.FileVersion
    Architecture = $bits
    ClickToRunProducts = $clickToRun.ProductReleaseIds
    ClickToRunVersion = $clickToRun.VersionToReport
    DotNet48OrLater = [bool]($net -ge 528040)
    VstoRuntimeVersion = $vsto
    WebView2Version = $webview
    AgentOfficeLoadBehavior = $registration.LoadBehavior
    Note = 'Prerequisites only. Version 16.0 alone does not identify Microsoft 365 vs Office 2024. This is not an installation or functional certification.'
}
$json = $result | ConvertTo-Json
if ($OutputPath) { [IO.File]::WriteAllText([IO.Path]::GetFullPath($OutputPath), $json, [Text.UTF8Encoding]::new($false)) }
$json
