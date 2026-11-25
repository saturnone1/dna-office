[CmdletBinding()]
param([string]$Platform = 'x64')
$ErrorActionPreference = 'Stop'
if ($Platform -notin 'x86', 'x64') { throw 'Use x86 or x64.' }
$repo = (Resolve-Path "$PSScriptRoot\..").Path
$vswhere = "${env:ProgramFiles(x86)}\Microsoft Visual Studio\Installer\vswhere.exe"
$compiler = & $vswhere -latest -products '*' -find MSBuild\**\Bin\Roslyn\csc.exe | Select-Object -First 1
if (-not $compiler) { throw 'Visual Studio C# compiler not found.' }
$gacRoots = @("$env:WINDIR\assembly\GAC_MSIL", "$env:WINDIR\Microsoft.NET\assembly\GAC_MSIL")
$ppt = $gacRoots | ForEach-Object { Get-ChildItem "$_\Microsoft.Office.Interop.PowerPoint" -Recurse -Filter '*.dll' -ErrorAction SilentlyContinue } | Select-Object -First 1
$office = $gacRoots | ForEach-Object { Get-ChildItem "$_\office" -Recurse -Filter '*.dll' -ErrorAction SilentlyContinue } | Select-Object -First 1
if (-not $ppt -or -not $office) { throw 'Install the PowerPoint/Office primary interop assemblies for this development test.' }
$out = Join-Path $repo "tests\office-smoke-output-$Platform"
New-Item -ItemType Directory -Force $out | Out-Null
$sources = @('tests\PowerPointSmoke.cs', 'src\Bridge\PowerPoint\PowerPointActions.cs',
    'src\Bridge\Protocol\Protocol.cs', 'src\Bridge\DocumentTarget.cs', 'src\Bridge\ExportPath.cs') |
    ForEach-Object { Join-Path $repo $_ }
& $compiler /nologo "/platform:$Platform" "/out:$out\PowerPointSmoke.exe" /reference:System.Drawing.dll `
    /reference:System.Web.Extensions.dll "/link:$($ppt.FullName)" "/link:$($office.FullName)" $sources
if ($LASTEXITCODE) { throw 'Smoke test compilation failed.' }
& "$out\PowerPointSmoke.exe" $out
if ($LASTEXITCODE) { throw 'PowerPoint compatibility checks failed.' }
