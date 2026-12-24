# Build a single executable. No package restore or installed Office SDK is required.
[CmdletBinding()]
param()
$ErrorActionPreference = 'Stop'
$repo = Split-Path -Parent $PSScriptRoot
$fw = Join-Path $env:WINDIR 'Microsoft.NET\Framework64\v4.0.30319'
$compiler = Join-Path $fw 'csc.exe'
if (!(Test-Path -LiteralPath $compiler)) { throw 'The x64 .NET Framework C# compiler is required.' }
$dist = Join-Path $repo 'dist'
New-Item -ItemType Directory -Path $dist -Force | Out-Null
$references = @('System.dll','System.Core.dll','System.Drawing.dll','System.Windows.Forms.dll',
    "$fw\WPF\WindowsBase.dll","$fw\WPF\UIAutomationClient.dll","$fw\WPF\UIAutomationTypes.dll")
$source = (Get-ChildItem -LiteralPath (Join-Path $repo 'src') -Recurse -File -Filter '*.cs' | Sort-Object FullName).FullName
$icon = Join-Path $repo 'assets\branding\FromAware.ico'
$exe = Join-Path $dist 'FromAware.exe'
& $compiler /nologo /target:winexe /platform:x64 /langversion:5 /codepage:65001 /optimize+ /main:FromAware.App.EntryPoint "/win32icon:$icon" "/out:$exe" ($references | ForEach-Object { "/reference:$_" }) $source
if ($LASTEXITCODE -ne 0) { throw 'FromAware compilation failed.' }
Copy-Item -LiteralPath (Join-Path $repo 'LICENSE') -Destination (Join-Path $dist 'LICENSE.txt') -Force
Write-Output "Built $exe"
