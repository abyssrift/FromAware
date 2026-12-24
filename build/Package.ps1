# Build a per-user MSI with the WiX 3.14.1 command-line tools.
[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$AppPath,
    [Parameter(Mandatory)][string]$WixBin
)
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
$wix = (Resolve-Path -LiteralPath $WixBin).Path
$app = (Resolve-Path -LiteralPath $AppPath).Path
$source = Join-Path $root 'setup\FromAware.wxs'
$licensePath = Join-Path $root 'LICENSE'
if ((Split-Path $app -Leaf) -ne 'FromAware.exe') { throw 'Expected the compiled FromAware.exe.' }
foreach ($required in 'candle.exe','light.exe','WixUIExtension.dll') {
    if (!(Test-Path -LiteralPath (Join-Path $wix $required) -PathType Leaf)) { throw "Missing WiX tool $required" }
}
$out = Join-Path $root 'artifacts'
$payload = Join-Path $out ('msi-' + [guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $payload -Force | Out-Null
Copy-Item -LiteralPath $app -Destination (Join-Path $payload 'FromAware.exe')
Copy-Item -LiteralPath $licensePath -Destination (Join-Path $payload 'LICENSE.txt')
$rtf = Join-Path $payload 'license.rtf'
$plain = [IO.File]::ReadAllText($licensePath)
if ($plain -match '[^\x00-\x7f]' -or $plain -match '[\\{}]') { throw 'Update license RTF escaping before packaging.' }
$text = $plain -replace '\r?\n', '\par '
[IO.File]::WriteAllText($rtf, '{\rtf1\ansi\deff0{\fonttbl{\f0 Segoe UI;}}\f0\fs18 ' + $text + '}', [Text.Encoding]::ASCII)
$obj = Join-Path $payload 'FromAware.wixobj'
$name = 'FromAware-0.1.0-beta.1-x64.msi'
$msi = Join-Path $out $name
& "$wix\candle.exe" -nologo -arch x64 "-dPayload=$payload" "-dLicenseRtf=$rtf" -out $obj $source
if ($LASTEXITCODE -ne 0) { throw 'WiX compilation failed.' }
# ICE91 warns that per-user files will not install for all users. This package is per-user only.
& "$wix\light.exe" -nologo -ext "$wix\WixUIExtension.dll" -cultures:en-us -sice:ICE91 -spdb -out $msi $obj
if ($LASTEXITCODE -ne 0) { throw 'WiX linking or installer validation failed.' }
$hash = (Get-FileHash -LiteralPath $msi -Algorithm SHA256).Hash.ToLowerInvariant()
[IO.File]::WriteAllText((Join-Path $out 'SHA256SUMS.txt'), $hash + '  ' + $name + [Environment]::NewLine, [Text.Encoding]::ASCII)
Write-Output "$hash  $msi"
