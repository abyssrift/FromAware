# Offline tests only. No Outlook process, installer, network or registry access is needed.
[CmdletBinding()]
param()
$ErrorActionPreference = 'Stop'
$repo = Split-Path -Parent $PSScriptRoot
$fw = Join-Path $env:WINDIR 'Microsoft.NET\Framework64\v4.0.30319'
$out = Join-Path $repo 'artifacts\tests'
New-Item -ItemType Directory -Path $out -Force | Out-Null
$refs = @('System.dll','System.Core.dll','System.Drawing.dll','System.Windows.Forms.dll',
    "$fw\WPF\WindowsBase.dll","$fw\WPF\UIAutomationClient.dll","$fw\WPF\UIAutomationTypes.dll")
$source = (Get-ChildItem -LiteralPath (Join-Path $repo 'src') -Recurse -File -Filter '*.cs' | Sort-Object FullName).FullName
$targets = @{
    'FromAware.Core.Tests.Program' = 'FromAware.Core.Tests\Program.cs'
    'HelperTests' = 'FromAware.Helper.Tests\HelperTests.cs'
    'AppTests' = 'FromAware.App.Tests\AppTests.cs'
}
foreach ($entry in $targets.GetEnumerator()) {
    $file = Join-Path (Join-Path $repo 'tests') $entry.Value
    $exe = Join-Path $out ($entry.Key + '.exe')
    & "$fw\csc.exe" /nologo /platform:x64 /langversion:5 /codepage:65001 /target:exe "/main:$($entry.Key)" "/out:$exe" ($refs | ForEach-Object { "/reference:$_" }) $source $file
    if ($LASTEXITCODE -ne 0) { throw "Test compilation failed for $file" }
    & $exe
    if ($LASTEXITCODE -ne 0) { throw "Test failed for $file" }
}
& (Join-Path $repo 'tests\OfflineQA\OfflineQA.ps1')
