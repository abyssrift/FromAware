[CmdletBinding()]
param([string]$Binary = (Join-Path $PSScriptRoot '..\..\dist\FromAware.exe'))
$ErrorActionPreference = 'Stop'
$framework = Join-Path $env:WINDIR 'Microsoft.NET\Framework64\v4.0.30319'
$qa = Join-Path ([IO.Path]::GetTempPath()) ('FromAware-tests-' + [Guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $qa | Out-Null
Copy-Item -LiteralPath $Binary -Destination (Join-Path $qa 'FromAware.exe')
Push-Location -LiteralPath $qa
try {
    foreach ($test in 'Mailboxes','FakeCom','Protocol','Capture') {
        $source = Join-Path $PSScriptRoot ($test + '.cs')
        $out = Join-Path $qa ($test + '.exe')
        & "$framework\csc.exe" /nologo /platform:x64 /target:exe "/out:$out" /r:FromAware.exe $source
        if ($LASTEXITCODE -ne 0) { throw "Compilation failed for $test" }
        if ($test -eq 'Capture') { & $out .\FromAware.exe } else { & $out }
        if ($LASTEXITCODE -ne 0) { throw "$test failed" }
    }
    Write-Host "Offline QA passed. Sample image is in $qa"
} finally { Pop-Location }
