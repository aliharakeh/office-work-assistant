$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot -Parent
$release = Join-Path $root 'bin\Release'
$compiler = Join-Path $env:WINDIR 'Microsoft.NET\Framework\v4.0.30319\csc.exe'
$test = Join-Path $release 'HighlightSmokeTests.exe'
& $compiler /nologo /target:exe "/out:$test" `
    "/reference:$release\OfficeWorkAssistant.exe" "/reference:$release\ClosedXML.dll" `
    /reference:System.Data.dll /reference:System.Xml.dll `
    (Join-Path $PSScriptRoot 'HighlightSmokeTests.cs')
if ($LASTEXITCODE -ne 0) { throw 'Highlight test compilation failed. Build Release first.' }
& $test
if ($LASTEXITCODE -ne 0) { throw 'Highlight smoke tests failed.' }
