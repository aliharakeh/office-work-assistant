$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot -Parent
$release = Join-Path $root 'bin\Release'
$compiler = Join-Path $env:WINDIR 'Microsoft.NET\Framework\v4.0.30319\csc.exe'
$test = Join-Path $release 'SheetUpdateSmokeTests.exe'
& $compiler /nologo /target:exe "/out:$test" `
    "/reference:$release\OfficeWorkAssistant.exe" "/reference:$release\ClosedXML.dll" `
    /reference:System.Data.dll /reference:System.Xml.dll /reference:System.IO.Compression.dll `
    /reference:System.IO.Compression.FileSystem.dll `
    (Join-Path $PSScriptRoot 'SheetUpdateSmokeTests.cs')
if ($LASTEXITCODE -ne 0) { throw 'Sheet update test compilation failed. Build Release first.' }
& $test
if ($LASTEXITCODE -ne 0) { throw 'Sheet update smoke tests failed.' }
