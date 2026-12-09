$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot -Parent
$release = Join-Path $root 'bin\Release'
$compiler = Join-Path $env:WINDIR 'Microsoft.NET\Framework\v4.0.30319\csc.exe'
$framework = Join-Path ${env:ProgramFiles(x86)} 'Reference Assemblies\Microsoft\Framework\.NETFramework\v4.8'
$test = Join-Path $release 'AnalysisSmokeTests.exe'
& $compiler /nologo /target:exe "/out:$test" `
    "/reference:$release\OfficeWorkAssistant.exe" "/reference:$release\ClosedXML.dll" `
    "/reference:$release\DocumentFormat.OpenXml.dll" "/reference:$framework\WindowsBase.dll" `
    /reference:System.Data.dll /reference:System.Xml.dll /reference:System.IO.Compression.dll `
    /reference:System.IO.Compression.FileSystem.dll `
    (Join-Path $PSScriptRoot 'AnalysisSmokeTests.cs')
if ($LASTEXITCODE -ne 0) { throw 'Analysis test compilation failed. Build Release first.' }
& $test
if ($LASTEXITCODE -ne 0) { throw 'Load folder, group, summarize and chart smoke tests failed.' }
