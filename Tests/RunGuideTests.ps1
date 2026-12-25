param([string]$Pictures)
$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot -Parent
$release = Join-Path $root 'bin\Release'
$compiler = Join-Path $env:WINDIR 'Microsoft.NET\Framework\v4.0.30319\csc.exe'
$framework = Join-Path ${env:ProgramFiles(x86)} 'Reference Assemblies\Microsoft\Framework\.NETFramework\v4.8'
$test = Join-Path $release 'GuideSmokeTests.exe'
& $compiler /nologo /target:exe "/out:$test" `
    "/reference:$release\OfficeWorkAssistant.exe" /reference:System.Data.dll /reference:System.Xml.dll `
    "/reference:$framework\WindowsBase.dll" "/reference:$framework\PresentationCore.dll" `
    "/reference:$framework\PresentationFramework.dll" /reference:System.Xaml.dll `
    (Join-Path $PSScriptRoot 'GuideSmokeTests.cs')
if ($LASTEXITCODE -ne 0) { throw 'Guided mode test compilation failed. Build Release first.' }
if ($Pictures) { & $test $Pictures } else { & $test }
if ($LASTEXITCODE -ne 0) { throw 'Guided mode smoke tests failed.' }
