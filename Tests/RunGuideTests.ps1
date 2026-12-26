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
# The parts do not depend on each other (each has its own temp folder), so they run at the same time.
$folder = if ($Pictures) { (Resolve-Path $Pictures).Path } else { '-' }
$runs = foreach ($part in 'logic', 'options', 'styles', 'pages', 'menu') {
    $output = [IO.Path]::GetTempFileName()
    $process = Start-Process $test -ArgumentList "`"$folder`"", $part -NoNewWindow -PassThru -RedirectStandardOutput $output
    # Read now, or the exit code is lost.
    $null = $process.Handle
    @{ Part = $part; Process = $process; Output = $output }
}
$failed = @()
foreach ($run in $runs) {
    $run.Process.WaitForExit()
    Get-Content $run.Output
    Remove-Item $run.Output
    if ($run.Process.ExitCode -ne 0) { $failed += $run.Part }
}
if ($failed) { throw "Guided mode smoke tests failed: $($failed -join ', ')." }
