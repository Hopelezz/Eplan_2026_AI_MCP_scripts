param(
    [string]$EplanBin = 'C:\Program Files\EPLAN\Platform\2026.0.3\Bin'
)

$ErrorActionPreference = 'Stop'
$compiler = Join-Path $env:WINDIR 'Microsoft.NET\Framework64\v4.0.30319\csc.exe'
$prefix = Join-Path ([System.IO.Path]::GetTempPath()) ('StructureDescriptionsTypical-' + [guid]::NewGuid().ToString('N'))
$contract = $prefix + '.dll'
$test = $prefix + '.tests.dll'
$script = Join-Path $PSScriptRoot '..\SciptTypicals\Structure_Descriptions.cs'
$fixtures = Join-Path $PSScriptRoot 'StructureDescriptionsTypical.Tests.cs'
$workbook = (Resolve-Path (Join-Path $PSScriptRoot '..\scripts\StructureDescriptions.xlsx')).Path

try {
    & $compiler /nologo /target:library /warnaserror+ "/out:$contract" `
        "/reference:$EplanBin\Eplan.EplApi.AFu.dll" `
        "/reference:$EplanBin\Eplan.EplApi.Baseu.dll" $script
    if ($LASTEXITCODE -ne 0) { throw 'EPLAN script compilation failed.' }
    & $compiler /nologo /target:library /warnaserror+ "/out:$test" `
        /reference:System.IO.Compression.dll $script $fixtures
    if ($LASTEXITCODE -ne 0) { throw 'Fixture compilation failed.' }
    $frameworkPowerShell = Join-Path $env:WINDIR 'System32\WindowsPowerShell\v1.0\powershell.exe'
    $testLiteral = $test.Replace("'", "''")
    $workbookLiteral = $workbook.Replace("'", "''")
    $frameworkTest = @"
`$ErrorActionPreference = 'Stop'
if ([AppDomain]::CurrentDomain.GetAssemblies() | Where-Object { `$_.GetName().Name -eq 'System.IO.Compression' }) {
    throw 'Compression was already loaded; the clean-load regression test is invalid.'
}
`$assembly = [Reflection.Assembly]::Load([IO.File]::ReadAllBytes('$testLiteral'))
`$typical = `$assembly.GetType('Structure_Descriptions')
`$load = `$typical.GetMethod('LoadRules', [Reflection.BindingFlags]'Static,NonPublic')
`$rules = `$load.Invoke(`$null, @('$workbookLiteral'))
if (`$rules.Count -ne 4) { throw 'Workbook did not load all four rule sheets.' }
`$result = `$assembly.GetType('StructureDescriptionsTypicalTests').GetMethod('Run').Invoke(`$null, @('$workbookLiteral'))
if (`$result -ne 0) { throw 'eBuild typical tests failed.' }
"@
    $encoded = [Convert]::ToBase64String([Text.Encoding]::Unicode.GetBytes($frameworkTest))
    & $frameworkPowerShell -NoProfile -NonInteractive -EncodedCommand $encoded
    if ($LASTEXITCODE -ne 0) { throw 'The .NET Framework regression test failed.' }
}
finally {
    if (Test-Path -LiteralPath $contract) { Remove-Item -LiteralPath $contract }
    if (Test-Path -LiteralPath $test) { Remove-Item -LiteralPath $test }
}
