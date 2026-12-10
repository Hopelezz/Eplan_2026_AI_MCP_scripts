param(
    [string]$EplanBin = 'C:\Program Files\EPLAN\Platform\2026.0.3\Bin'
)

$ErrorActionPreference = 'Stop'
$compiler = Join-Path $env:WINDIR 'Microsoft.NET\Framework64\v4.0.30319\csc.exe'
$output = Join-Path ([System.IO.Path]::GetTempPath()) ('CollectStructureIdentifierData.Tests-' + [guid]::NewGuid().ToString('N') + '.dll')
$script = Join-Path $PSScriptRoot '..\scripts\Script_Collect_Structure_Identifier_Data.cs'
$tests = Join-Path $PSScriptRoot 'CollectStructureIdentifierData.Tests.cs'

try {
    & $compiler /nologo /target:library /warnaserror+ "/out:$output" `
        "/reference:$EplanBin\Eplan.EplApi.AFu.dll" `
        "/reference:$EplanBin\Eplan.EplApi.Baseu.dll" `
        "/reference:$EplanBin\Eplan.EplApi.DataModelu.dll" `
        "/reference:$EplanBin\Eplan.EplApi.HEServicesu.dll" `
        /reference:System.Windows.Forms.dll $script $tests
    if ($LASTEXITCODE -ne 0) { throw 'Structure diagnostic compilation failed.' }
    $assembly = [System.Reflection.Assembly]::Load([System.IO.File]::ReadAllBytes($output))
    $result = $assembly.GetType('CollectStructureIdentifierDataTests').GetMethod('Run').Invoke($null, @())
    if ($result -ne 0) { throw 'Structure diagnostic tests failed.' }
}
finally {
    if (Test-Path -LiteralPath $output) { Remove-Item -LiteralPath $output }
}
