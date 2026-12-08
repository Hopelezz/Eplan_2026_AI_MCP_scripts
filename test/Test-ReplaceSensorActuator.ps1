param(
    [string]$EplanBin = 'C:\Program Files\EPLAN\Platform\2026.0.3\Bin'
)

$ErrorActionPreference = 'Stop'
$compiler = Join-Path $env:WINDIR 'Microsoft.NET\Framework64\v4.0.30319\csc.exe'
$output = Join-Path ([System.IO.Path]::GetTempPath()) ('ReplaceSensorActuator.Tests-' + [guid]::NewGuid().ToString('N') + '.dll')
$script = Join-Path $PSScriptRoot '..\scripts\Script_Exchange_Macro_SensorActuator.cs'
$tests = Join-Path $PSScriptRoot 'ReplaceSensorActuator.Tests.cs'

try {
    & $compiler /nologo /target:library /warnaserror+ "/out:$output" `
        "/reference:$EplanBin\Eplan.EplApi.AFu.dll" `
        "/reference:$EplanBin\Eplan.EplApi.Baseu.dll" `
        "/reference:$EplanBin\Eplan.EplApi.Guiu.dll" `
        "/reference:$EplanBin\Eplan.EplApi.DataModelu.dll" `
        "/reference:$EplanBin\Eplan.EplApi.HEServicesu.dll" `
        /reference:System.Windows.Forms.dll $script $tests
    if ($LASTEXITCODE -ne 0) { throw 'Sensor/actuator script or API contract compilation failed.' }
    $assembly = [System.Reflection.Assembly]::Load([System.IO.File]::ReadAllBytes($output))
    $result = $assembly.GetType('ReplaceSensorActuatorTests').GetMethod('Run').Invoke($null, @())
    if ($result -ne 0) { throw 'Sensor/actuator tests failed.' }
}
finally {
    if (Test-Path -LiteralPath $output) { Remove-Item -LiteralPath $output }
}
