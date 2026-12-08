$ErrorActionPreference = 'Stop'
$compiler = Join-Path $env:WINDIR 'Microsoft.NET\Framework64\v4.0.30319\csc.exe'
$output = Join-Path ([System.IO.Path]::GetTempPath()) ('RibbonRegistration.Tests-' + [guid]::NewGuid().ToString('N') + '.dll')
$scripts = @(
    'Script_BOM_Copy.cs',
    'Script_Export_PDF_By_Scheme.cs',
    'ExportProjectPDF_Extension.cs'
) | ForEach-Object { Join-Path $PSScriptRoot "..\scripts\$_" }

try {
    & $compiler /nologo /target:library /warnaserror+ "/out:$output" `
        /reference:System.Windows.Forms.dll /reference:System.Drawing.dll `
        $scripts (Join-Path $PSScriptRoot 'RibbonRegistration.Tests.cs')
    if ($LASTEXITCODE -ne 0) { throw 'Ribbon registration test compilation failed.' }
    $assembly = [System.Reflection.Assembly]::Load([System.IO.File]::ReadAllBytes($output))
    try {
        $result = $assembly.GetType('RibbonRegistrationTests').GetMethod('Run').Invoke($null, @())
    }
    catch {
        throw $_.Exception.ToString()
    }
    if ($result -ne 0) { throw 'Ribbon registration tests failed.' }
}
finally {
    if (Test-Path -LiteralPath $output) { Remove-Item -LiteralPath $output }
}
