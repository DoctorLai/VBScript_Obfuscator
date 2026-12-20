$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
$cscript = Join-Path $env:SystemRoot 'System32\cscript.exe'
$directory = Join-Path ([IO.Path]::GetTempPath()) ([guid]::NewGuid().ToString())
$source = 'WScript.Echo "hello"'

function Invoke-Script($scriptName, $inputPath) {
    # Batch mode (//B) suppresses WScript.Echo even on success.
    $result = & $cscript //nologo //I //T:10 (Join-Path $root $scriptName) $inputPath
    if ($LASTEXITCODE -ne 0) {
        throw "$scriptName exited with code $LASTEXITCODE"
    }
    $output = ($result -join "`r`n").TrimEnd("`r", "`n")
    if (-not $output) {
        throw "$scriptName produced no output."
    }
    return $output
}

New-Item -ItemType Directory -Path $directory | Out-Null
try {
    $inputPath = Join-Path $directory 'source input.vbs'
    $outputPath = Join-Path $directory 'generated.vbs'
    [IO.File]::WriteAllText($inputPath, $source, [Text.Encoding]::ASCII)

    $classic = Invoke-Script 'vbs_obfuscator.vbs' $inputPath
    [IO.File]::WriteAllText($outputPath, $classic, [Text.Encoding]::ASCII)
    $decoded = Invoke-Script 'vbs_defuscator.vbs' $outputPath
    if ($decoded -cne $source) {
        throw 'The classic wrapper did not round-trip the source.'
    }

    $rot47 = Invoke-Script 'vbs_rot47_obfuscator.vbs' $inputPath
    if (($rot47 -split '\r?\n')[-1] -cne 'Execute l("($4C:AE]t49@ Q96==@Q")') {
        throw 'The ROT47 wrapper did not contain the expected payload.'
    }

    $base64 = Invoke-Script 'vbs_obfuscator_base64.vbs' $inputPath
    $payload = [regex]::Match($base64, '(?m)^Execute l\("([A-Za-z0-9+/=]+)"\)\r?$')
    if (-not $payload.Success -or
        [Text.Encoding]::UTF8.GetString([Convert]::FromBase64String($payload.Groups[1].Value)) -cne $source) {
        throw 'The Base64 wrapper did not contain the expected payload.'
    }
    Write-Output 'Passed classic round-trip, ROT47 payload, and Base64 payload tests.'
} finally {
    Remove-Item -LiteralPath $inputPath, $outputPath -ErrorAction SilentlyContinue
    Remove-Item -LiteralPath $directory
}
