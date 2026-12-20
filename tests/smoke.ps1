$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
$cscript = Join-Path $env:SystemRoot 'System32\cscript.exe'
$directory = Join-Path ([IO.Path]::GetTempPath()) ([guid]::NewGuid().ToString())
$source = 'WScript.Echo "hello"'

function Invoke-Script($scriptName, $inputPath, [switch]$ExpectRejection) {
    # Batch mode (//B) suppresses WScript.Echo even on success.
    $result = & $cscript //nologo //I //T:10 (Join-Path $root $scriptName) $inputPath 2>&1
    if ($ExpectRejection) {
        # One stderr record and no recovered text, even for a partly valid file.
        if ($LASTEXITCODE -ne 1 -or $result -isnot [System.Management.Automation.ErrorRecord] -or
            -not $result.ToString().Contains($inputPath)) {
            throw "$scriptName did not reject the input cleanly: $result"
        }
        return
    }
    if ($LASTEXITCODE -ne 0) {
        throw "$scriptName exited with code $LASTEXITCODE. $result"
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
    $banner = "Microsoft (R) Windows Script Host Version 5.812`r`n" +
        "Copyright (C) Microsoft Corporation. All rights reserved.`r`n`r`n"
    foreach ($wrapper in @($classic, "$banner$classic")) {
        [IO.File]::WriteAllText($outputPath, "$wrapper`r`n", [Text.Encoding]::ASCII)
        $decoded = Invoke-Script 'vbs_defuscator.vbs' $outputPath
        if ($decoded -cne $source) {
            throw 'The classic wrapper did not round-trip the source.'
        }
    }

    $letters = 'Execute chr(-1+CLng(&H42))&chr(132/CLng(&H2))&chr(CLng(&H44)-1)&vbCrlf'
    [IO.File]::WriteAllText($outputPath, $letters, [Text.Encoding]::ASCII)
    if ((Invoke-Script 'vbs_defuscator.vbs' $outputPath) -cne 'ABC') {
        throw 'The decoder did not recover all three classic character forms.'
    }

    Invoke-Script 'vbs_defuscator.vbs' (Join-Path $directory 'missing.vbs') -ExpectRejection
    $invalidWrappers = @(
        ''
        'Execute "not a classic wrapper"'
        'Execute chr(1/CLng(&H0))&vbCrLf'
        'Execute chr(1/CLng(&H2))&vbCrLf'
        'Execute chr(255+CLng(&H1))&vbCrLf'
        $classic.Replace('Execute ', 'Execute unexpected ')
        "unrecognized header`r`n$classic"
        "$classic`r`nextra"
        "$banner$classic`r`nextra"
    )
    foreach ($invalid in $invalidWrappers) {
        [IO.File]::WriteAllText($outputPath, $invalid, [Text.Encoding]::ASCII)
        Invoke-Script 'vbs_defuscator.vbs' $outputPath -ExpectRejection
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
    Write-Output 'Passed classic round-trip, decoder rejection, ROT47 payload, and Base64 payload tests.'
} finally {
    Remove-Item -LiteralPath $inputPath, $outputPath -ErrorAction SilentlyContinue
    Remove-Item -LiteralPath $directory
}
