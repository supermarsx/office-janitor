# Runs the actual quick-start script against inert local downloads. No network or EXE execution.
$ErrorActionPreference = 'Stop'
$source = Get-Content -LiteralPath (Join-Path $PSScriptRoot 'install-portable.ps1') -Raw
$temp = Join-Path ([IO.Path]::GetTempPath()) ([Guid]::NewGuid().ToString('N'))
$before = @{ OS = $env:OS; PROCESSOR_ARCHITECTURE = $env:PROCESSOR_ARCHITECTURE;
    PROCESSOR_ARCHITEW6432 = $env:PROCESSOR_ARCHITEW6432; LOCALAPPDATA = $env:LOCALAPPDATA }
$bytes = [Text.Encoding]::UTF8.GetBytes('Office Janitor inert fixture')
$hash = ([BitConverter]::ToString([Security.Cryptography.SHA256]::Create().ComputeHash($bytes))).Replace('-', '').ToLowerInvariant()
$exeUrl = 'https://github.com/supermarsx/office-janitor/releases/download/26.21/office-janitor.exe'
$sumUrl = 'https://github.com/supermarsx/office-janitor/releases/download/26.21/checksums.sha256'
$mode = ''
$payload = $bytes
$manifest = ''
$fetches = 0

function Invoke-RestMethod {
    param([string]$Uri, $Headers, [string]$UserAgent)
    if ($Uri -cne 'https://api.github.com/repos/supermarsx/office-janitor/releases/latest') {
        throw "Unexpected metadata URL: $Uri"
    }
    $assetUrl = if ($mode -eq 'foreign') { 'https://example.invalid/office-janitor.exe' } else { $exeUrl }
    return @{ tag_name = '26.21'; draft = $false; prerelease = ($mode -eq 'prerelease'); assets = @(
        @{ name = 'checksums.sha256'; size = [Text.Encoding]::UTF8.GetByteCount($manifest); state = 'uploaded'; browser_download_url = $sumUrl }
        @{ name = 'office-janitor.exe'; size = $bytes.Length; state = 'uploaded'; browser_download_url = $assetUrl }
    ) }
}

function Invoke-WebRequest {
    param([switch]$UseBasicParsing, [string]$Uri, [string]$OutFile)
    $script:fetches++
    if ($Uri -ceq $sumUrl) {
        [IO.File]::WriteAllText($OutFile, $manifest, [Text.UTF8Encoding]::new($false))
    } elseif ($Uri -ceq $exeUrl) {
        [IO.File]::WriteAllBytes($OutFile, $payload)
    } else {
        throw "Unexpected download URL: $Uri"
    }
}

try {
    $env:OS = 'Windows_NT'
    $env:PROCESSOR_ARCHITECTURE = 'AMD64'
    $env:PROCESSOR_ARCHITEW6432 = $null
    $env:LOCALAPPDATA = $temp
    $destination = Join-Path $temp 'Programs/OfficeJanitor/office-janitor.exe'
    $manifest = "$hash  office-janitor.exe`n"
    Invoke-Expression $source
    if ((Get-FileHash -LiteralPath $destination).Hash -ine $hash -or $fetches -ne 2) {
        throw 'Verified first install did not write the expected bytes.'
    }
    [IO.File]::WriteAllText($destination, 'old local copy')
    Invoke-Expression $source
    if ((Get-FileHash -LiteralPath $destination).Hash -ine $hash -or $fetches -ne 4) {
        throw 'Verified replacement did not write the expected bytes.'
    }

    $scenarios = @{
        wrongHash = 'SHA-256 did not match'
        duplicate = 'exactly one SHA-256 entry'
        foreign = 'Unexpected URL'
        prerelease = 'stable Office Janitor release'
        arm = 'x64 Windows'
        wrongSize = 'EXE size did not match'
    }
    foreach ($case in $scenarios.GetEnumerator()) {
        $mode = $case.Key
        $payload = $bytes
        $manifest = "$hash  office-janitor.exe`n"
        $env:PROCESSOR_ARCHITECTURE = 'AMD64'
        switch ($mode) {
            wrongHash { $manifest = ('0' * 64) + "  office-janitor.exe`n" }
            duplicate { $manifest += $manifest }
            arm { $env:PROCESSOR_ARCHITECTURE = 'ARM64' }
            wrongSize { $payload = [byte[]](42) }
        }
        $caught = ''
        try { Invoke-Expression $source } catch { $caught = $_.Exception.Message }
        if ($caught -notlike "*$($case.Value)*") {
            throw "$mode failed with unexpected result: $caught"
        }
        if ((Get-FileHash -LiteralPath $destination).Hash -ine $hash) {
            throw "$mode altered the verified EXE."
        }
        if (@(Get-ChildItem -LiteralPath (Split-Path $destination) -Force).Count -ne 1) {
            throw "$mode left temporary files in the portable folder."
        }
    }
    Write-Host 'PASS: verified install and replacement; rejected checksum, URL, release, size, and architecture failures.'
} finally {
    foreach ($entry in $before.GetEnumerator()) {
        [Environment]::SetEnvironmentVariable($entry.Key, $entry.Value)
    }
    if (Test-Path -LiteralPath $temp) { Remove-Item -LiteralPath $temp -Recurse -Force }
}
