# Windows x64 portable bootstrap. This installs Office Janitor, not Microsoft Office.
# Inspect this source before using it via Invoke-RestMethod | Invoke-Expression.
& {
    $ErrorActionPreference = 'Stop'
    $arch = if ($env:PROCESSOR_ARCHITEW6432) { $env:PROCESSOR_ARCHITEW6432 } else { $env:PROCESSOR_ARCHITECTURE }
    if ($env:OS -ne 'Windows_NT' -or $arch -ne 'AMD64') {
        throw 'Office Janitor portable downloads require x64 Windows.'
    }
    if (-not $env:LOCALAPPDATA) {
        throw 'LOCALAPPDATA is not available. Download and verify the portable EXE manually instead.'
    }

    $repository = 'supermarsx/office-janitor'
    $exeName = 'office-janitor.exe'
    $checksumName = 'checksums.sha256'
    $root = Join-Path $env:LOCALAPPDATA 'Programs\OfficeJanitor'
    $destination = Join-Path $root $exeName
    $work = $null
    $tls = [Net.ServicePointManager]::SecurityProtocol
    try {
        if ($PSVersionTable.PSEdition -eq 'Desktop') {
            [Net.ServicePointManager]::SecurityProtocol = $tls -bor [Net.SecurityProtocolType]::Tls12
        }
        $release = Invoke-RestMethod -Uri "https://api.github.com/repos/$repository/releases/latest" -Headers @{
            Accept = 'application/vnd.github+json'
        } -UserAgent 'Office-Janitor-Portable-Installer'
        $tag = $release.tag_name
        if ($release.draft -or $release.prerelease -or $tag -notmatch '^v?\d{2}\.\d+(?:\.\d+)?$') {
            throw 'Cannot identify a supported stable Office Janitor release.'
        }

        function Get-VerifiedAsset([string]$Name, [long]$MaximumSize) {
            $matches = @($release.assets | Where-Object { $_.name -ceq $Name })
            if ($matches.Count -ne 1) {
                throw "Expected one $Name asset on release $tag."
            }
            $asset = $matches[0]
            $expected = "https://github.com/$repository/releases/download/$tag/$Name"
            if ($asset.browser_download_url -cne $expected -or $asset.state -ne 'uploaded' -or
                $asset.size -lt 1 -or $asset.size -gt $MaximumSize) {
                throw "Unexpected URL, state, or size for $Name on release $tag."
            }
            return $asset
        }

        $sumAsset = Get-VerifiedAsset $checksumName 65536
        $exeAsset = Get-VerifiedAsset $exeName 134217728
        New-Item -ItemType Directory -Path $root -Force | Out-Null
        $work = Join-Path $root ([Guid]::NewGuid().ToString('N'))
        New-Item -ItemType Directory -Path $work | Out-Null
        $sumPath = Join-Path $work $checksumName
        $exePath = Join-Path $work $exeName
        Invoke-WebRequest -UseBasicParsing -Uri $sumAsset.browser_download_url -OutFile $sumPath
        if ((Get-Item -LiteralPath $sumPath).Length -ne $sumAsset.size) {
            throw 'Checksum file size did not match the release metadata.'
        }
        $digests = @(
            foreach ($line in Get-Content -LiteralPath $sumPath -Encoding UTF8) {
                if ($line -cmatch '^([0-9A-Fa-f]{64})[ \t]+\*?office-janitor\.exe$') {
                    $Matches[1]
                }
            }
        )
        if ($digests.Count -ne 1) {
            throw 'Expected exactly one SHA-256 entry for office-janitor.exe.'
        }

        Invoke-WebRequest -UseBasicParsing -Uri $exeAsset.browser_download_url -OutFile $exePath
        if ((Get-Item -LiteralPath $exePath).Length -ne $exeAsset.size) {
            throw 'Portable EXE size did not match the release metadata.'
        }
        if ((Get-FileHash -LiteralPath $exePath -Algorithm SHA256).Hash -ine $digests[0]) {
            throw 'Portable EXE SHA-256 did not match. The existing installation was not changed.'
        }

        if (Test-Path -LiteralPath $destination -PathType Leaf) {
            [IO.File]::Replace($exePath, $destination, [NullString]::Value)
        } else {
            [IO.File]::Move($exePath, $destination)
        }
        Write-Host "Office Janitor $tag verified and saved to:"
        Write-Host "  $destination"
        Write-Host 'Nothing was launched. No Office, PATH, or administrator settings were changed.'
    } finally {
        if ($work -and (Test-Path -LiteralPath $work -PathType Container)) {
            Remove-Item -LiteralPath $work -Recurse -Force
        }
        if ($PSVersionTable.PSEdition -eq 'Desktop') {
            [Net.ServicePointManager]::SecurityProtocol = $tls
        }
    }
}
