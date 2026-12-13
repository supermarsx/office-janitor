#Requires -Version 7.0
param(
    [Parameter(Mandatory)][ValidatePattern('^[0-9]{2}\.[1-9][0-9]{0,4}$')][string]$Version,
    [string]$Wix = 'wix'
)
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
Push-Location (Split-Path $PSScriptRoot -Parent)
try {
    $dist = (Resolve-Path dist).Path
    $portable = Join-Path $dist 'office-janitor.exe'
    if ((Get-Item -LiteralPath $portable).Length -lt 2) { throw 'Empty portable payload.' }
    $year, $release = $Version.Split('.')
    if ([int]$release -gt 65535) { throw 'Rolling number exceeds MSI version range.' }
    $msiVersion = "$year.0.$release"
    $chocoVersion = "$Version.0"
    $productCode = & python -c "import sys,uuid;print(uuid.uuid5(uuid.UUID('25c09e5a-fe06-48a4-9e37-89fa89c52771'),sys.argv[1]))" $Version
    if ($LASTEXITCODE -ne 0 -or $productCode -notmatch '^[a-f0-9-]{36}$') { throw 'Could not derive the product code.' }
    $msi = Join-Path $dist 'office-janitor.msi'
    $setup = Join-Path $dist 'office-janitor-setup.exe'
    & $Wix build installer/office-janitor.wxs -arch x64 -d "Dist=$dist" -d "PackageVersion=$msiVersion" -d "ProductCode=$productCode" -out $msi
    if ($LASTEXITCODE -ne 0 -or !(Test-Path -LiteralPath $msi -PathType Leaf)) { throw 'MSI build failed.' }
    & $Wix build installer/setup.wxs -arch x64 -ext WixToolset.BootstrapperApplications.wixext/5.0.2 -d "Dist=$dist" -d "PackageVersion=$msiVersion" -out $setup
    if ($LASTEXITCODE -ne 0 -or !(Test-Path -LiteralPath $setup -PathType Leaf)) { throw 'Setup build failed.' }

    $work = Join-Path ([IO.Path]::GetTempPath()) "oj-nupkg-$([guid]::NewGuid().ToString('N'))"
    New-Item -ItemType Directory -Path "$work/tools" | Out-Null
    try {
        Copy-Item -LiteralPath $msi -Destination "$work/tools/office-janitor.msi"
        Copy-Item -LiteralPath 'license.md' -Destination "$work/tools/LICENSE.txt"
        $metadata = @"
<?xml version="1.0" encoding="utf-8"?>
<package xmlns="http://schemas.microsoft.com/packaging/2010/07/nuspec.xsd">
  <metadata>
    <id>office-janitor</id>
    <version>$chocoVersion</version>
    <title>Office Janitor</title>
    <authors>supermarsx</authors>
    <owners>supermarsx</owners>
    <projectUrl>https://github.com/supermarsx/office-janitor</projectUrl>
    <licenseUrl>https://github.com/supermarsx/office-janitor/blob/main/license.md</licenseUrl>
    <requireLicenseAcceptance>false</requireLicenseAcceptance>
    <description>Office Janitor is a Windows command-line utility for inspecting, repairing and cleaning up Microsoft Office installations. The installer only installs Office Janitor; no Office operation is run automatically.</description>
    <tags>office windows cli admin</tags>
  </metadata>
  <files><file src="tools\**" target="tools" /></files>
</package>
"@
        Set-Content -LiteralPath "$work/office-janitor.nuspec" -Value $metadata -Encoding utf8NoBOM
        $expectedHash = (Get-FileHash -LiteralPath $msi -Algorithm SHA256).Hash
        @"
`$ErrorActionPreference = 'Stop'
`$msi = Join-Path `$PSScriptRoot 'office-janitor.msi'
if ([Runtime.InteropServices.RuntimeInformation]::OSArchitecture -ne 'X64') { throw 'Office Janitor requires x64 Windows.' }
# Chocolatey's embedded PowerShell host need not expose Get-FileHash.
`$sha256 = [Security.Cryptography.SHA256]::Create()
try {
    `$stream = [IO.File]::OpenRead(`$msi)
    try {
        `$actualHash = [BitConverter]::ToString(`$sha256.ComputeHash(`$stream)).Replace('-', '')
    } finally {
        `$stream.Dispose()
    }
} finally {
    `$sha256.Dispose()
}
if (`$actualHash -cne '$expectedHash') { throw 'Embedded MSI checksum mismatch.' }
Install-ChocolateyInstallPackage -PackageName 'office-janitor' -FileType 'msi' -File `$msi -SilentArgs '/qn /norestart' -ValidExitCodes @(0,3010)
"@ | Set-Content -LiteralPath "$work/tools/chocolateyInstall.ps1" -Encoding utf8NoBOM
        @"
`$ErrorActionPreference = 'Stop'
`$code = '{$productCode}'
`$key = "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\`$code"
if (Test-Path -LiteralPath `$key) {
    Uninstall-ChocolateyPackage -PackageName 'office-janitor' -FileType 'msi' -File '' -SilentArgs "`$code /qn /norestart" -ValidExitCodes @(0,1605,1614,3010)
}
"@ | Set-Content -LiteralPath "$work/tools/chocolateyUninstall.ps1" -Encoding utf8NoBOM
        & choco pack "$work/office-janitor.nuspec" --output-directory "$dist"
        if ($LASTEXITCODE -ne 0 -or !(Test-Path -LiteralPath (Join-Path $dist "office-janitor.$chocoVersion.nupkg"))) {
            throw 'Chocolatey pack failed.'
        }
    } finally {
        Remove-Item -LiteralPath $work -Recurse -Force
    }
} finally {
    Pop-Location
}
