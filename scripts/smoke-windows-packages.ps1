#Requires -Version 7.0
param([Parameter(Mandatory)][string]$Version)
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
$dist = (Resolve-Path dist).Path
$msi = Join-Path $dist 'office-janitor.msi'
$setup = Join-Path $dist 'office-janitor-setup.exe'
$portable = Join-Path $dist 'office-janitor.exe'
$installed = Join-Path $env:ProgramFiles 'Office Janitor/office-janitor.exe'
$directory = Split-Path $installed
$installHash = (Get-FileHash -LiteralPath $portable -Algorithm SHA256).Hash

function Invoke-Checked([string]$File, [string]$Arguments) {
    $result = Start-Process -FilePath $File -ArgumentList $Arguments -Wait -PassThru
    if ($result.ExitCode -notin @(0,3010)) { throw "$File failed with exit code $($result.ExitCode)." }
}
function Assert-Installed {
    if ((Get-FileHash -LiteralPath $installed -Algorithm SHA256).Hash -cne $installHash) { throw 'Installed binary differs from portable release.' }
    $machinePath = [Environment]::GetEnvironmentVariable('Path','Machine').Split(';').TrimEnd('\')
    if ($directory -notin $machinePath) { throw 'Installer did not add its directory to machine PATH.' }
    $log = Join-Path $env:RUNNER_TEMP 'office-janitor-help.txt'
    $result = Start-Process -FilePath $installed -ArgumentList '--help' -Wait -PassThru -RedirectStandardOutput $log
    if ($result.ExitCode -ne 0 -or !(Select-String -Quiet -Path $log -Pattern 'usage:')) {
        throw 'Installed CLI did not return its usage text.'
    }
}
function Assert-Uninstalled {
    if (Test-Path -LiteralPath $installed) { throw 'Office Janitor binary still present after uninstall.' }
    if ($directory -in [Environment]::GetEnvironmentVariable('Path','Machine').Split(';').TrimEnd('\')) {
        throw 'Office Janitor PATH entry still present after uninstall.'
    }
}

# Clean install/launch/uninstall checks; none of these execute an Office operation.
Invoke-Checked 'msiexec.exe' "/i `"$msi`" /qn /norestart /l*v `"$env:RUNNER_TEMP/oj-msi-install.log`""
Assert-Installed
Invoke-Checked 'msiexec.exe' "/x `"$msi`" /qn /norestart /l*v `"$env:RUNNER_TEMP/oj-msi-uninstall.log`""
Assert-Uninstalled

Invoke-Checked $setup "/install /quiet /norestart /log `"$env:RUNNER_TEMP/oj-bundle-install.log`""
Assert-Installed
Invoke-Checked $setup "/uninstall /quiet /norestart /log `"$env:RUNNER_TEMP/oj-bundle-uninstall.log`""
Assert-Uninstalled

Invoke-Checked 'choco.exe' "install office-janitor --source `"$dist`" --version $Version.0 --yes --no-progress"
Assert-Installed
Invoke-Checked 'choco.exe' 'uninstall office-janitor --yes --no-progress'
Assert-Uninstalled
