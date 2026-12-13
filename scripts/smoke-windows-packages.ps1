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

function Invoke-Checked {
    param(
        [Parameter(Mandatory)][string]$Label,
        [Parameter(Mandatory)][string]$File,
        [Parameter(Mandatory)][string]$Arguments,
        [int]$TimeoutSeconds = 120,
        [int[]]$AllowedExitCodes = @(0,3010),
        [string]$Stdout,
        [string]$Stderr
    )
    Write-Host "Starting smoke phase: $Label (timeout: $TimeoutSeconds s)"
    $start = @{FilePath=$File; ArgumentList=$Arguments; PassThru=$true}
    if ($Stdout) { $start.RedirectStandardOutput = $Stdout }
    if ($Stderr) { $start.RedirectStandardError = $Stderr }
    $process = Start-Process @start
    try {
        if (!$process.WaitForExit($TimeoutSeconds * 1000)) {
            try { $process.Kill($true) } catch { Write-Warning "Could not terminate smoke process: $_" }
            throw "Smoke phase '$Label' exceeded $TimeoutSeconds seconds."
        }
        if ($process.ExitCode -notin $AllowedExitCodes) {
            throw "Smoke phase '$Label' failed with exit code $($process.ExitCode)."
        }
        Write-Host "Passed smoke phase: $Label"
    } finally {
        $process.Dispose()
    }
}
function Assert-Installed([string]$Method) {
    if ((Get-FileHash -LiteralPath $installed -Algorithm SHA256).Hash -cne $installHash) { throw "$Method payload differs from portable release." }
    $machinePath = [Environment]::GetEnvironmentVariable('Path','Machine').Split(';').TrimEnd('\')
    if ($directory -notin $machinePath) { throw "$Method did not add its directory to machine PATH." }
    $log = Join-Path $env:RUNNER_TEMP "oj-$Method-help.log"
    $err = Join-Path $env:RUNNER_TEMP "oj-$Method-help-stderr.log"
    Invoke-Checked -Label "$Method CLI help" -File $installed -Arguments '--help' -TimeoutSeconds 60 -AllowedExitCodes @(0) -Stdout $log -Stderr $err
    if (!(Select-String -Quiet -Path $log -Pattern 'usage:')) {
        throw "$Method installed CLI did not return its usage text."
    }
}
function Assert-Uninstalled {
    if (Test-Path -LiteralPath $installed) { throw 'Office Janitor binary still present after uninstall.' }
    if ($directory -in [Environment]::GetEnvironmentVariable('Path','Machine').Split(';').TrimEnd('\')) {
        throw 'Office Janitor PATH entry still present after uninstall.'
    }
}

# Clean install/launch/uninstall checks; none of these execute an Office operation.
Invoke-Checked 'MSI install' 'msiexec.exe' "/i `"$msi`" /qn /norestart /l*v `"$env:RUNNER_TEMP/oj-msi-install.log`""
Assert-Installed 'msi'
Invoke-Checked 'MSI uninstall' 'msiexec.exe' "/x `"$msi`" /qn /norestart /l*v `"$env:RUNNER_TEMP/oj-msi-uninstall.log`""
Assert-Uninstalled

Invoke-Checked 'Setup install' $setup "/install /quiet /norestart /log `"$env:RUNNER_TEMP/oj-bundle-install.log`""
Assert-Installed 'setup'
Invoke-Checked 'Setup uninstall' $setup "/uninstall /quiet /norestart /log `"$env:RUNNER_TEMP/oj-bundle-uninstall.log`""
Assert-Uninstalled

Invoke-Checked 'Chocolatey install' 'choco.exe' "install office-janitor --source `"$dist`" --version $Version.0 --yes --no-progress" -Stdout (Join-Path $env:RUNNER_TEMP 'oj-choco-install.log') -Stderr (Join-Path $env:RUNNER_TEMP 'oj-choco-install-stderr.log')
Assert-Installed 'choco'
Invoke-Checked 'Chocolatey uninstall' 'choco.exe' 'uninstall office-janitor --yes --no-progress' -Stdout (Join-Path $env:RUNNER_TEMP 'oj-choco-uninstall.log') -Stderr (Join-Path $env:RUNNER_TEMP 'oj-choco-uninstall-stderr.log')
Assert-Uninstalled
