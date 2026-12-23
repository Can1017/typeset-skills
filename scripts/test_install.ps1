$ErrorActionPreference = 'Stop'
$env:USERPROFILE = Join-Path ([IO.Path]::GetTempPath()) ([guid]::NewGuid().ToString())
$Installer = Join-Path (Split-Path $PSScriptRoot) 'install.ps1'
$Engine = (Get-Process -Id $PID).Path
$Temp = $env:USERPROFILE
$Parent = Join-Path $Temp '.codex/skills'
$Other = Join-Path $Temp 'other'
$Link = Join-Path $Parent 'ppt-typeset'
New-Item -ItemType Directory -Path $Parent, $Other -Force | Out-Null
function Invoke-TestInstaller {
    & $Engine -NoProfile -ExecutionPolicy Bypass -File $Installer @args
    if ($LASTEXITCODE -ne 0) { throw "Installer failed ($LASTEXITCODE)" }
}
foreach ($Flags in @(@('-Update','-Uninstall'), @('-Update','-Doctor'), @('-Uninstall','-Doctor'))) {
    $ErrorActionPreference = 'Continue'
    $Message = & $Engine -NoProfile -ExecutionPolicy Bypass -File $Installer ppt-typeset @Flags 2>&1
    $ErrorActionPreference = 'Stop'
    if ($LASTEXITCODE -eq 0 -or ($Message -join ' ') -notmatch 'Select only one' -or (Test-Path $Link)) { throw "Accepted conflicting flags $Flags" }
}
Invoke-TestInstaller ppt-typeset
Invoke-TestInstaller ppt-typeset
if ((Get-Item $Link).LinkType -ne 'Junction') { throw 'Expected junction' }
if (Test-Path (Join-Path $Parent 'doc-typeset')) { throw 'Selected both skills' }
Invoke-TestInstaller ppt-typeset -Uninstall
if (Test-Path $Link) { throw 'Failed to remove owned link' }
New-Item -ItemType Junction -Path $Link -Target $Other | Out-Null
Invoke-TestInstaller ppt-typeset -Uninstall
if (-not (Test-Path $Link)) { throw 'Removed foreign link' }
Invoke-TestInstaller ppt-typeset -Force
if (-not (Test-Path $Other)) { throw 'Removed foreign destination' }
Invoke-TestInstaller ppt-typeset -Uninstall
New-Item -ItemType Directory -Path $Link | Out-Null
Invoke-TestInstaller ppt-typeset -Uninstall
if (-not (Test-Path $Link)) { throw 'Removed real directory' }
& $Engine -NoProfile -ExecutionPolicy Bypass -File $Installer ppt-typeset -Force
if ($LASTEXITCODE -eq 0 -or (Get-Item $Link).LinkType -or -not (Test-Path $Link)) {
    throw 'Force replaced a real directory'
}
$Diag = & $Engine -NoProfile -ExecutionPolicy Bypass -File $Installer ppt-typeset -Doctor
if (($Diag -join ' ') -notmatch 'doctor \(ppt-typeset\)') { throw 'Incorrect diagnosis target' }
# Simulate a PATH containing only the Python launcher, then only uv.
$Bin = Join-Path $Temp 'tools'
New-Item -ItemType Directory -Path $Bin | Out-Null
$OriginalPath = $env:PATH
try {
    $env:PATH = "$Bin;$env:SystemRoot\System32"
    foreach ($Tool in @('py', 'uv')) {
        $Stub = Join-Path $Bin "$Tool.cmd"
        Set-Content -Path $Stub -Encoding Ascii -Value "@echo off`r`necho $Tool %*`r`nexit /b 0"
        $Diag = & $Engine -NoProfile -ExecutionPolicy Bypass -File $Installer ppt-typeset -Doctor
        if ($LASTEXITCODE -ne 0 -or ($Diag -join ' ') -notmatch "$Tool .*doctor.py.*--skill ppt-typeset") {
            throw "Doctor did not fall back to $Tool"
        }
        Remove-Item -LiteralPath $Stub
    }
} finally {
    $env:PATH = $OriginalPath
}
exit 0
