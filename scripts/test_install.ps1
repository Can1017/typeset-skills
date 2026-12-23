$ErrorActionPreference = 'Stop'
$env:USERPROFILE = Join-Path ([IO.Path]::GetTempPath()) ([guid]::NewGuid().ToString())
$Installer = Join-Path (Split-Path $PSScriptRoot) 'install.ps1'
$Temp = $env:USERPROFILE
$Parent = Join-Path $Temp '.codex/skills'
$Other = Join-Path $Temp 'other'
$Link = Join-Path $Parent 'ppt-typeset'
New-Item -ItemType Directory -Path $Parent, $Other -Force | Out-Null
function Invoke-TestInstaller {
    & pwsh -NoProfile -File $Installer @args
    if ($LASTEXITCODE -ne 0) { throw "Installer failed ($LASTEXITCODE)" }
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
$Diag = & pwsh -NoProfile -File $Installer ppt-typeset -Doctor
if (($Diag -join ' ') -notmatch 'doctor \(ppt-typeset\)') { throw 'Incorrect diagnosis target' }
exit 0
