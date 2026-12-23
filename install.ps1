<#
.SYNOPSIS
Install, update, uninstall, or diagnose skills from typeset-skills on Windows.

.EXAMPLE
powershell -ExecutionPolicy Bypass -File .\install.ps1 all
powershell -ExecutionPolicy Bypass -File .\install.ps1 ppt-typeset -Force
powershell -ExecutionPolicy Bypass -File .\install.ps1 -Doctor
#>
param(
    [Parameter(Position = 0)]
    [ValidateSet("all", "doc-typeset", "ppt-typeset")]
    [string]$Skill = "all",
    [switch]$Force,
    [switch]$Update,
    [switch]$Uninstall,
    [switch]$Doctor
)

$ErrorActionPreference = "Stop"
$RepoDir = (Resolve-Path $PSScriptRoot).Path
$SkillsRoot = Join-Path $RepoDir "skills"
[string[]]$Selected = if ($Skill -eq "all") { "doc-typeset", "ppt-typeset" } else { $Skill }
$DoctorPath = Join-Path $RepoDir "shared\doctor.py"
if (-not (Test-Path -LiteralPath $DoctorPath)) {
    $DoctorPath = Join-Path $SkillsRoot "$($Selected[0])\scripts\doctor.py"
}
if ($Doctor) {
    python $DoctorPath --skill $Skill
    exit $LASTEXITCODE
}

if ($Update) {
    Write-Host "Updating typeset-skills at $RepoDir..."
    git -C $RepoDir pull --ff-only
    if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }
}

$Harnesses = @(
    @{ Label = "Antigravity"; Root = (Join-Path $env:USERPROFILE ".gemini\config") },
    @{ Label = "Codex";       Root = (Join-Path $env:USERPROFILE ".codex") },
    @{ Label = "Claude Code"; Root = (Join-Path $env:USERPROFILE ".claude") },
    @{ Label = "Cursor";      Root = (Join-Path $env:USERPROFILE ".cursor") },
    @{ Label = "Generic";     Root = (Join-Path $env:USERPROFILE ".agents") }
)

$Skipped = $false
foreach ($Name in $Selected) {
    $Src = Join-Path $SkillsRoot $Name
    if (-not (Test-Path (Join-Path $Src "SKILL.md"))) {
        throw "Skill '$Name' not found at $Src"
    }
    Write-Host "Processing skill '$Name'..."
    foreach ($H in $Harnesses) {
        if ($H.Label -ne "Antigravity" -and -not (Test-Path $H.Root)) { continue }
        $Parent = Join-Path $H.Root "skills"
        $Target = Join-Path $Parent $Name
        $Item = Get-Item -LiteralPath $Target -Force -ErrorAction SilentlyContinue
        $Owned = $false
        $IsLink = $Item -and ($Item.LinkType -in @("SymbolicLink", "Junction"))
        if ($IsLink -and $Item.Target) {
            $Dest = @($Item.Target)[0]
            if (-not [IO.Path]::IsPathRooted($Dest)) { $Dest = Join-Path $Parent $Dest }
            $Owned = [IO.Path]::GetFullPath($Dest).TrimEnd('\') -eq [IO.Path]::GetFullPath($Src).TrimEnd('\')
        }
        if ($Uninstall -and -not $Owned) { continue }
        if (-not $Uninstall -and $Owned) { continue }
        if ($Item) {
            if (-not $IsLink -or (-not $Uninstall -and -not $Force)) {
                Write-Warning "Preserving existing path $Target"
                $Skipped = $true
                continue
            }
            # Non-recursive unlink. Never traverse the target of a junction.
            if ($Item.PSIsContainer) { [IO.Directory]::Delete($Target, $false) }
            else { [IO.File]::Delete($Target) }
            Write-Host "  [REMOVED] $Target"
        }
        if ($Uninstall) { continue }
        if (-not (Test-Path -LiteralPath $Parent)) {
            New-Item -ItemType Directory -Path $Parent -Force | Out-Null
        }
        New-Item -ItemType Junction -Path $Target -Target $Src | Out-Null
        Write-Host "  [LINKED]  $($H.Label): $Target -> $Src"
    }
}

if ($Skipped) { exit 1 }
if (-not $Uninstall -and (Get-Command python -ErrorAction SilentlyContinue)) {
    python $DoctorPath --skill $Skill
    if ($LASTEXITCODE -ne 0) { Write-Warning "Run install.ps1 -Doctor to check missing dependencies" }
}
Write-Host "Done! Start a new session in your agent harness."
exit 0
