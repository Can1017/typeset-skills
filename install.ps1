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
$Selected = if ($Skill -eq "all") { @("doc-typeset", "ppt-typeset") } else { @($Skill) }

if ($Doctor) {
    $SkillArg = if ($Selected.Count -eq 1) { $Selected[0] } else { "all" }
    python (Join-Path $RepoDir "shared\doctor.py") --skill $SkillArg
    exit $LASTEXITCODE
}

if ($Update) {
    Write-Host "Updating typeset-skills at $RepoDir..."
    git -C $RepoDir pull --ff-only
}

$Harnesses = @(
    @{ Label = "Antigravity"; Root = (Join-Path $env:USERPROFILE ".gemini\config") },
    @{ Label = "Codex";       Root = (Join-Path $env:USERPROFILE ".codex") },
    @{ Label = "Claude Code"; Root = (Join-Path $env:USERPROFILE ".claude") },
    @{ Label = "Cursor";      Root = (Join-Path $env:USERPROFILE ".cursor") },
    @{ Label = "Generic";     Root = (Join-Path $env:USERPROFILE ".agents") }
)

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
        if ($Uninstall) {
            if (Test-Path $Target) {
                $Item = Get-Item $Target -Force
                if ($Item.LinkType) {
                    Remove-Item $Target -Force
                    Write-Host "  [REMOVED] $($H.Label): $Target"
                }
            }
            continue
        }
        if (-not (Test-Path $Parent)) { New-Item -ItemType Directory -Path $Parent -Force | Out-Null }
        if (Test-Path $Target) {
            $Item = Get-Item $Target -Force
            if ($Item.LinkType -and $Force) {
                Remove-Item $Target -Force
            } else {
                Write-Host "  [SKIP]    $($H.Label): $Target already exists (pass -Force to replace link)"
                continue
            }
        }
        New-Item -ItemType Junction -Path $Target -Target $Src | Out-Null
        Write-Host "  [LINKED]  $($H.Label): $Target -> $Src"
    }
}

if (-not $Uninstall) {
    $SkillArg = if ($Selected.Count -eq 1) { $Selected[0] } else { "all" }
    if (Get-Command python -ErrorAction SilentlyContinue) {
        python (Join-Path $RepoDir "shared\doctor.py") --skill $SkillArg
    }
}
Write-Host "Done! Start a new session in your agent harness."
