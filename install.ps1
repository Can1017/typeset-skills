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
if (([int]$Update.IsPresent + [int]$Uninstall.IsPresent + [int]$Doctor.IsPresent) -gt 1) {
    throw 'Select only one of -Update, -Uninstall or -Doctor.'
}

function Get-TypesetLinkPath([string]$Path, [string]$Parent) {
    foreach ($Prefix in @('\??\', '\\?\')) {
        if ($Path.StartsWith($Prefix, [StringComparison]::Ordinal)) {
            $Path = $Path.Substring($Prefix.Length)
            if ($Path.StartsWith('UNC\', [StringComparison]::OrdinalIgnoreCase)) {
                $Path = '\\' + $Path.Substring(4)
            }
            break
        }
    }
    if (-not [IO.Path]::IsPathRooted($Path)) { $Path = Join-Path $Parent $Path }
    return [IO.Path]::GetFullPath($Path).TrimEnd('\')
}

function Invoke-TypesetDoctor {
    foreach ($Name in @('python', 'py', 'uv')) {
        $Commands = Get-Command $Name -CommandType Application -All -ErrorAction SilentlyContinue
        foreach ($Command in $Commands) {
            if ($Command.Source -match '\\Microsoft\\WindowsApps\\python(?:3)?\.exe$') { continue }
            $Prefix = @()
            if ($Name -eq 'py') { $Prefix = @('-3') }
            if ($Name -eq 'uv') {
                & $Command.Source run --no-project --script $DoctorPath --skill $Skill
                return
            }
            & $Command.Source @Prefix -c 'import sys; sys.exit(sys.version_info < (3, 10))' 2>$null
            if ($LASTEXITCODE -ne 0) { continue }
            & $Command.Source @Prefix $DoctorPath --skill $Skill
            return
        }
    }
    Write-Warning 'Doctor requires Python 3.10+ (python or py -3) or uv.'
    $global:LASTEXITCODE = 2
}

$RepoDir = (Resolve-Path -LiteralPath $PSScriptRoot).Path
$SkillsRoot = Join-Path $RepoDir "skills"
[string[]]$Selected = if ($Skill -eq "all") { "doc-typeset", "ppt-typeset" } else { $Skill }
$DoctorPath = Join-Path $RepoDir "shared\doctor.py"
if (-not (Test-Path -LiteralPath $DoctorPath)) {
    $DoctorPath = Join-Path $SkillsRoot "$($Selected[0])\scripts\doctor.py"
}
if ($Doctor) {
    Invoke-TypesetDoctor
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
            $Dest = Get-TypesetLinkPath (@($Item.Target)[0]) $Parent
            $Owned = $Dest -ieq (Get-TypesetLinkPath $Src $Parent)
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
if (-not $Uninstall) {
    Invoke-TypesetDoctor
    if ($LASTEXITCODE -ne 0) { Write-Warning "Run install.ps1 -Doctor to check missing dependencies" }
}
Write-Host "Done! Start a new session in your agent harness."
exit 0
