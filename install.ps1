param(
    [string]$TargetRoot = "$env:USERPROFILE\.codex\skills"
)

$ErrorActionPreference = 'Stop'
$ScriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$SkillSource = Join-Path $ScriptDir 'skills'

if (-not (Test-Path $SkillSource)) {
    throw "Skills directory not found: $SkillSource"
}

New-Item -ItemType Directory -Force -Path $TargetRoot | Out-Null

$skills = @(
    'excel-ast',
    'xlsx',
    'pk-boq',
    'translation-agent',
    'pk-boq-inquiry',
    'pk-boq-quotation'
)

foreach ($skill in $skills) {
    $src = Join-Path $SkillSource $skill
    $dst = Join-Path $TargetRoot $skill

    if (-not (Test-Path $src)) {
        throw "Missing skill source: $src"
    }

    if (Test-Path $dst) {
        $backup = "$dst.backup-$(Get-Date -Format 'yyyyMMdd-HHmmss')"
        Rename-Item -LiteralPath $dst -NewName (Split-Path -Leaf $backup)
    }

    Copy-Item -LiteralPath $src -Destination $dst -Recurse -Force
    Write-Host "Installed skill: $skill -> $dst" -ForegroundColor Green
}

Write-Host "CCBOQEN skills installed successfully." -ForegroundColor Cyan
Write-Host "Target: $TargetRoot"
