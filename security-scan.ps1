$ErrorActionPreference = 'Stop'
$ScriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path

$patterns = @(
    'sk-[A-Za-z0-9_-]{20,}',
    'ghp_[A-Za-z0-9_]{20,}',
    'github_pat_[A-Za-z0-9_]{20,}',
    'xox[baprs]-[A-Za-z0-9-]{20,}',
    '[0-9]{8,12}:[A-Za-z0-9_-]{25,}',
    '-----BEGIN (RSA |OPENSSH |EC |DSA )?PRIVATE KEY-----',
    'ANTHROPIC_AUTH_TOKEN\s*=\s*[^\s]+',
    'GITHUB_PERSONAL_ACCESS_TOKEN\s*=\s*[^\s]+',
    'TELEGRAM_BOT_TOKEN\s*=\s*[^\s]+'
)

$excluded = @('.git', 'node_modules', '__pycache__', '.venv', 'venv')
$hits = @()

Get-ChildItem -LiteralPath $ScriptDir -Recurse -File -Force | ForEach-Object {
    $file = $_
    foreach ($part in $excluded) {
        if ($file.FullName -like "*\$part\*") { return }
    }

    try {
        $text = Get-Content -LiteralPath $file.FullName -Raw -ErrorAction Stop
    } catch {
        return
    }

    foreach ($pattern in $patterns) {
        if ($text -match $pattern) {
            $hits += [pscustomobject]@{ File = $file.FullName; Pattern = $pattern }
        }
    }
}

if ($hits.Count -gt 0) {
    Write-Host "Potential secrets found. Review before publishing:" -ForegroundColor Red
    $hits | Format-Table -AutoSize
    exit 1
}

Write-Host "No obvious secrets found." -ForegroundColor Green
exit 0
