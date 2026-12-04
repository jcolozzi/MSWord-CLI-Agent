#!/usr/bin/env pwsh

# Session Auto-Commit Hook (PowerShell)
# Opt-in local commit-only hook (never pushes automatically).
# Set AUTO_COMMIT=true to enable.

$ErrorActionPreference = 'Stop'

# Opt-in only: do nothing unless AUTO_COMMIT=true
if ($env:AUTO_COMMIT -ine 'true') {
    Write-Output "Auto-commit skipped (set AUTO_COMMIT=true to enable)"
    exit 0
}

# Check if SKIP_AUTO_COMMIT is set
if ($env:SKIP_AUTO_COMMIT -ieq 'true') {
    Write-Output "Auto-commit skipped (SKIP_AUTO_COMMIT=true)"
    exit 0
}

# Check if we're in a git repository
git rev-parse --is-inside-work-tree *> $null
if ($LASTEXITCODE -ne 0) {
    Write-Output "Not in a git repository"
    exit 0
}

# Check for uncommitted changes
$status = git status --porcelain
if ($LASTEXITCODE -ne 0) {
    Write-Output "Unable to read repository status"
    exit 0
}

if ([string]::IsNullOrWhiteSpace(($status -join "`n"))) {
    Write-Output "No changes to commit"
    exit 0
}

Write-Output "Auto-committing changes from Copilot session (local only)..."

# Stage all changes (respecting .gitignore)
git add -A
if ($LASTEXITCODE -ne 0) {
    Write-Output "Staging changes failed"
    exit 0
}

# Refuse to commit Word/PDF/RTF binaries if any were force-staged
$staged = git diff --cached --name-only
$blocked = @($staged | Where-Object { $_ -match '\.(docx|docm|doc|dotx|dotm|rtf|pdf)$' })
if ($blocked.Count -gt 0) {
    Write-Output "Auto-commit aborted: document files detected in staging ($($blocked -join ', '))"
    git reset HEAD -- $blocked *> $null
    exit 0
}

# Create timestamped commit (runs git hooks — no --no-verify, no auto-push)
$timestamp = Get-Date -Format 'yyyy-MM-dd HH:mm:ss'
git commit -m "auto-commit: $timestamp" 2>$null
if ($LASTEXITCODE -ne 0) {
    Write-Output "Commit failed"
    exit 0
}

Write-Output "Changes committed locally (push manually when ready)"
exit 0