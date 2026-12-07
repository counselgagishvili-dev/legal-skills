param(
    [Parameter(Mandatory = $true)][string]$Source,
    [Parameter(Mandatory = $true)][string]$Work,
    [Parameter(Mandatory = $true)][string]$Dest
)
# Before the old folder is deleted: checks that every original is unchanged (same SHA-256 as
# at inventory time) and that its copy exists in $Dest with the same SHA-256.
# Prints OK only if everything matches. System files (Thumbs.db etc.) are listed: they were not copied.
$ErrorActionPreference = 'Stop'
$inv = Get-Content -LiteralPath (Join-Path $Work 'inventory.json') -Raw -Encoding UTF8 | ConvertFrom-Json
$cop = Get-Content -LiteralPath (Join-Path $Work 'copied.json') -Raw -Encoding UTF8 | ConvertFrom-Json
$byId = @{}; foreach ($c in $cop) { $byId[$c.id] = $c }
$bad = @()
foreach ($e in $inv) {
    if ($e.system) { "not copied (system file): $($e.relative)"; continue }
    $c = $byId[$e.id]
    if (-not $c) { $bad += "no copy recorded for $($e.relative)"; continue }
    $target = Join-Path (Join-Path $Dest $c.folder) $c.newName
    if (-not (Test-Path -LiteralPath $target)) { $bad += "copy missing: $target"; continue }
    if ((Get-FileHash -LiteralPath $target -Algorithm SHA256).Hash -ne $e.sha256) { $bad += "copy differs: $target" }
    if (-not $e.fromArchive) {
        if (-not (Test-Path -LiteralPath $e.original)) { $bad += "original gone: $($e.original)" }
        elseif ((Get-FileHash -LiteralPath $e.original -Algorithm SHA256).Hash -ne $e.sha256) { $bad += "original changed since inventory: $($e.original)" }
    }
}
$known = @{}; foreach ($e in $inv) { if (-not $e.fromArchive) { $known[$e.original.ToLower()] = $true } }
foreach ($f in (Get-ChildItem -LiteralPath $Source -Recurse -File -Force)) {
    if (-not $known.ContainsKey($f.FullName.ToLower())) { $bad += "file added to the old folder after sorting, not copied: $($f.FullName)" }
}
if ($bad) { $bad | ForEach-Object { "PROBLEM: $_" }; "NOT OK: $($bad.Count) problem(s)." } else { "OK: all $(@($cop).Count) files have a verified copy in $Dest." }
