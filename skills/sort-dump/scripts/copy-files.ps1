param(
    [Parameter(Mandatory = $true)][string]$Work,
    [Parameter(Mandatory = $true)][string]$Plan,
    [Parameter(Mandatory = $true)][string]$Dest
)
# Copies every file listed in the plan from the dump into $Dest\<folder>\<name>.<ext>.
# Reads only: originals are copied, never moved, renamed or opened for writing.
#
# plan.json:  [ { "id": "001", "folder": "01 ...", "name": "2024-03-15 - ... - ... - ...", "note": "..." }, ... ]
#   - every non-system id from inventory.json must appear exactly once (checked before anything is copied)
#   - the extension is added by the script from the detected type; don't put it in "name"
# Writes $Work\copied.json (used for Index.docx) and checks each copy's SHA-256 against the original.

$ErrorActionPreference = 'Stop'
$utf8 = New-Object System.Text.UTF8Encoding($false)
$inv = Get-Content -LiteralPath (Join-Path $Work 'inventory.json') -Raw -Encoding UTF8 | ConvertFrom-Json
$items = @((Get-Content -LiteralPath $Plan -Raw -Encoding UTF8 | ConvertFrom-Json) | ForEach-Object { $_ })
$byId = @{}; foreach ($e in $inv) { $byId[$e.id] = $e }

# ---- check the plan covers everything, once ----
$problems = @()
$seen = @{}
foreach ($p in $items) {
    if (-not $byId.ContainsKey($p.id)) { $problems += "plan has unknown id $($p.id)" ; continue }
    if ($seen.ContainsKey($p.id)) { $problems += "id $($p.id) appears twice in the plan" }
    $seen[$p.id] = $true
    if (-not $p.folder -or -not $p.name) { $problems += "id $($p.id) has no folder or name" }
    if ($byId[$p.id].system) { $problems += "id $($p.id) is a system file; leave it out of the plan" }
}
foreach ($e in $inv) { if (-not $e.system -and -not $seen.ContainsKey($e.id)) { $problems += "id $($e.id) ($($e.relative)) is missing from the plan" } }
if ($problems) { $problems | ForEach-Object { Write-Host "PLAN ERROR: $_" }; throw "Plan rejected; nothing was copied." }

if (Test-Path -LiteralPath $Dest) {
    if (Get-ChildItem -LiteralPath $Dest -Force | Select-Object -First 1) { throw "Destination already exists and is not empty: $Dest" }
} else { New-Item -ItemType Directory -Path $Dest | Out-Null }
$Dest = (Resolve-Path -LiteralPath $Dest).Path

function Get-CleanName([string]$s) {
    $s = $s -replace '[\\/:*?"<>|\x00-\x1F]', '-' -replace '\s+', ' '
    return $s.Trim().TrimEnd('.').Trim()
}

$result = New-Object System.Collections.ArrayList
$taken = @{}
foreach ($p in $items) {
    $e = $byId[$p.id]
    $folder = Get-CleanName $p.folder
    $dir = Join-Path $Dest $folder
    if (-not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Path $dir | Out-Null }
    $base = Get-CleanName $p.name
    $ext = if ($e.ext) { '.' + $e.ext } else { '' }
    # keep the full path under the classic 260-character Windows limit
    $room = 250 - $dir.Length - 1 - $ext.Length - 4
    if ($base.Length -gt $room) { $base = $base.Substring(0, [Math]::Max($room, 20)).TrimEnd(' ', '-', '.') }
    $name = $base + $ext; $n = 2
    while ($taken.ContainsKey(($dir + '\' + $name).ToLower())) { $name = "$base ($n)$ext"; $n++ }
    $taken[($dir + '\' + $name).ToLower()] = $true
    $target = Join-Path $dir $name
    # for files that came out of a .zip, "original" is the unpacked copy in the work folder
    [IO.File]::Copy($e.original, $target, $false)
    $ok = ((Get-FileHash -LiteralPath $target -Algorithm SHA256).Hash -eq $e.sha256)
    [void]$result.Add([ordered]@{
            id = $e.id; folder = $folder; newName = $name; oldName = $e.relative; note = [string]$p.note; verified = $ok
        })
    if (-not $ok) { Write-Warning "Hash mismatch after copy: $target" }
}

[IO.File]::WriteAllText((Join-Path $Work 'copied.json'), (ConvertTo-Json -InputObject @($result) -Depth 3), $utf8)
$bad = @($result | Where-Object { -not $_.verified })
$result | ForEach-Object { [pscustomobject]$_ } | Group-Object folder | ForEach-Object { "{0,4}  {1}" -f $_.Count, $_.Name }
"Copied $($result.Count) files to $Dest; $($bad.Count) failed the hash check."
