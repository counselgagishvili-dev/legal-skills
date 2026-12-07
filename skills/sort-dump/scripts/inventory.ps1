param(
    [Parameter(Mandatory = $true)][string]$Source,
    [Parameter(Mandatory = $true)][string]$Work,
    [int]$MaxChars = 15000
)
# Lists every file under $Source, detects its real type from its bytes (not its name),
# hashes it, and puts a readable copy (correct extension) in $Work\staged plus, for
# Office files and e-mails, the extracted text in $Work\text. Archives (.zip) are
# unpacked into $Work\unzipped and their contents listed as entries of their own.
# The originals are only ever read: every Office/Outlook call works on the staged copy.
# Writes $Work\inventory.json and prints a summary table.

$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
$Source = (Resolve-Path -LiteralPath $Source).Path.TrimEnd('\')
foreach ($d in 'staged', 'text', 'unzipped') { New-Item -ItemType Directory -Force -Path (Join-Path $Work $d) | Out-Null }
$utf8 = New-Object System.Text.UTF8Encoding($false)

$script:word = $null; $script:excel = $null; $script:outlook = $null; $script:outlookTried = $false
$entries = New-Object System.Collections.ArrayList
$script:nextId = 1

# ---------- type detection ----------
function Get-Head([string]$p, [int]$n) {
    $fs = [IO.File]::OpenRead($p)
    try {
        $buf = New-Object byte[] $n
        $r = $fs.Read($buf, 0, $n)
        $out = New-Object byte[] $r
        [Array]::Copy($buf, $out, $r)
        return , $out
    } finally { $fs.Dispose() }
}
function Test-Bytes($b, [int[]]$sig, [int]$off = 0) {
    if ($b.Length -lt $off + $sig.Length) { return $false }
    for ($i = 0; $i -lt $sig.Length; $i++) { if ($b[$off + $i] -ne $sig[$i]) { return $false } }
    return $true
}
function Get-ZipKind([string]$p) {
    try {
        $z = [IO.Compression.ZipFile]::OpenRead($p)
        $names = @($z.Entries | ForEach-Object { $_.FullName })
        $z.Dispose()
    } catch { return 'zip' }
    if ($names -contains 'word/document.xml') { return 'docx' }
    if ($names -contains 'xl/workbook.xml') { return 'xlsx' }
    if (@($names | Where-Object { $_ -like 'ppt/*' }).Count) { return 'pptx' }
    if (($names -contains 'mimetype') -and ($names -contains 'content.xml')) { return 'odf' }
    return 'zip'
}
function Get-OleKind([string]$p, [string]$ext) {
    $fi = Get-Item -LiteralPath $p
    if ($fi.Length -gt 200MB) { if ($ext) { return $ext } else { return 'ole' } }
    $u = [Text.Encoding]::Unicode.GetString([IO.File]::ReadAllBytes($p))
    if ($u.Contains('__substg1.0_')) { return 'msg' }
    if ($u.Contains('WordDocument')) { return 'doc' }
    if ($u.Contains('PowerPoint Document')) { return 'ppt' }
    if ($u.Contains('Workbook') -or $u.Contains('Book')) { return 'xls' }
    if ($u.Contains('EncryptedPackage')) { return 'encrypted-office' }
    return 'ole'
}
function Get-Kind([string]$p, [string]$ext) {
    if ((Get-Item -LiteralPath $p).Length -eq 0) { return 'empty' }
    $b = Get-Head $p 4096
    $a = [Text.Encoding]::ASCII.GetString($b)
    $pdfAt = $a.IndexOf('%PDF-')
    if ($pdfAt -ge 0 -and $pdfAt -lt 1024) { return 'pdf' }
    if (Test-Bytes $b @(0xFF, 0xD8, 0xFF)) { return 'jpg' }
    if (Test-Bytes $b @(0x89, 0x50, 0x4E, 0x47)) { return 'png' }
    if ($a.StartsWith('GIF8')) { return 'gif' }
    if ((Test-Bytes $b @(0x49, 0x49, 0x2A, 0x00)) -or (Test-Bytes $b @(0x4D, 0x4D, 0x00, 0x2A))) { return 'tif' }
    if ($a.Length -ge 12 -and $a.Substring(4, 4) -eq 'ftyp') {
        $brand = $a.Substring(8, 4)
        if (@('heic', 'heix', 'hevc', 'heim', 'heis', 'mif1', 'msf1') -contains $brand) { return 'heic' }
        if ($brand -eq 'avif') { return 'avif' }
        if ($brand -like 'M4A*') { return 'audio' }
        return 'video'
    }
    if ($a.StartsWith('RIFF') -and $a.Length -ge 12) {
        if ($a.Substring(8, 4) -eq 'WEBP') { return 'webp' }
        if ($a.Substring(8, 4) -eq 'WAVE') { return 'audio' }
        return 'video'
    }
    if ($a.StartsWith('ID3') -or $a.StartsWith('OggS') -or $a.StartsWith('#!AMR') -or (Test-Bytes $b @(0xFF, 0xFB))) { return 'audio' }
    if ($a.StartsWith('BM') -and ($ext -eq 'bmp' -or $ext -eq '')) { return 'bmp' }
    if (Test-Bytes $b @(0x50, 0x4B, 0x03, 0x04)) { return Get-ZipKind $p }
    if (Test-Bytes $b @(0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1)) { return Get-OleKind $p $ext }
    if ($a.StartsWith('{\rtf')) { return 'rtf' }
    if ($a.StartsWith('Rar!')) { return 'rar' }
    if (Test-Bytes $b @(0x37, 0x7A, 0xBC, 0xAF)) { return '7z' }
    # text?
    if ((Test-Bytes $b @(0xFF, 0xFE)) -or (Test-Bytes $b @(0xFE, 0xFF))) { $t = [Text.Encoding]::Unicode.GetString($b) }
    else {
        $ctrl = 0
        foreach ($x in $b) { if ($x -lt 9 -or ($x -gt 13 -and $x -lt 32)) { $ctrl++ } }
        if ($ctrl -gt $b.Length * 0.02) { return 'unknown' }
        $t = $utf8.GetString($b)
    }
    if ($t -match '(?i)<html|<!doctype html') { return 'html' }
    if ($t -match '(?im)^(Received|Return-Path|MIME-Version|Delivered-To|Message-ID):') { return 'eml' }
    return 'txt'
}

$canon = @{
    pdf = 'pdf'; jpg = 'jpg'; png = 'png'; gif = 'gif'; tif = 'tif'; bmp = 'bmp'; heic = 'heic'; avif = 'avif'; webp = 'webp'
    docx = 'docx'; xlsx = 'xlsx'; pptx = 'pptx'; odf = 'odt'; zip = 'zip'; doc = 'doc'; xls = 'xls'; ppt = 'ppt'; msg = 'msg'
    rtf = 'rtf'; eml = 'eml'; html = 'html'; txt = 'txt'; rar = 'rar'; '7z' = '7z'; video = 'mp4'; audio = 'mp3'
}
$aliases = @{
    jpg = @('jpg', 'jpeg', 'jfif', 'jpe'); tif = @('tif', 'tiff'); heic = @('heic', 'heif'); docx = @('docx', 'docm', 'dotx')
    xlsx = @('xlsx', 'xlsm', 'xltx'); pptx = @('pptx', 'ppsx'); doc = @('doc', 'dot'); xls = @('xls', 'xlt'); html = @('html', 'htm', 'mht')
    odf = @('odt', 'ods', 'odp'); txt = @('txt', 'csv', 'log', 'md', 'xml', 'json', 'tsv')
}
function Get-ProperExt([string]$kind, [string]$ext) {
    if (@('video', 'audio', 'unknown', 'ole', 'encrypted-office', 'empty') -contains $kind) { return $ext }
    if ($aliases.ContainsKey($kind) -and ($aliases[$kind] -contains $ext)) { return $ext }
    if ($canon.ContainsKey($kind)) { return $canon[$kind] }
    return $ext
}

# ---------- text extraction (always from the staged copy) ----------
function Convert-XmlToText([string]$xml) {
    $x = $xml -replace '</w:p>|</a:p>|</text:p>|</si>|</row>', "`n" -replace '<w:tab/>|<w:tab .*?/>|</c>', "`t" -replace '<[^>]+>', ''
    return [Net.WebUtility]::HtmlDecode($x)
}
function Get-ZipText([string]$p, [string[]]$patterns) {
    $z = [IO.Compression.ZipFile]::OpenRead($p)
    try {
        $sb = New-Object Text.StringBuilder
        foreach ($pat in $patterns) {
            foreach ($e in ($z.Entries | Where-Object { $_.FullName -like $pat } | Sort-Object FullName)) {
                $r = New-Object IO.StreamReader($e.Open(), $utf8)
                [void]$sb.AppendLine((Convert-XmlToText $r.ReadToEnd()))
                $r.Dispose()
            }
        }
        return $sb.ToString()
    } finally { $z.Dispose() }
}
function Get-WordApp {
    if (-not $script:word) { $script:word = New-Object -ComObject Word.Application; $script:word.Visible = $false; $script:word.DisplayAlerts = 0 }
    return $script:word
}
function Get-ExcelApp {
    if (-not $script:excel) { $script:excel = New-Object -ComObject Excel.Application; $script:excel.Visible = $false; $script:excel.DisplayAlerts = $false }
    return $script:excel
}
function Get-OutlookApp {
    if ($script:outlookTried) { return $script:outlook }
    $script:outlookTried = $true
    # Only use Outlook when a classic profile exists; otherwise it would open its setup wizard.
    $hasProfile = Get-ChildItem 'HKCU:\Software\Microsoft\Office\*\Outlook\Profiles\*' -ErrorAction SilentlyContinue
    if ($hasProfile) { try { $script:outlook = New-Object -ComObject Outlook.Application } catch { $script:outlook = $null } }
    return $script:outlook
}
function Get-DocText([string]$p) {
    $w = Get-WordApp
    $d = $w.Documents.Open($p, $false, $true, $false, 'sortdump-nopass')
    try { return $d.Content.Text -replace "`r", "`n" } finally { $d.Close(0) | Out-Null }
}
function Get-XlsText([string]$p) {
    $x = Get-ExcelApp
    $wb = $x.Workbooks.Open($p, 0, $true, [Type]::Missing, 'sortdump-nopass')
    try {
        $sb = New-Object Text.StringBuilder
        foreach ($ws in $wb.Worksheets) {
            [void]$sb.AppendLine("## Sheet: " + $ws.Name)
            $v = $ws.UsedRange.Value2
            if ($null -eq $v) { continue }
            if ($v -isnot [Array]) { [void]$sb.AppendLine([string]$v); continue }
            $rows = [Math]::Min($v.GetUpperBound(0), 300); $cols = [Math]::Min($v.GetUpperBound(1), 30)
            for ($r = 1; $r -le $rows; $r++) {
                $cells = for ($c = 1; $c -le $cols; $c++) { [string]$v[$r, $c] }
                $line = ($cells -join "`t").TrimEnd()
                if ($line) { [void]$sb.AppendLine($line) }
            }
        }
        return $sb.ToString()
    } finally { $wb.Close($false) | Out-Null }
}
function Get-ScrapedOleText([string]$p) {
    $bytes = [IO.File]::ReadAllBytes($p)
    $u = [Text.Encoding]::Unicode.GetString($bytes)
    $parts = [regex]::Matches($u, '[\p{L}\p{N}\p{P}\p{S}\p{Zs}\r\n\t]{6,}') | ForEach-Object { $_.Value.Trim() } | Where-Object { $_ -match '\p{L}{3}' }
    $ascii = [regex]::Matches([Text.Encoding]::GetEncoding(1252).GetString($bytes), '[ -~\r\n\t]{8,}') | ForEach-Object { $_.Value.Trim() } | Where-Object { $_ -match '[A-Za-z]{3}' }
    return "(scraped from the .msg file without Outlook; order may be jumbled)`n" + (($parts + $ascii) -join "`n")
}
function Get-MsgText([string]$p) {
    $o = Get-OutlookApp
    if ($o) {
        try {
            $m = $o.Session.OpenSharedItem($p)
            $att = @(); foreach ($a in $m.Attachments) { $att += $a.FileName }
            $t = "From: $($m.SenderName) <$($m.SenderEmailAddress)>`nTo: $($m.To)`nCc: $($m.CC)`nDate: $(try { ([datetime]$m.SentOn).ToString('yyyy-MM-dd HH:mm') } catch { $m.SentOn })`nSubject: $($m.Subject)`nAttachments: $($att -join '; ')`n`n$($m.Body)"
            $m.Close(1)
            return $t
        } catch { }
    }
    return Get-ScrapedOleText $p
}
function Get-EmlText([string]$p) {
    try {
        $stm = New-Object -ComObject ADODB.Stream
        $stm.Open(); $stm.Type = 1; $stm.LoadFromFile($p)
        $m = New-Object -ComObject CDO.Message
        $m.DataSource.OpenObject($stm, '_Stream')
        $att = @(); foreach ($a in $m.Attachments) { $att += $a.FileName }
        $body = $m.TextBody
        if (-not $body) { $body = (($m.HTMLBody -replace '(?s)<style.*?</style>', '') -replace '<br\s*/?>|</p>|</div>', "`n" -replace '<[^>]+>', '') }
        $t = "From: $($m.From)`nTo: $($m.To)`nCc: $($m.CC)`nDate: $(try { ([datetime]$m.SentOn).ToString('yyyy-MM-dd HH:mm') } catch { $m.SentOn })`nSubject: $($m.Subject)`nAttachments: $($att -join '; ')`n`n$([Net.WebUtility]::HtmlDecode($body))"
        $stm.Close()
        return $t
    } catch { return [IO.File]::ReadAllText($p) }
}
function Get-Text([string]$kind, [string]$p) {
    switch ($kind) {
        'docx' { return Get-ZipText $p @('word/document.xml', 'word/footnotes.xml') }
        'xlsx' { return Get-XlsText $p }
        'pptx' { return Get-ZipText $p @('ppt/slides/slide*.xml') }
        'odf' { return Get-ZipText $p @('content.xml') }
        'doc' { return Get-DocText $p }
        'rtf' { return Get-DocText $p }
        'xls' { return Get-XlsText $p }
        'msg' { return Get-MsgText $p }
        'eml' { return Get-EmlText $p }
        'html' { return [Net.WebUtility]::HtmlDecode((([IO.File]::ReadAllText($p) -replace '(?s)<(script|style).*?</\1>', '') -replace '<br\s*/?>|</p>|</div>|</tr>', "`n" -replace '<[^>]+>', '')) }
    }
    return $null
}

# ---------- main ----------
$systemNames = '^(thumbs\.db|desktop\.ini|\.ds_store|~\$.*|\._.*|.*\.tmp)$'
$readable = @{
    pdf = 'Read the staged PDF'; jpg = 'Read the staged image'; png = 'Read the staged image'; gif = 'Read the staged image'
    webp = 'Read the staged image'; bmp = 'Read the staged image'; txt = 'Read the staged text file'
}

function Add-File([string]$path, [string]$relative, [string]$parentId) {
    $fi = Get-Item -LiteralPath $path -Force
    $id = '{0:d3}' -f $script:nextId; $script:nextId++
    $ext = $fi.Extension.TrimStart('.').ToLower()
    $e = [ordered]@{
        id = $id; relative = $relative; original = $path; fromArchive = $parentId
        size = $fi.Length; modified = $fi.LastWriteTime.ToString('yyyy-MM-dd'); sha256 = $null
        kind = $null; ext = $ext; staged = $null; text = $null; howToRead = $null; duplicateOf = $null; system = $false; problem = $null
    }
    if ($fi.Name -match $systemNames) { $e.system = $true; $e.kind = 'system'; [void]$entries.Add($e); return }
    $e.sha256 = (Get-FileHash -LiteralPath $path -Algorithm SHA256).Hash
    $dup = $entries | Where-Object { $_.sha256 -eq $e.sha256 } | Select-Object -First 1
    if ($dup) { $e.duplicateOf = $dup.id }
    try { $e.kind = Get-Kind $path $ext } catch { $e.kind = 'unknown'; $e.problem = "type detection failed: $($_.Exception.Message)" }
    $e.ext = Get-ProperExt $e.kind $ext
    $stagedName = if ($e.ext) { "$id.$($e.ext)" } else { $id }
    $e.staged = Join-Path $Work "staged\$stagedName"
    Copy-Item -LiteralPath $path -Destination $e.staged
    Unblock-File -LiteralPath $e.staged -ErrorAction SilentlyContinue
    if ($readable.ContainsKey($e.kind)) { $e.howToRead = $readable[$e.kind] }
    elseif ($e.kind -in 'tif', 'heic', 'avif') { $e.howToRead = 'Try Read on the staged image; if it fails, convert it with scripts/convert-image.ps1' }
    elseif (-not $e.duplicateOf) {
        try {
            $t = Get-Text $e.kind $e.staged
            if ($null -ne $t) {
                if ($t.Length -gt $MaxChars) { $t = $t.Substring(0, $MaxChars) + "`n...[cut at $MaxChars characters]" }
                $e.text = Join-Path $Work "text\$id.txt"
                [IO.File]::WriteAllText($e.text, $t, $utf8)
                $e.howToRead = 'Read the extracted text'
            }
        } catch { $e.problem = "text extraction failed: $($_.Exception.Message)" }
    }
    if (-not $e.howToRead) {
        if ($e.duplicateOf) { $e.howToRead = "Exact duplicate of $($e.duplicateOf); no need to read" }
        elseif ($e.kind -eq 'zip') { $e.howToRead = 'Archive: its contents are listed as separate entries' }
        else { $e.howToRead = 'Cannot be read automatically' }
    }
    [void]$entries.Add($e)

    if ($e.kind -eq 'zip' -and -not $e.duplicateOf) {
        $dest = Join-Path $Work "unzipped\$id"
        try {
            [IO.Compression.ZipFile]::ExtractToDirectory($e.staged, $dest)
            foreach ($inner in (Get-ChildItem -LiteralPath $dest -Recurse -File -Force | Sort-Object FullName)) {
                Add-File $inner.FullName ($relative + ' > ' + $inner.FullName.Substring($dest.Length + 1)) $id
            }
        } catch { $e.problem = "could not unpack: $($_.Exception.Message)" }
    }
}

try {
    $files = Get-ChildItem -LiteralPath $Source -Recurse -File -Force | Sort-Object FullName
    foreach ($f in $files) {
        try { Add-File $f.FullName $f.FullName.Substring($Source.Length + 1) $null }
        catch { Write-Warning "Failed on $($f.FullName): $($_.Exception.Message)" }
    }
} finally {
    if ($script:word) { $script:word.Quit() | Out-Null; [void][Runtime.InteropServices.Marshal]::ReleaseComObject($script:word) }
    if ($script:excel) { $script:excel.Quit() | Out-Null; [void][Runtime.InteropServices.Marshal]::ReleaseComObject($script:excel) }
}

$json = ConvertTo-Json -InputObject @($entries) -Depth 4
[IO.File]::WriteAllText((Join-Path $Work 'inventory.json'), $json, $utf8)
$entries | ForEach-Object { [pscustomobject]$_ } |
    Format-Table id, kind, ext, size, duplicateOf, @{n = 'read'; e = { if ($_.problem) { 'PROBLEM: ' + $_.problem } else { $_.howToRead } } }, relative -AutoSize -Wrap |
    Out-String -Width 400
"Inventory: $(Join-Path $Work 'inventory.json')  ($($entries.Count) entries)"
