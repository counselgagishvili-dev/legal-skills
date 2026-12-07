param(
    [Parameter(Mandatory = $true)][string]$Data,
    [Parameter(Mandatory = $true)][string]$Out
)
# Writes a landscape Word document: a title, a few lines, and one bordered table.
# Everything is Sylfaen and black. No Word installation needed.
#
# index-data.json:
# {
#   "title": "...",
#   "lines": ["...", "..."],
#   "headers": ["#", "...", "...", "..."],
#   "widths": [500, 5600, 5000, 4038],          // twips, optional; usable width is about 15100
#   "rows": [ ["01 Folder name"],                // a one-cell row becomes a bold full-width heading row
#             ["1", "new name", "old name", "note"], ... ]
# }

$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.IO.Compression
$d = Get-Content -LiteralPath $Data -Raw -Encoding UTF8 | ConvertFrom-Json
$utf8 = New-Object System.Text.UTF8Encoding($false)

function X([string]$s) { if ($null -eq $s) { return '' } ; return [Security.SecurityElement]::Escape($s) }
$font = '<w:rFonts w:ascii="Sylfaen" w:hAnsi="Sylfaen" w:eastAsia="Sylfaen" w:cs="Sylfaen"/><w:color w:val="000000"/>'
function Run([string]$text, [bool]$bold = $false) {
    $b = if ($bold) { '<w:b/><w:bCs/>' } else { '' }
    $parts = ([string]$text) -split "`r?`n"
    $inner = ($parts | ForEach-Object { '<w:t xml:space="preserve">' + (X $_) + '</w:t>' }) -join '<w:br/>'
    return "<w:r><w:rPr>$font$b</w:rPr>$inner</w:r>"
}
function Para([string]$text, [bool]$bold = $false, [string]$style = '') {
    $ppr = if ($style) { "<w:pPr><w:pStyle w:val=`"$style`"/></w:pPr>" } else { '' }
    return "<w:p>$ppr$(Run $text $bold)</w:p>"
}

$headers = @($d.headers)
$cols = $headers.Count
$total = 15100
$widths = if ($d.widths -and @($d.widths).Count -eq $cols) { @($d.widths | ForEach-Object { [int]$_ }) } else { @(1..$cols | ForEach-Object { [int]($total / $cols) }) }

$sb = New-Object Text.StringBuilder
[void]$sb.Append('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>')
[void]$sb.Append((Para $d.title $true 'Title'))
foreach ($l in @($d.lines)) { [void]$sb.Append((Para $l)) }
[void]$sb.Append('<w:p/>')
$border = 'w:val="single" w:sz="4" w:space="0" w:color="000000"'
[void]$sb.Append("<w:tbl><w:tblPr><w:tblW w:w=`"$(($widths | Measure-Object -Sum).Sum)`" w:type=`"dxa`"/><w:tblLayout w:type=`"fixed`"/><w:tblBorders><w:top $border/><w:left $border/><w:bottom $border/><w:right $border/><w:insideH $border/><w:insideV $border/></w:tblBorders><w:tblCellMar><w:top w:w=`"40`" w:type=`"dxa`"/><w:left w:w=`"80`" w:type=`"dxa`"/><w:bottom w:w=`"40`" w:type=`"dxa`"/><w:right w:w=`"80`" w:type=`"dxa`"/></w:tblCellMar></w:tblPr><w:tblGrid>")
foreach ($w in $widths) { [void]$sb.Append("<w:gridCol w:w=`"$w`"/>") }
[void]$sb.Append('</w:tblGrid>')

function Cell([string]$text, [int]$w, [bool]$bold, [int]$span = 1) {
    $gs = if ($span -gt 1) { "<w:gridSpan w:val=`"$span`"/>" } else { '' }
    return "<w:tc><w:tcPr><w:tcW w:w=`"$w`" w:type=`"dxa`"/>$gs</w:tcPr><w:p><w:pPr><w:spacing w:after=`"0`"/></w:pPr>$(Run $text $bold)</w:p></w:tc>"
}
[void]$sb.Append('<w:tr><w:trPr><w:tblHeader/><w:cantSplit/></w:trPr>')
for ($i = 0; $i -lt $cols; $i++) { [void]$sb.Append((Cell $headers[$i] $widths[$i] $true)) }
[void]$sb.Append('</w:tr>')
foreach ($row in @($d.rows)) {
    $cells = @($row)
    [void]$sb.Append('<w:tr><w:trPr><w:cantSplit/></w:trPr>')
    if ($cells.Count -eq 1) { [void]$sb.Append((Cell $cells[0] (($widths | Measure-Object -Sum).Sum) $true $cols)) }
    else { for ($i = 0; $i -lt $cols; $i++) { $t = if ($i -lt $cells.Count) { [string]$cells[$i] } else { '' }; [void]$sb.Append((Cell $t $widths[$i] $false)) } }
    [void]$sb.Append('</w:tr>')
}
[void]$sb.Append('</w:tbl><w:p/><w:sectPr><w:pgSz w:w="16838" w:h="11906" w:orient="landscape"/><w:pgMar w:top="850" w:right="850" w:bottom="850" w:left="850" w:header="425" w:footer="425" w:gutter="0"/></w:sectPr></w:body></w:document>')

$styles = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:docDefaults><w:rPrDefault><w:rPr>$font<w:sz w:val="18"/><w:szCs w:val="18"/><w:lang w:val="ka-GE" w:eastAsia="en-US" w:bidi="ar-SA"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="60" w:line="240" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style><w:style w:type="paragraph" w:styleId="Title"><w:name w:val="Title"/><w:basedOn w:val="Normal"/><w:qFormat/><w:pPr><w:spacing w:after="160"/></w:pPr><w:rPr>$font<w:b/><w:sz w:val="30"/><w:szCs w:val="30"/></w:rPr></w:style><w:style w:type="table" w:default="1" w:styleId="TableNormal"><w:name w:val="Normal Table"/><w:tblPr><w:tblInd w:w="0" w:type="dxa"/><w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="108" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr></w:style></w:styles>
"@
$parts = [ordered]@{
    '[Content_Types].xml'          = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>'
    '_rels/.rels'                  = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>'
    'word/_rels/document.xml.rels' = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>'
    'word/document.xml'            = $sb.ToString()
    'word/styles.xml'              = $styles.Trim()
}
if (Test-Path -LiteralPath $Out) { throw "Already exists: $Out" }
$fs = [IO.File]::Open($Out, 'CreateNew')
$zip = New-Object IO.Compression.ZipArchive($fs, [IO.Compression.ZipArchiveMode]::Create)
try {
    foreach ($k in $parts.Keys) {
        $sw = New-Object IO.StreamWriter($zip.CreateEntry($k).Open(), $utf8)
        $sw.Write($parts[$k]); $sw.Dispose()
    }
} finally { $zip.Dispose(); $fs.Dispose() }
Get-Item -LiteralPath $Out | Select-Object FullName, Length
