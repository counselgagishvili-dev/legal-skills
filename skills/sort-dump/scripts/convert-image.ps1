param(
    [Parameter(Mandatory = $true)][string]$In,
    [Parameter(Mandatory = $true)][string]$Out,
    [int]$MaxSide = 2400
)
# Converts a TIFF/HEIC/AVIF image (first frame) to a JPEG that the Read tool can open.
# Uses Windows' own image codecs (HEIC needs the "HEIF Image Extensions" from the Store).
# Only for reading: the JPEG goes into the work folder, never into the sorted folder.
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName PresentationCore, WindowsBase
$fs = [IO.File]::OpenRead($In)
try {
    $dec = [Windows.Media.Imaging.BitmapDecoder]::Create($fs, 'PreservePixelFormat', 'OnLoad')
    $frame = $dec.Frames[0]
    $scale = [Math]::Min(1.0, $MaxSide / [Math]::Max($frame.PixelWidth, $frame.PixelHeight))
    $src = if ($scale -lt 1) { New-Object Windows.Media.Imaging.TransformedBitmap($frame, (New-Object Windows.Media.ScaleTransform($scale, $scale))) } else { $frame }
    $enc = New-Object Windows.Media.Imaging.JpegBitmapEncoder
    $enc.QualityLevel = 88
    $enc.Frames.Add([Windows.Media.Imaging.BitmapFrame]::Create($src))
    $os = [IO.File]::Create($Out)
    try { $enc.Save($os) } finally { $os.Dispose() }
    "Converted: $Out ($($dec.Frames.Count) page(s) in the source; only the first was converted)"
} finally { $fs.Dispose() }
