# Three overlapping tab silhouettes. Render at 4x for clean small taskbar sizes.
param([Parameter(Mandatory)] [string] $OutIco, [string] $PreviewPng)
Add-Type -AssemblyName System.Drawing
function Draw-Icon([int]$size) {
    $large = [Drawing.Bitmap]::new(4*$size,4*$size)
    $g = [Drawing.Graphics]::FromImage($large)
    $g.SmoothingMode='AntiAlias'
    $g.ScaleTransform($size/64.0,$size/64.0)
    $tab = [Drawing.Drawing2D.GraphicsPath]::new()
    $tab.AddArc(0,0,42,42,180,90)
    $tab.AddLine(21,0,66,0)
    $tab.AddBezier(66,0,86,0,86,23,106,23)
    $tab.AddLine(106,23,161,23)
    $tab.AddArc(140,23,42,42,270,90)
    $tab.AddArc(132,95,50,50,0,90)
    $tab.AddArc(0,95,50,50,90,90)
    $tab.CloseFigure()
    foreach($layer in @(
        @{X=63;Y=13;A='#AF92FF';B='#5222D7'},
        @{X=37;Y=55;A='#52D6FF';B='#2155F8'},
        @{X=11;Y=97;A='#2BE7D8';B='#084AD7'}
    )){
        $state=$g.Save()
        $g.TranslateTransform($layer.X,$layer.Y)
        $fill=[Drawing.Drawing2D.LinearGradientBrush]::new([Drawing.Point]::new(20,1),[Drawing.Point]::new(135,155),[Drawing.ColorTranslator]::FromHtml($layer.A),[Drawing.ColorTranslator]::FromHtml($layer.B))
        $fill.WrapMode="TileFlipXY"
        $g.FillPath($fill,$tab)
        $fill.Dispose()
        $edge=[Drawing.Pen]::new([Drawing.Color]::FromArgb(145,255,255,255),2)
        $g.DrawPath($edge,$tab)
        $edge.Dispose()
        $g.SetClip($tab)
        $glint=[Drawing.Drawing2D.GraphicsPath]::new()
        $glint.AddBezier(0,114,45,72,103,119,182,40)
        $glint.AddLine(182,40,182,160)
        $glint.AddLine(182,160,0,160)
        $glint.CloseFigure()
        $shade=[Drawing.SolidBrush]::new([Drawing.Color]::FromArgb(55,22,36,181))
        $g.FillPath($shade,$glint)
        $shade.Dispose()
        $glint.Dispose()
        $g.Restore($state)
    }
    $line=[Drawing.Pen]::new([Drawing.Color]::White,15)
    $line.StartCap='Round'; $line.EndCap='Round'
    $g.DrawLine($line,52,163,148,163)
    $g.DrawLine($line,52,196,105,196)
    $line.Dispose()
    $tab.Dispose()
    $g.Dispose()
    $bmp = [Drawing.Bitmap]::new($size,$size)
    $g=[Drawing.Graphics]::FromImage($bmp)
    $g.InterpolationMode='HighQualityBicubic'
    $g.PixelOffsetMode='HighQuality'
    $g.DrawImage($large,0,0,$size,$size)
    $g.Dispose()
    $large.Dispose()
    return $bmp
}

function Get-DibBytes([System.Drawing.Bitmap]$bmp) {
    $s = $bmp.Width
    $rect = New-Object System.Drawing.Rectangle 0, 0, $s, $s
    $data = $bmp.LockBits($rect, 'ReadOnly', [System.Drawing.Imaging.PixelFormat]::Format32bppArgb)
    $pixels = New-Object byte[] ($s * $s * 4)
    [System.Runtime.InteropServices.Marshal]::Copy($data.Scan0, $pixels, 0, $pixels.Length)
    $bmp.UnlockBits($data)
    $maskStride = [int]([math]::Ceiling($s / 32.0) * 4)
    $ms = New-Object System.IO.MemoryStream
    $bw = New-Object System.IO.BinaryWriter $ms
    # BITMAPINFOHEADER: height is doubled to cover the (unused, all-zero) AND mask
    $bw.Write([int]40); $bw.Write([int]$s); $bw.Write([int]($s * 2)); $bw.Write([uint16]1); $bw.Write([uint16]32)
    $bw.Write([int]0); $bw.Write([int]($s * $s * 4 + $maskStride * $s)); $bw.Write([int]0); $bw.Write([int]0)
    $bw.Write([int]0); $bw.Write([int]0)
    for ($row = $s - 1; $row -ge 0; $row--) { $bw.Write($pixels, $row * $s * 4, $s * 4) }   # bottom-up BGRA
    $bw.Write((New-Object byte[] ($maskStride * $s)))
    $bw.Flush()
    return , $ms.ToArray()
}

$sizes = 16, 24, 32, 48, 64, 128, 256
$pngs = @()
foreach ($s in $sizes) {
    $bmp = Draw-Icon $s
    if ($s -ge 256) {
        $ms = New-Object System.IO.MemoryStream
        $bmp.Save($ms, [System.Drawing.Imaging.ImageFormat]::Png)
        if ($PreviewPng) { $bmp.Save($PreviewPng, [System.Drawing.Imaging.ImageFormat]::Png) }
        $pngs += , $ms.ToArray()
    } else {
        $pngs += , (Get-DibBytes $bmp)
    }
    $bmp.Dispose()
}

# ICONDIR + ICONDIRENTRYs + image payloads
$out = New-Object System.IO.MemoryStream
$w = New-Object System.IO.BinaryWriter $out
$w.Write([uint16]0); $w.Write([uint16]1); $w.Write([uint16]$sizes.Count)
$offset = 6 + 16 * $sizes.Count
for ($i = 0; $i -lt $sizes.Count; $i++) {
    $dim = if ($sizes[$i] -ge 256) { 0 } else { $sizes[$i] }
    $w.Write([byte]$dim); $w.Write([byte]$dim); $w.Write([byte]0); $w.Write([byte]0)
    $w.Write([uint16]1); $w.Write([uint16]32)
    $w.Write([uint32]$pngs[$i].Length); $w.Write([uint32]$offset)
    $offset += $pngs[$i].Length
}
foreach ($p in $pngs) { $w.Write($p) }
$w.Flush()
[System.IO.File]::WriteAllBytes($OutIco, $out.ToArray())
"wrote $OutIco ($($out.Length) bytes, sizes: $($sizes -join ', '))"
