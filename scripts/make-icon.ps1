Add-Type -AssemblyName System.Drawing
$size = 256
$bmp = New-Object System.Drawing.Bitmap($size, $size, [System.Drawing.Imaging.PixelFormat]::Format32bppArgb)
$g = [System.Drawing.Graphics]::FromImage($bmp)
$g.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::AntiAlias
$g.Clear([System.Drawing.Color]::Transparent)

$path = New-Object System.Drawing.Drawing2D.GraphicsPath
$r = 44
$path.AddArc(16, 16, $r * 2, $r * 2, 180, 90)
$path.AddArc($size - 16 - $r * 2, 16, $r * 2, $r * 2, 270, 90)
$path.AddArc($size - 16 - $r * 2, $size - 16 - $r * 2, $r * 2, $r * 2, 0, 90)
$path.AddArc(16, $size - 16 - $r * 2, $r * 2, $r * 2, 90, 90)
$path.CloseFigure()
$brush = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(255, 10, 11, 13))
$g.FillPath($brush, $path)
$penBorder = New-Object System.Drawing.Pen([System.Drawing.Color]::FromArgb(255, 34, 37, 42), 2)
$g.DrawPath($penBorder, $path)

$pen = New-Object System.Drawing.Pen([System.Drawing.Color]::FromArgb(255, 0, 214, 160), 17)
$pen.LineJoin = [System.Drawing.Drawing2D.LineJoin]::Round
$g.DrawLine($pen, 72, 184, 72, 74)
$g.DrawLine($pen, 72, 74, 184, 184)
$g.DrawLine($pen, 184, 184, 184, 74)
$pen2 = New-Object System.Drawing.Pen([System.Drawing.Color]::FromArgb(255, 246, 247, 249), 3)
$g.DrawLine($pen2, 62, 200, 194, 200)

$ms = New-Object System.IO.MemoryStream
$bmp.Save($ms, [System.Drawing.Imaging.ImageFormat]::Png)
$png = $ms.ToArray()

$fs = New-Object System.IO.FileStream("E:\NovaOffice\src\NovaOffice\app.ico", [System.IO.FileMode]::Create)
$bw = New-Object System.IO.BinaryWriter($fs)
$bw.Write([UInt16]0)
$bw.Write([UInt16]1)
$bw.Write([UInt16]1)
$bw.Write([Byte]0)
$bw.Write([Byte]0)
$bw.Write([Byte]0)
$bw.Write([Byte]0)
$bw.Write([UInt16]1)
$bw.Write([UInt16]32)
$bw.Write([UInt32]$png.Length)
$bw.Write([UInt32]22)
$bw.Write($png)
$bw.Flush()
$bw.Close()
$fs.Close()
$g.Dispose()
$bmp.Dispose()
Write-Output ("icon bytes: " + (Get-Item "E:\NovaOffice\src\NovaOffice\app.ico").Length)
