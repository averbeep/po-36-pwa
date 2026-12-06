Add-Type -AssemblyName System.Drawing

function New-AppIcon([int]$size, [string]$path) {
    $bmp = New-Object System.Drawing.Bitmap($size, $size)
    $g = [System.Drawing.Graphics]::FromImage($bmp)
    $g.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::AntiAlias

    # Rounded-rect gradient background
    $radius = [int]($size * 0.22)
    $rect = New-Object System.Drawing.Rectangle(0, 0, $size, $size)
    $pathShape = New-Object System.Drawing.Drawing2D.GraphicsPath
    $d = $radius * 2
    $pathShape.AddArc($rect.X, $rect.Y, $d, $d, 180, 90)
    $pathShape.AddArc($rect.Right - $d, $rect.Y, $d, $d, 270, 90)
    $pathShape.AddArc($rect.Right - $d, $rect.Bottom - $d, $d, $d, 0, 90)
    $pathShape.AddArc($rect.X, $rect.Bottom - $d, $d, $d, 90, 90)
    $pathShape.CloseFigure()

    $brush = New-Object System.Drawing.Drawing2D.LinearGradientBrush(
        $rect,
        [System.Drawing.Color]::FromArgb(255, 0, 122, 255),
        [System.Drawing.Color]::FromArgb(255, 0, 82, 204),
        [System.Drawing.Drawing2D.LinearGradientMode]::ForwardDiagonal)
    $g.FillPath($brush, $pathShape)

    # Lightning bolt (normalized 100x100 coords)
    $nx = @(62.0, 24.0, 45.0, 38.0, 76.0, 54.0)
    $ny = @(8.0, 56.0, 56.0, 92.0, 42.0, 42.0)
    $pts = New-Object 'System.Drawing.PointF[]' 6
    for ($i = 0; $i -lt 6; $i++) {
        $pts[$i] = New-Object System.Drawing.PointF([single]($nx[$i] * $size / 100.0), [single]($ny[$i] * $size / 100.0))
    }
    $g.FillPolygon([System.Drawing.Brushes]::White, $pts)

    $g.Dispose()
    $bmp.Save($path, [System.Drawing.Imaging.ImageFormat]::Png)
    $bmp.Dispose()
    Write-Output ("OK " + $path)
}

$dir = Split-Path -Parent $MyInvocation.MyCommand.Path
New-AppIcon 192 (Join-Path $dir "icons\icon-192.png")
New-AppIcon 512 (Join-Path $dir "icons\icon-512.png")
New-AppIcon 180 (Join-Path $dir "icons\icon-180.png")