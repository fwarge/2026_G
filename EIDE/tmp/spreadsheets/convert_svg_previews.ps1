Add-Type -AssemblyName System.Drawing

$inputDir = Join-Path $PSScriptRoot '..\..\outputs\periodic_signal_tests_20260801\previews'
$inputDir = [System.IO.Path]::GetFullPath($inputDir)

Get-ChildItem -LiteralPath $inputDir -Filter 'sheet_*.svg' | ForEach-Object {
    [xml]$svg = Get-Content -LiteralPath $_.FullName -Raw -Encoding UTF8
    $root = $svg.DocumentElement
    $width = [int][double]$root.GetAttribute('width')
    $height = [int][double]$root.GetAttribute('height')
    $bitmap = New-Object System.Drawing.Bitmap $width, $height
    $graphics = [System.Drawing.Graphics]::FromImage($bitmap)
    $graphics.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::AntiAlias
    $graphics.TextRenderingHint = [System.Drawing.Text.TextRenderingHint]::ClearTypeGridFit
    $graphics.Clear([System.Drawing.Color]::White)

    foreach ($node in $root.ChildNodes) {
        if ($node.LocalName -eq 'rect') {
            $x = [single]([double]($node.GetAttribute('x') -as [string]))
            $y = [single]([double]($node.GetAttribute('y') -as [string]))
            $w = [single]([double]($node.GetAttribute('width') -as [string]))
            $h = [single]([double]($node.GetAttribute('height') -as [string]))
            if ($node.GetAttribute('width') -eq '100%') {
                $x = 0; $y = 0; $w = $width; $h = $height
            }
            $fillText = $node.GetAttribute('fill')
            if (-not $fillText) { $fillText = '#FFFFFF' }
            $brush = New-Object System.Drawing.SolidBrush ([System.Drawing.ColorTranslator]::FromHtml($fillText))
            $graphics.FillRectangle($brush, $x, $y, $w, $h)
            $brush.Dispose()
            $strokeText = $node.GetAttribute('stroke')
            if ($strokeText) {
                $pen = New-Object System.Drawing.Pen ([System.Drawing.ColorTranslator]::FromHtml($strokeText)), 1
                $graphics.DrawRectangle($pen, $x, $y, $w, $h)
                $pen.Dispose()
            }
        }
        elseif ($node.LocalName -eq 'text') {
            $x = [single][double]$node.GetAttribute('x')
            $y = [single][double]$node.GetAttribute('y')
            $sizeText = $node.GetAttribute('font-size')
            $size = if ($sizeText) { [single][double]$sizeText } else { [single]12 }
            $style = if ($node.GetAttribute('font-weight') -eq '700') { [System.Drawing.FontStyle]::Bold } else { [System.Drawing.FontStyle]::Regular }
            $font = New-Object System.Drawing.Font 'Microsoft YaHei', $size, $style, ([System.Drawing.GraphicsUnit]::Pixel)
            $colorText = $node.GetAttribute('fill')
            if (-not $colorText) { $colorText = '#1F1F1F' }
            $brush = New-Object System.Drawing.SolidBrush ([System.Drawing.ColorTranslator]::FromHtml($colorText))
            $anchor = $node.GetAttribute('text-anchor')
            $currentY = $y - $size
            $tspans = @($node.ChildNodes | Where-Object { $_.LocalName -eq 'tspan' })
            if ($tspans.Count -eq 0) {
                $textValue = $node.InnerText
                $drawX = $x
                if ($anchor -eq 'middle') { $drawX -= $graphics.MeasureString($textValue, $font).Width / 2 }
                $graphics.DrawString($textValue, $font, $brush, $drawX, $currentY)
            }
            else {
                foreach ($span in $tspans) {
                    $dyText = $span.GetAttribute('dy')
                    if ($dyText) { $currentY += [single][double]$dyText }
                    $textValue = $span.InnerText
                    $drawX = $x
                    if ($anchor -eq 'middle') { $drawX -= $graphics.MeasureString($textValue, $font).Width / 2 }
                    $graphics.DrawString($textValue, $font, $brush, $drawX, $currentY)
                }
            }
            $brush.Dispose()
            $font.Dispose()
        }
    }

    $outputPath = [System.IO.Path]::ChangeExtension($_.FullName, '.png')
    $bitmap.Save($outputPath, [System.Drawing.Imaging.ImageFormat]::Png)
    $graphics.Dispose()
    $bitmap.Dispose()
    Write-Output $outputPath
}
