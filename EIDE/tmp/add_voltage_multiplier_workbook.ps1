$ErrorActionPreference = 'Stop'

$sourcePath = 'D:\desktop\周期信号测量参数.xlsx'
$targetPath = 'D:\desktop\周期信号测量参数_电压倍率修正版_v2.xlsx'

if (-not (Test-Path -LiteralPath $sourcePath)) {
    throw "源文件不存在：$sourcePath"
}
if (Test-Path -LiteralPath $targetPath) {
    throw "目标文件已存在，拒绝覆盖：$targetPath"
}

Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem

$utf8 = New-Object System.Text.UTF8Encoding($false)
$mainNs = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'

function New-CellElement {
    param(
        [xml]$Document,
        [string]$Reference,
        [int]$Style,
        [ValidateSet('text', 'number')][string]$Type,
        [string]$Value
    )

    $cell = $Document.CreateElement('c', $mainNs)
    [void]$cell.SetAttribute('r', $Reference)
    [void]$cell.SetAttribute('s', [string]$Style)

    if ($Type -eq 'text') {
        [void]$cell.SetAttribute('t', 'inlineStr')
        $inline = $Document.CreateElement('is', $mainNs)
        $text = $Document.CreateElement('t', $mainNs)
        $text.InnerText = $Value
        [void]$inline.AppendChild($text)
        [void]$cell.AppendChild($inline)
    }
    else {
        $number = $Document.CreateElement('v', $mainNs)
        $number.InnerText = $Value
        [void]$cell.AppendChild($number)
    }

    return $cell
}

function Add-MultiplierRow {
    param(
        [string]$XmlText,
        [string]$LastColumn,
        [string]$Multiplier
    )

    $document = New-Object System.Xml.XmlDocument
    $document.PreserveWhitespace = $true
    $document.LoadXml($XmlText)

    $ns = New-Object System.Xml.XmlNamespaceManager($document.NameTable)
    $ns.AddNamespace('m', $mainNs)

    $sheetData = $document.SelectSingleNode('//m:sheetData', $ns)
    if ($null -eq $sheetData) {
        throw '工作表缺少 sheetData 节点'
    }
    if ($null -ne $document.SelectSingleNode('//m:row[@r="3"]', $ns)) {
        throw '工作表第 3 行已被占用，拒绝修改'
    }

    $row = $document.CreateElement('row', $mainNs)
    [void]$row.SetAttribute('r', '3')
    [void]$row.SetAttribute('ht', '23')
    [void]$row.SetAttribute('customHeight', '1')
    [void]$row.AppendChild((New-CellElement -Document $document -Reference 'A3' -Style 6 -Type text -Value '电压倍率'))
    [void]$row.AppendChild((New-CellElement -Document $document -Reference 'B3' -Style 7 -Type number -Value $Multiplier))
    [void]$row.AppendChild((New-CellElement -Document $document -Reference 'C3' -Style 2 -Type text -Value '模式配置值；原页面输入及理论标称值保持不变，不再额外乘此倍率。'))

    $row4 = $document.SelectSingleNode('//m:row[@r="4"]', $ns)
    if ($null -ne $row4) {
        [void]$sheetData.InsertBefore($row, $row4)
    }
    else {
        [void]$sheetData.AppendChild($row)
    }

    $mergeCells = $document.SelectSingleNode('//m:mergeCells', $ns)
    if ($null -eq $mergeCells) {
        throw '工作表缺少 mergeCells 节点'
    }
    $merge = $document.CreateElement('mergeCell', $mainNs)
    [void]$merge.SetAttribute('ref', "C3:$LastColumn`3")
    [void]$mergeCells.AppendChild($merge)
    [void]$mergeCells.SetAttribute('count', [string]$mergeCells.ChildNodes.Count)

    return $document.OuterXml
}

$sourceStream = [System.IO.File]::OpenRead($sourcePath)
$sourceZip = New-Object System.IO.Compression.ZipArchive($sourceStream, [System.IO.Compression.ZipArchiveMode]::Read, $false, $utf8)
$targetStream = [System.IO.File]::Open($targetPath, [System.IO.FileMode]::CreateNew, [System.IO.FileAccess]::ReadWrite, [System.IO.FileShare]::None)
$targetZip = New-Object System.IO.Compression.ZipArchive($targetStream, [System.IO.Compression.ZipArchiveMode]::Create, $false, $utf8)

try {
    foreach ($entry in $sourceZip.Entries) {
        $newEntry = $targetZip.CreateEntry($entry.FullName, [System.IO.Compression.CompressionLevel]::Optimal)
        $input = $entry.Open()
        $output = $newEntry.Open()
        try {
            if ($entry.FullName -eq 'xl/worksheets/sheet1.xml' -or $entry.FullName -eq 'xl/worksheets/sheet2.xml') {
                $reader = New-Object System.IO.StreamReader($input, $utf8, $true)
                try { $xmlText = $reader.ReadToEnd() }
                finally { $reader.Dispose() }

                if ($entry.FullName -eq 'xl/worksheets/sheet1.xml') {
                    $updated = Add-MultiplierRow -XmlText $xmlText -LastColumn 'G' -Multiplier '0.5'
                }
                else {
                    $updated = Add-MultiplierRow -XmlText $xmlText -LastColumn 'H' -Multiplier '1.0'
                }

                $writer = New-Object System.IO.StreamWriter($output, $utf8)
                try { $writer.Write($updated) }
                finally { $writer.Dispose() }
            }
            else {
                $input.CopyTo($output)
            }
        }
        finally {
            $input.Dispose()
            $output.Dispose()
        }
    }
}
catch {
    $targetZip.Dispose()
    $targetStream.Dispose()
    $sourceZip.Dispose()
    $sourceStream.Dispose()
    if (Test-Path -LiteralPath $targetPath) {
        Remove-Item -LiteralPath $targetPath -Force
    }
    throw
}
finally {
    if ($null -ne $targetZip) { $targetZip.Dispose() }
    if ($null -ne $targetStream) { $targetStream.Dispose() }
    if ($null -ne $sourceZip) { $sourceZip.Dispose() }
    if ($null -ne $sourceStream) { $sourceStream.Dispose() }
}

Write-Output ('TARGET=' + $targetPath)
Write-Output 'NORMAL_MULTIPLIER=0.5'
Write-Output 'ANTI_MULTIPLIER=1.0'
