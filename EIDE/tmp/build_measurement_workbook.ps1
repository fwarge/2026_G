$ErrorActionPreference = 'Stop'

$targetPath = 'D:\desktop\周期信号测量参数.xlsx'
$previewPath = 'D:\desktop\STM32\HAL\STM32F407VET6\2026_G\EIDE\tmp\周期信号测量参数_预览.pdf'

function Get-OleColor([int]$r, [int]$g, [int]$b) {
    return $r + 256 * $g + 65536 * $b
}

function Set-RangeFont($range, [string]$name = 'Microsoft YaHei', [double]$size = 10) {
    $range.Font.Name = $name
    $range.Font.Size = $size
}

function Set-TableHeader($range) {
    $range.Interior.Color = Get-OleColor 31 78 121
    $range.Font.Color = Get-OleColor 255 255 255
    $range.Font.Bold = $true
    $range.HorizontalAlignment = -4108
    $range.VerticalAlignment = -4108
    $range.WrapText = $true
    $range.Borders.Color = Get-OleColor 200 210 220
    $range.Borders.LineStyle = 1
    $range.Borders.Weight = 2
}

function Set-LightTable($range) {
    $range.Borders.Color = Get-OleColor 220 226 232
    $range.Borders.LineStyle = 1
    $range.Borders.Weight = 2
    $range.VerticalAlignment = -4108
}

function Set-TitleBand($sheet, [string]$title, [string]$subtitle, [string]$lastColumn) {
    $sheet.Range("A1:${lastColumn}1").Merge()
    $sheet.Range('A1').Value2 = $title
    $sheet.Range('A1').Interior.Color = Get-OleColor 15 55 87
    $sheet.Range('A1').Font.Color = Get-OleColor 255 255 255
    $sheet.Range('A1').Font.Bold = $true
    $sheet.Range('A1').Font.Size = 16
    $sheet.Range('A1').HorizontalAlignment = -4131
    $sheet.Range('A1').VerticalAlignment = -4108
    $sheet.Rows.Item(1).RowHeight = 30

    $sheet.Range("A2:${lastColumn}2").Merge()
    $sheet.Range('A2').Value2 = $subtitle
    $sheet.Range('A2').Interior.Color = Get-OleColor 221 235 247
    $sheet.Range('A2').Font.Color = Get-OleColor 46 70 90
    $sheet.Range('A2').Font.Size = 10
    $sheet.Range('A2').WrapText = $true
    $sheet.Range('A2').VerticalAlignment = -4108
    $sheet.Rows.Item(2).RowHeight = 36
}

$excel = $null
$workbook = $null
try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.ScreenUpdating = $false

    $workbook = $excel.Workbooks.Add()
    while ($workbook.Worksheets.Count -lt 2) {
        [void]$workbook.Worksheets.Add()
    }
    while ($workbook.Worksheets.Count -gt 2) {
        $workbook.Worksheets.Item($workbook.Worksheets.Count).Delete()
    }

    $normal = $workbook.Worksheets.Item(1)
    $anti = $workbook.Worksheets.Item(2)
    $normal.Name = '常规测量模式'
    $anti.Name = '抗干扰测量模式'

    Set-TitleBand $normal '周期信号测量参数 - 常规测量模式' '依据页面当前设置：直流偏置 0 V；仅保留 n=1、n=3、n=5。页面输入单位为 mVpp，峰值幅度由公式自动除以 2。' 'G'
    $normal.Range('A4:G4').Value2 = @('谐波次数 n','频率 (kHz)','页面输入 (mVpp)','峰值幅度 (mV)','相位 (°)','是否保留','说明')
    Set-TableHeader $normal.Range('A4:G4')

    $settings = @(
        @(1, 10, 36, 0, '是', '基波'),
        @(2, 20, 50, 0, '否', '页面未保留'),
        @(3, 30, 8, 180, '是', '3次谐波'),
        @(4, 40, 45, 0, '否', '页面未保留'),
        @(5, 50, 6, 0, '是', '5次谐波'),
        @(16, 160, 110, 15, '否', '页面未保留')
    )
    for ($i = 0; $i -lt $settings.Count; $i++) {
        $row = 5 + $i
        $normal.Cells.Item($row, 1).Value2 = $settings[$i][0]
        $normal.Cells.Item($row, 2).Value2 = $settings[$i][1]
        $normal.Cells.Item($row, 3).Value2 = $settings[$i][2]
        $normal.Cells.Item($row, 4).Formula = '=IF(F' + $row + '="是",C' + $row + '/2,0)'
        $normal.Cells.Item($row, 5).Value2 = $settings[$i][3]
        $normal.Cells.Item($row, 6).Value2 = $settings[$i][4]
        $normal.Cells.Item($row, 7).Value2 = $settings[$i][5]
    }
    Set-LightTable $normal.Range('A5:G10')
    $normal.Range('A5:F10').HorizontalAlignment = -4108
    $normal.Range('C5:E10').NumberFormat = '0.000'
    $normal.Range('A5:G10').FormatConditions.Delete()
    $normal.Range('A5:G10').Rows.RowHeight = 22
    $normal.Range('A4:G10').AutoFilter() | Out-Null

    $normal.Range('A12:G12').Merge()
    $normal.Range('A12').Value2 = '标称测量值与实测记录'
    $normal.Range('A12').Interior.Color = Get-OleColor 217 234 211
    $normal.Range('A12').Font.Bold = $true
    $normal.Range('A12').Font.Color = Get-OleColor 39 78 19
    $normal.Range('A13:G13').Value2 = @('测量项目','标称值','允许误差','实测值','误差','结论','备注')
    Set-TableHeader $normal.Range('A13:G13')

    $metrics = @(
        @('基频 (kHz)', '=B5', 1, '题目频率误差要求'),
        @('合成峰峰值 Upp (mV)', '=MAX($K$5:$K$3605)-MIN($K$5:$K$3605)', 5, '按各保留分量和相位重建'),
        @('真有效值 Urms (mV)', '=SQRT(SUMSQ(D5:D10)/2)', 5, '各正弦分量均方根合成'),
        @('基波峰值 A1 (mV)', '=D5', 5, '频谱显示幅值为峰值'),
        @('3次谐波峰值 A3 (mV)', '=D7', 5, '频谱显示幅值为峰值'),
        @('5次谐波峰值 A5 (mV)', '=D9', 5, '频谱显示幅值为峰值')
    )
    for ($i = 0; $i -lt $metrics.Count; $i++) {
        $row = 14 + $i
        $normal.Cells.Item($row, 1).Value2 = $metrics[$i][0]
        $normal.Cells.Item($row, 2).Formula = $metrics[$i][1]
        $normal.Cells.Item($row, 3).Value2 = $metrics[$i][2]
        $normal.Cells.Item($row, 5).Formula = '=IF(D' + $row + '="","",D' + $row + '-B' + $row + ')'
        $normal.Cells.Item($row, 6).Formula = '=IF(D' + $row + '="","待填写",IF(ABS(E' + $row + ')<=C' + $row + ',"通过","超差"))'
        $normal.Cells.Item($row, 7).Value2 = $metrics[$i][3]
    }
    Set-LightTable $normal.Range('A14:G19')
    $normal.Range('B14:E19').NumberFormat = '0.000'
    $normal.Range('D14:D19').Interior.Color = Get-OleColor 255 242 204
    $normal.Range('F14:F19').Interior.Color = Get-OleColor 242 242 242
    $normal.Range('A14:A19').Font.Bold = $true

    $normal.Range('A21:G21').Merge()
    $normal.Range('A21').Value2 = '结论：本页面有效信号为 10 kHz 基波 + 30 kHz 三次谐波 + 50 kHz 五次谐波；理论 Upp=50 mV，Urms≈13.210 mV。'
    $normal.Range('A21').Interior.Color = Get-OleColor 255 242 204
    $normal.Range('A21').WrapText = $true
    $normal.Rows.Item(21).RowHeight = 34

    $normal.Range('J4:K4').Value2 = @('基波相位角 (°)','重建瞬时电压 (mV)')
    $normal.Range('J5').Value2 = 0
    $normal.Range('J6').Formula = '=J5+0.1'
    $normal.Range('J6:J3605').FillDown()
    $normal.Range('K5').Formula = '=IF($F$5="是",$D$5*SIN(RADIANS($A$5*J5+$E$5)),0)+IF($F$6="是",$D$6*SIN(RADIANS($A$6*J5+$E$6)),0)+IF($F$7="是",$D$7*SIN(RADIANS($A$7*J5+$E$7)),0)+IF($F$8="是",$D$8*SIN(RADIANS($A$8*J5+$E$8)),0)+IF($F$9="是",$D$9*SIN(RADIANS($A$9*J5+$E$9)),0)+IF($F$10="是",$D$10*SIN(RADIANS($A$10*J5+$E$10)),0)'
    $normal.Range('K5:K3605').FillDown()
    $normal.Columns('J:K').Hidden = $true

    $normal.Columns('A').ColumnWidth = 24
    $normal.Columns('B').ColumnWidth = 14
    $normal.Columns('C').ColumnWidth = 17
    $normal.Columns('D').ColumnWidth = 18
    $normal.Columns('E').ColumnWidth = 13
    $normal.Columns('F').ColumnWidth = 13
    $normal.Columns('G').ColumnWidth = 32
    Set-RangeFont $normal.Range('A1:K3605')
    $normal.Range('A1').Font.Size = 16
    $normal.PageSetup.PrintArea = '$A$1:$G$21'
    $normal.PageSetup.Orientation = 2
    $normal.PageSetup.Zoom = $false
    $normal.PageSetup.FitToPagesWide = 1
    $normal.PageSetup.FitToPagesTall = 1
    $normal.Activate()
    $excel.ActiveWindow.DisplayGridlines = $false
    $excel.ActiveWindow.SplitRow = 4
    $excel.ActiveWindow.FreezePanes = $true

    Set-TitleBand $anti '周期信号测量参数 - 抗干扰测量模式' '被测信号沿用常规测量页的有效分量；叠加单频干扰 uJ 后，最终显示结果仍应恢复被测信号本身，不应把 uJ 计入 Upp、Urms 或谐波幅值。' 'H'
    $anti.Range('A4:F4').Value2 = @('谐波次数 n','频率 (kHz)','页面输入 (mVpp)','峰值幅度 (mV)','相位 (°)','来源')
    Set-TableHeader $anti.Range('A4:F4')
    $sourceRows = @(5,7,9)
    for ($i = 0; $i -lt 3; $i++) {
        $row = 5 + $i
        $src = $sourceRows[$i]
        $anti.Cells.Item($row,1).Formula = "='常规测量模式'!A$src"
        $anti.Cells.Item($row,2).Formula = "='常规测量模式'!B$src"
        $anti.Cells.Item($row,3).Formula = "='常规测量模式'!C$src"
        $anti.Cells.Item($row,4).Formula = "='常规测量模式'!D$src"
        $anti.Cells.Item($row,5).Formula = "='常规测量模式'!E$src"
        $anti.Cells.Item($row,6).Value2 = '常规测量模式有效分量'
    }
    Set-LightTable $anti.Range('A5:F7')
    $anti.Range('A5:E7').HorizontalAlignment = -4108
    $anti.Range('B5:E7').NumberFormat = '0.000'

    $anti.Range('A9:H9').Merge()
    $anti.Range('A9').Value2 = '抗干扰输入组合'
    $anti.Range('A9').Interior.Color = Get-OleColor 252 228 214
    $anti.Range('A9').Font.Bold = $true
    $anti.Range('A9').Font.Color = Get-OleColor 132 60 12
    $anti.Range('A10:H10').Value2 = @('编号','被测信号','uJ 频率','uJ 幅值 (mVpp)','总输入 Vpp 上界 (mVpp)','预期输出','主要检查点','实测备注')
    Set-TableHeader $anti.Range('A10:H10')
    $tests = @(
        @('J1','本页C3信号','1.000 MHz',200,'最差信干比：干扰幅度为被测信号4倍'),
        @('J4','本页C3信号','1.00025 MHz',200,'干扰偏离500 Hz频点，检查FFT泄漏'),
        @('J5-2M','本页C3信号','2.000 MHz',200,'检查高频寄生耦合与滤波器响应'),
        @('J5-5M','本页C3信号','5.000 MHz',200,'检查高频寄生耦合与滤波器响应'),
        @('J5-10M','本页C3信号','10.000 MHz',200,'检查高频寄生耦合与滤波器响应'),
        @('J6-100k','本页C3信号','kFs±100 kHz',200,'专门攻击ADC混叠至基频附近'),
        @('J6-499.5k','本页C3信号','kFs±499.5 kHz',200,'专门攻击ADC混叠至通带上缘')
    )
    for ($i = 0; $i -lt $tests.Count; $i++) {
        $row = 11 + $i
        $anti.Cells.Item($row,1).Value2 = $tests[$i][0]
        $anti.Cells.Item($row,2).Value2 = $tests[$i][1]
        $anti.Cells.Item($row,3).Value2 = $tests[$i][2]
        $anti.Cells.Item($row,4).Value2 = $tests[$i][3]
        $anti.Cells.Item($row,5).Formula = "='常规测量模式'!B15+D$row"
        $anti.Cells.Item($row,6).Value2 = '恢复C3标称参数'
        $anti.Cells.Item($row,7).Value2 = $tests[$i][4]
        $anti.Cells.Item($row,8).Value2 = ''
    }
    Set-LightTable $anti.Range('A11:H17')
    $anti.Range('A11:F17').HorizontalAlignment = -4108
    $anti.Range('D11:E17').NumberFormat = '0.000'
    $anti.Range('H11:H17').Interior.Color = Get-OleColor 255 242 204
    $anti.Range('G11:H17').WrapText = $true
    $anti.Range('A11:H17').Rows.RowHeight = 31

    $anti.Range('A19:G19').Merge()
    $anti.Range('A19').Value2 = '抗干扰模式标称值与实测记录'
    $anti.Range('A19').Interior.Color = Get-OleColor 217 234 211
    $anti.Range('A19').Font.Bold = $true
    $anti.Range('A19').Font.Color = Get-OleColor 39 78 19
    $anti.Range('A20:G20').Value2 = @('测量项目','标称值','允许误差','实测值','误差','结论','备注')
    Set-TableHeader $anti.Range('A20:G20')
    $normalMetricRows = @(14,15,16,17,18,19)
    for ($i = 0; $i -lt $normalMetricRows.Count; $i++) {
        $row = 21 + $i
        $src = $normalMetricRows[$i]
        $anti.Cells.Item($row,1).Formula = "='常规测量模式'!A$src"
        $anti.Cells.Item($row,2).Formula = "='常规测量模式'!B$src"
        $anti.Cells.Item($row,3).Formula = "='常规测量模式'!C$src"
        $anti.Cells.Item($row,5).Formula = '=IF(D' + $row + '="","",D' + $row + '-B' + $row + ')'
        $anti.Cells.Item($row,6).Formula = '=IF(D' + $row + '="","待填写",IF(ABS(E' + $row + ')<=C' + $row + ',"通过","超差"))'
        $anti.Cells.Item($row,7).Value2 = '应与无干扰C3结果一致'
    }
    Set-LightTable $anti.Range('A21:G26')
    $anti.Range('B21:E26').NumberFormat = '0.000'
    $anti.Range('D21:D26').Interior.Color = Get-OleColor 255 242 204
    $anti.Range('F21:F26').Interior.Color = Get-OleColor 242 242 242
    $anti.Range('A21:A26').Font.Bold = $true

    $anti.Range('A28:H28').Merge()
    $anti.Range('A28').Value2 = '判定原则：仅统计被测信号的 10/30/50 kHz 分量；1 MHz及以上干扰不应出现在最终参数中。若干扰混叠到通带，必须依靠ADC前模拟滤波抑制。'
    $anti.Range('A28').Interior.Color = Get-OleColor 255 242 204
    $anti.Range('A28').WrapText = $true
    $anti.Rows.Item(28).RowHeight = 38

    $anti.Columns('A').ColumnWidth = 16
    $anti.Columns('B').ColumnWidth = 18
    $anti.Columns('C').ColumnWidth = 19
    $anti.Columns('D').ColumnWidth = 18
    $anti.Columns('E').ColumnWidth = 24
    $anti.Columns('F').ColumnWidth = 22
    $anti.Columns('G').ColumnWidth = 42
    $anti.Columns('H').ColumnWidth = 24
    Set-RangeFont $anti.Range('A1:H28')
    $anti.Range('A1').Font.Size = 16
    $anti.PageSetup.PrintArea = '$A$1:$H$28'
    $anti.PageSetup.Orientation = 2
    $anti.PageSetup.Zoom = $false
    $anti.PageSetup.FitToPagesWide = 1
    $anti.PageSetup.FitToPagesTall = 1
    $anti.Activate()
    $excel.ActiveWindow.DisplayGridlines = $false
    $excel.ActiveWindow.SplitRow = 4
    $excel.ActiveWindow.FreezePanes = $true

    $excel.CalculateFullRebuild()
    $normal.Calculate()
    $anti.Calculate()

    $normalVpp = [double]$normal.Range('B15').Value2
    $normalRms = [double]$normal.Range('B16').Value2
    if ([Math]::Abs($normalVpp - 50.0) -gt 0.01) {
        throw "常规测量模式 Upp 公式校验失败：$normalVpp"
    }
    if ([Math]::Abs($normalRms - 13.209844) -gt 0.01) {
        throw "常规测量模式 Urms 公式校验失败：$normalRms"
    }
    if ([Math]::Abs([double]$anti.Range('B22').Value2 - 50.0) -gt 0.01) {
        throw '抗干扰模式跨工作表公式校验失败'
    }

    $normal.Activate()
    $workbook.SaveAs($targetPath, 51)
    $workbook.ExportAsFixedFormat(0, $previewPath)

    Write-Output ('TARGET=' + $targetPath)
    Write-Output ('PREVIEW=' + $previewPath)
    Write-Output ('NORMAL_FREQ_KHZ={0:F3}' -f [double]$normal.Range('B14').Value2)
    Write-Output ('NORMAL_VPP_MV={0:F3}' -f $normalVpp)
    Write-Output ('NORMAL_RMS_MV={0:F3}' -f $normalRms)
    Write-Output ('A1_MV={0:F3};A3_MV={1:F3};A5_MV={2:F3}' -f [double]$normal.Range('B17').Value2,[double]$normal.Range('B18').Value2,[double]$normal.Range('B19').Value2)
}
finally {
    if ($workbook -ne $null) {
        try { $workbook.Close($false) } catch {}
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($workbook)
    }
    if ($excel -ne $null) {
        try { $excel.Quit() } catch {}
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel)
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}
