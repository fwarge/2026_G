$ErrorActionPreference = 'Stop'

$targetPath = 'D:\desktop\周期信号测量参数.xlsx'
if (Test-Path -LiteralPath $targetPath) {
    throw "目标文件已存在，拒绝覆盖：$targetPath"
}

Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem

$utf8 = New-Object System.Text.UTF8Encoding($false)
$invariant = [System.Globalization.CultureInfo]::InvariantCulture

function Escape-Xml([string]$value) {
    if ($null -eq $value) { return '' }
    return [System.Security.SecurityElement]::Escape($value)
}

function Cell-Text([string]$ref, [string]$value, [int]$style = 0) {
    return '<c r="' + $ref + '" s="' + $style + '" t="inlineStr"><is><t xml:space="preserve">' + (Escape-Xml $value) + '</t></is></c>'
}

function Cell-Number([string]$ref, [double]$value, [int]$style = 0) {
    return '<c r="' + $ref + '" s="' + $style + '"><v>' + $value.ToString('R', $invariant) + '</v></c>'
}

function Cell-Blank([string]$ref, [int]$style = 0) {
    return '<c r="' + $ref + '" s="' + $style + '"/>'
}

function Cell-FormulaNumber([string]$ref, [string]$formula, [double]$cached, [int]$style = 0) {
    return '<c r="' + $ref + '" s="' + $style + '"><f>' + (Escape-Xml $formula) + '</f><v>' + $cached.ToString('R', $invariant) + '</v></c>'
}

function Cell-FormulaText([string]$ref, [string]$formula, [string]$cached, [int]$style = 0) {
    return '<c r="' + $ref + '" s="' + $style + '" t="str"><f>' + (Escape-Xml $formula) + '</f><v>' + (Escape-Xml $cached) + '</v></c>'
}

function Make-Row([int]$row, [string[]]$cells, [double]$height = 0) {
    $heightXml = if ($height -gt 0) { ' ht="' + $height.ToString($invariant) + '" customHeight="1"' } else { '' }
    return '<row r="' + $row + '"' + $heightXml + '>' + ($cells -join '') + '</row>'
}

function Write-ZipEntry($zip, [string]$path, [string]$content) {
    $entry = $zip.CreateEntry($path, [System.IO.Compression.CompressionLevel]::Optimal)
    $stream = $entry.Open()
    $writer = New-Object System.IO.StreamWriter($stream, $utf8)
    try { $writer.Write($content) }
    finally { $writer.Dispose(); $stream.Dispose() }
}

$contentTypes = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  <Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>
  <Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>
</Types>
'@

$rootRels = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>
</Relationships>
'@

$coreProps = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
  <dc:title>周期信号测量参数</dc:title>
  <dc:subject>常规测量模式与抗干扰测量模式参数</dc:subject>
  <dc:creator>Codex</dc:creator>
  <cp:lastModifiedBy>Codex</cp:lastModifiedBy>
  <dcterms:created xsi:type="dcterms:W3CDTF">2026-08-01T00:00:00Z</dcterms:created>
  <dcterms:modified xsi:type="dcterms:W3CDTF">2026-08-01T00:00:00Z</dcterms:modified>
</cp:coreProperties>
'@

$appProps = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">
  <Application>Microsoft Excel</Application>
  <DocSecurity>0</DocSecurity>
  <ScaleCrop>false</ScaleCrop>
  <HeadingPairs><vt:vector size="2" baseType="variant"><vt:variant><vt:lpstr>工作表</vt:lpstr></vt:variant><vt:variant><vt:i4>2</vt:i4></vt:variant></vt:vector></HeadingPairs>
  <TitlesOfParts><vt:vector size="2" baseType="lpstr"><vt:lpstr>常规测量模式</vt:lpstr><vt:lpstr>抗干扰测量模式</vt:lpstr></vt:vector></TitlesOfParts>
  <Company></Company>
  <LinksUpToDate>false</LinksUpToDate>
  <SharedDoc>false</SharedDoc>
  <HyperlinksChanged>false</HyperlinksChanged>
  <AppVersion>16.0300</AppVersion>
</Properties>
'@

$workbookXml = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <fileVersion appName="xl" lastEdited="7" lowestEdited="7" rupBuild="9303"/>
  <workbookPr defaultThemeVersion="164011"/>
  <bookViews><workbookView xWindow="0" yWindow="0" windowWidth="24000" windowHeight="14000" activeTab="0"/></bookViews>
  <sheets>
    <sheet name="常规测量模式" sheetId="1" r:id="rId1"/>
    <sheet name="抗干扰测量模式" sheetId="2" r:id="rId2"/>
  </sheets>
  <definedNames>
    <definedName name="_xlnm.Print_Area" localSheetId="0">'常规测量模式'!$A$1:$G$21</definedName>
    <definedName name="_xlnm.Print_Area" localSheetId="1">'抗干扰测量模式'!$A$1:$H$28</definedName>
  </definedNames>
  <calcPr calcId="191029" calcMode="auto" fullCalcOnLoad="1" forceFullCalc="1"/>
</workbook>
'@

$workbookRels = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>
'@

$stylesXml = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <numFmts count="1"><numFmt numFmtId="164" formatCode="0.000"/></numFmts>
  <fonts count="4">
    <font><sz val="10"/><name val="Microsoft YaHei"/><family val="2"/></font>
    <font><b/><sz val="16"/><color rgb="FFFFFFFF"/><name val="Microsoft YaHei"/><family val="2"/></font>
    <font><b/><sz val="10"/><color rgb="FFFFFFFF"/><name val="Microsoft YaHei"/><family val="2"/></font>
    <font><b/><sz val="10"/><color rgb="FF274E13"/><name val="Microsoft YaHei"/><family val="2"/></font>
  </fonts>
  <fills count="9">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FF0F3757"/><bgColor indexed="64"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFDDEBF7"/><bgColor indexed="64"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FF1F4E79"/><bgColor indexed="64"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFD9EAD3"/><bgColor indexed="64"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFFFF2CC"/><bgColor indexed="64"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFF2F2F2"/><bgColor indexed="64"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFFCE4D6"/><bgColor indexed="64"/></patternFill></fill>
  </fills>
  <borders count="2">
    <border><left/><right/><top/><bottom/><diagonal/></border>
    <border><left style="thin"><color rgb="FFDCE2E8"/></left><right style="thin"><color rgb="FFDCE2E8"/></right><top style="thin"><color rgb="FFDCE2E8"/></top><bottom style="thin"><color rgb="FFDCE2E8"/></bottom><diagonal/></border>
  </borders>
  <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
  <cellXfs count="11">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
    <xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment horizontal="left" vertical="center"/></xf>
    <xf numFmtId="0" fontId="0" fillId="3" borderId="0" xfId="0" applyFill="1" applyAlignment="1"><alignment vertical="center" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="2" fillId="4" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1" applyAlignment="1"><alignment vertical="center"/></xf>
    <xf numFmtId="164" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="0" fontId="3" fillId="5" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment vertical="center"/></xf>
    <xf numFmtId="164" fontId="0" fillId="6" borderId="1" xfId="0" applyNumberFormat="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="0" fontId="0" fillId="6" borderId="0" xfId="0" applyFill="1" applyAlignment="1"><alignment vertical="center" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="0" fillId="7" borderId="1" xfId="0" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="0" fontId="3" fillId="8" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment vertical="center"/></xf>
  </cellXfs>
  <cellStyles count="1"><cellStyle name="常规" xfId="0" builtinId="0"/></cellStyles>
  <dxfs count="0"/>
  <tableStyles count="0" defaultTableStyle="TableStyleMedium2" defaultPivotStyle="PivotStyleLight16"/>
</styleSheet>
'@

$normalRows = New-Object System.Collections.Generic.List[string]
$normalRows.Add((Make-Row 1 @((Cell-Text 'A1' '周期信号测量参数 - 常规测量模式' 1)) 30))
$normalRows.Add((Make-Row 2 @((Cell-Text 'A2' '依据页面当前设置：直流偏置 0 V；仅保留 n=1、n=3、n=5。页面输入单位为 mVpp，峰值幅度由公式自动除以 2。' 2)) 36))
$normalRows.Add((Make-Row 4 @(
    (Cell-Text 'A4' '谐波次数 n' 3),(Cell-Text 'B4' '频率 (kHz)' 3),(Cell-Text 'C4' '页面输入 (mVpp)' 3),
    (Cell-Text 'D4' '峰值幅度 (mV)' 3),(Cell-Text 'E4' '相位 (°)' 3),(Cell-Text 'F4' '是否保留' 3),(Cell-Text 'G4' '说明' 3)
) 27))

$normalSettings = @(
    @{ Row=5; N=1; F=10; Vpp=36; Peak=18; Phase=0; Keep='是'; Note='基波' },
    @{ Row=6; N=2; F=20; Vpp=50; Peak=0; Phase=0; Keep='否'; Note='页面未保留' },
    @{ Row=7; N=3; F=30; Vpp=8; Peak=4; Phase=180; Keep='是'; Note='3次谐波' },
    @{ Row=8; N=4; F=40; Vpp=45; Peak=0; Phase=0; Keep='否'; Note='页面未保留' },
    @{ Row=9; N=5; F=50; Vpp=6; Peak=3; Phase=0; Keep='是'; Note='5次谐波' },
    @{ Row=10; N=16; F=160; Vpp=110; Peak=0; Phase=15; Keep='否'; Note='页面未保留' }
)
foreach ($item in $normalSettings) {
    $r = $item.Row
    $normalRows.Add((Make-Row $r @(
        (Cell-Number "A$r" $item.N 5),(Cell-Number "B$r" $item.F 5),(Cell-Number "C$r" $item.Vpp 5),
        (Cell-FormulaNumber "D$r" ('IF(F' + $r + '="是",C' + $r + '/2,0)') $item.Peak 5),(Cell-Number "E$r" $item.Phase 5),
        (Cell-Text "F$r" $item.Keep 4),(Cell-Text "G$r" $item.Note 4)
    ) 22))
}

$normalRows.Add((Make-Row 12 @((Cell-Text 'A12' '标称测量值与实测记录' 6)) 24))
$normalRows.Add((Make-Row 13 @(
    (Cell-Text 'A13' '测量项目' 3),(Cell-Text 'B13' '标称值' 3),(Cell-Text 'C13' '允许误差' 3),
    (Cell-Text 'D13' '实测值' 3),(Cell-Text 'E13' '误差' 3),(Cell-Text 'F13' '结论' 3),(Cell-Text 'G13' '备注' 3)
) 27))

$normalMetrics = @(
    @{ Row=14; Name='基频 (kHz)'; Formula='B5'; Std=10; Tol=1; Note='题目频率误差要求' },
    @{ Row=15; Name='合成峰峰值 Upp (mV)'; Formula='2*SUM(D5,D7,D9)'; Std=50; Tol=5; Note='按当前奇次谐波相位组合计算' },
    @{ Row=16; Name='真有效值 Urms (mV)'; Formula='SQRT(SUMSQ(D5:D10)/2)'; Std=13.209844; Tol=5; Note='各正弦分量均方根合成' },
    @{ Row=17; Name='基波峰值 A1 (mV)'; Formula='D5'; Std=18; Tol=5; Note='频谱显示幅值为峰值' },
    @{ Row=18; Name='3次谐波峰值 A3 (mV)'; Formula='D7'; Std=4; Tol=5; Note='频谱显示幅值为峰值' },
    @{ Row=19; Name='5次谐波峰值 A5 (mV)'; Formula='D9'; Std=3; Tol=5; Note='频谱显示幅值为峰值' }
)
foreach ($item in $normalMetrics) {
    $r = $item.Row
    $normalRows.Add((Make-Row $r @(
        (Cell-Text "A$r" $item.Name 4),(Cell-FormulaNumber "B$r" $item.Formula $item.Std 5),(Cell-Number "C$r" $item.Tol 5),
        (Cell-Blank "D$r" 7),(Cell-FormulaText "E$r" ('IF(D' + $r + '="","",D' + $r + '-B' + $r + ')') '' 5),
        (Cell-FormulaText "F$r" ('IF(D' + $r + '="","待填写",IF(ABS(E' + $r + ')<=C' + $r + ',"通过","超差"))') '待填写' 9),
        (Cell-Text "G$r" $item.Note 4)
    ) 23))
}
$normalRows.Add((Make-Row 21 @((Cell-Text 'A21' '结论：有效信号为 10 kHz 基波 + 30 kHz 三次谐波 + 50 kHz 五次谐波；理论 Upp=50 mV，Urms≈13.210 mV。' 8)) 34))

$sheet1 = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
'<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
'<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr><dimension ref="A1:G21"/>' +
'<sheetViews><sheetView showGridLines="0" workbookViewId="0"><pane ySplit="4" topLeftCell="A5" activePane="bottomLeft" state="frozen"/><selection pane="bottomLeft" activeCell="A5" sqref="A5"/></sheetView></sheetViews>' +
'<sheetFormatPr defaultRowHeight="18"/><cols>' +
'<col min="1" max="1" width="24" customWidth="1"/><col min="2" max="2" width="14" customWidth="1"/>' +
'<col min="3" max="4" width="18" customWidth="1"/><col min="5" max="6" width="13" customWidth="1"/><col min="7" max="7" width="34" customWidth="1"/>' +
'</cols><sheetData>' + ($normalRows -join '') + '</sheetData>' +
'<autoFilter ref="A4:G10"/><mergeCells count="4"><mergeCell ref="A1:G1"/><mergeCell ref="A2:G2"/><mergeCell ref="A12:G12"/><mergeCell ref="A21:G21"/></mergeCells>' +
'<pageMargins left="0.25" right="0.25" top="0.35" bottom="0.35" header="0.15" footer="0.15"/><pageSetup orientation="landscape" fitToWidth="1" fitToHeight="1" paperSize="9"/>' +
'</worksheet>'

$antiRows = New-Object System.Collections.Generic.List[string]
$antiRows.Add((Make-Row 1 @((Cell-Text 'A1' '周期信号测量参数 - 抗干扰测量模式' 1)) 30))
$antiRows.Add((Make-Row 2 @((Cell-Text 'A2' '被测信号沿用常规测量页的有效分量；叠加单频干扰 uJ 后，最终显示结果仍应恢复被测信号本身，不应把 uJ 计入 Upp、Urms 或谐波幅值。' 2)) 36))
$antiRows.Add((Make-Row 4 @(
    (Cell-Text 'A4' '谐波次数 n' 3),(Cell-Text 'B4' '频率 (kHz)' 3),(Cell-Text 'C4' '页面输入 (mVpp)' 3),
    (Cell-Text 'D4' '峰值幅度 (mV)' 3),(Cell-Text 'E4' '相位 (°)' 3),(Cell-Text 'F4' '来源' 3)
) 27))

$baseRefs = @(
    @{ Row=5; Src=5; N=1; F=10; Vpp=36; Peak=18; Phase=0 },
    @{ Row=6; Src=7; N=3; F=30; Vpp=8; Peak=4; Phase=180 },
    @{ Row=7; Src=9; N=5; F=50; Vpp=6; Peak=3; Phase=0 }
)
foreach ($item in $baseRefs) {
    $r=$item.Row; $s=$item.Src
    $antiRows.Add((Make-Row $r @(
        (Cell-FormulaNumber "A$r" "'常规测量模式'!A$s" $item.N 5),(Cell-FormulaNumber "B$r" "'常规测量模式'!B$s" $item.F 5),
        (Cell-FormulaNumber "C$r" "'常规测量模式'!C$s" $item.Vpp 5),(Cell-FormulaNumber "D$r" "'常规测量模式'!D$s" $item.Peak 5),
        (Cell-FormulaNumber "E$r" "'常规测量模式'!E$s" $item.Phase 5),(Cell-Text "F$r" '常规测量模式有效分量' 4)
    ) 22))
}

$antiRows.Add((Make-Row 9 @((Cell-Text 'A9' '抗干扰输入组合' 10)) 24))
$antiRows.Add((Make-Row 10 @(
    (Cell-Text 'A10' '编号' 3),(Cell-Text 'B10' '被测信号' 3),(Cell-Text 'C10' 'uJ 频率' 3),(Cell-Text 'D10' 'uJ 幅值 (mVpp)' 3),
    (Cell-Text 'E10' '总输入 Vpp 上界 (mVpp)' 3),(Cell-Text 'F10' '预期输出' 3),(Cell-Text 'G10' '主要检查点' 3),(Cell-Text 'H10' '实测备注' 3)
) 30))

$antiTests = @(
    @{ Row=11; Id='J1'; Freq='1.000 MHz'; Note='最差信干比：干扰幅度为被测信号4倍' },
    @{ Row=12; Id='J4'; Freq='1.00025 MHz'; Note='干扰偏离500 Hz频点，检查FFT泄漏' },
    @{ Row=13; Id='J5-2M'; Freq='2.000 MHz'; Note='检查高频寄生耦合与滤波器响应' },
    @{ Row=14; Id='J5-5M'; Freq='5.000 MHz'; Note='检查高频寄生耦合与滤波器响应' },
    @{ Row=15; Id='J5-10M'; Freq='10.000 MHz'; Note='检查高频寄生耦合与滤波器响应' },
    @{ Row=16; Id='J6-100k'; Freq='kFs±100 kHz'; Note='专门攻击ADC混叠至基频附近' },
    @{ Row=17; Id='J6-499.5k'; Freq='kFs±499.5 kHz'; Note='专门攻击ADC混叠至通带上缘' }
)
foreach ($item in $antiTests) {
    $r=$item.Row
    $antiRows.Add((Make-Row $r @(
        (Cell-Text "A$r" $item.Id 4),(Cell-Text "B$r" '本页C3信号' 4),(Cell-Text "C$r" $item.Freq 4),(Cell-Number "D$r" 200 5),
        (Cell-FormulaNumber "E$r" "'常规测量模式'!B15+D$r" 250 5),(Cell-Text "F$r" '恢复C3标称参数' 4),
        (Cell-Text "G$r" $item.Note 4),(Cell-Blank "H$r" 7)
    ) 31))
}

$antiRows.Add((Make-Row 19 @((Cell-Text 'A19' '抗干扰模式标称值与实测记录' 6)) 24))
$antiRows.Add((Make-Row 20 @(
    (Cell-Text 'A20' '测量项目' 3),(Cell-Text 'B20' '标称值' 3),(Cell-Text 'C20' '允许误差' 3),
    (Cell-Text 'D20' '实测值' 3),(Cell-Text 'E20' '误差' 3),(Cell-Text 'F20' '结论' 3),(Cell-Text 'G20' '备注' 3)
) 27))

$expected = @(
    @{ Row=21; Src=14; Name='基频 (kHz)'; Std=10; Tol=1 },
    @{ Row=22; Src=15; Name='合成峰峰值 Upp (mV)'; Std=50; Tol=5 },
    @{ Row=23; Src=16; Name='真有效值 Urms (mV)'; Std=13.209844; Tol=5 },
    @{ Row=24; Src=17; Name='基波峰值 A1 (mV)'; Std=18; Tol=5 },
    @{ Row=25; Src=18; Name='3次谐波峰值 A3 (mV)'; Std=4; Tol=5 },
    @{ Row=26; Src=19; Name='5次谐波峰值 A5 (mV)'; Std=3; Tol=5 }
)
foreach ($item in $expected) {
    $r=$item.Row;$s=$item.Src
    $antiRows.Add((Make-Row $r @(
        (Cell-FormulaText "A$r" "'常规测量模式'!A$s" $item.Name 4),(Cell-FormulaNumber "B$r" "'常规测量模式'!B$s" $item.Std 5),
        (Cell-FormulaNumber "C$r" "'常规测量模式'!C$s" $item.Tol 5),(Cell-Blank "D$r" 7),
        (Cell-FormulaText "E$r" ('IF(D' + $r + '="","",D' + $r + '-B' + $r + ')') '' 5),
        (Cell-FormulaText "F$r" ('IF(D' + $r + '="","待填写",IF(ABS(E' + $r + ')<=C' + $r + ',"通过","超差"))') '待填写' 9),
        (Cell-Text "G$r" '应与无干扰C3结果一致' 4)
    ) 23))
}
$antiRows.Add((Make-Row 28 @((Cell-Text 'A28' '判定原则：仅统计被测信号的 10/30/50 kHz 分量；1 MHz及以上干扰不应出现在最终参数中。若干扰混叠到通带，必须依靠ADC前模拟滤波抑制。' 8)) 38))

$sheet2 = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
'<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
'<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr><dimension ref="A1:H28"/>' +
'<sheetViews><sheetView showGridLines="0" workbookViewId="0"><pane ySplit="4" topLeftCell="A5" activePane="bottomLeft" state="frozen"/><selection pane="bottomLeft" activeCell="A5" sqref="A5"/></sheetView></sheetViews>' +
'<sheetFormatPr defaultRowHeight="18"/><cols>' +
'<col min="1" max="1" width="17" customWidth="1"/><col min="2" max="2" width="19" customWidth="1"/><col min="3" max="3" width="20" customWidth="1"/>' +
'<col min="4" max="4" width="19" customWidth="1"/><col min="5" max="5" width="25" customWidth="1"/><col min="6" max="6" width="22" customWidth="1"/>' +
'<col min="7" max="7" width="43" customWidth="1"/><col min="8" max="8" width="25" customWidth="1"/>' +
'</cols><sheetData>' + ($antiRows -join '') + '</sheetData>' +
'<autoFilter ref="A10:H17"/><mergeCells count="5"><mergeCell ref="A1:H1"/><mergeCell ref="A2:H2"/><mergeCell ref="A9:H9"/><mergeCell ref="A19:G19"/><mergeCell ref="A28:H28"/></mergeCells>' +
'<pageMargins left="0.2" right="0.2" top="0.3" bottom="0.3" header="0.15" footer="0.15"/><pageSetup orientation="landscape" fitToWidth="1" fitToHeight="1" paperSize="9"/>' +
'</worksheet>'

$stream = [System.IO.File]::Open($targetPath, [System.IO.FileMode]::CreateNew, [System.IO.FileAccess]::ReadWrite, [System.IO.FileShare]::None)
$zip = New-Object System.IO.Compression.ZipArchive($stream, [System.IO.Compression.ZipArchiveMode]::Create, $false, $utf8)
try {
    Write-ZipEntry $zip '[Content_Types].xml' $contentTypes
    Write-ZipEntry $zip '_rels/.rels' $rootRels
    Write-ZipEntry $zip 'docProps/core.xml' $coreProps
    Write-ZipEntry $zip 'docProps/app.xml' $appProps
    Write-ZipEntry $zip 'xl/workbook.xml' $workbookXml
    Write-ZipEntry $zip 'xl/_rels/workbook.xml.rels' $workbookRels
    Write-ZipEntry $zip 'xl/styles.xml' $stylesXml
    Write-ZipEntry $zip 'xl/worksheets/sheet1.xml' $sheet1
    Write-ZipEntry $zip 'xl/worksheets/sheet2.xml' $sheet2
}
finally {
    $zip.Dispose()
    $stream.Dispose()
}

Write-Output ('TARGET=' + $targetPath)
Write-Output 'SHEETS=2'
Write-Output 'NORMAL_FREQ_KHZ=10.000'
Write-Output 'NORMAL_VPP_MV=50.000'
Write-Output 'NORMAL_RMS_MV=13.210'
Write-Output 'A1_MV=18.000;A3_MV=4.000;A5_MV=3.000'
