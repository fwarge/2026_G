from __future__ import annotations

import math
import shutil
from copy import copy
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter


DESKTOP = Path("D:/desktop")
SOURCE = DESKTOP / "\u5468\u671f\u4fe1\u53f7\u6d4b\u91cf\u53c2\u6570.xlsx"
OUTPUT_DIR = Path("outputs/periodic_signal_tests_20260801")
OUTPUT = OUTPUT_DIR / SOURCE.name


def waveform_vpp(components: list[tuple[int, float, float]]) -> float:
    def value(angle: float) -> float:
        return sum(
            amplitude_pp / 2.0 * math.sin(order * angle + math.radians(phase_deg))
            for order, amplitude_pp, phase_deg in components
            if amplitude_pp
        )

    samples = 36000
    step = 2.0 * math.pi / samples
    max_index = 0
    min_index = 0
    max_value = -float("inf")
    min_value = float("inf")
    for index in range(samples):
        current = value(index * step)
        if current > max_value:
            max_value = current
            max_index = index
        if current < min_value:
            min_value = current
            min_index = index

    def optimize(center: float, maximize: bool) -> float:
        left = center - step
        right = center + step
        ratio = (math.sqrt(5.0) - 1.0) / 2.0
        x1 = right - ratio * (right - left)
        x2 = left + ratio * (right - left)
        y1 = value(x1)
        y2 = value(x2)
        for _ in range(80):
            choose_left = y1 > y2 if maximize else y1 < y2
            if choose_left:
                right, x2, y2 = x2, x1, y1
                x1 = right - ratio * (right - left)
                y1 = value(x1)
            else:
                left, x1, y1 = x1, x2, y2
                x2 = left + ratio * (right - left)
                y2 = value(x2)
        return value((left + right) / 2.0)

    maximum = optimize(max_index * step, True)
    minimum = optimize(min_index * step, False)
    return maximum - minimum


def apply_common_sheet_style(ws, title: str, note1: str, note2: str, last_col: int) -> None:
    title_fill = PatternFill("solid", fgColor="0F3757")
    note_fill = PatternFill("solid", fgColor="DDEBF7")
    warning_fill = PatternFill("solid", fgColor="FFF2CC")
    header_fill = PatternFill("solid", fgColor="1F4E79")
    white_font = Font(name="Microsoft YaHei", size=10, bold=True, color="FFFFFF")
    body_font = Font(name="Microsoft YaHei", size=10, color="1F1F1F")
    thin = Side(style="thin", color="D9E2F3")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    last_letter = get_column_letter(last_col)
    ws.merge_cells(f"A1:{last_letter}1")
    ws.merge_cells(f"A2:{last_letter}2")
    ws.merge_cells(f"A3:{last_letter}3")
    ws["A1"] = title
    ws["A2"] = note1
    ws["A3"] = note2
    for cell in ws[1]:
        cell.fill = title_fill
    for cell in ws[2]:
        cell.fill = note_fill
    for cell in ws[3]:
        cell.fill = warning_fill
    ws["A1"].font = Font(name="Microsoft YaHei", size=16, bold=True, color="FFFFFF")
    ws["A1"].alignment = Alignment(horizontal="left", vertical="center")
    for coord in ("A2", "A3"):
        ws[coord].font = body_font
        ws[coord].alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    ws.row_dimensions[1].height = 30
    ws.row_dimensions[2].height = 34
    ws.row_dimensions[3].height = 34
    for cell in ws[5]:
        cell.fill = header_fill
        cell.font = white_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border
    ws.row_dimensions[5].height = 42
    ws.sheet_view.showGridLines = False
    ws.sheet_view.zoomScale = 80
    ws.freeze_panes = "F6"
    ws.auto_filter.ref = f"A5:{last_letter}{ws.max_row}"
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_title_rows = "1:5"
    ws.sheet_properties.outlinePr.summaryBelow = True


def style_body(ws, first_row: int, last_row: int, last_col: int, text_cols: set[int]) -> None:
    thin = Side(style="thin", color="D9E2F3")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    for row in ws.iter_rows(min_row=first_row, max_row=last_row, min_col=1, max_col=last_col):
        for cell in row:
            cell.font = Font(name="Microsoft YaHei", size=10, color="1F1F1F")
            cell.border = border
            cell.alignment = Alignment(
                horizontal="left" if cell.column in text_cols else "center",
                vertical="center",
                wrap_text=cell.column in text_cols,
            )
        ws.row_dimensions[row[0].row].height = 44


def add_conventional_sheet(wb) -> dict[str, int]:
    name = "推荐-常规测量"
    if name in wb.sheetnames:
        del wb[name]
    ws = wb.create_sheet(name)

    headers = [
        "编号", "类型", "信号类别", "优先级", "测试重点", "直流偏置(V)",
        "n1", "f1(kHz)", "U1(mVpp)", "φ1(°)",
        "n2", "f2(kHz)", "U2(mVpp)", "φ2(°)",
        "n3", "f3(kHz)", "U3(mVpp)", "φ3(°)",
        "理论Upp(mV)", "理论Urms(mV)", "A1峰值(mV)", "A2峰值(mV)", "A3峰值(mV)",
        "正式范围", "备注",
    ]
    ws.append([])
    ws.append([])
    ws.append([])
    ws.append([])
    ws.append(headers)

    cases = [
        ("N01", "正常", "u_a", "P0", "中低频、基波占优、1个谐波", 0, (1, 50.0, 120.0, 0.0), (3, 150.0, 40.0, 180.0), None, "是", "常用标定点"),
        ("N02", "正常", "u_a", "P1", "中频、偶次谐波、2个谐波", 0, (1, 40.0, 120.0, 0.0), (2, 80.0, 40.0, 0.0), (4, 160.0, 20.0, 180.0), "是", "检查偶次谐波和峰峰值相位影响"),
        ("N03", "正常", "u_a", "P0", "66.5kHz网格、三次谐波", 0, (1, 66.5, 160.0, 0.0), (3, 199.5, 40.0, 180.0), None, "是", "检查非整数kHz频点"),
        ("N04", "正常", "u_a", "P1", "100~200kHz、二次谐波正交", 0, (1, 100.0, 160.0, 0.0), (2, 200.0, 40.0, 90.0), None, "是", "检查二次谐波相位敏感性"),
        ("N05", "正常", "u_b", "P1", "中高频、二次和四次谐波", 0, (1, 100.0, 160.0, 0.0), (2, 200.0, 40.0, 90.0), (4, 400.0, 20.0, 180.0), "是", "覆盖到400kHz"),
        ("N06", "正常", "u_b", "P0", "三分量、非整数kHz", 0, (1, 20.5, 150.0, 0.0), (3, 61.5, 60.0, 180.0), (5, 102.5, 40.0, 0.0), "是", "三分量综合检查"),
        ("E01", "极端", "u_a", "P0", "最低基频、最小合成峰峰值", 0, (1, 10.0, 40.0, 0.0), (3, 30.0, 10.0, 180.0), None, "是", "每个分量峰值仍不小于5mV"),
        ("E02", "极端", "u_a", "P0", "u_a最高频分量、最大峰峰值", 0, (1, 66.5, 200.0, 0.0), (3, 199.5, 50.0, 180.0), None, "是", "最高分量接近200kHz"),
        ("E03", "极端", "u_b", "P0", "u_b最高频分量、最大峰峰值", 0, (1, 166.5, 200.0, 0.0), (3, 499.5, 50.0, 180.0), None, "是", "最靠近500kHz通带上缘"),
        ("E04", "极端", "u_b", "P0", "基波/谐波=9:1", 0, (1, 10.0, 90.0, 0.0), (3, 30.0, 10.0, 180.0), None, "是", "弱谐波检测"),
        ("E05", "极端", "u_b", "P0", "基波/谐波=1:9", 0, (1, 100.0, 10.0, 0.0), (3, 300.0, 90.0, 180.0), None, "是", "基波恰为最小允许分量"),
        ("E06", "极端", "u_b", "P0", "基波/谐波=1:1", 0, (1, 166.5, 50.0, 0.0), (3, 499.5, 50.0, 180.0), None, "是", "等幅谱线且靠近通带上缘"),
        ("E07", "极端", "u_b", "P0", "二次谐波逼近500kHz", 0, (1, 249.5, 200.0, 0.0), (2, 499.0, 50.0, 0.0), None, "是", "基频也接近最高可出现二次谐波的频率"),
        ("E08", "极端", "u_b", "P1", "二次谐波90°相位", 0, (1, 100.0, 200.0, 0.0), (2, 200.0, 50.0, 90.0), None, "是", "Upp不能直接等于各分量mVpp之和"),
        ("E09", "独立验证", "u_b", "P0", "任意比例与相位留出点", 0, (1, 66.5, 80.0, 0.0), (2, 133.0, 30.0, 45.0), (5, 332.5, 15.0, 210.0), "是", "不用于拟合，只验证校准泛化"),
        ("E10", "极端", "u_b", "P1", "高频弱谐波下限", 0, (1, 166.5, 100.0, 0.0), (3, 499.5, 10.0, 180.0), None, "是", "500kHz附近最小允许谐波"),
        ("S01", "超规格", "压力测试", "P2", "低于正式分量下限的噪声底", 0, (1, 10.0, 36.0, 0.0), (3, 30.0, 8.0, 180.0), (5, 50.0, 6.0, 0.0), "否", "沿用原C3组合；A3=4mV、A5=3mV，仅做裕量检查"),
    ]

    row_by_id: dict[str, int] = {}
    for case in cases:
        ident, kind, signal, priority, focus, dc, c1, c2, c3, official, note = case
        components = [item for item in (c1, c2, c3) if item is not None]
        vpp = waveform_vpp([(item[0], item[2], item[3]) for item in components])
        values = [ident, kind, signal, priority, focus, dc]
        for item in (c1, c2, c3):
            if item is None:
                values.extend([None, None, None, None])
            else:
                values.extend(item)
        values.extend([round(vpp, 6), None, None, None, None, official, note])
        ws.append(values)
        row = ws.max_row
        row_by_id[ident] = row
        ws[f"T{row}"] = f"=SQRT((I{row}^2+M{row}^2+Q{row}^2)/8)"
        ws[f"U{row}"] = f"=I{row}/2"
        ws[f"V{row}"] = f'=IF(M{row}="","",M{row}/2)'
        ws[f"W{row}"] = f'=IF(Q{row}="","",Q{row}/2)'

    apply_common_sheet_style(
        ws,
        "周期信号推荐测量参数 - 常规测量模式",
        "页面输入统一使用 mVpp；直流偏置均为 0 V；频谱显示幅值为峰值，所以 A=页面输入/2。建议先测 P0，再测 P1，P2 仅用于压力测试。",
        "正式范围依据：频率为 500 Hz 整数倍；各频率分量峰值≥5 mV（页面输入≥10 mVpp）；u_a 合成Upp=50~250 mV，u_b 合成Upp=100~250 mV。常规模式默认电压倍率为0.5。",
        len(headers),
    )
    style_body(ws, 6, ws.max_row, len(headers), {2, 3, 5, 24, 25})
    ws.auto_filter.ref = f"A5:Y{ws.max_row}"
    ws.column_dimensions["A"].width = 9
    ws.column_dimensions["B"].width = 11
    ws.column_dimensions["C"].width = 11
    ws.column_dimensions["D"].width = 9
    ws.column_dimensions["E"].width = 31
    ws.column_dimensions["F"].width = 13
    for col in range(7, 19):
        ws.column_dimensions[get_column_letter(col)].width = 11
    for col in range(19, 24):
        ws.column_dimensions[get_column_letter(col)].width = 15
    ws.column_dimensions["X"].width = 11
    ws.column_dimensions["Y"].width = 35
    for row in range(6, ws.max_row + 1):
        for col in range(6, 24):
            ws.cell(row, col).number_format = "0.000"
        kind = ws[f"B{row}"].value
        if kind == "正常":
            ws[f"B{row}"].fill = PatternFill("solid", fgColor="E2F0D9")
        elif kind in ("极端", "独立验证"):
            ws[f"B{row}"].fill = PatternFill("solid", fgColor="FCE4D6")
        else:
            ws[f"B{row}"].fill = PatternFill("solid", fgColor="F4CCCC")
        if ws[f"D{row}"].value == "P0":
            ws[f"D{row}"].fill = PatternFill("solid", fgColor="F4CCCC")
            ws[f"D{row}"].font = Font(name="Microsoft YaHei", size=10, bold=True, color="9C0006")
        elif ws[f"D{row}"].value == "P1":
            ws[f"D{row}"].fill = PatternFill("solid", fgColor="FFF2CC")
        else:
            ws[f"D{row}"].fill = PatternFill("solid", fgColor="E7E6E6")
        for col in range(19, 24):
            ws.cell(row, col).fill = PatternFill("solid", fgColor="E2F0D9")

    ws.conditional_formatting.add(
        f"X6:X{ws.max_row}",
        FormulaRule(formula=["$X6=\"否\""], fill=PatternFill("solid", fgColor="F4CCCC")),
    )
    return row_by_id


def add_interference_sheet(wb, row_by_id: dict[str, int]) -> None:
    name = "推荐-抗干扰测量"
    if name in wb.sheetnames:
        del wb[name]
    ws = wb.create_sheet(name)

    headers = [
        "编号", "类型", "优先级", "被测信号", "基频(kHz)", "被测Upp(mV)", "被测Urms(mV)",
        "uJ频率(MHz)", "uJ幅值(mVpp)", "uJ相位(°)", "总输入Vpp上界(mVpp)",
        "期望Upp(mV)", "期望Urms(mV)", "期望各分量峰值(mV)", "主要检查点", "实测备注",
    ]
    ws.append([])
    ws.append([])
    ws.append([])
    ws.append([])
    ws.append(headers)

    cases = [
        ("J01", "正常", "P0", "E04", 1.00000, 200, 0, "最低正式被测幅度 + 1MHz干扰"),
        ("J02", "极端", "P0", "E03", 1.00000, 200, 0, "被测信号250mVpp，总输入瞬时上界450mVpp"),
        ("J03", "极端", "P0", "N06", 1.00000, 200, 180, "三分量被测信号，检查削顶与互调"),
        ("J04", "极端", "P0", "E04", 1.00025, 200, 0, "干扰偏离500Hz网格，检查FFT泄漏"),
        ("J05", "正常", "P1", "E04", 2.00000, 200, 90, "2MHz干扰与当前2MSPS采样时钟关系"),
        ("J06", "正常", "P1", "E04", 5.00000, 200, 0, "5MHz高频寄生耦合与模拟滤波"),
        ("J07", "正常", "P1", "E04", 10.00000, 200, 180, "10MHz高频寄生耦合与模拟滤波"),
        ("J08", "混叠极端", "P0", "E04", 1.50050, 200, 0, "Fs-499.5kHz，混叠落在通带上缘"),
        ("J09", "混叠极端", "P0", "E04", 1.90000, 200, 90, "Fs-100kHz，混叠落在通带内"),
        ("J10", "混叠极端", "P0", "E04", 2.10000, 200, 180, "Fs+100kHz，混叠落在通带内"),
        ("J11", "混叠极端", "P0", "E04", 2.49950, 200, 0, "Fs+499.5kHz，混叠落在通带上缘"),
        ("J12", "超规格", "P2", "S01", 1.00000, 200, 0, "干扰幅度为50mVpp被测信号的4倍，仅做裕量检查"),
    ]

    for ident, kind, priority, source_id, fj, uj, phase, focus in cases:
        source_row = row_by_id[source_id]
        ws.append([ident, kind, priority, source_id, None, None, None, fj, uj, phase, None, None, None, None, focus, None])
        row = ws.max_row
        ws[f"E{row}"] = f"='推荐-常规测量'!H{source_row}"
        ws[f"F{row}"] = f"='推荐-常规测量'!S{source_row}"
        ws[f"G{row}"] = f"='推荐-常规测量'!T{source_row}"
        ws[f"K{row}"] = f"=F{row}+I{row}"
        ws[f"L{row}"] = f"=F{row}"
        ws[f"M{row}"] = f"=G{row}"
        ws[f"N{row}"] = (
            f'="A1="&TEXT(\'推荐-常规测量\'!U{source_row},"0.000")&'
            f'"; A2="&IF(\'推荐-常规测量\'!V{source_row}="","-",TEXT(\'推荐-常规测量\'!V{source_row},"0.000"))&'
            f'"; A3="&IF(\'推荐-常规测量\'!W{source_row}="","-",TEXT(\'推荐-常规测量\'!W{source_row},"0.000"))'
        )

    apply_common_sheet_style(
        ws,
        "周期信号推荐测量参数 - 抗干扰测量模式",
        "被测信号直接引用“推荐-常规测量”中的参数；加入 uJ 后，最终结果仍应恢复被测信号本身，uJ 不计入 Upp、Urms 或谐波幅值。",
        "当前代码采样率 Fs=2.000 MHz；J08~J11专门覆盖 Fs±100 kHz、Fs±499.5 kHz 混叠点。抗干扰模式默认电压倍率为1.0。",
        len(headers),
    )
    style_body(ws, 6, ws.max_row, len(headers), {2, 4, 14, 15, 16})
    ws.auto_filter.ref = f"A5:P{ws.max_row}"
    widths = [9, 12, 9, 12, 13, 15, 15, 15, 15, 13, 21, 15, 16, 30, 42, 25]
    for index, width in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(index)].width = width
    for row in range(6, ws.max_row + 1):
        for col in range(5, 14):
            ws.cell(row, col).number_format = "0.000"
        kind = ws[f"B{row}"].value
        if kind == "正常":
            ws[f"B{row}"].fill = PatternFill("solid", fgColor="E2F0D9")
        elif kind == "超规格":
            ws[f"B{row}"].fill = PatternFill("solid", fgColor="F4CCCC")
        else:
            ws[f"B{row}"].fill = PatternFill("solid", fgColor="FCE4D6")
        if ws[f"C{row}"].value == "P0":
            ws[f"C{row}"].fill = PatternFill("solid", fgColor="F4CCCC")
            ws[f"C{row}"].font = Font(name="Microsoft YaHei", size=10, bold=True, color="9C0006")
        elif ws[f"C{row}"].value == "P1":
            ws[f"C{row}"].fill = PatternFill("solid", fgColor="FFF2CC")
        else:
            ws[f"C{row}"].fill = PatternFill("solid", fgColor="E7E6E6")
        for col in range(11, 15):
            ws.cell(row, col).fill = PatternFill("solid", fgColor="E2F0D9")


def verify_workbook(path: Path) -> None:
    wb = load_workbook(path, data_only=False)
    required = {"常规测量模式", "抗干扰测量模式", "推荐-常规测量", "推荐-抗干扰测量"}
    missing = required.difference(wb.sheetnames)
    if missing:
        raise RuntimeError(f"缺少工作表: {sorted(missing)}")
    formula_errors = []
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                if isinstance(cell.value, str) and any(
                    token in cell.value for token in ("#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A")
                ):
                    formula_errors.append(f"{ws.title}!{cell.coordinate}:{cell.value}")
    if formula_errors:
        raise RuntimeError("发现公式错误: " + "; ".join(formula_errors[:10]))
    conventional = wb["推荐-常规测量"]
    for row in range(6, conventional.max_row + 1):
        frequencies = [conventional.cell(row, col).value for col in (8, 12, 16)]
        for frequency in frequencies:
            if isinstance(frequency, (int, float)) and abs(frequency * 2 - round(frequency * 2)) > 1e-9:
                raise RuntimeError(f"频率不在500Hz网格: {conventional.cell(row, 1).value} {frequency}")
    if conventional.max_row != 22:
        raise RuntimeError(f"常规推荐测试行数异常: {conventional.max_row}")
    interference = wb["推荐-抗干扰测量"]
    if interference.max_row != 17:
        raise RuntimeError(f"抗干扰推荐测试行数异常: {interference.max_row}")


def main() -> None:
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    shutil.copy2(SOURCE, OUTPUT)
    wb = load_workbook(OUTPUT)
    row_by_id = add_conventional_sheet(wb)
    add_interference_sheet(wb, row_by_id)
    wb.calculation.fullCalcOnLoad = True
    wb.calculation.forceFullCalc = True
    wb.calculation.calcMode = "auto"
    wb.save(OUTPUT)
    verify_workbook(OUTPUT)
    shutil.copy2(OUTPUT, SOURCE)
    print(f"OUTPUT={OUTPUT.resolve()}")
    print(f"DESKTOP={SOURCE.resolve()}")


if __name__ == "__main__":
    main()
