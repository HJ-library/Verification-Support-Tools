"""진단 레벨별 메모리 사양과 단계 설정의 단일 입력 위치."""
from vst.excel import whole
from .tc import CALC, LEVELS, READY, TC

STEPS = ("Diagnostic Flag", "Total Count", "Individual Count", "Additional Read", "Additional Read")
SECTOR_SIZE = 4096
EXAMPLE = (1024, 3, 10, 20)


def selected(column, step=None):
    """빈 셀을 숫자 0으로 변환하지 않고 선택 레벨의 설정을 읽는다."""
    if step is None:
        begin, end, index = 11, 14, "$I$7"
    else:
        begin, end, index = 18, 37, f"($I$7-1)*5+{step}"
    ref = f"INDEX(Configuration!{column}{begin}:{column}{end},{index})"
    return f'=IFERROR(IF(ISBLANK({ref}),"",{ref}),"")'


def link_calculator(ui, sh, device, start):
    match = 'MATCH(Configuration!F7,Configuration!B11:B14,0)'
    sh.write_formula("I7", f'=IFERROR({match},0)', ui.calc, 1)
    sh.set_column("I:I", 10, None, {"hidden": True})
    for column, value in zip("BC", (device, start)):
        ref = f"Configuration!{column}7"
        sh.write_formula(f"{column}7", f'=IF(ISBLANK({ref}),"",{ref})', ui.calc, value)
    for dest, source, value in zip("DEFG", "CDEF", EXAMPLE):
        sh.write_formula(f"{dest}7", selected(source), ui.calc, value)
    sh.write_formula("C3", '=Configuration!F7&"    모델 설정은 Configuration에서 변경하세요."', ui.note,
                     "Alarm    모델 설정은 Configuration에서 변경하세요.")


def add_configuration(ui, device, start, sample, first):
    sh = ui.sheet("Configuration", [19, 21, 25, 21, 22, 25],
                  "TC Generator의 B7에서 진단 레벨을 선택하세요. Alarm에는 가상 예시가 들어 있습니다.")
    sh.freeze_panes(7, 0)
    sh.fit_to_pages(1, 1)
    ui.section(sh, 5, "01   공통 통신 설정과 현재 레벨",
               ["DeviceKey", "Start Address", "모델명 (선택)", "SW 버전 (선택)", "선택 레벨", "선택 레벨 상태"])
    sh.write_row("B7", [device, start], ui.edit)
    sh.write_row("D7", [None, None], ui.text)
    whole(sh, "B7", 0, 65535)
    whole(sh, "C7", 0, 65530)
    valid = "OR(" + ",".join(f'EXACT({TC}B7,"{level}")' for level in LEVELS) + ")"
    sh.write_formula("F7", f'=IFERROR(IF({valid},{TC}B7,"미선택"),"미선택")', ui.calc, "Alarm")
    sh.write_formula("G7", f'={CALC}I8', ui.calc, READY)
    ui.flag(sh, "G7", '=G7<>"복사 가능"')
    sh.set_row(6, 22)
    ui.section(sh, 9, "02   진단 레벨별 메모리 사양     Sector 크기 4096 Byte",
               ["레벨", "Dataset (Byte)", "Sector당 Dataset", "Area1 Sector 수", "Area2 Sector 수", "전체 Dataset 수"])
    whole(sh, "C11:D14", 1, SECTOR_SIZE)
    whole(sh, "E11:F14", 1, 1048576)
    ui.section(sh, 16, "03   Area1 첫 Sector의 Dataset 1 읽기 설정     단계별로 사용 여부를 지정하세요.",
               ["레벨", "ATS 단계", "항목", "사용 (Y/N)", "기준 주소 (HEX)", "길이 (Byte)"])
    sh.data_validation("E18:E37", {"validate": "list", "source": ["Y", "N"]})
    whole(sh, "G18:G37", 1, SECTOR_SIZE)
    selected_level = ui.book.add_format({"bg_color": "#C5EDE2", "font_color": "#094D4B", "bold": True})
    for i, level in enumerate(LEVELS):
        r = 11 + i
        sh.set_row(r-1, 19)
        sh.write(f"B{r}", level, ui.calc)
        sh.write_row(f"C{r}", EXAMPLE if i == 0 else [None]*4, ui.edit)
        sh.write_formula(f"G{r}", f'=IF(COUNT(C{r}:F{r})=4,D{r}*(E{r}+F{r}),"")',
                         ui.calc, 90 if i == 0 else "")
        for j, item in enumerate(STEPS):
            row = 18 + i*5 + j
            sh.set_row(row-1, 18)
            sh.write_row(f"B{row}", [level, j+1, item], ui.calc)
            active = i == 0 and j < len(sample)
            sh.write(f"E{row}", "Y" if active else "N", ui.text)
            sh.write(f"F{row}", f"0x{sample[j][0]:06X}" if active else None, ui.text)
            sh.write(f"G{row}", [64, 12, None, None, None][j], ui.edit)
    for begin, end in [(11,14), (18,37)]:
        sh.conditional_format(f"B{begin}:B{end}", {"type": "formula",
                              "criteria": f"=B{begin}=$F$7", "format": selected_level})
    ui.section(sh, 39, "04   선택 레벨의 영역 범위     시작과 끝 Sector를 모두 포함합니다.",
               ["영역", "첫 Sector", "마지막 Sector", "Dataset 수", "10초 저장 건수", "잔여 Dataset"])
    for r, area, origin, size, cached in [
        (41, "Area1", CALC+"D11", CALC+"F7", (first, first+9, 30, 3, 0)),
        (42, "Area2", "D41+1", CALC+"G7", (first+10, first+29, 60, 6, 0)),
    ]:
        sh.write(f"B{r}", area, ui.calc)
        exprs = [origin, f"C{r}+{size}-1", f"{size}*{CALC}E7", f"INT(E{r}/10)", f"MOD(E{r},10)"]
        for col, expr, cache in zip("CDEFG", exprs, cached):
            sh.write_formula(f"{col}{r}", f'=IF(G$7="{READY}",{expr},"")', ui.calc, cache)
