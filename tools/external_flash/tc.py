"""단일 진단의 시점별 TC와 단계별 검증 신호를 생성한다."""
from xlsxwriter.utility import xl_col_to_name

from vst.excel import whole
from vst.modbus import integer, read_flash, write_formula

CALC = "'Address Calculator'!"
TC = "'TC Generator'!"
LEVELS = ["Alarm", "Warning", "Fault1", "Fault2"]
TIMES = range(-4, 6)
READY = "복사 가능"
# 사용자 지정 20행과 선택적 자동 Count 1행 중 동시에 최대 20개를 활성화한다.
SIGNAL_ROWS = range(7, 28)
STEPS = range(1, 6)


def status_formula(checks, success):
    result = f'"{success}"'
    for valid, error in reversed(checks):
        result = f'IF({valid},{result},"{error}")'
    return f'IFERROR({result},"오류  입력 확인")'


def text_valid(cell, signal=False):
    checks = [f'ISTEXT({cell})', f'LEN(TRIM({cell}))>0', f'TRIM({cell})={cell}',
              f'CLEAN({cell})={cell}']
    if signal:
        checks += [f'ISERROR(FIND("{char}",{cell}))' for char in (",", ";", " ", "=")]
        checks.append(f'LEN({cell})<=255')
    return "AND(" + ",".join(checks) + ")"


def signal_status(r):
    # 사용하지 않는 단계의 신호는 보존하며 해당 단계가 켜질 때 다시 검사한다.
    valid = [
        (text_valid(f"D{r}", True), "오류  신호명"),
        (integer(f"E{r}", 0, 4294967295), "오류  발생 전"),
        (integer(f"F{r}", 0, 4294967295), "오류  발생 후"),
        (f'SUMPRODUCT(($B$7:$B$27="Y")*($C$7:$C$27=C{r})*($D$7:$D$27=D{r}))=1',
         "오류  중복 신호"),
    ]
    total = f'"Total_"&{TC}B7&"_Count"'
    valid.append((f'OR(D{r}<>({total}),AND(E{r}={TC}G7,F{r}={TC}H7))', "오류  Count 불일치"))
    active = f'INDEX({CALC}C15:C19,C{r})="Y"'
    return (f'=IFERROR(IF(B{r}="N","미사용",IF(B{r}<>"Y","오류  Y/N",'
            f'IF(NOT({integer(f"C{r}",1,5)}),"오류  단계",'
            f'IF({active},{status_formula(valid,"정상")},"단계 꺼짐")))),"오류  입력 확인")')


def evaluation(step, column):
    # 일반 셀 수식만 사용해 입력 순서와 줄바꿈을 보존한다.
    parts = [
        f'IF(G{r}="정상",IF(C{r}={step},CHAR(10)&D{r}&","&TEXT({column}{r},"0")&",==;",""),"")'
        for r in SIGNAL_ROWS
    ]
    return '"ModbusTCP_Read:"&' + "&".join(parts)


def add_signals(ui, sh):
    ui.section(sh, 5, "01   검증 신호     위에서부터 출력할 순서대로 입력하세요.",
               ["사용 (Y/N)", "ATS 단계", "신호명", "발생 전", "발생 후", "입력 상태"])
    sh.freeze_panes(6, 0)
    sh.repeat_rows(0, 5)
    sh.fit_to_pages(1, 1)
    sh.data_validation("B7:B27", {"validate": "list", "source": ["Y", "N"]})
    whole(sh, "C7:C27", 1, 5)
    whole(sh, "E7:F27", 0, 4294967295)
    for r in SIGNAL_ROWS:
        sh.set_row(r - 1, 19)
        sh.write(f"B{r}", "Y" if r <= 8 else "N", ui.text)
        sh.write(f"C{r}", r - 6 if r <= 8 else None, ui.edit)
        if r == 8:
            sh.write_formula("D8", f'="Total_"&{TC}B7&"_Count"', ui.calc, "Total_Alarm_Count")
            sh.write_formula("E8", f'={TC}G7', ui.calc, 0)
            sh.write_formula("F8", f'={TC}H7', ui.calc, 1)
        else:
            sh.write(f"D{r}", "Demo_Flag" if r == 7 else None, ui.text)
            sh.write(f"E{r}", 0 if r == 7 else None, ui.edit)
            sh.write(f"F{r}", 1 if r == 7 else None, ui.edit)
        sh.write_formula(f"G{r}", signal_status(r), ui.calc, "정상" if r <= 8 else "미사용")
    ui.flag(sh, "G7:G27", '=LEFT(G7,2)="오류"')
    sh.merge_range("B28:G28", "8행은 레벨별 Total Count입니다. 최대 20개를 사용할 수 있으며 8행을 끄면 20개 모두 직접 지정할 수 있습니다.", ui.note)
    sh.set_row(27, 22)
    sh.merge_range("B29:G29", "02   단계별 신호 연결     활성 단계마다 하나 이상의 신호를 지정하세요.", ui.band)
    sh.set_row(28, 21)
    for step in STEPS:
        r = 29 + step
        sh.set_row(r - 1, 19)
        sh.write(f"B{r}", step, ui.calc)
        sh.write_formula(f"C{r}", f'=IF({CALC}C{14+step}="Y",IF(COUNTIFS(C7:C27,B{r},G7:G27,"정상")>0,"연결됨","신호 없음"),"미사용")',
                         ui.calc, "연결됨" if step < 3 else "미사용")
        sh.merge_range(f"D{r}:G{r}", "", ui.calc)
        sh.write_formula(f"D{r}", f'={CALC}D{step+14}', ui.calc,
                         ["Diagnostic Flag", "Total Count", "Individual Count", "Additional Read", "Additional Read"][step-1])
        for col, source, val in [("H", "E", 0), ("I", "F", 1)]:
            name = "Demo_Flag" if step == 1 else "Total_Alarm_Count"
            example = f"ModbusTCP_Read:\n{name},{val},==;" if step < 3 else ""
            sh.write_formula(f"{col}{r}", f'=IF(C{r}="연결됨",{evaluation(step, source)},"")', ui.wrap, example)
    ui.flag(sh, "C30:C34", '=C30="신호 없음"')
    sh.set_column("H:I", 42, None, {"hidden": True})


def add_controls(ui, sh, first):
    ui.section(sh, 5, "01   진단 설정     시작 위치는 Address Calculator의 B11과 C11에서 변경하세요.",
               ["레벨", "영역", "Sector", "Dataset", "진단명", "발생 전 Total Count", "발생 후 Total Count"])
    sh.set_row(6, 23)
    sh.data_validation("B7", {"validate": "list", "source": LEVELS})
    sh.write("B7", "Alarm", ui.text)
    for col, source, cache in [("C", "E11", "Area1"), ("D", "B11", first), ("E", "C11", 1)]:
        sh.write_formula(f"{col}7", f'=IF({CALC}G11="{READY}",{CALC}{source},"")', ui.calc, cache)
    sh.write("F7", "Demo", ui.text)
    sh.write("G7", 0, ui.edit)
    whole(sh, "G7", 0, 4294967294)
    count_ok = integer("G7", 0, 4294967294)
    sh.write_formula("H7", f'=IF({count_ok},G7+1,"")', ui.calc, 1)
    level = "OR(" + ",".join(f'EXACT(B7,"{s}")' for s in LEVELS) + ")"
    checks = [
        (f'{CALC}G11="{READY}"', "Address Calculator의 상태와 입력값을 확인하세요."),
        (level, "B7에서 진단 레벨을 선택하세요."),
        (text_valid("F7"), "F7에 진단명을 입력하세요."),
        (count_ok, "G7에 발생 전 Count를 입력하세요."),
        ('COUNTIF(Signals!G7:G27,"오류*")=0', "Signals에서 표시된 신호 입력 오류를 수정하세요."),
        ('COUNTIF(Signals!G7:G27,"정상")<=20', "Signals에서 활성 신호 수를 20개 이하로 줄이세요."),
        ('COUNTIF(Signals!C30:C34,"신호 없음")=0', "Signals에서 활성 단계에 검증 신호를 연결하세요."),
        ('OR(S7+9<T7,S7>=T7,MOD(T7,10)=0)', "Area1 잔여 공간의 저장 규칙을 확인하세요."),
        ('OR(S7+9<T7+U7,AND(U7>=10,MOD(U7,10)=0))', "Area2 잔여 공간의 저장 규칙을 확인하세요."),
    ]
    sh.merge_range("B9:H9", "", ui.calc)
    sh.write_formula("B9", "=" + status_formula(checks, READY), ui.calc, READY)
    sh.set_row(8, 22)
    ui.flag(sh, "B9:H9", '=$B$9<>"복사 가능"')
    # 0부터 시작하는 전체 Dataset 인덱스와 각 Area의 용량
    sh.write_formula("S7", f'=IF({CALC}G11="{READY}",(D7-{CALC}D11)*{CALC}E7+E7-1,"")', ui.calc, 0)
    sh.write_formula("T7", f'={CALC}F7*{CALC}E7', ui.calc, 30)
    sh.write_formula("U7", f'={CALC}G7*{CALC}E7', ui.calc, 60)
    sh.set_column("S:U", 16, None, {"hidden": True})


def output(sh, cell, formula, fmt, cached):
    sh.write_formula(cell, f'=IF($B$9="{READY}",{formula},"")', fmt, cached)


def add_output(ui, sh, device, start, first, sample):
    headers = ["Time", "Area", "Sector", "Dataset", "Activity", "Expected Output"]
    for step in STEPS:
        headers.extend([f"ATS Activity{step}", f"ATS Evaluation{step}"])
    ui.section(sh, 11, "02   TC 출력     F13부터 마지막 활성 단계의 Evaluation까지 값으로 복사하세요.", headers)
    sh.freeze_panes(12, 5)
    sh.repeat_rows(11, 11)
    sh.repeat_columns(0, 4)
    sh.set_zoom(80)
    # 가로로 나눈 두 번째 페이지부터 병합된 설정 행의 일부만 인쇄되지 않게 한다.
    sh.print_area("B12:Q22")
    sh.set_header(f"&L{ui.title}&RTC Generator    &P / &N", {"margin": 0.15})
    sh.set_margins(.25, .25, .45, .25)
    sh.fit_to_pages(3, 0)
    sh.set_v_pagebreaks([9, 13])
    highlight = ui.book.add_format({"bg_color": "#FFF1A9", "font_color": "#523B00"})
    sh.conditional_format("B13:Q22", {"type": "formula", "criteria": "=$B13=0", "format": highlight})
    for i, second in enumerate(TIMES):
        r = 13 + i
        sh.set_row(r-1, 84)
        sh.write(f"B{r}", second, ui.calc)
        # 시작 인덱스에 시간 순서를 더하고, Area2 끝에서만 순환한다.
        sector, dataset = divmod(i, 3)
        delta = sector * 4096 + dataset * 1024
        output(sh, f"S{r}", f'$S$7+B{r}+4', ui.calc, i)
        output(sh, f"T{r}", f'IF(S{r}<$T$7,S{r},$T$7+MOD(S{r}-$T$7,$U$7))', ui.calc, i)
        output(sh, f"C{r}", f'IF(T{r}<$T$7,"Area1","Area2")', ui.calc, "Area1")
        output(sh, f"D{r}", f'{CALC}D11+INT(T{r}/{CALC}E7)', ui.calc, first + sector)
        output(sh, f"E{r}", f'MOD(T{r},{CALC}E7)+1', ui.calc, dataset + 1)
        output(sh, f"U{r}", f'(D{r}-{CALC}D11)*4096+(E{r}-1)*{CALC}D7', ui.calc, delta)
        title = f'"External Flash - Defect "&$B$7&" "&C{r}'
        activity = (f'"Request Read "&{title}&CHAR(10)&" -  Sector  : "&D{r}'
                    f'&CHAR(10)&" -  Dataset : "&E{r}')
        output(sh, f"F{r}", activity, ui.copy,
               f"Request Read External Flash - Defect Alarm Area1\n -  Sector  : {first+sector}\n -  Dataset : {dataset+1}")
        after = int(second >= 0)
        expected = (f'{title}&CHAR(10)&" -  Diagnostics : "&IF(B{r}<0,"None",$F$7)'
                    f'&CHAR(10)&" -  Total "&$B$7&" Count  : "&IF(B{r}<0,$G$7,$H$7)')
        output(sh, f"G{r}", expected, ui.copy,
               f"External Flash - Defect Alarm Area1\n -  Diagnostics : {'Demo' if after else 'None'}\n -  Total Alarm Count  : {after}")
        for step in STEPS:
            source = 14 + step
            address = f'(HEX2DEC(MID({CALC}E{source},3,8))+U{r})'
            words = (f'"0x503 4 0x"&DEC2HEX(INT({address}/65536))&" 0x"&'
                     f'DEC2HEX(MOD({address},65536),4)&" 0 "&{CALC}F{source}')
            api = write_formula(CALC+"B7", CALC+"C7", 6, words)
            example_api = example_eval = ""
            if step <= len(sample):
                addr, length = sample[step-1]
                example_api = read_flash(device, start, addr + delta, length)
                name = "Demo_Flag" if step == 1 else "Total_Alarm_Count"
                example_eval = f"ModbusTCP_Read:\n{name},{after},==;"
            col = 7 + 2 * (step - 1)
            output(sh, f"{xl_col_to_name(col)}{r}", f'IF({CALC}C{source}="Y",{api},"")', ui.copy, example_api)
            output(sh, f"{xl_col_to_name(col+1)}{r}",
                   f'IF(B{r}<0,Signals!H{29+step},Signals!I{29+step})', ui.copy, example_eval)


def add_tc_sheets(ui, device, start, first, sample):
    sh = ui.sheet("TC Generator", [16, 12, 11, 11, 41, 44] + [39, 46]*5,
                  "레벨별 주소는 Configuration에서 불러옵니다. 레벨 전환 후 시작 위치와 Signals의 사용자 신호를 확인하세요.")
    sh.protect("", {"format_rows": True, "format_columns": True})
    signals = ui.sheet("Signals", [15, 14, 44, 17, 17, 26],
                       "신호명은 모델에 맞게 수정하세요. 같은 단계의 신호는 한 셀에 줄바꿈으로 표시됩니다.")
    add_signals(ui, signals)
    add_controls(ui, sh, first)
    add_output(ui, sh, device, start, first, sample)
    sh.activate()
