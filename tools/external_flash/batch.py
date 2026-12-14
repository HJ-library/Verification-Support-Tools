"""레벨 하나에서 여러 진단 또는 연속된 물리 주소 범위의 TC를 생성한다."""
from xlsxwriter.utility import xl_col_to_name

from vst.excel import whole
from vst.modbus import integer, read_flash, write_formula
from .configuration import EXAMPLE, SECTOR_SIZE
from .tc import CALC, READY, SIGNAL_ROWS, STEPS, TC, status_formula, text_valid

SETUP = "'Batch Setup'!"
SIGNALS = "'Batch Signals'!"
MODES = ["진단 여러 건", "Sector 범위", "Dataset 범위"]
LIMIT = 64
FIRST = 13
LAST = FIRST + LIMIT - 1
OUTPUT = 9
SLOTS = len(SIGNAL_ROWS)
EXAMPLES = (("Demo A", 0, "Demo_A_Flag"), ("Demo B", 1, "Demo_B_Flag"))


def wrapped(pos, a1, a2):
    return f"IF({pos}<{a1},{pos},{a1}+MOD({pos}-{a1},{a2}))"


def controls(ui, sh, first):
    ui.section(sh, 5, "01   일괄 생성 범위     진단 여러 건은 시작 위치와 건수, 범위 모드는 양끝 위치를 사용합니다.",
               ["생성 방식", "시작 Sector", "시작 Dataset", "끝 Sector", "끝 Dataset", "진단 건수", "첫 시점 (초)", "출력 행 수"])
    sh.set_row(6, 23)
    sh.write("B7", MODES[0], ui.text)
    sh.data_validation("B7", {"validate": "list", "source": MODES})
    sh.write_row("C7", [first, 1, first+4, 3, 2, -4], ui.edit)
    for col, lo, hi in [("C", 0, 1048575), ("D", 1, 4096), ("E", 0, 1048575),
                        ("F", 1, 4096), ("G", 1, LIMIT), ("H", -4, 5)]:
        whole(sh, col+"7", lo, hi)
    inactive = ui.book.add_format({"bg_color": "#EDF1F4", "font_color": "#617286"})
    for target, condition in [("D7", '$B7="Sector 범위"'), ("F7", '$B7<>"Dataset 범위"'),
                              ("E7", '$B7="진단 여러 건"'), ("G7", '$B7<>"진단 여러 건"'),
                              ("H7", '$B7="진단 여러 건"')]:
        sh.conditional_format(target, {"type": "formula", "criteria": "="+condition, "format": inactive})

    # K~P는 Sector당 개수, 첫 Sector, 영역별 용량, 시작과 끝의 0 기준 위치다.
    for col, expr, cache in [
        ("K", CALC+"E7", 3), ("L", "Configuration!C41", first),
        ("M", "Configuration!E41", 30), ("N", "Configuration!E42", 60),
    ]:
        sh.write_formula(col+"7", "="+expr, ui.calc, cache)
    for col, expr, cache in [
        ("O", '(C7-L7)*K7+IF(B7="Sector 범위",0,D7-1)', 0),
        ("P", 'IF(B7="진단 여러 건",O7+G7*10-1,(E7-L7)*K7+IF(B7="Sector 범위",K7,F7)-1)', 19),
        ("S", 'IF(B7="진단 여러 건",0,H7+4)', 0),
    ]:
        sh.write_formula(col+"7", f'=IFERROR({expr},"")', ui.calc, cache)
    checks = [
        ('Configuration!G7="복사 가능"', "Configuration의 선택 레벨 설정을 확인하세요."),
        ('OR(B7="진단 여러 건",B7="Sector 범위",B7="Dataset 범위")', "B7 생성 방식을 확인하세요."),
        (integer("C7", "L7", "Configuration!D42"), "C7 시작 Sector를 확인하세요."),
        (f'OR(B7="Sector 범위",{integer("D7",1,"K7")})', "D7 시작 Dataset을 확인하세요."),
        (f'OR(B7<>"진단 여러 건",{integer("G7",1,LIMIT)})', "G7에 1~64건을 입력하세요."),
        (f'OR(B7="진단 여러 건",{integer("E7","C7","Configuration!D42")})', "E7 끝 Sector를 확인하세요."),
        (f'OR(B7<>"Dataset 범위",{integer("F7",1,"K7")})', "F7 끝 Dataset을 확인하세요."),
        (f'OR(B7="진단 여러 건",{integer("H7",-4,5)})', "H7 첫 시점은 -4~5초입니다."),
        ("P7>=O7", "끝 위치가 시작 위치보다 앞섭니다."),
        (f"P7-O7+1+S7<={LIMIT*10}", "64건을 넘습니다. 범위를 나누세요."),
        ("OR(O7>=M7,P7<M7,MOD(M7,10)=0)", "Area1 잔여 공간의 저장 규칙을 확인하세요."),
        ("OR(P7<M7+N7,MOD(N7,10)=0)", "Area2 잔여 공간의 저장 규칙을 확인하세요."),
    ]
    sh.write_formula("Q7", "="+status_formula(checks, READY), ui.calc, READY)
    sh.write_formula("I7", '=IF(Q7="복사 가능",P7-O7+1,"")', ui.calc, 20)
    sh.write_formula("R7", '=IF(Q7="복사 가능",ROUNDUP((I7+S7)/10,0),0)', ui.calc, 2)
    sh.merge_range("B9:I9", "", ui.calc)
    checks = [
        ('COUNTIF(Signals!G7:G27,"오류*")=0', "Signals의 오류를 수정하세요."),
        ('COUNTIF(Signals!G7:G27,"정상")<=20', "Signals의 활성 신호를 20개 이하로 줄이세요."),
        ('COUNTIF(Signals!C30:C34,"신호 없음")=0', "Signals에서 활성 단계에 신호를 연결하세요."),
        (f'COUNTIF(J{FIRST}:J{LAST},"정상")=R7', "아래 진단 목록의 오류를 수정하세요."),
    ]
    sh.write_formula("B9", f'=IF(Q7="복사 가능",{status_formula(checks, READY)},Q7)', ui.calc, READY)
    ui.flag(sh, "B9:I9", '=$B$9<>"복사 가능"')
    sh.set_row(8, 22)
    ui.section(sh, 11, "02   진단 순서     필요한 행만 입력하세요. 건별 신호와 기대값은 Batch Signals에서 변경합니다.",
               ["진단 순번", "진단명", "발생 전 Count", "첫 Flag 신호명", "첫 Sector", "첫 Dataset", "영역", "신호 시작 행", "입력 상태"])
    sh.freeze_panes(12, 2)
    sh.repeat_rows(0, 11)
    ui.book.define_name("'Batch Setup'!_xlnm.Print_Area",
                        f"={SETUP}$B$1:INDEX({SETUP}$J$1:$J${LAST},12+MAX(1,{SETUP}$R$7))")
    sh.protect("", {"format_columns": True})
    sh.set_column("K:AD", 16, None, {"hidden": True})
    sh.set_zoom(85)
    whole(sh, f"D{FIRST}:D{LAST}", 0, 4294967294)
    ui.flag(sh, f"J{FIRST}:J{LAST}", f'=LEFT(J{FIRST},2)="오류"')
    sh.conditional_format(f"C{FIRST}:E{LAST}", {"type": "formula", "criteria": f"=$B{FIRST}>$R$7", "format": inactive})


def scenario(ui, sh, i, first):
    r = FIRST+i
    begin = 7+i*SLOTS
    end = begin+SLOTS-1
    demo = i < len(EXAMPLES)
    diag, count, flag = EXAMPLES[i] if demo else (None, None, None)
    sh.set_row(r-1, 22)
    sh.write(f"B{r}", i+1, ui.calc)
    sh.write(f"C{r}", diag, ui.text)
    sh.write(f"D{r}", count, ui.edit)
    sh.write(f"E{r}", flag, ui.text)
    sh.write(f"I{r}", begin, ui.calc)

    def event_formula(col, expr, cache):
        sh.write_formula(f"{col}{r}", f'=IF(B{r}<=R$7,{expr},"")', ui.calc, cache if demo else "")

    event_formula("K", f'O$7+MAX(0,(B{r}-1)*10-S$7)', i*10)
    event_formula("L", wrapped(f"K{r}", "M$7", "N$7"), i*10)
    event_formula("F", f'L$7+INT(L{r}/K$7)', first+i*10//EXAMPLE[1])
    event_formula("G", f'MOD(L{r},K$7)+1', i*10%EXAMPLE[1]+1)
    event_formula("H", f'IF(L{r}<M$7,"Area1","Area2")', "Area1")
    checks = [
        (text_valid(f"C{r}"), "오류  진단명"),
        (integer(f"D{r}", 0, 4294967294), "오류  Count"),
        (f'OR(Signals!G7<>"정상",{text_valid(f"E{r}",True)})', "오류  Flag"),
        (f'COUNTIF({SIGNALS}K{begin}:K{end},"오류*")=0', "오류  신호 확인"),
    ]
    event_formula("J", status_formula(checks,"정상"), "정상")
    for step in STEPS:
        for after in (0,1):
            col = xl_col_to_name(20+2*(step-1)+after)
            parts = [f'IF({SIGNALS}D{j}={step},CHAR(10)&{SIGNALS}{"M" if after else "L"}{j},"")'
                     for j in range(begin,end+1)]
            joined = '"ModbusTCP_Read:"&' + "&".join(parts)
            cache = ""
            if demo and step in (1,2):
                name, value = (flag, after) if step == 1 else ("Total_Alarm_Count", count+after)
                cache = f"ModbusTCP_Read:\n{name},{value},==;"
            sh.write_formula(f"{col}{r}", f'=IF(AND(J{r}="정상",{CALC}G{14+step}="정상"),{joined},"")',
                             ui.wrap, cache)


def signal_grid(ui, sh):
    ui.section(sh, 5, "건별 신호     파란 셀을 비우면 공통 설정을 사용합니다. 숫자 0은 그대로 적용합니다.",
               ["진단 순번", "Signals 행", "단계", "변경할 신호명", "발생 전 입력", "발생 후 입력",
                "적용 신호명", "발생 전", "발생 후", "검사 결과"])
    sh.freeze_panes(6, 4)
    sh.set_zoom(75)
    end = 6 + LIMIT*SLOTS
    sh.autofilter(f"B6:K{end}")
    sh.protect("", {"autofilter": True, "format_columns": True})
    sh.set_column("L:M", 22, None, {"hidden": True})
    sh.repeat_rows(0,5)
    sh.set_h_pagebreaks([6+i*SLOTS for i in range(1,LIMIT)])
    ui.book.define_name("'Batch Signals'!_xlnm.Print_Area",
                        f"='Batch Signals'!$B$1:INDEX('Batch Signals'!$K$1:$K${end},6+{SETUP}$R$7*{SLOTS})")
    ui.flag(sh, f"K7:K{end}", '=LEFT(K7,2)="오류"')
    whole(sh, f"F7:G{end}", 0, 4294967295)
    for i in range(LIMIT):
        case = FIRST+i
        begin = 7+i*SLOTS
        last = begin+SLOTS-1
        for slot in SIGNAL_ROWS:
            r = begin + slot-7
            sh.set_row(r-1, 19)
            sh.write(f"B{r}", i+1, ui.header if slot == 7 else ui.calc)
            sh.write(f"C{r}", slot, ui.calc)
            demo = i < len(EXAMPLES) and slot <= 8
            auto = slot == 8
            enabled = f'AND(B{r}<={SETUP}R7,Signals!G{slot}="정상")'
            sh.write_formula(f"D{r}", f'=IF({enabled},Signals!C{slot},"")', ui.calc, slot-6 if demo else "")
            if slot > 8:
                sh.write_blank(f"E{r}", None, ui.text)
            if not auto:
                sh.write_blank(f"F{r}", None, ui.edit)
                sh.write_blank(f"G{r}", None, ui.edit)
            name = (f'{SETUP}E{case}' if slot == 7 else f'Signals!D{slot}' if auto else
                    f'IF(ISBLANK(E{r}),Signals!D{slot},E{r})')
            total = f'{SETUP}D{case}'
            applied = [name]
            for offset, override, default in [(0, "F", "E"), (1, "G", "F")]:
                applied.append(f"{total}+{offset}" if auto else
                               f'IF(ISBLANK({override}{r}),Signals!{default}{slot},{override}{r})')
            cached = ("Total_Alarm_Count" if auto else EXAMPLES[i][2], i if auto else 0,
                      i+1 if auto else 1) if demo else ("","","")
            for col, expr, example in zip("HIJ", applied, cached):
                sh.write_formula(f"{col}{r}", f'=IF(D{r}="","",{expr})', ui.calc, example)
            checks = [
                (text_valid(f"H{r}", True), "오류  이름"),
                (integer(f"I{r}",0,4294967295), "오류  전"),
                (integer(f"J{r}",0,4294967295), "오류  후"),
                (f'SUMPRODUCT((D{begin}:D{last}=D{r})*(H{begin}:H{last}=H{r}))=1', "오류  중복"),
                (f'OR(H{r}<>("Total_"&{TC}B7&"_Count"),AND(I{r}={total},J{r}={total}+1))', "오류  Count"),
            ]
            status = status_formula(checks, "정상")
            sh.write_formula(f"K{r}", f'=IF(D{r}="","",{status})', ui.calc, "정상" if demo else "")
            for col, val, result in [("L","I",cached[1]), ("M","J",cached[2])]:
                sh.write_formula(f"{col}{r}", f'=IF(K{r}="정상",H{r}&","&TEXT({val}{r},"0")&",==;","")',
                                 ui.calc, f"{cached[0]},{result},==;" if demo else "")


def output_grid(ui, sh, device, start, first, sample):
    sh.merge_range("B5:G5", "", ui.calc)
    sh.write_formula("B5", f'=IF({SETUP}B9="{READY}",{TC}B7&"    "&{SETUP}I7&"행    복사 가능",{SETUP}B9)',
                     ui.calc, "Alarm    20행    복사 가능")
    ui.flag(sh, "B5:G5", f'={SETUP}B9<>"복사 가능"')
    sh.set_row(4, 24)
    headers = ["Time", "Area", "Sector", "Dataset", "Activity", "Expected Output"]
    for step in STEPS:
        headers.extend([f"ATS Activity{step}", f"ATS Evaluation{step}"])
    ui.section(sh, 7, "일괄 TC     F9부터 마지막 사용 단계의 Evaluation 열까지 값으로 복사하세요.", headers)
    sh.freeze_panes(8, 5)
    sh.set_zoom(80)
    sh.protect("", {"format_rows": True, "format_columns": True})
    sh.set_column("R:W", 15, None, {"hidden": True})
    sh.repeat_rows(7,7)
    sh.repeat_columns(0,4)
    sh.set_paper(9)  # A4 가로, 한 진단 10행씩 인쇄
    sh.set_v_pagebreaks([7, 11, 15])
    sh.set_h_pagebreaks([8+i*10 for i in range(1,LIMIT)])
    sh.set_header(f"&L{ui.title}&RBatch Generator    &P", {"margin": .12})
    sh.set_print_scale(55)
    last = OUTPUT+10*LIMIT-1
    last_col = "7"
    for step in STEPS:
        last_col = f'IF({CALC}$C${14+step}="Y",{7+2*step},{last_col})'
    ui.book.define_name("'Batch Generator'!_xlnm.Print_Area",
                        f"='Batch Generator'!$B$8:INDEX('Batch Generator'!$A$1:$Q${last},"
                        f'IF({SETUP}$B$9="{READY}",8+{SETUP}$I$7,8),{last_col})')
    sh.conditional_format(f"B9:Q{last}", {"type":"formula", "criteria":'=AND($B9=0,$B9<>"")',
                                        "format":ui.book.add_format({"bg_color":"#FFF1A9","font_color":"#523B00"})})
    for i in range(LIMIT*10):
        r = OUTPUT+i
        sh.set_row(r-1, 84)
        demo = i < 10*len(EXAMPLES)
        event, second = divmod(i,10)
        second -= 4
        diag, count, flag = EXAMPLES[event] if demo else ("",0,"")
        sector, ds = divmod(i,EXAMPLE[1])
        delta = sector*SECTOR_SIZE + ds*EXAMPLE[0]

        def line(col, expr, cache, fmt=ui.calc):
            sh.write_formula(f"{col}{r}", f'=IF($R{r},{expr},"")', fmt, cache if demo else "")

        sh.write_formula(f"R{r}", f'=AND({SETUP}B9="{READY}",{i}<{SETUP}I7)', ui.calc, demo)
        line("S", f'INT(({SETUP}S7+{i})/10)+1',event+1)
        line("B", f'MOD({SETUP}S7+{i},10)-4',second)
        line("T", f'{SETUP}O7+{i}',i)
        line("U", wrapped(f"T{r}",SETUP+"M7",SETUP+"N7"),i)
        line("C", f'IF(U{r}<{SETUP}M7,"Area1","Area2")',"Area1")
        line("D", f'{SETUP}L7+INT(U{r}/{SETUP}K7)',first+sector)
        line("E", f'MOD(U{r},{SETUP}K7)+1',ds+1)
        line("V", f'(D{r}-{SETUP}L7)*{SECTOR_SIZE}+(E{r}-1)*{CALC}D7',delta)
        title = f'"External Flash - Defect "&{TC}B7&" "&C{r}'
        line("F", f'"Request Read "&{title}&CHAR(10)&" -  Sector  : "&D{r}&CHAR(10)&" -  Dataset : "&E{r}',
             f"Request Read External Flash - Defect Alarm Area1\n -  Sector  : {first+sector}\n -  Dataset : {ds+1}",ui.copy)
        after = int(second>=0)
        line("G", f'{title}&CHAR(10)&" -  Diagnostics : "&IF(B{r}<0,"None",INDEX({SETUP}C{FIRST}:C{LAST},S{r}))'
             f'&CHAR(10)&" -  Total "&{TC}B7&" Count  : "&(INDEX({SETUP}D{FIRST}:D{LAST},S{r})+IF(B{r}<0,0,1))',
             f"External Flash - Defect Alarm Area1\n -  Diagnostics : {diag if after else 'None'}\n -  Total Alarm Count  : {count+after}",ui.copy)
        for step in STEPS:
            src = step+14
            addr = f'(HEX2DEC(MID({CALC}E{src},3,8))+V{r})'
            raw = f'"0x503 4 0x"&DEC2HEX(INT({addr}/65536))&" 0x"&DEC2HEX(MOD({addr},65536),4)&" 0 "&{CALC}F{src}'
            api = write_formula(CALC+"B7",CALC+"C7",6,raw)
            cached_api = cached_eval = ""
            if demo and step <= len(sample):
                base, length = sample[step-1]
                cached_api = read_flash(device,start,base+delta,length)
                name, value = (flag, after) if step == 1 else ("Total_Alarm_Count",count+after)
                cached_eval = f"ModbusTCP_Read:\n{name},{value},==;"
            line(xl_col_to_name(5+2*step), f'IF({CALC}C{src}="Y",{api},"")',cached_api,ui.copy)
            line(xl_col_to_name(6+2*step),
                 f'INDEX({SETUP}U{FIRST}:AD{LAST},S{r},{step*2-1}+IF(B{r}<0,0,1))',cached_eval,ui.copy)


def add_batch(ui, device, start, first, sample):
    out = ui.sheet("Batch Generator", [18,12,11,11,41,44]+[39,46]*5,
                   "Batch Setup에서 범위와 진단 순서를 정하고 Batch Signals에서 건별 신호를 확인하세요.")
    setup = ui.sheet("Batch Setup", [21,23,18,30,15,15,15,16,24],
                     "TC Generator의 레벨을 사용합니다. 회색 입력은 무시됩니다. 최대 64건이며 저장 위치와 Count는 독립적입니다.")
    signals = ui.sheet("Batch Signals", [14,14,10,29,15,15,32,14,14,18],
                       "Signals의 단계와 사용 여부를 따릅니다. 첫 Flag와 레벨 Count는 Batch Setup에 연결됩니다.")
    controls(ui, setup, first)
    for i in range(LIMIT):
        scenario(ui, setup, i, first)
    signal_grid(ui, signals)
    output_grid(ui, out, device, start, first, sample)
