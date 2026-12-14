"""선택한 레벨에서 실제로 존재하는 Dataset별 읽기 주소와 복사용 API."""
from xlsxwriter.utility import xl_col_to_name

from vst.excel import whole
from vst.modbus import integer, read_flash, write_formula
from .configuration import EXAMPLE, SECTOR_SIZE, STEPS
from .tc import CALC, READY

PAGE_SIZE = 512
HEADER = 12
LAST = HEADER + PAGE_SIZE


def add_summary(ui, sh):
    ui.section(sh, 5, "01   선택 레벨 전체 용량과 조회 범위", [
        "레벨", "Sector 수", "Dataset 수", "용량 (KiB)", "페이지 입력", "전체 페이지",
        "첫 순번", "마지막 순번", "조회 상태"])
    sh.set_row(6, 22)
    sh.write_formula("B7", "=Configuration!F7", ui.calc, "Alarm")
    sh.write_formula("C7", f'=IF(Configuration!G7="{READY}",SUM({CALC}F7:G7),"")', ui.calc, 30)
    sh.write_formula("D7", f'=IF(C7="","",C7*{CALC}E7)', ui.calc, 90)
    sh.write_formula("E7", '=IF(C7="","",C7*4096/1024)', ui.calc, 120)
    sh.write("F7", 1, ui.edit)
    whole(sh, "F7", 1, (1 << 32)//PAGE_SIZE)
    sh.write_formula("G7", f'=IF(D7="","",ROUNDUP(D7/{PAGE_SIZE},0))', ui.calc, 1)
    sh.write_formula("J7", f'=IF(Configuration!G7<>"{READY}","설정 확인",'
                     f'IF({integer("F7",1,"G7")},"{READY}","페이지 확인"))', ui.calc, READY)
    ui.flag(sh, "J7", '=J7<>"복사 가능"')
    sh.write_formula("H7", f'=IF(J7="{READY}",(F7-1)*{PAGE_SIZE}+1,"")', ui.calc, 1)
    sh.write_formula("I7", f'=IF(J7="{READY}",MIN(F7*{PAGE_SIZE},D7),"")', ui.calc, 90)
    sh.merge_range("B9:J9", "레벨이나 페이지 변경 전 필터를 해제하세요. 기준 주소 및 단계 설정은 Configuration에서 변경합니다.", ui.note)
    sh.set_row(8, 20)


def write_dataset(sh, ui, row, device, start, first, sample):
    size, per_sector, a1, a2 = EXAMPLE
    index = row - HEADER - 1
    populated = index < (a1+a2)*per_sector
    sector, dataset = divmod(index, per_sector)
    offset = sector*SECTOR_SIZE + dataset*size
    # 페이지의 첫 순번은 1부터 시작한다. 계산할 때만 0 기준으로 변환한다.
    seq = f'$H$7+{index}'
    sh.write_formula(f"B{row}", f'=IF($J$7="{READY}",IF({seq}<=$I$7,{seq},""),"")',
                     ui.calc, index+1 if populated else "")
    for column, expr, cached in [
        ("C", f'IF(D{row}<=Configuration!D41,"Area1","Area2")', "Area1" if sector < a1 else "Area2"),
        ("D", f'Configuration!C41+INT((B{row}-1)/{CALC}E7)', first+sector),
        ("E", f'MOD(B{row}-1,{CALC}E7)+1', dataset+1),
        ("P", f'(D{row}-Configuration!C41)*4096+(E{row}-1)*{CALC}D7', offset),
    ]:
        sh.write_formula(f"{column}{row}", f'=IF(B{row}="","",{expr})', ui.calc, cached if populated else "")
    for i in range(len(STEPS)):
        ref = 15+i
        col = xl_col_to_name(5+i)
        api_col = xl_col_to_name(10+i)
        addr = f'(HEX2DEC(MID({CALC}E{ref},3,8))+$P{row})'
        gate = f'AND($B{row}<>"",{CALC}G{ref}="정상")'
        cache_addr = cache_api = ""
        if populated and i < len(sample):
            base, length = sample[i]
            cache_addr = f"0x{base+offset:06X}"
            cache_api = read_flash(device, start, base+offset, length)
        sh.write_formula(f"{col}{row}",
                         f'=IF({gate},"0x"&DEC2HEX({addr},IF({addr}>16777215,8,6)),"")',
                         ui.calc, cache_addr)
        # 하위 Word의 0 네 자리 표기는 첫 페이지와 이후 페이지에서 동일하다.
        words = (f'"0x503 4 0x"&DEC2HEX(INT(HEX2DEC(MID({col}{row},3,8))/65536))'
                 f'&" 0x"&RIGHT({col}{row},4)&" 0 "&{CALC}F{ref}')
        api = write_formula(CALC+"B7", CALC+"C7", 6, words)
        sh.write_formula(f"{api_col}{row}", f'=IF({col}{row}="","",{api})', ui.copy, cache_api)


def add_address_map(ui, device, start, first, sample):
    sh = ui.sheet("Address Map", [16, 16, 16, 16] + [19]*5 + [49]*5,
                  f"TC Generator의 B7에서 레벨을 선택하세요. 한 페이지에 최대 {PAGE_SIZE}개 Dataset을 표시합니다.")
    sh.protect("", {"autofilter": True, "format_rows": True, "format_columns": True})
    sh.set_zoom(80)
    sh.freeze_panes(HEADER, 5)
    sh.set_column("P:P", 15, None, {"hidden": True})
    sh.repeat_rows(HEADER-1, HEADER-1)
    sh.repeat_columns(0, 4)
    sh.set_header(f"&L{ui.title}&RAddress Map    &P / &N", {"margin": .12})
    sh.set_margins(.25, .25, .45, .25)
    sh.fit_to_pages(3, 0)
    sh.set_v_pagebreaks([10, 13])
    # 현재 페이지의 마지막 데이터와 마지막 활성 API까지만 인쇄한다.
    last_column = "10"
    for i in range(len(STEPS)):
        last_column = f'IF({CALC}$C${15+i}="Y",{11+i},{last_column})'
    ui.book.define_name("'Address Map'!_xlnm.Print_Area",
        f"='Address Map'!$B${HEADER}:INDEX('Address Map'!$A$1:$O${LAST},"
        f"IF('Address Map'!$J$7=\"복사 가능\",{HEADER}+'Address Map'!$I$7-'Address Map'!$H$7+1,{HEADER}),"
        f"{last_column})")
    add_summary(ui, sh)
    headers = ["순번", "Area", "Sector", "Dataset", "Flag 주소", "Count 주소", "3단계 주소", "4단계 주소", "5단계 주소"]
    headers.extend(f"ATS Activity{step}" for step in range(1,6))
    ui.section(sh, HEADER-1, "02   저장 순서별 읽기 주소와 복사용 API     비활성 단계는 빈칸입니다.", headers)
    sh.autofilter(f"B{HEADER}:O{LAST}")
    second = ui.book.add_format({"bg_color": "#E1EFFD", "font_color": "#0D4F8A"})
    sh.conditional_format(f"B{HEADER+1}:J{LAST}", {"type": "formula",
                          "criteria": f'=$C{HEADER+1}="Area2"', "format": second})
    for row in range(HEADER+1, LAST+1):
        sh.set_row(row-1, 35)
        write_dataset(sh, ui, row, device, start, first, sample)
