from vst.excel import whole
from vst.modbus import hex_valid, integer, read_flash, write_formula
from .tc import add_tc_sheets, status_formula, READY
from .configuration import SECTOR_SIZE, STEPS, add_configuration, link_calculator, selected
from .address_map import add_address_map
from .batch import add_batch


def build(ui):
    device, start = 1, 100
    sample = [(0x01E018, 64), (0x01E200, 12)]
    first = sample[0][0] // SECTOR_SIZE
    sh = ui.sheet("Address Calculator", [24, 21, 25, 23, 20, 23],
                  "가상 모델 예시입니다. 첫 Dataset의 읽기 주소와 모델 사양을 입력하세요.")
    ui.section(sh, 5, "01   모델 설정", [
        "DeviceKey", "Start Address", "Dataset 크기 (Byte)", "Sector당 Dataset", "Area1 Sector 수", "Area2 Sector 수"])
    link_calculator(ui, sh, device, start)
    whole(sh, "B11", 0, 1048575)
    whole(sh, "C11", 1, SECTOR_SIZE)
    sh.set_row(6, 21)
    ui.section(sh, 9, "02   읽을 위치     Sector 크기 4096 Byte", [
        "Sector 입력", "Dataset 입력", "첫 Sector", "영역", "주소 증가량 (Byte)", "상태"])
    sh.set_row(10, 21)
    sh.write_row("B11", [first, 1], ui.edit)
    # 첫 활성 단계가 기준 Sector를 정한다. 다른 활성 단계는 같은 Sector에 있어야 한다.
    sh.write_formula("D11", '=IFERROR(INT(HEX2DEC(MID(INDEX(E15:E19,MATCH("Y",C15:C19,0)),3,8))/4096),"")', ui.calc, first)
    checks = [
        ("I7>0", "레벨 확인"),
        (integer("B7", 0, 65535), "DeviceKey 확인"),
        (integer("C7", 0, 65530), "시작 주소 확인"),
        (integer("D7", 1, SECTOR_SIZE), "Dataset 크기 확인"),
        (integer("E7", 1, SECTOR_SIZE), "Dataset 수 확인"),
        ("D7*E7<=4096", "Sector 용량 초과"),
        (integer("F7", 1, 1048576), "Area1 확인"),
        (integer("G7", 1, 1048576), "Area2 확인"),
        ('COUNTIF(G15:G19,"오류*")=0', "단계 오류 확인"),
        ('COUNTIF(C15:C19,"Y")>0', "단계 선택 필요"),
        ("D11+F7+G7<=1048576", "영역 범위 초과"),
    ]
    # 모델 사양은 단일 조회 위치가 유효하지 않아도 별도로 검사한다.
    sh.write_formula("I8", "=" + status_formula(checks, READY), ui.calc, READY)
    position = status_formula([
        (integer("B11", "D11", "D11+F7+G7-1"), "Sector 확인"),
        (integer("C11", 1, "E7"), "Dataset 확인"),
    ], READY)
    sh.write_formula("G11", f'=IF(I8="{READY}",{position},I8)', ui.calc, READY)
    ui.flag(sh, "G11", '=G11<>"복사 가능"')
    sh.write_formula("E11", '=IF(G11="복사 가능",IF(B11<D11+F7,"Area1","Area2"),"")', ui.calc, "Area1")
    sh.write_formula("F11", '=IF(G11="복사 가능",(B11-D11)*4096+(C11-1)*D7,"")', ui.calc, 0)

    ui.section(sh, 13, "03   Area1 첫 Sector의 Dataset 1 기준 주소", [
        "ATS Step", "사용 (Y/N)", "항목", "기준 주소 (HEX)", "길이 (Byte)", "검사 결과"])
    ui.section(sh, 21, "04   주소와 복사용 API", [
        "ATS Activity", "읽기 주소", "High Word", "Low Word", "ModbusTCP_Write", ""])
    for index, name in enumerate(STEPS):
        r, out = index + 15, index + 23
        sh.set_row(r - 1, 20)
        sh.write(f"B{r}", index + 1, ui.calc)
        active = index < len(sample)
        addr, length = sample[index] if active else (None, None)
        sh.write_formula(f"C{r}", selected("E", index+1), ui.calc, "Y" if active else "N")
        sh.write(f"D{r}", name, ui.calc)
        sh.write_formula(f"E{r}", selected("F", index+1), ui.calc, f"0x{addr:06X}" if active else "")
        sh.write_formula(f"F{r}", selected("G", index+1), ui.calc, length if active else "")
        base = f'HEX2DEC(MID(E{r},3,8))'
        status = (f'=IFERROR(IF(C{r}="N","미사용",IF(C{r}<>"Y","오류  Y/N",'
                  f'IF(NOT({hex_valid(f"E{r}",8)}),"오류  주소",'
                  f'IF(NOT({integer(f"F{r}",1,SECTOR_SIZE)}),"오류  길이",'
                  f'IF(INT({base}/4096)<>D$11,"오류  첫 Sector",'
                  f'IF(MOD({base},4096)+F{r}>D$7,"오류  범위 초과","정상")))))),'
                  f'"오류  설정 확인")')
        sh.write_formula(f"G{r}", status, ui.calc, "정상" if active else "미사용")
        enabled = f'AND(G$11="복사 가능",G{r}="정상")'
        sh.set_row(out - 1, 32)
        sh.write(f"B{out}", f"ATS Activity{index+1}", ui.calc)
        address = f"{base}+F$11"
        sh.write_formula(f"C{out}", f'=IF({enabled},"0x"&DEC2HEX({address},IF({address}>16777215,8,6)),"")', ui.calc, f"0x{addr:06X}" if active else "")
        sh.write_formula(f"D{out}", f'=IF({enabled},"0x"&DEC2HEX(INT(({address})/65536)),"")', ui.calc, f"0x{addr >> 16:X}" if active else "")
        sh.write_formula(f"E{out}", f'=IF({enabled},"0x"&RIGHT(C{out},4),"")', ui.calc, f"0x{addr & 65535:04X}" if active else "")
        raw = f'"0x503 4 "&D{out}&" "&E{out}&" 0 "&F{r}'
        api = write_formula("B$7", "C$7", 6, raw)
        sh.merge_range(f"F{out}:G{out}", "", ui.copy)
        sh.write_formula(f"F{out}", f'=IF({enabled},{api},"")', ui.copy, read_flash(device, start, addr, length) if active else "")
    ui.flag(sh, "G15:G19", '=LEFT(G15,2)="오류"')
    add_tc_sheets(ui, device, start, first, sample)
    add_batch(ui, device, start, first, sample)
    add_address_map(ui, device, start, first, sample)
    add_configuration(ui, device, start, sample, first)
