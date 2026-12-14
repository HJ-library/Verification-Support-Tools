from vst.excel import whole
from vst.modbus import MAX_WORDS, WORD, hex_valid, integer, write_api, write_formula


def build(ui):
    device, start = 1, 100
    sample = ["0x503", "4", "0x1", "0xE018", "0", "64"]
    sh = ui.sheet("Write Generator", [21, 22, 21, 19, 22, 25],
                  "Raw 값을 위에서부터 연속 입력하세요. 10진수 또는 0x로 시작하는 16진수를 사용합니다.")
    ui.section(sh, 5, "01   쓰기 설정", ["DeviceKey", "Start Address", "Quantity", "마지막 주소", "입력 한도", "상태"])
    sh.write_row("B7", [device, start], ui.edit)
    whole(sh, "B7:C7", 0, WORD - 1)
    sh.set_row(6, 22)
    end = 13 + MAX_WORDS
    sh.write_formula("D7", f"=COUNTA(D14:D{end})", ui.calc, len(sample))
    sh.write_formula("E7", '=IF(AND(D7>0,G7="복사 가능"),C7+D7-1,"")', ui.calc, start + len(sample) - 1)
    sh.write("F7", MAX_WORDS, ui.calc)
    status = (f'=IF(NOT({integer("B7",0,65535)}),"DeviceKey 확인",'
              f'IF(NOT({integer("C7",0,65535)}),"시작 주소 확인",'
              f'IF(D7=0,"Raw 입력 필요",IF(C7+D7>65536,"주소 초과",'
              f'IF(COUNTIF(G14:G{end},"오류*")>0,"Raw 오류 확인","복사 가능")))))')
    sh.write_formula("G7", status, ui.calc, "복사 가능")
    ui.flag(sh, "G7", '=G7<>"복사 가능"')

    sh.merge_range("B9:G9", "02   복사용 API", ui.band)
    sh.set_row(8, 21)
    sh.merge_range("B10:G10", "", ui.copy)
    api = write_formula("B7", "C7", "D7", f'_xlfn.TEXTJOIN(" ",TRUE,D14:D{end})')
    sh.write_formula("B10", f'=IF(G7="복사 가능",{api},"")', ui.copy, write_api(device, start, sample))
    # 120 × 6자리와 구분자까지 표시한다.
    sh.set_row(9, 144)
    ui.section(sh, 12, "03   Register별 Raw 입력", ["순번", "주소", "Raw 입력", "10진수", "16진수", "검사 결과"])
    sh.freeze_panes(13, 0)
    sh.repeat_rows(0, 12)
    sh.write_column("D14", sample, ui.text)
    for r in range(14, end + 1):
        sh.set_row(r - 1, 18)
        if r >= 14 + len(sample):
            sh.write_blank(f"D{r}", None, ui.text)
        sh.write(f"B{r}", r - 13, ui.calc)
        sh.write_formula(f"C{r}", f'=IF(AND({integer("C$7",0,65535)},C$7+B{r}<=65536),C$7+B{r}-1,"")', ui.calc, start + r - 14)
        raw = f"D{r}"
        decimal = (f'IFERROR(AND(LEN({raw})<=5,LEN({raw})>=1,VALUE({raw})<65536,'
                   f'VALUE({raw})>=0,TEXT(VALUE({raw}),REPT("0",LEN({raw})))={raw}&""),FALSE)')
        valid = f'OR({hex_valid(raw,4)},{decimal})'
        status = (f'=IF(ISBLANK({raw}),IF(B{r}<=D$7,"오류  누락",""),'
                  f'IF({valid},"정상","오류  16비트 값"))')
        filled = r - 14 < len(sample)
        number = int(sample[r - 14], 0) if filled else ""
        sh.write_formula(f"G{r}", status, ui.calc, "정상" if filled else "")
        sh.write_formula(f"E{r}", f'=IF(G{r}="정상",IF(LEFT({raw},2)="0x",HEX2DEC(MID({raw},3,4)),VALUE({raw})),"")', ui.calc, number)
        sh.write_formula(f"F{r}", f'=IF(G{r}="정상","0x"&DEC2HEX(E{r},4),"")', ui.calc, f"0x{number:04X}" if filled else "")
    ui.flag(sh, f"D14:G{end}", '=LEFT($G14,2)="오류"')
