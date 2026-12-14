"""도구 공통 ModbusTCP 문자열 및 입력 규칙. 실제 통신은 하지 않는다."""
import re

WORD = 1 << 16
MAX_WORDS = 120


def token(value):
    if type(value) is int:
        value = str(value)
    if not isinstance(value, str) or not re.fullmatch(r"(?:0[xX][0-9a-fA-F]{1,4}|[0-9]{1,5})", value):
        raise ValueError("Raw 값은 10진수 또는 0x로 시작하는 16진수여야 합니다.")
    if int(value, 16 if value.lower().startswith("0x") else 10) >= WORD:
        raise ValueError("16비트 범위를 초과했습니다.")
    return value


def write_api(device, start, words):
    data = [token(value) for value in words]
    if type(device) is not int or not 0 <= device < WORD:
        raise ValueError("DeviceKey 범위 오류")
    if type(start) is not int or start < 0 or start + len(data) > WORD:
        raise ValueError("Register 범위 오류")
    if not 1 <= len(data) <= MAX_WORDS:
        raise ValueError("Raw 수량 오류")
    return f"ModbusTCP_Write:\n{device},{start},{len(data)},{' '.join(data)};"


def read_flash(device, start, address, length):
    if any(type(n) is not int for n in (address, length)) or address < 0 or length < 1:
        raise ValueError("읽기 주소 또는 길이 오류")
    if length >= WORD**2 or address + length > WORD**2:
        raise ValueError("32비트 범위 초과")
    high, low = divmod(address, WORD)
    return write_api(device, start, ["0x503", 4, f"0x{high:X}", f"0x{low:04X}", *divmod(length, WORD)])


def integer(cell, low, high):
    """붙여넣기로 유효성 검사를 통과한 값도 수식에서 다시 검사한다."""
    return (f'IFERROR(AND(COUNT({cell})=1,{cell}=INT({cell}),'
            f'{cell}>={low},{cell}<={high}),FALSE)')


def hex_valid(cell, digits):
    # HEX2DEC이 허용하는 부호나 공백도 재인코딩 후 원문과 비교해 배제한다.
    body = f'MID({cell},3,{digits})'
    return (f'IFERROR(AND(LEFT({cell},2)="0x",LEN({cell})>=3,LEN({cell})<={digits+2},'
            f'DEC2HEX(HEX2DEC({body}),LEN({cell})-2)={body}),FALSE)')


def write_formula(device, start, quantity, raw):
    return f'"ModbusTCP_Write:"&CHAR(10)&{device}&","&{start}&","&{quantity}&","&{raw}&";"'
