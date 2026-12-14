"""각 도구에서 독립적으로 열람할 수 있는 사용법과 문제 해결 안내."""

FLASH = [
    ("01   모델과 읽기 위치", [
        ("Configuration", "B7:C7, 11~14행", "파일을 모델별로 복사하세요. DeviceKey와 시작 Register를 입력한 뒤 레벨별 Dataset 크기와 개수, 두 Area의 Sector 수를 등록하세요."),
        ("Configuration", "18~37행", "사용할 단계만 Y로 두세요. Area1 첫 Sector의 Dataset 1 안에서 실제로 읽을 0x 주소와 Byte 길이를 넣으세요. Flag와 Count가 멀리 떨어져 있으면 단계를 나누세요."),
        ("TC Generator", "B7, F7, G7", "레벨과 진단명, 발생 직전의 누적 Count를 입력하세요. 레벨을 바꾼 뒤에는 시작 위치와 직접 등록한 신호도 확인하세요."),
        ("Address Calculator", "B11:C11", "진단 발생 4초 전의 Sector와 Dataset을 지정하세요. Dataset 번호는 1부터 시작합니다. 단일 요청은 F23~F27에서 복사하세요."),
    ]),
    ("02   진단 한 건 검증", [
        ("Signals", "7~27행", "신호별로 단계 번호와 발생 전후 값을 입력하세요. 8행은 레벨별 Count에 연동됩니다. 최대 20개까지 사용할 수 있습니다."),
        ("TC Generator", "B9, F13:Q22", "복사 가능이면 F13부터 마지막 활성 단계의 Evaluation 열 22행까지 값으로 붙여넣으세요. 노란색 0초 행부터 진단명과 증가한 Count가 표시됩니다."),
        ("Address Map", "F7, 12행 필터", "페이지당 최대 512개 Dataset을 표시합니다. 레벨이나 페이지를 바꾸기 전에 필터를 해제하세요. 주소는 F~J열, API는 K~O열에 있습니다."),
    ]),
    ("03   일괄 생성", [
        ("Batch Setup", "7행, 13~76행", "진단 여러 건은 시작 위치와 건수, 범위 모드는 시작과 끝을 지정하세요. 진단 순서대로 이름, 발생 전 Count, 첫 Flag 신호명을 채우세요."),
        ("Batch Signals", "진단 순번 필터", "같은 단계의 공통 신호를 건별로 바꿉니다. E~G열에서 필요한 값만 바꾸고 H~K열의 적용 결과를 확인하세요."),
        ("Batch Generator", "B5, F9:Q648", "복사 가능일 때 표시된 행 수만큼 복사하세요. 주소는 순환하며 덮어쓰기 전후의 행이 모두 남습니다. 마지막으로 저장된 값은 뒤쪽 행입니다."),
    ]),
    ("04   결과 확인과 문제 해결", [
        ("Address Calculator", "가상 모델 예시", "기본 Alarm에서 Sector 32와 Dataset 1을 선택하면 첫 주소는 0x020018입니다. 상위 Word는 0x2, 하위 Word는 0x0018입니다."),
        ("Configuration", "영역 경계", "Area1 다음은 Area2이며 이후에는 Area2만 순환합니다. 10개 단위로 나누어지지 않는 영역의 끝을 넘으면 저장 규칙을 확인하세요."),
        ("Signals", "신호 오류", "활성 단계에 신호가 없거나 같은 단계에 중복 신호가 있으면 출력이 비워집니다. G열 오류를 수정하고 30~34행에서 연결 상태를 확인하세요."),
    ]),
]

MODBUS = [
    ("01   쓰기 요청 만들기", [
        ("Write Generator", "B7:C7", "DeviceKey와 시작 Register 주소를 0~65535 사이의 정수로 입력하세요. 장비가 허용하는 주소와 요청 크기는 모델 사양에서 확인하세요."),
        ("Write Generator", "D14:D133", "한 행에 하나씩 최대 120개를 연속으로 입력하세요. 기존 예시보다 짧으면 남은 예시도 지우세요. 숫자 0도 한 개로 계산합니다."),
        ("Write Generator", "D7:E7, E열과 F열", "Quantity와 마지막 주소를 확인하세요. 각 Raw 값은 부호 없는 16비트 정수이며 E열은 10진수, F열은 16진수입니다."),
        ("Write Generator", "G7, B10", "복사 가능이면 B10을 복사해 TC에 값으로 붙여넣으세요. Quantity는 Register 개수입니다. 명령에 포함한 Byte 길이와 구분하세요."),
    ]),
    ("02   예시로 확인하기", [
        ("Write Generator", "예시 입력", "DeviceKey를 1, 시작 주소를 100으로 지정하세요. D14부터 0x0010, 0, 25를 한 행에 하나씩 입력하고 나머지 Raw 값을 지우세요."),
        ("Write Generator", "예시 결과", "Quantity는 3, 마지막 주소는 102입니다. API의 둘째 줄은 아래와 같습니다.\n1,100,3,0x0010 0 25;"),
    ]),
    ("03   오류 해결", [
        ("Write Generator", "누락 또는 주소 초과", "빈칸이 있으면 G열에서 누락된 행을 확인하세요. 마지막 주소가 65535를 넘으면 시작 주소와 입력 개수를 확인하세요."),
        ("Write Generator", "16비트 값 오류", "0~65535 범위의 10진수 또는 0x로 시작하는 1~4자리 16진수를 사용하세요. 공백, 음수, 소수와 구분자는 입력할 수 없습니다."),
    ]),
]


def add_guide(ui, key):
    sections = FLASH if key == "efst" else MODBUS
    sh = ui.sheet("Guide", [27, 24, 88], "시트 이름을 누르면 해당 화면으로 이동합니다. 예시는 가상 데이터이며 장비로 전송되지 않습니다.")
    sh.fit_to_pages(1, 1)
    link = ui.book.add_format({"font_name": "Malgun Gothic", "font_size": 10,
                              "font_color": "#125891", "underline": 1, "valign": "vcenter"})
    row = 5
    for title, lines in sections:
        ui.section(sh, row, title, ["시트로 이동", "위치 또는 상황", "사용 방법"])
        row += 2
        for tab, location, text in lines:
            sh.set_row(row - 1, 48)
            sh.write_url(f"B{row}", f"internal:'{tab}'!B2", link, tab)
            sh.write(f"C{row}", location, ui.header)
            sh.write(f"D{row}", text, ui.wrap)
            row += 1
        sh.set_row(row - 1, 7)
        row += 1
    sh.write_url(f"B{row}", "internal:'History'!B2", link, "History")
    sh.merge_range(f"C{row}:D{row}", "버전과 변경 이력은 History에서 확인하세요. 모델별 설정을 입력한 사본은 별도로 보관하세요.", ui.note)
    sh.set_row(row - 1, 25)
