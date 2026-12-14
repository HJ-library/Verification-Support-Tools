# External Flash Support Tool

## 진단 한 건의 TC 만들기

1. `Configuration`에 각 레벨의 사양을 한 번 등록하고 `TC Generator` B7에서 Alarm, Warning, Fault1, Fault2 중 하나를 선택한다. 레벨을 전환하면 사양, 읽기 단계와 자동 Count 신호명이 바뀐다. 진단명과 직접 지정한 신호 및 기대값은 공통이므로 전환할 때 확인한다.
2. `Address Calculator` B11과 C11에 **진단 발생 4초 전**의 첫 Sector와 Dataset을 입력한다. 위치는 레벨 전환 후에도 유지되며 선택 영역을 벗어나면 출력을 중단한다. `TC Generator` F7에 진단명, G7에 발생 직전의 누적 Count를 입력한다. 기본은 0이다.
3. `Signals`에서 각 행의 사용 여부, ATS 단계 번호, 신호명, 발생 전후 기대값을 지정한다. 7행의 Demo_Flag는 예시이므로 교체한다. 8행은 선택한 레벨의 Total Count를 자동 연결한다. 개별 진단 Count나 다른 레벨의 Count는 사용자 지정 행에 직접 입력한다.
4. `TC Generator` B9가 **복사 가능**이면 F13부터 마지막 활성 단계의 Evaluation 열 22행까지 복사한다. 1단계와 2단계만 쓰면 F13:K22다. 대상 TC에는 값으로 붙여넣는다. 확인용 B:E 열은 시간, Area, Sector, Dataset이다.

시간은 -4초부터 +5초까지다. 노란색 0초 행부터 Diagnostics가 None에서 입력한 진단명으로 바뀌고 해당 레벨의 Count가 1 증가한다. Signal별로는 0초부터 발생 후 값을 쓴다. Flag의 기본 전후 값은 0과 1이다.

### 신호 연결과 오류 처리

- 같은 단계의 신호는 위에서 아래 순서대로 줄바꿈한다. 한 단계에 20개까지 몰아서 지정할 수 있다. 전체 활성 신호 합계는 최대 20개다. 8행을 N으로 바꾸면 20개 모두 직접 지정할 수 있다.
- 신호명은 공백, 쉼표, 세미콜론, 등호, 제어문자가 없는 최대 255자 텍스트로 입력한다. 기대값은 0~4294967295 정수다. 0은 유효한 값이고 빈칸은 오류다.
- 같은 단계의 중복 신호, 활성 단계의 검증 신호 누락, 선택 레벨 Count의 불일치가 있으면 10행 출력을 보류한다. 사용하지 않는 단계의 열은 빈칸으로 유지한다. 신호가 많으면 13~22행을 선택해 행 높이를 자동 맞춤하고 필요에 따라 열 너비를 늘린다.
- 개별 Count가 별도 읽기 주소에 있으면 Address Calculator에서 추가 단계를 켜고 해당 단계에 신호를 연결한다. 실제 주소에 들어 있는 신호의 종류는 장비 사양으로 확인해야 한다.

### 영역 경계

Sector의 마지막 Dataset 다음은 다음 Sector의 Dataset 1이다. Area1 끝에서 Area2로 넘어가며, Area2 끝에서는 Area2 처음으로 돌아온다. 해당 Area의 용량이 10개 단위로 나누어지지 않고 **이번 10행이 그 끝을 넘는 경우**에는 잔여 공간의 처리 규칙을 확정할 때까지 출력을 중단한다. 한 영역 안에 모두 들어가는 10행은 생성할 수 있다.

### 이전 설정 가져오기

설정 형식 1.0 또는 1.1에서 1.2로 옮길 때는 기존 파일을 보관하고 다음 표에 따라 새 사본에 **값만** 붙여넣는다. 첫 읽기 주소와 API를 대조한다. 1.1의 TC Generator와 Signals 입력 셀 위치는 그대로다.

| 이전 Address Calculator | 새 위치 (Alarm 기준) |
|---|---|
| B7:C7 | Configuration B7:C7 |
| D7:G7 | Configuration C11:F11 |
| C15:C19 | Configuration E18:E22 |
| E15:F19 | Configuration F18:G22 |
| B11:C11 | Address Calculator B11:C11 |

## Configuration 사용법

모델마다 파일을 복사한다. B7과 C7은 공통 DeviceKey와 ModbusTCP 시작 Register다. D7과 E7은 선택 사항인 모델명과 소프트웨어 버전이다. 해당 레벨의 메모리 사양과 ATS 단계별 입력을 채운다.

| 레벨 | Dataset 크기, Sector당 개수, 두 Area의 Sector 수 | 사용 여부, 기준 주소, 읽기 길이 |
|---|---|---|
| Alarm | C11:F11 | E18:G22 |
| Warning | C12:F12 | E23:G27 |
| Fault1 | C13:F13 | E28:G32 |
| Fault2 | C14:F14 | E33:G37 |

각 단계의 E열에 Y 또는 N, F열에 Area1 첫 Sector의 첫 Dataset에서 실제로 읽기 시작하는 0x 주소, G열에 Byte 길이를 입력한다. Flag와 Total Count의 기본 길이는 각각 64와 12다. 범위가 떨어진 추가 신호에는 별도 단계를 지정한다. 선택한 레벨의 상태는 G7, 영역 범위와 전체 10초 기록 수 및 잔여 Dataset은 41~42행에서 확인한다. Alarm 이외의 레벨은 미설정 상태로 시작한다.

## Address Calculator 사용법

1. 7행에서 선택 레벨의 설정을 확인한다.
2. 15~19행에서 활성 단계의 기준 주소와 읽기 길이를 확인한다. 설정 변경은 Configuration에서 한다.
3. B11에 절대 Sector 번호, C11에 1부터 시작하는 Dataset 번호를 입력한다. G11이 복사 가능일 때 F23~F27에서 활성 단계의 문장을 복사한다.
4. 개별 진단 Count가 기존 읽기 범위에 없으면 추가 단계에 해당 항목의 기준 주소와 길이를 등록한다. 비활성 단계는 출력이 비어 있다.

## 계산 규칙

- Sector는 0부터 시작하고 크기는 4096 Byte다. 첫 활성 단계의 기준 주소를 4096으로 나눈 몫이 첫 Sector다. 모든 활성 주소는 동일한 첫 Sector에 있어야 한다.
- 증가량은 `(Sector - 첫 Sector) × 4096 + (Dataset - 1) × Dataset 크기`다. 각 기준 주소에 같은 증가량을 더한다. 이미 기준 주소에 포함된 항목 위치를 다시 더하지 않는다.
- 이 개발판은 Dataset이 Sector 시작부터 같은 간격으로 배치되고 읽기 범위가 한 Dataset 안에 들어가는 모델을 지원한다. Area2는 Area1 직후에 시작한다.
- 32비트 주소를 상위와 하위 16비트 순으로 분리한다. 명령은 `0x503 4 AddressHigh AddressLow LengthHigh LengthLow`이며 6개 Register를 사용한다. 첫 개발판에서 길이는 한 Dataset 이내이므로 상위 Word는 0이다.
- 예시값은 가상 모델이다. Sector 32와 Dataset 1을 입력하면 Flag 주소는 `0x020018`이며 상위 Word는 `0x2`, 하위 Word는 `0x0018`이다.

## 후속 구현 범위

- Batch Generator는 여러 진단 및 지정 범위를 처리한다. 진단 순서와 개별 Count는 사용자가 지정한다. 최초 덮어쓰기와 그 직전, Area 전환을 검증한다.
- Address Map, Guide 시트를 추가한다. 한 Area의 Dataset 수가 10의 배수가 아닐 때의 남은 공간 처리 방식은 일괄 생성 구현 전에 확인한다.
