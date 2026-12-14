# External Flash Support Tool

## Address Calculator 사용법

1. B7~G7에서 DeviceKey, 시작 Register, Dataset 크기(Byte), Sector당 Dataset 개수와 두 Area의 Sector 개수를 설정한다. 시작 Register는 ModbusTCP 쓰기 대상이다.
2. 15~19행에서 사용할 단계에 Y를 지정한다. E열에는 **Area1 첫 Sector의 Dataset 1에서 해당 항목을 실제로 읽기 시작하는 주소**를 0x로 시작하는 16진수로 입력한다. F열에는 읽기 길이(Byte)를 입력한다. Flag 기본 길이는 64, Total Count 기본 길이는 12다.
3. B11에 절대 Sector 번호, C11에 1부터 시작하는 Dataset 번호를 입력한다. G11이 복사 가능일 때 F23~F27에서 활성 단계의 문장을 복사한다.
4. 개별 진단 Count가 기존 읽기 범위에 없으면 추가 단계에 해당 항목의 기준 주소와 길이를 등록한다. 비활성 단계는 출력이 비어 있다.

## 계산 규칙

- Sector는 0부터 시작하고 크기는 4096 Byte다. 첫 활성 단계의 기준 주소를 4096으로 나눈 몫이 첫 Sector다. 모든 활성 주소는 동일한 첫 Sector에 있어야 한다.
- 증가량은 `(Sector - 첫 Sector) × 4096 + (Dataset - 1) × Dataset 크기`다. 각 기준 주소에 같은 증가량을 더한다. 이미 기준 주소에 포함된 항목 위치를 다시 더하지 않는다.
- 이 개발판은 Dataset이 Sector 시작부터 같은 간격으로 배치되고 읽기 범위가 한 Dataset 안에 들어가는 모델을 지원한다. Area2는 Area1 직후에 시작한다.
- 32비트 주소를 상위와 하위 16비트 순으로 분리한다. 명령은 `0x503 4 AddressHigh AddressLow LengthHigh LengthLow`이며 6개 Register를 사용한다. 첫 개발판에서 길이는 한 Dataset 이내이므로 상위 Word는 0이다.
- 예시값은 가상 모델이다. Sector 32와 Dataset 1을 입력하면 Flag 주소는 `0x020018`이며 상위 Word는 `0x2`, 하위 Word는 `0x0018`이다.

## 후속 구현 범위

- 모델별 Excel 사본 하나에서 Alarm, Warning, Fault1, Fault2의 사양을 독립적으로 설정한다. 각 레벨의 Area1을 먼저 채운 뒤 Area2에서만 처음으로 순환한다. 저장 위치와 누적 Count를 독립적으로 관리한다.
- TC Generator는 진단 1회당 -4초부터 +5초까지 10개 Dataset을 사용한다. 진단 전은 None과 Flag 0, 0초부터 진단명과 Flag 1이다. 해당 레벨의 Total Count가 0초에 증가한다. 기대값은 초기값 0에서 사용자가 조정할 수 있다.
- TC 열은 Time, Area, Sector, Dataset, Activity, Expected Output 순이며 ATS Activity1과 ATS Evaluation1부터 5까지 쌍으로 이어진다. 문구는 Defect를 사용한다. 전체 20개 Signal의 단계, 사용 여부, 발생 전후 기대값을 지정한다.
- Batch Generator는 여러 진단 및 지정 범위를 처리한다. 진단 순서와 개별 Count는 사용자가 지정한다. 최초 덮어쓰기와 그 직전, Area 전환을 검증한다.
- 별도 Configuration, Address Map, Guide 시트를 추가한다. 한 Area의 Dataset 수가 10의 배수가 아닐 때의 남은 공간 처리 방식은 일괄 생성 구현 전에 확인한다.
