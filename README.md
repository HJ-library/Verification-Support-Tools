# Verification Support Tools

Python으로 생성하는 두 개의 독립형 Excel 검증 도구다. Excel에서 파란 입력 셀을 수정하고 상태가 **복사 가능**이면 연녹색 셀을 복사해 TC에 값으로 붙여넣는다. API 문자열만 생성하며 장비로 전송하지 않는다.

[GitHub Releases](https://github.com/HJ-library/Verification-Support-Tools/releases)에서 필요한 `.xlsx` 파일을 내려받아 **Guide** 시트부터 확인한다. 두 파일은 각각 독립적으로 사용할 수 있다.

| 도구 | 사용할 수 있는 기능 | 출력 |
|---|---|---|
| [External Flash Support Tool](tools/external_flash/README.md) | 4개 진단 레벨별 설정, 전체 주소 목록, 단일 주소 계산, 단일 진단과 최대 64건의 일괄 TC | Address Map의 K~O열, Address Calculator의 F23~F27, TC Generator의 F13~Q22, Batch Generator의 F9~Q648 |
| [ModbusTCP Support Tool](tools/modbus_tcp/README.md) | 연속된 Raw 값으로 수량과 쓰기 문장 생성 | Write Generator의 B10 |

두 파일에는 가상 예시가 들어 있다. 사용하는 모델에 맞게 변경한 사본은 저장소 밖에서 관리한다. 사용 환경은 Excel 2021을 목표로 하며 VBA, 외부 통합 문서, Python 설치가 필요 없다. 수식은 자동 계산 상태에서 사용한다.

각 파일의 **Guide** 시트에는 입력 순서, 예시 결과, 오류 해결 방법이 있다. 왼쪽의 시트 이름을 클릭하면 해당 화면으로 이동한다. **History**에서 도구 버전과 설정 형식, 변경 영향을 확인할 수 있다.

## Windows 개발 환경

Python 3.12와 Git이 있는 저장소 루트에서 PowerShell로 실행한다. XlsxWriter는 수식, 보호된 입력 영역, 서식과 미리보기용 계산 결과를 함께 기록하는 빌드 의존성이다.

```powershell
python -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
.\.venv\Scripts\python.exe -m unittest discover -s tests -v
.\.venv\Scripts\python.exe -m vst.build
```

기본 출력은 매번 새로운 `dist/<UTC 시각>/` 폴더다. 개별 빌드에는 `--tool efst` 또는 `--tool mtst`를 사용한다. `--out`으로 지정하는 폴더는 새 경로여야 한다.

## 실제 Excel에서 검증

Windows용 데스크톱 Excel이 설치된 경우 아래 명령으로 직접 생성한 빌드를 검증할 수 있다. 스크립트는 새 Excel 인스턴스에서 파일 지문을 확인하고 읽기 전용으로 열어 입력을 바꿔 재계산한 뒤 저장하지 않고 닫는다. Excel 2021에서의 검증은 다른 버전의 결과와 구분한다.

```powershell
$build = Get-ChildItem -LiteralPath dist -Directory | Sort-Object Name -Descending | Select-Object -First 1
.\tests\check_excel.ps1 -Directory $build.FullName
```

버전과 변경 이력은 [버전 관리 규칙](VERSIONING.md) 및 [프로젝트 변경 이력](CHANGELOG.md)을 참조한다.
