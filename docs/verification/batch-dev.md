# 일괄 TC 생성 검증

2026-12-15에 Guide 추가 후 EFST v0.1.0-dev 설정 형식 1.3을 검증했다.

- Python 3.12.10과 XlsxWriter 3.2.9로 `python -m unittest discover -s tests` 16개를 통과했다. 640행의 수식과 복사 열, 예시 주소와 검증 문장을 확인했다.
- `python -m vst.build --out .local/b2` 실행 후 `tests/check_excel.ps1 -Directory .local/b2`로 Microsoft 365 Excel 16.0 빌드 20625에서 두 도구의 검사 192개를 통과했다.
- 서로 다른 두 진단과 건별 추가 신호, 빈칸과 0, 중복과 누락, 단계 비활성화, 건수 축소, 범위 양 끝과 역순, 0초와 +5초 경계, Area 전환과 첫 덮어쓰기, 64건과 상한 초과를 확인했다.
- Excel에서 인쇄한 기본 예시에서 일괄 결과의 시간과 주소, 0초 강조, 10행 단위 구분과 Guide를 확인했다.

중간 검증본 EFST SHA-256은 `1adb5e844407c5e33a7ad792f8df0959ace3141373fc27f5e93024318c3785f6`이다. Excel 2021 설치본과 사내 양식, 장비 연동은 검증하지 않았다.
