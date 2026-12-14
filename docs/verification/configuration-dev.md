# 진단 레벨별 설정 검증

기준 커밋 c0ffe80에 EFST 설정 형식 1.2 변경을 적용했다. 2026-12-15에 Python 3.12.10, XlsxWriter 3.2.9, Windows Microsoft 365 Excel 16.0 빌드 20625에서 검증했다.

- `python -m unittest discover -s tests` 11개 통과
- `python -m vst.build --out .local/config1` 및 `tests/check_excel.ps1 -Directory .local/config1` 실행 결과 두 도구 합계 106개 통과
- Alarm과 Warning을 왕복 선택해 서로 다른 기준 주소와 길이가 복원되는지 검사했다. 미설정 Fault1, 잘못된 레벨, 사양 삭제 시 출력이 차단되는지 확인했다. Fault2에 설정을 채운 뒤 단일 진단 TC를 재검증했다.
- 이전 계산기 입력값을 새 설정 셀로 옮겨 기존 예시와 주소 경계, 잘못된 입력, 단계별 읽기 결과가 일치하는지 확인했다. Excel 인쇄 결과에서 설정 4종과 영역 요약이 한 페이지에 표시됐다.

중간 검증본의 EFST SHA-256은 `8f4b48bef56bd664c6b3a30d3bf81d8679cbb9a185ef6b2e0fcf0db92a998b02`다. 실장비, 실제 사내 모델 파일과 Excel 2021 설치본은 사용하지 않았다.
