# External Flash Support Tool 변경 이력

<!-- versions.toml에서 자동 생성 -->

## v0.1.0-dev (미배포)

- **추가** Sector와 Dataset으로 읽기 주소 계산 (모델별 기준 주소 설정 필요)
- **추가** 최대 5개 읽기 요청의 ATS Activity 생성 (사용할 단계만 활성화)
- **추가** 진단 발생 전후 10개 Dataset의 TC 생성 (기존 주소 계산기의 시작 위치 사용)
- **추가** 최대 20개 신호의 단계별 기대값 설정 (Signals 시트에서 신호와 기대값 확인)
- **변경** 4개 레벨의 사양과 읽기 설정 독립 관리 (기존 설정은 Configuration으로 이전)
- **추가** 전체 주소 조회, 필터 및 단계별 API 복사 (한 페이지당 최대 512개 Dataset 표시)
