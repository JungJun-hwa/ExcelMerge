# ExcelMerge 인수인계 문서 (HANDOFF)

작성일: 2026-12-12
목적: 데스크톱 환경에서 분석·수정한 ExcelMerge 최신 상태를 노트북 환경의 Hermes(메스)에게 전달

## 1. 현재 상태 요약

- 저장소: `https://github.com/JungJun-hwa/ExcelMerge.git` (브랜치: `main`)
- 직전 커밋: `294830a` (2026-08-22) — 이번 반영본은 2026-12-12 기준 최신 상태
- 핵심 소스 반영 완료 (원본은 `.bak_20261212`로 로컬 백업):
  - `excelmerge_core.py`: `excelmerge_core_new.py`와 동일(바이트 일치). 대용량 고속 스캔·최적화·폴백 보강 버전 반영 완료.
  - `ExcelMerge_main.py`: 최신 UI/동작 수정본 반영 완료 (`ExcelMerge_main_new.py`와는 일부 차이 있음).
- 테스트 환경: Windows venv `.venv312/Scripts/python.exe` (Python 3.12, `unittest` 사용, `pytest` 미설치).
- 주의: `test_data/`, `outputs/`, `취합폴더/`, `.venv312/`, `.tmp_spreadsheet_build/`, `*.bak_*`는 용량 및 로컬 전용 파일이므로 Git 추적에서 제외하는 것을 권장.

## 2. 참고할 최신 분석 문서

- `ExcelMerge_2차_분석리포트.pdf` (2026-12-11): CODEX·AGY 1차 독립 분석 및 2차 상호 교차 검증 종합 보고서
- `ExcelMerge_속도최적화_완료리포트.pdf` (2026-12-12): 대용량(30만 행 x 10열 x 3파일) 최적화 결과 및 잔여 비표준 XML 특이 케이스
- `ExcelMerge_UI_단순화_설계원칙.pdf` (2026-12-12): UI 단순화 설계 원칙 (스캔/이미지 기반 3페이지 PDF라 텍스트 추출 시 OCR 또는 직접 열람 필요)
- `ExcelMerge_소스_분석_리포트.txt` / `ExcelMerge_개선사항.txt` / `개발명세서_코덱스.txt` / `화면디자인예.png`
- `AGENTS.md`: 프로젝트 수정 절차(Context7/Microsoft Learn MCP 활용, 분석→영향범위→구현→테스트→회귀→문서화→판정)

## 3. 2차 분석리포트 핵심 결과 (정적 교차 검증 기준)

최종 확정: 오류/버그 16건(High 5, Medium 7, Low 4) / 개선점 13건(High 1, Medium 10, Low 2).

### High 오류/버그 (5건)
1. `[C-ERR-01]` `.xls` COM 변환 시 `AutomationSecurity` 및 `EnableEvents=False` 설정 누락
2. `[C-ERR-02]` 상하 병합 시 기존 `출처파일명` 열 덮어쓰기 및 `template_data_columns` 계산 결함
3. `[C-ERR-03 / A-ERR-03]` 헤더 중간 빈 셀 및 복수 빈 헤더 미검출로 검증/병합 실패
4. `[C-ERR-06]` 상하 병합 시 열별 단일 표시 형식 강제로 값 의미 왜곡 (예: `0%` 혼재 시 숫자 `10` → `1000%`)
5. `[C-ERR-10]` `tests/test_excelmerge_core.py` 기대값과 현재 구현 불일치 3건

### Medium 오류/버그 (7건)
- `[C-ERR-04]` 빈 문자열 반환 정상 수식을 미계산 수식으로 오판정
- `[C-ERR-05]` 오류 파일의 키가 `written_sources`에 등록돼 정상 파일까지 중복 오류로 오염
- `[C-ERR-07]` 병합 확인 창 이후 파일 변경 재확인 부재 (TOCTOU)
- `[C-ERR-08 / A-ERR-04]` 폴더 새로 고침 시 `base_combo` 원본 파일 목록 미갱신
- `[C-ERR-09 / A-ERR-01]` 작업 중 창 닫기 동의 시 종료 대기 플래그 누락으로 미종료
- `[A-ERR-02]` 취소 버튼(`btn_cancel`) 미배치 및 숨김 상태
- `[A-ERR-06]` 숫자형(`int`/`float`) 및 `ExcelCellError` 비교 불일치

### 주요 개선점
- High: 실패·경계·UI 회귀 테스트 확충 (`tests/test_excelmerge_core.py`)
- Medium: 자동 키 추천 조기 종료, 취소 응답성/진행 신호 쓰로틀링, Excel 행/열 한계 사전 검증, 코어-Qt 의존성 분리, 빌드 버전 단일 원천화(SSOT), 보조 시트 수식/서식 규칙 계약 정비 등

참고: 위 리포트는 2026-12-11 정적 분석 기준이며, 이후 2026-12-12 반영된 `excelmerge_core.py` / `ExcelMerge_main.py`에서 이미 수정된 항목이 있는지 코드 및 테스트로 재확인이 필요합니다.

## 4. 속도 최적화 완료 결과 (2026-12-12)

검증 기준: 30만 행 x 10열 x 3개 파일 (`test_data/pc_001~003.xlsx`)

| 측정 구간 | 최적화 전 | 최적화 후 | 단축률 |
|---|---:|---:|---|
| 기준 파일 분석 (`inspect_base`) | 64.70초 | 9.36초 | 약 85.5% 단축 |
| 3개 파일 검증 (`validate`) | 50.32초 (체감 73초) | 20.62초 | 59.0% 단축 |
| 전체 합계 | 115.02초 | 29.99초 | 약 73.9% 단축 |

주요 기법:
- `_try_fast_scan_worksheet`: 수식/오류셀/병합셀 없는 밀집 시트 대상 256KB 청크 바이트 스캔
- `_read_raw_sheet_uncached`: `pd.read_excel(..., engine='calamine', dtype=object, na_filter=False)` 유지로 타입 동등성 보존, 캐시 확대
- `ValidationWorker._validate`: 제출 파일 `ThreadPoolExecutor`(최대 4스레드) 병렬 프리로드, 중복 판정은 순차 처리
- `active_row_mask`, `load_sheet`: pandas 벡터 연산 전환

잔여 특이 케이스 (비표준 XML):
- 행 `r` 속성 생략 시트, `t='&#101;'` 문자 엔티티 표기, 256KB 초과 공백 오류 속성, 서식 전용 행 포함 시 정밀 스캔과 차이 가능

테스트 결과 (`tests/test_excelmerge_core_new.py`): 44개 중 43개 통과, 1개 스킵(로컬 Excel 미설치)

## 5. 미완료 작업 (노트북 메스 다음 할 일)

1. 대용량 병합 결과 무결성 검증 (최우선 미완료):
   - `test_data/`의 `pc_001.xlsx`, `pc_002.xlsx`, `pc_003.xlsx` 병합 결과 `(취합)pc_001-기준.xlsx`(약 40MB) 데이터 유실·왜곡 여부 검증
   - 참고: Git에서 대용량 `test_data/`를 제외한 경우, 노트북으로 별도 복사하거나 동일 테스트 데이터를 생성해 검증
2. Windows `.venv312` 환경에서 테스트 실행 및 재확인:
   - `tests/test_excelmerge_core_new.py` 및 `tests/test_excelmerge_core.py` 실행
   - 2차 분석리포트 `C-ERR-10` 등 기존 테스트 기대값 불일치 여부 확인
3. 2차 분석리포트 잔여 이슈(High/Medium) 반영 여부 대조 및 우선순위 수정 계획 수립
4. `ExcelMerge_UI_단순화_설계원칙.pdf` 및 `화면디자인예.png` 확인 후 UI 개선 방향 검토

## 6. 협업 방식 메모

- 사용자는 Hermes(메스)가 PM(총괄 관리자)으로서 Codex / Antigravity에 구현·분석을 위임하고, 결과를 독립 검증하는 방식을 선호함.
- 직접 코드 수정이나 Git 푸시 등 외부 반영 전에는 사용자 허락을 구할 것.
