# ACTIVE_WORK

## POLICY_ACK — ChatGPT logical orchestration — 2026-09-18

- Common baseline: `conanbke-ai/Tori_Common_Project@943b567e7740d72727c45ba4c03d267e99dc4596`
- tags: `AGENT_ORCHESTRATION,AI_SURFACE,CREDIT,DATA,ML,SOLAR_FORECAST_REALITY,DOCUMENTATION`
- result: `ADOPTED`
- Runtime model: ChatGPT logical roles; no Cursor/plugin installation required.
- Surface rule: Chat/connector first; Codex only for repository-local implementation/build/test; long training/Optuna on LOCAL_RUNTIME; Work only if an actual dashboard/browser interaction acceptance task requires it.
- Product source-of-truth remains this repository's current main code/config/docs and data manifests.

## Current canonical workstream

- Dataset admission/registry/Gold eligibility and generation-weather continuity
- Temporal split integrity and effective per-plant subset sufficiency
- XGBoost / CNN-BiLSTM / Hybrid experiment design and evaluation
- Operational forecast-reality validation
- Local GPU training and Optuna
- Documentation / experiment / portfolio consistency

## Guardrails

- No fixed start-year rule unless current data policy requires it.
- No Test-set tuning.
- No production day-ahead claim from unavailable future observations.
- No automatic equipment-failure attribution from public residuals alone.
- No destructive data/branch/deployment action without explicit approval.

### ORCHESTRATION_V3_ACK — 2026-09-18
- Common baseline: `conanbke-ai/Tori_Common_Project@943b567e7740d72727c45ba4c03d267e99dc4596`
- Added logical gates: Runtime Reliability / AI Output Evaluation.
- Trigger/regression policy: ADOPTED.
- Product runtime code unchanged by this ACK.

### ROUTING_REGRESSION_ACK — 2026-09-18
- Common baseline: `conanbke-ai/Tori_Common_Project@943b567e7740d72727c45ba4c03d267e99dc4596`
- Result: `ORCHESTRATION_REGRESSION_PASS` — 15/15 representative scenarios.
- No product runtime code changed by this ACK.

### PRODUCT_FLOW_QA_ACK — 2026-09-23
- Common baseline: `conanbke-ai/Tori_Common_Project@943b567e7740d72727c45ba4c03d267e99dc4596`
- Result: `ADOPTED`
- User-facing changes require PRE_IMPLEMENTATION_FLOW_QA and PRE_COMPLETION_FLOW_QA; implementation may be reordered/trimmed when the current journey is unnecessarily difficult or risky.
- Product runtime code unchanged by this ACK.

### PROFESSIONAL_QA_V5_ACK — 2026-09-23
- Common baseline: `conanbke-ai/Tori_Common_Project@943b567e7740d72727c45ba4c03d267e99dc4596`
- Result: `ADOPTED`
- Non-trivial feature lifecycle: QA PRECHECK -> implementation -> Functional/Regression -> selected specialist QA -> Accessibility/Compatibility/Visual as applicable -> regression -> QA exit -> Acceptance.
- User-facing flows keep mandatory Product Flow QA before implementation and completion.
- Product runtime code unchanged by this ACK.

## 2026-12-04 · 구조 분리와 남은 작업 인계

- **ESG-EA-STRUCTURE-SLICE-1 | MAIN_INTEGRATED / LOCAL_SYNC_PENDING** · 담당 E-A. [#8](https://github.com/conanbke-ai/ESG_Project1/pull/8) 최종 후보 `ffeef1e1f504244ec3bcab322e45b5a60de1cdd2`, 실제 main 병합 `065cbd79a2f9f91e686ea53fb898055f09911ee1`, 동일 트리 `3acbe0520969411c8d03f3219f36e18a73453bbf`. 발전소 메타데이터·아카이브 표준화·산출물 저장 구현을 옮겼고 기존 import 경로를 유지했다. 이 후보의 로컬 테스트 11건, 패키지 설치 및 CLI 도움말 호환을 확인했다. 실제 발전량 처리·학습·미래 기상 검증·배포는 `NOT_RUN`. 원본 Git 복구 확인과 로컬 작업본 동기화는 별개다.
- **E-A-ADMISSION-CALENDAR / E-A-MODEL-BENCHMARK | DEFERRED_AFTER_ARCHITECTURE** · [#2](https://github.com/conanbke-ai/ESG_Project1/pull/2) `refactor/project-structure-asos` @ `c22de305f95cc1e8dc5e55e1d1c88385c04626d4`. #8의 경로 이동은 재작업하지 않는다. #2의 데이터 편입·분할·입력 계약·모델 비교는 예측의 학습·평가 대상을 바꾸므로 분리한다. 구조 정리 후 입력·단위·가용 시점·분할 경계 근거가 고정되어야 재개한다. 과거 구조 검사 결과는 최신 통합·실측 검증을 대신하지 않는다.
## 2026-12-07 · 발전량 파일 점검 반영과 미래 기상 인계

- **E-B-GENERATION-READINESS-AUDIT | MAIN_INTEGRATED / LOCAL_SYNC_PENDING** · 담당 E-B, 원본 작성 계정 `conanbke-ai`. 원본 [#6](https://github.com/conanbke-ai/ESG_Project1/pull/6) `feat/esg-forecast-preflight-eb@255da9ff4605ee5eab00665128f11a73082f0471`에서 점검 도구와 전용 테스트를 분리해 [#14](https://github.com/conanbke-ai/ESG_Project1/pull/14)로 병합했다. 검증 후보 `04ee6ab2f89c6cac65bbab0df43182b78a6637b3`, 실제 main `134e1a48e854d4d56f9a39d06784db36e9a79e8b`, 동일 트리 `b95ed495f33232f2e5fbde93c408b37bb0639645`. `tools/audit_generation_readiness.py`, `tests/test_generation_readiness_audit.py`를 사용한다. 원본의 시간 범위·설비 식별 근거·용량 공란 및 충돌을 보고서로 확인하는 수동 점검이며, 발전량 입력이나 용량값은 변경하지 않는다. 합성 테스트 8건(기존 6건과 원본 보존·기존 보고서 보호 2건)이 통과했다. GitHub CI와 실제 발전량 파일 검증은 `NOT_RUN`. 원본 코드 복구 경로는 #6의 위 고정 커밋과 #14 병합 이력이며, 정식 로컬 반영은 구조 정리 완료 후 한 번만 진행한다.
- **E-B-FORECAST-PREFLIGHT | DEFERRED_AFTER_ARCHITECTURE** · 원본 [#6](https://github.com/conanbke-ai/ESG_Project1/pull/6)의 위 커밋에 미래 기상 입력 검증·예측 비교 도구와 전용 테스트가 남아 있다. `tools/validate_future_weather.py`, `tools/compare_future_weather_predictions.py`, `tests/test_future_weather_preflight.py`, `tests/test_future_weather_comparison.py`는 #14에 포함하지 않았다. 구조 정리 후 시점별로 실제 이용할 수 있었던 예보, 동일 평가 구간·관측키, 1/24/48/72시간 입력·결과 대응을 먼저 고정한다. 실제 학습·예측·평가는 사용자가 실행하며, 운영 또는 실데이터 검증은 `NOT_RUN`. 향후 용량 보완은 별도 개발로, 원본 값을 우선하고 공란만 동일 설비·호기·적용기간·단위가 확인된 목록으로 보완한다. 기존 값을 덮거나 소급 적용하지 않는다.
- 이미 병합된 [원본 복원 절차 #10](https://github.com/conanbke-ai/ESG_Project1/pull/10), [평가 지표 #11](https://github.com/conanbke-ai/ESG_Project1/pull/11), [발전량 공용 계약 #12](https://github.com/conanbke-ai/ESG_Project1/pull/12), [CSV 읽기 #13](https://github.com/conanbke-ai/ESG_Project1/pull/13)은 #2나 #6에서 다시 가져오지 않는다. 원본 데이터·가중치는 Git 제외와 기존 경로 보존 원칙을 유지한다. 복원 절차는 `docs/LOCAL_DATA_RESTORE.md`를 따른다.

## 2026-12-08 · 전처리·CSV·수집 보조 모듈 병합 기록

- **ESG-EA-STRUCTURE-SLICE-2 | MAIN_INTEGRATED / LOCAL_SYNC_PENDING** · 담당 E-A. [#16](https://github.com/conanbke-ai/ESG_Project1/pull/16)의 검증 후보 `680858b243336f44b680a9d89724fe4bb7eda853`, 실제 main 병합 `7123b32f2b1a2a89e7c7fc6371ccb2dfdb0be337`, 동일 트리 `468e48cf6245c62bf65f5c3d28d3f3777f705f55`. 수치 전처리·CSV 저장·다운로드 파일명·오류 보고서 구현을 옮겼고 기존 import 및 로깅 채널을 유지했다. 격리 체크아웃 테스트 46건과 하위 검사 4건 통과. GitHub CI, 실수집·학습·예측·배포는 `NOT_RUN`. 원본 [#2](https://github.com/conanbke-ai/ESG_Project1/pull/2)와 [#6](https://github.com/conanbke-ai/ESG_Project1/pull/6)의 같은 구현을 다시 이관하지 않는다. 발전량 품질 판정·데이터 편입·미래 기상·예측 범위는 기존 보류 상태를 유지한다.

## 2026-12-08 · HTML 보고서와 수집 결과 계약 병합 기록

- **ESG-EA-STRUCTURE-SLICE-3 | MAIN_INTEGRATED / LOCAL_SYNC_PENDING** · 담당 E-A. [#17](https://github.com/conanbke-ai/ESG_Project1/pull/17) 검증 후보 `e5a36b7aeaeb6cbe635898d91919491881abb403`, 실제 main 병합 `a921b95313f2809791feecf2381ce1743b5c6709`. 변경 파일 6개의 blob이 검증 후보와 동일하다. 기존 HTML 보고서의 출력과 수집 결과 계약을 유지하면서 구현 위치만 분리했다. 격리 테스트 29건 및 기존/후보 HTML 바이트 비교 6건 통과. CI·실수집·실제 학습·배포는 미실행. 원본 #2에서 동일 범위를 다시 이관하지 않으며 Windows 작업대장은 동기화하지 않았다.

## 2026-12-08 · 이상징후 이벤트와 정책 병합 기록

- **ESG-EA-STRUCTURE-SLICE-4 | MAIN_INTEGRATED / LOCAL_SYNC_PENDING** · 담당 E-A. [#18](https://github.com/conanbke-ai/ESG_Project1/pull/18) 검증 후보 `bba162f7f2f1848a6775465985fe94ee00193096`, 실제 main 병합 `5998174127dcfdee2a8d8b203396f5b80ab86148`. 변경 경로 여섯 개의 파일 내용이 검증 후보와 같다. 기존 이벤트 기록, 판정 기준 및 알림 소비자 호출을 유지했다. 테스트 4건과 JSONL·검증 목록 출력 동등성 3건 확인. 실제 알림 발송·운영 DB·CI·배포는 `NOT_RUN`. 원본 #2에서는 같은 코드 이동을 반복하지 않는다.

## 2026-12-08 · 모델·알림 설정 병합 및 원본 #2·#6 잔여 인계

- **ESG-EA-STRUCTURE-SLICE-5 | MAIN_INTEGRATED / LOCAL_SYNC_PENDING** · 담당 E-A. [#19](https://github.com/conanbke-ai/ESG_Project1/pull/19) 검증 후보 `ba85bd0aea9c7ff943f24a4bee231659a097aa12`, 실제 main 병합 `046ca06ed0d1b99c74c73632ada7803a97210629`, 동일 트리 `3acd851e85ffb3d51863fd82a56d9720efa43455`. `settings.py`, `notifications/config.py`의 기존 import를 유지하면서 구현을 `config_loader.py`, `notifications/notification_config.py`로 분리했다. 프로젝트 기준 모델 설정 경로와 알림 기본 발송 차단 등 합성 테스트 3건 통과. GitHub CI·실알림·운영 DB·배포 `NOT_RUN`.
- **태양광 #4 QA pilot · HOLD** · [태양광 #4](https://github.com/conanbke-ai/ESG_Project1/pull/4) HEAD `96728b0cd96b65b0307721993258b09d690f4c54`는 이전 버전의 검증기·회귀·파일럿 문서·제품 PR 워크플로를 담은 별도 초안이다. [태양광 #19](https://github.com/conanbke-ai/ESG_Project1/pull/19)는 모델·알림 설정 구현 분리를 병합했다. [공통 #19](https://github.com/conanbke-ai/Tori_Common_Project/pull/19)는 검증기와 회귀 테스트 두 파일을 공통 `main`에 병합했으며, [공통 원본 #5](https://github.com/conanbke-ai/Tori_Common_Project/pull/5)의 워크플로와 롤아웃 문서는 보류 중이다. 태양광 #4의 워크플로는 PR 경로 필터 없이 `qa/evidence/*.json` 전체를 검사하고, 증거 파일이 없으면 실패한다. 구조 정리 후 공통 본선과의 버전 차이, PR별 적용 범위, 기존 증거 이관을 검토한다. 정상 증거 통과와 필수 증거 누락 차단을 확인한 뒤 필수 체크 지정은 별도 승인을 받는다. 증거의 진위와 전문 검수 수행은 독립 근거로 확인한다.

### 원본 복구와 중복 방지

- 원본 작성 계정은 두 PR 모두 `conanbke-ai`. E-A [#2 원본 커밋](https://github.com/conanbke-ai/ESG_Project1/commit/c22de305f95cc1e8dc5e55e1d1c88385c04626d4) `refactor/project-structure-asos@c22de305f95cc1e8dc5e55e1d1c88385c04626d4`, E-B [#6 원본 커밋](https://github.com/conanbke-ai/ESG_Project1/commit/255da9ff4605ee5eab00665128f11a73082f0471) `feat/esg-forecast-preflight-eb@255da9ff4605ee5eab00665128f11a73082f0471`. 두 커밋의 Git 트리를 직접 조회했다. 두 PR 모두 초안 상태이며 원본 브랜치와 복구 경로를 유지한다. Windows 미커밋 변경·원본 데이터·가중치까지 복구 가능하다는 뜻은 아니다. 이 검수에서 로컬 보존·복원 실행은 `UNVERIFIED / NOT_RUN`.
- **#6 → #2 원본 보존** · [#6](https://github.com/conanbke-ai/ESG_Project1/pull/6) HEAD `255da9ff4605ee5eab00665128f11a73082f0471`의 대상 base ref `refactor/project-structure-asos`는 현재 [#2](https://github.com/conanbke-ai/ESG_Project1/pull/2) HEAD `c22de305f95cc1e8dc5e55e1d1c88385c04626d4`를 가리킨다. 두 HEAD는 공통 조상 `13c4c85ffe1c0421b4bb9b4bd32453863d08d76e` 이후 갈라졌다. #14에 반영된 점검 도구는 기존 기록을 따른다. 미래 기상·예측 잔여분의 독립 적용 기준과 복구 경로를 확보할 때까지 두 원본을 함께 보존한다. 재개 시 실제 가용 예보 시각, 동일 평가 키, 1/24/48/72시간 대응을 확인한다. Windows 미커밋 작업과 실데이터 복구는 `UNVERIFIED`다.
- #2의 기준 `12b1026f100ec56261442b363da192b5220a303e`, #6의 기준 `13c4c85ffe1c0421b4bb9b4bd32453863d08d76e` 각각에 대해 원본 diff를 재구성하고 위 main과 비교했다. #2 변경 기록 235개 중 새 경로의 내용이 동일한 항목 9개, 같은 경로에 있으나 내용이 다른 항목 43개, 원본의 새 경로가 main에 없는 항목 170개, 원본에서 지웠지만 main이 보존한 경로 13개다. 이는 기능 수나 미병합 수가 아니다. 이전 호환 경로와 통합본을 먼저 확인한다.
- #2·#6에서 이미 반영한 범위는 위 #8, #10~#14, #16~#19 기록을 따른다. 예: #6의 `tools/audit_generation_readiness.py`는 원본과 현재 main의 파일 내용이 동일하다. main의 전용 테스트에는 원본 바이트·공란 보존과 보고서 경로 덮어쓰기 방지 2건이 추가됐다. #6의 나머지 6개 변경 경로는 main에 없으며 미래 기상·예측 코드/테스트 4개와 원본 문서 2개다. 전체 색인을 덮어쓰지 않고 원본 문서를 근거로 참조한다.

### 남은 작업과 완료 기준

| ID / 상태 / 담당 | 현재 미반영 사유와 영향 | 재개 순서·완료 기준 |
| --- | --- | --- |
| `ESG-EA-STRUCTURE-REMAINDER` / `필수 구조 종료 · LOCAL_SYNC_PENDING` / E-A | 종료 기준 main `ac133d4f4478a0d89ef22b96cd83052544f07b3e`. #54까지 필수 구조 범위를 충족했다. 6개 저장소의 원본 PR 22건 중 태양광 #2·#6·#4·#46을 분류했으며, 추가 필수 소스 병합은 0건이다. 네 원본은 보존한다. | `E-A-ADMISSION-CALENDAR`에서 관측 출처·단위·설비/호기·가용 시각과 동결 평가 분할부터 확정한다. #46 공급 판본 순서와 #6 미래 기상은 근거 확보 전까지 보류한다. 로컬 main은 종료 기준의 조상이며 고유 main 커밋과 신규 추적 경로 충돌은 각각 0건이다. 원본 데이터·모델·동결 평가셋, 로컬 refs·미커밋 기록과 복구 근거를 보존한다. 정식 Windows 동기화는 별도 승인 후 진행한다. |
| `E-A-ADMISSION-CALENDAR` / `DEFERRED_AFTER_ARCHITECTURE` / E-A | #2의 `quality/generation_quality.py`는 단순 이동이 아니라 무한값 및 기상 결측·비정상값의 판정과 학습 대상에 영향을 준다. 새 ASOS 수집, 데이터 편입, 시계열 분할은 운영 입력과 학습 대상까지 바꾼다. | 구조 정리 후 첫 단계. 공급기관 원본·단위·설비/호기·적용일·자료 가용 시점 및 고정 분할을 확인한다. 원본 용량 우선, 공란만 확인된 설비 목록을 참조한다. 기존/신규 편입 행의 차이·사유와 미래값 누출 여부를 재현할 수 있어야 한다. |
| [#46](https://github.com/conanbke-ai/ESG_Project1/pull/46) / `HOLD` / E-A | HEAD `facdca60a8896f020d79bb2c124802513e4f9bfe`의 편입 완료 기록·증거 결합·전용 회귀를 원본에 함께 보존한다. 기존 합성 검수에서는 늦게 재등록된 구판이 신판을 밀어냈으며, 현재 초안에도 이 제약이 남아 있다. 실제 공급 순서와 운영 영향은 `UNVERIFIED`다. | 편입 완료 시각은 가용성을 판단하는 데 쓰고, 공급 판본의 선후·대체 관계는 별도 근거로 입증한다. 저장·소비 계약 승인과 공급 판본 근거 확보 후 재개한다. 신판 편입 뒤 구판이 재등록돼도 신판이 유지되고, 과거 기준 시점에는 당시 가용 판본만 선택돼야 완료다. |
| `E-A-MODEL-BENCHMARK` / `DEFERRED_AFTER_ARCHITECTURE` / E-A | #2의 `jobs/benchmark_job.py`, `evaluation/model_selection.py`, `config/experiments/optimized.json`은 구조 이동 외에 후보 학습·선택과 지표 표시를 바꾼다. | 데이터·시간 분할 확정 후 동일 발전소·예측 시점·목표 행으로 비교한다. 선택/보정과 미사용 최종 시험을 분리하고 결과·환경을 고정 SHA에 연결한다. #2의 제한 CPU 실측 이력은 `ec65b96ed868c494120297615b1bc4054b3efaab`에서만 유효하며 현재 main 실측 검증은 `NOT_RUN`. |
| `E-B-FORECAST-PREFLIGHT` / `DEFERRED_AFTER_ARCHITECTURE` / E-B | #6의 미래 기상 검증과 예측 비교는 공개 시각이 확인된 예보가 필요하다. #14 발전량 점검과 별개이며, 지금은 실예측 근거가 아니다. | 데이터 계약 확정 후 모의 검증부터 하고 실제 예보 가용 시점, 동일 관측 키, 1/24/48/72시간 대응을 확인한다. 이 검수의 실데이터·예측·학습은 `NOT_RUN`. |

- 원본 데이터나 가중치를 Git에 추가하지 않는다. 다음 경로 정리에서 변경이 필요한 경우에만 `docs/LOCAL_DATA_RESTORE.md`를 기준으로 원본을 보존한다. 구조 정리와 미커밋 대조가 끝난 뒤 확정 main을 Windows 정식 폴더에 한 번 반영하고, 프로그램이 원본을 읽는지 확인하기 전에는 기존 폴더·브랜치를 삭제하지 않는다.
