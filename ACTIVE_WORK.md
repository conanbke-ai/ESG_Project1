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
