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
- **E-B-GENERATION-READINESS-AUDIT | VERIFIED_SLICE / NOT_INTEGRATED** · [#6](https://github.com/conanbke-ai/ESG_Project1/pull/6) `feat/esg-forecast-preflight-eb` @ `255da9ff4605ee5eab00665128f11a73082f0471`; 이 PR의 대상은 #2 브랜치다. `tools/audit_generation_readiness.py`와 전용 테스트를 분리한 이전 후보 `f55555c7`에서 모의 테스트 6건이 통과했다. 현 main에 참조 모듈 파일은 있어도 감사 도구 실행·입력 계약 호환은 별도 검증해야 한다. 실물 데이터 검사는 이 후보에서 미실행이다.
- **E-B-FORECAST-PREFLIGHT | DEFERRED_AFTER_ARCHITECTURE** · #6의 미래 기상 입력 검증·예측 비교는 구조 정리에서 제외한다. 향후 발전량 원본의 용량값을 우선하고 공란만 설비 목록에 근거해 보완하는 정책은 별도 개발 대상이다. 발전소·호기·적용 기간·단위가 일치하는 근거 없이 기존 값을 덮거나 소급 적용하지 않는다. 데이터·원본·가중치 이동/삭제나 배포는 하지 않는다.
