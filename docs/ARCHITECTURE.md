# Architecture

제품 코드는 `src/solar_forecast` 하나의 설치형 패키지로 관리합니다. 루트의 `app.py`는
개발 환경용 얇은 진입점이며 비즈니스 로직을 포함하지 않습니다.

## 설계 원칙

- Application service: 한 유스케이스의 흐름과 산출물 경계를 객체 하나가 소유합니다.
- Dependency injection: 파이프라인의 저장소·전처리·학습·보고 구현을 생성자에서 교체할 수 있습니다.
- Ports and adapters: 공식 HTTP 첨부, 브라우저 자동화, 파일, 모델 프레임워크 의존성을 서비스 경계 밖으로 격리합니다.
- Configuration as data: 모델과 실험 조건은 `config/` JSON에서 관리합니다.
- Reproducible artifacts: 실행별 디렉터리와 manifest에 입력·설정·결과를 기록합니다.
- Lineage and failure safety: 원본·파티션 SHA-256과 byte를 기록하고 임시 파일을 완성한 뒤
  atomic replace하여 중간 실패가 완성 산출물처럼 보이지 않게 합니다.
- Quarantine before admission: 발전소 식별자·단위·기상 매핑이 불확실한 추가 파일은 격리하고,
  발전량 품질 게이트와 모델 편입 승인을 분리합니다.
- Leakage safety: 모든 발전소에 같은 전역 시간 경계를 적용하고 Train/Validation/Calibration/Test를
  분리합니다. 결측 통계는 Train, Hybrid 판단 근거는 Validation, 잔차 임계값은 Calibration만
  사용하며 Test 실제값은 마지막 평가에만 사용합니다.
- Technology separation: 원본의 태양광·풍력·수력을 모두 보존하고 모델 유스케이스에서 발전원을 선택합니다.
- Quality before imputation: 물리 위반과 문맥상 의심을 flag로 분리한 뒤 필요한 구간만 복원합니다.

## 디렉터리별 소유 범위

| 경로 | 보관할 파일 |
| --- | --- |
| `src/solar_forecast/` | 실행 코드, 설정 스키마와 검증·로더, 설치 패키지에 포함해야 하는 최소 실행 리소스 |
| `config/` | 버전 관리하는 모델·실험 설정값과 환경별 설정 예시. 실제 비밀값은 포함하지 않는다. |
| `docs/` | 구조 설명, 작업·운영 절차, 검증 방법과 결과 설명. 루트 README는 진입점으로 유지한다. |
| `tests/` | 테스트 코드와 테스트 전용 자료 |
| `dashboard/`, `artifacts/` | 각각 실행되는 화면·정적 자산, 실행 결과·체크포인트. 화면의 JSON 데이터는 모델 설정과 구분한다. |
| `file/` | 기존 원본·표준화 데이터 계약. 공급기관 원본의 경로와 바이트는 그대로 보존한다. |

- `pyproject.toml` 등 도구가 루트에서 찾는 파일과 `AGENTS.md`, `ACTIVE_WORK.md`는 현재 진입점을 유지한다.
- 수집기 기본 목록은 설치 패키지의 `src/solar_forecast/resources/sources.json` 한 곳에서 관리한다. `collectors/config.py`는 읽는 코드만 담당한다. 별도로 관리하는 프로젝트 설정과 중복 정의하지 않는다.
- 루트의 대시보드 HTML은 기존 주소에서 새 화면으로 이동하는 호환 진입점이다. 문서나 중복 화면으로 간주해 옮기거나 삭제하지 않는다.
- 설정의 **값**과 그 값을 해석하는 **코드**를 구분한다. `config_loader.py`나 `notification_config.py` 같은 실행 모듈을 파일 이름만 보고 `config/`로 옮기지 않는다.

## 서비스 분리 결정

현재 결정은 완전한 마이크로서비스 분리가 아니라 **모듈러 모놀리스 + 명시적 job 계약**입니다.
이 프로젝트의 병목은 고트래픽 요청 처리보다 공식 원본의 신뢰도, registry/admission, Gold 데이터
재현성, 학습 checkpoint와 알림 부작용 통제에 있습니다. 따라서 네트워크 서비스 여러 개로 먼저
쪼개기보다, 같은 코드베이스 안에서 독립 실행 가능한 CLI job과 manifest 계약을 고정합니다.

운영 경계는 다음 순서로 유지합니다.

1. 지금은 마이크로서비스로 쪼개지 않습니다.
2. CLI command/job 단위 경계를 명확히 합니다.
3. 각 job 입출력을 versioned manifest schema로 고정합니다.
4. 나중에 같은 코드를 worker/container entrypoint로 올릴 수 있게 유지합니다.
5. 외부 부작용이 있는 알림 발송만 실제 분리 1순위 dispatcher로 둡니다.

이 결정은 `src/solar_forecast/jobs/contracts.py`의 `JobContract` 카탈로그와 CLI에서 확인할 수 있습니다.

```bash
python app.py jobs
python app.py jobs --json
python app.py job-contract prepare-data
python app.py job-contract notify-anomalies
```

`collect`, `prepare-data`, `train`, `build-dashboard`, `notify-anomalies`는 이미 worker/container entrypoint로
올릴 수 있는 형태를 목표로 합니다. 다만 현재 배포 단위는 하나의 패키지이며, 분리 시에도
데이터는 HTTP 호출이 아니라 manifest와 파티션 파일 계약으로 전달합니다.

## 패키지 구조

```text
src/solar_forecast/
├─ cli.py                   # 단일 CLI
├─ pipeline/                # ForecastPipeline과 단계별 어댑터
├─ ensemble/                # ExplainableDynamicGate, HybridExperiment
├─ collectors/              # Collector 구현과 CollectionService
├─ features/                # ASOS 표준화와 누수 없는 시간·이력 피처
├─ quality/                 # 물리 규칙, 품질 flag, 발전소별 센서 위험 진단
├─ evaluation/              # 공통 TemporalSplitter와 rolling-origin 피처 ablation
├─ reporting/               # 전국 설비 projection과 정식 모델 분석 데이터 빌더
├─ preparation.py           # 보관 원본 전체 표준화/학습파일 application service
├─ models/
│  ├─ cnn/                  # CNN-BiLSTM 학습 엔진
│  ├─ cnn_bilstm.py         # 독립 학습 어댑터
│  └─ xgboost.py            # 독립 학습 어댑터
├─ anomalies/               # 이상징후 해석 정책
├─ notifications/           # 운영 이벤트 outbox, route directory, SOLAPI adapter
├─ artifacts/               # manifest 저장
├─ infrastructure/          # 환경·오류·로깅 어댑터
└─ jobs/                    # 독립 실행 job 계약, dispatcher, 프로세스 간 학습 잠금
```

의존성은 CLI에서 application service로, service에서 명시적 adapter로 흐릅니다. 데이터 I/O나
파일 저장은 모델의 핵심 계산과 섞지 않습니다. 기존 호출자를 위한 함수형 API는 얇은 호환
facade로만 유지합니다.

## 주요 객체

- `ForecastPipeline`: 데이터 로드 → 전처리 → CNN 학습/평가 → 보고서 생성
- `CollectionService`: 출처별 collector 격리 실행 및 수집 manifest 생성
- `DataGoFileCollector`/`EwpTrainingDataCollector`/`KoenHomepageCollector`: 공식 게시물의 전송 방식별 adapter
- `DailyWideGenerationNormalizer`: 발전사별 wide CSV 스키마와 원본 단위를 주입받아 공통 시간별 MWh 계약으로 변환
- `GenerationSchemaRegistry`: 파일 컬럼 집합으로 여섯 가지 보관 원본 스키마를 명시적으로 판별
- `HistoricalGenerationStandardizationService`: 4개사 원본을 파일 단위 gzip 파티션과 검증 manifest로 변환
- `CollectedGenerationAdmissionService`: collector Silver가 plant-hour 발전량 계약을 만족할 때만
  registry 후보로 승격하고 지역 단위/식별자 부족 파일은 사유와 함께 Silver에 보존
- `NationwidePlantRegistryBuilder`: 기관·발전원별 안정 키, 행정구역, 기상 매핑 근거와 quarantine 사유를 관리
- `NationwideModelDatasetBuilder`: 승인된 모든 기관·발전소를 공통 피처로 결합하고 누적 개정본을 최신
  snapshot 우선으로 조정한 뒤 source별 Gold 기여도를 manifest에 남기고 회사×연도 Gold 파티션 생성
- `KrcYeongamCandidateIntakeService`: 추가 발전소 원본의 hash·스키마·연속성·4구간 분할을 검증하고
  개체 식별이 불가능한 과거파일을 quarantine
- `PlantMetadataCatalog`: 공식 설비현황을 발전소/호기 단위로 매칭하되 불확실한 총용량 복제를 금지
- `KmaAsosNormalizer`: 선택된 ASOS 기상요소와 관측지점 좌표를 영문 공통 계약으로 변환
- `LeakageSafeFeatureEngineer`: 실제 시각 차이를 기준으로 24/168시간 lag와 24시간 이동 7일 평균 생성
- `GenerationQualityPolicy`: 음수·용량초과·주간 0·flatline·기상 범위 위반과 일 총량의 고정 야간
  버킷 적재를 원인별 flag로 분리하고, 시간 정답으로 복원할 수 없는 집계형 발전소만 hard gate
- `PlantQualityProfiler`: 발전소별 커버리지·형태 일관성·peer 상관을 보고하되 고장을 확정하지 않음
- `FeatureAblationService`: Calibration/Test를 예약한 purged rolling-origin 평균으로 후보 컬럼 승격 여부 결정
- `TemporalSplitter`: 발전소별 관측률과 무관하게 공통 날짜 경계·purge gap·독립 Calibration을 적용
- `LazyWindowSequenceDataset`: 발전소별 원본 배열을 한 번만 보관하고 batch에서 시퀀스를 절단
- `DatasetRepository.load_training_frame`: Gold 파티션에 컬럼 선택·발전원/품질 필터를 chunk 단계에서
  적용하고 float32 변환·명시적 메모리 예산을 강제
- `DataPreparationService`: 전체 표준화와 `model_ready.csv.gz`/`model_ready_parts` 생성을 하나의
  재현 가능한 유스케이스로 묶음
- `TrainingService`: 모델 전략 선택, 전역 학습 잠금, 성공/실패 manifest 관리
- `JobContract`: collect/prepare/train/dashboard/notify/e2e의 입출력 manifest schema와 worker 전환
  가능성을 코드에서 조회 가능한 계약으로 고정
- `OptunaStudyService`: 모델별 SQLite study의 최대 누적 trial·시간 예산·재개·Validation-only
  선택 근거와 trial 표를 관리하며 과거 데이터셋의 최적값을 새 study에 강제하지 않음
- `suggest_parameter`: 모델별 `optimizer.search_space` JSON을 Optuna suggest 호출로 변환해
  XGBoost와 CNN-BiLSTM의 탐색 범위를 코드 수정 없이 관리
- `TrainingCheckpointStore`: 데이터·학습 설정 fingerprint별로 PyTorch/XGBoost 상태를 격리하고
  atomic replace, 호환성 검증, 완료 상태의 멱등 재개를 공통 제공
- `XGBoostHyperparameterOptimizer`: 제한된 Train/Validation 대표행에서 boosting-round pruning과
  early stopping을 수행하고 선택된 설정을 전체 Train 학습에 전달
- `ExplainableDynamicGate`: 발전소·지역·시간·출력 regime·모델 불일치별 Validation 근거와 행별 동적 결합
- `HybridExperiment`: Hybrid 입력/평가/결과 파일의 유스케이스 경계
- `DashboardBuilder`: 전국 설비 사용자 projection과 모델 분석 projection을 조합해
  `dashboard/data/dashboard_data.json`을 원자적으로 갱신
- `ModelAnalyticsService`: completed/full 실행만 선택하고 XGBoost·CNN-BiLSTM의
  `timestamp + plant_id` 공통 Test 행을 임시 SQLite에서 정렬해 모델·지역·발전소 지표와
  독립 Calibration의 발전소별 용량 정규화 임계값 기반 이상 신호를 메모리 제한 방식으로 계산.
  평가 계약별 최신 호환 실행 쌍, 용량 적용률, 전체 신호 집계와 대표 이벤트, 발전소별 최근 연속
  168시간을 별도 계약으로 제공
- `OperationalEventBatch`: 운영 detector의 전량 JSONL을 행 단위로 쓰고 전체 SHA-256·행 수 manifest를
  검증한 뒤에만 알림 계층으로 넘기는 재현 가능한 이벤트 경계
- `NotificationService`/`NotificationOutbox`: 운영 이벤트를 수신자·채널별 멱등 작업으로 바꾸고
  SQLite transaction, lease, retry, Kakao→SMS fallback, dead-letter, `in_doubt` 감사를 관리
- `NotificationDispatchJob`: CLI와 향후 queue worker/container가 공유할 알림 발송 application job.
  이벤트 전량 검증, outbox 생성, dispatcher 실행을 소유하며 외부 provider 호출을 다른 계층과 분리
- `RuntimeRouteDirectory`: Git에는 전화번호 대신 환경변수 이름만 두고 dispatch 순간 연락처를 resolve
- `SolapiProvider`: HMAC-SHA256 인증의 SOLAPI v4 adapter. 승인 알림톡 template과 등록 발신번호를
  사용하며 HTTP 2xx를 실제 배송이 아닌 공급사 접수로 기록

## 실행 및 산출물

```bash
python app.py pipeline "합산발전량(MWh)" --data file/merge_data/val.csv
python app.py train xgboost
python app.py train cnn_bilstm
python app.py hybrid validation_predictions.csv test_predictions.csv
python app.py collect --start-date 2024-01-01
python app.py prepare-data
python app.py verify-e2e
python app.py evaluate-features
python app.py build-dashboard
python app.py notify-anomalies --events artifacts/anomalies/<run>/events.jsonl --routes config/notification_routes.local.json
python app.py jobs
python app.py job-contract train
```

장시간 기본 모델 학습은 `artifacts/.training.lock`으로 직렬화합니다. Hybrid와 보고 작업은
저장된 예측을 사용하므로 기본 모델 학습과 분리할 수 있습니다.
`verify-e2e`는 로컬 Gold 전처리, 두 모델 smoke 학습, 대시보드 publish를 한 번에 검사하는
운영 전 점검 경계입니다. 기본 smoke 결과는 formal comparison에서 제외해 정식 성능 지표와 섞지
않고, `artifacts/verification/e2e/`의 JSON report만 검증 증거로 남깁니다.
Optuna study는 `artifacts/optimization/solar_models.db`에 별도 저장되며, Test는 목적함수나 pruning
판단에 전달하지 않습니다.
실제 모델 상태는 `artifacts/checkpoints/<model>/<fingerprint>/`에 분리합니다. CNN은 모델·optimizer·
early stopping·난수 상태를 epoch 경계에서, XGBoost는 Booster를 boosting-round 경계에서 저장합니다.
따라서 재개 단위가 명확하며 데이터 또는 의미 있는 학습 설정이 바뀐 상태를 이어 붙이지 않습니다.

## Job 계약

| Job | 입력 계약 | 출력 계약 | 향후 분리 판단 |
|---|---|---|---|
| `collect` | 공식 웹/API | `solar-collection-manifest.v1` | 독립 collector worker 가능 |
| `prepare-data` | Bronze/Silver CSV, KMA, 선택적 collection manifest | `solar-model-ready-manifest.v1` | Gold dataset builder job으로 유지 |
| `train` | `solar-model-ready-manifest.v1` | `solar-training-run-manifest.v1` | 모델별 strategy job, 별도 모델 마이크로서비스는 보류 |
| `build-dashboard` | Gold/quality/model manifests | 정적 dashboard JSON/HTML | 정적 projection job으로 유지 |
| `notify-anomalies` | `solar-anomaly-event-manifest.v1` | SQLite outbox/provider audit | 외부 부작용 때문에 실제 분리 1순위 |
| `verify-e2e` | 현재 workspace 산출물 | `solar-e2e-verification.v1` | 서비스가 아니라 readiness check |

새로운 job을 추가할 때는 먼저 `JobContract`에 command, side effects, input/output artifact, schema,
worker 전환 여부를 등록합니다. 그 다음 application service가 해당 manifest contract를 실제 산출물에
기록해야 합니다.

## 데이터 계약

Hybrid 필수 컬럼은 `timestamp, region, plant, y_true, xgb_pred, cnn_pred`입니다.
`일시, 지역, 발전구분, 합산발전량(MWh)`는 자동 변환하지만 두 예측 컬럼은 모델이 실제로
생성한 값이어야 합니다. 판단 결과에는 사용한 범위, 모델별 예상 MAE, 선택 모델, 결합비와
문장형 근거가 함께 저장됩니다.

운영 알림 입력은 Hybrid 실험 CSV나 대시보드의 Test 상위 이상 이벤트가 아닙니다. 배포 모델 또는
모델 합의 detector가 별도로 생성한 `solar-anomaly-event.v1` 전량 JSONL이어야 하며, batch manifest의
hash·행 수·run ID·detector version을 먼저 검증합니다. 이벤트 ID는 detector·발전소·관측시각·
detector version·영향요인·신호유형·배포역할로 결정되어 재실행 시 안정적입니다. 이벤트에는 연락처나
API 자격증명을 넣을 수 없고, `scope=operational`, `energy_source=solar`, timezone-aware 시각과 기존
이상징후 해석 한계를 만족하지 않으면 enqueue 전에 실패합니다.

독립 모델이 저장하는 평가 예측 계약은
`timestamp, plant_id, region, plant, split, y_true, y_pred`입니다. 모델 비교는 데이터 fingerprint,
목표 단위, 예측 horizon, Test 시작·종료가 같고 `timestamp + plant_id` 교집합에서 실제값이 일치할
때만 활성화합니다. 스모크·실패·구형 결과는 fail-closed 방식으로 제외합니다.

수집 계층은 원본을 수정하지 않고 `file/raw/<회사>/`에 Bronze를 보존하며,
`file/standardized/downloads/<회사>/`에 UTF-8-SIG Silver 표준본을 만듭니다.
보관 데이터 준비 계층은 `file/standardized/generation/<회사>/`에 gzip 파티션을 만듭니다.
개별 설비의 공통 키는 `timestamp + company + plant_id`, 동서발전 지역 집계 자료의 공통 키는
`timestamp + region`이며 정규화기가 컬럼·단위·중복 키를 실행 중 검증합니다. 공개 포털의 누적
snapshot끼리 같은 키가 겹치면 파일명의 `YYYYMMDD`가 최신인 값을 사용하고 합산하지 않습니다.

개별 설비 계약에는 `energy_source`가 포함됩니다. 풍력·수력 행도 저장하지만 태양광 모델 설정은
`energy_source_filter=solar`를 적용합니다. Gold 호환본과 파티션에는 품질 flag와 관측 mask를 함께
보존하고, 모델 기본 피처는 Validation ablation에서 개선된 컬럼만 선택합니다.

학습은 `model_ready_parts/company=<provider>/year=<YYYY>/part.csv.gz`를 100,000행 단위로 읽습니다.
필요 컬럼과 태양광·품질 조건을 먼저 적용하고 숫자는 `float32`로 축소합니다. DataFrame 메모리가
1,536MB를 넘으면 일부 행을 몰래 버리지 않고 즉시 실패해 운영자가 기간·기관 또는 실행 자원을
명시적으로 조정하게 합니다. CNN window는 이 프레임을 다시 `(rows × lookback)`으로 복제하지 않고
batch 시점에 lazy slicing합니다.

CNN-BiLSTM 시퀀스는 `plant_id`별로 따로 만들지만 분할 경계는 발전소별 행 비율이 아니라 전체
데이터의 같은 날짜를 사용합니다. Train/Validation/Calibration/Test 경계마다 168시간 purge
gap을 두며 서로 다른 발전소의 마지막 행과 첫 행을 한 시퀀스로 연결하지 않습니다. 168시간
window는 미리 복제하지 않고 batch에서 lazy materialization합니다.

모든 발전소의 모델 입력 피처 수와 순서는 동일합니다. `plant_id`는 현재 시퀀스 경계와 품질 집계에
사용되며 모델 입력에는 직접 들어가지 않습니다. 모델은 용량·설치각·좌표·관측소 메타데이터로
발전소 차이를 설명합니다. 향후 plant embedding은 기존 발전소 미래 Test와 unseen-plant group
holdout을 둘 다 개선할 때만 공통 입력 계약의 한 구성요소로 승격합니다.

단일 노드에서 검증한 현재 처리 규모와 Parquet/Polars/분산 처리 전환 기준은
[`SCALABLE_DATA_ENGINEERING.md`](SCALABLE_DATA_ENGINEERING.md)에 정리합니다.

웹 계층은 `dashboard/solar_dashboard.html`, `dashboard/forecast.html`,
`dashboard/model_analysis.html`이 `dashboard/assets/`를 공유하는 정적 구조입니다. 전국 현황,
Test 구간 발전량 예측, 모델 성능 비교·이상 분석을 서로 다른 진입점으로 분리합니다. 수치와 표는 HTML에 복사하지 않고
`DashboardBuilder`가 생성한 JSON에서 읽으므로 데이터 갱신 시 화면 코드와 통계가 분리됩니다.
공개 JSON에는 로컬 경로, SHA-256, 인코딩, registry 검사명 같은 운영자 정보를 넣지 않습니다.
과거 `plant_region_report_perm.html`은 성능 분석 화면으로 이동하는 호환 경로입니다.

## E-A: structure-only module moves

- Plant metadata implementation: `solar_forecast.collectors.plant_metadata`.
- Artifact manifest storage implementation: `solar_forecast.infrastructure.artifact_store`.
- Existing imports through `collectors.metadata` and `artifacts.manifest` resolve to the same modules; no caller or data format migration is required.
- Archive standardization implementation: `solar_forecast.datasets.archive_standardizer`.
- `collectors.archive` and the package-level service export remain compatible. Dataset, model and deployment settings are unchanged.
