"""기존 예측 진입점에 기본 구현을 연결한다."""

from __future__ import annotations

from solar_forecast.infrastructure.error_report import write_error_report

from .config import PipelineConfig
from .dataset import DatasetRepository
from .forecast_pipeline import PipelineResult, run_steps
from .ports import DatasetPort, ErrorReportPort, PreprocessorPort, ReportPort, TrainingPort
from .preprocessing import NumericPreprocessor
from .reporting import HtmlReportWriter
from .training import CnnTrainingAdapter


class ForecastPipeline:
    """Application service composed from replaceable infrastructure adapters."""

    def __init__(
        self,
        config: PipelineConfig,
        repository: DatasetPort | None = None,
        preprocessor: PreprocessorPort | None = None,
        trainer: TrainingPort | None = None,
        reporter: ReportPort | None = None,
        *,
        error_writer: ErrorReportPort | None = None,
    ):
        self.config = config
        self.repository = repository or DatasetRepository(config.input_dir)
        # Sequence preparation owns a train-fitted imputer. Keeping missing
        # values here prevents validation/test statistics from leaking backward.
        self.preprocessor = preprocessor or NumericPreprocessor(fill_missing=False)
        self.trainer = trainer or CnnTrainingAdapter()
        self.reporter = reporter or HtmlReportWriter()
        self.error_writer = write_error_report if error_writer is None else error_writer

    def run(self) -> PipelineResult:
        return run_steps(
            self.config, self.repository, self.preprocessor, self.trainer,
            self.reporter, self.error_writer,
        )


def run_pipeline(config: PipelineConfig) -> PipelineResult:
    """Compatibility facade around ForecastPipeline."""
    return ForecastPipeline(config).run()
