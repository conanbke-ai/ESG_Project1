"""숫자 전처리 파일 이동 전후의 공개 계약을 확인한다."""
import pickle

import numpy as np
import pandas as pd
import pytest

from solar_forecast.datasets import numeric_preprocessor as current
from solar_forecast.pipeline import preprocessing as legacy


@pytest.mark.parametrize("name", [
    "REQUIRED_MODEL_QUALITY_FILTER", "NumericPreprocessor", "PreprocessResult",
    "TrainFittedMedianImputer", "preprocess_dataset", "require_model_quality_filter",
])
def test_legacy_and_new_paths_share_exports(name):
    assert getattr(legacy, name) is getattr(current, name)


def test_quality_filter_and_input_are_unchanged():
    table = pd.DataFrame({"power": [3.0, 9.0, np.nan, 11.0],
                          "temperature": [1.0, 99.0, 2.0, np.inf],
                          "quality_train_eligible": ["true", "false", "yes", "1"]})
    original = table.copy(deep=True)
    column = current.require_model_quality_filter({"quality_filter_column": "quality_train_eligible"})
    with pytest.raises(ValueError, match="cannot be disabled or replaced"):
        current.require_model_quality_filter({"quality_filter_column": "other"})
    result = legacy.NumericPreprocessor(fill_missing=False).transform(table, "power", ["temperature"], quality_filter_column=column)
    pd.testing.assert_frame_equal(result.frame, pd.DataFrame({"temperature": [1.0, np.nan], "power": [3.0, 11.0]}))
    assert result.dropped_rows == 2
    pd.testing.assert_frame_equal(table, original)


def test_training_median_is_reused_for_held_out_rows():
    model = current.TrainFittedMedianImputer().fit(pd.DataFrame({"temperature": [2., 6., np.inf]}), ["temperature"])
    test = pd.DataFrame({"temperature": [100., np.nan]})
    pd.testing.assert_frame_equal(model.transform(test, ["temperature"]), pd.DataFrame({"temperature": [100., 4.]}))
    assert model.to_dict() == {"temperature": 4.}


@pytest.mark.parametrize("name", ["NumericPreprocessor", "PreprocessResult", "TrainFittedMedianImputer"])
def test_legacy_pickle_global_resolves_without_reading_model_artifacts(name):
    local_reference = ("csolar_forecast.pipeline.preprocessing\n" + name + "\n.").encode("ascii")
    assert pickle.loads(local_reference) is getattr(current, name)
