"""설정 모듈 이동에서 로딩 경로와 기본 안전 상태를 보존한다."""

import json
import os
from pathlib import Path

import pytest

from solar_forecast import config_loader, settings
from solar_forecast.jobs import notification_dispatch
from solar_forecast.notifications import config, notification_config, providers, service


def test_model_config_preserves_project_root_and_relative_lookup(tmp_path):
    assert settings.load_model_config is config_loader.load_model_config
    assert settings.ModelJobConfig is config_loader.ModelJobConfig
    assert settings.PROJECT_ROOT == Path(settings.__file__).resolve().parents[2]
    assert notification_dispatch.PROJECT_ROOT == settings.PROJECT_ROOT
    source = tmp_path / "모델.json"
    obj = {"model": "hybrid", "label": "합성"}
    source.write_text(json.dumps(obj, ensure_ascii=False), encoding="utf-8")
    relative = Path(os.path.relpath(source, settings.PROJECT_ROOT))
    record = settings.load_model_config(relative)
    assert record.source.resolve() == source
    assert record.profile == "optimized"
    assert record.values == obj
    source.write_text('{"model": "unsupported"}', encoding="utf-8")
    with pytest.raises(ValueError, match="Unsupported model"):
        config_loader.load_model_config(source)


def test_actual_notification_consumers_keep_types_and_delivery_defaults():
    constructor = notification_config.NotificationSettings
    assert config.NotificationSettings is service.NotificationSettings is notification_dispatch.NotificationSettings is constructor
    assert config.SolapiSettings is providers.SolapiSettings is notification_config.SolapiSettings
    defaults = constructor.from_env({})
    assert defaults.dry_run and not defaults.enabled and not defaults.external_delivery_allowed
    env_only = constructor.from_env({
        "SOLAR_NOTIFY_ENABLED": "true",
        "SOLAR_NOTIFY_DRY_RUN": "false",
        "SOLAR_NOTIFY_LIVE_CONFIRMATION": "true",
    })
    assert env_only.enabled and not env_only.dry_run
    assert not env_only.live_confirmation and not env_only.external_delivery_allowed
    assert not env_only.confirm_live(confirmed=False).external_delivery_allowed


def test_solapi_fixture_settings_do_not_expose_secrets():
    fixture_env = {
        "SOLAR_NOTIFY_SOLAPI_API_KEY": "fixture-not-a-key",
        "SOLAR_NOTIFY_SOLAPI_API_SECRET": "fixture-not-a-secret",
        "SOLAR_NOTIFY_SOLAPI_SENDER_NUMBER": "01000000000",
        "SOLAR_NOTIFY_SOLAPI_KAKAO_PF_ID": "fixture-pf",
        "SOLAR_NOTIFY_SOLAPI_KAKAO_TEMPLATE_ID": "fixture-template",
    }
    cfg = config.SolapiSettings.from_env(fixture_env)
    for synthetic_secret in ("fixture-not-a-key", "fixture-not-a-secret", "01000000000", "fixture-pf"):
        assert synthetic_secret not in repr(cfg)
        assert synthetic_secret not in json.dumps(cfg.describe())
