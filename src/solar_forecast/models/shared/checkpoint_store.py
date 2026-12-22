from __future__ import annotations

from datetime import datetime, timezone
from hashlib import sha256
import json
from pathlib import Path
import random
import re
from typing import Any, Mapping

import numpy as np
import pandas as pd
import torch

from solar_forecast.artifacts.manifest import (
    replace_file_atomic,
    write_json_atomic,
)
from solar_forecast.settings import ModelJobConfig, PROJECT_ROOT


from ..checkpoint_identity import (
    CHECKPOINT_CONTRACT,
    CheckpointSettings,
    dataset_signature,
    stable_signature,
    training_fingerprint as _training_fingerprint,
)


def dataframe_signature(
    frame: pd.DataFrame,
    columns: list[str],
) -> str:
    """Hash selected frame values without serializing a second tabular copy."""

    columns = list(dict.fromkeys(columns))
    missing = [column for column in columns if column not in frame]
    if missing:
        raise ValueError(f"Cannot fingerprint missing frame columns: {missing}")
    digest = sha256()
    digest.update(stable_signature({"columns": columns, "rows": len(frame)}).encode("ascii"))
    hashes = pd.util.hash_pandas_object(
        frame[columns],
        index=True,
        categorize=True,
    ).to_numpy(dtype=np.uint64, copy=False)
    digest.update(hashes.tobytes())
    return digest.hexdigest()


def training_fingerprint(config: ModelJobConfig) -> str:
    return _training_fingerprint(config, project_root=PROJECT_ROOT)


def capture_rng_state() -> dict[str, Any]:
    return {
        "python": random.getstate(),
        "numpy": np.random.get_state(),
        "torch_cpu": torch.get_rng_state(),
        "torch_cuda": torch.cuda.get_rng_state_all() if torch.cuda.is_available() else None,
    }


def restore_rng_state(state: Mapping[str, Any] | None) -> None:
    if not state:
        return
    random.setstate(state["python"])
    np.random.set_state(state["numpy"])
    # Restore saved generator state with CPU byte tensors after device-mapped loads.
    torch.set_rng_state(state["torch_cpu"].cpu())
    cuda_state = state.get("torch_cuda")
    if cuda_state is not None and torch.cuda.is_available():
        torch.cuda.set_rng_state_all([value.cpu() for value in cuda_state])


class TrainingCheckpointStore:
    """Atomic, fingerprint-scoped state for interrupted model training."""

    def __init__(
        self,
        root: Path,
        *,
        model: str,
        fingerprint: str,
        enabled: bool = True,
        resume: bool = True,
        cnn_every_epochs: int = 1,
        xgboost_every_rounds: int = 50,
    ):
        self.root = Path(root)
        self.model = model
        self.fingerprint = fingerprint
        self.enabled = enabled
        self.resume = resume
        self.cnn_every_epochs = cnn_every_epochs
        self.xgboost_every_rounds = xgboost_every_rounds

    @classmethod
    def from_config(
        cls,
        config: ModelJobConfig,
        *,
        project_root: Path = PROJECT_ROOT,
    ) -> "TrainingCheckpointStore":
        settings = CheckpointSettings.from_config(config)
        root = settings.root if settings.root.is_absolute() else Path(project_root) / settings.root
        return cls(
            root,
            model=config.model,
            fingerprint=training_fingerprint(config),
            enabled=settings.enabled,
            resume=settings.resume,
            cnn_every_epochs=settings.cnn_every_epochs,
            xgboost_every_rounds=settings.xgboost_every_rounds,
        )

    @property
    def directory(self) -> Path:
        return self.root / self.model / self.fingerprint

    def torch_path(self, stage: str) -> Path:
        return self.directory / f"{self._stage_name(stage)}.pt"

    def xgboost_path(self, stage: str) -> Path:
        return self.directory / f"{self._stage_name(stage)}.json"

    def save_torch(
        self,
        stage: str,
        payload: Mapping[str, Any],
        *,
        signature: str,
        progress: Mapping[str, Any],
        completed: bool = False,
    ) -> Path | None:
        if not self.enabled:
            return None
        path = self.torch_path(stage)
        path.parent.mkdir(parents=True, exist_ok=True)
        state = {
            **dict(payload),
            "checkpoint_contract": CHECKPOINT_CONTRACT,
            "model": self.model,
            "fingerprint": self.fingerprint,
            "stage": stage,
            "signature": signature,
            "completed": completed,
            "saved_at_utc": datetime.now(timezone.utc).isoformat(),
        }
        temporary = path.with_name(f"{path.stem}.tmp{path.suffix}")
        torch.save(state, temporary)
        replace_file_atomic(temporary, path)
        self._write_metadata(path, stage, signature, progress, completed)
        return path

    def load_torch(
        self,
        stage: str,
        *,
        signature: str,
        map_location: torch.device | str = "cpu",
    ) -> dict[str, Any] | None:
        if not self.enabled or not self.resume:
            return None
        path = self.torch_path(stage)
        if not path.exists():
            return None
        state = torch.load(path, map_location=map_location, weights_only=False)
        self._validate_state(state, stage, signature)
        return dict(state)

    def save_xgboost(
        self,
        booster: Any,
        stage: str,
        *,
        signature: str,
        completed_rounds: int,
        completed: bool = False,
    ) -> Path | None:
        if not self.enabled:
            return None
        path = self.xgboost_path(stage)
        path.parent.mkdir(parents=True, exist_ok=True)
        booster.set_attr(
            solar_checkpoint_contract=CHECKPOINT_CONTRACT,
            solar_checkpoint_model=self.model,
            solar_checkpoint_fingerprint=self.fingerprint,
            solar_checkpoint_stage=stage,
            solar_checkpoint_signature=signature,
            solar_checkpoint_completed="true" if completed else "false",
            solar_checkpoint_rounds=str(int(completed_rounds)),
        )
        temporary = path.with_name(f"{path.stem}.tmp{path.suffix}")
        booster.save_model(temporary)
        replace_file_atomic(temporary, path)
        self._write_metadata(
            path,
            stage,
            signature,
            {"completed_rounds": int(completed_rounds)},
            completed,
        )
        return path

    def load_xgboost(
        self,
        stage: str,
        *,
        signature: str,
    ) -> tuple[Path, dict[str, Any]] | None:
        if not self.enabled or not self.resume:
            return None
        path = self.xgboost_path(stage)
        metadata_path = self._metadata_path(path)
        if not path.exists():
            return None
        metadata = (
            json.loads(metadata_path.read_text(encoding="utf-8"))
            if metadata_path.exists()
            else None
        )
        metadata_error: ValueError | None = None
        if metadata is not None:
            try:
                self._validate_state(metadata, stage, signature)
            except ValueError as exc:
                metadata_error = exc

        # The model embeds the same contract, allowing safe recovery when a
        # process stops after replacing the Booster but before metadata replace.
        import xgboost as xgb

        booster = xgb.Booster()
        booster.load_model(path)
        embedded = {
            "checkpoint_contract": booster.attr("solar_checkpoint_contract"),
            "model": booster.attr("solar_checkpoint_model"),
            "fingerprint": booster.attr("solar_checkpoint_fingerprint"),
            "stage": booster.attr("solar_checkpoint_stage"),
            "signature": booster.attr("solar_checkpoint_signature"),
        }
        if all(embedded.values()):
            self._validate_state(embedded, stage, signature)
        elif metadata is None or metadata_error is not None:
            if metadata_error is not None:
                raise metadata_error
            return None

        actual_rounds = int(booster.num_boosted_rounds())
        if metadata is None or metadata_error is not None:
            metadata = {
                **embedded,
                "completed": booster.attr("solar_checkpoint_completed") == "true",
                "checkpoint_path": str(path),
            }
        elif booster.attr("solar_checkpoint_completed") is not None:
            metadata["completed"] = (
                booster.attr("solar_checkpoint_completed") == "true"
            )
        metadata["progress"] = {"completed_rounds": actual_rounds}
        return path, metadata

    def remove(self, stage: str, *, kind: str) -> None:
        if not self.enabled:
            return
        if kind == "torch":
            path = self.torch_path(stage)
        elif kind == "xgboost":
            path = self.xgboost_path(stage)
        else:
            raise ValueError("checkpoint kind must be torch or xgboost")
        for target in (path, self._metadata_path(path)):
            if target.exists():
                target.unlink()

    def describe(self) -> dict[str, Any]:
        return {
            "enabled": self.enabled,
            "resume": self.resume,
            "contract": CHECKPOINT_CONTRACT,
            "fingerprint": self.fingerprint,
            "directory": str(self.directory),
            "cnn_every_epochs": self.cnn_every_epochs,
            "xgboost_every_rounds": self.xgboost_every_rounds,
        }

    def _write_metadata(
        self,
        path: Path,
        stage: str,
        signature: str,
        progress: Mapping[str, Any],
        completed: bool,
    ) -> None:
        write_json_atomic(
            self._metadata_path(path),
            {
                "checkpoint_contract": CHECKPOINT_CONTRACT,
                "model": self.model,
                "fingerprint": self.fingerprint,
                "stage": stage,
                "signature": signature,
                "completed": completed,
                "saved_at_utc": datetime.now(timezone.utc).isoformat(),
                "checkpoint_path": str(path),
                "progress": dict(progress),
            },
        )

    def _validate_state(
        self,
        state: Mapping[str, Any],
        stage: str,
        signature: str,
    ) -> None:
        expected = {
            "checkpoint_contract": CHECKPOINT_CONTRACT,
            "model": self.model,
            "fingerprint": self.fingerprint,
            "stage": stage,
            "signature": signature,
        }
        mismatched = [key for key, value in expected.items() if state.get(key) != value]
        if mismatched:
            raise ValueError(
                "Checkpoint is incompatible with the current data/configuration: "
                f"{mismatched}"
            )

    @staticmethod
    def _metadata_path(path: Path) -> Path:
        return path.with_suffix(path.suffix + ".meta.json")

    @staticmethod
    def _stage_name(stage: str) -> str:
        normalized = re.sub(r"[^A-Za-z0-9_.-]+", "_", stage).strip("._")
        if not normalized:
            raise ValueError("checkpoint stage cannot be blank")
        return normalized
