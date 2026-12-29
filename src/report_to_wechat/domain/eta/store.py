"""Versioned two-bucket serialization and prior computation for machine speed factors (k)."""

from __future__ import annotations

import json
import math
from collections.abc import Sequence
from typing import TypeGuard, assert_never

from report_to_wechat.domain.eta.models import (
    ETA_COLD_K,
    ETA_HISTORY,
    ETA_K_MAX,
    ETA_K_MIN,
    ETA_MODEL_VERSION,
    ETA_RECENCY,
    ETA_STORE_LIMIT_BYTES,
    EtaBucket,
    EtaHistory,
)


def _is_valid_k(value: object) -> TypeGuard[int | float]:
    if isinstance(value, bool) or not isinstance(value, (int, float)):
        return False
    if isinstance(value, int):
        return ETA_K_MIN <= value <= ETA_K_MAX
    return math.isfinite(value) and ETA_K_MIN <= value <= ETA_K_MAX


def _sanitize_k_values(raw_values: object) -> tuple[float, ...]:
    if not isinstance(raw_values, list):
        return ()
    cleaned = [float(item) for item in raw_values if _is_valid_k(item)]
    return tuple(cleaned[-ETA_HISTORY:])


def _clean_for_json(values: Sequence[float]) -> list[float]:
    return [round(float(value), 4) for value in values if _is_valid_k(value)][
        -ETA_HISTORY:
    ]


def _decode_json_object(
    raw: bytes | str,
    max_bytes: int,
) -> dict[str, object] | None:
    raw_bytes = raw if isinstance(raw, bytes) else raw.encode("utf-8")
    if len(raw_bytes) > max_bytes:
        return None
    try:
        text = raw_bytes.decode("utf-8")
    except UnicodeDecodeError:
        return None
    try:
        payload: object = json.loads(text)
    except (ValueError, RecursionError):
        return None
    if not isinstance(payload, dict):
        return None
    return payload


def empty_eta_history() -> EtaHistory:
    """Return an empty two-bucket machine-factor history."""
    return EtaHistory()


def empty_eta_store() -> tuple[float, ...]:
    """Return an empty flat machine-factor sequence."""
    return ()


def parse_eta_history(
    raw: bytes | str,
    *,
    max_bytes: int = ETA_STORE_LIMIT_BYTES,
) -> EtaHistory:
    """Parse versioned two-bucket `eta-k.json` payload; discard mismatched versions."""
    payload = _decode_json_object(raw, max_bytes)
    if payload is None:
        return EtaHistory()
    version = payload.get("model_version")
    if type(version) is not int or version != ETA_MODEL_VERSION:
        return EtaHistory()
    values = payload.get("values")
    if not isinstance(values, dict):
        return EtaHistory()
    return EtaHistory(
        word=_sanitize_k_values(values.get("word")),
        slides=_sanitize_k_values(values.get("slides")),
    )


def parse_eta_store(
    raw: bytes | str,
    *,
    max_bytes: int = ETA_STORE_LIMIT_BYTES,
) -> tuple[float, ...]:
    """Parse versioned `eta-k.json` payload into the Word speed-factor sequence."""
    return parse_eta_history(raw, max_bytes=max_bytes).word


def serialize_eta_history(history: EtaHistory) -> str:
    """Serialize two-bucket machine-factor history with `ETA_MODEL_VERSION`."""
    return json.dumps(
        {
            "model_version": ETA_MODEL_VERSION,
            "values": {
                "word": _clean_for_json(history.word),
                "slides": _clean_for_json(history.slides),
            },
        }
    )


def serialize_eta_store(store: EtaHistory | Sequence[float]) -> str:
    """Serialize an `EtaHistory` or flat speed-factor sequence with `ETA_MODEL_VERSION`."""
    if isinstance(store, EtaHistory):
        return serialize_eta_history(store)
    return serialize_eta_history(EtaHistory(word=tuple(store)))


def bucket_values(history: EtaHistory, bucket: EtaBucket) -> tuple[float, ...]:
    """Return the stored speed-factor tuple for the given task bucket."""
    if bucket == "word":
        return history.word
    if bucket == "slides":
        return history.slides
    assert_never(bucket)


def append_k_history(
    history: EtaHistory,
    bucket: EtaBucket,
    k_value: float,
) -> EtaHistory:
    """Return a new `EtaHistory` with a valid speed factor appended to one bucket."""
    if not _is_valid_k(k_value):
        return history
    rounded = round(float(k_value), 4)
    if bucket == "word":
        return EtaHistory(
            word=(*history.word, rounded)[-ETA_HISTORY:],
            slides=history.slides,
        )
    if bucket == "slides":
        return EtaHistory(
            word=history.word,
            slides=(*history.slides, rounded)[-ETA_HISTORY:],
        )
    assert_never(bucket)


def prior_k(
    store: EtaHistory | Sequence[float],
    *,
    bucket: EtaBucket = "word",
) -> float:
    """Compute recency-weighted median prior k0, falling back to `ETA_COLD_K`."""
    source: Sequence[float] = (
        bucket_values(store, bucket) if isinstance(store, EtaHistory) else store
    )
    values = [float(value) for value in source if _is_valid_k(value)]
    if not values:
        return ETA_COLD_K
    weighted = sorted(
        (value, ETA_RECENCY**age) for age, value in enumerate(reversed(values))
    )
    half = sum(weight for _, weight in weighted) / 2.0
    accumulated = 0.0
    for value, weight in weighted[:-1]:
        accumulated += weight
        if accumulated >= half:
            return value
    return weighted[-1][0]


def prior_k_for_bucket(history: EtaHistory, bucket: EtaBucket) -> float:
    """Compute recency-weighted median prior k0 for a specific `EtaHistory` bucket."""
    return prior_k(history, bucket=bucket)
