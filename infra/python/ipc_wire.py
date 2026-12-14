"""Shared UTF-8 JSON and minimal request validation for daemon IPC (orjson + pydantic)."""

from __future__ import annotations

import json as _stdlib_json
from typing import Any

try:
    import orjson as _orjson  # type: ignore[import-not-found]
except ImportError:
    _orjson = None

try:
    from pydantic import BaseModel, ConfigDict, ValidationError, field_validator  # type: ignore[import-not-found]
    _HAS_PYDANTIC = True
except ImportError:
    _HAS_PYDANTIC = False


def json_dumps(obj: dict[str, Any]) -> bytes:
    """Serialize a dict to compact UTF-8 JSON (non-ASCII as UTF-8, not \\u escapes)."""
    if _orjson is not None:
        return _orjson.dumps(obj)
    return _stdlib_json.dumps(obj, ensure_ascii=False, separators=(",", ":")).encode("utf-8")


def json_loads_dict(raw: bytes | bytearray | memoryview) -> dict[str, Any] | None:
    """Parse JSON bytes; return a dict or None if invalid or root is not an object."""
    try:
        if _orjson is not None:
            val = _orjson.loads(raw)
        else:
            val = _stdlib_json.loads(bytes(raw).decode("utf-8"))
    except (Exception,):
        return None
    return val if isinstance(val, dict) else None


if _HAS_PYDANTIC:
    class IpcRequestEnvelope(BaseModel):
        """Wire requests must include id and op (AHK may send numeric ids as JSON numbers)."""

        model_config = ConfigDict(extra="ignore")

        id: str
        op: str

        @field_validator("id", "op", mode="before")
        @classmethod
        def _coerce_id_op(cls, v: object) -> str:
            if v is None:
                raise ValueError("missing")
            return str(v)


def validate_ipc_request_envelope(obj: object) -> bool:
    if not isinstance(obj, dict):
        return False
    if _HAS_PYDANTIC:
        try:
            IpcRequestEnvelope.model_validate(obj)
            return True
        except ValidationError:
            return False
    return ("id" in obj and obj["id"] is not None) and ("op" in obj and obj["op"] is not None)
