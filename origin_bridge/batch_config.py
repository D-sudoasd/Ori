"""Persistent batch configuration saved beside a core record.

The core record stores task receipts. Failed and cancelled receipts do not
include the global read options or plot request, so a later window cannot
rebuild the batch from the receipt alone. This file keeps the JSON-safe
request, the record path, and the input paths. The GUI does not edit success
receipts inside the core record.
"""

from __future__ import annotations

import json
import os
import time
import uuid
from pathlib import Path
from typing import Any, Mapping

CONFIG_KIND = "ori-batch-config"
CONFIG_SCHEMA_VERSION = 1
CONFIG_FILENAME = "batch-config.json"
_RECORD_PREFIX = "batch-record-"


def config_path_for(record_path: str | Path) -> Path:
    """Return the config file that belongs to this record.

    The legacy pair is ``batch-record.json`` and ``batch-config.json``.
    A fresh window batch uses ``batch-record-<id>.json`` and the config is
    named from that same id, so a later batch in the folder does not replace
    the earlier record or config.
    """
    record = Path(record_path).expanduser().resolve(strict=False)
    name = record.name
    if name == "batch-record.json":
        return record.with_name(CONFIG_FILENAME)
    if name.startswith(_RECORD_PREFIX) and name.endswith(".json"):
        ident = name[len(_RECORD_PREFIX):-len(".json")]
        if ident and ident == Path(ident).name:
            return record.with_name(f"batch-config-{ident}.json")
    return record.with_name(f"{record.stem}.batch-config.json")


def allocate_record_path(output_dir: str | Path) -> Path:
    """Pick a new record path that does not reuse an existing record or config."""
    directory = Path(output_dir).expanduser().resolve(strict=False)
    for _attempt in range(8):
        candidate = directory / f"{_RECORD_PREFIX}{uuid.uuid4().hex}.json"
        if candidate.exists() or config_path_for(candidate).exists():
            continue
        return candidate
    raise FileExistsError("无法为新批次分配不冲突的记录名。")


def save_batch_config(
    path: str | Path,
    *,
    name: str,
    record_path: str | Path,
    inputs: list[str],
    request: Mapping[str, Any],
) -> Path:
    """Atomically write a batch config. Raises if the request is not JSON-safe."""
    target = Path(path).expanduser().resolve(strict=False)
    record = str(Path(record_path).expanduser().resolve(strict=False))
    safe_inputs = [str(Path(item).expanduser().resolve(strict=False)) for item in inputs]
    safe_request = json.loads(json.dumps(request, ensure_ascii=False))
    if not isinstance(safe_request, dict):
        raise ValueError("批次请求必须是 JSON 对象。")
    request_inputs = [str(Path(item).expanduser().resolve(strict=False)) for item in safe_request.get("inputs") or []]
    if _same_paths(safe_inputs, request_inputs) is False:
        raise ValueError("批次配置的输入路径必须与请求里的 inputs 一致。")
    if _norm(safe_request.get("record_path", "")) != _norm(record):
        raise ValueError("批次配置的 record_path 必须与请求里的记录路径一致。")
    payload = {
        "schema_version": CONFIG_SCHEMA_VERSION,
        "kind": CONFIG_KIND,
        "name": str(name or "").strip(),
        "record_path": record,
        "inputs": safe_inputs,
        "request": safe_request,
    }
    portable = _portable_layout(Path(record), safe_inputs, safe_request)
    if portable is not None:
        payload["portable"] = portable
    _atomic_json(target, payload)
    return target


def _parse_batch_config(source: Path, *, rebase_path: Path) -> dict[str, Any]:
    try:
        data = json.loads(source.read_text(encoding="utf-8-sig"))
    except (OSError, json.JSONDecodeError) as exc:
        raise ValueError(f"无法读取批次配置：{exc}") from exc
    if not isinstance(data, dict) or data.get("kind") != CONFIG_KIND:
        raise ValueError("这不是可恢复的批次配置。只有运行记录时不能还原整批读取和绘图设置。")
    if data.get("schema_version") != CONFIG_SCHEMA_VERSION:
        raise ValueError("批次配置的 schema_version 不受支持。")
    request = data.get("request")
    inputs = data.get("inputs")
    record_path = data.get("record_path")
    if not isinstance(request, dict) or not isinstance(inputs, list) or not record_path:
        raise ValueError("批次配置缺少 request、inputs 或 record_path。")
    if any(not isinstance(item, str) or not item for item in inputs):
        raise ValueError("批次配置的输入路径无效。")
    _rebase_moved_config(data, rebase_path)
    request = data["request"]
    inputs = data["inputs"]
    record_path = data["record_path"]
    request_inputs = request.get("inputs")
    if not isinstance(request_inputs, list) or _same_paths(inputs, request_inputs) is False:
        raise ValueError("批次配置的 inputs 与 request.inputs 不一致。")
    if _norm(str(request.get("record_path") or "")) != _norm(str(record_path)):
        raise ValueError("批次配置的 record_path 与 request.record_path 不一致。")
    json.dumps(request, ensure_ascii=False)
    data["name"] = str(data.get("name") or "")
    return data


def load_batch_config(path: str | Path) -> dict[str, Any]:
    """Load a batch config. A core record without this file is not enough."""
    source = Path(path).expanduser()
    backup = Path(str(source) + ".bak")
    try:
        return _parse_batch_config(source, rebase_path=source)
    except ValueError:
        if backup.is_file():
            try:
                return _parse_batch_config(backup, rebase_path=source)
            except ValueError:
                pass
        raise


def find_config_for_record(record_path: str | Path) -> Path | None:
    """Find the config that names this record. A name inside the file is the user label."""
    candidate = config_path_for(record_path)
    if not candidate.is_file() and not Path(str(candidate) + ".bak").is_file():
        return None
    try:
        data = load_batch_config(candidate)
    except ValueError:
        return None
    if _norm(str(data.get("record_path") or "")) != _norm(str(Path(record_path).expanduser().resolve(strict=False))):
        return None
    return candidate


def _portable_layout(record: Path, inputs: list[str], request: Mapping[str, Any]) -> dict[str, Any] | None:
    """Relative paths from the common parent of the record, inputs, and output.

    A later load uses these when the config file itself has moved. The stored
    absolute paths stay in the payload for a resume at the original location.
    """
    output_value = request.get("output_dir") or record.parent
    output_dir = Path(str(output_value)).expanduser().resolve(strict=False)
    resolved_inputs = [str(Path(item).expanduser().resolve(strict=False)) for item in inputs]
    request_inputs = request.get("inputs") if isinstance(request.get("inputs"), list) else []
    resolved_request = [str(Path(item).expanduser().resolve(strict=False)) for item in request_inputs]
    override_sources: list[str] = []
    for item in request.get("task_overrides") or []:
        if isinstance(item, Mapping) and item.get("source"):
            override_sources.append(str(Path(str(item["source"])).expanduser().resolve(strict=False)))
    points = [Path(record), output_dir, *[Path(item) for item in resolved_inputs], *[Path(item) for item in override_sources]]
    try:
        anchor = Path(os.path.commonpath([str(point) for point in points]))
    except ValueError:
        return None

    def relative(path: Path) -> str:
        return Path(os.path.relpath(path, anchor)).as_posix()

    return {
        "record_path": relative(Path(record)),
        "output_dir": relative(output_dir),
        "inputs": [relative(Path(item)) for item in resolved_inputs],
        "request_inputs": [relative(Path(item)) for item in resolved_request],
        "override_sources": [relative(Path(item)) for item in override_sources],
    }


def _rebase_moved_config(data: dict[str, Any], config_path: Path) -> None:
    """Point a copied config at the tree that now contains the config file."""
    portable = data.get("portable")
    if not isinstance(portable, dict):
        return
    record_rel = portable.get("record_path")
    if not isinstance(record_rel, str) or not _relative_parts(record_rel):
        return
    stored_record = Path(str(data.get("record_path") or "")).expanduser().resolve(strict=False)
    config_dir = Path(config_path).expanduser().resolve(strict=False).parent
    if config_dir == stored_record.parent:
        return
    anchor = config_dir
    parent = Path(record_rel).parent
    if parent.parts and str(parent) != ".":
        for part in parent.parts:
            if part in {"", ".", ".."}:
                return
            anchor = anchor.parent
    request = data.get("request")
    if not isinstance(request, dict):
        return
    try:
        record_path = _join_relative(anchor, record_rel)
        inputs = [_join_relative(anchor, item) for item in portable.get("inputs") or []]
        request_inputs = [_join_relative(anchor, item) for item in portable.get("request_inputs") or []]
        output_dir = _join_relative(anchor, str(portable.get("output_dir") or "."))
        overrides = portable.get("override_sources")
        items = request.get("task_overrides")
        rewritten = None
        if isinstance(overrides, list) and isinstance(items, list) and len(overrides) == len(items):
            rewritten = []
            for item, rel in zip(items, overrides):
                if not isinstance(item, dict):
                    return
                copied = dict(item)
                copied["source"] = _join_relative(anchor, str(rel))
                rewritten.append(copied)
    except ValueError:
        return
    data["record_path"] = record_path
    data["inputs"] = inputs
    request["record_path"] = record_path
    request["inputs"] = request_inputs
    request["output_dir"] = output_dir
    if rewritten is not None:
        request["task_overrides"] = rewritten


def _relative_parts(value: str) -> bool:
    path = Path(value)
    return bool(value) and not path.is_absolute() and ".." not in path.parts


def _join_relative(anchor: Path, value: str) -> str:
    if not _relative_parts(value):
        raise ValueError("批次配置里的相对路径无效。")
    return str((anchor / Path(value)).resolve(strict=False))


def _same_paths(left: list[Any], right: list[Any]) -> bool:
    if len(left) != len(right):
        return False
    return [_norm(str(item)) for item in left] == [_norm(str(item)) for item in right]


def _norm(path: str) -> str:
    if not path:
        return ""
    return os.path.normcase(str(Path(path).expanduser().resolve(strict=False)))


_RETRYABLE_WINERRORS = frozenset({5, 32})


def _is_retryable_replace_error(exc: OSError) -> bool:
    return os.name == "nt" and getattr(exc, "winerror", None) in _RETRYABLE_WINERRORS


def _replace_with_retry(
    source: Path,
    destination: Path,
    *,
    max_attempts: int = 10,
    base_delay: float = 0.005,
) -> None:
    for attempt in range(max_attempts):
        try:
            os.replace(source, destination)
            return
        except OSError as exc:
            if attempt + 1 >= max_attempts or not _is_retryable_replace_error(exc):
                raise
            time.sleep(min(base_delay * (2**attempt), 0.16))


def _atomic_json(path: Path, payload: Mapping[str, Any]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    raw = json.dumps(payload, ensure_ascii=False, indent=2).encode("utf-8") + b"\n"
    temporary = path.with_name(path.name + ".tmp")
    backup = Path(str(path) + ".bak")
    moved_to_backup = False
    try:
        with temporary.open("wb") as stream:
            stream.write(raw)
            stream.flush()
            os.fsync(stream.fileno())
        if path.exists():
            _replace_with_retry(path, backup)
            moved_to_backup = True
        _replace_with_retry(temporary, path)
    except BaseException:
        try:
            temporary.unlink(missing_ok=True)
        except OSError:
            pass
        if moved_to_backup and not path.exists() and backup.exists():
            try:
                _replace_with_retry(backup, path)
            except OSError:
                pass
        raise
