"""Opt-in CLI progress journal. Each successful task is durable on its own."""

from __future__ import annotations

import hashlib
import json
import os
from pathlib import Path
from typing import Any

from ..models import ConversionTask

_CHECKPOINT_HEADER = b'{"hwpmate_checkpoint":1}\n'


def file_revision(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as stream:
        for chunk in iter(lambda: stream.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


class CliCheckpoint:
    def __init__(self, path: Path, *, export_options: tuple[str, ...]) -> None:
        self.path = path.resolve()
        if self.path.suffix.lower() != ".jsonl":
            raise ValueError("체크포인트 파일 확장자는 .jsonl이어야 합니다.")
        self.path.parent.mkdir(parents=True, exist_ok=True)
        self.export_options = export_options
        self.records: dict[str, Any] = {}
        with self.path.open("ab") as stream:
            if stream.tell() == 0:
                stream.write(_CHECKPOINT_HEADER)
                stream.flush()
                os.fsync(stream.fileno())
        with self.path.open("rb") as stream:
            if stream.readline(len(_CHECKPOINT_HEADER) + 1) != _CHECKPOINT_HEADER:
                raise ValueError("HwpMate 체크포인트 파일이 아닙니다.")
            for line in stream:
                try:
                    key, record = json.loads(line)
                    if isinstance(key, str) and isinstance(record, dict):
                        self.records[key] = record
                except (ValueError, TypeError):
                    # A timed termination can leave the last record incomplete.
                    continue

    def _key(self, task: ConversionTask) -> str:
        data = (str(task.input_file), str(task.output_file.parent), *self.export_options)
        return json.dumps(data, ensure_ascii=False)

    def restore(self, task: ConversionTask) -> bool:
        record = self.records.get(self._key(task))
        if not record:
            return False
        try:
            if record["revision"] != file_revision(task.input_file):
                return False
            saved = record["task"]
            if saved["status"] != "성공" or saved["input_file"] != str(task.input_file):
                return False
            output = Path(saved["output_file"])
            root = task.output_file.parent.resolve()
            files = [Path(path) for path in saved["created_files"]]
            backup_file = Path(saved["backup_file"]) if saved.get("backup_file") else None
            if output.parent.resolve() != root or not files:
                return False
            if any(
                not path.resolve().is_relative_to(root)
                or record["artifacts"].get(str(path)) != file_revision(path)
                for path in files
            ):
                return False
        except (AttributeError, KeyError, OSError, RuntimeError, TypeError, ValueError):
            return False
        task.output_file = output
        task.created_files = files
        task.status = "성공"
        task.error = "체크포인트에서 완료된 결과를 복구했습니다."
        task.retry_count = saved.get("retry_count", 0)
        task.backup_file = backup_file
        task.backup_error = saved.get("backup_error") or None
        task.output_size = saved.get("output_size") or None
        task.output_mtime = saved.get("output_mtime") or None
        task.save_format = saved.get("save_format") or None
        task.export_method = saved.get("export_method") or None
        task.progid_used = saved.get("progid_used") or None
        return True

    def append_success(self, task: ConversionTask, *, revision: str) -> None:
        if not task.created_files or revision != file_revision(task.input_file):
            raise ValueError("입력이 변환 중 변경되었거나 산출물 목록을 확인할 수 없습니다.")
        record = {
            "revision": revision,
            "artifacts": {str(path): file_revision(path) for path in task.created_files},
            "task": task.to_json_record(),
        }
        with self.path.open("ab") as stream:
            # The leading newline isolates any incomplete write from a previous run.
            stream.write(("\n" + json.dumps((self._key(task), record), ensure_ascii=False) + "\n").encode("utf-8"))
            stream.flush()
            os.fsync(stream.fileno())
