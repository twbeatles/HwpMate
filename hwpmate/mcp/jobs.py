"""단일 worker job 큐: idempotency·recovery·상태 조회 (구현 설계서 §4.4·§5.2).

- 동시 변환 최대 1개. 기존 GUI/CLI 잠금을 우회·삭제하지 않는다.
- 외부 잠금 경쟁은 CLI 실패(stderr "이미 실행 중")로 감지해 rejected_busy로 보고한다.
- MCP 재시작으로 날아간 running/queued 작업은 interrupted로 복원하며 자동 재실행하지 않는다.
"""

from __future__ import annotations

import hashlib
import json
import os
import re
import secrets
import stat
import threading
import time
from dataclasses import asdict, dataclass, field
from datetime import datetime, timezone
from pathlib import Path

from . import MCP_SCHEMA_VERSION
from .config import McpConfig
from .errors import McpError
from .logging_utils import setup_stderr_logging
from .planner_adapter import PlanRecord, require_unchanged_input
from .report_reader import check_step_report, classify_job, read_cli_report
from .runner import (
    build_cli_argv,
    cleanup_owned_hwp_processes,
    is_busy_failure,
    is_com_unavailable_failure,
    resolve_cli_executable,
    run_cli,
)
from .schemas import CONFIRMATION_TOKEN

logger = setup_stderr_logging()

_RETENTION_INTERVAL_SECONDS = 3600
_LOAD_TRANSIENT_RETRIES = 10
_LOAD_TRANSIENT_DELAY_SECONDS = 0.05
_JOB_ID = re.compile(r"[0-9a-f]{32}")
_PRIVATE_FILE = re.compile(
    r"step-\d+\.(?:json|pids\.json|std(?:out|err)\.log)"
    r"|\.step-\d+\.(?:pids\.)?json\.[a-z0-9_]+\.tmp"
)

TERMINAL_STATES = frozenset(
    {
        "succeeded",
        "partially_failed",
        "failed",
        "canceled",
        "timeout",
        "interrupted",
        "rejected_busy",
        "expired",
    }
)


def check_platform_supported() -> None:
    if os.name != "nt":
        raise McpError(
            "PLATFORM_UNSUPPORTED",
            "HwpMate 변환은 Windows + 한컴오피스 한글 환경에서만 지원됩니다.",
        )


def recheck_output(cfg: McpConfig, record: JobRecord) -> Path:
    """실행 직전 출력 폴더를 허용 정책으로 재검증한다 (TOCTOU 대응)."""
    from .policy import check_output_dir

    return check_output_dir(cfg, record.output_dir)


def recheck_input(cfg: McpConfig, input_file: str) -> Path:
    """실행 직전 입력 파일을 허용 정책으로 재검증한다 (대기 큐 동안의 경로 교체 대응)."""
    from .policy import check_input_path

    resolved = check_input_path(cfg, input_file)
    if not resolved.is_file():
        raise McpError("INPUT_NOT_FOUND", f"입력 파일을 찾을 수 없습니다: {resolved}")
    return resolved


def _utcnow_iso() -> str:
    return datetime.now(timezone.utc).isoformat()


def plan_hash(record: PlanRecord) -> str:
    digest = hashlib.sha256()
    digest.update(record.format.encode("utf-8"))
    digest.update(b"\x00" + record.output_dir.encode("utf-8"))
    for entry in record.entries:
        digest.update(
            f"\x00{entry.input_file}\x00{entry.size}\x00{entry.mtime_ns}".encode()
        )
    return digest.hexdigest()


@dataclass
class JobRecord:
    job_id: str
    format: str = ""
    output_dir: str = ""
    inputs: list[str] = field(default_factory=list)
    input_revisions: dict[str, list[int]] = field(default_factory=dict)
    idempotency_key: str = ""
    plan_hash: str = ""
    state: str = "queued"
    created_at: str = ""
    started_at: str = ""
    finished_at: str = ""
    success_count: int = 0
    failed_count: int = 0
    skipped_count: int = 0
    canceled_count: int = 0
    items: list[dict] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)
    error: dict = field(default_factory=dict)
    timed_out: bool = False

    def to_status_dict(self) -> dict:
        return {
            "schema_version": MCP_SCHEMA_VERSION,
            "ok": True,
            "job_id": self.job_id,
            "state": self.state,
            "format": self.format,
            "requested": len(self.inputs),
            "success_count": self.success_count,
            "failed_count": self.failed_count,
            "skipped_count": self.skipped_count,
            "canceled_count": self.canceled_count,
            "created_at": self.created_at,
            "started_at": self.started_at,
            "finished_at": self.finished_at,
            "error": dict(self.error),
        }


class JobManager:
    def __init__(self, cfg: McpConfig) -> None:
        self._cfg = cfg
        if cfg.max_parallel_conversions != 1:
            logger.warning(
                "max_parallel_conversions=%s 요청됐으나 단일 worker로 고정합니다.",
                cfg.max_parallel_conversions,
            )
        self._job_dir = cfg.effective_job_dir()
        self._job_dir.mkdir(parents=True, exist_ok=True)
        self._lock = threading.RLock()
        self._active: str | None = None
        self._queue: list[str] = []
        self._records: dict[str, JobRecord] = {}
        self._idem: dict[str, str] = {}
        self._next_retention_check = 0.0
        self._load_all()
        self._cleanup_retention()
        self._recover_interrupted()

    # -- persistence -----------------------------------------------------
    def _record_path(self, job_id: str) -> Path:
        return self._job_dir / f"{job_id}.json"

    def _persist(self, record: JobRecord) -> None:
        with self._lock:
            tmp = self._record_path(record.job_id).with_suffix(".tmp")
            try:
                tmp.write_text(
                    json.dumps(asdict(record), ensure_ascii=False, indent=2),
                    encoding="utf-8",
                )
                tmp.replace(self._record_path(record.job_id))
            except OSError:
                try:
                    tmp.unlink(missing_ok=True)
                except OSError:
                    pass
                raise
            if record.idempotency_key:
                key = f"{record.idempotency_key}\x00{record.plan_hash}"
                if self._idem.get(key) != record.job_id:
                    self._idem[key] = record.job_id
                    self._write_idempotency()

    def _write_idempotency(self) -> None:
        """idempotency 색인을 원자적으로 저장한다 (self._lock 보유 상태에서 호출)."""
        path = self._job_dir / "idempotency.json"
        tmp = path.with_name(f"idempotency.{secrets.token_hex(4)}.tmp")
        try:
            tmp.write_text(
                json.dumps(self._idem, ensure_ascii=False, indent=2), encoding="utf-8"
            )
            tmp.replace(path)
        except OSError as exc:
            logger.warning(
                "idempotency 색인 저장 실패(job 기록으로 재구성 가능): %s", exc
            )
            try:
                tmp.unlink(missing_ok=True)
            except OSError:
                pass

    @staticmethod
    def _read_record_text(path: Path) -> str:
        """작업 기록 파일을 읽는다. 실행 중 persist 교체와 겹친 일시적 읽기 실패는 재시도한다."""
        attempts = _LOAD_TRANSIENT_RETRIES
        while True:
            try:
                return path.read_text(encoding="utf-8")
            except OSError:
                attempts -= 1
                if attempts <= 0:
                    raise
                time.sleep(_LOAD_TRANSIENT_DELAY_SECONDS)

    def _load_all(self) -> None:
        idem_path = self._job_dir / "idempotency.json"
        if idem_path.is_file():
            try:
                loaded = json.loads(idem_path.read_text(encoding="utf-8"))
                self._idem = (
                    {str(k): str(v) for k, v in loaded.items()}
                    if isinstance(loaded, dict)
                    else {}
                )
            except (ValueError, OSError, AttributeError):
                logger.warning("idempotency 색인이 손상되어 job 기록으로 재구성합니다.")
                self._idem = {}
        for path in sorted(self._job_dir.glob("*.json")):
            if path.name == "idempotency.json":
                continue
            try:
                data = json.loads(self._read_record_text(path))
                record = JobRecord(
                    **{
                        k: data.get(k, v)
                        for k, v in asdict(JobRecord(job_id="")).items()
                    }
                )
                record.job_id = path.stem
                self._records[record.job_id] = record
            except (ValueError, OSError, TypeError):
                continue
        # 색인 파일이 없거나 손상돼도 job 기록이 원본이므로 항상 기록 기준으로 보강한다.
        rebuilt = False
        for job_id, record in self._records.items():
            if not record.idempotency_key:
                continue
            key = f"{record.idempotency_key}\x00{record.plan_hash}"
            if self._idem.get(key) != job_id:
                self._idem[key] = job_id
                rebuilt = True
        if rebuilt:
            with self._lock:
                self._write_idempotency()

    def _remove_private_files(self, directory: Path) -> None:
        try:
            info = directory.lstat()
        except FileNotFoundError:
            return
        if (
            not _JOB_ID.fullmatch(directory.name)
            or not stat.S_ISDIR(info.st_mode)
            or getattr(info, "st_file_attributes", 0) & stat.FILE_ATTRIBUTE_REPARSE_POINT
        ):
            raise OSError(f"정리할 작업 폴더를 확인할 수 없습니다: {directory}")
        entries = list(directory.iterdir())
        for entry in entries:
            info = entry.lstat()
            if (
                not _PRIVATE_FILE.fullmatch(entry.name)
                or not stat.S_ISREG(info.st_mode)
                or getattr(info, "st_file_attributes", 0) & stat.FILE_ATTRIBUTE_REPARSE_POINT
            ):
                raise OSError(f"알 수 없는 작업 내부 파일: {entry}")
        for entry in entries:
            entry.unlink(missing_ok=True)
        directory.rmdir()

    def _cleanup_retention(self) -> None:
        self._next_retention_check = time.monotonic() + _RETENTION_INTERVAL_SECONDS
        days = self._cfg.job_retention_days
        if days <= 0:
            return
        cutoff = time.time() - days * 86400
        removed = 0
        for path in sorted(self._job_dir.glob("*.tmp")):
            try:
                path.unlink()
            except OSError:
                pass
        for job_id, record in list(self._records.items()):
            if job_id == self._active or record.state not in TERMINAL_STATES:
                continue
            stamp = record.finished_at or record.created_at
            try:
                age_ok = datetime.fromisoformat(stamp).timestamp() < cutoff
            except (ValueError, TypeError):
                try:
                    age_ok = self._record_path(job_id).stat().st_mtime < cutoff
                except OSError:
                    continue
            if not age_ok:
                continue
            try:
                self._remove_private_files(self._job_dir / job_id)
                self._record_path(job_id).unlink()
            except OSError as exc:
                logger.warning("만료 작업 정리를 다음에 다시 시도합니다: %s", exc)
                continue
            del self._records[job_id]
            removed += 1
        if removed:
            with self._lock:
                self._idem = {
                    key: job_id
                    for key, job_id in self._idem.items()
                    if job_id in self._records
                }
                self._write_idempotency()
            logger.info("보존 기간 만료 job 기록 %d건을 정리했습니다.", removed)

        # 이전 버전이 작업 JSON만 정리하고 남긴 내부 파일도 보존 기간을 적용한다.
        try:
            directories = list(self._job_dir.iterdir())
        except OSError as exc:
            logger.warning("이전 작업 폴더 목록을 확인하지 못했습니다: %s", exc)
            return
        for directory in directories:
            if not _JOB_ID.fullmatch(directory.name) or directory.name in self._records:
                continue
            if self._record_path(directory.name).exists():
                continue
            try:
                if directory.lstat().st_mtime < cutoff:
                    self._remove_private_files(directory)
            except OSError as exc:
                logger.warning("만료 작업 폴더를 정리하지 못했습니다: %s", exc)

    def _recover_interrupted(self) -> None:
        changed = False
        for record in self._records.values():
            if record.state in ("queued", "running"):
                record.state = "interrupted"
                record.finished_at = record.finished_at or _utcnow_iso()
                record.error = {
                    "code": "INTERRUPTED",
                    "message": "MCP 서버 재시작으로 중단되었습니다. 파일 성공 여부가 불명확하므로 자동 재실행하지 않습니다.",
                }
                self._persist(record)
                changed = True
        if changed:
            logger.warning(
                "중단된 job을 interrupted로 복원했습니다 (자동 재실행 없음)."
            )

    # -- public API ------------------------------------------------------
    def submit(
        self, plan: PlanRecord, *, confirmation: str, idempotency_key: str
    ) -> JobRecord:
        # require_confirmation=false 는 적용하지 않는다 (config.FIXED_POLICY_VALUES).
        if confirmation != CONFIRMATION_TOKEN:
            raise McpError("CONFIRMATION_REQUIRED", "명시적 승인 토큰이 필요합니다.")
        key = str(idempotency_key or "").strip()
        if not key:
            raise McpError("CONFIRMATION_REQUIRED", "idempotency_key가 필요합니다.")
        digest = plan_hash(plan)
        with self._lock:
            if time.monotonic() >= self._next_retention_check:
                self._cleanup_retention()
            existing_id = self._idem.get(f"{key}\x00{digest}")
            if existing_id and existing_id in self._records:
                return self._records[existing_id]
            for job_id, other in self._records.items():
                if other.idempotency_key == key and other.plan_hash != digest:
                    raise McpError(
                        "IDEMPOTENCY_CONFLICT",
                        f"같은 idempotency_key로 다른 계획이 이미 제출되었습니다: {job_id}",
                    )
            if self._active is not None and len(self._queue) >= max(
                0, self._cfg.max_queued_jobs
            ):
                raise McpError(
                    "JOB_QUEUE_FULL", "대기 큐가 가득 찼습니다. 나중에 다시 요청하세요."
                )
            record = JobRecord(
                job_id=secrets.token_hex(16),
                format=plan.format,
                output_dir=plan.output_dir,
                inputs=[entry.input_file for entry in plan.entries],
                input_revisions={entry.input_file: [entry.size, entry.mtime_ns] for entry in plan.entries},
                idempotency_key=key,
                plan_hash=digest,
                state="queued",
                created_at=_utcnow_iso(),
            )
            try:
                self._persist(record)
            except OSError as exc:
                logger.warning("MCP 작업 접수 기록 저장 실패: %s", exc)
                raise McpError("JOB_STORAGE_ERROR", "작업을 기록하지 못했습니다. 저장소를 확인한 뒤 다시 제출하세요.") from exc
            self._records[record.job_id] = record
            if self._active is None:
                self._start_locked(record)
            else:
                self._queue.append(record.job_id)
            return record

    def get(self, job_id: str) -> JobRecord:
        record = self._records.get(str(job_id))
        if record is None:
            raise McpError("JOB_NOT_FOUND", f"작업을 찾을 수 없습니다: {job_id}")
        return record

    def cancel(self, job_id: str, *, confirmation: str) -> JobRecord:
        if confirmation != CONFIRMATION_TOKEN:
            raise McpError(
                "CONFIRMATION_REQUIRED", "취소에도 명시적 승인 토큰이 필요합니다."
            )
        with self._lock:
            record = self.get(job_id)
            if record.state in TERMINAL_STATES:
                return record
            if record.job_id in self._queue:
                self._queue.remove(record.job_id)
                record.state = "canceled"
                record.finished_at = _utcnow_iso()
                self._persist(record)
                return record
        raise McpError(
            "CANCELLATION_UNSUPPORTED_WHILE_RUNNING",
            "실행 중인 작업은 안전하게 취소할 수 없어 강제 종료하지 않습니다.",
        )

    # -- worker ----------------------------------------------------------
    def _start_locked(self, record: JobRecord) -> None:
        self._active = record.job_id
        thread = threading.Thread(
            target=self._run_job, args=(record.job_id,), daemon=True
        )
        thread.start()

    def _queue_expired(self, record: JobRecord) -> bool:
        limit = self._cfg.queue_wait_timeout_seconds
        if limit <= 0 or not record.created_at:
            return False
        try:
            waited = time.time() - datetime.fromisoformat(record.created_at).timestamp()
        except (ValueError, TypeError):
            return False
        return waited > limit

    def _run_job(self, job_id: str) -> None:
        try:
            record = self._records[job_id]
            if self._queue_expired(record):
                record.state = "expired"
                record.finished_at = _utcnow_iso()
                record.error = {
                    "code": "TIMEOUT",
                    "message": "대기 큐에서 만료되어 실행하지 않았습니다. 다시 preview 후 제출하세요.",
                }
                self._persist(record)
                return
            record.state = "running"
            record.started_at = _utcnow_iso()
            self._persist(record)
            self._execute(record)
        except McpError as exc:
            record = self._records[job_id]
            record.state = "failed"
            record.finished_at = _utcnow_iso()
            record.error = {"code": exc.code, "message": exc.message}
            self._persist(record)
        except Exception as exc:  # pragma: no cover - 방어적
            record = self._records[job_id]
            record.state = "failed"
            record.finished_at = _utcnow_iso()
            record.error = {"code": "INTERNAL", "message": str(exc)}
            self._persist(record)
        finally:
            with self._lock:
                if self._active == job_id:
                    self._active = None
                if self._queue:
                    next_id = self._queue.pop(0)
                    self._start_locked(self._records[next_id])

    def _execute(self, record: JobRecord) -> None:
        cfg = self._cfg
        check_platform_supported()
        output_dir = recheck_output(cfg, record)
        private_dir = self._job_dir / record.job_id
        private_dir.mkdir(parents=True, exist_ok=True)
        try:
            output_dir.mkdir(parents=True, exist_ok=True)
        except OSError as exc:
            raise McpError(
                "OUTPUT_DENIED", f"출력 폴더를 만들 수 없습니다: {exc}"
            ) from exc
        base, _ = resolve_cli_executable(cfg)
        busy_seen = False
        com_unavailable_seen = False
        stale_seen = False
        first_nonzero_returncode: int | None = None
        for index, input_file in enumerate(record.inputs):
            try:
                # 계획 이후 경로가 reparse point 등으로 바뀌었는지 실행 직전에 다시 확인한다.
                resolved = recheck_input(cfg, input_file)
                require_unchanged_input(resolved, record.input_revisions.get(input_file))
            except McpError as exc:
                stale_seen |= exc.code == "PLAN_STALE"
                self._append_failure(record, input_file, f"{exc.code}: {exc.message}")
                continue
            step_name = f"step-{index:03d}"
            report_path = private_dir / f"{step_name}.json"
            owned_pids_path = private_dir / f"{step_name}.pids.json"
            argv = build_cli_argv(
                base,
                input_path=input_file,
                format_type=record.format,
                output_dir=str(output_dir),
                report_path=str(report_path),
                retry_count=1,
                owned_pids_path=str(owned_pids_path),
            )
            run = run_cli(
                cfg,
                argv=argv,
                job_private_dir=private_dir / step_name,
                report_path=report_path,
                timeout_seconds=cfg.job_timeout_seconds,
                step_name="convert",
            )
            killed = cleanup_owned_hwp_processes(owned_pids_path)
            if killed:
                record.warnings.append(
                    f"{Path(input_file).name}: CLI가 남긴 한글 프로세스 {len(killed)}개를 정리했습니다 (PID {', '.join(map(str, killed))})."
                )
            if run.timed_out:
                record.timed_out = True
                self._append_failure(
                    record, input_file, f"제한 시간 초과({cfg.job_timeout_seconds}s)"
                )
                # 한글이 응답하지 않는 상태일 가능성이 높아 남은 파일은 실행하지 않는다.
                self._mark_not_run(
                    record,
                    record.inputs[index + 1 :],
                    "이전 파일이 제한 시간을 초과해 중단",
                )
                break
            if is_com_unavailable_failure(run) and run.returncode != 0:
                com_unavailable_seen = True
            if is_busy_failure(run) and run.returncode != 0:
                busy_seen = True
                self._append_failure(
                    record, input_file, "외부 HwpMate 실행 중 (BUSY_EXTERNAL_INSTANCE)"
                )
                self._mark_not_run(
                    record,
                    record.inputs[index + 1 :],
                    "외부 HwpMate 실행 중 (BUSY_EXTERNAL_INSTANCE)",
                )
                break
            if run.returncode != 0 and first_nonzero_returncode is None:
                first_nonzero_returncode = run.returncode
            try:
                report = read_cli_report(report_path)
            except McpError:
                self._append_failure(
                    record,
                    input_file,
                    f"REPORT_MISSING (CLI 종료 코드 {run.returncode})",
                )
                continue
            mismatch = check_step_report(
                report, expected_input=input_file, expected_format=record.format
            )
            if mismatch is not None:
                self._append_failure(
                    record,
                    input_file,
                    f"REPORT_MISMATCH ({mismatch}; CLI 종료 코드 {run.returncode})",
                )
                continue
            for item in report["items"]:
                record.items.append(item)
            summary = report["summary"]
            record.success_count += int(summary.get("success_count", 0) or 0)
            record.failed_count += int(summary.get("failed_count", 0) or 0)
            record.skipped_count += int(summary.get("skipped_count", 0) or 0)
            record.canceled_count += int(summary.get("canceled_count", 0) or 0)
            exit_conflict = (
                run.returncode != 0
                and int(summary.get("success_count", 0) or 0) > 0
                and int(summary.get("failed_count", 0) or 0) == 0
                and int(summary.get("canceled_count", 0) or 0) == 0
            )
            if exit_conflict:
                # 비정상 종료와 성공 리포트가 충돌하면 실행 오류로 기록한다.
                # 집계된 성공 행은 산출물 검증에서 실제 파일로 확인한다.
                self._append_failure(
                    record,
                    input_file,
                    f"CLI 비정상 종료(코드 {run.returncode})에도 성공 리포트가 "
                    "반환되어 실패로 기록합니다",
                )
            else:
                # ISSUE-005: 충돌한 리포트의 경고는 미검증이므로 집계하지 않는다.
                record.warnings.extend(report.get("warnings", []))
            self._persist(record)
        record.finished_at = _utcnow_iso()
        if busy_seen:
            if record.success_count == 0:
                record.state = "rejected_busy"
            else:
                record.state = "partially_failed"
            record.error = {
                "code": "BUSY_EXTERNAL_INSTANCE",
                "message": "HwpMate(GUI 또는 다른 CLI)가 실행 중이어서 일부 또는 전체 파일을 실행하지 못했습니다.",
            }
        elif record.timed_out:
            record.state = (
                "timeout" if record.success_count == 0 else "partially_failed"
            )
            record.error = {
                "code": "TIMEOUT",
                "message": "제한 시간 안에 변환이 끝나지 않아 남은 파일 실행을 중단했습니다.",
            }
        else:
            overall = {
                "summary": {
                    "success_count": record.success_count,
                    "failed_count": record.failed_count,
                    "skipped_count": record.skipped_count,
                    "canceled_count": record.canceled_count,
                }
            }
            state, _ = classify_job(first_nonzero_returncode or 0, overall)
            record.state = state
            if state in ("failed", "partially_failed"):
                if (
                    first_nonzero_returncode is not None
                    and record.success_count == 0
                    and record.failed_count == 0
                    and record.canceled_count == 0
                ):
                    record.error = {
                        "code": "CLI_EXIT_MISMATCH",
                        "message": (
                            "CLI가 비정상 종료(코드 "
                            f"{first_nonzero_returncode})했지만 집계된 "
                            "성공·실패가 없습니다."
                        ),
                    }
                elif stale_seen:
                    record.error = {"code": "PLAN_STALE", "message": "변경된 입력은 실행하지 않았습니다. 다시 preview 후 제출하세요."}
                elif com_unavailable_seen and record.success_count == 0:
                    record.error = {
                        "code": "HANCOM_UNAVAILABLE",
                        "message": "한글 COM 초기화에 실패했습니다. 한컴오피스 한글 설치·실행 상태를 확인하세요.",
                    }
                else:
                    record.error = {
                        "code": "OUTPUT_VALIDATION_FAILED",
                        "message": "일부 파일 변환에 실패했습니다.",
                    }
        self._persist(record)

    def _append_failure(self, record: JobRecord, input_file: str, detail: str) -> None:
        record.items.append(
            {
                "input": input_file,
                "outputs": [],
                "status": "실패",
                "detail": detail,
                "retry_count": 0,
            }
        )
        record.failed_count += 1
        self._persist(record)

    def _mark_not_run(self, record: JobRecord, inputs: list[str], reason: str) -> None:
        """실행하지 않은 입력도 결과에 남겨 requested 와 집계 합계가 맞도록 한다."""
        if not inputs:
            return
        for input_file in inputs:
            record.items.append(
                {
                    "input": input_file,
                    "outputs": [],
                    "status": "취소됨",
                    "detail": f"미실행: {reason}",
                    "retry_count": 0,
                }
            )
        record.canceled_count += len(inputs)
        self._persist(record)


def wait_for_state(
    manager: JobManager, job_id: str, *, timeout_seconds: float = 120.0
) -> JobRecord:
    deadline = time.time() + max(1.0, timeout_seconds)
    while time.time() < deadline:
        record = manager.get(job_id)
        if record.state in TERMINAL_STATES:
            return record
        time.sleep(0.2)
    raise TimeoutError(f"job 대기 시간 초과: {job_id}")
