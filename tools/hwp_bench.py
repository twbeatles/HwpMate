"""합성 배치 성능 기준선 (E7).

실제 한글 없이 앱 측 파이프라인 오버헤드를 측정한다: TaskPlanner.build_tasks
(스캔·충돌 판정)와 execute_task(백업·경로 할당·변환·검증)를 실제 코드로 실행하고
단계별 시간과 재시도·재연결 횟수를 JSON으로 저장해 반복 비교한다.

COM 실측(문서 열기/저장·PrintToPDFEx 실비용)은 tools/hwp_com_smoke.py로
실제 한글 환경에서 별도 측정한다.
"""

from __future__ import annotations

import argparse
import json
import sys
import tempfile
import time
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))


def _parse_args(argv: list[str] | None = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="HwpMate 합성 배치 성능 기준선 (실제 한글 불필요)."
    )
    parser.add_argument(
        "--sizes",
        default="1,50,200",
        help="쉼표 구분 합성 입력 건수 (기본값: 1,50,200).",
    )
    parser.add_argument("--format", default="PDF", help="목표 형식 (기본값: PDF).")
    parser.add_argument(
        "--drop-after",
        type=int,
        default=0,
        help="N건마다 연결 끊김을 흉내내 재연결을 유도한다 (0이면 없음).",
    )
    parser.add_argument(
        "--report", default="", help="기준선 JSON 저장 경로 (생략 시 stdout 출력)."
    )
    parser.add_argument(
        "--workdir", default="", help="합성 입력·출력 루트 (생략 시 임시 폴더)."
    )
    parser.add_argument(
        "--payload-bytes", type=int, default=64, help="합성 산출물 크기 (기본값: 64)."
    )
    return parser.parse_args(argv)


class FakeBenchConverter:
    """디스크에 산출물을 기록하는 계측용 엔진 (COM 없음)."""

    def __init__(self, payload: bytes, drop_after: int = 0) -> None:
        self._payload = payload
        self._drop_after = max(0, drop_after)
        self._converted = 0
        self._alive = True
        self.progid_used: str | None = "Bench.Fake"
        self.pdf_export_mode = "saveas_first"
        self.last_created_files: list[Path] = []
        self.last_output_size: int | None = None
        self.last_output_mtime: float | None = None
        self.last_save_format: str | None = None
        self.last_export_method: str | None = None

    def initialize(self, *, manage_com_apartment: bool = True) -> bool:
        del manage_com_apartment
        self._alive = True
        return True

    def cleanup(self) -> None:
        self._alive = False

    def has_owned_processes(self) -> bool:
        return False

    def kill_owned_processes(self) -> bool:
        return False

    def is_alive(self) -> bool:
        return self._alive

    def convert_file(
        self,
        input_path,
        output_path,
        format_type: str = "PDF",
        *,
        cancel_check=None,
    ) -> tuple[bool, str | None]:
        del format_type, cancel_check
        if not self._alive:
            return False, "연결 끊김 흉내(bench)"
        output = Path(str(output_path))
        output.parent.mkdir(parents=True, exist_ok=True)
        output.write_bytes(self._payload)
        self._converted += 1
        if self._drop_after and self._converted % self._drop_after == 0:
            self._alive = False
        self.last_created_files = [output]
        self.last_output_size = len(self._payload)
        try:
            self.last_output_mtime = output.stat().st_mtime
        except OSError:
            self.last_output_mtime = None
        self.last_save_format = "BENCH"
        self.last_export_method = "bench_write"
        return True, None


def _gen_tree(root: Path, size: int) -> Path:
    """기준 트리: 기본 N건 + 중복 stem·긴 이름·한글 이름 각 1건."""
    src = root / "bench-in"
    for index in range(size):
        sub = src / f"sub-{index % 10:02d}"
        sub.mkdir(parents=True, exist_ok=True)
        (sub / f"doc-{index:04d}.hwp").write_bytes(b"bench-input")
    (src / "dup-a").mkdir(parents=True, exist_ok=True)
    (src / "dup-b").mkdir(parents=True, exist_ok=True)
    (src / "dup-a" / "dup.hwp").write_bytes(b"bench-input")
    (src / "dup-b" / "dup.hwp").write_bytes(b"bench-input")
    (src / "dup-a" / "한글 문서.hwp").write_bytes(b"bench-input")
    stem_len = max(120, 245 - len(str(src)) - 12)
    (src / "dup-b" / ("L" * stem_len + ".hwp")).write_bytes(b"bench-input")
    return src


def run_bench(
    *,
    sizes: list[int],
    format_type: str,
    drop_after: int,
    payload_bytes: int,
    workdir: Path,
) -> dict:
    from hwpmate.services.task_planner import TaskPlanner
    from hwpmate.workers.conversion_worker.task_runner import (
        TaskRunOptions,
        execute_task,
    )

    results: list[dict] = []
    for size in sizes:
        case_dir = workdir / f"size-{size}"
        src = _gen_tree(case_dir, size)
        out = case_dir / "bench-out"
        out.mkdir(parents=True, exist_ok=True)

        planner = TaskPlanner()
        plan_started = time.perf_counter()
        plan = planner.build_tasks(
            is_folder_mode=True,
            format_type=format_type,
            folder_path=str(src),
            include_sub=True,
            same_location=False,
            output_path=str(out),
            overwrite=False,
            file_paths=[],
        )
        plan_seconds = time.perf_counter() - plan_started
        planner.resolve_output_conflicts(
            plan.tasks, overwrite=False, format_type=format_type
        )
        options = TaskRunOptions.from_plan(plan)
        converter = FakeBenchConverter(b"x" * payload_bytes, drop_after=drop_after)
        converter.initialize()

        events: list[tuple[int, str, float]] = []
        reconnects = 0

        def make_stage(index: int):
            def on_stage(stage: str) -> None:
                events.append((index, stage, time.perf_counter()))

            return on_stage

        def on_reconnected() -> None:
            nonlocal reconnects
            reconnects += 1

        run_started = time.perf_counter()
        used_keys: set[str] = set()
        for index, task in enumerate(plan.tasks):
            execute_task(
                task,
                converter,
                options,
                planner=planner,
                used_output_path_keys=used_keys,
                cancel_check=lambda: False,
                on_stage=make_stage(index),
                on_reconnected=on_reconnected,
            )
        run_ended = time.perf_counter()
        total_seconds = run_ended - run_started

        # 작업이 순차 실행되므로 전역 이벤트 순서대로 단계 시간을 누적한다.
        # 마지막 COM 내보내기 구간은 실행 종료 시각으로 닫는다.
        stage_seconds: dict[str, float] = {}
        stream = [(stage, at) for _, stage, at in events] + [("끝", run_ended)]
        for (stage, at), (_, next_at) in zip(stream, stream[1:]):
            if stage == "끝":
                continue
            stage_seconds[stage] = stage_seconds.get(stage, 0.0) + (
                next_at - at
            )
        retries = sum(task.retry_count for task in plan.tasks)
        done = sum(1 for task in plan.tasks if task.status == "성공")
        results.append(
            {
                "requested": size,
                "planned_tasks": len(plan.tasks),
                "planned_skipped": len(plan.skipped_tasks),
                "plan_seconds": round(plan_seconds, 4),
                "run_seconds": round(total_seconds, 4),
                "stage_seconds": {
                    stage: round(value, 4)
                    for stage, value in sorted(stage_seconds.items())
                },
                "reconnects": reconnects,
                "retries": retries,
                "succeeded": done,
                "throughput_per_s": round(done / total_seconds, 2)
                if total_seconds > 0
                else 0.0,
                "warnings": list(plan.warnings),
            }
        )
    return {
        "tool": "hwp_bench",
        "format_type": format_type,
        "drop_after": drop_after,
        "payload_bytes": payload_bytes,
        "cases": results,
    }


def main(argv: list[str] | None = None) -> int:
    args = _parse_args(argv)
    try:
        sizes = [int(part) for part in str(args.sizes).split(",") if part.strip()]
    except ValueError:
        print("[오류] --sizes는 쉼표 구분 정수여야 합니다.")
        return 1
    if not sizes or any(size < 0 for size in sizes):
        print("[오류] --sizes는 0 이상의 정수여야 합니다.")
        return 1
    if args.workdir:
        workdir = Path(args.workdir)
        workdir.mkdir(parents=True, exist_ok=True)
        payload = run_bench(
            sizes=sizes,
            format_type=str(args.format).upper(),
            drop_after=int(args.drop_after),
            payload_bytes=int(args.payload_bytes),
            workdir=workdir,
        )
    else:
        with tempfile.TemporaryDirectory(prefix="hwpmate-bench-") as temp:
            payload = run_bench(
                sizes=sizes,
                format_type=str(args.format).upper(),
                drop_after=int(args.drop_after),
                payload_bytes=int(args.payload_bytes),
                workdir=Path(temp),
            )
    text = json.dumps(payload, ensure_ascii=False, indent=2)
    if args.report:
        Path(args.report).write_text(text + "\n", encoding="utf-8")
        print(f"기준선 저장: {args.report}")
    else:
        print(text)
    for case in payload["cases"]:
        print(
            f"size={case['requested']} planned={case['planned_tasks']} "
            f"plan={case['plan_seconds']}s run={case['run_seconds']}s "
            f"{case['throughput_per_s']}/s "
            f"reconnects={case['reconnects']} retries={case['retries']}"
        )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
