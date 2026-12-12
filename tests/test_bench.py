"""E7: 합성 배치 계측 하네스 회귀 테스트."""

from __future__ import annotations

import json
import subprocess
import sys
from pathlib import Path


def test_bench_reports_stage_times_and_reconnects(tmp_path: Path) -> None:
    """동일 합성 배치를 반복 실행할 수 있는 기준선 JSON을 만든다."""
    repo_root = Path(__file__).resolve().parents[1]
    report = tmp_path / "bench.json"
    workdir = tmp_path / "work"
    proc = subprocess.run(
        [
            sys.executable,
            str(repo_root / "tools" / "hwp_bench.py"),
            "--sizes",
            "2",
            "--drop-after",
            "2",
            "--report",
            str(report),
            "--workdir",
            str(workdir),
        ],
        capture_output=True,
        text=True,
        timeout=120,
        cwd=str(repo_root),
    )
    assert proc.returncode == 0, proc.stderr
    payload = json.loads(report.read_text(encoding="utf-8"))
    assert payload["tool"] == "hwp_bench"
    assert payload["drop_after"] == 2
    (case,) = payload["cases"]
    # 기본 2건 + 중복 stem 2건 + 한글 이름 1건 + 긴 이름 1건
    assert case["requested"] == 2
    assert case["planned_tasks"] == 6
    assert case["succeeded"] == 6
    assert case["reconnects"] == 2
    assert case["plan_seconds"] >= 0
    assert case["run_seconds"] > 0
    assert case["stage_seconds"]["COM 내보내기"] > 0
    assert case["stage_seconds"]["백업 생성"] > 0
    assert case["throughput_per_s"] > 0
    outputs = list((workdir / "size-2" / "bench-out").rglob("*.pdf"))
    assert len(outputs) == 6
    assert list((workdir / "size-2").rglob("backup"))
