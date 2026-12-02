"""실제 stdio 채널 검증: 서버 프로세스를 자식으로 띄워 JSON-RPC가 깨지지 않음을 증명한다.

설계서 §9 'stdio 독립성' — stdout에 JSON-RPC 외 문구가 섞이면 핸드셰이크가
실패하므로, 이 테스트 통과 자체가 무오염 증거다.
"""

from __future__ import annotations

import json
import os
import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[2]


def _params(config: Path) -> object:
    from mcp.client.stdio import StdioServerParameters

    return StdioServerParameters(
        command=sys.executable,
        args=["-m", "hwpmate.mcp", "--config", str(config)],
        cwd=str(ROOT),
        env=dict(os.environ),
    )


def test_live_stdio_tools_and_capabilities(tmp_path: Path) -> None:
    import anyio
    from mcp.client.session import ClientSession
    from mcp.client.stdio import stdio_client
    from mcp.types import CallToolResult, TextContent

    completed = False
    config = tmp_path / "config.toml"
    jobs = tmp_path / "jobs"
    source = tmp_path / "in"
    output = tmp_path / "out"
    source.mkdir()
    (source / "sample.hwp").write_bytes(b"synthetic CLI input")
    fake_cli = Path(__file__).with_name("fake_cli.py")
    config.write_text(
        f'job_dir = "{jobs.as_posix()}"\n'
        f'input_roots = ["{source.as_posix()}"]\n'
        f'output_roots = ["{output.as_posix()}"]\n'
        f'cli_executable = "{fake_cli.as_posix()}"\n',
        encoding="utf-8",
    )

    async def main() -> None:
        nonlocal completed
        async with stdio_client(_params(config)) as (read_stream, write_stream):  # type: ignore[arg-type]
            async with ClientSession(read_stream, write_stream) as session:
                async def call(tool_name, arguments):
                    result = await session.call_tool(tool_name, arguments)
                    assert isinstance(result, CallToolResult)
                    first = result.content[0]
                    assert isinstance(first, TextContent)
                    return json.loads(first.text)

                await session.initialize()
                tools = await session.list_tools()
                names = [tool.name for tool in tools.tools]
                assert names == [
                    "hwpmate_get_capabilities",
                    "hwpmate_list_supported_formats",
                    "hwpmate_preview_conversion",
                    "hwpmate_submit_conversion",
                    "hwpmate_get_job_status",
                    "hwpmate_get_job_result",
                    "hwpmate_cancel_job",
                    "hwpmate_validate_artifacts",
                ]
                payload = await call("hwpmate_get_capabilities", {})
                assert payload["schema_version"] == "hwpmate-mcp/v1"
                assert payload["hancom_com_probe"] == "not_run"
                if os.name == "nt":
                    plan = await call("hwpmate_preview_conversion", {
                        "input_paths": [str(source)],
                        "format": "PDF",
                        "output_dir": str(output),
                    })
                    submission = {"plan_id": plan["plan_id"], "idempotency_key": "stdio-test"}
                    denied = await call("hwpmate_submit_conversion", submission)
                    assert denied["error"]["code"] == "CONFIRMATION_REQUIRED"
                    submission["confirmation"] = "approve_non_destructive_conversion"
                    accepted = []

                    async def submit() -> None:
                        accepted.append(await call("hwpmate_submit_conversion", submission))

                    async with anyio.create_task_group() as group:
                        group.start_soon(submit)
                        group.start_soon(submit)
                    job_id = accepted[0]["job_id"]
                    assert accepted[1]["job_id"] == job_id
                    while True:
                        status = await call("hwpmate_get_job_status", {"job_id": job_id})
                        if status["state"] not in {"queued", "running"}:
                            break
                        await anyio.sleep(0.05)
                    assert status["state"] == "succeeded"
                    assert (output / "sample.pdf").is_file()
                    assert len(list(output.glob("*.pdf"))) == 1
                    result = await call("hwpmate_get_job_result", {"job_id": job_id})
                    assert result["total"] == 1
                    validation = await call("hwpmate_validate_artifacts", {"job_id": job_id})
                    assert validation["verification_state"] == "verified"
                active_job = jobs / ("a" * 32 + ".json")
                active_job.write_text('{"state":"running"}', encoding="utf-8")
                contender = await anyio.run_process(
                    [sys.executable, "-m", "hwpmate.mcp", "--config", str(config)],
                    cwd=str(ROOT), check=False,
                )
                assert contender.returncode == 2
                assert contender.stdout == b""
                assert b"JOB_STORE_BUSY" in contender.stderr
                assert json.loads(active_job.read_text(encoding="utf-8"))["state"] == "running"
                completed = True

    async def bounded() -> None:
        with anyio.fail_after(90):
            await main()

    anyio.run(bounded)
    assert completed
    restart = subprocess.run(
        [sys.executable, "-m", "hwpmate.mcp", "--config", str(config)],
        stdin=subprocess.DEVNULL, capture_output=True, cwd=ROOT, timeout=30,
    )
    assert restart.returncode == 0
    recovered = json.loads((jobs / ("a" * 32 + ".json")).read_text(encoding="utf-8"))
    assert recovered["state"] == "interrupted"
