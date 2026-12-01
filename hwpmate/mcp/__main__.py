"""MCP 서버 진입점: python -m hwpmate.mcp."""

from __future__ import annotations

import argparse
import sys

from . import MCP_SCHEMA_VERSION
from .config import McpConfig, McpConfigError, load_config
from .errors import McpError
from .logging_utils import setup_stderr_logging
from .server import run_stdio


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="python -m hwpmate.mcp",
        description="HwpMate 로컬 MCP 서버 (stdio 전용, 읽기 전용 미리보기 + 승인 기반 변환 실행).",
    )
    parser.add_argument(
        "--config",
        default="",
        help="MCP config.toml 경로 (기본: %%LOCALAPPDATA%%/HwpMate/mcp/config.toml).",
    )
    parser.add_argument(
        "--version", action="store_true", help="MCP 스키마 버전을 출력하고 종료합니다."
    )
    return parser


def main(argv: list[str] | None = None) -> int:
    args = build_parser().parse_args(sys.argv[1:] if argv is None else argv)
    if args.version:
        sys.stdout.write(MCP_SCHEMA_VERSION + "\n")
        return 0
    logger = setup_stderr_logging()
    try:
        cfg: McpConfig = load_config(args.config or None)
    except McpConfigError as exc:
        # stdout 은 JSON-RPC 전용이므로 원인은 stderr 한 줄로만 알린다.
        sys.stderr.write(f"[HwpMate MCP] 설정 오류로 시작하지 않습니다: {exc}\n")
        return 2
    for warning in cfg.config_warnings:
        logger.warning(warning)
    try:
        run_stdio(cfg)
    except McpError as exc:
        sys.stderr.write(f"[HwpMate MCP] {exc.code}: {exc.message}\n")
        return 2
    except OSError as exc:
        sys.stderr.write(f"[HwpMate MCP] 작업 디렉터리를 사용할 수 없습니다: {exc}\n")
        return 2
    except SystemExit as exc:
        if isinstance(exc.code, str):
            sys.stderr.write(f"[HwpMate MCP] {exc.code}\n")
            return 2
        return int(exc.code or 0)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
