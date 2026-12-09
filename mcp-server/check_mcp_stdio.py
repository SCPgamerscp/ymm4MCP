"""Real, read-only MCP stdio handshake for installed ymm4MCP (#22).

Starts the installed server exactly as Claude Desktop would, negotiates the
MCP protocol, discovers tools, and can check plugin status through the installed
MCP server. It only calls a read-only status operation and never logs credentials.
"""
from __future__ import annotations

import os
from pathlib import Path

import anyio
from mcp import ClientSession, StdioServerParameters
from mcp.client.stdio import stdio_client

from check_connection import MAX_STATUS_JSON_BYTES, parse_status_json

REQUIRED_TOOLS = frozenset({
    "ymm4_interact", "ymm4_preview", "ymm4_analyze_video"
})


class McpStdioProbeError(RuntimeError):
    pass


def check_stdio(python: Path, server: Path, *, env: dict[str, str],
                timeout_seconds: float = 20.0, expected_port: int | None = None) -> dict:
    """Verify the stdio handshake and, when requested, a read-only status call."""
    if (not python.is_file() or not server.is_file() or
            not isinstance(env, dict) or
            any(not isinstance(k, str) or not isinstance(v, str)
                for k, v in env.items()) or
            not 0 < timeout_seconds <= 60 or
            (expected_port is not None and
             (type(expected_port) is not int or not 1 <= expected_port <= 65535))):
        raise McpStdioProbeError("MCP stdio probe inputs are invalid")

    async def run() -> dict:
        params = StdioServerParameters(
            command=str(python), args=[str(server)], env=env)
        # Child stderr may contain local paths or secrets; never relay it.
        with open(os.devnull, "w", encoding="utf-8") as errlog:
            with anyio.fail_after(timeout_seconds):
                async with stdio_client(params, errlog=errlog) as (read, write):
                    async with ClientSession(read, write) as session:
                        initialized = await session.initialize()
                        info = getattr(initialized, "serverInfo", None)
                        if getattr(info, "name", None) != "ymm4-mcp":
                            raise McpStdioProbeError("Unexpected MCP server identity")
                        listed = await session.list_tools()
                        names = {tool.name for tool in listed.tools}
                        # Advanced tool is intentionally hidden unless enabled.
                        if not REQUIRED_TOOLS.issubset(names):
                            raise McpStdioProbeError("Required MCP tools unavailable")
                        report = {"tool_count": len(names)}
                        if expected_port is not None:
                            status_result = await session.call_tool(
                                "ymm4_interact", arguments={"action": "get_info", "sub_action": "status"})
                            content = status_result.content
                            if (status_result.isError or len(content) != 1 or
                                    content[0].type != "text" or
                                    len(content[0].text) > MAX_STATUS_JSON_BYTES):
                                raise McpStdioProbeError("Installed MCP server could not read YMM4 status")
                            try:
                                body = content[0].text
                                if len(body.encode("utf-8")) > MAX_STATUS_JSON_BYTES:
                                    raise ValueError("Oversized YMM4 status")
                                status = parse_status_json(body)
                            except ValueError:
                                raise McpStdioProbeError("Installed MCP server returned invalid YMM4 status") from None
                            if (not isinstance(status, dict) or status.get("status") != "running" or
                                    ("success" in status and status["success"] is not True) or
                                    "error" in status or "error_code" in status or
                                    status.get("outcome_unknown", False) is not False):
                                raise McpStdioProbeError("Installed MCP server returned an unconfirmed YMM4 status")
                            if type(status.get("port")) is not int or status["port"] != expected_port:
                                raise McpStdioProbeError("Installed MCP server did not reach YMM4 on the expected port")
                            report["status_port"] = status["port"]
                            if "version" in status:
                                version = status["version"]
                                if (not isinstance(version, str) or not version
                                        or len(version) > 128 or not version.isprintable()):
                                    raise McpStdioProbeError("Installed MCP server returned an invalid YMM4 version")
                                report["status_version"] = version
                        return report

    try:
        return anyio.run(run)
    except Exception as exc:
        # Only exception *class names* are safe to report. SDK/process error
        # messages can include local paths or profile credentials.
        def classes(error):
            if isinstance(error, BaseExceptionGroup):
                return {name for inner in error.exceptions for name in classes(inner)}
            return {type(error).__name__}
        def known(error):
            if isinstance(error, McpStdioProbeError):
                return [str(error)]
            if isinstance(error, BaseExceptionGroup):
                return [msg for inner in error.exceptions for msg in known(inner)]
            return []
        reasons = ",".join(known(exc) or sorted(classes(exc)))
        raise McpStdioProbeError(
            "Installed MCP server did not complete stdio initialization "
            f"and acceptance checks ({reasons})") from None
