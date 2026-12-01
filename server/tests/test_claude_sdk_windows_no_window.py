"""Regression tests for Windows hidden Claude Code CLI subprocesses (_check_claude_version and connect)."""
from __future__ import annotations

import asyncio
import json
from pathlib import Path
import subprocess
import sys
from unittest.mock import AsyncMock

import pytest

from server.app.claude_sdk_agent import (
    _options,
    _result,
    _sdk,
    ensure_windows_hidden_sdk_subprocesses,
)
from server.app.llm.config import ModelConnection, ModelNotAvailableError
from server.app.llm.errors import LLMResponseError, LLMTimeoutError
from server.app.planning_source_guard import SourceChangedDuringPlanning


@pytest.mark.skipif(sys.platform != "win32", reason="Windows-specific CREATE_NO_WINDOW behavior")
def test_both_version_probe_and_formal_query_pass_create_no_window(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    """Verify both SubprocessCLITransport._check_claude_version and connect pass CREATE_NO_WINDOW."""
    from claude_agent_sdk._internal.transport import subprocess_cli

    sdk = _sdk()
    assert getattr(subprocess_cli.anyio, "_eb_windows_no_window", False) is True

    fake_cli = tmp_path / "claude.exe"
    fake_cli.write_bytes(b"MZ")

    calls: list[tuple[list[str], dict]] = []

    class DummyStdout:
        async def receive(self) -> bytes:
            return b"2.1.281 (Claude Code)\n"

        async def aclose(self) -> None:
            pass

    class DummyStdin:
        async def send(self, _data: bytes) -> None:
            pass

        async def aclose(self) -> None:
            pass

    class DummyProcess:
        returncode = 0
        stdout = DummyStdout()
        stdin = DummyStdin()
        stderr = None
        terminate = lambda self: None  # noqa: E731
        kill = lambda self: None  # noqa: E731
        wait = AsyncMock(return_value=0)

    real_target = subprocess_cli.anyio._target

    async def spy_open_process(cmd, *args, **kwargs):
        calls.append((list(map(str, cmd)), dict(kwargs)))
        return DummyProcess()

    monkeypatch.setattr(real_target, "open_process", spy_open_process)
    monkeypatch.delenv("CLAUDE_AGENT_SDK_SKIP_VERSION_CHECK", raising=False)

    opts = sdk.ClaudeAgentOptions(cli_path=str(fake_cli), cwd=str(tmp_path))
    transport = subprocess_cli.SubprocessCLITransport("hello", opts)
    asyncio.run(transport.connect())
    asyncio.run(transport.close())

    assert len(calls) == 2, f"Expected version probe + connect, got {len(calls)}"
    version_cmd, version_kw = calls[0]
    connect_cmd, connect_kw = calls[1]
    assert version_cmd == [str(fake_cli), "-v"]
    assert version_kw.get("creationflags", 0) & subprocess.CREATE_NO_WINDOW
    assert "--output-format" in connect_cmd and "stream-json" in connect_cmd
    assert connect_kw.get("creationflags", 0) & subprocess.CREATE_NO_WINDOW


@pytest.mark.skipif(sys.platform != "win32", reason="Windows-specific consoleless parent + stdio/cancel/timeout/error verification")
def test_real_windows_stdio_cancel_timeout_and_error_with_no_console_window(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    """Drive real SubprocessCLITransport / _result through real Windows pipes (and consoleless pythonw.exe) with 0 console windows."""
    from tempfile import TemporaryDirectory

    sdk = _sdk()
    ensure_windows_hidden_sdk_subprocesses()
    with TemporaryDirectory(prefix="eb-sdk-no-win-") as outside_state:
        monkeypatch.setenv("CLAUDE_AGENT_SDK_STATE_DIR", outside_state)
        _run_real_windows_checks(tmp_path, sdk, Path(outside_state))


def _run_real_windows_checks(tmp_path: Path, sdk, outside_state: Path) -> None:

    # Compile a tiny C# console executable (IMAGE_SUBSYSTEM_WINDOWS_CUI, just like claude.exe!)
    # so SubprocessCLITransport's _is_windows_native_exe(.exe) & CreateProcess exercise real CUI spawning!
    cs_src = tmp_path / "FakeClaudeCli.cs"
    fake_exe = tmp_path / "fake_claude.exe"
    cs_src.write_text(
        r"""
using System;
using System.IO;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;
using System.Threading;

public static class FakeClaudeCli {
    [DllImport("kernel32.dll")]
    static extern IntPtr GetConsoleWindow();

    [DllImport("user32.dll")]
    static extern bool IsWindowVisible(IntPtr hWnd);

    static void ReportConsoleState(string phase) {
        string reportFile = Environment.GetEnvironmentVariable("EB_REPORT_CONSOLE_HWND_FILE");
        if (!string.IsNullOrEmpty(reportFile)) {
            IntPtr h = GetConsoleWindow();
            bool vis = (h != IntPtr.Zero) && IsWindowVisible(h);
            File.AppendAllText(reportFile, phase + "|" + h.ToInt64() + "|" + (vis ? "1" : "0") + "\n");
        }
    }

    public static int Main(string[] args) {
        if (args.Length > 0 && (args[0] == "-v" || args[0] == "--version")) {
            ReportConsoleState("version_probe");
            Console.Out.WriteLine("2.1.281 (Claude Code)");
            return 0;
        }
        ReportConsoleState("formal_query");
        string mode = Environment.GetEnvironmentVariable("EB_FAKE_CLI_MODE") ?? "ok";
        if (mode == "fail_exit") {
            Console.Error.WriteLine("simulated secret stderr token=SHOULD_NOT_LEAK");
            return 2;
        }
        string line;
        while ((line = Console.In.ReadLine()) != null) {
            if (line.Contains("\"control_request\"")) {
                Match m = Regex.Match(line, "\"request_id\"\\s*:\\s*\"([^\"]+)\"");
                if (m.Success) {
                    string reqId = m.Groups[1].Value;
                    Console.Out.WriteLine("{\"type\":\"control_response\",\"response\":{\"subtype\":\"success\",\"request_id\":\"" + reqId + "\",\"response\":{}}}");
                    Console.Out.Flush();
                }
                continue;
            }
            if (line.Contains("\"type\":\"user\"") || line.Contains("\"type\": \"user\"")) {
                if (mode == "hang") {
                    Thread.Sleep(15000);
                    return 0;
                }
                if (mode == "slow_two_messages") {
                    Console.Out.WriteLine("{\"type\":\"assistant\",\"message\":{\"id\":\"m1\",\"type\":\"message\",\"role\":\"assistant\",\"model\":\"deepseek-flash\",\"content\":[{\"type\":\"text\",\"text\":\"step1\"}],\"stop_reason\":\"end_turn\",\"usage\":{\"input_tokens\":1,\"output_tokens\":1}}}");
                    Console.Out.Flush();
                    Thread.Sleep(5000);
                }
                if (mode == "result_error") {
                    Console.Out.WriteLine("{\"type\":\"result\",\"subtype\":\"error_during_execution\",\"duration_ms\":5,\"duration_api_ms\":5,\"is_error\":true,\"num_turns\":1,\"session_id\":\"s1\",\"result\":\"boom\"}");
                    Console.Out.Flush();
                    return 0;
                }
                Console.Out.WriteLine("{\"type\":\"result\",\"subtype\":\"success\",\"duration_ms\":5,\"duration_api_ms\":5,\"is_error\":false,\"num_turns\":1,\"session_id\":\"s1\",\"result\":\"405\"}");
                Console.Out.Flush();
                return 0;
            }
        }
        return 0;
    }
}
""",
        encoding="utf-8",
    )
    csc_candidates = list(Path(r"C:\Windows\Microsoft.NET\Framework64").glob("v4.*/csc.exe"))
    assert csc_candidates, "csc.exe required on Windows"
    subprocess.run(
        [str(csc_candidates[-1]), "/nologo", "/target:exe", f"/out:{fake_exe}", str(cs_src)],
        check=True,
        capture_output=True,
        creationflags=subprocess.CREATE_NO_WINDOW,
    )

    conn = ModelConnection(
        base_url="https://api.deepseek.com/anthropic",
        model="deepseek-flash",
        api_key="test-key-never-logged",
        supports_vision=False,
        adapter="claude_agent_sdk",
    )

    def make_opts(mode: str):
        opts = _options(sdk, conn, "test system", max_turns=2)
        opts.cli_path = str(fake_exe)
        opts.env = {**opts.env, "EB_FAKE_CLI_MODE": mode}
        return opts

    # 1) Normal stdin/stdout round-trip returns "405"
    out = asyncio.run(_result(sdk, "sum B2:B3", make_opts("ok"), 10.0))
    assert out == "405"

    # 2) Timeout raises LLMTimeoutError and cleans up child process
    with pytest.raises(LLMTimeoutError):
        asyncio.run(_result(sdk, "sum B2:B3", make_opts("hang"), 0.8))

    # 3) Cancellation via stop_event breaks stream, closes child, and raises SourceChangedDuringPlanning
    stop_ev = asyncio.Event()

    async def run_and_cancel():
        async def trigger():
            await asyncio.sleep(0.25)
            stop_ev.set()

        t = asyncio.create_task(trigger())
        try:
            await _result(sdk, "sum B2:B3", make_opts("slow_two_messages"), 10.0, stop_event=stop_ev)
        finally:
            await t

    with pytest.raises(SourceChangedDuringPlanning):
        asyncio.run(run_and_cancel())

    # 4) Non-zero CLI exit raises ModelNotAvailableError and NEVER leaks stderr secret
    with pytest.raises(ModelNotAvailableError) as exc_info:
        asyncio.run(_result(sdk, "sum B2:B3", make_opts("fail_exit"), 10.0))
    assert "SHOULD_NOT_LEAK" not in str(exc_info.value)

    # 5) SDK error result propagates LLMResponseError
    with pytest.raises(LLMResponseError):
        asyncio.run(_result(sdk, "sum B2:B3", make_opts("result_error"), 10.0))

    # 6) Spawn from a real GUI-subsystem consoleless parent (pythonw.exe, matching ExcelBro.exe --noconsole)
    # and assert 0 visible console windows appear!
    pythonw = Path(sys.executable).with_name("pythonw.exe")
    if not pythonw.is_file():
        pythonw = Path(sys.base_prefix) / "pythonw.exe"
    assert pythonw.is_file(), f"pythonw.exe not found near {sys.executable}"

    probe_out = tmp_path / "pythonw-probe.json"
    probe_err = tmp_path / "pythonw-probe.err"
    child_console_log = tmp_path / "child-console.log"
    probe_script = tmp_path / "run_from_pythonw.py"
    probe_script.write_text(
        f"""
import ctypes, traceback
from pathlib import Path
try:
    import asyncio, json, os, sys
    for p in reversed({list(sys.path)!r}):
        if p and p not in sys.path:
            sys.path.insert(0, p)
    sys.path.insert(0, {str(Path(__file__).resolve().parents[2])!r})
    import win32gui
    os.environ["CLAUDE_AGENT_SDK_STATE_DIR"] = {str(outside_state / "sub")!r}
    os.environ["EB_REPORT_CONSOLE_HWND_FILE"] = {str(child_console_log)!r}
    from server.app.claude_sdk_agent import _options, _result, _sdk
    from server.app.llm.config import ModelConnection

    def visible_console_windows():
        found = []
        def cb(h, _):
            if win32gui.IsWindowVisible(h) and win32gui.GetClassName(h) in ("ConsoleWindowClass", "CASCADIA_HOSTING_WINDOW_CLASS"):
                found.append((h, win32gui.GetWindowText(h)))
        ctypes.windll.kernel32.SetLastError(0)
        win32gui.EnumWindows(cb, None)
        return found

    before = set(h for h, _ in visible_console_windows())
    sdk = _sdk()
    conn = ModelConnection("https://api.deepseek.com/anthropic", "deepseek-flash", "k", False, "claude_agent_sdk")
    opts = _options(sdk, conn, "sys", max_turns=1)
    opts.cli_path = {str(fake_exe)!r}
    opts.env = {{
        **opts.env,
        "EB_FAKE_CLI_MODE": "ok",
        "EB_REPORT_CONSOLE_HWND_FILE": {str(child_console_log)!r},
    }}
    res = asyncio.run(_result(sdk, "hi", opts, 10.0))
    after_new = [(h, t) for h, t in visible_console_windows() if h not in before]
    Path({str(probe_out)!r}).write_text(json.dumps({{"result": res, "newConsoleWindows": after_new}}), encoding="utf-8")
except BaseException:
    Path({str(probe_err)!r}).write_text(traceback.format_exc(), encoding="utf-8")
    raise
""",
        encoding="utf-8",
    )
    proc = subprocess.run([str(pythonw), str(probe_script)], timeout=20)
    err_detail = probe_err.read_text(encoding="utf-8") if probe_err.exists() else ""
    assert proc.returncode == 0, err_detail
    report = json.loads(probe_out.read_text(encoding="utf-8"))
    assert report["result"] == "405"
    assert report["newConsoleWindows"] == []
    child_entries = [line.strip().split("|") for line in child_console_log.read_text(encoding="utf-8").splitlines() if line.strip()]
    assert [e[0] for e in child_entries] == ["version_probe", "formal_query"]
    assert all(e[2] == "0" for e in child_entries), f"Visible console window created in child: {child_entries}"
