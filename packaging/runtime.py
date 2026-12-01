from __future__ import annotations

import logging
import json
import os
import ssl
import sys
import threading
from functools import partial
from http.server import SimpleHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path

from server.app.app_data import application_data_root


def _bundle_root() -> Path:
    return Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parents[1]))


def _certificate_root(install_root: Path) -> Path:
    return install_root / "tls" if sys.platform == "win32" else install_root


class _QuietStaticHandler(SimpleHTTPRequestHandler):
    def log_message(self, format: str, *args: object) -> None:
        logging.info("web " + format, *args)


def _frontend_server(install_root: Path, folder: str, port: int, *, tls: bool) -> ThreadingHTTPServer:
    handler = partial(
        _QuietStaticHandler,
        directory=str(install_root / folder),
    )
    server = ThreadingHTTPServer(("127.0.0.1", port), handler)
    if tls:
        try:
            certificate_root = _certificate_root(install_root)
            context = ssl.SSLContext(ssl.PROTOCOL_TLS_SERVER)
            context.load_cert_chain(certificate_root / "localhost.crt", certificate_root / "localhost.key")
            server.socket = context.wrap_socket(server.socket, server_side=True)
        except Exception:
            server.server_close()
            raise
    return server


def _wps_port(bundle_root: Path) -> int:
    config = json.loads((bundle_root / "config" / "capabilities.json").read_text(encoding="utf-8"))
    port = config["devServers"]["wpsPortCandidates"][0]
    if type(port) is not int or not 1 <= port <= 65535 or port == 3000:
        raise ValueError("WPS 安装服务端口配置无效。")
    return port


def _configure_data_directory(data_root: Path, bundle_root: Path) -> None:
    data_root.mkdir(parents=True, exist_ok=True)
    os.environ["EXCEL_BRO_CONFIG_DIR"] = str(data_root)
    os.environ["EXCEL_BRO_CAPABILITIES_PATH"] = str(bundle_root / "config" / "capabilities.json")
    if sys.platform == "win32" and not os.getenv("CLAUDE_AGENT_SDK_STATE_DIR", "").strip():
        os.environ["CLAUDE_AGENT_SDK_STATE_DIR"] = str(data_root / "sdk")


def _check_windows_sdk_startup(bundle_root: Path) -> str:
    from tempfile import TemporaryDirectory
    from claude_agent_sdk._internal.transport import subprocess_cli
    from server.app.claude_sdk_agent import _state_dir, ensure_windows_hidden_sdk_subprocesses
    from server.app.llm.config import (
        CLAUDE_SDK_MANAGED_PREFIX, load_managed_connections, selected_model_config,
        upsert_managed_connection,
    )

    if not ensure_windows_hidden_sdk_subprocesses() or not getattr(subprocess_cli.anyio, "_eb_windows_no_window", False):
        raise RuntimeError("SDK startup self-test did not arm Windows hidden subprocess protection.")

    # The self-test runs in its own process. It never reads an installed model
    # store, inherits a session path, or contacts the configured endpoint.
    with TemporaryDirectory(prefix="excel-bro-sdk-self-test-") as directory:
        os.environ.pop("CLAUDE_AGENT_SDK_STATE_DIR", None)
        data_root = Path(directory)
        _configure_data_directory(data_root, bundle_root)
        if load_managed_connections():
            raise RuntimeError("SDK startup self-test did not begin with clean settings.")
        upsert_managed_connection(
            connection_id=None, label="Synthetic installer probe",
            base_url="http://127.0.0.1:1", model="installer-probe",
            api_key="synthetic-test-value", clear_api_key=False,
            supports_vision=False, protocol="anthropic",
        )
        model_id = CLAUDE_SDK_MANAGED_PREFIX + load_managed_connections()[0].id
        selected = selected_model_config(model_id)
        if selected.adapter != "claude_agent_sdk" or _state_dir() != (data_root / "sdk").resolve():
            raise RuntimeError("SDK startup self-test did not resolve the Windows local profile.")
        return selected.adapter


def _installer_command(install_root: Path, bundle_root: Path) -> bool:
    if sys.platform == "win32" and sys.argv[1:] == ["--create-localhost-certificate"]:
        from generate_certificate import generate_windows_certificate

        generate_windows_certificate(_certificate_root(install_root))
        return True
    if len(sys.argv) == 3 and sys.argv[1] in ("--register-wps", "--unregister-wps"):
        from server.app.wps_installation import update_registration
        target = update_registration(
            Path(sys.argv[2]), _wps_port(bundle_root),
            remove=sys.argv[1] == "--unregister-wps",
            owner=install_root if sys.platform == "win32" else None,
        )
        print(f"WPS registration: {target}")
        return True
    if len(sys.argv) in (2, 3) and sys.argv[1] == "--self-test":
        import subprocess
        import claude_agent_sdk
        if sys.platform == "win32":
            os.chdir(install_root)
        from server.app.main import app
        cli = Path(claude_agent_sdk.__file__).parent / "_bundled" / ("claude.exe" if sys.platform == "win32" else "claude")
        if not cli.is_file():
            raise RuntimeError("SDK 原生 CLI 未打入安装包。")
        resources = ("frontend/index.html", "wps-frontend/index.html", "wps-frontend/ribbon.xml", "manifest.xml")
        if sys.platform == "win32":
            from server.app.wps_instance_strip import WpsInstanceComponent
            from server.app.wps_recovery_card import WpsRecoveryCard

            for component in (WpsInstanceComponent, WpsRecoveryCard):
                component.verified_binary(RuntimeError)
            resources += ("frontend/functions.js", "wps-frontend/manifest.xml", "catalog/manifest.xml")
            if not any((install_root / "Native" / "ReviewStrip").glob("*/ExcelBro.ReviewStrip.dll")):
                raise RuntimeError("Excel 原生对比条未打入安装包。")
        else:
            resources += ("localhost.crt", "localhost.key")
        for resource in resources:
            if not (install_root / resource).is_file():
                raise RuntimeError(f"安装资源缺失：{resource}")
        result = subprocess.run(
            [str(cli), "--version"], check=True, capture_output=True, text=True, timeout=60,
            creationflags=subprocess.CREATE_NO_WINDOW if sys.platform == "win32" else 0,
        )
        report = {"backend": app.title, "wpsPort": _wps_port(bundle_root), "sdkCli": result.stdout.strip(), "frontends": ["excel", "wps"]}
        if sys.platform == "win32":
            report["sdkStartupAdapter"] = _check_windows_sdk_startup(bundle_root)
        if len(sys.argv) == 3:
            Path(sys.argv[2]).write_text(json.dumps(report) + "\n", encoding="utf-8")
        else:
            print(json.dumps(report))
        return True
    if len(sys.argv) > 1:
        raise ValueError("不支持的安装器命令。")
    return False


def main() -> None:
    install_root = Path(sys.executable).resolve().parent
    bundle_root = _bundle_root()
    if _installer_command(install_root, bundle_root):
        return
    data_root = application_data_root()
    _configure_data_directory(data_root, bundle_root)
    if sys.platform == "win32":
        from server.app.claude_sdk_agent import ensure_windows_hidden_sdk_subprocesses

        ensure_windows_hidden_sdk_subprocesses()
        # The backend still checks the exact verified WPS host at each authorization.
        os.environ.setdefault("EXCEL_BRO_WPS_RECOVERY_CARD", "1")
    os.chdir(data_root)
    logging.basicConfig(
        filename=data_root / "excel-bro.log",
        level=logging.INFO,
        format="%(asctime)s %(levelname)s %(message)s",
    )
    # Bind before starting the backend: a port conflict must fail startup, not
    # leave a healthy API pointing at an unrelated frontend process.
    servers = [_frontend_server(install_root, "frontend", 3000, tls=True)]
    try:
        if sys.platform == "win32" or (install_root / "wps-frontend" / "index.html").is_file():
            servers.append(_frontend_server(install_root, "wps-frontend", _wps_port(bundle_root), tls=False))
    except Exception:
        servers[0].server_close()
        raise
    for server in servers:
        threading.Thread(target=server.serve_forever, name=f"excel-bro-web-{server.server_port}", daemon=True).start()

    import uvicorn
    from server.app.main import app

    uvicorn.run(
        app,
        host="127.0.0.1",
        port=8765,
        log_config=None,
        access_log=False,
    )


if __name__ == "__main__":
    main()
