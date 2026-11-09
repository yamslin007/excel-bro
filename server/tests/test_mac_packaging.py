from __future__ import annotations

from pathlib import Path
import os
import shutil
import subprocess

import pytest


PROJECT_ROOT = Path(__file__).resolve().parents[2]
BUILD_SCRIPT_PATH = PROJECT_ROOT / "packaging" / "build_mac.sh"
PREINSTALL_PATH = PROJECT_ROOT / "packaging" / "mac" / "pkg-scripts" / "preinstall"
POSTINSTALL_PATH = PROJECT_ROOT / "packaging" / "mac" / "pkg-scripts" / "postinstall"
UNINSTALL_PATH = PROJECT_ROOT / "packaging" / "mac" / "uninstall.sh"
RUNTIME_PATH = PROJECT_ROOT / "packaging" / "runtime.py"
APP_DATA_PATH = PROJECT_ROOT / "server" / "app" / "app_data.py"
WORKFLOW_PATH = PROJECT_ROOT / ".github" / "workflows" / "build-mac.yml"


def _read(path: Path) -> str:
    return path.read_text(encoding="utf-8")


def test_build_script_guards_manifest_and_uses_onedir_pyinstaller() -> None:
    script = _read(BUILD_SCRIPT_PATH)

    assert "1, 0, 0, 0" in script
    assert "IconUrl 和 HighResolutionIconUrl" in script
    assert "--onedir" in script
    assert "--onefile" not in script
    assert "--noconsole" not in script
    assert "pkgbuild" in script
    assert "productbuild" in script
    assert "--identifier com.excelbro.app" in script


def test_build_script_stages_frontend_manifest_and_certificate() -> None:
    script = _read(BUILD_SCRIPT_PATH)

    assert 'Applications/Excel Bro' in script
    assert "frontend" in script
    assert "catalog/manifest.xml" in script
    assert "localhost.*" in script
    assert "uninstall.sh" in script
    assert "npm run build:wps" in script
    assert 'apps/wps-addin/dist/' in script
    assert 'wps-frontend' in script
    assert '--collect-all claude_agent_sdk' in script
    assert '--self-test' in script


def test_mac_registration_and_uninstall_use_bundled_runtime_as_desktop_user() -> None:
    assert 'sudo -u "$CONSOLE_USER" "$INSTALL_DIR/ExcelBro" --register-wps "$USER_HOME"' in _read(POSTINSTALL_PATH)
    assert '--unregister-wps' in _read(UNINSTALL_PATH)
    runtime = _read(RUNTIME_PATH)
    assert '"wps-frontend", _wps_port(bundle_root), tls=False' in runtime
    assert '"frontend", 3000, tls=True' in runtime


def test_postinstall_sideloads_manifest_into_excel_container_as_console_user() -> None:
    script = _read(POSTINSTALL_PATH)

    assert "com.microsoft.Excel/Data/Documents/wef" in script
    assert "stat -f %Su /dev/console" in script
    assert 'sudo -u "$CONSOLE_USER" mkdir -p "$WEF_DIR"' in script
    assert 'sudo -u "$CONSOLE_USER" cp "$INSTALL_DIR/manifest.xml"' in script


def test_postinstall_trusts_certificate_and_replaces_previous_ones() -> None:
    script = _read(POSTINSTALL_PATH)

    assert 'CERT_SUBJECT="Excel Bro localhost"' in script
    assert "security add-trusted-cert -d -r trustRoot" in script
    assert "security delete-certificate" in script
    assert "/Library/Keychains/System.keychain" in script


def test_postinstall_registers_launchagent_and_health_checks_with_rollback() -> None:
    script = _read(POSTINSTALL_PATH)

    assert "com.excelbro.runtime" in script
    assert "LaunchAgents" in script
    assert "launchctl bootstrap" in script
    assert "RunAtLoad" in script
    assert "http://127.0.0.1:8765/health" in script
    assert "未能启动" in script
    assert "launchctl bootout" in script


def test_preinstall_stops_runtime_and_removes_launchagent() -> None:
    script = _read(PREINSTALL_PATH)

    assert "pkill -x ExcelBro" in script
    assert "launchctl bootout" in script
    assert "com.excelbro.runtime" in script


def test_uninstall_removes_integration_but_preserves_user_configuration() -> None:
    script = _read(UNINSTALL_PATH)

    assert "launchctl bootout" in script
    assert "wef/manifest.xml" in script
    assert "security delete-certificate" in script
    assert 'rm -rf "$INSTALL_DIR"' in script
    assert "Application Support/Excel Bro" in script
    assert "保留" in script
    # 配置目录只能被提及，不能被删除
    assert 'rm -rf "$HOME/Library/Application Support' not in script


def test_runtime_uses_shared_application_support_resolver_on_macos() -> None:
    runtime = _read(RUNTIME_PATH)
    resolver = _read(APP_DATA_PATH)

    assert "from server.app.app_data import application_data_root" in runtime
    assert "data_root = application_data_root()" in runtime
    assert 'sys.platform == "darwin"' in resolver
    assert 'Path.home() / "Library" / "Application Support" / "Excel Bro"' in resolver


def test_workflow_builds_arm64_mac_installer() -> None:
    workflow = _read(WORKFLOW_PATH)

    assert "macos-15" in workflow
    assert "arm64" in workflow
    assert "workflow_dispatch" in workflow
    assert "bash packaging/build_mac.sh" in workflow
    assert "dist/Excel-Bro-Dev-Unsigned-*.pkg" in workflow
    assert "softprops/action-gh-release" not in workflow


@pytest.mark.parametrize("mode", ["release", "signed", "unknown"])
def test_unsigned_pipeline_rejects_release_before_running_any_build_tool(tmp_path, mode) -> None:
    if os.name == "nt":
        git = shutil.which("git")
        bash = Path(git).parents[1] / "bin/bash.exe" if git else None
        if not bash or not bash.exists():
            pytest.skip("Git Bash is unavailable; never substitute WSL")
    else:
        bash = shutil.which("bash")
        if not bash:
            pytest.skip("Bash unavailable")
    # The guard precedes even PROJECT_ROOT resolution and external tool calls.
    # A no-tools PATH prevents a regression from starting npm, rm or pkgbuild.
    env = {**os.environ, "MACOS_DISTRIBUTION": mode, "PATH": str(tmp_path)}
    result = subprocess.run([str(bash), "--noprofile", "--norc", str(BUILD_SCRIPT_PATH)],
                            env=env, capture_output=True, text=True, timeout=10)
    assert result.returncode == 2, result.stderr
    assert "Developer ID signing and Apple notarization are not configured" in result.stderr
    assert not list(tmp_path.iterdir())
