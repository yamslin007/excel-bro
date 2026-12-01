"""原生对比条（ExcelBro.ReviewStrip）的按用户 COM 登记：判定 + 修复。

为什么需要这个模块：宿主只在**启动时**按登记表列出 COM 加载项，之后 `Update()`
只会**新增**已登记的项，从不会把消失的项补回来（本机实证：登记前启动的 Excel
`Update()` 后 5 项→6 项；把登记删掉后 `Update()` 仍保留 6 项）。所以「同一份安装、
日常打开却漏载」只可能是登记在那一刻不完整：宿主键、两个类的 InprocServer32、
或其中的 CodeBase 指向了不存在的文件。宿主不会报错，只会静默少一项。

判据与写入口分开：这里只做**只读判定**（本模块），写登记只走
`native/review-strip/register.ps1 -Ensure`（唯一的写入口，单端实现、供安装器与
运行期共用）。人工调用同样可以，不需要另写一份注册表布局。
"""
from __future__ import annotations

import json
import logging
import os
import subprocess
import sys
import threading
import time
from pathlib import Path

logger = logging.getLogger(__name__)

COMPONENT_FILENAME = 'ExcelBro.ReviewStrip.dll'
PROGID = 'ExcelBro.ReviewStrip.Connect'
HOST_KEY = r'Software\Microsoft\Office\Excel\Addins\ExcelBro.ReviewStrip.Connect'
CLASS_IDS = ('{18A068D2-FCA2-43DC-BD24-060F9F63E15F}', '{47B854FD-87A4-4081-AC26-83DBCC115D76}')
# 两个注册表视图都要有：Excel 可能是 32 位也可能是 64 位。HKCU 的 Office\Excel\Addins
# 不随视图重定向，Software\Classes 会 —— 所以两个视图各有自己的类键。
VIEWS = (('64', 0x0100), ('32', 0x0200))  # KEY_WOW64_64KEY / KEY_WOW64_32KEY
SCRIPT = Path('native') / 'review-strip' / 'register.ps1'
RETRY_SECONDS = 60.0

_lock = threading.Lock()
_last_attempt: dict[str, float] = {}


def _project_root() -> Path:
    return Path(__file__).resolve().parents[2]


def register_script() -> Path | None:
    """固定脚本位置；安装版没有仓库目录时返回 None（那种情况由安装时登记负责）。"""
    candidate = _project_root() / SCRIPT
    return candidate if candidate.is_file() else None


def _winreg():
    if sys.platform != 'win32':
        return None
    try:
        import winreg  # noqa: PLC0415 - Windows-only, imported lazily
    except ImportError:  # pragma: no cover - 非 Windows
        return None
    return winreg


def _local_path(codebase) -> Path | None:
    if not codebase:
        return None
    value = str(codebase)
    if value.lower().startswith('file:'):
        value = value[8:].lstrip('/').replace('/', os.sep)
        return Path(value)
    return Path(value)


def registered_codebases() -> list[str]:
    """两个视图里两个类各自登记的 CodeBase（只读）。"""
    winreg = _winreg()
    if winreg is None:
        return []
    found: list[str] = []
    for _name, view in VIEWS:
        for class_id in CLASS_IDS:
            path = rf'Software\Classes\CLSID\{class_id}\InprocServer32'
            try:
                key = winreg.OpenKey(winreg.HKEY_CURRENT_USER, path, 0, winreg.KEY_READ | view)
            except OSError:
                continue
            try:
                found.append(str(winreg.QueryValueEx(key, 'CodeBase')[0]))
            except OSError:
                pass
            finally:
                winreg.CloseKey(key)
    return found


def _host_key_present(view: int) -> bool:
    winreg = _winreg()
    if winreg is None:
        return False
    try:
        key = winreg.OpenKey(winreg.HKEY_CURRENT_USER, HOST_KEY, 0, winreg.KEY_READ | view)
    except OSError:
        return False
    winreg.CloseKey(key)
    return True


def registration_gaps(component: Path | None) -> list[str]:
    """登记缺口清单。空列表 = 完整。

    `component` 只用来确认「本机确实有一份可登记的组件」，不参与逐键比对：
    指向另一份存在的同组件文件（另一份安装、开发构建）不是缺口——修登记不该
    把一份好的登记改指到别处，只该把「键缺失 / CodeBase 悬空」补起来。
    """
    winreg = _winreg()
    if winreg is None:
        return ['unsupported-platform']
    if component is None:
        return ['component-missing']
    gaps: list[str] = []
    for name, view in VIEWS:
        if not _host_key_present(view):
            gaps.append(f'{name}:host-key')
        for class_id in CLASS_IDS:
            path = rf'Software\Classes\CLSID\{class_id}\InprocServer32'
            try:
                key = winreg.OpenKey(winreg.HKEY_CURRENT_USER, path, 0, winreg.KEY_READ | view)
            except OSError:
                gaps.append(f'{name}:class:{class_id}')
                continue
            try:
                codebase = str(winreg.QueryValueEx(key, 'CodeBase')[0] or '')
            except OSError:
                codebase = ''
            finally:
                winreg.CloseKey(key)
            target = _local_path(codebase)
            if not codebase or target is None or not target.is_file():
                gaps.append(f'{name}:codebase:{class_id}')
    return gaps


def _install_layout_components() -> list[Path]:
    root = Path(os.environ.get('LOCALAPPDATA', '')) / 'Programs' / 'Excel Bro' / 'Native' / 'ReviewStrip'
    if not root.is_dir():
        return []
    found = [path for path in root.glob(f'*/{COMPONENT_FILENAME}') if path.is_file()]
    return sorted(found, key=lambda path: path.parent.name, reverse=True)


def _repo_build_components() -> list[Path]:
    root = _project_root()
    candidates = [
        root / 'outputs' / 'native-review-strip-build' / COMPONENT_FILENAME,
        root / 'native' / 'review-strip' / 'build' / COMPONENT_FILENAME,
        root / '.tmp' / 'native-build' / COMPONENT_FILENAME,
    ]
    return [path for path in candidates if path.is_file()]


def resolve_component() -> Path | None:
    """修复目标：已登记且存在的 → 安装目录里的 → 仓库构建产物。

    顺序保证「修登记」不会把一份好的登记改指到开发产物；反过来，悬空登记会被
    改指到本机真实存在的那一份。
    """
    for codebase in registered_codebases():
        target = _local_path(codebase)
        if target and target.is_file() and target.name == COMPONENT_FILENAME:
            return target
    for path in _install_layout_components():
        return path
    for path in _repo_build_components():
        return path
    return None


def _powershell() -> str:
    return str(Path(os.environ.get('SystemRoot', r'C:\Windows')) / 'System32' / 'WindowsPowerShell' / 'v1.0' / 'powershell.exe')


def run_register_script(component: Path, *, ensure: bool = True) -> dict:
    """唯一的写入口。读回的是脚本自己打印的 JSON，不在这里重算状态。"""
    script = register_script()
    if script is None:
        return {'state': 'unavailable', 'reason': 'register-script-missing'}
    command = [_powershell(), '-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', str(script),
               '-AssemblyPath', str(component), '-HostKind', 'Excel']
    if ensure:
        command.append('-Ensure')
    try:
        completed = subprocess.run(command, capture_output=True, text=True, timeout=60, check=False)
    except (OSError, subprocess.SubprocessError) as exc:
        return {'state': 'failed', 'reason': type(exc).__name__}
    payload: dict = {'state': 'failed', 'reason': f'exit-{completed.returncode}'}
    stdout = (completed.stdout or '').strip()
    if stdout:
        try:
            payload = json.loads(stdout[stdout.index('{'):stdout.rindex('}') + 1])
        except (ValueError, json.JSONDecodeError):
            payload = {'state': 'failed', 'reason': 'unparsable-output'}
    if completed.returncode != 0:
        payload['reason'] = payload.get('reason') or (completed.stderr or '').strip()[:200] or 'non-zero-exit'
    return payload


def _normalize(payload: dict) -> dict:
    """脚本输出是 PascalCase 的 JSON；对外统一成小写键，避免调用方各猜一套字段名。"""
    return {
        'state': str(payload.get('State') or payload.get('state') or 'failed').lower(),
        'repaired': payload.get('Repaired') or [],
        'keptExisting': payload.get('KeptExisting') or [],
        'remainingGaps': payload.get('RemainingGaps') or [],
        'raw': payload,
    }


def ensure_registration(clock=time.monotonic) -> dict:
    """按需修复一次；同一进程内 `RETRY_SECONDS` 内只尝试一次，避免每点一次都起进程。"""
    if _winreg() is None or register_script() is None:
        return {'state': 'unavailable'}
    component = resolve_component()
    if component is None:
        return {'state': 'unavailable', 'reason': 'component-missing'}
    gaps = registration_gaps(component)
    if not gaps:
        return {'state': 'complete', 'component': str(component)}
    with _lock:
        now = clock()
        if now - _last_attempt.get('at', 0.0) < RETRY_SECONDS:
            return {'state': 'throttled', 'gaps': gaps}
        _last_attempt['at'] = now
    logger.info('native_review_strip registration=gaps gaps=%s component=%s', ','.join(gaps), component)
    result = _normalize(run_register_script(component, ensure=True))
    result['component'] = str(component)
    result['gapsBefore'] = gaps
    logger.info('native_review_strip registration=%s remaining=%s',
                result['state'], result['remainingGaps'])
    return result


def reset_attempts() -> None:
    with _lock:
        _last_attempt.clear()
