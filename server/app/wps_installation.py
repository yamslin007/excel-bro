"""Installer-only WPS registration; never reads or changes workbook data."""
from __future__ import annotations

import os
import shutil
import json
import sys
import tempfile
import xml.etree.ElementTree as ET
from pathlib import Path

PLUGIN_NAME = "excel-bro-wps"
MAC_PUBLISH_PATH = Path("Library/Containers/com.kingsoft.wpsoffice.mac/Data/.kingsoft/wps/jsaddons/publish.xml")
WINDOWS_PUBLISH_PATH = Path("kingsoft/wps/jsaddons/publish.xml")


def _reject_links(path: Path) -> None:
    for candidate in (path, *path.parents):
        if candidate.is_symlink() or (hasattr(candidate, "is_junction") and candidate.is_junction()):
            raise ValueError("WPS 注册路径包含符号链接或目录联接，未修改。")


def _atomic_write(path: Path, content: bytes) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    temporary = None
    try:
        with tempfile.NamedTemporaryFile(dir=path.parent, delete=False) as output:
            temporary = output.name
            output.write(content)
            output.flush()
            os.fsync(output.fileno())
        if path.exists():
            shutil.copymode(path, temporary)
        os.replace(temporary, path)
        temporary = None
    finally:
        if temporary:
            Path(temporary).unlink(missing_ok=True)


def _registration_tree(target: Path) -> ET.Element:
    original = target.read_bytes() if target.exists() else b""
    if b"<!DOCTYPE" in original.upper() or b"<!ENTITY" in original.upper():
        raise ValueError("WPS 配置包含不支持的 XML 声明，未修改。")
    parser = ET.XMLParser(target=ET.TreeBuilder(insert_comments=True))
    root = ET.fromstring(original, parser=parser) if original else ET.Element("jsplugins")
    if root.tag != "jsplugins":
        raise ValueError("WPS 配置根节点不正确，未修改。")
    return root


def _own_entries(root: ET.Element) -> list[tuple[int, dict[str, str]]]:
    return [(index, dict(node.attrib)) for index, node in enumerate(root)
            if node.tag == "jspluginonline" and node.get("name") == PLUGIN_NAME and node.get("type") == "et"]


def _windows_registration(user_home: Path, port: int, *, remove: bool,
                          owner: Path | None, roaming_app_data: Path | None) -> Path:
    if owner is None:
        raise ValueError("Windows WPS 安装登记需要安装目录归属，未修改。")
    # APPDATA may be redirected; never substitute LOCALAPPDATA or the macOS path.
    roaming = roaming_app_data or (Path(os.environ["APPDATA"]) if os.environ.get("APPDATA")
                                   else user_home / "AppData/Roaming")
    target = roaming.absolute() / WINDOWS_PUBLISH_PATH
    journal = target.with_name("publish.xml.excel-bro-install.json")
    _reject_links(target)
    _reject_links(journal)
    owner_id = str(owner.resolve(strict=True))
    attributes = dict(name=PLUGIN_NAME, type="et", url=f"http://127.0.0.1:{port}/",
                      debug="", enable="enable_dev", install="null")
    root = _registration_tree(target)
    current = _own_entries(root)
    state = json.loads(journal.read_text(encoding="utf-8")) if journal.exists() else None
    if state is not None:
        if (state.get("version") != 1 or state.get("target") != str(target)
                or state.get("owner") != owner_id or state.get("installed") != attributes):
            raise ValueError("WPS 登记归属或安装端口与本次不一致，未修改。")
        previous = state.get("previous")
        if not isinstance(previous, list) or any(
                not isinstance(entry, list) or len(entry) != 2 or not isinstance(entry[0], int)
                or entry[0] < 0 or not isinstance(entry[1], dict)
                or not all(isinstance(k, str) and isinstance(v, str) for k, v in entry[1].items())
                or entry[1].get("name") != PLUGIN_NAME or entry[1].get("type") != "et"
                for entry in previous):
            raise ValueError("WPS 登记还原记录无效，未修改。")
        before = [tuple(entry) for entry in previous]
        is_installed = len(current) == 1 and current[0][1] == attributes
        if not is_installed and current != before:
            raise ValueError("WPS 登记已被其他操作修改，未覆盖或删除。")
        if remove:
            if is_installed:
                for node in list(root):
                    if node.tag == "jspluginonline" and node.get("name") == PLUGIN_NAME and node.get("type") == "et":
                        root.remove(node)
                for index, attrs in previous:
                    root.insert(min(index, len(root)), ET.Element("jspluginonline", attrs))
                _atomic_write(target, ET.tostring(root, encoding="utf-8", xml_declaration=True))
            journal.unlink()
            return target
        if is_installed:
            return target
    elif remove:
        # A matching name or URL alone is not proof this installer owns it.
        return target
    else:
        state = dict(version=1, target=str(target), owner=owner_id, installed=attributes, previous=current)
        # Journal first: after an interrupted XML replace, retry/rollback can
        # distinguish the untouched previous entry from our installed entry.
        _atomic_write(journal, json.dumps(state, ensure_ascii=False).encode("utf-8"))
    for node in list(root):
        if node.tag == "jspluginonline" and node.get("name") == PLUGIN_NAME and node.get("type") == "et":
            root.remove(node)
    ET.SubElement(root, "jspluginonline", attributes)
    _atomic_write(target, ET.tostring(root, encoding="utf-8", xml_declaration=True))
    return target


def update_registration(user_home: Path, port: int, *, remove: bool = False,
                        platform: str | None = None, owner: Path | None = None,
                        roaming_app_data: Path | None = None) -> Path:
    if not 1 <= port <= 65535:
        raise ValueError("WPS 端口无效。")
    home = user_home.resolve(strict=True)
    if (platform or sys.platform) == "win32":
        return _windows_registration(home, port, remove=remove, owner=owner, roaming_app_data=roaming_app_data)
    target = home / MAC_PUBLISH_PATH
    for candidate in (target, *target.parents):
        if candidate == home:
            break
        if candidate.is_symlink():
            raise ValueError("WPS 注册路径包含符号链接，未修改。")
    if not target.exists() and remove:
        return target
    original = target.read_bytes() if target.exists() else b""
    if b"<!DOCTYPE" in original.upper() or b"<!ENTITY" in original.upper():
        raise ValueError("WPS 配置包含不支持的 XML 声明，未修改。")
    parser = ET.XMLParser(target=ET.TreeBuilder(insert_comments=True))
    root = ET.fromstring(original, parser=parser) if original else ET.Element("jsplugins")
    if root.tag != "jsplugins":
        raise ValueError("WPS 配置根节点不正确，未修改。")
    owned = [node for node in root if node.tag == "jspluginonline"
             and node.get("name") == PLUGIN_NAME and node.get("type") == "et"]
    attributes = dict(name=PLUGIN_NAME, type="et", url=f"http://127.0.0.1:{port}/",
                      debug="", enable="enable_dev", install="null")
    if (remove and not owned) or (not remove and len(owned) == 1 and owned[0].attrib == attributes):
        return target
    for node in owned:
        root.remove(node)
    if not remove:
        ET.SubElement(root, "jspluginonline", attributes)
    content = ET.tostring(root, encoding="utf-8", xml_declaration=True)
    target.parent.mkdir(parents=True, exist_ok=True)
    if original:
        # Preserve the previous configuration, including unrelated plugins.
        with tempfile.NamedTemporaryFile(prefix="publish.xml.excel-bro-backup-", dir=target.parent, delete=False) as backup:
            backup.write(original)
    temporary: str | None = None
    try:
        with tempfile.NamedTemporaryFile(dir=target.parent, delete=False) as output:
            temporary = output.name
            output.write(content)
            output.flush()
            os.fsync(output.fileno())
        if target.exists():
            shutil.copymode(target, temporary)
        os.replace(temporary, target)
        temporary = None
    finally:
        if temporary:
            Path(temporary).unlink(missing_ok=True)
    return target
