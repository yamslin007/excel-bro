from __future__ import annotations

import xml.etree.ElementTree as ET
from pathlib import Path

import pytest

from server.app.wps_installation import MAC_PUBLISH_PATH, WINDOWS_PUBLISH_PATH, update_registration


def test_registration_merges_preserves_other_plugins_and_is_idempotent(tmp_path: Path) -> None:
    path = tmp_path / MAC_PUBLISH_PATH
    path.parent.mkdir(parents=True)
    original = b'<jsplugins><!--keep--><jspluginonline name="other" type="et" url="https://example.com/"/><jspluginonline name="excel-bro-wps" type="wps" url="https://example.com/word"/></jsplugins>'
    path.write_bytes(original)
    update_registration(tmp_path, 3889, platform="darwin")
    installed = path.read_bytes()
    root = ET.fromstring(installed)
    assert root.find("./jspluginonline[@name='other']").get("url") == "https://example.com/"
    assert root.find("./jspluginonline[@type='wps']").get("url") == "https://example.com/word"
    assert root.find("./jspluginonline[@name='excel-bro-wps'][@type='et']").get("url") == "http://127.0.0.1:3889/"
    assert b"<!--keep-->" in installed
    backups = list(path.parent.glob("publish.xml.excel-bro-backup-*"))
    assert len(backups) == 1 and backups[0].read_bytes() == original
    update_registration(tmp_path, 3889, platform="darwin")
    assert path.read_bytes() == installed
    assert len(list(path.parent.glob("publish.xml.excel-bro-backup-*"))) == 1
    update_registration(tmp_path, 3889, remove=True, platform="darwin")
    remaining = ET.fromstring(path.read_bytes())
    assert len(remaining) == 2
    assert remaining.find("./jspluginonline[@type='wps']") is not None


def test_updates_duplicate_own_entries_without_deleting_unrelated(tmp_path: Path) -> None:
    path = tmp_path / MAC_PUBLISH_PATH
    path.parent.mkdir(parents=True)
    path.write_text('<jsplugins><jspluginonline name="excel-bro-wps" type="et" url="http://127.0.0.1:3987/"/><jspluginonline name="excel-bro-wps" type="et"/><jsplugin name="other"/></jsplugins>')
    update_registration(tmp_path, 3889, platform="darwin")
    root = ET.fromstring(path.read_bytes())
    assert len(root.findall("jspluginonline")) == 1
    assert root.find("./jsplugin[@name='other']") is not None


@pytest.mark.parametrize("content", [b"<broken", b"<other/>", b'<!DOCTYPE jsplugins [<!ENTITY x "data">]><jsplugins>&x;</jsplugins>'])
def test_invalid_existing_configuration_is_never_overwritten(tmp_path: Path, content: bytes) -> None:
    path = tmp_path / MAC_PUBLISH_PATH
    path.parent.mkdir(parents=True)
    path.write_bytes(content)
    with pytest.raises((ValueError, ET.ParseError)):
        update_registration(tmp_path, 3889, platform="darwin")
    assert path.read_bytes() == content


def test_uninstall_without_registration_is_noop(tmp_path: Path) -> None:
    update_registration(tmp_path, 3889, remove=True, platform="darwin")
    assert not (tmp_path / MAC_PUBLISH_PATH).exists()


def test_symlink_configuration_is_not_modified(tmp_path: Path) -> None:
    other = tmp_path / "other.xml"
    other.write_text("<jsplugins/>")
    path = tmp_path / MAC_PUBLISH_PATH
    path.parent.mkdir(parents=True)
    try:
        path.symlink_to(other)
    except OSError:
        pytest.skip("Host does not permit symlink creation")
    with pytest.raises(ValueError, match="符号链接"):
        update_registration(tmp_path, 3889, platform="darwin")
    assert other.read_text() == "<jsplugins/>"


def _windows_paths(tmp_path: Path):
    owner = tmp_path / "install"
    owner.mkdir()
    roaming = tmp_path / "redirected-roaming"
    return owner, roaming, roaming / WINDOWS_PUBLISH_PATH


def test_windows_install_restore_preserves_original_binding_and_foreign_edits(tmp_path: Path) -> None:
    owner, roaming, path = _windows_paths(tmp_path)
    path.parent.mkdir(parents=True)
    path.write_text('<jsplugins><!--keep--><jspluginonline name="excel-bro-wps" type="et" url="http://127.0.0.1:3988/instance-v2/"/><jspluginonline name="foreign" type="et" url="https://example.com/"/></jsplugins>')
    def update(**kwargs):
        return update_registration(tmp_path, 3988, platform="win32", owner=owner, roaming_app_data=roaming, **kwargs)
    assert update() == path
    installed = path.read_bytes()
    update()
    assert path.read_bytes() == installed
    assert not (tmp_path / MAC_PUBLISH_PATH).exists()
    root = ET.fromstring(installed)
    assert root.find("./jspluginonline[@name='excel-bro-wps']").get("url") == "http://127.0.0.1:3988/"
    root.find("./jspluginonline[@name='foreign']").set("url", "https://example.com/changed")
    ET.SubElement(root, "jspluginonline", name="added-later", type="et")
    path.write_bytes(ET.tostring(root))
    update(remove=True)
    restored = ET.fromstring(path.read_bytes())
    assert restored.find("./jspluginonline[@name='excel-bro-wps']").get("url") == "http://127.0.0.1:3988/instance-v2/"
    assert restored.find("./jspluginonline[@name='foreign']").get("url") == "https://example.com/changed"
    assert restored.find("./jspluginonline[@name='added-later']") is not None
    assert not path.with_name("publish.xml.excel-bro-install.json").exists()
    final = path.read_bytes()
    update(remove=True)
    assert path.read_bytes() == final


def test_windows_uninstall_never_claims_unjournaled_same_name_or_url(tmp_path: Path) -> None:
    owner, roaming, path = _windows_paths(tmp_path)
    path.parent.mkdir(parents=True)
    original = b'<jsplugins><jspluginonline name="excel-bro-wps" type="et" url="http://127.0.0.1:3988/"/></jsplugins>'
    path.write_bytes(original)
    update_registration(tmp_path, 3988, remove=True, platform="win32", owner=owner, roaming_app_data=roaming)
    assert path.read_bytes() == original


def test_windows_other_installer_or_rebound_registration_is_not_overwritten(tmp_path: Path) -> None:
    owner, roaming, path = _windows_paths(tmp_path)
    update_registration(tmp_path, 3988, platform="win32", owner=owner, roaming_app_data=roaming)
    original = path.read_bytes()
    another = tmp_path / "another-install"
    another.mkdir()
    with pytest.raises(ValueError, match="归属"):
        update_registration(tmp_path, 3988, platform="win32", owner=another, roaming_app_data=roaming)
    assert path.read_bytes() == original
    root = ET.fromstring(original)
    root[0].set("url", "http://127.0.0.1:3991/")
    path.write_bytes(ET.tostring(root))
    changed = path.read_bytes()
    for remove in (False, True):
        with pytest.raises(ValueError, match="其他操作"):
            update_registration(tmp_path, 3988, platform="win32", owner=owner, roaming_app_data=roaming, remove=remove)
        assert path.read_bytes() == changed


def test_windows_interrupted_install_can_retry_or_roll_back(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    from server.app import wps_installation as module
    owner, roaming, path = _windows_paths(tmp_path)
    original_write = module._atomic_write
    def fail_publish(target: Path, content: bytes):
        if target == path:
            raise OSError("synthetic replace failure")
        original_write(target, content)
    monkeypatch.setattr(module, "_atomic_write", fail_publish)
    with pytest.raises(OSError, match="synthetic"):
        update_registration(tmp_path, 3988, platform="win32", owner=owner, roaming_app_data=roaming)
    assert not path.exists()
    assert path.with_name("publish.xml.excel-bro-install.json").is_file()
    monkeypatch.setattr(module, "_atomic_write", original_write)
    update_registration(tmp_path, 3988, platform="win32", owner=owner, roaming_app_data=roaming)
    assert ET.fromstring(path.read_bytes())[0].get("name") == "excel-bro-wps"
    update_registration(tmp_path, 3988, remove=True, platform="win32", owner=owner, roaming_app_data=roaming)
    assert len(ET.fromstring(path.read_bytes())) == 0


def test_windows_missing_owner_and_invalid_xml_fail_without_changes(tmp_path: Path) -> None:
    owner, roaming, path = _windows_paths(tmp_path)
    with pytest.raises(ValueError, match="归属"):
        update_registration(tmp_path, 3988, platform="win32", roaming_app_data=roaming)
    path.parent.mkdir(parents=True)
    path.write_bytes(b"<broken")
    with pytest.raises(ET.ParseError):
        update_registration(tmp_path, 3988, platform="win32", owner=owner, roaming_app_data=roaming)
    assert path.read_bytes() == b"<broken"
    assert not path.with_name("publish.xml.excel-bro-install.json").exists()
