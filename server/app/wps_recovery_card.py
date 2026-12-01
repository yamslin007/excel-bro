"""Private operator interface for a still-live WPS STA, with a fixed native UI."""
from __future__ import annotations

import ctypes
from ctypes import wintypes
from secrets import token_bytes
import struct
import time

from .wps_instance_strip import WpsInstanceComponent
from .capabilities import capability_int

_MAGIC = 0x45425243
_PACKET = struct.Struct('<IIIIQ16s256s512s')


class CopyData(ctypes.Structure):
    _fields_ = [('kind', ctypes.c_size_t), ('length', wintypes.DWORD), ('data', ctypes.c_void_p)]


def _label(text: str, size: int) -> bytes:
    # Leave a terminated wide string. Preserve complete UTF-16 characters.
    raw = text.replace('\0', '').encode('utf-16-le')[:size - 2]
    return raw.decode('utf-16-le', errors='ignore').encode('utf-16-le').ljust(size, b'\0')


class WpsRecoveryCard(WpsInstanceComponent):
    receiver_class = 'ExcelBro.WpsRecoveryCard.Receiver.v1'
    expected = 4
    relative_binary = 'native/wps-recovery-card/build/v4/ExcelBro.WpsRecoveryCard.xll'

    def __init__(self, session, error):
        super().__init__(session.application, error)
        self.key = token_bytes(16)
        self.document = int(self.app.Hwnd)
        if not self.document or self._pid(self.document) != self.pid:
            raise error('SESSION_RECOVERY_DOCUMENT_UNVERIFIED')
        self.receiver = self.ensure_ready()
        self.expires = 0.0
        self.exposure_ms = 0

    def _send(self, operation, *, verified=0, total=0, book='', targets=''):
        if self._pid(self.receiver) != self.pid or not self._loaded():
            raise self.error('SESSION_RECOVERY_COMPONENT_LOST')
        blob = _PACKET.pack(1, operation, verified, total, self.document, self.key,
                            _label(book, 256), _label(targets, 512))
        buffer = ctypes.create_string_buffer(blob)
        packet = CopyData(_MAGIC, len(blob), ctypes.cast(buffer, ctypes.c_void_p))
        return self._message(self.receiver, 0x4A, ctypes.addressof(packet))

    def open(self, session):
        targets = '、'.join(f'{target.name}!{target.address}' for target in session.targets)
        if self._send(1, verified=session.verified_actions, total=len(session.targets),
                      book=str(session.workbook.Name), targets=targets) != 1:
            raise self.error('SESSION_RECOVERY_CARD_UNAVAILABLE')
        # The native UI measures actual actionable exposure, not IsWindowVisible.
        # A separate wall-clock bound and the unchanged native-session lifetime
        # reclaim even an indefinitely obscured card. Never renew either lease.
        self.expires = min(session.expires, time.monotonic() +
                           capability_int('wpsNativeSession','recoveryCardMaxWaitSeconds'))

    def poll(self):
        if time.monotonic() >= self.expires:
            raise self.error('SESSION_RECOVERY_CARD_EXPIRED')
        exposure = self._send(5)
        if exposure < 1 or exposure - 1 < self.exposure_ms:
            raise self.error('SESSION_RECOVERY_COMPONENT_LOST')
        self.exposure_ms = exposure - 1
        if self.exposure_ms >= capability_int('wpsNativeSession','recoveryCardSeconds') * 1000:
            raise self.error('SESSION_RECOVERY_CARD_EXPIRED')
        result = self._send(2)
        if result < 1 or result == 10:
            raise self.error('SESSION_RECOVERY_CARD_CLOSED')
        return result == 2

    def close(self):
        self._send(4)
