"""Fixed, instance-only WPS UI module loaded by the documented RegisterXLL API.

No paths, handles or code arrive from WebSocket clients. The owner STA supplies
only its retained native Window objects. No worksheet operations exist here.
"""
from __future__ import annotations
import ctypes
from ctypes import wintypes
import hashlib
import json
from pathlib import Path
import struct
import uuid

MAGIC=0x45425753
PACKET=struct.Struct('<IIIIIIQQ16s')
STATES={1:'ready',2:'exit_requested',3:'closed',4:'expired',5:'unavailable',6:'unavailable',7:'unavailable',8:'unavailable'}
CLASS_NAME='ExcelBro.WpsStrip.InstanceUi.v6'

def sheets_packet(nonce:str,names:list[str],selected:int)->bytes:
    if not 1<=len(names)<=8 or len(set(names))!=len(names) or not 0<=selected<len(names):raise ValueError('Invalid navigation scope')
    encoded=[]
    for name in names:
        raw=name.encode('utf-16-le')
        if not raw or len(raw)>62 or '\0' in name:raise ValueError('Invalid worksheet label')
        encoded.append(raw.ljust(64,b'\0'))
    identity=uuid.UUID(nonce).bytes
    if not any(identity):raise ValueError('Empty strip nonce')
    return struct.pack('<IIIIII16s',MAGIC,1,4,len(names),selected,0,identity)+b''.join(encoded).ljust(512,b'\0')

def packet(operation:int,nonce:str,before:int=0,after:int=0,height:int=0,seconds:int=0)->bytes:
    if operation not in (1,2,3):raise ValueError('Unsupported strip command')
    identity=uuid.UUID(nonce).bytes
    if not any(identity):raise ValueError('Empty strip nonce')
    if operation==1:
        if before<1 or after<1 or before==after or not 24<=height<=80 or not 10<=seconds<=300:raise ValueError('Invalid strip open')
    elif before or after or height or seconds:raise ValueError('Only open accepts layout fields')
    return PACKET.pack(MAGIC,1,operation,height,seconds,0,before,after,identity)

class WpsInstanceComponent:
    receiver_class=CLASS_NAME
    expected=65542
    relative_binary='native/wps-review-strip/build/ExcelBro.WpsReviewStrip.xll'

    @classmethod
    def verified_binary(cls, error):
        path = Path(__file__).resolve().parents[2] / cls.relative_binary
        metadata = path.with_name('component.json')
        if not path.is_file() or not metadata.is_file():raise error('SESSION_STRIP_ARTIFACT_MISSING')
        manifest=json.loads(metadata.read_text(encoding='utf-8-sig'))
        if (manifest.get('filename')!=path.name or manifest.get('protocolVersion')!=1
            or manifest.get('implementationVersion')!=cls.expected
            or hashlib.sha256(path.read_bytes()).hexdigest()!=manifest.get('sha256')):
            raise error('SESSION_STRIP_ARTIFACT_MISMATCH')
        return path

    def __init__(self,application,error):
        self.app,self.error=application,error
        self.path=self.verified_binary(error)
        self.user=ctypes.WinDLL('user32',use_last_error=True)
        self.user.FindWindowExW.argtypes=[wintypes.HWND,wintypes.HWND,wintypes.LPCWSTR,wintypes.LPCWSTR]
        self.user.FindWindowExW.restype=wintypes.HWND
        self.user.SendMessageTimeoutW.argtypes=[wintypes.HWND,wintypes.UINT,ctypes.c_size_t,ctypes.c_ssize_t,wintypes.UINT,wintypes.UINT,ctypes.POINTER(ctypes.c_size_t)]
        self.user.SendMessageTimeoutW.restype=ctypes.c_ssize_t
        self.user.GetWindowThreadProcessId.argtypes=[wintypes.HWND,ctypes.POINTER(wintypes.DWORD)]
        self.user.GetWindowThreadProcessId.restype=wintypes.DWORD
        self.pid=self._pid(int(application.Hwnd))
        import win32api,win32process
        handle=win32api.OpenProcess(0x410,False,self.pid)
        try:
            if Path(win32process.GetModuleFileNameEx(handle,0)).name.lower()!='et.exe':raise error('SESSION_STRIP_HOST_MISMATCH')
        finally:handle.Close()
    def _pid(self,hwnd):
        value=wintypes.DWORD();self.user.GetWindowThreadProcessId(hwnd,ctypes.byref(value));return value.value
    def _find(self):
        previous=None;matches=[]
        while True:
            previous=self.user.FindWindowExW(ctypes.c_void_p(-3),previous,self.receiver_class,None)
            if not previous:break
            if self._pid(previous)==self.pid:matches.append(previous)
        if len(matches)>1:raise self.error('SESSION_STRIP_RECEIVER_AMBIGUOUS')
        return matches[0] if matches else None
    def _message(self,hwnd,message,lparam=0):
        value=ctypes.c_size_t()
        if not self.user.SendMessageTimeoutW(hwnd,message,0,lparam,2,3000,ctypes.byref(value)):
            raise self.error('SESSION_STRIP_TIMEOUT')
        return value.value
    def _loaded(self):
        import win32api,win32process
        handle=win32api.OpenProcess(0x410,False,self.pid)
        try:
            modules=win32process.EnumProcessModules(handle)
            retained=getattr(self,'_module_handle',None)
            if retained is not None:
                # Re-prove membership and the actual filename every command.
                # Only the module address is retained, never a cached true/lease.
                return retained in modules and Path(win32process.GetModuleFileNameEx(handle,retained)).resolve()==self.path.resolve()
            for module in modules:
                if Path(win32process.GetModuleFileNameEx(handle,module)).resolve()==self.path.resolve():
                    self._module_handle=module
                    return True
            return False
        finally:handle.Close()
    def ensure_ready(self):
        if self._pid(int(self.app.Hwnd))!=self.pid:raise self.error('SESSION_STRIP_HOST_CHANGED')
        if not self._find():
            if self.app.RegisterXLL(str(self.path)) is not True:raise self.error('SESSION_STRIP_LOAD_REJECTED')
        receiver=self._find()
        if not receiver or not self._loaded() or self._message(receiver,0x8000+0x51)!=self.expected:
            raise self.error('SESSION_STRIP_VERSION_UNVERIFIED')
        return receiver


class WpsInstanceStrip(WpsInstanceComponent):
    @property
    def ProtocolVersion(self):return 1
    @property
    def FactoryReady(self):
        self.ensure_ready();return True
    @property
    def ImplementationVersion(self):return '1.0.0.6-instance-xll'
    def _command(self,payload):
        class CopyData(ctypes.Structure):
            _fields_=[('dwData',ctypes.c_size_t),('cbData',wintypes.DWORD),('lpData',ctypes.c_void_p)]
        self.ensure_ready();buffer=ctypes.create_string_buffer(payload);data=CopyData(MAGIC,len(payload),ctypes.cast(buffer,ctypes.c_void_p))
        value=self._message(self._find(),0x4A,ctypes.addressof(data))
        operation=struct.unpack_from('<III',payload)[2]
        if operation==2 and 100<=value<108:return f'navigate:{value-100}'
        if value not in STATES:raise self.error('SESSION_STRIP_COMMAND_REJECTED')
        if operation in (1,4) and value in (5,6,7,8):
            raise self.error({5:'SESSION_STRIP_OWNER_CHANGED',6:'SESSION_STRIP_BUSY',
                              7:'SESSION_STRIP_VIEWPORT_UNSUPPORTED',8:'SESSION_STRIP_BUTTON_CLIPPED'}[value])
        return STATES[value]
    def ConfigureSheets(self,nonce,names,selected):
        if self._command(sheets_packet(nonce,names,selected))!='ready':raise self.error('SESSION_STRIP_NAVIGATION_UNVERIFIED')
    def OpenComparison(self,before,after,nonce,height,seconds):
        return self._command(packet(1,nonce,int(before.Hwnd),int(after.Hwnd),height,seconds))
    def ReadState(self,nonce):return self._command(packet(2,nonce))
    def CloseComparison(self,nonce):
        if self._command(packet(3,nonce))!='closed':raise self.error('SESSION_STRIP_CLOSE_UNVERIFIED')
