"""Window-lifetime placement receipt. No workbook data, disk state or global registration."""
import ctypes
import hashlib
from contextlib import contextmanager
from ctypes import wintypes


class PlacementUnavailable(Exception):
    pass


class WindowProperties:
    def __init__(self):
        user = ctypes.WinDLL('user32', use_last_error=True)
        self.get, self.set, self.remove = user.GetPropW, user.SetPropW, user.RemovePropW
        for fn in (self.get, self.remove):
            fn.argtypes = [wintypes.HWND, wintypes.LPCWSTR]
            fn.restype = wintypes.HANDLE
        self.set.argtypes = [wintypes.HWND, wintypes.LPCWSTR, wintypes.HANDLE]
        self.set.restype = wintypes.BOOL

    @contextmanager
    def lock(self, name):
        import win32event
        mutex = win32event.CreateMutex(None, False, 'Local\\' + name)
        try:
            if win32event.WaitForSingleObject(mutex, 3000) not in (0, 0x80):
                raise PlacementUnavailable()
            try:
                yield
            finally:
                win32event.ReleaseMutex(mutex)
        finally:
            mutex.Close()


class ReviewPlacement:
    def __init__(self, properties, source, copy):
        self.props = properties
        self.source, self.copy = source.key.hwnd, copy.key.hwnd
        identity = f'{source.workbook_hash}/{copy.review_copy_id}/{source.key.pid}/{self.source}/{copy.key.pid}/{self.copy}'
        self.name = 'ExcelBro.Layout.1.' + hashlib.sha256(identity.encode()).hexdigest()

    def read(self):
        source = self.props.get(self.source, self.name)
        copy = self.props.get(self.copy, self.name)
        if not source and not copy:
            return None
        if source != 1 or copy != 1:
            raise PlacementUnavailable()
        fields = [self.props.get(self.copy, f'{self.name}.{i}') for i in range(10)]
        if any(v is None or not 0 < v < 0x80000000 for v in fields):
            raise PlacementUnavailable()
        f = [v - 0x40000000 for v in fields]
        return f[0], f[1], tuple(f[2:4]), tuple(f[4:6]), tuple(f[6:])

    def capture(self, placement):
        with self.props.lock(self.name):
            previous = self.read()
            if previous is not None:
                return previous
            flags, show, minimized, maximized, rect = placement
            fields = (flags, show, *minimized, *maximized, *rect)
            if len(fields) != 10 or any(type(v) is not int or abs(v) >= 0x40000000 for v in fields):
                raise PlacementUnavailable()
            for i, value in enumerate(fields):
                if not self.props.set(self.copy, f'{self.name}.{i}', value + 0x40000000):
                    raise PlacementUnavailable()
            if not self.props.set(self.source, self.name, 1) or not self.props.set(self.copy, self.name, 1):
                raise PlacementUnavailable()
            if self.read() != placement:
                raise PlacementUnavailable()
            return placement
