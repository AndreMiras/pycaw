from ctypes import WinDLL, c_void_p, cast
from ctypes.wintypes import LPWSTR

_CoTaskMemFree = WinDLL("ole32").CoTaskMemFree
_CoTaskMemFree.argtypes = [c_void_p]
_CoTaskMemFree.restype = None


class CoTaskMemLPWSTR(LPWSTR):
    """
    `LPWSTR` returned through an `[out]` parameter that the caller has to free
    with `CoTaskMemFree`.

    ctypes calls `__ctypes_from_outparam__` to convert an `[out]` parameter to
    the value the method returns, so the string is copied to a `str` and the
    original is freed there.
    """

    def __ctypes_from_outparam__(self):
        try:
            return self.value
        finally:
            _CoTaskMemFree(cast(self, c_void_p))
