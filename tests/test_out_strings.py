"""
Verifies strings allocated by Windows for the caller are freed once copied.
"""

from ctypes import (
    POINTER,
    WinDLL,
    c_size_t,
    c_void_p,
    cast,
    create_unicode_buffer,
    memmove,
    sizeof,
)
from unittest import mock

import pytest
from comtypes import COMObject

from pycaw.api import depend
from pycaw.api.audiopolicy import IAudioSessionControl2
from pycaw.api.mmdeviceapi import IMMDevice

_CoTaskMemAlloc = WinDLL("ole32").CoTaskMemAlloc
_CoTaskMemAlloc.argtypes = [c_size_t]
_CoTaskMemAlloc.restype = c_void_p


class StringAllocator:
    """Hands out strings the way Windows does, remembering their addresses."""

    def __init__(self, text):
        self.text = text
        self.allocated = []

    def write_to(self, out_param):
        address = None
        if self.text is not None:
            buffer = create_unicode_buffer(self.text)
            address = _CoTaskMemAlloc(sizeof(buffer))
            memmove(address, buffer, sizeof(buffer))
        self.allocated.append(address)
        cast(out_param, POINTER(c_void_p))[0] = address
        return 0


class FakeDevice(COMObject):
    _com_interfaces_ = [IMMDevice]

    def __init__(self, allocator):
        super().__init__()
        self.allocator = allocator

    def IMMDevice_GetId(self, this, out_param):
        return self.allocator.write_to(out_param)


class FakeSession(COMObject):
    _com_interfaces_ = [IAudioSessionControl2]

    def __init__(self, allocator):
        super().__init__()
        self.allocator = allocator

    def GetDisplayName(self, this, out_param):
        return self.allocator.write_to(out_param)

    def GetIconPath(self, this, out_param):
        return self.allocator.write_to(out_param)

    def GetSessionIdentifier(self, this, out_param):
        return self.allocator.write_to(out_param)

    def GetSessionInstanceIdentifier(self, this, out_param):
        return self.allocator.write_to(out_param)


@pytest.mark.parametrize("text", ["Speakers \u266b", "", None])
@pytest.mark.parametrize(
    "fake, interface, method",
    [
        (FakeDevice, IMMDevice, "GetId"),
        (FakeSession, IAudioSessionControl2, "GetDisplayName"),
        (FakeSession, IAudioSessionControl2, "GetIconPath"),
        (FakeSession, IAudioSessionControl2, "GetSessionIdentifier"),
        (FakeSession, IAudioSessionControl2, "GetSessionInstanceIdentifier"),
    ],
)
def test_out_string_is_copied_then_freed_once(fake, interface, method, text):
    allocator = StringAllocator(text)
    pointer = fake(allocator).QueryInterface(interface)
    with mock.patch.object(
        depend, "_CoTaskMemFree", wraps=depend._CoTaskMemFree
    ) as free:
        assert getattr(pointer, method)() == text
    assert [call.args[0].value for call in free.call_args_list] == allocator.allocated
