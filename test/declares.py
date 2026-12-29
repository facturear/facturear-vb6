#!/usr/bin/env python3
"""Calls Windows through the Declare lines of the SDK, read from the source, with the types they say.

VBScript cannot use Declare, so this is where those lines run: a wrong library, name, type or count fails here.
On a 32-bit Python it checks the VB6 branch and the VBA7 one; on 64 bits, only VBA7.
"""
import ctypes
import datetime
import hashlib
import hmac
import pathlib
import re
import struct

ROOT = pathlib.Path(__file__).resolve().parent.parent
BITS = struct.calcsize("P") * 8


class Guid(ctypes.Structure):
    _fields_ = [("Data1", ctypes.c_uint32), ("Data2", ctypes.c_uint16), ("Data3", ctypes.c_uint16), ("Data4", ctypes.c_uint8 * 8)]


class SystemTime(ctypes.Structure):
    _fields_ = [(n, ctypes.c_uint16) for n in "wYear wMonth wDayOfWeek wDay wHour wMinute wSecond wMilliseconds".split()]


TYPES = {"Long": ctypes.c_int32, "LongPtr": ctypes.c_ssize_t, "FacturearGuid": Guid, "FacturearSystemTime": SystemTime}
DECLARE = re.compile(r'Private Declare (PtrSafe )?(Sub|Function) (\w+) Lib "(\w+)" \((.*?)\)(?: As (\w+))?')


def load(branch, vba7):
    functions = {}
    for line in branch.strip().split("\n"):
        safe, kind, name, library, parameters, result = DECLARE.fullmatch(line).groups()
        assert bool(safe) == vba7, line
        function = getattr(ctypes.WinDLL(library), name)
        function.restype = TYPES[result] if kind == "Function" else None
        types = []
        for parameter in filter(None, parameters.split(", ")):
            how, _, _, type_name = parameter.split(" ")
            kind_of = TYPES[type_name]
            types.append(ctypes.POINTER(kind_of) if how == "ByRef" else kind_of)
        function.argtypes = types
        functions[name] = function
    return functions


def check(call, pointer):
    # The same calls, in the same order, as HmacSha256
    secret, message = b"whsec_test", '1700000000.{"nota":"ñ"}'.encode()
    name = ctypes.create_unicode_buffer("SHA256")
    secret_bytes, message_bytes = ctypes.create_string_buffer(secret), ctypes.create_string_buffer(message)
    digest = ctypes.create_string_buffer(32)
    algorithm, hash_handle = pointer(), pointer()
    assert call["BCryptOpenAlgorithmProvider"](ctypes.byref(algorithm), ctypes.addressof(name), 0, 8) == 0
    assert call["BCryptCreateHash"](algorithm, ctypes.byref(hash_handle), 0, 0, ctypes.addressof(secret_bytes), len(secret), 0) == 0
    assert call["BCryptHashData"](hash_handle, ctypes.addressof(message_bytes), len(message), 0) == 0
    assert call["BCryptFinishHash"](hash_handle, ctypes.addressof(digest), 32, 0) == 0
    assert call["BCryptDestroyHash"](hash_handle) == 0
    assert call["BCryptCloseAlgorithmProvider"](algorithm, 0) == 0
    assert digest.raw == hmac.new(secret, message, hashlib.sha256).digest()

    seen = set()
    for _ in range(50):
        guid = Guid()
        assert call["CoCreateGuid"](ctypes.byref(guid)) == 0
        assert guid.Data3 >> 12 == 4 and guid.Data4[0] >> 6 == 2, "not a version 4 UUID"
        seen.add(bytes(guid))
    assert len(seen) == 50

    clock = SystemTime()
    call["GetSystemTime"](ctypes.byref(clock))
    now = datetime.datetime.now(datetime.timezone.utc).replace(tzinfo=None)
    read = datetime.datetime(clock.wYear, clock.wMonth, clock.wDay, clock.wHour, clock.wMinute, clock.wSecond)
    assert abs((now - read).total_seconds()) < 3

    started = call["GetTickCount"]()
    call["Sleep"](200)
    assert 150 <= (call["GetTickCount"]() - started) & 0xFFFFFFFF < 5000


def main():
    texts = {p.name: p.read_text("ascii").replace("\r\n", "\n") for p in ROOT.glob("src/*")}
    module = texts.pop("FacturearModule.bas")
    assert not any("Declare " in t for t in texts.values()), "a Declare outside FacturearModule.bas"
    vba7, vb6 = re.search(r"\n#If VBA7 Then\n(Private Declare .*?)#Else\n(Private Declare .*?)#End If\n", module, re.S).groups()
    new, old = load(vba7, True), load(vb6, False)
    assert list(new) == list(old), "the two branches declare different functions"
    assert len(new) == module.count("Private Declare ") // 2
    check(load(vba7, True), ctypes.c_ssize_t)
    print(f"ok    {len(new)} Declares, VBA7 branch, {BITS} bits")
    if BITS == 32:
        check(load(vb6, False), ctypes.c_int32)
        print(f"ok    {len(old)} Declares, VB6 branch, {BITS} bits")


main()
