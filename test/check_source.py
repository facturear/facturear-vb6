#!/usr/bin/env python3
"""Checks what a modern compiler lets through and VB6 does not. Standard library only.

    python3 test/check_source.py
"""
import pathlib
import re
import sys

ROOT = pathlib.Path(__file__).resolve().parent.parent
RESERVED = set(
    "and as boolean byref byte byval call case close const currency date debug declare dim do double each else elseif "
    "empty end enum eqv erase error event exit false for friend function get global gosub goto if imp implements in "
    "input integer is let like line lock long loop lset me mod new next not nothing null object on open option optional or "
    "paramarray preserve print private property public put raiseevent redim rem resume return rset seek select set "
    "single static step stop string sub then to true type typeof unlock until variant wend while with withevents write xor "
    "longlong longptr ptrsafe decimal".split()
)
problems = []


def strip(line):
    """The line without string literals or comments."""
    line = re.sub(r'"(?:[^"]|"")*"', '""', line)
    return line.split("'", 1)[0].rstrip()


for path in sorted([*ROOT.glob("src/*"), *ROOT.glob("examples/*"), *ROOT.glob("test/*.bas"), *ROOT.glob("test/*.cls")]):
    name, raw = path.relative_to(ROOT), path.read_bytes()

    def problem(number, message):
        problems.append(f"{name}:{number}: {message}")

    if not raw.isascii():
        problem(0, "has non-ASCII bytes")
    if raw.count(b"\n") != raw.count(b"\r\n") or raw.count(b"\r") != raw.count(b"\r\n"):
        problem(0, "line endings are not CRLF")
    if not raw.endswith(b"\r\n"):
        problem(0, "the last line has no CRLF")
    lines = raw.decode("ascii", "replace").replace("\r\n", "\n").split("\n")
    text = "\n".join(lines)
    if f'Attribute VB_Name = "{path.stem}"' not in text:
        problem(0, "VB_Name is not the file name")
    if (path.suffix == ".cls") != text.startswith("VERSION 1.0 CLASS\n"):
        problem(1, "a .cls starts with VERSION 1.0 CLASS and a .bas does not")
    if "\nOption Explicit\n" not in text:
        problem(0, "no Option Explicit")

    continued, vba7, in_procedure = 0, False, False
    for number, line in enumerate(lines, 1):
        code = strip(line)
        if len(line) > 1023:
            problem(number, "VB6 takes at most 1023 characters in a line")
        continued = continued + 1 if line.endswith(" _") else 0
        if continued > 24:
            problem(number, "VB6 takes at most 24 line continuations")
        if re.match(r"#If VBA7 Then$", code):
            vba7 = True
        elif re.match(r"#(Else|End If)$", code):
            vba7 = False
        elif code.lstrip().startswith("#"):
            problem(number, "conditional compilation other than #If VBA7")
        elif re.search(r"\b(PtrSafe|LongPtr|LongLong)\b", code) and not vba7:
            problem(number, "PtrSafe and LongPtr do not exist in VB6")
        found = re.match(r"\s*(?:(?:Public|Private|Friend)\s+)?(?:Static\s+)?(?:Sub|Function|Property (?:Get|Let|Set))\s+(\w+)", code)
        if found:
            in_procedure = True
            if found[1].lower() in RESERVED:
                problem(number, f"{found[1]} is a reserved word")
        elif re.match(r"\s*(Public|Private|Global|Declare)\b", code) and in_procedure:
            problem(number, "declarations go before the first procedure")
        if re.match(r"\s*Dim .*=", code) or re.search(r"\bAs \w+ = ", code) and not re.search(r"\b(Const|Optional)\b", code):
            problem(number, "VB6 does not initialize in the declaration")
        if re.match(r"\s*Return\b", code):
            problem(number, "Return does not return a value in VB6")
        if re.search(r"\b(AndAlso|OrElse|IsNot|Continue|Try|Catch|Imports)\b|[-+*/&]= ", code):
            problem(number, "not VB6 syntax")
        for literal in re.findall(r"&H([0-9A-Fa-f]+)(?![0-9A-Fa-f&])", code):
            if len(literal) == 4 and int(literal, 16) >= 0x8000:
                problem(number, f"&H{literal} is a negative Integer: write &H{literal}&")

print("\n".join(problems) or "ok")
sys.exit(bool(problems))
