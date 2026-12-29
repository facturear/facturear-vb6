#!/usr/bin/env python3
"""Runs every test on Windows, with the bits of the Python that runs it. No VB6 or Office needed.

    python test/run.py
"""
import os
import pathlib
import re
import struct
import subprocess
import sys
import tempfile
import time
import urllib.error
import urllib.request

TEST = pathlib.Path(__file__).resolve().parent
BITS = struct.calcsize("P") * 8
CSCRIPT = pathlib.Path(os.environ["SystemRoot"], "SysWOW64" if BITS == 32 else "System32", "cscript.exe")


def python(name, *arguments):
    subprocess.run([sys.executable, str(TEST / name), *map(str, arguments)], check=True)


def serve(name, port):
    server = subprocess.Popen([sys.executable, str(TEST / name), str(port)])
    for _ in range(100):
        try:
            urllib.request.urlopen(f"http://127.0.0.1:{port}/", timeout=2)
        except urllib.error.HTTPError:
            pass
        except OSError:
            time.sleep(0.1)
            continue
        return server
    raise SystemExit(f"{name} did not start")


def main():
    python("check_source.py")
    python("declares.py")
    servers = [serve("mock_server.py", 8765), serve("extra_server.py", 8766)]
    try:
        with tempfile.TemporaryDirectory() as folder:
            script, log = pathlib.Path(folder, "tests.vbs"), pathlib.Path(folder, "tests.log")
            python("to_vbscript.py", BITS, script)
            environment = {**os.environ, "FACTUREAR_API_KEY": "test_sk_entorno", "FACTUREAR_TEST_LOG": str(log)}
            subprocess.run([str(CSCRIPT), "//nologo", str(script)], env=environment, timeout=300)
            # cscript exits with 0 even if the script breaks: what counts is the last line of the log
            result = log.read_text("mbcs").strip().split("\n")[-1] if log.exists() else "nothing ran"
    finally:
        for server in servers:
            server.terminate()
    if not re.fullmatch(r"RESULTADO: [1-9]\d* casos, [1-9]\d* comprobaciones, 0 fallas", result):
        raise SystemExit(f"FAILED on {BITS} bits: {result}")


main()
