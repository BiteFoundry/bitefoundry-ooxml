#!/usr/bin/env python3
"""Reproducible Windows ConPTY RSS benchmark for bigxml.docx (50,000 x 1,000 'A's).

Generates a synthetic OOXML document containing 50,000 paragraphs of 1,000 'A'
characters (~49.26 MiB uncompressed word/document.xml, ~119 KiB zip) and drives
an interactive terminal viewer via ConPTY while sampling WorkingSetSize,
PeakWorkingSetSize, and PrivateUsage in MiB.

Example:
  python scripts/bench-bigxml-rss.py --bin /path/to/preview.exe --label v0.20.2
"""

import argparse
import ctypes
import ctypes.wintypes as wt
import json
import os
import platform
import re
import shutil
import subprocess
import sys
import tempfile
import threading
import time
import zipfile

if sys.platform != "win32":
    raise SystemExit("bench-bigxml-rss.py currently requires Windows ConPTY.")

kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)
psapi = ctypes.WinDLL("psapi", use_last_error=True)


class COORD(ctypes.Structure):
    _fields_ = [("X", ctypes.c_short), ("Y", ctypes.c_short)]


class STARTUPINFO(ctypes.Structure):
    _fields_ = [
        ("cb", wt.DWORD), ("lpReserved", wt.LPWSTR), ("lpDesktop", wt.LPWSTR),
        ("lpTitle", wt.LPWSTR), ("dwX", wt.DWORD), ("dwY", wt.DWORD),
        ("dwXSize", wt.DWORD), ("dwYSize", wt.DWORD), ("dwXCountChars", wt.DWORD),
        ("dwYCountChars", wt.DWORD), ("dwFillAttribute", wt.DWORD),
        ("dwFlags", wt.DWORD), ("wShowWindow", wt.WORD), ("cbReserved2", wt.WORD),
        ("lpReserved2", ctypes.c_void_p), ("hStdInput", wt.HANDLE),
        ("hStdOutput", wt.HANDLE), ("hStdError", wt.HANDLE),
    ]


class STARTUPINFOEX(ctypes.Structure):
    _fields_ = [("StartupInfo", STARTUPINFO), ("lpAttributeList", ctypes.c_void_p)]


class PROCESS_INFORMATION(ctypes.Structure):
    _fields_ = [
        ("hProcess", wt.HANDLE), ("hThread", wt.HANDLE),
        ("dwProcessId", wt.DWORD), ("dwThreadId", wt.DWORD),
    ]


class PROCESS_MEMORY_COUNTERS_EX(ctypes.Structure):
    _fields_ = [
        ("cb", wt.DWORD),
        ("PageFaultCount", wt.DWORD),
        ("PeakWorkingSetSize", ctypes.c_size_t),
        ("WorkingSetSize", ctypes.c_size_t),
        ("QuotaPeakPagedPoolUsage", ctypes.c_size_t),
        ("QuotaPagedPoolUsage", ctypes.c_size_t),
        ("QuotaPeakNonPagedPoolUsage", ctypes.c_size_t),
        ("QuotaNonPagedPoolUsage", ctypes.c_size_t),
        ("PagefileUsage", ctypes.c_size_t),
        ("PeakPagefileUsage", ctypes.c_size_t),
        ("PrivateUsage", ctypes.c_size_t),
    ]


PROC_THREAD_ATTRIBUTE_PSEUDOCONSOLE = 0x00020016
EXTENDED_STARTUPINFO_PRESENT = 0x00080000

kernel32.CreatePipe.argtypes = [ctypes.POINTER(wt.HANDLE), ctypes.POINTER(wt.HANDLE), ctypes.c_void_p, wt.DWORD]
kernel32.CreatePipe.restype = wt.BOOL
kernel32.CreatePseudoConsole.argtypes = [COORD, wt.HANDLE, wt.HANDLE, wt.DWORD, ctypes.POINTER(ctypes.c_void_p)]
kernel32.CreatePseudoConsole.restype = ctypes.c_long
kernel32.ClosePseudoConsole.argtypes = [ctypes.c_void_p]
kernel32.ClosePseudoConsole.restype = None
kernel32.InitializeProcThreadAttributeList.argtypes = [ctypes.c_void_p, wt.DWORD, wt.DWORD, ctypes.POINTER(ctypes.c_size_t)]
kernel32.InitializeProcThreadAttributeList.restype = wt.BOOL
kernel32.UpdateProcThreadAttribute.argtypes = [ctypes.c_void_p, wt.DWORD, ctypes.c_size_t, ctypes.c_void_p, ctypes.c_size_t, ctypes.c_void_p, ctypes.c_void_p]
kernel32.UpdateProcThreadAttribute.restype = wt.BOOL
kernel32.DeleteProcThreadAttributeList.argtypes = [ctypes.c_void_p]
kernel32.DeleteProcThreadAttributeList.restype = None
kernel32.CreateProcessW.argtypes = [
    wt.LPCWSTR, wt.LPWSTR, ctypes.c_void_p, ctypes.c_void_p, wt.BOOL, wt.DWORD,
    ctypes.c_void_p, wt.LPCWSTR, ctypes.POINTER(STARTUPINFOEX), ctypes.POINTER(PROCESS_INFORMATION),
]
kernel32.CreateProcessW.restype = wt.BOOL
kernel32.WriteFile.argtypes = [wt.HANDLE, ctypes.c_void_p, wt.DWORD, ctypes.POINTER(wt.DWORD), ctypes.c_void_p]
kernel32.WriteFile.restype = wt.BOOL
kernel32.ReadFile.argtypes = [wt.HANDLE, ctypes.c_void_p, wt.DWORD, ctypes.POINTER(wt.DWORD), ctypes.c_void_p]
kernel32.ReadFile.restype = wt.BOOL
kernel32.WaitForSingleObject.argtypes = [wt.HANDLE, wt.DWORD]
kernel32.WaitForSingleObject.restype = wt.DWORD
kernel32.TerminateProcess.argtypes = [wt.HANDLE, wt.UINT]
kernel32.TerminateProcess.restype = wt.BOOL
kernel32.CloseHandle.argtypes = [wt.HANDLE]
kernel32.CloseHandle.restype = wt.BOOL
psapi.GetProcessMemoryInfo.argtypes = [wt.HANDLE, ctypes.POINTER(PROCESS_MEMORY_COUNTERS_EX), wt.DWORD]
psapi.GetProcessMemoryInfo.restype = wt.BOOL


def get_mem_mib(hproc):
    pmc = PROCESS_MEMORY_COUNTERS_EX()
    pmc.cb = ctypes.sizeof(pmc)
    if psapi.GetProcessMemoryInfo(hproc, ctypes.byref(pmc), pmc.cb):
        scale = 1024 * 1024
        return (
            round(pmc.WorkingSetSize / scale, 1),
            round(pmc.PeakWorkingSetSize / scale, 1),
            round(pmc.PrivateUsage / scale, 1),
        )
    return (0.0, 0.0, 0.0)


def strip_ansi(raw: bytes) -> str:
    s = raw.decode("utf-8", errors="replace")
    s = re.sub(r"\x1bP.*?\x1b\\", "", s, flags=re.S)
    s = re.sub(r"\x1b_.*?\x1b\\", "", s, flags=re.S)
    s = re.sub(r"\x1b\][^\x07\x1b]*(?:\x07|\x1b\\)", "", s)
    s = re.sub(r"\x1b\[[0-?]*[ -/]*[@-~]", "", s)
    s = re.sub(r"\x1b[@-Z\\-_]", "", s)
    return s


class ConPtyProcess:
    def __init__(self, cmdline: str, cols: int = 130, rows: int = 38):
        in_r, in_w = wt.HANDLE(), wt.HANDLE()
        out_r, out_w = wt.HANDLE(), wt.HANDLE()
        assert kernel32.CreatePipe(ctypes.byref(in_r), ctypes.byref(in_w), None, 0)
        assert kernel32.CreatePipe(ctypes.byref(out_r), ctypes.byref(out_w), None, 0)
        self.in_w = in_w
        self.out_r = out_r
        self.hpc = ctypes.c_void_p()
        hr = kernel32.CreatePseudoConsole(COORD(cols, rows), in_r, out_w, 0, ctypes.byref(self.hpc))
        assert hr == 0, f"CreatePseudoConsole failed: {hr:#x}"
        kernel32.CloseHandle(in_r)
        kernel32.CloseHandle(out_w)

        attr_size = ctypes.c_size_t(0)
        kernel32.InitializeProcThreadAttributeList(None, 1, 0, ctypes.byref(attr_size))
        self.attr_buf = ctypes.create_string_buffer(attr_size.value)
        assert kernel32.InitializeProcThreadAttributeList(self.attr_buf, 1, 0, ctypes.byref(attr_size))
        assert kernel32.UpdateProcThreadAttribute(
            self.attr_buf, 0, PROC_THREAD_ATTRIBUTE_PSEUDOCONSOLE,
            self.hpc, ctypes.sizeof(ctypes.c_void_p), None, None,
        )

        si = STARTUPINFOEX()
        si.StartupInfo.cb = ctypes.sizeof(STARTUPINFOEX)
        si.StartupInfo.dwFlags = 0x00000100
        si.lpAttributeList = ctypes.cast(self.attr_buf, ctypes.c_void_p)
        self.pi = PROCESS_INFORMATION()
        cmd_buf = ctypes.create_unicode_buffer(cmdline)
        ok = kernel32.CreateProcessW(
            None, cmd_buf, None, None, False, EXTENDED_STARTUPINFO_PRESENT,
            None, None, ctypes.byref(si), ctypes.byref(self.pi),
        )
        assert ok, f"CreateProcessW failed: {ctypes.get_last_error()}"

        self.buf = bytearray()
        self.lock = threading.Lock()
        self._stop = False
        self._reader = threading.Thread(target=self._read_loop, daemon=True)
        self._reader.start()

    def _read_loop(self):
        chunk = ctypes.create_string_buffer(16384)
        nread = wt.DWORD()
        while not self._stop:
            ok = kernel32.ReadFile(self.out_r, chunk, 16384, ctypes.byref(nread), None)
            if not ok or nread.value == 0:
                break
            data = chunk.raw[: nread.value]
            with self.lock:
                self.buf.extend(data)

    def send(self, data: bytes):
        nw = wt.DWORD()
        kernel32.WriteFile(self.in_w, data, len(data), ctypes.byref(nw), None)

    def output_bytes(self) -> bytes:
        with self.lock:
            return bytes(self.buf)

    def mem_mib(self):
        return get_mem_mib(self.pi.hProcess)

    def wait_exit(self, timeout_ms: int = 5000) -> bool:
        return kernel32.WaitForSingleObject(self.pi.hProcess, timeout_ms) == 0

    def close(self):
        if not self.wait_exit(1500):
            kernel32.TerminateProcess(self.pi.hProcess, 0)
            kernel32.WaitForSingleObject(self.pi.hProcess, 2000)
        self._stop = True
        kernel32.ClosePseudoConsole(self.hpc)
        kernel32.CloseHandle(self.in_w)
        kernel32.CloseHandle(self.out_r)
        self._reader.join(timeout=2.0)
        kernel32.DeleteProcThreadAttributeList(self.attr_buf)
        kernel32.CloseHandle(self.pi.hThread)
        kernel32.CloseHandle(self.pi.hProcess)


def build_bigxml_docx(path: str):
    para = "<w:p><w:r><w:t>" + ("A" * 1000) + "</w:t></w:r></w:p>"
    header = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>'
    )
    footer = "</w:body></w:document>"
    content_types = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
        "</Types>"
    )
    rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>'
        "</Relationships>"
    )
    with zipfile.ZipFile(path, "w", compression=zipfile.ZIP_DEFLATED, compresslevel=9) as zf:
        zf.writestr("[Content_Types].xml", content_types)
        zf.writestr("_rels/.rels", rels)
        with zf.open("word/document.xml", "w") as f:
            f.write(header.encode("utf-8"))
            chunk = (para * 500).encode("utf-8")
            for _ in range(100):  # 50,000 paragraphs x 1,000 'A's = 50,000,000 matches
                f.write(chunk)
            f.write(footer.encode("utf-8"))
    zip_kib = round(os.path.getsize(path) / 1024.0, 1)
    with zipfile.ZipFile(path, "r") as zf:
        xml_mib = round(zf.getinfo("word/document.xml").file_size / (1024 * 1024), 2)
    return zip_kib, xml_mib


def run_benchmark(binary: str, label: str, cols: int, rows: int, render_timeout: float, search_timeout: float):
    td = tempfile.mkdtemp(prefix="ooxml-bigxml-")
    try:
        docx_path = os.path.join(td, "bigxml.docx")
        zip_kib, xml_mib = build_bigxml_docx(docx_path)

        # (a) Parse-only CLI baseline (optional on older binaries without Office text extraction)
        parse_peak = None
        parse_elapsed = None
        parse_note = None
        p = subprocess.Popen(
            [binary, "text", docx_path, "--max-chars", "200"],
            stdout=subprocess.PIPE, stderr=subprocess.PIPE,
        )
        hproc = kernel32.OpenProcess(0x0400 | 0x0010, False, p.pid)
        peak_tmp = 0.0
        t_parse = time.perf_counter()
        while p.poll() is None:
            ws, pk, _ = get_mem_mib(hproc)
            peak_tmp = max(peak_tmp, ws, pk)
            time.sleep(0.02)
        ws, pk, _ = get_mem_mib(hproc)
        peak_tmp = max(peak_tmp, ws, pk)
        elapsed_tmp = round(time.perf_counter() - t_parse, 2)
        kernel32.CloseHandle(hproc)
        _, err_a = p.communicate()
        if p.returncode == 0:
            parse_peak = round(peak_tmp, 1)
            parse_elapsed = elapsed_tmp
        else:
            parse_note = err_a.decode("utf-8", "replace").strip()

        # (b) + (c) ConPTY TUI initial view -> 5x PageDown -> '/' 'A' Enter -> 'n' x3
        proc = ConPtyProcess(f'"{binary}" "{docx_path}"', cols=cols, rows=rows)
        try:
            t0 = time.perf_counter()
            rendered = False
            while time.perf_counter() - t0 < render_timeout:
                if b"AAAAAAAAAA" in proc.output_bytes():
                    rendered = True
                    break
                time.sleep(0.1)
            time.sleep(0.5)
            init_ws, init_peak, init_priv = proc.mem_mib()
            render_elapsed = round(time.perf_counter() - t0, 2)

            for _ in range(5):
                proc.send(b"\x1b[6~")
                time.sleep(0.12)
            proc.send(b"/")
            time.sleep(0.25)
            proc.send(b"A")
            time.sleep(0.25)
            proc.send(b"\r")

            t1 = time.perf_counter()
            found_50m = False
            while time.perf_counter() - t1 < search_timeout:
                txt = strip_ansi(proc.output_bytes())
                if "50000000" in txt or "50,000,000" in txt:
                    found_50m = True
                    break
                time.sleep(0.1)
            search_elapsed = round(time.perf_counter() - t1, 2)

            for _ in range(3):
                proc.send(b"n")
                time.sleep(0.2)
            end_ws, end_peak, end_priv = proc.mem_mib()
            proc.send(b"\x11")
            proc.wait_exit(5000)
        finally:
            proc.close()

        return {
            "label": label,
            "platform": platform.platform(),
            "binary_bytes": os.path.getsize(binary),
            "cols": cols,
            "rows": rows,
            "fixture_zip_kib": zip_kib,
            "fixture_xml_mib": xml_mib,
            "parse_only_peak_mib": parse_peak,
            "parse_only_elapsed_s": parse_elapsed,
            "parse_only_note": parse_note,
            "tui_rendered": rendered,
            "tui_render_elapsed_s": render_elapsed,
            "tui_init_ws_mib": init_ws,
            "tui_init_peak_mib": init_peak,
            "tui_init_private_mib": init_priv,
            "search_found_50m": found_50m,
            "search_elapsed_s": search_elapsed,
            "tui_after_search_ws_mib": end_ws,
            "tui_after_search_peak_mib": end_peak,
            "tui_after_search_private_mib": end_priv,
        }
    finally:
        shutil.rmtree(td, ignore_errors=True)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--bin", required=True, help="Path to preview executable")
    ap.add_argument("--label", default="run", help="Label for this measurement")
    ap.add_argument("--cols", type=int, default=130)
    ap.add_argument("--rows", type=int, default=38)
    ap.add_argument("--render-timeout", type=float, default=30.0)
    ap.add_argument("--search-timeout", type=float, default=60.0)
    args = ap.parse_args()

    result = run_benchmark(
        os.path.abspath(args.bin), args.label,
        args.cols, args.rows, args.render_timeout, args.search_timeout,
    )
    print(json.dumps(result, indent=2))


if __name__ == "__main__":
    main()
