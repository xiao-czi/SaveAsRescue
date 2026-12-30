import os
import queue
import sys
import tempfile
import time
import unittest
import zipfile
import subprocess
import shutil
import gc

sys.path.insert(0, os.path.abspath(os.path.join(os.path.dirname(__file__), "..")))

import pythoncom
import win32com.client

import winutils as wu
from engine import SaveAsEngine


def _office_pids() -> set[int]:
    out = subprocess.check_output(
        ["powershell", "-NoProfile", "-Command", "(Get-Process POWERPNT,WINWORD,EXCEL -ErrorAction SilentlyContinue).Id -join ' '"],
        text=True,
    )
    return {int(x) for x in out.split() if x.strip().isdigit()}


def _pptx_text(path: str) -> str:
    with zipfile.ZipFile(path) as z:
        return "".join(z.read(n).decode("utf-8", "ignore") for n in z.namelist() if n.startswith("ppt/slides/") and n.endswith(".xml"))


def _docx_text(path: str) -> str:
    with zipfile.ZipFile(path) as z:
        return "".join(z.read(n).decode("utf-8", "ignore") for n in z.namelist() if n.startswith("word/document"))


def _xlsx_text(path: str) -> str:
    with zipfile.ZipFile(path) as z:
        names = [n for n in z.namelist() if n.startswith("xl/worksheets/") or n == "xl/sharedStrings.xml"]
        return "".join(z.read(n).decode("utf-8", "ignore") for n in names)


def _wait_for(pred, timeout: float = 25.0, interval: float = 0.3):
    deadline = time.time() + timeout
    while time.time() < deadline:
        v = pred()
        if v:
            return v
        time.sleep(interval)
    raise AssertionError("Condition timed out")


class SaveAsRescueLiveTest(unittest.TestCase):
    def test_source_missing_save_as(self):
        def step(msg):
            print(f"[STEP {time.strftime('%H:%M:%S')}] {msg}", flush=True)
        if wu.query_dos_device("R:"):
            self.skipTest("R: in use")
        pythoncom.CoInitialize()
        before_pids = _office_pids()
        base = tempfile.mkdtemp(prefix="sar_test_")
        usb_dir = os.path.join(base, "usb")
        local_dir = os.path.join(base, "local")
        out_dir = os.path.join(base, "out")
        cache_dir = os.path.join(base, "cache")
        os.makedirs(usb_dir, exist_ok=True)
        os.makedirs(local_dir, exist_ok=True)
        os.makedirs(out_dir, exist_ok=True)

        ok, msg = wu.subst_map("R:", usb_dir)
        self.assertTrue(ok, msg)

        engine = SaveAsEngine(cache_interval_sec=300, cache_dir=cache_dir)
        progs = []
        try:
            engine.start()
            ppt = win32com.client.DispatchEx("PowerPoint.Application")
            word = win32com.client.DispatchEx("Word.Application")
            xl = win32com.client.DispatchEx("Excel.Application")
            progs = [ppt, word, xl]

            # Three docs on simulated USB R: and one normal local doc on local disk
            p = ppt.Presentations.Add()
            p.Slides.Add(1, 12)
            src_p = "R:\\usb_deck.pptx"
            p.SaveAs(src_p, 24)
            p.Close()
            p = ppt.Presentations.Open(src_p, WithWindow=False)
            p.Slides(1).Shapes.AddShape(1, 10, 10, 80, 30).TextFrame.TextRange.Text = "UNIQUE_PPT_EDIT_31"

            w = word.Documents.Add()
            src_w = "R:\\usb_doc.docx"
            w.Content.Text = "base"
            w.SaveAs2(src_w, 16)
            w.Close(False)
            w = word.Documents.Open(src_w)
            w.Content.Text = "UNIQUE_WORD_EDIT_32"

            x = xl.Workbooks.Add()
            src_x = "R:\\usb_book.xlsx"
            x.ActiveSheet.Cells(1, 1).Value = "a"
            x.SaveAs(src_x, 51)
            x.Close(False)
            x = xl.Workbooks.Open(src_x)
            x.ActiveSheet.Cells(1, 1).Value = "UNIQUE_XLS_EDIT_33"

            lw = word.Documents.Add()
            src_local = os.path.join(local_dir, "local_note.docx")
            lw.SaveAs2(src_local, 16)

            # Wait until engine sees 3 docs on R: (missing=False) and cached PPT/XLS snapshots exist
            def cached_ready():
                keys = [src_p.lower(), src_w.lower(), src_x.lower()]
                if not all(k in engine._cache for k in keys):
                    return False
                return True
            _wait_for(cached_ready, timeout=25)

            engine.request_scan()
            # Wait for scan result showing all 4 docs with proper missing flags
            expected_set = {src_p.lower(), src_w.lower(), src_x.lower(), src_local.lower()}
            docs_now = []
            deadline = time.time() + 15
            while time.time() < deadline:
                engine.request_scan()
                try:
                    ev = engine.events.get(timeout=2.0)
                except queue.Empty:
                    continue
                if ev.get("type") == "docs":
                    cur = {d["fullname"].lower() for d in ev["docs"]}
                    if expected_set.issubset(cur):
                        docs_now = ev["docs"]
                        break
            self.assertTrue(docs_now, f"Timed out waiting for all 4 test docs; last saw {list(cur) if 'cur' in dir() else []}")
            by_full = {d["fullname"].lower(): d for d in docs_now}
            self.assertIn(src_p.lower(), by_full)
            self.assertFalse(by_full[src_p.lower()]["missing"])
            self.assertIn(src_local.lower(), by_full)
            self.assertFalse(by_full[src_local.lower()]["missing"])

            # ---- Pull simulated USB: remove subst R: -> source file no longer exists ----
            wu.subst_remove("R:")
            self.assertFalse(wu.path_exists(src_p))

            engine.request_scan()
            deadline = time.time() + 10
            flagged_missing = False
            while time.time() < deadline:
                try:
                    ev = engine.events.get(timeout=1.5)
                except queue.Empty:
                    continue
                if ev.get("type") == "docs":
                    m = {d["fullname"].lower(): d for d in ev["docs"]}
                    if src_p.lower() in m and src_w.lower() in m and src_x.lower() in m:
                        if m[src_p.lower()]["missing"] and m[src_w.lower()]["missing"] and m[src_x.lower()]["missing"] and not m[src_local.lower()]["missing"]:
                            flagged_missing = True
                            break
            self.assertTrue(flagged_missing, "Docs on removed drive not flagged as missing")

            # Direct SaveAs path (live doc -> local chosen target path)
            target_p = os.path.join(out_dir, "课件_已抢救.pptx")
            job = engine.request_save_as(src_p, target_p)
            res_p = self._collect_save_result(engine, job)
            self.assertTrue(res_p["ok"] and res_p["native_ok"], res_p)
            self.assertTrue(os.path.isfile(target_p))
            self.assertIn("UNIQUE_PPT_EDIT_31", _pptx_text(target_p))
            self.assertEqual(os.path.normpath(p.FullName), os.path.normpath(target_p))
            self.assertFalse(wu.query_dos_device("R:"))

            # Now force direct SaveAs/CopyAs to fail while R: is unmapped, testing temp subst remount fallback
            orig_save_as = engine._save_as_native
            orig_copy = engine._save_copy_native

            def gated_save_as(obj, kind, target):
                if str(obj.FullName).upper().startswith("R:") and not wu.query_dos_device("R:"):
                    raise RuntimeError("模拟原盘符不可读")
                return orig_save_as(obj, kind, target)

            def gated_copy(obj, kind, target):
                if str(obj.FullName).upper().startswith("R:") and not wu.query_dos_device("R:"):
                    raise RuntimeError("模拟原盘符不可读")
                return orig_copy(obj, kind, target)

            engine._save_as_native = gated_save_as
            engine._save_copy_native = gated_copy
            try:
                target_w = os.path.join(out_dir, "说明_已抢救.docx")
                target_x = os.path.join(out_dir, "数据_已抢救.xlsx")
                job_w = engine.request_save_as(src_w, target_w)
                job_x = engine.request_save_as(src_x, target_x)
                res_w = self._collect_save_result(engine, job_w)
                res_x = self._collect_save_result(engine, job_x)
                self.assertTrue(res_w["ok"] and res_w["native_ok"], res_w)
                self.assertTrue(res_x["ok"] and res_x["native_ok"], res_x)
                self.assertIn("UNIQUE_WORD_EDIT_32", _docx_text(target_w))
                self.assertIn("UNIQUE_XLS_EDIT_33", _xlsx_text(target_x))
                # Both subst mappings removed after operation
                self.assertFalse(wu.query_dos_device("R:"), wu.query_dos_device("R:"))
            finally:
                engine._save_as_native = orig_save_as
                engine._save_copy_native = orig_copy

            # PDF fallback on PPT keeps doc FullName intact
            target_pdf = os.path.join(out_dir, "backup.pdf")
            job_pdf = engine.request_save_as(str(p.FullName), target_pdf, pdf_only=True)
            res_pdf = self._collect_save_result(engine, job_pdf)
            self.assertTrue(res_pdf["ok"], res_pdf)
            with open(target_pdf, "rb") as f:
                self.assertEqual(f.read(5), b"%PDF-")
            self.assertEqual(os.path.normpath(p.FullName), os.path.normpath(target_p))

            # Snapshot cache must be inside temp cache_dir (invisible/hidden), and cleaned on stop
            self.assertTrue(os.path.isdir(cache_dir))
            print("SAVEAS RESCUE LIVE INTEGRATION PASSED")
        finally:
            engine.stop(timeout=6.0)
            self.assertFalse(os.path.isdir(cache_dir), "Temp cache dir should be deleted on exit")
            progs.clear()
            gc.collect()
            time.sleep(1.0)
            wu.subst_remove("R:")
            after = _office_pids() - before_pids
            if after:
                ids = " ".join(str(pid) for pid in after)
                subprocess.run(["powershell", "-NoProfile", "-Command",
                                f"Get-CimInstance Win32_Process | Where-Object {{ $_.ProcessId -in ({ids}) -and $_.CommandLine -like '*automation*' }} | ForEach-Object {{ Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue }}"],
                               capture_output=True)
            time.sleep(1.0)
            shutil.rmtree(base, ignore_errors=True)

    def _collect_save_result(self, engine: SaveAsEngine, job_id: str) -> dict:
        deadline = time.time() + 30
        while time.time() < deadline:
            try:
                ev = engine.events.get(timeout=1.5)
            except queue.Empty:
                continue
            if ev.get("type") == "save_result" and ev.get("job_id") == job_id:
                return ev["result"]
        raise AssertionError(f"save_result timeout for job {job_id}")


if __name__ == "__main__":
    unittest.main(verbosity=2)
