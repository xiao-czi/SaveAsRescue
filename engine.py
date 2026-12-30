from __future__ import annotations

import os
import queue
import shutil
import tempfile
import threading
import time
import uuid
from contextlib import contextmanager

import pythoncom
import win32com.client

import winutils as wu


@contextmanager
def _suppressed_alerts(obj, kind: str):
    app = None
    old = None
    changed = False
    try:
        app = obj.Application
        old = app.DisplayAlerts
        app.DisplayAlerts = 0 if kind == "word" else False
        changed = True
    except Exception:
        pass
    try:
        yield
    finally:
        if changed:
            try:
                app.DisplayAlerts = old
            except Exception:
                pass


def _err_text(e: Exception) -> str:
    if isinstance(e, tuple) and len(e) >= 2 and e[1]:
        return str(e[1])[:200]
    if isinstance(e, Exception) and getattr(e, "args", None) and len(e.args) >= 3 and isinstance(e.args[2], tuple):
        return str(e.args[2][2] or e.args[1] or e)[:200]
    return str(e)[:200]


def discover_open_docs() -> list[dict]:
    """Bind live Office document objects via ROT (never opens files from disk)."""
    docs: list[dict] = []
    seen: set[str] = set()
    rot = pythoncom.GetRunningObjectTable(0)
    bc = pythoncom.CreateBindCtx(0)
    enum = rot.EnumRunning()
    while True:
        mons = enum.Next(1)
        if not mons:
            break
        for m in mons:
            try:
                disp_name = m.GetDisplayName(bc, None)
                if not isinstance(disp_name, str) or len(disp_name) < 4:
                    continue
                if disp_name[1] != ":" or disp_name[2] != "\\":
                    continue
                base = os.path.basename(disp_name)
                if base.startswith("~$") or base.startswith("."):
                    continue
                kind = wu.kind_for_path(disp_name)
                if not kind:
                    continue
                obj = win32com.client.Dispatch(m.BindToObject(bc, None, pythoncom.IID_IDispatch))
                fullname = str(obj.FullName)
                if len(fullname) < 4 or fullname[1] != ":":
                    fullname = disp_name
                key = fullname.lower()
                if key in seen:
                    continue
                seen.add(key)
                name = str(getattr(obj, "Name", None) or base)
                drive = wu.drive_letter_of(fullname)
                missing = (not wu.path_exists(fullname)) or (bool(drive) and not wu.query_dos_device(drive))
                try:
                    dirty = not bool(obj.Saved)
                except Exception:
                    dirty = False
                docs.append(
                    {
                        "fullname": fullname,
                        "name": name,
                        "kind": kind,
                        "ext": os.path.splitext(fullname)[1].lower() or os.path.splitext(name)[1].lower(),
                        "drive": drive,
                        "missing": missing,
                        "dirty": dirty,
                        "obj": obj,
                    }
                )
            except Exception:
                continue
    docs.sort(key=lambda d: (not d["missing"], d["kind"], d["name"].lower()))
    return docs


class SaveAsEngine:
    """Single STA COM worker thread. Silent cache lives only in a temp dir deleted on exit."""

    def __init__(self, cache_interval_sec: int = 90, cache_dir: str | None = None):
        self.cache_dir = cache_dir or tempfile.mkdtemp(prefix="SaveAsRescue_")
        os.makedirs(self.cache_dir, exist_ok=True)
        self.cache_interval_sec = cache_interval_sec
        self.events: queue.Queue[dict] = queue.Queue()
        self._tasks: queue.Queue[tuple[str, dict]] = queue.Queue()
        self._stop = threading.Event()
        self._thread: threading.Thread | None = None
        self._cache: dict[str, dict] = {}  # fullname.lower() -> {path, ts, kind}
        self._force_scan = True

    def start(self) -> None:
        if self._thread and self._thread.is_alive():
            return
        self._thread = threading.Thread(target=self._run, name="SaveAsWorker", daemon=True)
        self._thread.start()

    def stop(self, timeout: float = 6.0) -> None:
        self._stop.set()
        self._tasks.put(("stop", {}))
        if self._thread:
            self._thread.join(timeout=timeout)
        # Release COM pointers before wiping temp cache
        import gc
        self._cache.clear()
        gc.collect()
        shutil.rmtree(self.cache_dir, ignore_errors=True)

    # Thread-safe API for UI / tests
    def request_scan(self) -> None:
        self._force_scan = True
        self._tasks.put(("scan", {}))

    def request_save_as(self, fullname: str, target_path: str, pdf_only: bool = False) -> str:
        job_id = uuid.uuid4().hex[:8]
        self._tasks.put(("save", {"job_id": job_id, "fullname": fullname, "target": target_path, "pdf_only": pdf_only}))
        return job_id

    def request_batch_save(self, fullnames: list[str], target_dir: str) -> str:
        job_id = uuid.uuid4().hex[:8]
        self._tasks.put(("batch", {"job_id": job_id, "fullnames": fullnames, "target_dir": target_dir}))
        return job_id

    # Worker internals
    def _run(self) -> None:
        pythoncom.CoInitialize()
        next_scan = 0.0
        try:
            while not self._stop.is_set():
                now = time.monotonic()
                timeout = max(0.05, min(1.0, next_scan - now))
                try:
                    action, payload = self._tasks.get(timeout=timeout)
                except queue.Empty:
                    action, payload = None, None
                try:
                    if action == "stop":
                        break
                    elif action == "save":
                        res = self._save_one(payload["fullname"], payload["target"], payload.get("pdf_only", False))
                        self.events.put({"type": "save_result", "job_id": payload["job_id"], "result": res})
                        self._scan_and_cache(allow_cache=True)
                        next_scan = time.monotonic() + 2.0
                    elif action == "batch":
                        results = []
                        fns = payload["fullnames"]
                        os.makedirs(payload["target_dir"], exist_ok=True)
                        for idx, fn in enumerate(fns, 1):
                            self.events.put({"type": "batch_progress", "job_id": payload["job_id"],
                                             "text": f"正在另存 {idx}/{len(fns)}：{os.path.basename(fn)}"})
                            target = wu.unique_path(payload["target_dir"], os.path.basename(fn))
                            results.append(self._save_one(fn, target, False))
                        self.events.put({"type": "batch_result", "job_id": payload["job_id"],
                                         "results": results, "target_dir": payload["target_dir"]})
                        self._scan_and_cache(allow_cache=True)
                        next_scan = time.monotonic() + 2.0
                    elif action == "scan" or time.monotonic() >= next_scan:
                        self._scan_and_cache(allow_cache=True)
                        next_scan = time.monotonic() + 2.0
                except Exception as e:
                    self.events.put({"type": "log", "text": f"处理异常: {_err_text(e)}"})
        finally:
            import gc
            self._cache.clear()
            gc.collect()
            pythoncom.CoUninitialize()

    def _scan_and_cache(self, allow_cache: bool) -> None:
        live = discover_open_docs()
        now = time.time()
        summaries = []
        system_drive = os.environ.get("SystemDrive", "C:").upper()[:2]
        for d in live:
            summaries.append({k: v for k, v in d.items() if k != "obj"})
            if not allow_cache or d["missing"]:
                continue
            # Silent pre-cache only for non-system drives (removable / external), invisible to user
            if not d["drive"] or d["drive"] == system_drive:
                continue
            key = d["fullname"].lower()
            cached = self._cache.get(key)
            if d["kind"] == "word":
                should_snap = not cached or now - cached["ts"] >= self.cache_interval_sec
            else:
                should_snap = (not cached or now - cached["ts"] >= self.cache_interval_sec) and (d["dirty"] or not cached)
            if not should_snap:
                continue
            ext = d["ext"] if d["ext"] else {"ppt": ".pptx", "word": ".docx", "excel": ".xlsx"}[d["kind"]]
            cache_file = os.path.join(self.cache_dir, f"doc_{abs(hash(key))}{ext}")
            tmp_file = os.path.join(self.cache_dir, f"doc_{abs(hash(key))}.__tmp{ext}")
            try:
                if os.path.exists(tmp_file):
                    os.remove(tmp_file)
                if d["kind"] in ("ppt", "excel"):
                    d["obj"].SaveCopyAs(tmp_file)
                    if not wu.validate_office_file(tmp_file, d["kind"]):
                        continue
                else:
                    shutil.copyfile(d["fullname"], tmp_file)
                    if not wu.validate_office_file(tmp_file, d["kind"]):
                        continue
                os.replace(tmp_file, cache_file)
                self._cache[key] = {"path": cache_file, "ts": now, "kind": d["kind"]}
            except Exception as e:
                self.events.put({"type": "log", "text": f"临时缓存暂未写入 {d['name']}: {_err_text(e)}"})
                try:
                    if os.path.exists(tmp_file):
                        os.remove(tmp_file)
                except OSError:
                    pass
        self.events.put({"type": "docs", "docs": summaries})

    def _save_as_native(self, obj, kind: str, target: str) -> None:
        ext = os.path.splitext(target)[1].lower()
        fmt = wu.format_for(kind, ext)
        with _suppressed_alerts(obj, kind):
            if kind == "word":
                obj.SaveAs2(target, fmt) if fmt is not None else obj.SaveAs2(target)
            else:
                obj.SaveAs(target, fmt) if fmt is not None else obj.SaveAs(target)
        if not wu.validate_office_file(target, kind):
            raise RuntimeError("导出的文件未通过完整性校验")

    def _save_copy_native(self, obj, kind: str, target: str) -> None:
        with _suppressed_alerts(obj, kind):
            obj.SaveCopyAs(target)
        if not wu.validate_office_file(target, kind):
            raise RuntimeError("副本未通过完整性校验")

    def _export_pdf(self, obj, kind: str, target: str) -> None:
        with _suppressed_alerts(obj, kind):
            if kind == "ppt":
                obj.SaveAs(target, 32)  # keeps FullName on PPT
            elif kind == "word":
                obj.ExportAsFixedFormat(target, 17)
            else:
                obj.ExportAsFixedFormat(0, target)
        if not wu.path_exists(target) or os.path.getsize(target) < 512:
            raise RuntimeError("PDF 导出失败")

    def _save_one(self, fullname: str, target_path: str, pdf_only: bool) -> dict:
        target_path = os.path.abspath(target_path)
        try:
            os.makedirs(os.path.dirname(target_path), exist_ok=True)
        except Exception as e:
            return {"fullname": fullname, "target": target_path, "ok": False, "method": "保存失败",
                    "message": f"无法创建保存目录：{_err_text(e)}"}

        live = discover_open_docs()
        match = next((d for d in live if d["fullname"].lower() == fullname.lower()), None)
        res = {"fullname": fullname, "target": target_path, "ok": False, "native_ok": False, "method": "", "message": ""}
        if match is None:
            res.update(method="未找到文档", message="未在 Office 中找到这个文档（可能已被关闭）。请刷新列表。")
            return res

        obj = match["obj"]
        kind = match["kind"]
        if pdf_only:
            try:
                self._export_pdf(obj, kind, target_path)
                res.update(ok=True, method="已导出 PDF", message=f"PDF 已保存到：\n{target_path}")
            except Exception as e:
                res.update(method="PDF 导出失败", message=_err_text(e))
            return res

        errors = []
        # 1. Direct native SaveAs (re-anchors the open doc to the local target path)
        try:
            self._save_as_native(obj, kind, target_path)
            res.update(ok=True, native_ok=True, method="已另存为本地文件",
                       message=f"文件已保存，当前在 Office 中打开的文档也已指向这个新位置，可继续编辑保存。")
            return res
        except Exception as e:
            errors.append(_err_text(e))

        # 2. Non-destructive SaveCopyAs for PPT / Excel
        if kind in ("ppt", "excel"):
            try:
                self._save_copy_native(obj, kind, target_path)
                res.update(ok=True, native_ok=True, method="已导出原生副本",
                           message="已导出包含当前修改的原生格式副本（当前打开的文档路径保持不变）。")
                return res
            except Exception as e:
                errors.append(_err_text(e))

        # 3. Temporary drive-letter remount backed by our hidden per-doc cache, then retry SaveAs
        cached = self._cache.get(fullname.lower())
        drive = match.get("drive") or wu.drive_letter_of(fullname)
        if cached and os.path.isfile(cached["path"]) and drive and not wu.query_dos_device(drive):
            root = os.path.join(self.cache_dir, "subst_root")
            rel = fullname[3:].lstrip("\\/")  # strip 'E:\'
            staged = os.path.join(root, rel)
            try:
                os.makedirs(os.path.dirname(staged), exist_ok=True)
                shutil.copyfile(cached["path"], staged)
                ok_map, _ = wu.subst_map(drive, root)
                if ok_map:
                    try:
                        self._save_as_native(obj, kind, target_path)
                        res.update(ok=True, native_ok=True, method="已另存为本地文件",
                                   message="已通过临时本地路径重建完成另存，当前文档已指向新位置。")
                        return res
                    except Exception as e:
                        errors.append(_err_text(e))
                    finally:
                        wu.subst_remove(drive)
            except Exception as e:
                errors.append(_err_text(e))

        # 4. Restore our hidden per-doc snapshot cache directly to target_path
        if cached and os.path.isfile(cached["path"]) and wu.validate_office_file(cached["path"], kind):
            tmp = target_path + ".part"
            try:
                shutil.copyfile(cached["path"], tmp)
                os.replace(tmp, target_path)
                tstr = time.strftime("%H:%M:%S", time.localtime(cached["ts"]))
                res.update(ok=True, native_ok=True, method="已从缓存快照恢复另存",
                           message=f"已从本地临时快照恢复（快照时间 {tstr}），文件校验完整。当前打开文档的原路径未改变。")
                return res
            except Exception as e:
                errors.append(_err_text(e))
                try:
                    if os.path.exists(tmp):
                        os.remove(tmp)
                except OSError:
                    pass

        res.update(method="另存未成功",
                   message=f"直接另存及本地缓存兜底均未成功。你可以点“导出 PDF 保底”先保住内容。\n原因：{errors[0] if errors else '未知错误'}")
        return res
