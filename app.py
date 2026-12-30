from __future__ import annotations

import ctypes
import os
import queue
import subprocess
import sys
import threading

import customtkinter as ctk
from tkinter import filedialog, messagebox

from engine import SaveAsEngine
from winutils import saveas_filetypes, shorten_middle

BG = "#F3F5F9"
CARD = "#FFFFFF"
BORDER = "#E5E7EB"
TEXT = "#111827"
MUTED = "#6B7280"
BLUE = "#2563EB"
BLUE_HOVER = "#1D4ED8"
BLUE_SOFT = "#EFF6FF"
GREEN = "#059669"
GREEN_SOFT = "#ECFDF5"
RED = "#DC2626"
RED_HOVER = "#B91C1C"
RED_SOFT = "#FEF2F2"
AMBER = "#B45309"
AMBER_SOFT = "#FFFBEB"

BADGE_STYLE = {
    "ppt": ("PPT", "#EA580C", "#FFF7ED"),
    "word": ("DOC", "#1D4ED8", "#EFF6FF"),
    "excel": ("XLS", "#047857", "#ECFDF5"),
}


def default_local_dir() -> str:
    docs = os.path.join(os.path.expanduser("~"), "Documents")
    if os.path.isdir(docs):
        return docs
    return os.path.expanduser("~")


def reveal_in_explorer(path: str) -> None:
    try:
        if os.path.isfile(path):
            subprocess.Popen(["explorer", "/select,", os.path.normpath(path)])
        elif os.path.isdir(path):
            os.startfile(path)
    except Exception:
        pass


class SaveAsRescueApp(ctk.CTk):
    def __init__(self):
        super().__init__(fg_color=BG)
        self.title("另存助手 · 源文件不存在也能另存为")
        self.geometry("840x540")
        self.minsize(740, 460)

        base_dir = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
        ico = os.path.join(base_dir, "app.ico")
        if os.path.isfile(ico):
            try:
                self.iconbitmap(ico)
            except Exception:
                pass

        self._fonts = {}
        self._doc_sig = None
        self._all_docs: list[dict] = []
        self._busy = False

        self.show_all_var = ctk.BooleanVar(value=False)
        self.progress_var = ctk.StringVar(value="")
        self.count_var = ctk.StringVar(value="")

        self.engine = SaveAsEngine()
        self.engine.start()

        self._build_ui()
        self.protocol("WM_DELETE_WINDOW", self._on_close)
        self.after(150, self._drain_events)
        self.engine.request_scan()

    def f(self, size: int, weight: str = "normal"):
        key = (size, weight)
        if key not in self._fonts:
            self._fonts[key] = ctk.CTkFont(family="Microsoft YaHei UI", size=size, weight=weight)
        return self._fonts[key]

    def _build_ui(self) -> None:
        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(2, weight=1)

        # Header
        header = ctk.CTkFrame(self, fg_color=CARD, corner_radius=0, height=76)
        header.grid(row=0, column=0, sticky="ew")
        header.grid_columnconfigure(1, weight=1)
        header.grid_propagate(False)

        left = ctk.CTkFrame(header, fg_color="transparent")
        left.grid(row=0, column=0, padx=22, pady=11, sticky="w")
        trow = ctk.CTkFrame(left, fg_color="transparent")
        trow.pack(anchor="w")
        ctk.CTkLabel(trow, text="另存助手", font=self.f(21, "bold"), text_color=TEXT).pack(side="left")
        ctk.CTkLabel(trow, text=" Office 2016–2024 ", font=self.f(11), text_color=BLUE,
                     fg_color=BLUE_SOFT, corner_radius=6).pack(side="left", padx=10)
        ctk.CTkLabel(left, text="让源文件已不存在（如 U 盘已拔出）的 PPT / Word / Excel 文档重新另存为本地文件",
                     font=self.f(11), text_color=MUTED).pack(anchor="w", pady=(2, 0))

        right = ctk.CTkFrame(header, fg_color="transparent")
        right.grid(row=0, column=2, padx=22, sticky="e")
        ctk.CTkCheckBox(right, text="显示全部打开的文档", variable=self.show_all_var, font=self.f(11),
                       text_color=TEXT, width=20, height=20, checkbox_width=18, checkbox_height=18,
                       command=self._render_docs).pack(side="left", padx=(0, 14))
        self.refresh_btn = ctk.CTkButton(right, text="刷新", width=68, height=30, font=self.f(11),
                                         fg_color=CARD, text_color=BLUE, border_width=1, border_color="#BFDBFE",
                                         hover_color=BLUE_SOFT, command=self.engine.request_scan)
        self.refresh_btn.pack(side="left")

        # Tip banner
        self.tip_frame = ctk.CTkFrame(self, fg_color=BLUE_SOFT, corner_radius=10)
        self.tip_frame.grid(row=1, column=0, sticky="ew", padx=20, pady=(12, 10))
        self.tip_label = ctk.CTkLabel(self.tip_frame, text="正在查找已打开的 Office 文档…",
                                      font=self.f(12), text_color="#1E40AF", anchor="w")
        self.tip_label.pack(side="left", fill="x", expand=True, padx=14, pady=10)

        # Document list card
        card = ctk.CTkFrame(self, fg_color=CARD, corner_radius=12, border_width=1, border_color=BORDER)
        card.grid(row=2, column=0, sticky="nsew", padx=20, pady=(0, 10))
        card.grid_columnconfigure(0, weight=1)
        card.grid_rowconfigure(1, weight=1)

        top = ctk.CTkFrame(card, fg_color="transparent")
        top.grid(row=0, column=0, sticky="ew", padx=16, pady=(12, 6))
        ctk.CTkLabel(top, text="文档列表", font=self.f(13, "bold"), text_color=TEXT).pack(side="left")
        ctk.CTkLabel(top, textvariable=self.count_var, font=self.f(11), text_color=MUTED).pack(side="left", padx=10)
        ctk.CTkLabel(top, text="双击文档也可另存 · 每 2 秒自动刷新", font=self.f(10), text_color=MUTED).pack(side="right")

        self.scroll = ctk.CTkScrollableFrame(card, fg_color=CARD, corner_radius=0)
        self.scroll.grid(row=1, column=0, sticky="nsew", padx=12, pady=(0, 10))
        self.scroll.grid_columnconfigure(0, weight=1)

        # Bottom bar
        bottom = ctk.CTkFrame(self, fg_color="transparent")
        bottom.grid(row=3, column=0, sticky="ew", padx=20, pady=(0, 14))
        self.batch_btn = ctk.CTkButton(bottom, text="批量另存到文件夹…", font=self.f(12), fg_color=CARD, text_color=BLUE,
                                       border_width=1, border_color="#BFDBFE", hover_color=BLUE_SOFT,
                                       command=self._batch_save)
        self.batch_btn.pack(side="left")
        self.progress_label = ctk.CTkLabel(bottom, textvariable=self.progress_var, font=self.f(11), text_color=BLUE)
        self.progress_label.pack(side="left", padx=12)

    # ---------- UI state ----------

    def _filtered_docs(self) -> list[dict]:
        if self.show_all_var.get():
            return list(self._all_docs)
        return [d for d in self._all_docs if d["missing"]]

    def _render_docs(self) -> None:
        docs = self._filtered_docs()
        missing_count = sum(1 for d in self._all_docs if d["missing"])
        self.count_var.set(f"显示 {len(docs)} 个" if docs else "")

        if missing_count > 0:
            self.tip_frame.configure(fg_color=RED_SOFT)
            self.tip_label.configure(text=f"发现 {missing_count} 个源文件不存在的文档，可直接另存为本地文件。",
                                     text_color=RED)
        elif self._all_docs:
            self.tip_frame.configure(fg_color=BLUE_SOFT)
            self.tip_label.configure(text="当前打开的 Office 文档源文件都存在（可勾选右上角“显示全部打开的文档”查看）。",
                                     text_color="#1E40AF")
        else:
            self.tip_frame.configure(fg_color=BLUE_SOFT)
            self.tip_label.configure(text="当前没有源文件不存在的文档。拔下 U 盘后若文档仍开在 Office 中，会自动出现在这里。",
                                     text_color="#1E40AF")

        sig = tuple((d["fullname"], d["missing"], d.get("dirty")) for d in docs)
        if sig == self._doc_sig:
            return
        self._doc_sig = sig

        for w in self.scroll.winfo_children():
            w.destroy()

        if not docs:
            empty = ctk.CTkFrame(self.scroll, fg_color="transparent")
            empty.pack(pady=46)
            ctk.CTkLabel(empty, text="暂无源文件不存在的文档", font=self.f(15, "bold"), text_color=TEXT).pack(pady=(0, 8))
            ctk.CTkLabel(empty, text="确认 U 盘已经拔出、且 PPT / Word / Excel 文档仍在 Office 中打开着。\n若 Office 弹出了卡住的“另存为”窗口，请先点“取消”。",
                         font=self.f(12), text_color=MUTED, justify="center").pack()
            return

        for d in docs:
            row = ctk.CTkFrame(self.scroll, fg_color="#FFF9F9" if d["missing"] else "#F8FAFC", corner_radius=9)
            row.pack(fill="x", pady=4)
            row.grid_columnconfigure(1, weight=1)

            b_txt, b_fg, b_bg = BADGE_STYLE.get(d["kind"], ("FILE", TEXT, BG))
            badge = ctk.CTkLabel(row, text=b_txt, font=self.f(10, "bold"), text_color=b_fg, fg_color=b_bg,
                                 corner_radius=6, width=42, height=28)
            badge.grid(row=0, column=0, padx=(12, 10), pady=12)

            info = ctk.CTkFrame(row, fg_color="transparent")
            info.grid(row=0, column=1, sticky="ew", pady=9)
            ctk.CTkLabel(info, text=d["name"], font=self.f(13, "bold"), text_color=TEXT, anchor="w").pack(anchor="w")
            ctk.CTkLabel(info, text="原路径：" + shorten_middle(d["fullname"], 58), font=self.f(11),
                         text_color=MUTED, anchor="w").pack(anchor="w")

            ctk.CTkLabel(row, text="源文件不存在" if d["missing"] else "源文件存在",
                         font=self.f(10, "bold"), text_color=RED if d["missing"] else GREEN,
                         fg_color=RED_SOFT if d["missing"] else GREEN_SOFT, corner_radius=6, height=24, padx=6).grid(
                row=0, column=2, padx=10)

            fn = d["fullname"]
            ctk.CTkButton(row, text="另存为…", width=92, height=32, font=self.f(12, "bold"),
                          fg_color=BLUE if d["missing"] else CARD,
                          text_color="#FFFFFF" if d["missing"] else BLUE,
                          hover_color=BLUE_HOVER if d["missing"] else BLUE_SOFT,
                          border_width=0 if d["missing"] else 1, border_color="#BFDBFE",
                          command=lambda f=fn: self._save_as_dialog(f)).grid(row=0, column=3, padx=(4, 14))

            for w in (row, info, badge):
                w.bind("<Double-Button-1>", lambda _e, f=fn: self._save_as_dialog(f))

    # ---------- actions ----------

    def _save_as_dialog(self, fullname: str) -> None:
        d = next((x for x in self._all_docs if x["fullname"].lower() == fullname.lower()), None)
        kind = d["kind"] if d else "ppt"
        orig_ext = (d.get("ext") if d else None) or os.path.splitext(fullname)[1] or {"ppt": ".pptx", "word": ".docx", "excel": ".xlsx"}[kind]
        suggested_ext = orig_ext
        base = os.path.basename(fullname)
        init_name = base
        chosen = filedialog.asksaveasfilename(
            parent=self,
            title="另存为到本地位置",
            initialdir=default_local_dir(),
            initialfile=init_name,
            defaultextension=suggested_ext,
            filetypes=saveas_filetypes(kind, suggested_ext),
            confirmoverwrite=True,
        )
        if not chosen:
            return
        self._set_busy(True, f"正在另存：{os.path.basename(chosen)} …")
        self.engine.request_save_as(fullname, os.path.normpath(chosen), pdf_only=False)

    def _batch_save(self) -> None:
        missing = [d["fullname"] for d in self._all_docs if d["missing"]]
        if not missing:
            messagebox.showinformation("没有需要另存的文档", "当前没有源文件不存在的文档。", parent=self)
            return
        folder = filedialog.askdirectory(title="选择保存文件夹（本地磁盘）", initialdir=default_local_dir(), parent=self)
        if not folder:
            return
        self._set_busy(True, f"正在批量另存 {len(missing)} 个文档…")
        self.engine.request_batch_save(missing, os.path.normpath(folder))

    def _export_pdf_fallback(self, fullname: str, orig_ext: str) -> None:
        stem = os.path.splitext(os.path.basename(fullname))[0]
        chosen = filedialog.asksaveasfilename(
            parent=self, title="导出 PDF 保底", initialdir=default_local_dir(),
            initialfile=stem + ".pdf", defaultextension=".pdf",
            filetypes=[("PDF 文档 (*.pdf)", "*.pdf")], confirmoverwrite=True,
        )
        if chosen:
            self._set_busy(True, "正在导出 PDF…")
            self.engine.request_save_as(fullname, os.path.normpath(chosen), pdf_only=True)

    def _set_busy(self, busy: bool, text: str = "") -> None:
        self._busy = busy
        self.progress_var.set(text)

    def _drain_events(self) -> None:
        try:
            while True:
                try:
                    ev = self.engine.events.get_nowait()
                except queue.Empty:
                    break
                t = ev.get("type")
                try:
                    if t == "docs":
                        self._all_docs = ev.get("docs", [])
                        self._render_docs()
                    elif t == "batch_progress":
                        self.progress_var.set(ev.get("text", ""))
                    elif t == "save_result":
                        self._set_busy(False)
                        r = ev["result"]
                        self._show_single_result(r, ev.get("job_id"))
                    elif t == "batch_result":
                        self._set_busy(False)
                        self._show_batch_result(ev["results"], ev.get("target_dir", ""))
                except Exception:
                    import traceback
                    traceback.print_exc()
        finally:
            self.after(160, self._drain_events)

    # ---------- result dialogs ----------

    def _base_dialog(self, title: str, width: int = 640, height: int = 360) -> ctk.CTkToplevel:
        win = ctk.CTkToplevel(self, fg_color=BG)
        win.title(title)
        win.geometry(f"{width}x{height}")
        win.attributes("-topmost", True)
        win.transient(self)
        win.lift()
        win.focus_force()
        win.grid_columnconfigure(0, weight=1)
        win.grid_rowconfigure(0, weight=1)
        return win

    def _show_single_result(self, r: dict, job_id: str) -> None:
        if r.get("ok"):
            win = self._base_dialog("另存成功", 640, 300)
            box = ctk.CTkFrame(win, fg_color=CARD, corner_radius=12)
            box.grid(row=0, column=0, sticky="nsew", padx=20, pady=20)
            box.grid_columnconfigure(0, weight=1)
            ctk.CTkLabel(box, text="✓  " + r.get("method", "另存成功"), font=self.f(17, "bold"), text_color=GREEN).pack(anchor="w", padx=22, pady=(20, 6))
            ctk.CTkLabel(box, text=r.get("message", ""), font=self.f(12), text_color=TEXT, wraplength=550, justify="left").pack(anchor="w", padx=22, pady=(0, 12))
            p = r.get("target", "")
            if p:
                entry = ctk.CTkEntry(box, font=self.f(11), fg_color=BG, text_color=TEXT, border_color=BORDER)
                entry.insert(0, p)
                entry.configure(state="readonly")
                entry.pack(fill="x", padx=22, pady=(0, 16))
            btns = ctk.CTkFrame(box, fg_color="transparent")
            btns.pack(anchor="e", padx=22, pady=(0, 20))
            if p and os.path.isfile(p):
                ctk.CTkButton(btns, text="打开文件", width=96, font=self.f(12, "bold"), fg_color=BLUE, hover_color=BLUE_HOVER,
                              command=lambda: os.startfile(p)).pack(side="left", padx=6)
                ctk.CTkButton(btns, text="所在文件夹", width=96, font=self.f(12), fg_color=CARD, text_color=BLUE,
                              border_width=1, border_color=BORDER, hover_color=BLUE_SOFT,
                              command=lambda: reveal_in_explorer(p)).pack(side="left", padx=6)
            ctk.CTkButton(btns, text="完成", width=76, font=self.f(12), fg_color=CARD, text_color=TEXT,
                          border_width=1, border_color=BORDER, hover_color="#F3F4F6", command=win.destroy).pack(side="left", padx=6)
        else:
            win = self._base_dialog("另存未成功", 660, 340)
            box = ctk.CTkFrame(win, fg_color=CARD, corner_radius=12)
            box.grid(row=0, column=0, sticky="nsew", padx=20, pady=20)
            box.grid_columnconfigure(0, weight=1)
            box.grid_rowconfigure(1, weight=1)
            ctk.CTkLabel(box, text="另存未成功", font=self.f(16, "bold"), text_color=RED).grid(row=0, column=0, sticky="w", padx=22, pady=(20, 8))
            ctk.CTkLabel(box, text=r.get("message", ""), font=self.f(12), text_color=TEXT, wraplength=580, justify="left").grid(row=1, column=0, sticky="w", padx=22, pady=(0, 12))
            btns = ctk.CTkFrame(box, fg_color="transparent")
            btns.grid(row=2, column=0, sticky="e", padx=22, pady=(0, 20))
            orig_ext = os.path.splitext(r["fullname"])[1]
            ctk.CTkButton(btns, text="导出 PDF 保底", width=130, font=self.f(12, "bold"), fg_color=BLUE, hover_color=BLUE_HOVER,
                          command=lambda: (win.destroy(), self._export_pdf_fallback(r["fullname"], orig_ext))).pack(side="left", padx=8)
            ctk.CTkButton(btns, text="关闭", width=80, font=self.f(12), fg_color=CARD, text_color=TEXT,
                          border_width=1, border_color=BORDER, command=win.destroy).pack(side="left")

    def _show_batch_result(self, results: list[dict], folder: str) -> None:
        win = self._base_dialog("批量另存结果", 700, 460)
        win.grid_rowconfigure(1, weight=1)
        ok_n = sum(1 for r in results if r.get("ok"))
        head = ctk.CTkFrame(win, fg_color=CARD, corner_radius=0)
        head.grid(row=0, column=0, sticky="ew")
        ctk.CTkLabel(head, text=f"批量另存完成：{ok_n}/{len(results)} 成功", font=self.f(16, "bold"),
                     text_color=GREEN if ok_n == len(results) else AMBER).pack(anchor="w", padx=20, pady=(16, 4))
        ctk.CTkLabel(head, text=f"保存位置：{folder}", font=self.f(11), text_color=MUTED).pack(anchor="w", padx=20, pady=(0, 12))

        scroll = ctk.CTkScrollableFrame(win, fg_color=CARD, corner_radius=10)
        scroll.grid(row=1, column=0, sticky="nsew", padx=20, pady=12)
        scroll.grid_columnconfigure(0, weight=1)
        for i, r in enumerate(results):
            f = ctk.CTkFrame(scroll, fg_color=BG, corner_radius=8)
            f.grid(row=i, column=0, sticky="ew", pady=4)
            color = GREEN if r.get("ok") else RED
            icon = "✓" if r.get("ok") else "×"
            ctk.CTkLabel(f, text=f"{icon} {os.path.basename(r['fullname'])}  —  {r.get('method', '')}",
                         font=self.f(12, "bold"), text_color=color).pack(anchor="w", padx=12, pady=(8, 0))
            ctk.CTkLabel(f, text=r.get("target", ""), font=self.f(10), text_color=MUTED).pack(anchor="w", padx=12, pady=(0, 8))

        bottom = ctk.CTkFrame(win, fg_color="transparent")
        bottom.grid(row=2, column=0, sticky="ew", padx=20, pady=(0, 16))
        ctk.CTkButton(bottom, text="打开保存文件夹", font=self.f(12, "bold"), fg_color=BLUE, hover_color=BLUE_HOVER,
                      command=lambda: os.startfile(folder)).pack(side="left")
        ctk.CTkButton(bottom, text="关闭", width=80, font=self.f(12), fg_color=CARD, text_color=TEXT,
                      border_width=1, border_color=BORDER, command=win.destroy).pack(side="right")

    def _on_close(self) -> None:
        def worker():
            try:
                self.engine.stop(timeout=3.5)
            finally:
                try:
                    self.after(0, self.destroy)
                except Exception:
                    pass
        threading.Thread(target=worker, daemon=True).start()
        self.after(4200, lambda: os._exit(0))


def main() -> None:
    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        try:
            ctypes.windll.user32.SetProcessDPIAware()
        except Exception:
            pass
    ctk.set_appearance_mode("Light")
    ctk.set_default_color_theme("blue")
    app = SaveAsRescueApp()
    app.mainloop()


if __name__ == "__main__":
    main()
