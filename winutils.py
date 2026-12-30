from __future__ import annotations

import ctypes
import os
import subprocess
import zipfile

CREATE_NO_WINDOW = 0x08000000

KIND_LABELS = {"ppt": "PPT", "word": "Word", "excel": "Excel"}

EXT_TO_KIND = {
    ".pptx": "ppt", ".pptm": "ppt", ".ppt": "ppt",
    ".potx": "ppt", ".potm": "ppt", ".ppsx": "ppt", ".ppsm": "ppt",
    ".docx": "word", ".docm": "word", ".doc": "word", ".dotx": "word",
    ".xlsx": "excel", ".xlsm": "excel", ".xls": "excel", ".xltx": "excel",
}

PPT_FORMAT = {".pptx": 24, ".pptm": 25, ".potx": 26, ".potm": 26, ".ppsx": 28, ".ppsm": 29, ".ppt": 1}
WORD_FORMAT = {".docx": 16, ".docm": 13, ".doc": 0}
EXCEL_FORMAT = {".xlsx": 51, ".xlsm": 52, ".xls": 56}

ZIP_SIG = b"PK\x03\x04"
OLE_SIG = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"


def kind_for_path(path: str) -> str | None:
    return EXT_TO_KIND.get(os.path.splitext(path)[1].lower())


def drive_letter_of(path: str) -> str:
    return path[:2].upper() if len(path) >= 2 and path[1] == ":" else ""


def path_exists(path: str) -> bool:
    try:
        return bool(path) and os.path.exists(path)
    except Exception:
        return False


def query_dos_device(letter: str) -> str:
    if not letter:
        return ""
    buf = ctypes.create_unicode_buffer(1024)
    n = ctypes.windll.kernel32.QueryDosDeviceW(letter[:2], buf, 1024)
    return buf.value if n else ""


def subst_map(letter: str, target_dir: str) -> tuple[bool, str]:
    letter = letter[:2].upper()
    if query_dos_device(letter):
        return False, f"{letter} 已被占用"
    r = subprocess.run(["subst", letter, target_dir], capture_output=True, creationflags=CREATE_NO_WINDOW)
    if r.returncode != 0 or not query_dos_device(letter):
        return False, "临时盘符映射失败"
    return True, ""


def subst_remove(letter: str) -> None:
    if not letter:
        return
    subprocess.run(["subst", letter[:2].upper(), "/d"], capture_output=True, creationflags=CREATE_NO_WINDOW)


def unique_path(directory: str, filename: str) -> str:
    os.makedirs(directory, exist_ok=True)
    base, ext = os.path.splitext(filename)
    candidate = os.path.join(directory, filename)
    idx = 1
    while os.path.exists(candidate):
        candidate = os.path.join(directory, f"{base} ({idx}){ext}")
        idx += 1
    return candidate


def is_zip_office(path: str) -> str | None:
    try:
        with open(path, "rb") as f:
            if f.read(4) != ZIP_SIG:
                return None
        with zipfile.ZipFile(path, "r") as z:
            names = set(z.namelist())
    except Exception:
        return None
    if "[Content_Types].xml" not in names:
        return None
    found = []
    if any(n.startswith("ppt/") for n in names):
        found.append("ppt")
    if any(n.startswith("word/") for n in names):
        found.append("word")
    if any(n.startswith("xl/") for n in names):
        found.append("excel")
    return found[0] if len(found) == 1 else None


def validate_office_file(path: str, kind: str) -> bool:
    try:
        if not os.path.isfile(path) or os.path.getsize(path) < 1024:
            return False
        with open(path, "rb") as f:
            sig = f.read(4)
        if sig == ZIP_SIG:
            return is_zip_office(path) == kind
        return sig == OLE_SIG
    except Exception:
        return False


def format_for(kind: str, ext: str) -> int | None:
    ext = ext.lower()
    if kind == "ppt":
        return PPT_FORMAT.get(ext)
    if kind == "word":
        return WORD_FORMAT.get(ext)
    return EXCEL_FORMAT.get(ext)


def modern_ext(kind: str, orig_ext: str) -> str:
    ext = orig_ext.lower()
    valid = {
        "ppt": (".pptx", ".pptm", ".potx", ".ppsx"),
        "word": (".docx", ".docm", ".dotx"),
        "excel": (".xlsx", ".xlsm", ".xltx"),
    }[kind]
    if ext in valid:
        return ext
    return {"ppt": ".pptx", "word": ".docx", "excel": ".xlsx"}[kind]


def saveas_filetypes(kind: str, orig_ext: str) -> list[tuple[str, str]]:
    types = {
        "ppt": [
            ("PowerPoint 演示文稿 (*.pptx)", "*.pptx"),
            ("启用宏的演示文稿 (*.pptm)", "*.pptm"),
        ],
        "word": [
            ("Word 文档 (*.docx)", "*.docx"),
            ("启用宏的 Word 文档 (*.docm)", "*.docm"),
        ],
        "excel": [
            ("Excel 工作簿 (*.xlsx)", "*.xlsx"),
            ("启用宏的工作簿 (*.xlsm)", "*.xlsm"),
        ],
    }[kind]
    target_pat = f"*{orig_ext.lower()}"
    if any(t[1].lower() == target_pat for t in types):
        return [t for t in types if t[1].lower() == target_pat] + [t for t in types if t[1].lower() != target_pat]
    legacy_labels = {
        ".ppt": "PowerPoint 97-2003 演示文稿 (*.ppt)",
        ".doc": "Word 97-2003 文档 (*.doc)",
        ".xls": "Excel 97-2003 工作簿 (*.xls)",
    }
    head = (legacy_labels.get(orig_ext.lower(), f"原格式 (*{orig_ext})"), target_pat)
    return [head] + types


def shorten_middle(text: str, max_len: int = 62) -> str:
    if len(text) <= max_len:
        return text
    keep = max(10, (max_len - 3) // 2)
    return text[:keep] + " ... " + text[-(max_len - keep - 3):]
