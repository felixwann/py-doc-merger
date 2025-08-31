#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
DocMerger (Python 3.8, Windows)
- 从 Windows 资源管理器选择文件夹，收集其中的 .doc / .docx（可选递归）
- 直接按稳定顺序拼接为 merged.docx
- 不主动插入分页符；在第二个及以后文档前插入“连续分节符”以尽量保留版式

依赖：
  pip install pywin32
注意：
  需要本机安装 Microsoft Word（通过 COM 自动化合并）。
"""

import sys
import traceback
from pathlib import Path
from typing import List

import tkinter as tk
from tkinter import filedialog, messagebox

try:
    import win32com.client  # pywin32
    from win32com.client import constants as wd  # 可能不完整
except ModuleNotFoundError:
    print("[ERROR] 未安装 pywin32，请先执行：pip install pywin32")
    sys.exit(1)

# ---------- Word 常量回退（不同环境 constants 可能缺失，以下数值来自官方枚举） ----------
def _const(name: str, default: int) -> int:
    try:
        return getattr(wd, name)
    except Exception:
        return default

WD_ALERTS_NONE = _const("wdAlertsNone", 0)

# Range.Collapse 方向
WD_COLLAPSE_END = _const("wdCollapseEnd", 0)          # 末尾
WD_COLLAPSE_START = _const("wdCollapseStart", 1)      # 开始

# 分节符（BreakType）
WD_SECTION_BREAK_NEXT = _const("wdSectionBreakNextPage", 2)
WD_SECTION_BREAK_CONT = _const("wdSectionBreakContinuous", 3)

# 保存格式
WD_FORMAT_DOCX = _const("wdFormatXMLDocument", 12)

# ---------- GUI & 文件收集 ----------

def ask_folder(root: tk.Tk) -> Path:
    folder = filedialog.askdirectory(parent=root, title="选择包含 .doc/.docx 的文件夹")
    if not folder:
        raise SystemExit("已取消操作。")
    return Path(folder)

def ask_include_subdirs(root: tk.Tk) -> bool:
    return messagebox.askyesno(
        "是否包含子文件夹？",
        "需要递归遍历子文件夹内的文档吗？\n是：包含；否：仅当前文件夹。",
        parent=root,
    )

def collect_word_files(base: Path, recursive: bool) -> List[Path]:
    patterns = ["*.doc", "*.docx"]
    files: List[Path] = []

    def add_matches(p: Path) -> None:
        for pat in patterns:
            files.extend(sorted(p.glob(pat)))

    if recursive:
        add_matches(base)
        for d in base.rglob("*"):
            if d.is_dir():
                add_matches(d)
    else:
        add_matches(base)

    filtered: List[Path] = []
    for f in files:
        name_lower = f.name.lower()
        if name_lower.startswith("~$"):   # Word 临时锁文件
            continue
        if name_lower == "merged.docx":
            continue
        if f.suffix.lower() not in (".doc", ".docx"):
            continue
        filtered.append(f)

    unique_sorted = sorted(
        dict.fromkeys(filtered),
        key=lambda p: (str(p.parent).lower(), p.name.lower())
    )
    return unique_sorted

def ensure_overwrite(root: tk.Tk, out_path: Path) -> bool:
    if not out_path.exists():
        return True
    return messagebox.askyesno("覆盖确认", f"{out_path} 已存在，是否覆盖？", parent=root)

# ---------- 核心合并逻辑（Word COM） ----------

def _end_range(doc):
    """返回折叠在文末的 Range，避免 Range(start, end) 越界。"""
    rng = doc.Content
    # 部分环境无 wdCollapseEnd 常量，这里用回退数值
    rng.Collapse(WD_COLLAPSE_END)
    return rng

def merge_docs(files: List[Path], out_path: Path, root: tk.Tk) -> None:
    if not files:
        messagebox.showwarning("未找到文档", "所选范围内未发现 .doc/.docx 文件。", parent=root)
        return

    word = win32com.client.Dispatch("Word.Application")
    word.Visible = False
    word.DisplayAlerts = WD_ALERTS_NONE

    dest = None
    try:
        dest = word.Documents.Add()

        for idx, file in enumerate(files, 1):
            print(f"[INFO] 追加({idx}/{len(files)}): {file}")

            # 第2个及以后文档前插入“连续分节符”，尽量保留各文档的节/页眉页脚样式
            if idx > 1:
                _end_range(dest).InsertBreak(WD_SECTION_BREAK_CONT)

            # 始终在文末插入，避免覆盖先前内容
            _end_range(dest).InsertFile(
                str(file),
                ConfirmConversions=False,
                Link=False,
                Attachment=False
            )

        # 轻度清理文末多余空段（保守处理）
        try:
            while dest.Paragraphs.Count > 1:
                last_p = dest.Paragraphs.Last
                t = last_p.Range.Text
                # 仅包含回车 或 分页符+回车 的段落视为空
                if t in ("\r", "\x0c\r"):
                    last_p.Range.Delete()
                else:
                    break
        except Exception:
            pass

        out_path.parent.mkdir(parents=True, exist_ok=True)
        dest.SaveAs2(str(out_path), FileFormat=WD_FORMAT_DOCX)
        dest.Close(SaveChanges=False)
        word.Quit()
        messagebox.showinfo("合并完成", f"已生成：\n{out_path}", parent=root)

    except Exception as e:
        err = traceback.format_exc()
        print(err)
        if dest is not None:
            try:
                dest.Close(SaveChanges=False)
            except Exception:
                pass
        try:
            word.Quit()
        except Exception:
            pass
        messagebox.showerror("发生错误", f"合并失败：\n{e}\n\n详细：\n{err}", parent=root)
        raise

# ---------- 入口 ----------

def main():
    root = tk.Tk()
    root.withdraw()

    base = ask_folder(root)
    recursive = ask_include_subdirs(root)

    files = collect_word_files(base, recursive)
    if not files:
        messagebox.showwarning("未找到文档", "所选范围内未发现 .doc/.docx 文件。", parent=root)
        return

    out_path = base / "merged.docx"
    if not ensure_overwrite(root, out_path):
        messagebox.showinfo("已取消", "已取消覆盖，操作终止。", parent=root)
        return

    merge_docs(files, out_path, root)

if __name__ == "__main__":
    main()
