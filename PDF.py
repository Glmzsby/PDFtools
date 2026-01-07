# pdf_tools_gui.py
# A complete GUI for PDF merge + delete-pages (supports encrypted PDFs via password prompt).
# Dependencies:
#   - Required: tkinter (built-in), pypdf (recommended) OR PyPDF2
#   - Optional (drag & drop): tkinterdnd2  -> pip install tkinterdnd2
#
# Run:
#   python pdf_tools_gui.py

from __future__ import annotations

import os
import sys
import traceback
import json
import urllib.request
import urllib.error
import webbrowser
from dataclasses import dataclass
from pathlib import Path
from typing import Callable, Iterable, Optional

# Fix for PyInstaller -w (noconsole) mode where sys.stdout/stderr are None
# causing libraries like docx2pdf (tqdm) to crash.
if sys.stdout is None:
    class NullWriter:
        def write(self, text): pass
        def flush(self): pass
    sys.stdout = NullWriter()
    sys.stderr = NullWriter()

import tkinter as tk
from tkinter import ttk, filedialog, messagebox, simpledialog

try:
    from pypdf import PdfReader, PdfWriter  # type: ignore
except Exception:
    from PyPDF2 import PdfReader, PdfWriter  # type: ignore

try:
    from docx2pdf import convert as docx_convert
except ImportError:
    docx_convert = None


# ------------------------- PDF core -------------------------

def _normalize_path(s: str) -> str:
    s = s.strip().strip('"').strip("'")
    return s


def _ask_password(parent: tk.Tk, pdf_name: str) -> Optional[str]:
    # Return None means user cancelled.
    return simpledialog.askstring(
        "PDF 密码",
        f"请输入密码：\n{pdf_name}\n\n(留空则尝试空密码)",
        parent=parent,
        show="*",
    )


def _read_pdf_with_password(parent: tk.Tk, path: Path, max_tries: int = 5) -> PdfReader:
    r = PdfReader(str(path))
    if getattr(r, "is_encrypted", False):
        # 1. Try blank password first (silently). 
        # Many PDFs have owner password but no user password.
        try:
            if r.decrypt("") != 0: # pypdf returns 1/2 on success, 0 on fail. PyPDF2 similar.
                return r
        except Exception:
            pass

        # 2. If blank failed, prompt user.
        for _ in range(max_tries):
            pw = _ask_password(parent, path.name)
            if pw is None:
                raise RuntimeError(f"取消输入密码：{path.name}")
            try:
                ok = r.decrypt(pw)  # pypdf: int, PyPDF2: int/bool
                if ok:
                    return r
                if pw == "":
                    # If blank password failed manually, continue to prompt.
                    continue
            except Exception:
                pass
        raise RuntimeError(f"无法解密 PDF：{path}")
    return r


def _parse_pages_spec(spec: str) -> set[int]:
    """
    Parse page spec like: "5 6 9 11-13"  (1-based indices).
    Returns a set of 1-based pages.
    """
    spec = spec.strip()
    if not spec:
        return set()

    pages: set[int] = set()
    for tok in spec.split():
        if "-" in tok:
            a, b = tok.split("-", 1)
            a_i, b_i = int(a), int(b)
            if a_i <= 0 or b_i <= 0:
                raise ValueError("页码必须为正整数 (从1开始)。")
            if a_i > b_i:
                a_i, b_i = b_i, a_i
            pages.update(range(a_i, b_i + 1))
        else:
            n = int(tok)
            if n <= 0:
                raise ValueError("页码必须为正整数 (从1开始)。")
            pages.add(n)
    return pages


def merge_pdfs(
    parent: tk.Tk,
    paths: list[Path],
    out_path: Path,
    status: Callable[[str], None],
) -> None:
    if not paths:
        raise ValueError("未选择输入 PDF 文件。")

    out_path.parent.mkdir(parents=True, exist_ok=True)

    w = PdfWriter()
    for i, p in enumerate(paths, start=1):
        status(f"[{i}/{len(paths)}] 正在读取：{p.name}")
        r = _read_pdf_with_password(parent, p)
        for page in r.pages:
            w.add_page(page)

    status("正在写入文件...")
    with open(out_path, "wb") as f:
        w.write(f)
    status(f"完成：{out_path}")


def delete_pages(
    parent: tk.Tk,
    in_path: Path,
    delete_pages_1based: set[int],
    out_path: Path,
    status: Callable[[str], None],
) -> None:
    out_path.parent.mkdir(parents=True, exist_ok=True)

    status(f"正在读取：{in_path.name}")
    r = _read_pdf_with_password(parent, in_path)
    total = len(r.pages)
    delete_0based = {p - 1 for p in delete_pages_1based if 1 <= p <= total}

    w = PdfWriter()
    kept = 0
    for idx, page in enumerate(r.pages):
        if idx not in delete_0based:
            w.add_page(page)
            kept += 1

    status(f"正在写入文件... (删除了 {len(delete_0based)} 页，保留 {kept}/{total})")
    with open(out_path, "wb") as f:
        w.write(f)
    status(f"完成：{out_path}")


# ------------------------- GUI layout helpers -------------------------

@dataclass
class AppState:
    mode: str = "merge"  # "merge" or "delete"


class DropZone(ttk.Frame):
    """
    A dashed drop-zone styled area.
    If tkinterdnd2 is available, it can accept file drops.
    If not available, it gracefully falls back to click-to-browse (unless on_click is None).
    """

    def __init__(
        self,
        master: tk.Widget,
        text: str,
        on_drop_paths: Callable[[list[str]], None],
        on_click: Optional[Callable[[], None]] = None,
        height: int = 220,
        **kwargs,
    ) -> None:
        super().__init__(master, **kwargs)
        self.on_drop_paths = on_drop_paths
        self.on_click = on_click

        self.canvas = tk.Canvas(self, height=height, highlightthickness=0, bg="white")
        self.canvas.pack(fill="both", expand=True)

        self._text = text
        self._dash_rect_id = None
        self._text_id = None

        self.canvas.bind("<Configure>", self._redraw)
        
        self._dnd_enabled = False
        self._enable_dnd_if_possible()
        
        # Logic: If DND is enabled, we disable click (per user request).
        # If DND is NOT enabled, we MUST enable click so the app is usable.
        if not self._dnd_enabled and self.on_click:
            self.canvas.bind("<Button-1>", lambda _e: self.on_click())
            self.canvas.configure(cursor="hand2")

    def set_text(self, text: str) -> None:
        self._text = text
        self._redraw()

    def _redraw(self, _event: Optional[tk.Event] = None) -> None:
        self.canvas.delete("all")
        w = max(10, self.canvas.winfo_width())
        h = max(10, self.canvas.winfo_height())

        pad = 10
        x0, y0 = pad, pad
        x1, y1 = w - pad, h - pad

        self._dash_rect_id = self.canvas.create_rectangle(
            x0,
            y0,
            x1,
            y1,
            dash=(6, 6),
            outline="#444444",
            width=2,
        )
        
        # Text layout logic to avoid overlap
        center_y = h // 2
        
        # If height is small (e.g. < 100), adjust layout
        is_small = h < 100
        
        if is_small:
            # Compact mode: single line or tight spacing
            main_y = center_y - 8 if self._dnd_enabled else center_y - 8
            sub_y = center_y + 12
        else:
            main_y = center_y
            sub_y = y1 - 22

        self._text_id = self.canvas.create_text(
            (w // 2, main_y),
            text=self._text,
            fill="#222222",
            font=("Segoe UI", 12),
            justify="center",
        )

        sub_text = ""
        sub_color = "#666666"
        
        if self._dnd_enabled:
            sub_text = "(支持拖拽文件到此处)"
        elif self.on_click:
            sub_text = "(不支持拖拽 - 点击浏览)"
            sub_color = "#cc0000" # Red warning
        else:
            sub_text = "(不支持拖拽)"
            
        # Only show sub-text if there is enough space or it's critical
        if not is_small or not self._dnd_enabled:
             self.canvas.create_text(
                (w // 2, sub_y),
                text=sub_text,
                fill=sub_color,
                font=("Segoe UI", 9),
            )

    def _enable_dnd_if_possible(self) -> None:
        try:
            # tkinterdnd2 must create a TkinterDnD.Tk() root to fully enable DnD.
            # But we can still register drop targets on a widget if the root is already that type.
            # If not, we gracefully disable DnD.
            import tkinterdnd2  # type: ignore

            root = self.winfo_toplevel()
            if not hasattr(root, "drop_target_register"):
                self._dnd_enabled = False
                return

            self.drop_target_register = getattr(self, "drop_target_register")  # for type check friendliness

            self.drop_target_register("DND_Files")
            self.dnd_bind("<<Drop>>", self._on_drop_event)
            self._dnd_enabled = True
        except Exception:
            self._dnd_enabled = False

    def _on_drop_event(self, event: tk.Event) -> None:
        data = getattr(event, "data", "")
        if not data:
            return
        # tkinterdnd2 uses braces for paths with spaces: {C:\a b\c.pdf} {D:\x.pdf}
        paths = self._split_dnd_files(data)
        self.on_drop_paths(paths)

    @staticmethod
    def _split_dnd_files(data: str) -> list[str]:
        data = data.strip()
        if not data:
            return []
        out: list[str] = []
        buf = ""
        in_brace = False
        for ch in data:
            if ch == "{":
                in_brace = True
                buf = ""
            elif ch == "}":
                in_brace = False
                if buf.strip():
                    out.append(buf.strip())
                buf = ""
            elif ch.isspace() and not in_brace:
                if buf.strip():
                    out.append(buf.strip())
                buf = ""
            else:
                buf += ch
        if buf.strip():
            out.append(buf.strip())
        return out


def _get_desktop_path() -> Path:
    return Path.home() / "Desktop"

def _check_overwrite(parent: tk.Widget, path: Path) -> bool:
    """
    Checks if file exists. If so, asks user to overwrite.
    Returns True if safe to proceed (not exist or user said yes).
    Returns False if user said no.
    """
    if path.exists():
        app = parent.winfo_toplevel()
        try:
            lang = getattr(app, "language", "zh")
            i18n = getattr(app, "i18n", {})
            title = i18n.get(lang, {}).get("file_exists_title", "文件已存在")
            prompt = i18n.get(lang, {}).get("file_exists_prompt", "文件已存在：\n{name}\n\n是否覆盖？").format(name=path.name)
        except Exception:
            title = "文件已存在"
            prompt = f"文件已存在：\n{path.name}\n\n是否覆盖？"
        return messagebox.askyesno(title, prompt, parent=parent)
    return True

# ------------------------- Main App -------------------------

class PdfToolsApp:
    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.language = "zh"
        self.i18n = {
            "zh": {
                "app_title": "PDF 工具箱",
                "mode_merge": "PDF 合并",
                "mode_delete": "删除页面",
                "mode_word2pdf": "Word 转 PDF",
                "mode_homework": "文件齐全检测",
                "tutorial_btn": "点击此处查看教程",
                "settings_btn": "设置",
                "settings_title": "设置",
                "settings_default_mode": "优先默认显示的工具",
                "settings_visible": "显示的功能",
                "settings_language": "语言",
                "lang_zh": "简体中文",
                "lang_en": "English",
                "check_update": "检查更新",
                "save": "保存",
                "cancel": "取消",
                "merge_title": "PDF 合并",
                "merge_output": "输出设置",
                "label_folder": "文件夹：",
                "browse": "浏览...",
                "label_filename": "文件名：",
                "start_merge": "开始合并",
                "add_files": "添加文件",
                "move_up": "上移",
                "move_down": "下移",
                "remove_selected": "移除选中",
                "clear_list": "清空列表",
                "merge_hint": "拖入 PDF 文件到此区域",
                "delete_title": "删除 PDF 页面",
                "delete_select_frame": "选择要删除的页面 (灰色 = 删除)",
                "select_all": "全选",
                "unselect_all": "取消全选",
                "invert_select": "反选",
                "delete_input_pdf": "输入 PDF：",
                "delete_output_dir": "输出文件夹：",
                "delete_run": "删除选中页面",
                "delete_hint": "拖入 PDF 文件到此空白区域",
                "word_title": "Word 转 PDF",
                "word_output": "输出设置",
                "convert_to_pdf": "转换为 PDF",
                "word_hint": "拖入 Word 文件到此区域",
                "tutorial_title": "使用教程",
                "tutorial_text": (
                    "【PDF 工具箱使用教程】\n\n"
                    "1. PDF 合并\n"
                    "   - 将多个 PDF 文件拖入虚线框，或点击“添加文件”按钮添加。\n"
                    "   - 在列表中选中文件，使用右侧按钮调整顺序 (上移/下移) 或移除。\n"
                    "   - 设置输出文件夹和文件名，点击“开始合并”即可合并为一个文件。\n\n"
                    "2. 删除页面\n"
                    "   - 拖入或选择一个 PDF 文件。\n"
                    "   - 界面会显示所有页面的方块网格 (灰色表示选中)。\n"
                    "   - 点击方块选中要【删除】的页面 (再次点击取消)。\n"
                    "   - 支持“全选”和“取消全选”快速操作。\n"
                    "   - 确认无误后，点击“删除选中页面”生成新文件。\n\n"
                    "3. Word 转 PDF\n"
                    "   - 切换到 Word 转 PDF 界面。\n"
                    "   - 将 docx 文件批量拖入虚线框。\n"
                    "   - 程序会自动将它们转换为同名的 PDF 文件。\n\n"
                    "4. 文件齐全检测\n"
                    "   - 选择或拖入目标文件夹，在清单中输入需检查的条目。\n"
                    "   - 点击“开始检测”，在下方日志查看不齐全、已匹配、重复项。\n"
                    "   - 可设置输出文件路径并点击“输出TXT”导出简要结果。\n\n"
                    "注意：\n"
                    "   - 大部分加密 PDF 可直接自动处理，无需手动输入密码。\n"
                    "   - 如果文件确实设置了打开密码，程序会弹窗提示输入。"
                ),
                "ready": "就绪。",
                "file_exists_title": "文件已存在",
                "file_exists_prompt": "文件已存在：\n{name}\n\n是否覆盖？",
                "at_least_one_feature": "至少显示一个功能",
                "filetype_pdf": "PDF 文件",
                "filetype_all": "所有文件",
                "dlg_select_pdf": "选择 PDF 文件 (按合并顺序)",
                "dlg_select_word": "选择 Word 文件",
                "dlg_choose_output_dir": "选择输出文件夹",
                "mode_log_merge": "模式：PDF 合并",
                "mode_log_delete": "模式：删除页面",
                "mode_log_word": "模式：Word 转 PDF",
                "mode_log_homework": "模式：作业查收",
                "merge_warn_add_one": "请至少添加一个 PDF 文件。",
                "output_dir_empty": "输出文件夹路径不能为空。",
                "output_dir_missing": "输出文件夹不存在：\n{dir}",
                "output_name_empty": "输出文件名不能为空。",
                "saved_to": "已保存：\n{path}",
                "merge_start": "开始合并...",
                "merge_fail_title": "合并失败",
                "merge_added_count": "已添加 {count} 个 PDF 文件。",
                "merge_no_valid": "未添加有效的 PDF 文件 (请检查扩展名)。",
                "delete_choose_input": "请选择输入 PDF 文件。",
                "delete_input_missing": "输入 PDF 路径不存在。",
                "delete_start": "开始删除页面...",
                "delete_fail_title": "删除页面失败",
                "delete_confirm_none": "未选择要删除的页面。\n输出文件将与输入文件相同。\n是否继续？",
                "word_docx2pdf_missing": "未安装 docx2pdf 或导入失败。",
                "word_add_one": "请至少添加一个 Word 文件。",
                "word_convert_start": "开始转换...",
                "word_converting_item": "[{i}/{total}] 正在转换：{name}",
                "word_skipped_overwrite": "已跳过 (拒绝覆盖)：{name}",
                "word_convert_error": "转换错误 {name}：{err}",
                "word_done_info": "完成。\n成功转换 {success}/{total} 个文件。",
                "word_done_log": "批量转换完成。{success}/{total} 成功。",
                "error_detail_below": "(详情请见下方日志)",
                "hw_title": "文件齐全检测",
                "hw_folder": "目标文件夹：",
                "hw_browse": "浏览...",
                "hw_drop_text": "拖入文件夹",
                "hw_names_label": "清单（用顿号、逗号或换行分隔）",
                "hw_start_check": "开始检测",
                "error_title": "错误",
                "hw_select_folder": "请选择文件夹。",
                "hw_invalid_folder": "无效的文件夹路径。",
                "hw_enter_names": "请输入清单内容。",
                "hw_no_valid_names": "未找到有效条目。",
                "hw_read_folder_fail": "无法读取文件夹：{err}",
                "hw_check_result_title": "检查结果",
                "hw_check_result_info": "检测完成。\n不齐全数量：{n}\n(详情请见下方日志)",
                "hw_export_path": "输出文件路径：",
                "hw_export_btn": "输出TXT",
                "hw_export_done": "已输出：{path}",
                "hw_export_fail": "输出失败：{err}",
            },
            "en": {
                "app_title": "PDF Toolbox",
                "mode_merge": "Merge PDFs",
                "mode_delete": "Delete Pages",
                "mode_word2pdf": "Word to PDF",
                "mode_homework": "File Completeness Check",
                "tutorial_btn": "View Tutorial",
                "settings_btn": "Settings",
                "settings_title": "Settings",
                "settings_default_mode": "Preferred default tool",
                "settings_visible": "Visible Features",
                "settings_language": "Language",
                "lang_zh": "Simplified Chinese",
                "lang_en": "English",
                "check_update": "Check for Updates",
                "save": "Save",
                "cancel": "Cancel",
                "merge_title": "Merge PDFs",
                "merge_output": "Output",
                "label_folder": "Folder:",
                "browse": "Browse...",
                "label_filename": "Filename:",
                "start_merge": "Start Merge",
                "add_files": "Add files",
                "move_up": "Move up",
                "move_down": "Move down",
                "remove_selected": "Remove selected",
                "clear_list": "Clear list",
                "merge_hint": "Drop PDF files here",
                "delete_title": "Delete PDF Pages",
                "delete_select_frame": "Select pages to delete (Gray = delete)",
                "select_all": "Select all",
                "unselect_all": "Unselect all",
                "invert_select": "Invert",
                "delete_input_pdf": "Input PDF:",
                "delete_output_dir": "Output folder:",
                "delete_run": "Delete selected pages",
                "delete_hint": "Drop a PDF here",
                "word_title": "Word to PDF",
                "word_output": "Output",
                "convert_to_pdf": "Convert to PDF",
                "word_hint": "Drop Word files here",
                "tutorial_title": "Tutorial",
                "tutorial_text": (
                    "How to use:\n\n"
                    "1) Merge PDFs\n"
                    "   - Drag multiple PDF files into the dashed area or click Add files.\n"
                    "   - Select items in the list, use buttons to change order or remove.\n"
                    "   - Set output folder and filename, then click Start Merge.\n\n"
                    "2) Delete Pages\n"
                    "   - Drag or select a PDF.\n"
                    "   - A grid shows all pages (gray means selected to delete).\n"
                    "   - Click to toggle page selection; use Select all/Unselect all.\n"
                    "   - Click Delete selected pages to save.\n\n"
                    "3) Word to PDF\n"
                    "   - Drag docx files into the dashed area.\n"
                    "   - The app converts them to PDFs with the same name.\n\n"
                    "4) File Completeness Check\n"
                    "   - Select or drop the target folder; enter the list to check.\n"
                    "   - Click Start Check; see Missing/Present/Duplicates in the log.\n"
                    "   - Set export path and click Export TXT to save a brief report.\n\n"
                    "Notes:\n"
                    "   - Most encrypted PDFs can be handled automatically.\n"
                    "   - If a file has an open password, you will be prompted."
                ),
                "ready": "Ready.",
                "file_exists_title": "File Exists",
                "file_exists_prompt": "File exists:\n{name}\n\nOverwrite?",
                "at_least_one_feature": "Keep at least one feature visible",
                "filetype_pdf": "PDF Files",
                "filetype_all": "All Files",
                "dlg_select_pdf": "Select PDF files (in merge order)",
                "dlg_select_word": "Select Word files",
                "dlg_choose_output_dir": "Choose output folder",
                "mode_log_merge": "Mode: Merge PDFs",
                "mode_log_delete": "Mode: Delete Pages",
                "mode_log_word": "Mode: Word to PDF",
                "mode_log_homework": "Mode: Homework Check",
                "merge_warn_add_one": "Please add at least one PDF.",
                "output_dir_empty": "Output folder cannot be empty.",
                "output_dir_missing": "Output folder does not exist:\n{dir}",
                "output_name_empty": "Output filename cannot be empty.",
                "saved_to": "Saved:\n{path}",
                "merge_start": "Starting merge...",
                "merge_fail_title": "Merge Failed",
                "merge_added_count": "Added {count} PDF files.",
                "merge_no_valid": "No valid PDF files added (check extension).",
                "delete_choose_input": "Please choose input PDF.",
                "delete_input_missing": "Input PDF path does not exist.",
                "delete_start": "Deleting pages...",
                "delete_fail_title": "Delete Pages Failed",
                "delete_confirm_none": "No pages selected to delete.\nOutput will be same as input.\nContinue?",
                "word_docx2pdf_missing": "docx2pdf not installed or import failed.",
                "word_add_one": "Please add at least one Word file.",
                "word_convert_start": "Starting conversion...",
                "word_converting_item": "[{i}/{total}] Converting: {name}",
                "word_skipped_overwrite": "Skipped (overwrite denied): {name}",
                "word_convert_error": "Convert error {name}: {err}",
                "word_done_info": "Done.\nConverted {success}/{total} files successfully.",
                "word_done_log": "Batch convert done. {success}/{total} succeeded.",
                "error_detail_below": "(See details in log below)",
                "hw_title": "File Completeness Check",
                "hw_folder": "Target folder:",
                "hw_browse": "Browse...",
                "hw_drop_text": "Drop folder here",
                "hw_names_label": "List (separated by comma or newline)",
                "hw_start_check": "Start Check",
                "error_title": "Error",
                "hw_select_folder": "Please select a folder.",
                "hw_invalid_folder": "Invalid folder path.",
                "hw_enter_names": "Please enter list content.",
                "hw_no_valid_names": "No valid items found.",
                "hw_read_folder_fail": "Failed to read folder: {err}",
                "hw_check_result_title": "Check Result",
                "hw_check_result_info": "Check completed.\nMissing count: {n}\n(See log below)",
                "hw_export_path": "Export file path:",
                "hw_export_btn": "Export TXT",
                "hw_export_done": "Exported: {path}",
                "hw_export_fail": "Export failed: {err}",
            },
        }
        self.root.title(self.i18n[self.language]["app_title"])
        self.root.geometry("940x620")
        self.root.minsize(940, 620)

        self.state = AppState(mode="merge")
        self.default_mode = "merge"
        self.visible_modes = {"merge": True, "delete": True, "word2pdf": True, "homework": True}
        self.version = "v1.0.5"
        self.github_release_api = "https://api.github.com/repos/Glmzsby/PDFtools/releases/latest"
        self.github_release_page = "https://github.com/Glmzsby/PDFtools/releases/latest"
        self._load_settings()
        
        # New state for delete page
        self.delete_all_pages_count: int = 0
        self.delete_selected_indices: set[int] = set() # 0-based indices to delete
        
        # Global style
        style = ttk.Style()
        try:
            style.theme_use("clam")
        except Exception:
            pass

        self._build_layout()
        self._update_sidebar_visibility()
        self._set_mode(self.default_mode)

    # ---------- layout ----------

    def _build_layout(self) -> None:
        outer = ttk.Frame(self.root, padding=10)
        outer.pack(fill="both", expand=True)

        outer.columnconfigure(0, weight=1)
        outer.columnconfigure(1, weight=0)
        outer.columnconfigure(2, weight=0)
        outer.rowconfigure(0, weight=1)

        # Main area
        self.main = ttk.Frame(outer)
        self.main.grid(row=0, column=0, sticky="nsew")
        self.main.columnconfigure(0, weight=1)
        self.main.rowconfigure(0, weight=0)
        self.main.rowconfigure(1, weight=1)
        self.main.rowconfigure(2, weight=0)

        def _draw_vsep(_e=None):
            self.vsep.delete("all")
            x = max(1, self.vsep.winfo_width() // 2)
            self.vsep.create_line(
                x,
                0,
                x,
                self.vsep.winfo_height(),
                dash=(6, 6),
                fill="#888888",
                width=2,
            )

        self.vsep = tk.Canvas(outer, width=18, highlightthickness=0)
        self.vsep.grid(row=0, column=1, sticky="ns", padx=12)
        self.vsep.bind("<Configure>", _draw_vsep)

        # Top bar (thin)
        self.topbar = ttk.Frame(self.main)
        self.topbar.grid(row=0, column=0, sticky="ew")
        self.topbar.columnconfigure(0, weight=1)
        ttk.Label(self.topbar, text="").grid(row=0, column=0, sticky="w")

        # Dynamic content container
        self.content = ttk.Frame(self.main)
        self.content.grid(row=1, column=0, sticky="nsew")
        self.content.columnconfigure(0, weight=1)
        self.content.rowconfigure(0, weight=1)

        # Bottom status log
        self.log = tk.Text(self.main, height=8, wrap="word")
        self.log.grid(row=2, column=0, sticky="ew", pady=(10, 0))
        self.log.configure(state="disabled")
        self._log(self._txt("ready"))

        # Right sidebar
        self.sidebar = ttk.Frame(outer, width=180)
        self.sidebar.grid(row=0, column=2, sticky="ns")
        self.sidebar.grid_propagate(False)

        ttk.Label(self.sidebar, text=self.i18n[self.language]["app_title"], font=("Segoe UI", 14, "bold")).pack(
            anchor="n", pady=(6, 12), padx=10
        )

        self.btn_merge = ttk.Button(self.sidebar, text=self.i18n[self.language]["mode_merge"], command=lambda: self._set_mode("merge"))
        self.btn_delete = ttk.Button(self.sidebar, text=self.i18n[self.language]["mode_delete"], command=lambda: self._set_mode("delete"))
        self.btn_word2pdf = ttk.Button(self.sidebar, text=self.i18n[self.language]["mode_word2pdf"], command=lambda: self._set_mode("word2pdf"))
        self.btn_homework = ttk.Button(self.sidebar, text=self.i18n[self.language]["mode_homework"], command=lambda: self._set_mode("homework"))
        
        self.btn_merge.pack(fill="x", padx=10, pady=(0, 8))
        self.btn_delete.pack(fill="x", padx=10, pady=(0, 8))
        self.btn_word2pdf.pack(fill="x", padx=10, pady=(0, 8))
        self.btn_homework.pack(fill="x", padx=10, pady=(0, 12))

        # Single separator for ordering purposes
        self.sidebar_sep = ttk.Separator(self.sidebar)
        self.sidebar_sep.pack(fill="x", padx=10, pady=10)

        # Tutorial button
        self.btn_tutorial = ttk.Button(self.sidebar, text=self.i18n[self.language]["tutorial_btn"], command=self._show_tutorial)
        self.btn_tutorial.pack(
            anchor="n", padx=10, pady=(15, 0), fill="x"
        )
        self.btn_settings = ttk.Button(self.sidebar, text=self.i18n[self.language]["settings_btn"], command=self._open_settings)
        self.btn_settings.pack(
            anchor="n", padx=10, pady=(10, 0), fill="x"
        )

        # Build pages
        self._build_merge_page()
        self._build_delete_page()
        self._build_word2pdf_page()
        self._build_homework_page()

    def _show_tutorial(self) -> None:
        tutorial_text = self.i18n[self.language]["tutorial_text"]
        
        top = tk.Toplevel(self.root)
        top.title(self.i18n[self.language]["tutorial_title"])
        top.geometry("600x450")
        
        root_x = self.root.winfo_x()
        root_y = self.root.winfo_y()
        top.geometry(f"+{root_x + 50}+{root_y + 50}")
        
        txt = tk.Text(top, wrap="word", font=("Segoe UI", 11), padx=15, pady=15)
        txt.pack(fill="both", expand=True)
        txt.insert("1.0", tutorial_text)
        txt.configure(state="disabled")
        
        ttk.Button(top, text=self.i18n[self.language]["cancel"], command=top.destroy).pack(pady=10)

    def _clear_content(self) -> None:
        for w in self.content.winfo_children():
            w.grid_forget()
        try:
            self.page_merge.grid_forget()
            self.page_delete.grid_forget()
            self.page_word2pdf.grid_forget()
            self.page_homework.grid_forget()
        except Exception:
            pass

    def _update_sidebar_visibility(self) -> None:
        try:
            if self.visible_modes.get("merge", True):
                if not self.btn_merge.winfo_ismapped():
                    self.btn_merge.pack(fill="x", padx=10, pady=(0, 8), before=self.sidebar_sep)
            else:
                self.btn_merge.pack_forget()
            if self.visible_modes.get("delete", True):
                if not self.btn_delete.winfo_ismapped():
                    self.btn_delete.pack(fill="x", padx=10, pady=(0, 8), before=self.sidebar_sep)
            else:
                self.btn_delete.pack_forget()
            if self.visible_modes.get("word2pdf", True):
                if not self.btn_word2pdf.winfo_ismapped():
                    self.btn_word2pdf.pack(fill="x", padx=10, pady=(0, 8), before=self.sidebar_sep)
            else:
                self.btn_word2pdf.pack_forget()
            if self.visible_modes.get("homework", True):
                if not self.btn_homework.winfo_ismapped():
                    self.btn_homework.pack(fill="x", padx=10, pady=(0, 12), before=self.sidebar_sep)
            else:
                self.btn_homework.pack_forget()
        except Exception:
            pass

    def _rebuild_pages(self) -> None:
        try:
            for fr in (getattr(self, "page_merge", None), getattr(self, "page_delete", None), getattr(self, "page_word2pdf", None), getattr(self, "page_homework", None)):
                if fr is not None:
                    fr.destroy()
            self._build_merge_page()
            self._build_delete_page()
            self._build_word2pdf_page()
            self._build_homework_page()
        except Exception:
            pass

    def _apply_language(self) -> None:
        self.root.title(self.i18n[self.language]["app_title"])
        for w in self.sidebar.winfo_children():
            if isinstance(w, ttk.Label):
                w.configure(text=self.i18n[self.language]["app_title"])
        self.btn_merge.configure(text=self.i18n[self.language]["mode_merge"])
        self.btn_delete.configure(text=self.i18n[self.language]["mode_delete"])
        self.btn_word2pdf.configure(text=self.i18n[self.language]["mode_word2pdf"])
        self.btn_homework.configure(text=self.i18n[self.language]["mode_homework"])
        self._rebuild_pages()
        self._set_mode(self.state.mode)
        try:
            self.btn_tutorial.configure(text=self.i18n[self.language]["tutorial_btn"])
            self.btn_settings.configure(text=self.i18n[self.language]["settings_btn"])
        except Exception:
            pass

    def _txt(self, key: str, **kwargs) -> str:
        s = self.i18n.get(self.language, {}).get(key, key)
        try:
            return s.format(**kwargs)
        except Exception:
            return s
    def _settings_path(self) -> Path:
        base = Path.home() / "AppData" / "Roaming" / "PDFToolsApp"
        try:
            base.mkdir(parents=True, exist_ok=True)
        except Exception:
            pass
        return base / "settings.json"
    def _load_settings(self) -> None:
        p = self._settings_path()
        try:
            if p.exists():
                with open(p, "r", encoding="utf-8") as f:
                    data = json.load(f)
                lang = data.get("language", self.language)
                dm = data.get("default_mode", self.default_mode)
                vis = data.get("visible_modes", self.visible_modes)
                if isinstance(vis, dict) and any(vis.values()):
                    self.visible_modes = {k: bool(vis.get(k, True)) for k in ("merge","delete","word2pdf","homework")}
                self.language = lang if lang in ("zh","en") else self.language
                if dm in ("merge","delete","word2pdf","homework") and self.visible_modes.get(dm, True):
                    self.default_mode = dm
                else:
                    self.default_mode = next((k for k in ("merge","delete","word2pdf","homework") if self.visible_modes.get(k, False)), "merge")
        except Exception:
            pass
    def _save_settings(self) -> None:
        data = {
            "language": self.language,
            "default_mode": self.default_mode,
            "visible_modes": self.visible_modes,
        }
        try:
            with open(self._settings_path(), "w", encoding="utf-8") as f:
                json.dump(data, f, ensure_ascii=False, indent=2)
        except Exception:
            pass

    def _open_settings(self) -> None:
        top = tk.Toplevel(self.root)
        top.title(self.i18n[self.language]["settings_title"])
        top.geometry("460x420")
        top.resizable(False, False)
        frm = ttk.Frame(top, padding=12)
        frm.pack(fill="both", expand=True)
        ttk.Label(frm, text=self.i18n[self.language]["settings_default_mode"]).grid(row=0, column=0, sticky="w", pady=6)
        # Preferred default tool: dropdown
        frm.columnconfigure(1, weight=1)
        mode_display_map = {
            "merge": self.i18n[self.language]["mode_merge"],
            "delete": self.i18n[self.language]["mode_delete"],
            "word2pdf": self.i18n[self.language]["mode_word2pdf"],
            "homework": self.i18n[self.language]["mode_homework"],
        }
        display_to_key = {v: k for k, v in mode_display_map.items()}
        current_display = mode_display_map.get(self.default_mode, self.i18n[self.language]["mode_merge"])
        mode_var = tk.StringVar(value=current_display)
        mode_cb = ttk.Combobox(frm, textvariable=mode_var, values=list(mode_display_map.values()), state="readonly")
        mode_cb.grid(row=0, column=1, sticky="ew", pady=6)
        ttk.Label(frm, text=self.i18n[self.language]["settings_visible"]).grid(row=1, column=0, sticky="w", pady=(10, 4))
        v_merge = tk.BooleanVar(value=self.visible_modes.get("merge", True))
        v_delete = tk.BooleanVar(value=self.visible_modes.get("delete", True))
        v_word = tk.BooleanVar(value=self.visible_modes.get("word2pdf", True))
        v_hw = tk.BooleanVar(value=self.visible_modes.get("homework", True))
        frm.columnconfigure(1, weight=1)
        visible_dd_text = tk.StringVar()
        def update_visible_text():
            names = []
            if v_merge.get():
                names.append(self.i18n[self.language]["mode_merge"])
            if v_delete.get():
                names.append(self.i18n[self.language]["mode_delete"])
            if v_word.get():
                names.append(self.i18n[self.language]["mode_word2pdf"])
            if v_hw.get():
                names.append(self.i18n[self.language]["mode_homework"])
            visible_dd_text.set(", ".join(names) if names else "")
        visible_btn = ttk.Button(frm, textvariable=visible_dd_text)
        visible_btn.grid(row=1, column=1, sticky="ew")
        vis_menu = tk.Menu(visible_btn, tearoff=0)
        vis_menu.add_checkbutton(label=self.i18n[self.language]["mode_merge"], variable=v_merge, command=update_visible_text)
        vis_menu.add_checkbutton(label=self.i18n[self.language]["mode_delete"], variable=v_delete, command=update_visible_text)
        vis_menu.add_checkbutton(label=self.i18n[self.language]["mode_word2pdf"], variable=v_word, command=update_visible_text)
        vis_menu.add_checkbutton(label=self.i18n[self.language]["mode_homework"], variable=v_hw, command=update_visible_text)
        def open_vis_menu(_e=None):
            x = visible_btn.winfo_rootx()
            y = visible_btn.winfo_rooty() + visible_btn.winfo_height()
            vis_menu.tk_popup(x, y)
        visible_btn.configure(command=open_vis_menu)
        update_visible_text()
        ttk.Label(frm, text=self.i18n[self.language]["settings_language"]).grid(row=6, column=0, sticky="w", pady=(12, 4))
        lang_display_map = {"简体中文": "zh", "English": "en"} if self.language == "zh" else {"Simplified Chinese": "zh", "English": "en"}
        current_lang_display = [k for k, v in lang_display_map.items() if v == self.language][0]
        lang_var = tk.StringVar(value=current_lang_display)
        lang_cb = ttk.Combobox(frm, textvariable=lang_var, values=list(lang_display_map.keys()), state="readonly")
        lang_cb.grid(row=6, column=1, sticky="ew")
        ttk.Button(frm, text=self.i18n[self.language]["check_update"], command=self._check_update).grid(row=7, column=0, columnspan=2, sticky="ew", pady=(12, 4))
        btns = ttk.Frame(frm)
        btns.grid(row=8, column=0, columnspan=2, sticky="ew", pady=10)
        def on_save():
            selected_display_mode = mode_var.get()
            nm = display_to_key.get(selected_display_mode, "merge")
            vis = {"merge": v_merge.get(), "delete": v_delete.get(), "word2pdf": v_word.get(), "homework": v_hw.get()}
            if sum(1 for k in vis.values() if k) == 0:
                messagebox.showwarning(self.i18n[self.language]["settings_title"], self._txt("at_least_one_feature"))
                return
            self.visible_modes = vis
            self.default_mode = nm if vis.get(nm, False) else next(k for k, v in vis.items() if v)
            selected_display = lang_var.get()
            self.language = lang_display_map.get(selected_display, "zh")
            self._update_sidebar_visibility()
            self._apply_language()
            self._set_mode(self.default_mode)
            self._save_settings()
            top.destroy()
        # Replace disabled Update button with active one
        try:
            for w in frm.grid_slaves(row=7):
                w.destroy()
        except Exception:
            pass
        ttk.Button(frm, text=self.i18n[self.language]["check_update"], command=self._check_update).grid(row=7, column=0, columnspan=2, sticky="ew", pady=(12, 4))
        ttk.Button(btns, text=self.i18n[self.language]["save"], command=on_save).pack(side="left", expand=True, fill="x", padx=4)
        ttk.Button(btns, text=self.i18n[self.language]["cancel"], command=top.destroy).pack(side="left", expand=True, fill="x", padx=4)
        try:
            top.transient(self.root)
            top.grab_set()
            top.focus_force()
            self.root.wait_window(top)
        except Exception:
            pass

    def _set_mode(self, mode: str) -> None:
        if mode not in ("merge", "delete", "word2pdf", "homework"):
            mode = "merge"
        if not self.visible_modes.get(mode, True):
            for m in ("merge", "delete", "word2pdf", "homework"):
                if self.visible_modes.get(m, False):
                    mode = m
                    break
        self.state.mode = mode
        
        # Reset buttons
        self.btn_merge.state(["!disabled"])
        self.btn_delete.state(["!disabled"])
        self.btn_word2pdf.state(["!disabled"])
        self.btn_homework.state(["!disabled"])

        self._clear_content()

        if mode == "merge":
            self.page_merge.grid(row=0, column=0, sticky="nsew")
            self.btn_merge.state(["disabled"])
            self._log(self._txt("mode_log_merge"))
        elif mode == "delete":
            self.page_delete.grid(row=0, column=0, sticky="nsew")
            self.btn_delete.state(["disabled"])
            self._log(self._txt("mode_log_delete"))
        elif mode == "word2pdf":
            self.page_word2pdf.grid(row=0, column=0, sticky="nsew")
            self.btn_word2pdf.state(["disabled"])
            self._log(self._txt("mode_log_word"))
        elif mode == "homework":
            self.page_homework.grid(row=0, column=0, sticky="nsew")
            self.btn_homework.state(["disabled"])
            self._log(self._txt("mode_log_homework"))

    def _log(self, msg: str) -> None:
        self.log.configure(state="normal")
        self.log.insert("end", msg.rstrip() + "\n")
        self.log.see("end")
        self.log.configure(state="disabled")
    def _parse_version(self, s: str) -> tuple[int, ...]:
        s = s.strip().lstrip("vV")
        parts = []
        for p in s.split("."):
            try:
                parts.append(int("".join(ch for ch in p if ch.isdigit())))
            except Exception:
                parts.append(0)
        return tuple(parts or [0])
    def _check_update(self) -> None:
        try:
            req = urllib.request.Request(self.github_release_api, headers={"User-Agent": "Mozilla/5.0"})
            with urllib.request.urlopen(req, timeout=6) as resp:
                data = json.loads(resp.read().decode("utf-8", errors="ignore"))
            tag = str(data.get("tag_name") or data.get("name") or "").strip()
            if not tag:
                messagebox.showinfo(self.i18n[self.language]["settings_title"], "未获取到版本信息。")
                return
            cur = self._parse_version(self.version)
            latest = self._parse_version(tag)
            if latest > cur:
                if messagebox.askyesno(self.i18n[self.language]["settings_title"], f"检测到新版本：{tag}\n当前版本：{self.version}\n是否前往下载？"):
                    webbrowser.open(self.github_release_page)
            else:
                messagebox.showinfo(self.i18n[self.language]["settings_title"], f"已是最新版本：{self.version}")
        except Exception as e:
            messagebox.showerror(self.i18n[self.language]["settings_title"], f"检查更新失败：{e}")

    # ---------- Merge page ----------

    def _build_merge_page(self) -> None:
        self.page_merge = ttk.Frame(self.content)
        self.page_merge.columnconfigure(0, weight=1)
        self.page_merge.rowconfigure(0, weight=0)
        self.page_merge.rowconfigure(1, weight=1)
        self.page_merge.rowconfigure(2, weight=0)

        top = ttk.Frame(self.page_merge)
        top.grid(row=0, column=0, sticky="ew")
        top.columnconfigure(0, weight=1)
        ttk.Label(top, text="PDF 合并", font=("Segoe UI", 16, "bold")).grid(row=0, column=0, sticky="w")
        for w in top.grid_slaves():
            if isinstance(w, ttk.Label):
                w.configure(text=self.i18n[self.language]["merge_title"])

        mid = ttk.Frame(self.page_merge)
        mid.grid(row=1, column=0, sticky="nsew")
        mid.columnconfigure(0, weight=1)
        mid.columnconfigure(1, weight=0)
        mid.rowconfigure(0, weight=1)

        # List of PDFs
        left = ttk.Frame(mid)
        left.grid(row=0, column=0, sticky="nsew")
        left.columnconfigure(0, weight=1)
        left.rowconfigure(0, weight=1)

        self.merge_list = tk.Listbox(left, selectmode="extended", activestyle="none")
        self.merge_list.grid(row=0, column=0, sticky="nsew")
        ysb = ttk.Scrollbar(left, orient="vertical", command=self.merge_list.yview)
        ysb.grid(row=0, column=1, sticky="ns")
        self.merge_list.configure(yscrollcommand=ysb.set)
        try:
            import tkinterdnd2  # type: ignore
            root = self.merge_list.winfo_toplevel()
            if hasattr(root, "drop_target_register"):
                self.merge_list.drop_target_register("DND_Files")
                self.merge_list.dnd_bind("<<Drop>>", lambda e: self._merge_add_paths(DropZone._split_dnd_files(getattr(e, "data", ""))))
        except Exception:
            pass
        self.merge_hint_canvas = tk.Canvas(left, bg="#ffffff", highlightthickness=0)
        def _merge_hint_redraw(_e=None):
            c = self.merge_hint_canvas
            c.delete("all")
            w = max(10, c.winfo_width())
            h = max(10, c.winfo_height())
            pad = 18
            c.create_rectangle(pad, pad, w - pad, h - pad, dash=(8, 6), outline="#444444", width=2)
            c.create_text(w // 2, h // 2, text=self.i18n[self.language]["merge_hint"], fill="#333333", font=("Segoe UI", 16, "bold"))
        self.merge_hint_canvas.bind("<Configure>", _merge_hint_redraw)
        self.merge_hint_canvas.place(relx=0, rely=0, relwidth=1, relheight=1)
        try:
            import tkinterdnd2  # type: ignore
            root = self.merge_hint_canvas.winfo_toplevel()
            if hasattr(root, "drop_target_register"):
                self.merge_hint_canvas.drop_target_register("DND_Files")
                self.merge_hint_canvas.dnd_bind("<<Drop>>", lambda e: self._merge_add_paths(DropZone._split_dnd_files(getattr(e, "data", ""))))
        except Exception:
            self.merge_hint_canvas.bind("<Button-1>", lambda _e: self._merge_add_files_dialog())

        # Controls
        ctrl = ttk.Frame(mid)
        ctrl.grid(row=0, column=1, sticky="ns", padx=(10, 0))

        ttk.Button(ctrl, text=self.i18n[self.language]["add_files"], command=self._merge_add_files_dialog).pack(fill="x", pady=(0, 8))
        ttk.Button(ctrl, text=self.i18n[self.language]["move_up"], command=lambda: self._merge_move(-1)).pack(fill="x", pady=(0, 6))
        ttk.Button(ctrl, text=self.i18n[self.language]["move_down"], command=lambda: self._merge_move(1)).pack(fill="x", pady=(0, 6))
        ttk.Button(ctrl, text=self.i18n[self.language]["remove_selected"], command=self._merge_remove_selected).pack(fill="x", pady=(0, 6))
        ttk.Button(ctrl, text=self.i18n[self.language]["clear_list"], command=self._merge_clear).pack(fill="x", pady=(0, 6))

        # Output controls
        bottom = ttk.Labelframe(self.page_merge, text=self.i18n[self.language]["merge_output"])
        bottom.grid(row=2, column=0, sticky="ew", pady=(10, 0))
        bottom.columnconfigure(1, weight=1)

        ttk.Label(bottom, text=self.i18n[self.language]["label_folder"]).grid(row=0, column=0, sticky="w", padx=8, pady=6)
        self.merge_out_dir = ttk.Entry(bottom)
        self.merge_out_dir.insert(0, str(_get_desktop_path()))
        self.merge_out_dir.grid(row=0, column=1, sticky="ew", padx=8, pady=6)
        ttk.Button(bottom, text=self.i18n[self.language]["browse"], command=lambda: self._choose_dir(self.merge_out_dir)).grid(
            row=0, column=2, sticky="e", padx=8, pady=6
        )

        ttk.Label(bottom, text=self.i18n[self.language]["label_filename"]).grid(row=1, column=0, sticky="w", padx=8, pady=6)
        self.merge_out_name = ttk.Entry(bottom)
        self.merge_out_name.insert(0, "merged.pdf")
        self.merge_out_name.grid(row=1, column=1, sticky="ew", padx=8, pady=6)

        ttk.Button(bottom, text=self.i18n[self.language]["start_merge"], command=self._merge_run).grid(row=1, column=2, sticky="e", padx=8, pady=6)

        self.merge_paths: list[Path] = []

    def _merge_add_paths(self, paths: list[str]) -> None:
        added = 0
        for s in paths:
            p = Path(_normalize_path(s)).expanduser()
            if p.is_file() and p.suffix.lower() == ".pdf":
                self.merge_paths.append(p.resolve())
                added += 1
        if added:
            self._merge_refresh_list()
            self._log(self._txt("merge_added_count", count=added))
        else:
            self._log(self._txt("merge_no_valid"))

    def _merge_add_files_dialog(self) -> None:
        files = filedialog.askopenfilenames(
            title=self._txt("dlg_select_pdf"),
            filetypes=[(self._txt("filetype_pdf"), "*.pdf"), (self._txt("filetype_all"), "*.*")],
        )
        if files:
            self._merge_add_paths(list(files))

    def _merge_refresh_list(self) -> None:
        self.merge_list.delete(0, "end")
        for i, p in enumerate(self.merge_paths, start=1):
            self.merge_list.insert("end", f"{i:02d}. {p.name}   ({p.parent})")
        try:
            if not self.merge_paths:
                self.merge_hint_canvas.place(relx=0, rely=0, relwidth=1, relheight=1)
            else:
                self.merge_hint_canvas.place_forget()
        except Exception:
            pass

    def _merge_move(self, direction: int) -> None:
        sel = list(self.merge_list.curselection())
        if not sel:
            return

        # Move block while preserving relative order.
        if direction < 0:
            start = sel[0]
            if start == 0:
                return
            for idx in sel:
                self.merge_paths[idx - 1], self.merge_paths[idx] = self.merge_paths[idx], self.merge_paths[idx - 1]
            self._merge_refresh_list()
            for idx in [i - 1 for i in sel]:
                self.merge_list.selection_set(idx)
        else:
            end = sel[-1]
            if end == len(self.merge_paths) - 1:
                return
            for idx in reversed(sel):
                self.merge_paths[idx + 1], self.merge_paths[idx] = self.merge_paths[idx], self.merge_paths[idx + 1]
            self._merge_refresh_list()
            for idx in [i + 1 for i in sel]:
                self.merge_list.selection_set(idx)

    def _merge_remove_selected(self) -> None:
        sel = sorted(self.merge_list.curselection(), reverse=True)
        if not sel:
            return
        for idx in sel:
            del self.merge_paths[idx]
        self._merge_refresh_list()
        self._log(f"已移除 {len(sel)} 项。")

    def _merge_clear(self) -> None:
        self.merge_paths.clear()
        self._merge_refresh_list()
        self._log("已清空合并列表。")

    def _merge_run(self) -> None:
        try:
            if not self.merge_paths:
                messagebox.showwarning(self._txt("merge_title"), self._txt("merge_warn_add_one"))
                return
            
            out_dir_s = _normalize_path(self.merge_out_dir.get())
            if not out_dir_s:
                messagebox.showwarning(self._txt("merge_title"), self._txt("output_dir_empty"))
                return
            
            out_dir = Path(out_dir_s).expanduser()
            if not out_dir.is_dir():
                messagebox.showwarning(self._txt("merge_title"), self._txt("output_dir_missing", dir=out_dir_s))
                return

            out_name = _normalize_path(self.merge_out_name.get()) or "merged.pdf"
            if not out_name.strip():
                messagebox.showwarning(self._txt("merge_title"), self._txt("output_name_empty"))
                return

            out_path = (out_dir / out_name).with_suffix(".pdf")

            if not _check_overwrite(self.root, out_path):
                return

            self._log(self._txt("merge_start"))
            merge_pdfs(self.root, self.merge_paths, out_path, self._log)
            messagebox.showinfo(self._txt("merge_title"), self._txt("saved_to", path=out_path))
        except Exception as e:
            self._handle_error(self._txt("merge_fail_title"), e)

    # ---------- Delete page ----------

    def _build_delete_page(self) -> None:
        self.page_delete = ttk.Frame(self.content)
        self.page_delete.columnconfigure(0, weight=1)
        self.page_delete.rowconfigure(0, weight=0)
        self.page_delete.rowconfigure(1, weight=1)
        self.page_delete.rowconfigure(2, weight=0)

        # 0. Title
        top = ttk.Frame(self.page_delete)
        top.grid(row=0, column=0, sticky="ew")
        top.columnconfigure(0, weight=1)
        ttk.Label(top, text=self.i18n[self.language]["delete_title"], font=("Segoe UI", 16, "bold")).grid(row=0, column=0, sticky="w")

        # 2. Page Selection Area
        sel_frame = ttk.Labelframe(self.page_delete, text=self.i18n[self.language]["delete_select_frame"])
        sel_frame.grid(row=1, column=0, sticky="nsew", pady=5)
        sel_frame.columnconfigure(0, weight=1)
        sel_frame.rowconfigure(1, weight=1)

        # Controls
        ctrls = ttk.Frame(sel_frame)
        ctrls.grid(row=0, column=0, sticky="ew", padx=5, pady=5)
        ttk.Button(ctrls, text=self.i18n[self.language]["select_all"], command=self._delete_sel_all).pack(side="left", padx=5)
        ttk.Button(ctrls, text=self.i18n[self.language]["unselect_all"], command=self._delete_sel_none).pack(side="left", padx=5)
        ttk.Button(ctrls, text=self.i18n[self.language]["invert_select"], command=self._delete_sel_invert).pack(side="left", padx=5)

        # Scrollable Canvas
        self.delete_canvas = tk.Canvas(sel_frame, bg="#ffffff")
        self.delete_canvas.grid(row=1, column=0, sticky="nsew")
        
        ysb = ttk.Scrollbar(sel_frame, orient="vertical", command=self.delete_canvas.yview)
        ysb.grid(row=1, column=1, sticky="ns")
        self.delete_canvas.configure(yscrollcommand=ysb.set)

        self.delete_grid_frame = ttk.Frame(self.delete_canvas)
        self.delete_canvas_window = self.delete_canvas.create_window((0, 0), window=self.delete_grid_frame, anchor="nw")
        
        self.delete_grid_frame.bind("<Configure>", self._on_frame_configure)
        self.delete_canvas.bind("<Configure>", self._on_canvas_configure)
        try:
            import tkinterdnd2  # type: ignore
            root = self.delete_canvas.winfo_toplevel()
            if hasattr(root, "drop_target_register"):
                self.delete_canvas.drop_target_register("DND_Files")
                self.delete_canvas.dnd_bind("<<Drop>>", lambda e: self._delete_drop_paths(DropZone._split_dnd_files(getattr(e, "data", ""))))
        except Exception:
            pass

        self.delete_page_buttons: list[tk.Button] = []

        # 3. Settings
        bottom = ttk.Frame(self.page_delete)
        bottom.grid(row=2, column=0, sticky="ew", pady=10)
        bottom.columnconfigure(1, weight=1)

        ttk.Label(bottom, text=self.i18n[self.language]["delete_input_pdf"]).grid(row=0, column=0, sticky="w", padx=8, pady=4)
        self.delete_in_path = ttk.Entry(bottom)
        self.delete_in_path.grid(row=0, column=1, sticky="ew", padx=8, pady=4)
        ttk.Button(bottom, text=self.i18n[self.language]["browse"], command=self._delete_choose_pdf).grid(row=0, column=2, sticky="e", padx=8, pady=4)

        ttk.Label(bottom, text=self.i18n[self.language]["delete_output_dir"]).grid(row=1, column=0, sticky="w", padx=8, pady=4)
        self.delete_out_dir = ttk.Entry(bottom)
        self.delete_out_dir.insert(0, str(_get_desktop_path()))
        self.delete_out_dir.grid(row=1, column=1, sticky="ew", padx=8, pady=4)
        ttk.Button(bottom, text=self.i18n[self.language]["browse"], command=lambda: self._choose_dir(self.delete_out_dir)).grid(
            row=1, column=2, sticky="e", padx=8, pady=4
        )

        ttk.Label(bottom, text=self.i18n[self.language]["label_filename"]).grid(row=2, column=0, sticky="w", padx=8, pady=4)
        self.delete_out_name = ttk.Entry(bottom)
        self.delete_out_name.insert(0, "cleaned.pdf")
        self.delete_out_name.grid(row=2, column=1, sticky="ew", padx=8, pady=4)
        ttk.Button(bottom, text=self.i18n[self.language]["delete_run"], command=self._delete_run).grid(row=2, column=2, sticky="e", padx=8, pady=4)
        
        self._delete_render_grid()

    def _on_frame_configure(self, event: tk.Event) -> None:
        try:
            self.delete_canvas.configure(scrollregion=self.delete_canvas.bbox(self.delete_canvas_window))
        except Exception:
            pass

    def _on_canvas_configure(self, event: tk.Event) -> None:
        try:
            self.delete_canvas.itemconfig(self.delete_canvas_window, width=event.width)
        except Exception:
            pass
        if self.delete_all_pages_count == 0:
            self._delete_hint_redraw()
        else:
            try:
                self.delete_canvas.delete("hint")
            except Exception:
                pass

    def _delete_hint_redraw(self, _e: Optional[tk.Event] = None) -> None:
        try:
            c = self.delete_canvas
            c.delete("hint")
            w = max(10, c.winfo_width())
            h = max(10, c.winfo_height())
            pad = 18
            c.create_rectangle(pad, pad, w - pad, h - pad, dash=(8, 6), outline="#444444", width=2, tags=("hint",))
            c.create_text(w // 2, h // 2, text=self.i18n[self.language]["delete_hint"], fill="#333333", font=("Segoe UI", 16, "bold"), tags=("hint",))
        except Exception:
            pass

    def _delete_drop_paths(self, paths: list[str]) -> None:
        for s in paths:
            p = Path(_normalize_path(s)).expanduser()
            if p.is_file() and p.suffix.lower() == ".pdf":
                self._delete_load_pdf(p.resolve())
                return
        self._log(self._txt("merge_no_valid"))

    def _delete_choose_pdf(self) -> None:
        f = filedialog.askopenfilename(
            title="选择 PDF 文件",
            filetypes=[("PDF 文件", "*.pdf"), ("所有文件", "*.*")],
        )
        if f:
            p = Path(_normalize_path(f)).expanduser().resolve()
            self._delete_load_pdf(p)

    def _delete_load_pdf(self, path: Path) -> None:
        self.delete_in_path.delete(0, "end")
        self.delete_in_path.insert(0, str(path))
        self._log(f"正在读取 PDF 结构：{path.name}")
        
        try:
            r = _read_pdf_with_password(self.root, path)
            self.delete_all_pages_count = len(r.pages)
            self.delete_selected_indices.clear()
            self._delete_render_grid()
            self._log(f"已加载 {path.name}，共 {self.delete_all_pages_count} 页。")
        except Exception as e:
            self._handle_error("无法加载 PDF", e)
            self.delete_all_pages_count = 0
            self._delete_render_grid()

    def _delete_render_grid(self) -> None:
        for widget in self.delete_grid_frame.winfo_children():
            widget.destroy()
        self.delete_page_buttons.clear()
            
        if self.delete_all_pages_count == 0:
            self._delete_hint_redraw()
            return
        try:
            self.delete_canvas.delete("hint")
        except Exception:
            pass

        columns = 10
        # Check current width to maybe adjust columns? Defaulting to 10 is fine for 900px width.
        
        for i in range(self.delete_all_pages_count):
            page_num = i + 1
            is_selected = i in self.delete_selected_indices
            
            # Styles
            bg = "#aaaaaa" if is_selected else "#f0f0f0"
            relief = "sunken" if is_selected else "raised"
            
            btn = tk.Button(
                self.delete_grid_frame,
                text=str(page_num),
                bg=bg,
                width=4,
                relief=relief,
                command=lambda idx=i: self._delete_toggle_page(idx)
            )
            r = i // columns
            c = i % columns
            btn.grid(row=r, column=c, padx=3, pady=3)
            self.delete_page_buttons.append(btn)

    def _delete_toggle_page(self, idx: int) -> None:
        if idx in self.delete_selected_indices:
            self.delete_selected_indices.remove(idx)
            if idx < len(self.delete_page_buttons):
                self.delete_page_buttons[idx].configure(bg="#f0f0f0", relief="raised")
        else:
            self.delete_selected_indices.add(idx)
            if idx < len(self.delete_page_buttons):
                self.delete_page_buttons[idx].configure(bg="#aaaaaa", relief="sunken")

    def _delete_sel_all(self) -> None:
        for i in range(self.delete_all_pages_count):
            self.delete_selected_indices.add(i)
            if i < len(self.delete_page_buttons):
                self.delete_page_buttons[i].configure(bg="#aaaaaa", relief="sunken")

    def _delete_sel_none(self) -> None:
        self.delete_selected_indices.clear()
        for btn in self.delete_page_buttons:
            btn.configure(bg="#f0f0f0", relief="raised")

    def _delete_sel_invert(self) -> None:
        if self.delete_all_pages_count <= 0:
            return
        if len(self.delete_selected_indices) == 1:
            keep = next(iter(self.delete_selected_indices))
            self.delete_selected_indices = {i for i in range(self.delete_all_pages_count) if i != keep}
        else:
            self.delete_selected_indices = {i for i in range(self.delete_all_pages_count) if i not in self.delete_selected_indices}
        for i in range(self.delete_all_pages_count):
            if i < len(self.delete_page_buttons):
                if i in self.delete_selected_indices:
                    self.delete_page_buttons[i].configure(bg="#aaaaaa", relief="sunken")
                else:
                    self.delete_page_buttons[i].configure(bg="#f0f0f0", relief="raised")

    def _delete_run(self) -> None:
        try:
            in_s = _normalize_path(self.delete_in_path.get())
            if not in_s:
                messagebox.showwarning(self._txt("delete_title"), self._txt("delete_choose_input"))
                return
            in_path = Path(in_s).expanduser().resolve()
            if not in_path.is_file():
                messagebox.showwarning(self._txt("delete_title"), self._txt("delete_input_missing"))
                return

            out_dir_s = _normalize_path(self.delete_out_dir.get())
            if not out_dir_s:
                messagebox.showwarning(self._txt("delete_title"), self._txt("output_dir_empty"))
                return
            out_dir = Path(out_dir_s).expanduser().resolve()
            if not out_dir.is_dir():
                messagebox.showwarning(self._txt("delete_title"), self._txt("output_dir_missing", dir=out_dir_s))
                return

            if not self.delete_selected_indices:
                if not messagebox.askyesno(self._txt("delete_title"), self._txt("delete_confirm_none")):
                    return
                delete_set: set[int] = set()
            else:
                delete_set = {i + 1 for i in self.delete_selected_indices}

            out_name = _normalize_path(self.delete_out_name.get()) or f"{in_path.stem}_cleaned.pdf"
            out_path = (out_dir / out_name).with_suffix(".pdf")

            if not _check_overwrite(self.root, out_path):
                return

            self._log(self._txt("delete_start"))
            delete_pages(self.root, in_path, delete_set, out_path, self._log)
            messagebox.showinfo(self._txt("delete_title"), self._txt("saved_to", path=out_path))
        except Exception as e:
            self._handle_error(self._txt("delete_fail_title"), e)

    # ---------- Shared ----------

    def _choose_dir(self, entry: ttk.Entry) -> None:
        d = filedialog.askdirectory(title=self._txt("dlg_choose_output_dir"))
        if d:
            entry.delete(0, "end")
            entry.insert(0, str(Path(d).expanduser().resolve()))

    def _handle_error(self, title: str, e: Exception) -> None:
        self._log(f"{title}: {e}")
        self._log(traceback.format_exc().rstrip())
        messagebox.showerror(title, f"{e}\n\n{self._txt('error_detail_below')}")

    # ---------- Word to PDF page ----------

    def _build_word2pdf_page(self) -> None:
        self.page_word2pdf = ttk.Frame(self.content)
        self.page_word2pdf.columnconfigure(0, weight=1)
        self.page_word2pdf.rowconfigure(0, weight=0)
        self.page_word2pdf.rowconfigure(1, weight=1)
        self.page_word2pdf.rowconfigure(2, weight=0)

        # Title
        top = ttk.Frame(self.page_word2pdf)
        top.grid(row=0, column=0, sticky="ew")
        top.columnconfigure(0, weight=1)
        ttk.Label(top, text=self.i18n[self.language]["word_title"], font=("Segoe UI", 16, "bold")).grid(row=0, column=0, sticky="w")

        # List area
        mid = ttk.Frame(self.page_word2pdf)
        mid.grid(row=1, column=0, sticky="nsew")
        mid.columnconfigure(0, weight=1)
        mid.columnconfigure(1, weight=0)
        mid.rowconfigure(0, weight=1)

        left = ttk.Frame(mid)
        left.grid(row=0, column=0, sticky="nsew")
        left.columnconfigure(0, weight=1)
        left.rowconfigure(0, weight=1)

        self.word2pdf_list = tk.Listbox(left, selectmode="extended", activestyle="none")
        self.word2pdf_list.grid(row=0, column=0, sticky="nsew")
        ysb = ttk.Scrollbar(left, orient="vertical", command=self.word2pdf_list.yview)
        ysb.grid(row=0, column=1, sticky="ns")
        self.word2pdf_list.configure(yscrollcommand=ysb.set)
        try:
            import tkinterdnd2  # type: ignore
            root = self.word2pdf_list.winfo_toplevel()
            if hasattr(root, "drop_target_register"):
                self.word2pdf_list.drop_target_register("DND_Files")
                self.word2pdf_list.dnd_bind("<<Drop>>", lambda e: self._word2pdf_add_paths(DropZone._split_dnd_files(getattr(e, "data", ""))))
        except Exception:
            pass
        self.word2pdf_hint_canvas = tk.Canvas(left, bg="#ffffff", highlightthickness=0)
        def _word_hint_redraw(_e=None):
            c = self.word2pdf_hint_canvas
            c.delete("all")
            w = max(10, c.winfo_width())
            h = max(10, c.winfo_height())
            pad = 18
            c.create_rectangle(pad, pad, w - pad, h - pad, dash=(8, 6), outline="#444444", width=2)
            c.create_text(w // 2, h // 2, text=self.i18n[self.language]["word_hint"], fill="#333333", font=("Segoe UI", 16, "bold"))
        self.word2pdf_hint_canvas.bind("<Configure>", _word_hint_redraw)
        self.word2pdf_hint_canvas.place(relx=0, rely=0, relwidth=1, relheight=1)
        try:
            import tkinterdnd2  # type: ignore
            root = self.word2pdf_hint_canvas.winfo_toplevel()
            if hasattr(root, "drop_target_register"):
                self.word2pdf_hint_canvas.drop_target_register("DND_Files")
                self.word2pdf_hint_canvas.dnd_bind("<<Drop>>", lambda e: self._word2pdf_add_paths(DropZone._split_dnd_files(getattr(e, "data", ""))))
        except Exception:
            self.word2pdf_hint_canvas.bind("<Button-1>", lambda _e: self._word2pdf_add_files_dialog())

        # Controls
        ctrl = ttk.Frame(mid)
        ctrl.grid(row=0, column=1, sticky="ns", padx=(10, 0))

        ttk.Button(ctrl, text=self.i18n[self.language]["add_files"], command=self._word2pdf_add_files_dialog).pack(fill="x", pady=(0, 8))
        ttk.Button(ctrl, text=self.i18n[self.language]["remove_selected"], command=self._word2pdf_remove_selected).pack(fill="x", pady=(0, 6))
        ttk.Button(ctrl, text=self.i18n[self.language]["clear_list"], command=self._word2pdf_clear).pack(fill="x", pady=(0, 6))

        # Output controls
        bottom = ttk.Labelframe(self.page_word2pdf, text=self.i18n[self.language]["word_output"])
        bottom.grid(row=2, column=0, sticky="ew", pady=(10, 0))
        bottom.columnconfigure(1, weight=1)

        ttk.Label(bottom, text=self.i18n[self.language]["delete_output_dir"]).grid(row=0, column=0, sticky="w", padx=8, pady=6)
        self.word2pdf_out_dir = ttk.Entry(bottom)
        self.word2pdf_out_dir.insert(0, str(_get_desktop_path()))
        self.word2pdf_out_dir.grid(row=0, column=1, sticky="ew", padx=8, pady=6)
        ttk.Button(bottom, text=self.i18n[self.language]["browse"], command=lambda: self._choose_dir(self.word2pdf_out_dir)).grid(
            row=0, column=2, sticky="e", padx=8, pady=6
        )

        ttk.Button(bottom, text=self.i18n[self.language]["convert_to_pdf"], command=self._word2pdf_run).grid(row=1, column=2, sticky="e", padx=8, pady=6)

        self.word2pdf_paths: list[Path] = []

    def _word2pdf_add_paths(self, paths: list[str]) -> None:
        added = 0
        for s in paths:
            p = Path(_normalize_path(s)).expanduser()
            if p.is_file() and p.suffix.lower() in [".docx", ".doc"]:
                self.word2pdf_paths.append(p.resolve())
                added += 1
        if added:
            self._word2pdf_refresh_list()
            self._log(self._txt("merge_added_count", count=added))
        else:
            self._log(self._txt("merge_no_valid"))

    def _word2pdf_add_files_dialog(self) -> None:
        files = filedialog.askopenfilenames(
            title=self._txt("dlg_select_word"),
            filetypes=[(self._txt("word_title"), "*.docx;*.doc"), (self._txt("filetype_all"), "*.*")],
        )
        if files:
            self._word2pdf_add_paths(list(files))

    def _word2pdf_refresh_list(self) -> None:
        self.word2pdf_list.delete(0, "end")
        for i, p in enumerate(self.word2pdf_paths, start=1):
            self.word2pdf_list.insert("end", f"{i:02d}. {p.name}   ({p.parent})")
        try:
            if not self.word2pdf_paths:
                self.word2pdf_hint_canvas.place(relx=0, rely=0, relwidth=1, relheight=1)
            else:
                self.word2pdf_hint_canvas.place_forget()
        except Exception:
            pass

    def _word2pdf_remove_selected(self) -> None:
        sel = sorted(self.word2pdf_list.curselection(), reverse=True)
        if not sel:
            return
        for idx in sel:
            del self.word2pdf_paths[idx]
        self._word2pdf_refresh_list()
        self._log(f"已移除 {len(sel)} 项。")

    def _word2pdf_clear(self) -> None:
        self.word2pdf_paths.clear()
        self._word2pdf_refresh_list()
        self._log("已清空列表。")

    def _word2pdf_run(self) -> None:
        if docx_convert is None:
            messagebox.showerror(self._txt("error_title"), self._txt("word_docx2pdf_missing"))
            return

        if not self.word2pdf_paths:
            messagebox.showwarning(self._txt("word_title"), self._txt("word_add_one"))
            return

        out_dir_s = _normalize_path(self.word2pdf_out_dir.get())
        if not out_dir_s:
            messagebox.showwarning(self._txt("word_title"), self._txt("output_dir_empty"))
            return
        out_dir = Path(out_dir_s).expanduser().resolve()
        if not out_dir.is_dir():
             messagebox.showwarning(self._txt("word_title"), self._txt("output_dir_missing", dir=out_dir_s))
             return

        self._log(self._txt("word_convert_start"))
        
        success_count = 0
        total = len(self.word2pdf_paths)
        
        for i, p in enumerate(self.word2pdf_paths, start=1):
            try:
                out_name = p.stem + ".pdf"
                out_path = out_dir / out_name
                
                self._log(self._txt("word_converting_item", i=i, total=total, name=p.name))
                
                if not _check_overwrite(self.root, out_path):
                    self._log(self._txt("word_skipped_overwrite", name=out_path.name))
                    continue
                
                # docx2pdf convert(input, output)
                # It opens Word in background.
                docx_convert(str(p), str(out_path))
                success_count += 1
            except Exception as e:
                self._log(self._txt("word_convert_error", name=p.name, err=e))
        
        messagebox.showinfo(self._txt("word_title"), self._txt("word_done_info", success=success_count, total=total))
        self._log(self._txt("word_done_log", success=success_count, total=total))



    # ---------- Homework page ----------

    def _build_homework_page(self) -> None:
        self.page_homework = ttk.Frame(self.content)
        self.page_homework.columnconfigure(0, weight=1)
        self.page_homework.rowconfigure(0, weight=0) # Header
        self.page_homework.rowconfigure(1, weight=0) # Folder
        self.page_homework.rowconfigure(2, weight=0) # Drop
        self.page_homework.rowconfigure(3, weight=1) # Names input
        self.page_homework.rowconfigure(4, weight=0) # Export + Button

        top = ttk.Frame(self.page_homework)
        top.grid(row=0, column=0, sticky="ew")
        ttk.Label(top, text=self._txt("hw_title"), font=("Segoe UI", 16, "bold")).pack(anchor="w")

        # Folder selection
        fr_folder = ttk.Frame(self.page_homework)
        fr_folder.grid(row=1, column=0, sticky="ew", pady=10)
        ttk.Label(fr_folder, text=self._txt("hw_folder")).pack(side="left")
        self.hw_folder = ttk.Entry(fr_folder)
        self.hw_folder.pack(side="left", fill="x", expand=True, padx=5)
        ttk.Button(fr_folder, text=self._txt("hw_browse"), command=self._hw_browse_folder).pack(side="left")

        # Drop zone
        self.hw_drop = DropZone(
            self.page_homework,
            text=self._txt("hw_drop_text"),
            on_drop_paths=self._hw_on_drop,
            on_click=self._hw_browse_folder,
            height=80,
        )
        self.hw_drop.grid(row=2, column=0, sticky="ew", pady=(0, 10))

        # Names input
        fr_names = ttk.LabelFrame(self.page_homework, text=self._txt("hw_names_label"))
        fr_names.grid(row=3, column=0, sticky="nsew", pady=5)
        self.hw_names_text = tk.Text(fr_names, height=10)
        self.hw_names_text.pack(fill="both", expand=True, padx=5, pady=5)

        # Export + Start
        fr_bottom = ttk.Frame(self.page_homework)
        fr_bottom.grid(row=4, column=0, sticky="ew", pady=8)
        fr_bottom.columnconfigure(1, weight=1)
        ttk.Label(fr_bottom, text=self._txt("hw_export_path")).grid(row=0, column=0, sticky="w", padx=6)
        self.hw_out_path = ttk.Entry(fr_bottom)
        default_out = (_get_desktop_path() / ("检查结果.txt" if self.language == "zh" else "check_result.txt")).resolve()
        self.hw_out_path.insert(0, str(default_out))
        self.hw_out_path.grid(row=0, column=1, sticky="ew", padx=6)
        ttk.Button(fr_bottom, text=self._txt("browse"), command=lambda: self._choose_dir(self.hw_out_path)).grid(row=0, column=2, sticky="e", padx=6)
        ttk.Button(fr_bottom, text=self._txt("hw_export_btn"), command=self._homework_export).grid(row=0, column=3, sticky="e", padx=6)
        ttk.Button(fr_bottom, text=self._txt("hw_start_check"), command=self._homework_run).grid(row=0, column=4, sticky="e", padx=6)

    def _hw_browse_folder(self) -> None:
        d = filedialog.askdirectory(title=self._txt("dlg_choose_output_dir"))
        if d:
            self.hw_folder.delete(0, "end")
            self.hw_folder.insert(0, str(Path(d).resolve()))

    def _hw_on_drop(self, paths: list[str]) -> None:
        # Take the first folder found
        for p_str in paths:
            p = Path(_normalize_path(p_str))
            if p.is_dir():
                self.hw_folder.delete(0, "end")
                self.hw_folder.insert(0, str(p.resolve()))
                return

    def _homework_run(self) -> None:
        folder_str = self.hw_folder.get().strip()
        if not folder_str:
            messagebox.showerror(self._txt("error_title"), self._txt("hw_select_folder"))
            return
        
        folder = Path(folder_str)
        if not folder.exists() or not folder.is_dir():
            messagebox.showerror(self._txt("error_title"), self._txt("hw_invalid_folder"))
            return

        names_raw = self.hw_names_text.get("1.0", "end").strip()
        if not names_raw:
            messagebox.showerror(self._txt("error_title"), self._txt("hw_enter_names"))
            return
        
        # Parse names: split by '.' or ',' or '、'
        # To be safe, replace common separators with '.' then split
        for sep in [',', '，', '、', '\n', '\t']:
            names_raw = names_raw.replace(sep, '.')
            
        names = [n.strip() for n in names_raw.split('.') if n.strip()]
        if not names:
             messagebox.showerror(self._txt("error_title"), self._txt("hw_no_valid_names"))
             return

        self._log(self._txt("mode_log_homework"))
        
        # Get all files (flat)
        try:
            all_files = [f.name for f in folder.iterdir() if f.is_file()]
        except Exception as e:
            messagebox.showerror(self._txt("error_title"), self._txt("hw_read_folder_fail", err=e))
            return

        not_submitted = []
        duplicates = [] # list of (name, matched_files)
        present = []    # names that matched at least one

        for name in names:
            matched = []
            for fname in all_files:
                if name in fname:
                     matched.append(fname)
            
            if not matched:
                not_submitted.append(name)
            elif len(matched) > 1:
                duplicates.append((name, matched))
            else:
                present.append(name)

        # Output results
        self._log("-" * 40)
        self._log(self._txt("hw_check_result_info", n=len(not_submitted)))
        
        if not_submitted:
            self._log("不齐全：")
            for n in not_submitted:
                self._log(f"  - {n}")
        if present:
            self._log("已匹配：")
            for n in present:
                self._log(f"  - {n}")

        if duplicates:
            self._log("重复匹配：")
            for name, files in duplicates:
                self._log(f"  {name}")
                for f in files:
                    self._log(f"    * {f}")
        
        self._log("-" * 40)
        messagebox.showinfo(self._txt("hw_check_result_title"), self._txt("hw_check_result_info", n=len(not_submitted)))

    def _homework_export(self) -> None:
        try:
            out_s = _normalize_path(self.hw_out_path.get())
            if not out_s:
                messagebox.showerror(self._txt("error_title"), self._txt("output_name_empty"))
                return
            out_path = Path(out_s).expanduser().resolve()
            if not _check_overwrite(self.root, out_path):
                return
            folder = Path(_normalize_path(self.hw_folder.get())).expanduser().resolve()
            names_raw = self.hw_names_text.get("1.0", "end").strip()
            for sep in [',', '，', '、', '\n', '\t']:
                names_raw = names_raw.replace(sep, '.')
            names = [n.strip() for n in names_raw.split('.') if n.strip()]
            all_files = []
            try:
                all_files = [f.name for f in folder.iterdir() if f.is_file()]
            except Exception:
                pass
            not_submitted = []
            duplicates = []
            present = []
            for name in names:
                matched = [fname for fname in all_files if name in fname]
                if not matched:
                    not_submitted.append(name)
                elif len(matched) > 1:
                    duplicates.append((name, matched))
                else:
                    present.append(name)
            zh = self.language == "zh"
            lines = []
            lines.append(("文件齐全检测结果" if zh else "File Completeness Check Result"))
            lines.append(f"{('目标文件夹' if zh else 'Folder')}: {folder}")
            lines.append("")
            lines.append(("已匹配" if zh else "Present") + f" ({len(present)}):")
            for n in present:
                lines.append(f"- {n}")
            lines.append("")
            lines.append(("不齐全" if zh else "Missing") + f" ({len(not_submitted)}):")
            for n in not_submitted:
                lines.append(f"- {n}")
            lines.append("")
            lines.append(("重复匹配" if zh else "Duplicates") + f" ({len(duplicates)}):")
            for name, files in duplicates:
                lines.append(f"- {name}")
                for f in files:
                    lines.append(f"  * {f}")
            with open(out_path, "w", encoding="utf-8") as f:
                f.write("\n".join(lines))
            messagebox.showinfo(self._txt("hw_check_result_title"), self._txt("hw_export_done", path=out_path))
        except Exception as e:
            messagebox.showerror(self._txt("hw_check_result_title"), self._txt("hw_export_fail", err=e))


# ------------------------- Entry point -------------------------

def _make_root() -> tk.Tk:
    """
    If tkinterdnd2 is installed, use TkinterDnD.Tk() to fully support drag & drop.
    Otherwise fall back to regular tk.Tk().
    """
    try:
        import tkinterdnd2  # type: ignore
        return tkinterdnd2.Tk()  # type: ignore
    except Exception:
        return tk.Tk()


def main() -> None:
    root = _make_root()
    app = PdfToolsApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
