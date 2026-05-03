# -*- coding: utf-8 -*-
# pip install -i https://pypi.tuna.tsinghua.edu.cn/simple charset_normalizer ttkbootstrap opencv-python pillow pyinstaller
# pyinstaller --onefile --windowed --noconsole --clean --noupx --name QuanLog main.py

from concurrent.futures import ThreadPoolExecutor
from datetime import datetime, timedelta, date
from ttkbootstrap.dialogs import Messagebox
from ttkbootstrap.constants import *
from PIL import Image, ImageTk
from tkinter import filedialog
import tkinter.font as tkfont
import ttkbootstrap as ttkbs
from pathlib import Path
import threading
import logging
import tkinter
import weakref
import ctypes
import shutil
import struct
import queue
import json
import stat
import time
import cv2
import sys
import os
import re

try:
    from charset_normalizer import from_bytes as charset_from_bytes

    HAS_CHARSET_NORMALIZER = True
except Exception:
    HAS_CHARSET_NORMALIZER = False

try:
    import chardet

    HAS_CHARDET = True
except Exception:
    HAS_CHARDET = False

TARGET_DPI = 120
MAX_PREVIEW_SIZE_MB = 10
MAX_PREVIEW_SIZE_BYTES = MAX_PREVIEW_SIZE_MB * 1024 * 1024
ENCODINGS = ("utf-8", "gbk", "gb2312", "utf-8-sig")

FILE_TYPES = {
    "direct_open": (".pdf", ".doc", ".docx", ".xls", ".xlsx", ".ppt", ".pptx", ".wps", ".et", ".dps"),
    "video": (".mp4", ".avi", ".mov", ".mkv", ".flv", ".wmv", ".webm"),
    "text": (".txt", ".py", ".json", ".md", ".ini", ".conf", ".log", ".csv", ".java", ".go",
             ".html", ".htm", ".css", ".js", ".ts", ".php", ".c", ".cpp", ".h", ".hpp", ".sh",
             ".bat", ".xml", ".yaml", ".yml"),
    "image": (".png", ".jpg", ".jpeg", ".bmp", ".gif", ".tiff", ".ico", ".webp"),
}

LOG_TYPE_MAP = {
    "text": ("TEXT_SAVE", "Text saved: {content}"),
    "file": ("FILE_UPLOAD", "File saved: {filename} ({size}KB)"),
    "delete": ("FILE_DELETE", "File deleted: {filename}"),
    "copy": ("FILE_COPY", "Copied: {filename}"),
}

DEBUG_MODE = os.environ.get("QUANLOG_DEBUG", "0") in ("1", "true", "True", "yes")


def enable_windows_dpi_awareness():
    if sys.platform != "win32":
        return
    try:
        ctypes.windll.user32.SetProcessDpiAwarenessContext(ctypes.c_void_p(-4))
    except Exception:
        try:
            ctypes.windll.shcore.SetProcessDpiAwareness(2)
        except Exception:
            try:
                ctypes.windll.user32.SetProcessDPIAware()
            except Exception:
                pass


def get_system_dpi():
    if sys.platform != "win32":
        return 96
    try:
        user32 = ctypes.windll.user32
        gdi32 = ctypes.windll.gdi32
        hdc = user32.GetDC(0)
        dpi = gdi32.GetDeviceCaps(hdc, 88)
        user32.ReleaseDC(0, hdc)
        return int(dpi or 96)
    except Exception:
        return 96


def apply_tk_scaling(root, target_dpi=TARGET_DPI):
    try:
        scale = target_dpi / 72.0
        root.tk.call("tk", "scaling", scale)
    except Exception:
        pass


SYSTEM_DPI = get_system_dpi()
SCALE_RATIO = TARGET_DPI / SYSTEM_DPI if SYSTEM_DPI else 1.0


class QuanLog:
    def __init__(self, root):
        self.root = root
        self.root.title("QuanLog")
        self._setup_window()
        self.current_dir = Path.cwd()
        self._init_paths()
        self.selected_files = []
        self.is_working = False
        self.ninety_days_ago = date.today() - timedelta(days=90)
        self.video_lock = threading.Lock()
        self.state_lock = threading.Lock()
        self.stop_video_flag = False
        self.current_playing_video = None
        self.is_playing_video = False
        self.preview_lock = threading.Lock()
        self.preview_queue = queue.Queue()
        self.preview_thread_running = True
        self.current_previewed_file = None
        self.current_previewed_mtime = None
        self.index_lock = threading.Lock()
        self.search_index = []
        self.search_delay = None
        self.original_cache = {}

        cpu_count = os.cpu_count() or 4
        max_workers = max(4, min(cpu_count // 2, 16))
        self.thread_pool = ThreadPoolExecutor(max_workers=max_workers)
        self.log_queue = queue.Queue()
        self.stop_event = threading.Event()

        self._setup_logger()
        self._init_ui()
        self._init_mixed_fonts()
        self._setup_mixed_fonts_for_widgets()

        self.log_consumer_thread = threading.Thread(target=self._start_log_consumer, daemon=True)
        self.log_consumer_thread.start()
        self.preview_consumer_thread = threading.Thread(target=self._start_preview_consumer, daemon=True)
        self.preview_consumer_thread.start()

        self._show_welcome_message()
        self.center_window()
        self._refresh_file_list()
        self.root.bind_all("<Control-c>", self._copy_selected_to_clipboard)
        self.root.bind_all("<Control-C>", self._copy_selected_to_clipboard)
        self.root.bind_all("<Control-f>", self._on_ctrl_f_search)
        self.root.bind_all("<Control-F>", self._on_ctrl_f_search)

    def _show_welcome_message(self):
        welcome_msg = (
            "🌟 Welcome to QuanLog! 🌟\n\n"
            "✨ May you have a wonderful day! ✨\n\n"
            "📌 Tips:\n"
            "   - Upload text or files to get started\n"
            "   - Click on files to preview\n"
            "   - Double-click to open with default app\n"
            "   - Press Ctrl+C to copy files\n"
            "   - Press Ctrl+F to search files\n\n"
            "           ✿🌸✿\n"
            "        ✿🌸🌸🌸✿\n"
            "     ✿🌸🌸🌸🌸🌸✿\n"
        )

        self.preview_text.config(state=NORMAL)
        self.preview_text.delete("1.0", END)
        self.preview_text.insert("1.0", welcome_msg)
        self.preview_text.config(state=DISABLED)

        apply_func = self.mixed_font_apply.get(self.preview_text)
        if callable(apply_func):
            try:
                self.root.after(20, apply_func)
            except Exception:
                pass

    def _setup_logger(self):
        try:
            os.makedirs(self.log_file_path.parent, exist_ok=True)
        except Exception:
            pass

        self.logger = logging.getLogger("QuanLog")
        self.logger.setLevel(logging.DEBUG if DEBUG_MODE else logging.INFO)

        if not self.logger.handlers:
            file_handler = logging.FileHandler(self.log_file_path, encoding="utf-8")
            file_handler.setLevel(logging.DEBUG)
            formatter = logging.Formatter('%(message)s')
            file_handler.setFormatter(formatter)
            self.logger.addHandler(file_handler)

            if DEBUG_MODE:
                console_handler = logging.StreamHandler()
                console_handler.setLevel(logging.DEBUG)
                console_handler.setFormatter(logging.Formatter("%(asctime)s - %(levelname)s - %(message)s"))
                self.logger.addHandler(console_handler)

    def _write_log_record(self, record: dict):
        try:
            if record.get("type") == "TEXT_SAVE":
                line = f"time: {record['time']}, type: {record['type']}, content: {record.get('content', '')}"
            elif record.get("type") == "FILE_UPLOAD":
                line = f"time: {record['time']}, type: {record['type']}, filename: {record.get('filename', '')}, size: {record.get('size_kb', 0)}KB"
            else:
                line = f"time: {record['time']}, type: {record['type']}, filename: {record.get('filename', '')}"
            self.logger.info(line)

        except Exception:
            try:
                parts = []
                for key, value in record.items():
                    parts.append(f"{key}: {value}")
                line = ", ".join(parts)
                with open(self.log_file_path, "a", encoding="utf-8") as file:
                    file.write(line + "\n")
            except Exception:
                pass

    def _setup_window(self):
        base_width, base_height = 1100, 550
        scaled_width = max(200, int(base_width * SCALE_RATIO))
        scaled_height = max(200, int(base_height * SCALE_RATIO))
        self.root.geometry(f"{scaled_width}x{scaled_height}")
        self.root.resizable(False, False)

    def _init_paths(self):
        now = datetime.now()
        year = now.strftime("%Y")
        month = now.strftime("%m")
        day = now.strftime("%d")
        self.current_year = year
        self.last_year = str(int(year) - 1)
        self.date_path = self.current_dir / year / month / day
        self.text_save_path = self.date_path / f"{now.strftime('%Y%m%d')}.txt"
        self.log_file_path = self.current_dir / year / f"{year}.log"

    def _init_ui(self):
        main_frame = ttkbs.Frame(self.root)
        main_frame.pack(fill=BOTH, expand=True, padx=5, pady=0)
        self._create_left_panel(main_frame)
        self._create_preview_panel(main_frame)
        self._create_file_list_panel(main_frame)

    def _create_left_panel(self, parent):
        frame = ttkbs.Frame(parent, width=350)
        frame.pack(side=LEFT, fill=BOTH, padx=0, pady=5)
        frame.pack_propagate(False)

        input_frame = ttkbs.LabelFrame(frame, text="Text & File Input", font=("Times New Roman", 10, "bold"))
        input_frame.pack(fill=BOTH, expand=True)

        self.text_input = tkinter.Text(input_frame, height=14, width=30, wrap=WORD, font=("Times New Roman", 14))
        self.text_input.pack(fill=BOTH, expand=True, padx=5, pady=5)
        self.text_input.edit_modified(False)
        self.text_input.bind("<<Modified>>", self._on_text_change)
        self.text_input.bind("<MouseWheel>", self._on_mouse_wheel)

        button_frame = ttkbs.Frame(input_frame)
        button_frame.pack(fill=X, padx=5, pady=5)

        self.select_btn = ttkbs.Button(button_frame, text="Files", command=self._select_files, bootstyle=PRIMARY,
                                       width=15)
        self.upload_btn = ttkbs.Button(button_frame, text="Upload", command=self._upload_files, bootstyle=SUCCESS,
                                       width=15, state=DISABLED)
        self.select_btn.pack(side=LEFT, expand=True)
        self.upload_btn.pack(side=RIGHT, expand=True)

        log_frame = ttkbs.LabelFrame(frame, text="Operation Log", font=("Times New Roman", 10, "bold"))
        log_frame.pack(fill=BOTH, expand=True)

        self.log_text = tkinter.Text(log_frame, height=10, width=30, wrap=WORD, font=("Times New Roman", 14))
        self.log_text.pack(fill=BOTH, expand=True, padx=5, pady=5)
        self.log_text.config(state=DISABLED)
        self.log_text.bind("<MouseWheel>", self._on_mouse_wheel)

        return frame

    def _create_preview_panel(self, parent):
        frame = ttkbs.Frame(parent, width=500)
        frame.pack(side=LEFT, fill=BOTH, expand=True)
        frame.pack_propagate(False)

        self.preview_frame = ttkbs.Frame(frame, padding=5)
        self.preview_frame.pack(fill=BOTH, expand=True)

        self.preview_text = tkinter.Text(self.preview_frame, wrap=WORD, state=DISABLED, font=("Times New Roman", 15))
        self.preview_scrollbar = ttkbs.Scrollbar(self.preview_frame, orient=VERTICAL, command=self.preview_text.yview)
        self.preview_text.config(yscrollcommand=self.preview_scrollbar.set)
        self.preview_text.pack(fill=BOTH, expand=True, side=LEFT)
        self.preview_scrollbar.pack(side=RIGHT, fill=Y)
        self.preview_text.bind("<MouseWheel>", self._on_mouse_wheel)

        return frame

    def _create_file_list_panel(self, parent):
        frame = ttkbs.Frame(parent, width=200)
        frame.pack(side=RIGHT, fill=BOTH, expand=True)
        frame.pack_propagate(False)

        search_frame = ttkbs.Frame(frame, padding=(2, 2, 2, 2))
        search_frame.pack(fill=X, side=TOP)

        ttkbs.Label(search_frame, text="Search:", font=("Times New Roman", 10, "bold")).pack(side=LEFT)
        self.search_entry = ttkbs.Entry(search_frame, font=("Times New Roman", 10))
        self.search_entry.pack(fill=X, expand=True, side=LEFT, padx=0, pady=0)
        self.search_entry.bind("<Key>", self._on_search_input)

        list_frame = ttkbs.Frame(frame)
        list_frame.pack(fill=BOTH, expand=True, side=BOTTOM)

        self.file_tree = ttkbs.Treeview(list_frame, show="tree")
        self.file_tree.pack(fill=BOTH, expand=True, padx=0, pady=(0, 5))
        self.file_tree.bind("<<TreeviewSelect>>", self._on_file_click)
        self.file_tree.bind("<Double-1>", self._on_file_double_click)
        self.file_tree.bind("<Delete>", self._on_delete_file)

        return frame

    def center_window(self):
        self.root.update()
        screen_width = self.root.winfo_screenwidth()
        screen_height = self.root.winfo_screenheight()
        window_width = self.root.winfo_width()
        window_height = self.root.winfo_height()
        x = (screen_width - window_width) // 2
        y = (screen_height - window_height) // 2
        self.root.geometry(f"+{x}+{y}")

    @staticmethod
    def _on_mouse_wheel(event):
        event.widget.yview_scroll(-int(event.delta / 120), "units")
        return "break"

    def _truncate_filename(self, filename, max_width=180):
        try:
            char_width = 7
            display_width = 0
            for ch in filename:
                display_width += char_width * 2 if "\u4e00" <= ch <= "\u9fff" else char_width

            if display_width <= max_width:
                return filename

            name, ext = os.path.splitext(filename)
            if len(name) <= 8:
                return filename

            ext_width = sum(char_width * 2 if "\u4e00" <= ch <= "\u9fff" else char_width for ch in ext)
            available_chars = max(6, (max_width - ext_width - 20) // char_width)
            keep_chars = max(3, min(len(name) // 2, available_chars // 2, 10))

            return f"{name[:keep_chars]}...{name[-keep_chars:]}{ext}"
        except Exception:
            try:
                if len(filename) <= 30:
                    return filename
                return filename[:12] + "..." + filename[-12:]
            except Exception:
                return filename

    @staticmethod
    def get_unique_path(target_dir, original_name, is_text_log=False):
        target_dir = Path(target_dir)
        if is_text_log:
            return str(target_dir / original_name)

        name, ext = os.path.splitext(original_name)
        target_path = target_dir / original_name
        count = 1
        while target_path.exists():
            target_path = target_dir / f"{name}-{count}{ext}"
            count += 1
        return str(target_path)

    def _start_log_consumer(self):
        def consume_loop():
            while not self.stop_event.is_set():
                try:
                    content = self.log_queue.get(timeout=0.1)
                    if content is None:
                        break
                    self.root.after(0, self._append_log, content)
                except queue.Empty:
                    continue
                except Exception:
                    self.logger.exception("Exception in log consumer")
                    break

        try:
            consume_loop()
        except Exception:
            self.logger.exception("start_log_consumer crashed")

    def _append_log(self, content):
        time_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        log_line = f"[{time_str}] {content}\n"
        try:
            self.log_text.config(state=NORMAL)
            self.log_text.insert("1.0", log_line)
            self.log_text.see("1.0")
            self.log_text.config(state=DISABLED)
            apply_func = self.mixed_font_apply.get(getattr(self, "log_text", None))
            if callable(apply_func):
                try:
                    self.root.after(20, apply_func)
                except Exception:
                    self.logger.exception("apply mixed font failed for log_text")
        except Exception:
            self.logger.exception("append_log failed")

    def write_log(self, log_type, **kwargs):
        if log_type not in LOG_TYPE_MAP:
            return

        label, ui_template = LOG_TYPE_MAP[log_type]
        now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

        try:
            record = {"time": now_str, "type": label}
            if log_type == "text":
                content = kwargs.get('content', '')
                record["content"] = content
                ui_msg = ui_template.format(content=content)
            elif log_type == "file":
                filename = kwargs.get('filename', '')
                size = kwargs.get('size', 0)
                record["filename"] = filename
                record["size_kb"] = size
                ui_msg = ui_template.format(filename=filename, size=size)
            else:
                filename = kwargs.get('filename', '')
                record["filename"] = filename
                ui_msg = ui_template.format(filename=filename)

            self._write_log_record(record)
            self.log_queue.put(ui_msg)
        except Exception:
            self.logger.exception("write_log failed")

    def _on_text_change(self, event):
        try:
            if self.text_input.edit_modified():
                text = self.text_input.get("1.0", END).strip()
                if not self.is_working:
                    self.upload_btn.config(state=NORMAL if (text or self.selected_files) else DISABLED)
                self.text_input.edit_modified(False)
        except Exception:
            self.logger.exception("_on_text_change failed")

    def _select_files(self):
        if self.is_working:
            Messagebox.show_info("Info", "Task is running, please wait!")
            return

        files = filedialog.askopenfilenames(
            title="Select Files",
            filetypes=[("All Files", "*.*"), ("Text Files", "*.txt"), ("Excel Files", "*.xlsx;*.xls;*.csv")],
        )

        try:
            self.selected_files = [f for f in dict.fromkeys(files) if os.path.isfile(f)]
            self.log_queue.put(f"{len(self.selected_files)} files selected")
            text = self.text_input.get("1.0", END).strip()
            self.upload_btn.config(state=NORMAL if (text or self.selected_files) else DISABLED)
        except Exception:
            self.logger.exception("select_files error")

    def _upload_files(self):
        if self.is_working:
            Messagebox.show_info("Info", "Task is running!")
            return

        try:
            self.thread_pool.submit(self._upload_worker)
        except Exception:
            self.logger.exception("upload submit error")

    def _on_ctrl_f_search(self, event=None):
        self.search_entry.focus_set()
        self.search_entry.select_range(0, END)
        return "break"

    def _upload_worker(self):
        try:
            self.root.after(0, self._set_working_state, True)
            os.makedirs(self.date_path, exist_ok=True)

            text = self.text_input.get("1.0", END).strip()
            if text:
                target = self.get_unique_path(self.text_save_path.parent, self.text_save_path.name, True)
                try:
                    with open(target, "a", encoding="utf-8") as file:
                        file.write(f"{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}\n{text}\n\n")
                    self.write_log("text", content=text)
                except Exception:
                    self.logger.exception("writing daily text failed")

            for src in self.selected_files:
                try:
                    if not os.path.isfile(src):
                        continue

                    filename = os.path.basename(src)
                    is_text_log = bool(filename.endswith(".txt") and re.match(r"^\d{8}\.txt$", filename))
                    target = self.get_unique_path(self.date_path, filename, is_text_log)
                    shutil.copyfile(src, target)
                    try:
                        os.chmod(target, stat.S_IWUSR | stat.S_IRUSR)
                    except Exception:
                        pass

                    size = round(os.path.getsize(src) / 1024, 2)
                    self.write_log("file", filename=os.path.basename(target), size=size)
                except Exception:
                    self.logger.exception("file copy error")
        except Exception:
            self.logger.exception("upload worker error")
        finally:
            self.root.after(0, self._finish_upload)

    def _set_working_state(self, working):
        self.is_working = working
        self.upload_btn.config(state=DISABLED if working else NORMAL)
        self.select_btn.config(state=DISABLED if working else NORMAL)

    def _finish_upload(self):
        try:
            self.selected_files.clear()
            self.text_input.delete("1.0", END)
            self.text_input.edit_modified(False)
            self.upload_btn.config(state=DISABLED)
            self.select_btn.config(state=NORMAL)
            self.is_working = False
            self._refresh_file_list()
        except Exception:
            self.logger.exception("_finish_upload failed")

    def _refresh_file_list(self, today_only=False):
        try:
            if today_only:
                self.thread_pool.submit(self._load_today_files_worker)
            else:
                self.thread_pool.submit(self._load_files_worker)
        except Exception:
            self.logger.exception("refresh_file_list submit failed")

    def _load_files_worker(self):
        cache = {}
        try:
            root = self.current_dir
            if not root.exists():
                self.root.after(0, self._update_file_tree, cache)
                return

            for year_entry in os.scandir(root):
                if not (year_entry.is_dir() and year_entry.name.isdigit() and len(year_entry.name) == 4):
                    continue
                if year_entry.name not in {self.current_year, self.last_year}:
                    continue

                for month_entry in os.scandir(year_entry.path):
                    if not (month_entry.is_dir() and month_entry.name.isdigit() and len(month_entry.name) == 2):
                        continue

                    for day_entry in os.scandir(month_entry.path):
                        if not (day_entry.is_dir() and day_entry.name.isdigit() and len(day_entry.name) == 2):
                            continue

                        date_str = f"{year_entry.name}-{month_entry.name}-{day_entry.name}"

                        try:
                            if datetime.strptime(date_str, "%Y-%m-%d").date() < self.ninety_days_ago:
                                continue
                        except Exception:
                            continue

                        files = []
                        for file_entry in os.scandir(day_entry.path):
                            if file_entry.is_file() and not file_entry.name.endswith(".log"):
                                files.append(str(Path(file_entry.path)))

                        if files:
                            cache[date_str] = files
        except Exception:
            self.logger.exception("load files error")
        finally:
            try:
                self._rebuild_index(cache)
                self.original_cache = cache.copy()
            except Exception:
                self.logger.exception("rebuild index failed")
            self.root.after(0, self._update_file_tree, cache)

    def _rebuild_index(self, cache):
        new_index = []
        try:
            for date_str, files in cache.items():
                for file_path in files:
                    name = os.path.basename(file_path)
                    new_index.append({"name": name.lower(), "path": file_path, "date": date_str})
        except Exception:
            self.logger.exception("rebuild index loop error")
        with self.index_lock:
            self.search_index = new_index

    def _load_today_files_worker(self):
        try:
            files = []
            date_str = datetime.now().strftime("%Y-%m-%d")
            try:
                if self.date_path.exists() and self.date_path.is_dir():
                    for entry in os.scandir(self.date_path):
                        if entry.is_file() and not entry.name.endswith(".log"):
                            files.append(str(Path(entry.path)))
            except Exception:
                try:
                    now = datetime.now()
                    year = now.strftime("%Y")
                    month = now.strftime("%m")
                    day = now.strftime("%d")
                    dir_path = self.current_dir / year / month / day
                    if dir_path.exists() and dir_path.is_dir():
                        for entry in os.scandir(dir_path):
                            if entry.is_file() and not entry.name.endswith(".log"):
                                files.append(str(Path(entry.path)))
                except Exception:
                    self.logger.exception("fallback today files load failed")

            with self.index_lock:
                self.search_index = [item for item in self.search_index if item.get("date") != date_str]
                for file_path in files:
                    self.search_index.append(
                        {"name": os.path.basename(file_path).lower(), "path": file_path, "date": date_str})

            self.root.after(0, self._update_file_tree_today, date_str, files)
        except Exception:
            self.logger.exception("load today files error")

    def _update_file_tree_today(self, date_str, files):
        try:
            for node in list(self.file_tree.get_children()):
                text = self.file_tree.item(node)["text"]
                if text == f"📅 {date_str}":
                    try:
                        self.file_tree.delete(node)
                    except Exception:
                        pass
                    break

            if not files:
                return

            node = self.file_tree.insert("", 0, text=f"📅 {date_str}", open=True)
            for file_path in sorted(files):
                name = self._truncate_filename(os.path.basename(file_path))
                self.file_tree.insert(node, END, text=name, values=[file_path])
        except Exception:
            self.logger.exception("update today tree error")

    def _update_file_tree(self, cache):
        try:
            self.file_tree.delete(*self.file_tree.get_children())

            for date_str in sorted(cache.keys(), reverse=True):
                files = cache[date_str]
                if files:
                    node = self.file_tree.insert("", END, text=f"📅 {date_str}", open=True)
                    for file_path in sorted(files):
                        name = self._truncate_filename(os.path.basename(file_path))
                        self.file_tree.insert(node, END, text=name, values=[file_path])
        except Exception:
            self.logger.exception("update tree error")

    def _on_search_input(self, event):
        if self.search_delay is not None:
            self.root.after_cancel(self.search_delay)
        self.search_delay = self.root.after(20, self._filter_file_list)

    def _filter_file_list(self):
        keyword = self.search_entry.get().strip().lower()
        if not keyword:
            if not self.original_cache:
                self._refresh_file_list()
            else:
                self._update_file_tree(self.original_cache)
            return

        result = {}
        with self.index_lock:
            index_copy = self.search_index.copy()

        for entry in index_copy:
            if keyword in entry["name"]:
                result.setdefault(entry["date"], []).append(entry["path"])

        self.file_tree.delete(*self.file_tree.get_children())

        if not result:
            self.file_tree.insert("", END, text="No matching files found!")
            return

        for date_str in sorted(result.keys(), reverse=True):
            files = result[date_str]
            if files:
                node = self.file_tree.insert("", END, text=f"📅 {date_str}", open=True)
                for file_path in sorted(files):
                    display_name = self._truncate_filename(os.path.basename(file_path))
                    self.file_tree.insert(node, END, text=display_name, values=[file_path])

    def _get_full_path_from_tree(self, item_id):
        try:
            item = self.file_tree.item(item_id)
            values = item.get("values", [])
            if values and len(values) > 0 and values[0]:
                file_path = values[0]
                if os.path.isfile(file_path):
                    return file_path

            parent = self.file_tree.parent(item_id)
            if parent and self.file_tree.item(parent)["text"].startswith("📅"):
                date_text = self.file_tree.item(parent)["text"].replace("📅 ", "")
                filename = item["text"]
                if "..." in filename:
                    return None

                year, month, day = date_text.split("-")
                file_path = self.current_dir / year / month / day / filename
                if file_path.exists():
                    return str(file_path)
            return None
        except Exception:
            self.logger.exception("_get_full_path_from_tree failed")
            return None

    def _on_delete_file(self, event):
        if self.is_working:
            return

        selection = self.file_tree.selection()
        if not selection:
            return

        item = self.file_tree.item(selection[0])
        if item["text"].startswith("📅"):
            return

        try:
            self.file_tree.item(selection[0], text="[Deleting...] " + item["text"], values=item["values"])
        except:
            pass

        self.thread_pool.submit(self._background_delete_worker, selection[0], item)

    def _background_delete_worker(self, tree_item, item):
        try:
            values = item.get("values", [])
            if values and len(values) > 0 and values[0]:
                file_path = values[0]
            else:
                file_path = self._get_full_path_from_tree(tree_item)

            if not file_path or not os.path.exists(file_path):
                self.root.after(0, lambda: self._finalize_delete(tree_item, success=False))
                return

            self._stop_video()
            self._clear_preview()

            max_retry = 5
            success = False
            for attempt in range(max_retry):
                try:
                    os.chmod(file_path, stat.S_IWUSR | stat.S_IRUSR)
                    os.remove(file_path)
                    success = True
                    break
                except PermissionError:
                    time.sleep(0.1)
                except Exception:
                    time.sleep(0.1)

            if success:
                with self.index_lock:
                    self.search_index = [i for i in self.search_index if i.get("path") != file_path]

                for date_str, files in self.original_cache.items():
                    if file_path in files:
                        files.remove(file_path)
                        break

                self.write_log("delete", filename=os.path.basename(file_path))

            self.root.after(0, lambda: self._finalize_delete(tree_item, success))

        except Exception:
            self.root.after(0, lambda: self._finalize_delete(tree_item, False))

    def _finalize_delete(self, tree_item, success):
        try:
            if success:
                self.file_tree.delete(tree_item)
                self.log_queue.put("Delete completed")
                self._remove_empty_date_nodes()
            else:
                text = self.file_tree.item(tree_item)["text"]
                if text.startswith("[Deleting...]"):
                    self.file_tree.item(tree_item, text=text.replace("[Deleting...] ", ""))
                self.log_queue.put("Delete failed: file is occupied or read-only")

            self._safe_refresh_after_delete()
        except Exception:
            pass

    def _safe_refresh_after_delete(self):
        try:
            keyword = self.search_entry.get().strip().lower()
            if keyword:
                self._filter_file_list()
        except Exception:
            self._refresh_file_list()

    def _remove_empty_date_nodes(self):
        try:
            for node in list(self.file_tree.get_children()):
                item_text = self.file_tree.item(node)["text"]
                if item_text.startswith("📅"):
                    if not self.file_tree.get_children(node):
                        self.file_tree.delete(node)

        except Exception:
            self.logger.exception("_remove_empty_date_nodes failed")

    def _clear_preview(self):
        try:
            self._stop_video()

            if hasattr(self, "preview_media_label") and self.preview_media_label:
                try:
                    self.preview_media_label.config(image="")
                    self.preview_media_label.destroy()
                except Exception:
                    pass
                self.preview_media_label = None

            try:
                self.preview_text.pack_forget()
                self.preview_scrollbar.pack_forget()
            except Exception:
                pass

            self.preview_text.config(state=NORMAL)
            self.preview_text.delete("1.0", END)
            self.preview_text.insert("1.0", "")
            self.preview_text.config(state=DISABLED)

            self.preview_text.pack(fill=BOTH, expand=True, side=LEFT)
            self.preview_scrollbar.pack(side=RIGHT, fill=Y)

            with self.preview_lock:
                self.current_previewed_file = None
                self.current_previewed_mtime = None
        except Exception:
            self.logger.exception("clear preview failed")

    def _set_clipboard_files(self, paths):
        try:
            if sys.platform != "win32":
                combined = "\n".join(paths)
                self.root.clipboard_clear()
                self.root.clipboard_append(combined)
                self.root.update()
                return True

            try:
                import win32clipboard
                import win32con
                import win32api
                file_list = "\0".join(paths) + "\0\0"
                data = file_list.encode("utf-16le")
                GMEM_MOVEABLE = 0x0002
                hGlobal = win32api.GlobalAlloc(GMEM_MOVEABLE, len(data))
                pGlobal = win32api.GlobalLock(hGlobal)
                win32api.MoveMemory(pGlobal, data)
                win32api.GlobalUnlock(hGlobal)

                win32clipboard.OpenClipboard()
                try:
                    win32clipboard.EmptyClipboard()
                    win32clipboard.SetClipboardData(win32con.CF_HDROP, hGlobal)
                finally:
                    win32clipboard.CloseClipboard()
                return True
            except Exception:
                self.logger.debug("pywin32 not available or failed for clipboard, fallback to ctypes")

            kernel32 = ctypes.windll.kernel32
            user32 = ctypes.windll.user32

            kernel32.GlobalAlloc.restype = ctypes.c_void_p
            kernel32.GlobalAlloc.argtypes = [ctypes.c_uint, ctypes.c_size_t]
            kernel32.GlobalLock.restype = ctypes.c_void_p
            kernel32.GlobalLock.argtypes = [ctypes.c_void_p]
            kernel32.GlobalUnlock.argtypes = [ctypes.c_void_p]
            kernel32.GlobalFree.argtypes = [ctypes.c_void_p]

            user32.OpenClipboard.argtypes = [ctypes.c_void_p]
            user32.OpenClipboard.restype = ctypes.c_int
            user32.EmptyClipboard.restype = ctypes.c_int
            user32.SetClipboardData.argtypes = [ctypes.c_uint, ctypes.c_void_p]
            user32.SetClipboardData.restype = ctypes.c_void_p
            user32.CloseClipboard.restype = ctypes.c_int

            CF_HDROP = 15
            GMEM_MOVEABLE = 0x0002
            GMEM_ZEROINIT = 0x0040
            GHND = GMEM_MOVEABLE | GMEM_ZEROINIT

            file_list_str = "\0".join(paths) + "\0\0"
            wlist = file_list_str.encode("utf-16le")
            pFiles = struct.calcsize("<IiiII")
            drop = struct.pack("<IiiII", pFiles, 0, 0, 0, 1)
            data = drop + wlist
            size = len(data)

            hGlobal = kernel32.GlobalAlloc(GHND, size)
            if not hGlobal:
                raise OSError("GlobalAlloc failed")

            pGlobal = kernel32.GlobalLock(hGlobal)
            if not pGlobal:
                kernel32.GlobalFree(hGlobal)
                raise OSError("GlobalLock failed")

            ctypes.memmove(pGlobal, data, size)
            kernel32.GlobalUnlock(hGlobal)

            opened = False
            for _ in range(10):
                if user32.OpenClipboard(None):
                    opened = True
                    break
                time.sleep(0.02)

            if not opened:
                kernel32.GlobalFree(hGlobal)
                raise OSError("OpenClipboard failed after retries")

            try:
                user32.EmptyClipboard()
                if not user32.SetClipboardData(CF_HDROP, hGlobal):
                    kernel32.GlobalFree(hGlobal)
                    raise OSError("SetClipboardData failed")
            finally:
                user32.CloseClipboard()

            return True
        except Exception:
            self.logger.exception("set_clipboard_files failed")
            try:
                combined = "\n".join(paths)
                self.root.clipboard_clear()
                self.root.clipboard_append(combined)
                self.root.update()
                return True
            except Exception:
                self.logger.exception("fallback text clipboard failed")
                return False

    def _copy_selected_to_clipboard(self, event=None):
        try:
            focused = self.root.focus_get()
            if isinstance(focused, tkinter.Text):
                try:
                    selection = focused.selection_get()
                    if selection:
                        self.root.clipboard_clear()
                        self.root.clipboard_append(selection)
                        self.root.update()
                        self.write_log("copy", filename="text_selection")
                        self.log_queue.put("Copy: copied text selection")
                        return "break"
                except tkinter.TclError:
                    pass

            selection = self.file_tree.selection()
            if not selection:
                self.log_queue.put("Copy: no selection")
                return "break"

            paths = []
            for idx in selection:
                item = self.file_tree.item(idx)
                if item["text"].startswith("📅"):
                    continue
                file_path = item["values"][0] if item.get("values") else None
                if file_path and os.path.isfile(file_path):
                    paths.append(file_path)

            if not paths:
                self.log_queue.put("Copy: no valid file selected")
                return "break"

            if sys.platform == "win32":
                success = self._set_clipboard_files(paths)
                if success:
                    self.write_log("copy", filename=os.path.basename(paths[0]))
                    self.log_queue.put(f"Copy: copied {len(paths)} file(s) to clipboard")
                    return "break"
                else:
                    self.log_queue.put("Windows file list copy failed: falling back to text")

            try:
                combined = "\n".join(paths)
                self.root.clipboard_clear()
                self.root.clipboard_append(combined)
                self.root.update()
                self.write_log("copy", filename=os.path.basename(paths[0]))
                self.log_queue.put(f"Copy: copied {len(paths)} file path(s) as text (non-Windows)")
            except Exception:
                self.logger.exception("copy fallback exception")

            return "break"
        except Exception:
            self.logger.exception("copy exception")
            return "break"

    def _on_file_click(self, event):
        selection = self.file_tree.selection()
        if not selection:
            return

        item = self.file_tree.item(selection[0])
        if item["text"].startswith("📅"):
            return

        values = item.get("values", [])
        if values and len(values) > 0 and values[0]:
            file_path = values[0]
        else:
            file_path = self._get_full_path_from_tree(selection[0])

        if file_path:
            self._preview_file(file_path)

    def _on_file_double_click(self, event):
        selection = self.file_tree.selection()
        if not selection:
            return

        item = self.file_tree.item(selection[0])
        if item["text"].startswith("📅"):
            return

        values = item.get("values", [])
        if values and len(values) > 0 and values[0]:
            file_path = values[0]
        else:
            file_path = self._get_full_path_from_tree(selection[0])

        if not file_path:
            return

        ext = os.path.splitext(file_path)[-1].lower()
        try:
            if ext in FILE_TYPES["video"]:
                self._preview_file(file_path)
            elif ext in FILE_TYPES["direct_open"]:
                self.thread_pool.submit(self._open_with_default_app, file_path)
            else:
                self._preview_file(file_path)
        except Exception:
            self.logger.exception("double click error")

    def _open_with_default_app(self, file_path):
        try:
            if os.path.exists(file_path):
                if sys.platform == "win32":
                    os.startfile(file_path)
                else:
                    import subprocess
                    if sys.platform == "darwin":
                        subprocess.Popen(["open", file_path])
                    else:
                        subprocess.Popen(["xdg-open", file_path])
                self.log_queue.put(f"File opened: {os.path.basename(file_path)}")
        except Exception:
            self.logger.exception("open file error")

    def _start_preview_consumer(self):
        def consume():
            while self.preview_thread_running:
                try:
                    task = self.preview_queue.get(timeout=0.1)
                    if task is None:
                        break
                    file_path, preview_type = task
                    self._execute_preview(file_path, preview_type)
                except queue.Empty:
                    continue
                except Exception:
                    self.logger.exception("preview consumer error")
                    pass

        try:
            consume()
        except Exception:
            self.logger.exception("start_preview_consumer crashed")

    def _execute_preview(self, file_path, preview_type):
        try:
            if preview_type == "text":
                self._load_text_preview(file_path)
            elif preview_type == "image":
                self._load_image_preview(file_path)
            elif preview_type == "info":
                self._show_file_info(file_path)
        except Exception:
            self.logger.exception("execute preview error")

    def _enqueue_preview(self, file_path, preview_type):
        try:
            with self.preview_lock:
                try:
                    while True:
                        self.preview_queue.get_nowait()
                except queue.Empty:
                    pass
                self.preview_queue.put((file_path, preview_type))
        except Exception:
            try:
                self.preview_queue.put((file_path, preview_type))
            except Exception:
                self.logger.exception("enqueue preview failed")

    def _preview_file(self, file_path):
        if not os.path.isfile(file_path):
            return

        is_named_daily = False
        is_today_named_daily = False
        file_date_str = None

        if file_path.lower().endswith(".txt"):
            basename = os.path.basename(file_path)
            match = re.match(r"^(\d{8})\.txt$", basename)
            if match:
                is_named_daily = True
                file_date_str = match.group(1)
                today_str = datetime.now().strftime("%Y%m%d")
                is_today_named_daily = (file_date_str == today_str)

        should_refresh = True

        if is_named_daily and not is_today_named_daily:
            with self.preview_lock:
                if self.current_previewed_file == file_path:
                    return

        if should_refresh:
            try:
                if file_path == self.current_previewed_file:
                    try:
                        current_mtime = os.path.getmtime(file_path)
                        if self.current_previewed_mtime == current_mtime:
                            return
                    except Exception:
                        pass
            except Exception:
                pass

        ext = os.path.splitext(file_path)[-1].lower()

        try:
            if ext in FILE_TYPES["video"]:
                with self.state_lock:
                    if self.current_playing_video == file_path and self.is_playing_video:
                        return
                self._stop_video()
                self._prepare_video_preview()
                self._play_video(file_path)
                return

            if ext in FILE_TYPES["text"]:
                self._switch_preview_type("text", file_path)
                preview_type = "text"
            elif ext in FILE_TYPES["image"]:
                self._switch_preview_type("media", file_path)
                preview_type = "image"
            else:
                self._switch_preview_type("text", file_path)
                preview_type = "info"

            self._stop_video()
            self._enqueue_preview(file_path, preview_type)

        except Exception:
            self.logger.exception("preview error")

    def _switch_preview_type(self, preview_type, file_path=None):
        try:
            if hasattr(self, "preview_media_label") and self.preview_media_label:
                try:
                    self.preview_media_label.config(image="")
                    self.preview_media_label.destroy()
                except Exception:
                    pass
                self.preview_media_label = None

            try:
                self.preview_text.pack_forget()
                self.preview_scrollbar.pack_forget()
            except Exception:
                pass

            self.preview_text.config(state=NORMAL)
            self.preview_text.delete("1.0", END)

            if file_path and os.path.exists(file_path):
                ext = os.path.splitext(file_path)[-1].lower()
                is_text_preview = ext in FILE_TYPES["text"]

                if is_text_preview:
                    self.preview_text.insert("1.0", "Loading...")
                else:
                    file_info = (
                        f"File:\n{os.path.basename(file_path)}\n"
                        f"\nPath:\n{file_path}\n"
                        f"\nSize:\n{round(os.path.getsize(file_path) / 1024, 2)} KB\n"
                        f"\nModified:\n{datetime.fromtimestamp(os.path.getmtime(file_path)).strftime('%Y-%m-%d %H:%M:%S')}\n"
                        f"\nNote:\nCannot preview, double-click to open.\n"
                    )
                    self.preview_text.insert("1.0", file_info)
            else:
                self.preview_text.insert("1.0", "Loading...")

            self.preview_text.config(state=DISABLED)
            self.preview_text.pack(fill=BOTH, expand=True, side=LEFT)
            self.preview_scrollbar.pack(side=RIGHT, fill=Y)

            if preview_type == "media":
                self.preview_text.pack_forget()
                self.preview_scrollbar.pack_forget()
                self.preview_media_label = ttkbs.Label(self.preview_frame, anchor=CENTER)
                self.preview_media_label.pack(fill=BOTH, expand=True, side=LEFT)

            with self.preview_lock:
                self.current_previewed_file = None
                self.current_previewed_mtime = None

            apply_func = self.mixed_font_apply.get(self.preview_text)
            if callable(apply_func):
                try:
                    self.root.after(10, apply_func)
                except Exception:
                    self.logger.exception("apply mixed font in switch_preview_type failed")
        except Exception:
            self.logger.exception("switch preview type failed")

    def _init_mixed_fonts(self):
        try:
            en_family = "Times New Roman"
            if sys.platform == "win32":
                cn_family = "SimSun"
            elif sys.platform == "darwin":
                cn_family = "PingFang SC"
            else:
                cn_family = "Noto Sans CJK SC"

            self.en_font_14 = tkfont.Font(family=en_family, size=14)
            self.cn_font_14 = tkfont.Font(family=cn_family, size=14)
            self.en_font_15 = tkfont.Font(family=en_family, size=15)
            self.cn_font_15 = tkfont.Font(family=cn_family, size=15)
            self.en_font_10 = tkfont.Font(family=en_family, size=10)
            self.cn_font_10 = tkfont.Font(family=cn_family, size=10)
        except Exception:
            try:
                default_font = tkfont.nametofont("TkTextFont")
                self.en_font_14 = default_font
                self.cn_font_14 = default_font
                self.en_font_15 = default_font
                self.cn_font_15 = default_font
                self.en_font_10 = default_font
                self.cn_font_10 = default_font
            except Exception:
                self.en_font_14 = None
                self.cn_font_14 = None
                self.en_font_15 = None
                self.cn_font_15 = None
                self.en_font_10 = None
                self.cn_font_10 = None

        try:
            self.mixed_font_apply = weakref.WeakKeyDictionary()
        except Exception:
            self.mixed_font_apply = {}

    def _setup_mixed_fonts_for_widgets(self):
        try:
            if hasattr(self, "text_input"):
                self._attach_mixed_font(self.text_input, en_font=self.en_font_14, cn_font=self.cn_font_14)
            if hasattr(self, "preview_text"):
                self._attach_mixed_font(self.preview_text, en_font=self.en_font_15, cn_font=self.cn_font_15)
            if hasattr(self, "log_text"):
                self._attach_mixed_font(self.log_text, en_font=self.en_font_14, cn_font=self.cn_font_14)
            if hasattr(self, "search_entry"):
                self._attach_mixed_font_to_entry(self.search_entry, en_font=self.en_font_10, cn_font=self.cn_font_10)
        except Exception:
            self.logger.exception("setup mixed fonts failed")

    def _attach_mixed_font(self, text_widget, en_font, cn_font):
        try:
            try:
                text_widget.tag_configure("en", font=en_font)
                text_widget.tag_configure("cn", font=cn_font)
            except Exception:
                pass

            def apply_tags():
                try:
                    state = text_widget.cget("state")
                    if state == "disabled":
                        text_widget.config(state="normal")

                    content = text_widget.get("1.0", "end-1c")
                    text_widget.tag_remove("en", "1.0", "end")
                    text_widget.tag_remove("cn", "1.0", "end")
                    text_widget.tag_add("en", "1.0", "end")

                    for match in re.finditer(r"[\u4e00-\u9fff]+", content):
                        start = "1.0 + %d chars" % match.start()
                        end = "1.0 + %d chars" % match.end()
                        text_widget.tag_add("cn", start, end)

                    if state == "disabled":
                        text_widget.config(state=state)
                except Exception:
                    return

            try:
                self.mixed_font_apply[text_widget] = apply_tags
            except Exception:
                self.mixed_font_apply[text_widget] = apply_tags

            def schedule_apply(event=None):
                try:
                    text_widget.after(60, apply_tags)
                except Exception:
                    pass

            try:
                text_widget.bind("<<Modified>>", lambda event: schedule_apply(), add="+")
            except Exception:
                text_widget.bind("<<Modified>>", lambda event: schedule_apply())

            text_widget.bind("<KeyRelease>", lambda event: schedule_apply())

            try:
                text_widget.bind("<<Paste>>", lambda event: schedule_apply(), add="+")
            except Exception:
                try:
                    text_widget.bind("<<Paste>>", lambda event: schedule_apply())
                except Exception:
                    pass

            try:
                apply_tags()
            except Exception:
                pass
        except Exception:
            self.logger.exception("_attach_mixed_font failed")

    def _attach_mixed_font_to_entry(self, entry_widget, en_font, cn_font):
        try:
            def on_key_release(event=None):
                try:
                    content = entry_widget.get()
                    if not content:
                        return

                    has_chinese = any('\u4e00' <= ch <= '\u9fff' for ch in content)
                    if has_chinese:
                        entry_widget.config(font=cn_font)
                    else:
                        entry_widget.config(font=en_font)
                except Exception:
                    pass

            entry_widget.bind("<KeyRelease>", on_key_release)
            on_key_release()
        except Exception:
            self.logger.exception("_attach_mixed_font_to_entry failed")

    def _show_text_preview(self, content):
        try:
            state = self.preview_text.cget("state")
            if state == "disabled":
                self.preview_text.config(state="normal")

            self.preview_text.delete("1.0", "end")
            if content:
                self.preview_text.insert("1.0", content)
            else:
                self.preview_text.insert("1.0", "Empty file")

            apply_func = self.mixed_font_apply.get(self.preview_text)
            if callable(apply_func):
                try:
                    apply_func()
                except Exception:
                    self.logger.exception("apply mixed font in show_text_preview failed")

            if state == "disabled":
                self.preview_text.config(state=state)
        except Exception:
            self.logger.exception("show text preview error")

    def _detect_encoding(self, file_path, sample_bytes=8192):
        try:
            with open(file_path, "rb") as file:
                raw = file.read(sample_bytes)
            if not raw:
                return "utf-8"

            if HAS_CHARSET_NORMALIZER:
                try:
                    result = charset_from_bytes(raw)
                    if result:
                        best = result.best()
                        if best and best.encoding:
                            return best.encoding
                except Exception:
                    pass

            if HAS_CHARDET:
                try:
                    detected = chardet.detect(raw)
                    if detected and detected.get("encoding"):
                        return detected["encoding"]
                except Exception:
                    pass
        except Exception:
            self.logger.exception("detect encoding failed")
        return "utf-8"

    def _load_text_preview(self, file_path):
        with self.preview_lock:
            self.current_previewed_file = file_path

        try:
            file_size = os.path.getsize(file_path)
            if file_size > MAX_PREVIEW_SIZE_BYTES:
                size_mb = round(file_size / (1024 * 1024), 2)
                error_msg = (
                    f"File:\n{os.path.basename(file_path)}\n"
                    f"\nPath:\n{file_path}\n"
                    f"\nSize:\n{size_mb} MB\n"
                    f"\nMax:\n{MAX_PREVIEW_SIZE_MB} MB\n"
                    f"\nNote:\nFile too large, double-click to open.\n"
                )

                self.root.after(0, lambda: self._update_text_preview(error_msg, file_path))
                return
        except Exception:
            pass

        content = ""
        try:
            detected = self._detect_encoding(file_path)
            encodings_to_try = []
            if detected:
                encodings_to_try.append(detected)
            encodings_to_try.extend([enc for enc in ENCODINGS if enc not in encodings_to_try])

            is_log = file_path.lower().endswith(".log")

            if not is_log:
                max_lines = 5000
                lines_read = 0

                for encoding in encodings_to_try:
                    try:
                        with open(file_path, "r", encoding=encoding, errors="replace") as file:
                            lines = []
                            for i, line in enumerate(file):
                                if i >= max_lines:
                                    lines.append(f"\n... (truncated, only showing first {max_lines} lines)\n")
                                    lines.append(f"File size: {round(file_size / (1024 * 1024), 2)} MB\n")
                                    break
                                lines.append(line)
                            content = "".join(lines)
                        break
                    except Exception:
                        continue
            else:
                for encoding in encodings_to_try:
                    try:
                        with open(file_path, "rb") as file:
                            file.seek(0, os.SEEK_END)
                            size = file.tell()
                            max_read_size = min(size, 5 * 1024 * 1024)
                            start = max(0, size - max_read_size)
                            file.seek(start)
                            raw = file.read()

                        try:
                            text = raw.decode(encoding, errors="replace")
                        except Exception:
                            text = raw.decode("utf-8", errors="replace")

                        lines = text.splitlines()
                        formatted = []
                        total_lines = len(lines)
                        for i, line in enumerate(reversed(lines)):
                            line = line.strip()
                            if line:
                                formatted.append(f"{self._format_log_line(line)}\n\n")
                            if len(formatted) >= 1000:
                                formatted.append(f"\n... (truncated, only showing last 1000 entries)\n")
                                formatted.append(f"Total entries: {total_lines}\n")
                                break
                        content = "".join(formatted)
                        break
                    except Exception:
                        continue

            if not content:
                content = f"Empty file: {os.path.basename(file_path)}"
        except Exception:
            self.logger.exception("load_text_preview failed")
            content = f"Failed to load file: {os.path.basename(file_path)}"

        try:
            with self.preview_lock:
                self.current_previewed_mtime = os.path.getmtime(file_path)
        except Exception:
            with self.preview_lock:
                self.current_previewed_mtime = None

        self.root.after(0, lambda: self._update_text_preview(content, file_path))

    def _update_text_preview(self, content, file_path):
        try:
            with self.preview_lock:
                current = self.current_previewed_file
            if file_path == current:
                if not os.path.exists(file_path):
                    self._clear_preview()
                    return
                self._show_text_preview(content)
                try:
                    with self.preview_lock:
                        self.current_previewed_mtime = os.path.getmtime(file_path)
                except Exception:
                    with self.preview_lock:
                        self.current_previewed_mtime = None
        except Exception:
            self.logger.exception("_update_text_preview failed")

    def _format_log_line(self, line):
        try:
            data = json.loads(line)
            parts = []
            for key, value in data.items():
                parts.append(f"{key}: {value}")
            return "\n".join(parts)
        except Exception:
            try:
                parts = re.split(r",\s*", line)
                formatted = []
                for part in parts:
                    if ":" in part:
                        key, value = part.split(":", 1)
                        formatted.append(f"{key.strip()}: {value.strip()}")
                    else:
                        formatted.append(part.strip())
                return "\n".join(formatted)
            except Exception:
                return line

    def _show_file_info(self, file_path):
        try:
            content = f"File: {os.path.basename(file_path)}\n"
            content += f"Path: {file_path}\n"
            content += f"Size: {round(os.path.getsize(file_path) / 1024, 2)} KB\n"
            content += f"Modified: {datetime.fromtimestamp(os.path.getmtime(file_path)).strftime('%Y-%m-%d %H:%M:%S')}\n"
            content += "\n(This file type cannot be previewed directly)"
            self.root.after(0, self._update_text_preview, content, file_path)
        except Exception:
            self.logger.exception("_show_file_info failed")

    def _load_image_preview(self, file_path):
        with self.preview_lock:
            self.current_previewed_file = file_path

        try:
            img = Image.open(file_path)
            width = max(self.preview_frame.winfo_width() - 20, 480)
            height = max(self.preview_frame.winfo_height() - 10, 480)
            scale = min(width / img.width, height / img.height, 1)
            new_size = (int(img.width * scale), int(img.height * scale))
            img = img.resize(new_size, Image.Resampling.LANCZOS)
            self.root.after(0, lambda: self._update_image_preview(img, file_path))
        except Exception:
            self.logger.exception("load image error")
            self.root.after(0, lambda: self._update_text_preview(f"Failed to load image: {os.path.basename(file_path)}",
                                                                 file_path))

    def _update_image_preview(self, img, file_path):
        try:
            if not os.path.exists(file_path):
                self._clear_preview()
                return

            if hasattr(self, "preview_media_label") and self.preview_media_label:
                tk_image = ImageTk.PhotoImage(img)
                self.preview_media_label.config(image=tk_image, text="")
                self.preview_media_label.image = tk_image

            with self.preview_lock:
                self.current_previewed_mtime = os.path.getmtime(file_path)
        except Exception:
            self.logger.exception("update image error")

    def _stop_video(self):
        with self.state_lock:
            self.stop_video_flag = True
            self.is_playing_video = False
            self.current_playing_video = None

        if hasattr(self, "preview_media_label") and self.preview_media_label:
            try:
                self.preview_media_label.config(image="")
            except Exception:
                pass

        try:
            cv2.destroyAllWindows()
        except Exception:
            pass

    def _prepare_video_preview(self):
        if hasattr(self, "preview_media_label") and self.preview_media_label:
            try:
                self.preview_media_label.config(image="")
                self.preview_media_label.destroy()
            except Exception:
                pass
            self.preview_media_label = None

        try:
            self.preview_text.pack_forget()
            self.preview_scrollbar.pack_forget()
        except Exception:
            pass

        self.preview_media_label = ttkbs.Label(self.preview_frame, anchor=CENTER)
        self.preview_media_label.pack(fill=BOTH, expand=True, side=LEFT)

        with self.preview_lock:
            self.current_previewed_file = None
            self.current_previewed_mtime = None

    def _play_video(self, file_path):
        with self.state_lock:
            self.stop_video_flag = False
            self.current_playing_video = file_path
        try:
            threading.Thread(target=self._video_worker, args=(file_path,), daemon=True).start()
        except Exception:
            self.logger.exception("play video thread start failed")

    @staticmethod
    def _calc_scaled_size(frame_width, frame_height, max_width, max_height):
        try:
            scale = min(max_width / frame_width, max_height / frame_height,
                        1.0) if frame_width and frame_height else 1.0
            return int(frame_width * scale), int(frame_height * scale)
        except Exception:
            return frame_width, frame_height

    def _video_worker(self, file_path):
        with self.video_lock:
            with self.state_lock:
                self.is_playing_video = True

        self.log_queue.put(f"Playing: {os.path.basename(file_path)}")
        cap = None

        try:
            cap = cv2.VideoCapture(file_path)
            if not cap.isOpened():
                self.log_queue.put(f"Failed to open video: {os.path.basename(file_path)}")
                self._stop_video()
                return

            fps = cap.get(cv2.CAP_PROP_FPS) or 30.0
            delay = 1 / max(fps, 15)
            total_frames = int(cap.get(cv2.CAP_PROP_FRAME_COUNT))
            is_large_video = total_frames > 3000

            if is_large_video:
                self.root.after(0, lambda: self._show_video_loading_message())

            width = int(cap.get(cv2.CAP_PROP_FRAME_WIDTH))
            height = int(cap.get(cv2.CAP_PROP_FRAME_HEIGHT))

            for _ in range(5):
                with self.state_lock:
                    if self.stop_video_flag:
                        return
                time.sleep(0.05)
                max_width = max(self.preview_frame.winfo_width() - 20, 1)
                max_height = max(self.preview_frame.winfo_height() - 10, 1)
                if max_width > 100 and max_height > 100:
                    break

            max_width = max(self.preview_frame.winfo_width() - 20, 480)
            max_height = max(self.preview_frame.winfo_height() - 10, 360)
            display_width, display_height = self._calc_scaled_size(width, height, max_width, max_height)

            ret, first_frame = cap.read()
            if ret:
                with self.state_lock:
                    if self.stop_video_flag:
                        return
                first_frame = cv2.resize(first_frame, (display_width, display_height), interpolation=cv2.INTER_AREA)
                first_frame = cv2.cvtColor(first_frame, cv2.COLOR_BGR2RGB)
                pil_first = Image.fromarray(first_frame)
                self.root.after(0, lambda img=pil_first: self._convert_and_update_video_frame(img, clear_loading=True))
                cap.set(cv2.CAP_PROP_POS_FRAMES, 0)

            frame_count = 0
            skip_frames = 1 if not is_large_video else 2

            while True:
                with self.state_lock:
                    if self.stop_video_flag or not self.is_playing_video or self.current_playing_video != file_path:
                        break

                ret, frame = cap.read()
                if not ret:
                    cap.set(cv2.CAP_PROP_POS_FRAMES, 0)
                    continue

                frame_count += 1
                if frame_count % skip_frames != 0:
                    continue

                try:
                    frame = cv2.resize(frame, (display_width, display_height), interpolation=cv2.INTER_LINEAR)
                    frame = cv2.cvtColor(frame, cv2.COLOR_BGR2RGB)
                    pil_img = Image.fromarray(frame)
                    self.root.after(0, lambda img=pil_img: self._convert_and_update_video_frame(img))
                except Exception:
                    pass

                actual_delay = delay * skip_frames
                time.sleep(actual_delay)
        except Exception:
            self.logger.exception("video worker error")
        finally:
            if cap is not None:
                cap.release()
            try:
                cv2.destroyAllWindows()
            except Exception:
                pass

            with self.video_lock:
                with self.state_lock:
                    self.is_playing_video = False
            self.log_queue.put(f"Stopped: {os.path.basename(file_path)}")
            self.root.after(0, lambda: self._clear_video_loading_message())

    def _convert_and_update_video_frame(self, pil_img, clear_loading=False):
        try:
            tk_img = ImageTk.PhotoImage(pil_img)
            self._update_video_frame(tk_img, clear_loading=clear_loading)
        except Exception:
            self.logger.exception("convert_and_update_video_frame failed")

    def _show_video_loading_message(self):
        if hasattr(self, "preview_media_label") and self.preview_media_label:
            current_text = self.preview_media_label.cget("text")
            if current_text != "":
                self.preview_media_label.config(text="Loading video...", font=("Times New Roman", 14))

    def _clear_video_loading_message(self):
        if hasattr(self, "preview_media_label") and self.preview_media_label:
            if self.preview_media_label.cget("text") != "":
                self.preview_media_label.config(text="")

    def _update_video_frame(self, img, clear_loading=False):
        try:
            if hasattr(self, "preview_media_label") and self.preview_media_label:
                with self.state_lock:
                    if self.stop_video_flag:
                        return
                if clear_loading:
                    self.preview_media_label.config(image=img, text="")
                else:
                    self.preview_media_label.config(image=img)
                self.preview_media_label.image = img
        except Exception:
            self.logger.exception("update video frame failed")

    def stop(self):
        try:
            self.stop_event.set()
            self.preview_thread_running = False

            try:
                self.preview_queue.put(None)
            except Exception:
                pass

            try:
                self.log_queue.put(None)
            except Exception:
                pass

            self._stop_video()

            try:
                self.thread_pool.shutdown(wait=True)
            except Exception:
                self.logger.exception("thread_pool shutdown exception")
                try:
                    self.thread_pool.shutdown(wait=False)
                except Exception:
                    pass

            try:
                if getattr(self, "preview_consumer_thread", None):
                    self.preview_consumer_thread.join(timeout=2)
            except Exception:
                pass

            try:
                if getattr(self, "log_consumer_thread", None):
                    self.log_consumer_thread.join(timeout=2)
            except Exception:
                pass
        except Exception:
            self.logger.exception("stop error")

    def __del__(self):
        try:
            self.stop()
        except Exception:
            pass


if __name__ == "__main__":
    enable_windows_dpi_awareness()
    app = ttkbs.Window(themename="flatly")
    apply_tk_scaling(app, TARGET_DPI)
    gui = QuanLog(app)

    try:
        app.mainloop()
    finally:
        gui.stop()
