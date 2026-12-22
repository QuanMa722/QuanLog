# -*- coding: utf-8 -*-
# Decompiled with https://pyobfuscate.dev
# pip install -i https://pypi.tuna.tsinghua.edu.cn/simple charset_normalizer ttkbootstrap opencv-python pillow pyinstaller tkinterdnd2 markdown-it-py
# pyinstaller --onefile --windowed --noconsole --clean --noupx --name QuanLog main.py

import ctypes
import logging
import os
import queue
import re
import shutil
import stat
import sys
import tempfile
import threading
import time
import tkinter
import tkinter.font as tkfont
import wave
import weakref
import webbrowser
from bisect import bisect_right
from concurrent.futures import ThreadPoolExecutor
from datetime import date, datetime, timedelta
from functools import partial
from pathlib import Path
from tkinter import filedialog

import cv2
import numpy as np
import ttkbootstrap as ttkbs
from PIL import Image, ImageTk
from ttkbootstrap.constants import (
    BOTH, BOTTOM, CENTER, DISABLED, END, FLAT, LEFT, NORMAL, PRIMARY, RIGHT,
    SUCCESS, TOP, VERTICAL, WORD, W, X, Y
)
from ttkbootstrap.dialogs import Messagebox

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

try:
    import tkinterdnd2
    from tkinterdnd2 import (
        COPY as DND_COPY_ACTION, DND_FILES as DND_FILES_TYPE,
        REFUSE_DROP as DND_REFUSE_ACTION
    )

    HAS_TKDND = True
except Exception:
    tkinterdnd2 = None
    DND_FILES_TYPE = "DND_Files"
    DND_COPY_ACTION = "copy"
    DND_REFUSE_ACTION = "refuse_drop"
    HAS_TKDND = False

try:
    from markdown_it import MarkdownIt

    HAS_MARKDOWN = True
except Exception:
    MarkdownIt = None
    HAS_MARKDOWN = False

REFERENCE_DPI = 120
BASE_DPI = 96
MAX_PREVIEW_SIZE_MB = 10
MAX_PREVIEW_SIZE_BYTES = MAX_PREVIEW_SIZE_MB * 1024 * 1024
MAX_TEXT_PREVIEW_CHARS = 50000
MAX_TEXT_PREVIEW_LINES = 1000
MAX_TEXT_PREVIEW_LINE_WIDTH = 200
MAX_LOG_DISPLAY_CHARS = 2000
ENCODINGS = ("utf-8", "gbk", "gb2312", "utf-8-sig")
FILE_TYPES = {
    "direct_open": (
        ".pdf", ".doc", ".docx", ".xls", ".xlsx", ".ppt", ".pptx", ".wps",
        ".et", ".dps",
    ),
    "video": (".mp4", ".avi", ".mov", ".mkv", ".flv", ".wmv", ".webm"),
    "text": (
        ".txt", ".py", ".json", ".md", ".ini", ".conf", ".log", ".csv",
        ".java", ".go", ".html", ".htm", ".css", ".js", ".ts", ".php", ".c",
        ".cpp", ".h", ".hpp", ".sh", ".bat", ".xml", ".yaml", ".yml",
    ),
    "image": (
        ".png", ".jpg", ".jpeg", ".bmp", ".gif", ".tiff", ".ico", ".webp",
    ),
}
MARKDOWN_TYPES = (".md", ".markdown")
BROWSER_TYPES = (".html", ".htm")
DATE_PREFIX = "📅 "
PREVIEW_REFRESH_INTERVAL_MS = 400
DRAG_START_THRESHOLD_PX = 8
LOG_TYPE_MAP = {
    "text": ("TEXT_SAVE", "Text saved: {content}"),
    "file": ("FILE_UPLOAD", "File saved: {filename} ({size}KB)"),
    "delete": ("FILE_DELETE", "File deleted: {filename}"),
    "copy": ("FILE_COPY", "Copied: {filename}"),
}
DAILY_TEXT_FILENAME_PATTERN = re.compile(r"\d{8}\.txt")
DAILY_TEXT_TIMESTAMP_PATTERN = re.compile(
    r"(?m)^\d{4}-\d{2}-\d{2} \d{2}:\d{2}:\d{2}(?=\r?\n|\Z)"
)
CJK_PATTERN = re.compile(r"[\u4e00-\u9fff]+")
DEBUG_MODE = os.environ.get("QUANLOG_DEBUG", "0") in (
    "1", "true", "True", "yes"
)


def enable_windows_dpi_awareness():
    if sys.platform != "win32":
        return None
    try:
        ctypes.windll.user32.SetProcessDpiAwarenessContext(ctypes.c_void_p(-4))
    except Exception:
        try:
            ctypes.windll.shcore.SetProcessDpiAwareness(2)
        except Exception:
            try:
                ctypes.windll.user32.SetProcessDPIAware()
            except Exception:
                return None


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


def apply_tk_scaling(root, target_dpi=None):
    try:
        if target_dpi is None:
            target_dpi = SYSTEM_DPI
        scale = target_dpi / 72.0
        root.tk.call("tk", "scaling", scale)
    except Exception:
        return None


enable_windows_dpi_awareness()
SYSTEM_DPI = get_system_dpi()
SCALE_RATIO = SYSTEM_DPI / REFERENCE_DPI if SYSTEM_DPI else 1.0
WINDOW_SCALE_FACTOR = 1.0
WINDOW_BASE_WIDTH = 1100 * REFERENCE_DPI / BASE_DPI
WINDOW_BASE_HEIGHT = 550 * REFERENCE_DPI / BASE_DPI


def ui_px(value):
    try:
        result = int(round(value * SCALE_RATIO * WINDOW_SCALE_FACTOR))
        return max(1, result) if value > 0 else result
    except Exception:
        return value


def _remove_file_silently(path):
    if not path:
        return None
    try:
        os.remove(path)
    except Exception:
        pass
    return None


class QuanLog:

    def __init__(self, root):
        global WINDOW_SCALE_FACTOR
        WINDOW_SCALE_FACTOR = 1.0
        self.root = root
        self.root.title("QuanLog")
        self.root.withdraw()
        self._setup_logger()
        self.dnd_enabled = False
        self._internal_drag_paths = set()
        self._init_dnd()
        self._markdown_styles_ready = False
        self._setup_window()
        self._setup_no_border_styles()
        self.current_dir = Path.cwd()
        self.date_tree_items = {}
        self.collapsed_dates = set()
        self.log_lock = threading.Lock()
        self._update_date_paths()
        self.selected_files = []
        self.is_working = False
        self.video_lock = threading.Lock()
        self.state_lock = threading.Lock()
        self.stop_video_flag = False
        self.current_playing_video = None
        self.is_playing_video = False
        self.video_paused = False
        self.video_max_size = None
        self.video_position_ms = 0
        self.video_has_started = False
        self.video_resume_event = threading.Event()
        self.preview_lock = threading.Lock()
        self.preview_queue = queue.Queue()
        self.preview_thread_running = True
        self.current_previewed_file = None
        self.current_previewed_mtime = None
        self.index_lock = threading.Lock()
        self.search_index = []
        self.search_delay = None
        self._search_scheduled_keyword = ""
        self._log_font_apply_after_id = None
        self.original_cache = {}
        self.cache_lock = threading.Lock()
        self._file_scan_generation = 0
        self._image_preview_max_size = (ui_px(480), ui_px(480))
        self._video_frame_slot = None
        self._video_render_scheduled = False
        self._video_display_suspended = False
        self._pending_video_max_size = None
        self._ui_ready = False
        self._window_scale_factor = 1.0
        self._resize_after_id = None
        self._size_enforce_after_id = None
        self._applying_window_scale = False
        self._last_root_geometry = None
        cpu_count = os.cpu_count() or 4
        max_workers = max(4, min(cpu_count // 2, 16))
        self.thread_pool = ThreadPoolExecutor(max_workers=max_workers)
        self.log_queue = queue.Queue()
        self.stop_event = threading.Event()
        self.audio_lock = threading.RLock()
        self.audio_generation = 0
        self._audio_requested_generation = None
        self.audio_ready = False
        self.audio_started = False
        self.audio_playing = False
        self.audio_temp_path = None
        self.audio_alias = f"quanlog_audio_{id(self)}"
        self._audio_command_queue = queue.Queue()
        self._audio_command_thread = threading.Thread(
            target=self._audio_command_worker, daemon=True
        )
        self._audio_command_thread.start()
        self._init_mixed_fonts()
        self._init_ui()
        self._setup_dnd()
        self._setup_mixed_fonts_for_widgets()
        self._capture_ui_scale_state()
        self.log_consumer_thread = threading.Thread(
            target=self._start_log_consumer, daemon=True
        )
        self.log_consumer_thread.start()
        self.preview_consumer_thread = threading.Thread(
            target=self._start_preview_consumer, daemon=True
        )
        self.preview_consumer_thread.start()
        self.root.bind_all("<Control-c>", self._copy_selected_to_clipboard)
        self.root.bind_all("<Control-C>", self._copy_selected_to_clipboard)
        self.root.bind_all("<Control-f>", self._on_ctrl_f_search)
        self.root.bind_all("<Control-F>", self._on_ctrl_f_search)
        self.root.bind("<F5>", self._on_refresh_hotkey)
        self.root.update_idletasks()
        self.center_window()
        self.root.deiconify()
        self.root.update_idletasks()
        self._disable_maximize_button()
        self._ui_ready = True
        self.root.bind("<Configure>", self._on_root_configure, add="+")
        self._refresh_file_list()
        self._preview_watch_after_id = self.root.after(
            PREVIEW_REFRESH_INTERVAL_MS, self._watch_preview_file
        )
        self.root.after(100, self._capture_media_base_size)

    def _setup_logger(self):
        self.logger = logging.getLogger("QuanLog")
        self.logger.setLevel(logging.DEBUG if DEBUG_MODE else logging.INFO)
        for handler in list(self.logger.handlers):
            try:
                handler.close()
            except Exception:
                pass
            try:
                self.logger.removeHandler(handler)
            except Exception:
                pass
        if DEBUG_MODE:
            console_handler = logging.StreamHandler()
            console_handler.setLevel(logging.DEBUG)
            console_handler.setFormatter(
                logging.Formatter("%(asctime)s - %(levelname)s - %(message)s")
            )
            self.logger.addHandler(console_handler)
        else:
            self.logger.addHandler(logging.NullHandler())
        return None

    def _write_log_record(self, record: dict):
        line = None
        try:
            if record.get("type") == "TEXT_SAVE":
                line = (
                    f"time: {record['time']}, type: {record['type']}, "
                    f"content: {record.get('content', '')}"
                )
            elif record.get("type") == "FILE_UPLOAD":
                line = (
                    f"time: {record['time']}, type: {record['type']}, "
                    f"filename: {record.get('filename', '')}, "
                    f"size: {record.get('size_kb', 0)}KB"
                )
            else:
                line = (
                    f"time: {record['time']}, type: {record['type']}, "
                    f"filename: {record.get('filename', '')}"
                )
        except Exception:
            try:
                line = ", ".join(
                    f"{key}: {value}" for key, value in record.items()
                )
            except Exception:
                return None
        try:
            year = str(record.get("time", ""))[:4]
            if not year.isdigit():
                year = datetime.now().strftime("%Y")
            log_path = self.current_dir / year / f"{year}.log"
            with self.log_lock:
                try:
                    os.makedirs(log_path.parent, exist_ok=True)
                except Exception:
                    pass
                with open(log_path, "a", encoding="utf-8") as log_file:
                    log_file.write(line + "\n")
        except Exception:
            pass
        return None

    def _setup_window(self):
        scaled_width = max(ui_px(200), int(WINDOW_BASE_WIDTH * SCALE_RATIO))
        scaled_height = max(ui_px(200), int(WINDOW_BASE_HEIGHT * SCALE_RATIO))
        self._window_base_size = (scaled_width, scaled_height)
        self.root.geometry(f"{scaled_width}x{scaled_height}")
        self.root.minsize(scaled_width, scaled_height)
        self.root.maxsize(scaled_width, scaled_height)
        self.root.resizable(False, False)

    def _disable_maximize_button(self):
        if sys.platform != "win32":
            return None
        try:
            from ctypes import wintypes

            frame = self.root.wm_frame()
            if not frame:
                return None
            hwnd = int(frame, 16)
            user32 = ctypes.windll.user32
            user32.GetWindowLongPtrW.argtypes = [wintypes.HWND, ctypes.c_int]
            user32.GetWindowLongPtrW.restype = ctypes.c_ssize_t
            user32.SetWindowLongPtrW.argtypes = [
                wintypes.HWND, ctypes.c_int, ctypes.c_ssize_t,
            ]
            user32.SetWindowLongPtrW.restype = ctypes.c_ssize_t
            user32.SetWindowPos.argtypes = [
                wintypes.HWND, wintypes.HWND, ctypes.c_int, ctypes.c_int,
                ctypes.c_int, ctypes.c_int, wintypes.UINT,
            ]
            user32.SetWindowPos.restype = wintypes.BOOL
            GWL_STYLE = -16
            WS_MINIMIZEBOX = 0x00020000
            WS_MAXIMIZEBOX = 0x00010000
            WS_THICKFRAME = 0x00040000
            style = user32.GetWindowLongPtrW(hwnd, GWL_STYLE)
            style = (style
                     | WS_MINIMIZEBOX) & ~(WS_MAXIMIZEBOX | WS_THICKFRAME)
            user32.SetWindowLongPtrW(hwnd, GWL_STYLE, style)
            user32.SetWindowPos(
                hwnd, 0, 0, 0, 0, 0, 0x0020 | 0x0001 | 0x0002 | 0x0004
            )
        except Exception:
            pass
        return None

    def _setup_no_border_styles(self):
        try:
            style = ttkbs.Style()
            bg = style.colors.bg
            style.configure("TFrame", borderwidth=0, relief="flat")
            style.configure("TLabelframe", borderwidth=0, relief="flat")
            style.configure("TLabelframe.Label", borderwidth=0, relief="flat")
            style.configure(
                "Vertical.TScrollbar", borderwidth=0, relief="flat",
                troughcolor=bg,
            )
            style.configure(
                "Horizontal.TScrollbar", borderwidth=0, relief="flat",
                troughcolor=bg,
            )
            style.configure(
                "NoBorder.Treeview", borderwidth=0, relief="flat",
                background=bg, fieldbackground=bg,
            )
            style.layout(
                "NoBorder.Treeview",
                [("NoBorder.Treeview.treearea", {
                    "sticky": "nswe"
                })],
            )
            style.map(
                "NoBorder.Treeview", background=[("selected", "#d9d9d9")],
                foreground=[("selected", "#212529")],
            )
        except Exception:
            return None

    def _update_date_paths(self):
        now = datetime.now()
        year = now.strftime("%Y")
        month = now.strftime("%m")
        day = now.strftime("%d")
        self.date_path = self.current_dir / year / month / day
        self.text_save_path = self.date_path / f"{now.strftime('%Y%m%d')}.txt"
        return None

    def _refresh_upload_button_state(self):
        try:
            if getattr(self, "is_working", False):
                self.upload_btn.config(state=DISABLED)
                return None
            text = self.text_input.get("1.0", END).strip()
            has_input = bool(text) or bool(
                getattr(self, "selected_files", None)
            )
            self.upload_btn.config(state=NORMAL if has_input else DISABLED)
        except Exception:
            pass
        return None

    def _init_ui(self):
        self.main_frame = ttkbs.Frame(self.root)
        self.main_frame.pack(fill=BOTH, expand=True, padx=ui_px(5), pady=0)
        self._create_left_panel(self.main_frame)
        self._create_preview_panel(self.main_frame)
        self._create_file_list_panel(self.main_frame)

    def _create_left_panel(self, parent):
        frame = ttkbs.Frame(parent, width=ui_px(350))
        frame.pack(side=LEFT, fill=BOTH, padx=0, pady=ui_px(5))
        frame.pack_propagate(False)
        self.left_panel_frame = frame
        input_frame = ttkbs.Frame(frame)
        input_frame.pack(fill=BOTH, expand=True)
        ttkbs.Label(
            input_frame, text="Text & File Input", font=self.label_font_10_bold
        ).pack(anchor=W, padx=ui_px(5))
        self.text_input = tkinter.Text(
            input_frame, height=14, width=30, wrap=WORD, font=self.en_font_14,
            relief=FLAT, borderwidth=0, highlightthickness=0,
        )
        self.text_input.pack(
            fill=BOTH, expand=True, padx=ui_px(5), pady=ui_px(5)
        )
        self.text_input.edit_modified(False)
        self.text_input.bind("<<Modified>>", self._on_text_change)
        self.text_input.bind("<MouseWheel>", self._on_mouse_wheel)
        self.left_separator = tkinter.Frame(
            input_frame, height=ui_px(1), bg="#cccccc"
        )
        self.left_separator.pack(fill=X, padx=ui_px(5), pady=(ui_px(4), 0))
        button_frame = ttkbs.Frame(input_frame)
        button_frame.pack(fill=X, padx=ui_px(5), pady=ui_px(5))
        self.select_btn = ttkbs.Button(
            button_frame, text="Files", command=self._select_files,
            bootstyle=PRIMARY, width=15,
        )
        self.upload_btn = ttkbs.Button(
            button_frame, text="Upload", command=self._upload_files,
            bootstyle=SUCCESS, width=15, state=DISABLED,
        )
        self.select_btn.pack(side=LEFT, expand=True)
        self.upload_btn.pack(side=RIGHT, expand=True)
        log_frame = ttkbs.Frame(frame)
        log_frame.pack(fill=BOTH, expand=True)
        ttkbs.Label(log_frame, text="Log", font=self.label_font_10_bold
                    ).pack(anchor=W, padx=ui_px(5))
        self.log_text = tkinter.Text(
            log_frame, height=10, width=30, wrap=WORD, font=self.en_font_14,
            relief=FLAT, borderwidth=0, highlightthickness=0,
        )
        self.log_text.pack(
            fill=BOTH, expand=True, padx=ui_px(5), pady=ui_px(5)
        )
        self.log_text.config(state=DISABLED)
        self.log_text.bind("<MouseWheel>", self._on_mouse_wheel)
        return frame

    def _create_preview_panel(self, parent):
        try:
            preview_bg = self.root.cget("background")
        except Exception:
            preview_bg = "#ffffff"
        frame = ttkbs.Frame(parent, width=ui_px(500))
        frame.pack(side=LEFT, fill=BOTH, expand=True)
        frame.pack_propagate(False)
        self.preview_panel_frame = frame
        self.preview_frame = ttkbs.Frame(frame, padding=ui_px(5))
        self.preview_frame.pack(fill=BOTH, expand=True)
        self.preview_frame.grid_rowconfigure(0, weight=1)
        self.preview_frame.grid_columnconfigure(0, weight=0)
        self.preview_frame.grid_columnconfigure(1, weight=1)
        self.preview_frame.grid_columnconfigure(2, weight=0)
        self.preview_left_line = tkinter.Frame(
            self.preview_frame, width=ui_px(1), bg="#cccccc"
        )
        self.preview_left_line.grid(
            row=0, column=0, sticky="ns", padx=(0, ui_px(6))
        )
        self.preview_view_container = tkinter.Frame(
            self.preview_frame, bg=preview_bg
        )
        self.preview_view_container.grid(row=0, column=1, sticky="nsew")
        self.preview_view_container.grid_rowconfigure(0, weight=1)
        self.preview_view_container.grid_columnconfigure(0, weight=1)
        self.text_view = tkinter.Frame(
            self.preview_view_container, bg=preview_bg
        )
        self.text_view.grid(row=0, column=0, sticky="nsew")
        self.preview_text = tkinter.Text(
            self.text_view, wrap=WORD, state=DISABLED, font=self.en_font_15,
            relief=FLAT, borderwidth=0, highlightthickness=0,
        )
        self.preview_scrollbar = ttkbs.Scrollbar(
            self.text_view, orient=VERTICAL, command=self.preview_text.yview
        )
        self.preview_text.config(yscrollcommand=self.preview_scrollbar.set)
        self.preview_text.pack(fill=BOTH, expand=True, side=LEFT)
        self.preview_scrollbar.pack(side=RIGHT, fill=Y)
        self.preview_text.bind("<MouseWheel>", self._on_mouse_wheel)
        self.media_view = tkinter.Frame(
            self.preview_view_container, bg=preview_bg
        )
        self.media_view.grid(row=0, column=0, sticky="nsew")
        self.preview_media_label = ttkbs.Label(self.media_view, anchor=CENTER)
        self.preview_media_label.pack(fill=BOTH, expand=True)
        self.media_view.bind("<Button-1>", self._toggle_video_playback)
        self.preview_media_label.bind(
            "<Button-1>", self._toggle_video_playback
        )
        self.preview_right_line = tkinter.Frame(
            self.preview_frame, width=ui_px(1), bg="#cccccc"
        )
        self.preview_right_line.grid(
            row=0, column=2, sticky="ns", padx=(ui_px(6), 0)
        )
        self.text_view.tkraise()
        return frame

    def _create_file_list_panel(self, parent):
        frame = ttkbs.Frame(parent, width=ui_px(200))
        frame.pack(side=RIGHT, fill=BOTH, expand=True)
        frame.pack_propagate(False)
        self.file_list_panel_frame = frame
        search_frame = ttkbs.Frame(
            frame, padding=(ui_px(2), ui_px(2), ui_px(2), ui_px(2))
        )
        self.search_frame = search_frame
        search_frame.pack(fill=X, side=TOP)
        ttkbs.Label(
            search_frame, text="Search:", font=self.label_font_10_bold
        ).pack(side=LEFT)
        self.search_entry = tkinter.Entry(
            search_frame, font=self.en_font_10, relief=FLAT, borderwidth=0,
            highlightthickness=0,
        )
        self.search_entry.pack(fill=X, expand=True, side=LEFT, padx=0, pady=0)
        self.search_entry.bind("<Key>", self._on_search_input)
        self.right_separator = tkinter.Frame(
            frame, height=ui_px(1), bg="#cccccc"
        )
        self.right_separator.pack(fill=X, side=TOP, padx=ui_px(2))
        list_frame = ttkbs.Frame(frame)
        list_frame.pack(fill=BOTH, expand=True, side=BOTTOM)
        self.file_tree = ttkbs.Treeview(
            list_frame, show="tree", style="NoBorder.Treeview"
        )
        self.file_tree.pack(fill=BOTH, expand=True, padx=0, pady=(0, ui_px(5)))
        self.file_tree.bind("<<TreeviewSelect>>", self._on_file_click)
        self.file_tree.bind("<Double-1>", self._on_file_double_click)
        self.file_tree.bind("<Button-3>", self._on_file_right_click)
        self.file_tree.bind("<Delete>", self._on_delete_file)
        self.file_tree.bind(
            "<Configure>", self._on_file_tree_configure, add="+"
        )
        return frame

    @staticmethod
    def _parse_int_values(value):
        try:
            if isinstance(value, str):
                text = value.strip()
                if text.startswith("{") and text.endswith("}"):
                    text = text[1:-1]
                return tuple(int(float(part)) for part in text.split())
            if isinstance(value, (tuple, list)):
                return tuple(int(float(part)) for part in value)
            return (int(float(value)), )
        except Exception:
            return ()

    @classmethod
    def _parse_pad_pair(cls, value):
        values = cls._parse_int_values(value)
        if not values:
            return (0, 0)
        if len(values) == 1:
            return (values[0], values[0])
        return (values[0], values[1])

    @classmethod
    def _parse_scale_values(cls, value):
        values = cls._parse_int_values(value)
        return values if values else (0, )

    @staticmethod
    def _scale_base_value(base_value, factor):
        try:
            if isinstance(base_value, tuple):
                return tuple(
                    max(0, int(round(part * factor))) for part in base_value
                )
            return max(0, int(round(base_value * factor)))
        except Exception:
            return base_value

    def _capture_ui_scale_state(self):
        global WINDOW_SCALE_FACTOR
        WINDOW_SCALE_FACTOR = 1.0
        self._window_scale_factor = 1.0
        self._pixel_option_records = []
        self._padding_records = []
        self._font_records = []
        pixel_widgets = ((self.left_panel_frame,
                          "width"), (self.preview_panel_frame, "width"),
                         (self.file_list_panel_frame,
                          "width"), (self.left_separator, "height"),
                         (self.right_separator,
                          "height"), (self.preview_left_line, "width"),
                         (self.preview_right_line,
                          "width"), (self.preview_frame, "padding"),
                         (self.search_frame, "padding"),
                         )
        for widget, option in pixel_widgets:
            try:
                value = widget.cget(option)
                if option == "padding":
                    base_value = self._parse_scale_values(value)
                else:
                    base_value = int(float(value))
                self._pixel_option_records.append((widget, option, base_value))
            except Exception:
                pass

        def collect_padding(widget):
            try:
                children = widget.winfo_children()
            except Exception:
                return
            for child in children:
                if child is not self.main_frame:
                    try:
                        manager = child.winfo_manager()
                        if manager == "pack":
                            info = child.pack_info()
                        elif manager == "grid":
                            info = child.grid_info()
                        else:
                            info = None
                        if info is not None:
                            options = {}
                            for key in ("padx", "pady"):
                                if key in info:
                                    pair = self._parse_pad_pair(info[key])
                                    if pair != (0, 0):
                                        options[key] = pair
                            if options:
                                self._padding_records.append(
                                    (child, manager, options)
                                )
                    except Exception:
                        pass
                collect_padding(child)

        collect_padding(self.root)
        try:
            info = self.main_frame.pack_info()
            self._main_frame_base_padx = self._parse_pad_pair(
                info.get("padx", 0)
            )[0]
            self._main_frame_base_pady = self._parse_pad_pair(
                info.get("pady", 0)
            )[0]
        except Exception:
            self._main_frame_base_padx = 0
            self._main_frame_base_pady = 0
        seen_fonts = set()
        for attr in (
            "en_font_14", "cn_font_14", "en_font_15", "cn_font_15",
            "en_font_10", "label_font_10_bold", "default_ui_font",
        ):
            font = getattr(self, attr, None)
            if font is None or id(font) in seen_fonts:
                continue
            seen_fonts.add(id(font))
            try:
                size = int(font.cget("size"))
            except Exception:
                continue
            if size > 0:
                self._font_records.append((font, size))
        try:
            style = ttkbs.Style()
            value = style.lookup("NoBorder.Treeview", "rowheight")
            self._tree_rowheight_base = (
                int(float(value)) if value not in ("", None) else ui_px(20)
            )
        except Exception:
            self._tree_rowheight_base = ui_px(20)

    def _on_root_configure(self, event=None):
        try:
            if event is not None and event.widget is not self.root:
                return None
            if not getattr(self, "_ui_ready", False):
                return None
            try:
                state = self.root.state()
                width = self.root.winfo_width()
                height = self.root.winfo_height()
                geometry = (state, width, height)
                if geometry == self._last_root_geometry:
                    return None
                self._last_root_geometry = geometry
                base_width, base_height = self._window_base_size
                if (
                    state == "normal" and width > 1 and height > 1
                    and (width, height) != (base_width, base_height)
                    and self._size_enforce_after_id is None
                ):
                    self._size_enforce_after_id = self.root.after(
                        150, self._enforce_initial_window_size
                    )
            except Exception:
                pass
            if self._resize_after_id is None:
                self._resize_after_id = self.root.after(
                    50, self._apply_window_scale
                )
        except Exception:
            self.logger.exception("root configure failed")
        return None

    def _refresh_tree_display_names(self):
        try:
            filename_width = self._filename_available_width()

            def walk(parent):
                for item_id in self.file_tree.get_children(parent):
                    item = self.file_tree.item(item_id)
                    values = item.get("values", [])
                    if (
                        values and values[0]
                        and "file" in (item.get("tags") or ())
                    ):
                        try:
                            prefix = (
                                "[Deleting...] "
                                if item["text"].startswith("[Deleting...]")
                                else ""
                            )
                            name = self._truncate_filename(
                                os.path.basename(values[0]), filename_width
                            )
                            self.file_tree.item(item_id, text=prefix + name)
                        except Exception:
                            pass
                    walk(item_id)

            walk("")
        except Exception:
            pass
        return None

    def _on_file_tree_configure(self, event=None):
        try:
            width = (
                event.width
                if event is not None else self.file_tree.winfo_width()
            )
            if width <= 1 or width == getattr(
                self, "_last_file_tree_width", None
            ):
                return None
            self._last_file_tree_width = width
            self.root.after_idle(self._refresh_tree_display_names)
        except Exception:
            pass
        return None

    def _apply_window_scale(self):
        global WINDOW_SCALE_FACTOR
        self._resize_after_id = None
        video_playing = False
        if getattr(self, "_applying_window_scale", False):
            return None
        try:
            state = self.root.state()
            if state in ("iconic", "withdrawn"):
                return None
            width = self.root.winfo_width()
            height = self.root.winfo_height()
            if width <= 1 or height <= 1:
                return None
            base_width, base_height = self._window_base_size
            factor = min(width / base_width, height / base_height)
            if factor < 1.0:
                factor = 1.0
            if abs(factor - self._window_scale_factor) < 0.005:
                return None
            self._applying_window_scale = True
            WINDOW_SCALE_FACTOR = factor
            base_media = getattr(self, "_media_view_base_size", None)
            with self.state_lock:
                video_playing = bool(self.current_playing_video)
            if video_playing:
                self._video_display_suspended = True
                if base_media and base_media[0] > 1 and base_media[1] > 1:
                    self._pending_video_max_size = (
                        max(1, int(round(base_media[0] * factor))),
                        max(1, int(round(base_media[1] * factor))),
                    )
                else:
                    self._pending_video_max_size = None
            self._refresh_image_preview_for_scale(factor)
            for widget, option, base_value in self._pixel_option_records:
                try:
                    widget.configure(
                        **{option: self._scale_base_value(base_value, factor)}
                    )
                except Exception:
                    pass
            for widget, manager, base_options in self._padding_records:
                try:
                    options = {
                        key: self._scale_base_value(value, factor)
                        for key, value in base_options.items()
                    }
                    if manager == "pack":
                        widget.pack_configure(**options)
                    else:
                        widget.grid_configure(**options)
                except Exception:
                    pass
            for font, base_size in self._font_records:
                try:
                    font.configure(size=max(1, int(round(base_size * factor))))
                except Exception:
                    pass
            try:
                style = ttkbs.Style()
                style.configure(
                    "NoBorder.Treeview", rowheight=max(
                        1, int(round(self._tree_rowheight_base * factor))
                    ),
                )
            except Exception:
                pass
            extra_x = max(0.0, width - base_width * factor)
            extra_y = max(0.0, height - base_height * factor)
            padx = int(
                round(self._main_frame_base_padx * factor + extra_x / 2.0)
            )
            pady = int(
                round(self._main_frame_base_pady * factor + extra_y / 2.0)
            )
            self.main_frame.pack_configure(padx=padx, pady=pady)
            self._window_scale_factor = factor
            self._refresh_tree_display_names()
            if video_playing:
                try:
                    self.root.update_idletasks()
                    self._pending_video_max_size = (
                        max(1, int(self.media_view.winfo_width())),
                        max(1, int(self.media_view.winfo_height())),
                    )
                except Exception:
                    pass
                self._resume_video_after_scale()
            return None
        except Exception:
            self.logger.exception("apply window scale failed")
            return None
        finally:
            if video_playing and self._video_display_suspended:
                self._resume_video_after_scale()
            self._applying_window_scale = False

    def _enforce_initial_window_size(self):
        self._size_enforce_after_id = None
        try:
            if (
                not getattr(self, "_ui_ready", False)
                or self.root.state() != "normal"
            ):
                return None
            base_width, base_height = self._window_base_size
            if (self.root.winfo_width(),
                self.root.winfo_height()) != (base_width, base_height,
                                              ):
                self.root.geometry(f"{base_width}x{base_height}")
        except Exception:
            pass
        return None

    def _capture_media_base_size(self, retries=20):
        try:
            width = self.media_view.winfo_width()
            height = self.media_view.winfo_height()
            if width > 1 and height > 1:
                factor = (
                    self._window_scale_factor
                    if self._window_scale_factor else 1.0
                )
                self._media_view_base_size = (
                    max(1, int(round(width / factor))),
                    max(1, int(round(height / factor))),
                )
                return None
        except Exception:
            pass
        if retries > 0:
            try:
                self.root.after(50, self._capture_media_base_size, retries - 1)
            except Exception:
                pass
        return None

    def center_window(self):
        self.root.update_idletasks()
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

    def _filename_available_width(self):
        try:
            tree_width = self.file_tree.winfo_width()
            if tree_width <= 1:
                return None
            indent = 20
            try:
                indent_value = ttkbs.Style().lookup(
                    "NoBorder.Treeview", "indent"
                )
                if indent_value not in ("", None):
                    indent = int(float(indent_value))
            except Exception:
                pass
            # File rows are two levels deep, followed by Tk's ~18px
            # item indicator slot.
            text_offset = indent * 2 + 18
            return max(1, tree_width - text_offset - 8)
        except Exception:
            return None

    def _truncate_filename(self, filename, max_width=None):
        try:
            if max_width is None:
                max_width = self._filename_available_width()
            if not max_width:
                max_width = max(1, ui_px(180))
            font = self.default_ui_font
            if font is None:
                try:
                    font = tkfont.nametofont("TkDefaultFont")
                except Exception:
                    font = None
            if font is not None:

                def measure(text):
                    return font.measure(text)
            else:
                scale = (SCALE_RATIO if SCALE_RATIO else 1.0) * (
                    WINDOW_SCALE_FACTOR if WINDOW_SCALE_FACTOR else 1.0
                )
                char_width = max(1.0, 7 * scale)

                def measure(text):
                    return sum(
                        char_width * (2 if "一" <= ch else 1) for ch in text
                    )

            max_width = int(max_width)
            if measure(filename) <= max_width:
                return filename
            stem, ext = os.path.splitext(filename)
            if not stem:
                return filename
            ellipsis = "..."
            available = max_width - measure(ext) - measure(ellipsis)
            if available <= 0:
                if measure(ellipsis + ext) <= max_width:
                    return ellipsis + ext
                return filename

            def fit_prefix(text, budget):
                low, high = 0, len(text)
                while low < high:
                    mid = (low + high + 1) // 2
                    if measure(text[:mid]) <= budget:
                        low = mid
                    else:
                        high = mid - 1
                return low

            def fit_suffix(text, budget):
                low, high = 0, len(text)
                while low < high:
                    mid = (low + high + 1) // 2
                    width = measure(text[-mid:]) if mid else 0
                    if width <= budget:
                        low = mid
                    else:
                        high = mid - 1
                return low

            prefix_len = fit_prefix(stem, available // 2)
            suffix_len = fit_suffix(stem, available - available // 2)
            while prefix_len + suffix_len < len(stem):
                prefix_width = measure(stem[:prefix_len])
                suffix_width = measure(stem[-suffix_len:]) if suffix_len else 0
                choices = (("prefix",
                            "suffix") if prefix_width <= suffix_width else
                           ("suffix", "prefix"))
                added = False
                for side in choices:
                    if side == "prefix":
                        candidate_width = (
                            measure(stem[:prefix_len + 1]) + suffix_width
                        )
                        if candidate_width <= available:
                            prefix_len += 1
                            added = True
                            break
                    else:
                        candidate_suffix = stem[len(stem) - suffix_len - 1:]
                        candidate_width = prefix_width + measure(
                            candidate_suffix
                        )
                        if candidate_width <= available:
                            suffix_len += 1
                            added = True
                            break
                if not added:
                    break
            suffix = stem[-suffix_len:] if suffix_len else ""
            return f"{stem[:prefix_len]}{ellipsis}{suffix}{ext}"
        except Exception:
            try:
                if len(filename) <= 30:
                    return filename
                name, ext = os.path.splitext(filename)
                return f"{name[:15]}...{name[-10:]}{ext}"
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
                        return None
                    self.root.after(0, self._append_log, content)
                except queue.Empty:
                    continue
                except Exception:
                    self.logger.exception("Exception in log consumer")
                    return None

        try:
            consume_loop()
        except Exception:
            self.logger.exception("start_log_consumer crashed")
            return None

    def _append_log(self, content):
        time_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        display_content = str(content)
        if len(display_content) > MAX_LOG_DISPLAY_CHARS:
            display_content = (
                display_content[:MAX_LOG_DISPLAY_CHARS] + " ... [truncated]"
            )
        log_line = f"[{time_str}] {display_content}\n"
        try:
            self.log_text.config(state=NORMAL)
            self.log_text.insert("1.0", log_line)
            self.log_text.see("1.0")
            self.log_text.config(state=DISABLED)
            apply_func = self.mixed_font_apply.get(self.log_text)
            if callable(apply_func):
                previous = self._log_font_apply_after_id
                if previous is not None:
                    try:
                        self.root.after_cancel(previous)
                    except Exception:
                        pass

                def run_apply():
                    self._log_font_apply_after_id = None
                    apply_func()

                try:
                    self._log_font_apply_after_id = self.root.after(
                        20, run_apply
                    )
                except Exception:
                    self.logger.exception(
                        "apply mixed font failed for log_text"
                    )
                return None
            return None
        except Exception:
            self.logger.exception("append_log failed")
            return None

    def write_log(self, log_type, **kwargs):
        if log_type not in LOG_TYPE_MAP:
            return None
        label, ui_template = LOG_TYPE_MAP[log_type]
        now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        try:
            record = {"time": now_str, "type": label}
            if log_type == "text":
                content = kwargs.get("content", "")
                record["content"] = content
                ui_msg = ui_template.format(content=content)
            else:
                if log_type == "file":
                    filename = kwargs.get("filename", "")
                    size = kwargs.get("size", 0)
                    record["filename"] = filename
                    record["size_kb"] = size
                    ui_msg = ui_template.format(filename=filename, size=size)
                else:
                    filename = kwargs.get("filename", "")
                    record["filename"] = filename
                    ui_msg = ui_template.format(filename=filename)
            self._write_log_record(record)
            self.log_queue.put(ui_msg)
        except Exception:
            self.logger.exception("write_log failed")
            return None

    def _on_text_change(self, event):
        try:
            if self.text_input.edit_modified():
                if not self.is_working:
                    self._refresh_upload_button_state()
                self.text_input.edit_modified(False)
                return None
        except Exception:
            self.logger.exception("_on_text_change failed")
            return None

    def _init_dnd(self):
        if not HAS_TKDND:
            return None
        try:
            tkinterdnd2.TkinterDnD.require(self.root)
            self.dnd_enabled = True
        except Exception:
            self.dnd_enabled = False
            try:
                self.logger.exception("initialize drag and drop failed")
            except Exception:
                pass
        if self.dnd_enabled:
            try:
                # tkdnd's default 3 px threshold makes normal clicks that
                # jitter slightly start an unintended internal drag.
                self.root.tk.call(
                    "set", "::tkdnd::_dx", DRAG_START_THRESHOLD_PX
                )
                self.root.tk.call(
                    "set", "::tkdnd::_dy", DRAG_START_THRESHOLD_PX
                )
            except Exception:
                self.logger.debug(
                    "could not adjust drag start threshold", exc_info=True
                )
        return None

    def _setup_dnd(self):
        if not getattr(self, "dnd_enabled", False):
            try:
                self.log_queue.put(
                    "Drag and drop unavailable: pip install tkinterdnd2"
                )
            except Exception:
                pass
            return None
        try:
            self.main_frame.drop_target_register(DND_FILES_TYPE)
            self.main_frame.dnd_bind("<<Drop>>", self._on_files_dropped)
        except Exception:
            self.logger.exception("setup drop target failed")
        try:
            self.file_tree.drag_source_register(1, DND_FILES_TYPE)
            self.file_tree.dnd_bind("<<DragInitCmd>>", self._on_file_drag_init)
            self.file_tree.dnd_bind("<<DragEndCmd>>", self._on_file_drag_end)
        except Exception:
            self.logger.exception("setup drag source failed")
        return None

    def _set_selected_files(self, files):
        normalized = []
        try:
            for file_path in files:
                try:
                    path = os.path.abspath(os.fspath(file_path))
                    if os.path.isfile(path):
                        normalized.append(path)
                except (TypeError, ValueError):
                    continue
            self.selected_files = list(dict.fromkeys(normalized))
        except Exception:
            self.selected_files = []
        if self.selected_files:
            self.log_queue.put(f"{len(self.selected_files)} files selected")
        self._refresh_upload_button_state()
        return None

    def _on_files_dropped(self, event):
        if not getattr(self, "dnd_enabled", False):
            return DND_REFUSE_ACTION
        try:
            raw_data = getattr(event, "data", "")
            if isinstance(raw_data, (tuple, list)):
                paths = list(raw_data)
            elif raw_data:
                paths = list(self.root.tk.splitlist(raw_data))
            else:
                paths = []
        except Exception:
            self.logger.exception("parse dropped files failed")
            return DND_REFUSE_ACTION
        files = []
        for path in paths:
            try:
                if os.path.isfile(path):
                    files.append(path)
            except Exception:
                continue
        if not files:
            self.log_queue.put("Drop ignored: no files")
            return DND_REFUSE_ACTION
        if getattr(self, "_internal_drag_paths", None):
            dropped_paths = {
                os.path.normcase(os.path.abspath(path))
                for path in files
            }
            if dropped_paths & self._internal_drag_paths:
                self.log_queue.put(
                    "Drop ignored: file is already in the file list"
                )
                return DND_REFUSE_ACTION
        if self.is_working:
            self.log_queue.put("Task is running, please wait!")
            return DND_REFUSE_ACTION
        try:
            self._set_selected_files(files)
        except Exception:
            self.logger.exception("apply dropped files failed")
            return DND_REFUSE_ACTION
        return DND_COPY_ACTION

    def _get_drag_files(self, event=None):
        paths = []
        try:
            selection = self.file_tree.selection()
            for item_id in selection:
                item = self.file_tree.item(item_id)
                if "file" not in (item.get("tags") or ()):
                    continue
                file_path = self._get_tree_item_path(item_id, item)
                if file_path and os.path.isfile(file_path):
                    paths.append(file_path)
            if not paths and event is not None:
                y_root = getattr(event, "y_root", None)
                if y_root is not None:
                    y = int(y_root) - self.file_tree.winfo_rooty()
                    item_id = self.file_tree.identify_row(y)
                    if item_id:
                        file_path = self._get_tree_item_path(item_id)
                        if file_path and os.path.isfile(file_path):
                            paths.append(file_path)
        except Exception:
            self.logger.exception("get drag files failed")
        return list(dict.fromkeys(paths))

    def _on_file_drag_init(self, event):
        if not getattr(self, "dnd_enabled", False):
            return (DND_REFUSE_ACTION, )
        self._internal_drag_paths = set()
        try:
            paths = self._get_drag_files(event)
        except Exception:
            self.logger.exception("collect drag files failed")
            paths = []
        if not paths:
            return (DND_REFUSE_ACTION, )
        self._internal_drag_paths = {
            os.path.normcase(os.path.abspath(path))
            for path in paths
        }
        return (DND_COPY_ACTION, DND_FILES_TYPE, tuple(paths))

    def _on_file_drag_end(self, event=None):
        self._internal_drag_paths = set()
        return None

    def _select_files(self):
        if self.is_working:
            Messagebox.show_info("Info", "Task is running, please wait!")
            return None
        files = filedialog.askopenfilenames(
            title="Select Files",
            filetypes=[("All Files", "*.*"), ("Text Files", "*.txt"),
                       ("Excel Files", "*.xlsx *.xls *.csv"), ],
        )
        if not files:
            return None
        try:
            self._set_selected_files(files)
        except Exception:
            self.logger.exception("select_files error")
            return None

    def _upload_files(self):
        if self.is_working:
            Messagebox.show_info("Info", "Task is running!")
            return None
        try:
            text = self.text_input.get("1.0", END).strip()
            files = [f for f in self.selected_files if os.path.isfile(f)]
        except Exception:
            self.logger.exception("upload submit error")
            return None
        if not text and not files:
            self._refresh_upload_button_state()
            return None
        self._update_date_paths()
        date_path = self.date_path
        text_save_path = self.text_save_path
        self._set_working_state(True)
        try:
            self.thread_pool.submit(
                self._upload_worker, text, files, date_path, text_save_path
            )
        except Exception:
            self.logger.exception("upload submit error")
            self._set_working_state(False)
            return None

    def _on_ctrl_f_search(self, event=None):
        self.search_entry.focus_set()
        self.search_entry.select_range(0, END)
        return "break"

    def _upload_worker(self, text, files, date_path, text_save_path):
        text_target = None
        try:
            date_path = Path(date_path)
            text_save_path = Path(text_save_path)
            os.makedirs(date_path, exist_ok=True)
            if text:
                target = self.get_unique_path(
                    text_save_path.parent, text_save_path.name, True
                )
                try:
                    with open(target, "a", encoding="utf-8") as file:
                        file.write(
                            f"{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}\n"
                            f"{text}\n\n"
                        )
                    self.write_log("text", content=text)
                    text_target = target
                except Exception:
                    self.logger.exception("writing daily text failed")
            for src in files:
                try:
                    if os.path.isfile(src):
                        filename = os.path.basename(src)
                        is_text_log = bool(
                            DAILY_TEXT_FILENAME_PATTERN.fullmatch(filename)
                        )
                        target = self.get_unique_path(
                            date_path, filename, is_text_log
                        )
                        shutil.copyfile(src, target)
                        try:
                            os.chmod(target, stat.S_IWUSR | stat.S_IRUSR)
                        except Exception:
                            pass
                        size = round(os.path.getsize(src) / 1024, 2)
                        self.write_log(
                            "file", filename=os.path.basename(target),
                            size=size,
                        )
                except Exception:
                    self.logger.exception("file copy error")
                    continue
        except Exception:
            self.logger.exception("upload worker error")
        finally:
            try:
                self.root.after(0, self._finish_upload, text_target)
            except Exception:
                pass

    def _set_working_state(self, working):
        self.is_working = working
        self.select_btn.config(state=DISABLED if working else NORMAL)
        if working:
            self.upload_btn.config(state=DISABLED)
        else:
            self._refresh_upload_button_state()

    def _finish_upload(self, text_target=None):
        try:
            self.selected_files.clear()
            self.text_input.delete("1.0", END)
            self.text_input.edit_modified(False)
            self.select_btn.config(state=NORMAL)
            self.is_working = False
            self._refresh_upload_button_state()
            self._refresh_file_list()
            if text_target:
                self._preview_file(text_target)
        except Exception:
            self.logger.exception("_finish_upload failed")
            return None

    def _refresh_file_list(self):
        try:
            with self.cache_lock:
                self._file_scan_generation = (
                    getattr(self, "_file_scan_generation", 0) + 1
                )
                generation = self._file_scan_generation
            self.thread_pool.submit(self._load_files_worker, generation)
        except Exception:
            self.logger.exception("refresh_file_list submit failed")
            return None

    def _on_refresh_hotkey(self, event=None):
        try:
            self._refresh_file_list()
            self.log_queue.put("File list refreshed")
        except Exception:
            self.logger.exception("refresh hotkey failed")
        return "break"

    def _scan_date_files(self, generation=None):
        dates = {}
        try:
            root = self.current_dir
            if not root.exists():
                return dates
            today = date.today()
            cutoff = today - timedelta(days=90)
            allowed_years = {str(today.year), str(today.year - 1)}
            if (
                generation is not None
                and generation != self._file_scan_generation
            ):
                return dates
            try:
                with os.scandir(root) as entries:
                    year_entries = list(entries)
            except OSError:
                self.logger.exception("load files error")
                year_entries = []
            for year_entry in year_entries:
                if (
                    generation is not None
                    and generation != self._file_scan_generation
                ):
                    return dates
                if (
                    not year_entry.is_dir() or not year_entry.name.isdigit()
                    or len(year_entry.name) != 4
                ):
                    continue
                if year_entry.name not in allowed_years:
                    continue
                try:
                    with os.scandir(year_entry.path) as entries:
                        month_entries = list(entries)
                except OSError:
                    self.logger.exception("load files error")
                    continue
                for month_entry in month_entries:
                    if (
                        generation is not None
                        and generation != self._file_scan_generation
                    ):
                        return dates
                    if (
                        not month_entry.is_dir()
                        or not month_entry.name.isdigit()
                        or len(month_entry.name) != 2
                    ):
                        continue
                    try:
                        with os.scandir(month_entry.path) as entries:
                            day_entries = list(entries)
                    except OSError:
                        self.logger.exception("load files error")
                        continue
                    for day_entry in day_entries:
                        if (
                            not day_entry.is_dir()
                            or not day_entry.name.isdigit()
                            or len(day_entry.name) != 2
                        ):
                            continue
                        date_str = (
                            f"{year_entry.name}-{month_entry.name}-"
                            f"{day_entry.name}"
                        )
                        try:
                            day_date = date(
                                int(year_entry.name), int(month_entry.name),
                                int(day_entry.name),
                            )
                        except ValueError:
                            continue
                        if day_date < cutoff:
                            continue
                        files = []
                        try:
                            with os.scandir(day_entry.path) as file_entries:
                                for file_entry in file_entries:
                                    try:
                                        entry_name = file_entry.name
                                        if (
                                            file_entry.is_file()
                                            and not entry_name.endswith(".log")
                                        ):
                                            files.append(
                                                str(Path(file_entry.path))
                                            )
                                    except OSError:
                                        continue
                        except OSError:
                            self.logger.exception("load files error")
                            continue
                        if files:
                            dates[date_str] = files
        except Exception:
            self.logger.exception("load files error")
        return dates

    def _load_files_worker(self, generation=None):
        cache = {}
        try:
            cache = self._scan_date_files(generation)
        except Exception:
            self.logger.exception("load files error")
            cache = {}
        try:
            with self.cache_lock:
                stale = (
                    generation is not None
                    and generation != self._file_scan_generation
                )
                if not stale:
                    self.original_cache = cache
            if not stale:
                self._rebuild_index(cache)
                self.root.after(0, self._update_file_tree, cache)
        except Exception:
            self.logger.exception("load files error")
        return None

    def _rebuild_index(self, cache):
        new_index = []
        try:
            for date_str, files in cache.items():
                for file_path in files:
                    name = os.path.basename(file_path)
                    new_index.append({
                        "name": name.lower(),
                        "path": file_path,
                        "date": date_str,
                    })
        except Exception:
            self.logger.exception("rebuild index loop error")
        with self.index_lock:
            self.search_index = new_index

    def _capture_tree_open_state(self):
        try:
            for date_str, date_node in list(self.date_tree_items.items()):
                try:
                    date_open = bool(self.file_tree.item(date_node, "open"))
                except Exception:
                    continue
                if date_open:
                    self.collapsed_dates.discard(date_str)
                else:
                    self.collapsed_dates.add(date_str)
        except Exception:
            self.logger.exception("capture tree open state failed")
        return None

    def _render_file_tree(self, cache, message=None):
        try:
            self._capture_tree_open_state()
            children = self.file_tree.get_children()
            if children:
                self.file_tree.delete(*children)
            self.date_tree_items = {}
            if message:
                self.file_tree.insert(
                    "", END, text=message, tags=("message", )
                )
                return None
            filename_width = self._filename_available_width()
            for date_str in sorted(cache.keys(), reverse=True):
                files = cache.get(date_str) or []
                if not files:
                    continue
                date_open = date_str not in self.collapsed_dates
                date_node = self.file_tree.insert(
                    "", END, text=f"{DATE_PREFIX}{date_str}", open=date_open,
                    tags=("date", ),
                )
                self.date_tree_items[date_str] = date_node
                for file_path in sorted(files):
                    name = self._truncate_filename(
                        os.path.basename(file_path), filename_width
                    )
                    self.file_tree.insert(
                        date_node, END, text=name, values=[file_path],
                        tags=("file", ),
                    )
            return None
        except Exception:
            self.logger.exception("render file tree failed")
            return None

    def _update_file_tree(self, cache):
        try:
            try:
                if self.search_entry.get().strip():
                    self._filter_file_list()
                    return None
            except Exception:
                pass
            self._render_file_tree(cache)
            return None
        except Exception:
            self.logger.exception("update tree error")
            return None

    def _on_search_input(self, event):
        try:
            keyword = self.search_entry.get().strip().lower()
            if keyword == self._search_scheduled_keyword:
                return None
            if self.search_delay is not None:
                try:
                    self.root.after_cancel(self.search_delay)
                except Exception:
                    pass
            self.search_delay = self.root.after(60, self._filter_file_list)
            self._search_scheduled_keyword = keyword
        except Exception:
            self.logger.exception("search schedule failed")

    def _filter_file_list(self):
        if self.search_delay is not None:
            try:
                self.root.after_cancel(self.search_delay)
            except Exception:
                pass
            self.search_delay = None
        keyword = self.search_entry.get().strip().lower()
        self._search_scheduled_keyword = keyword
        if not keyword:
            with self.cache_lock:
                cache_snapshot = self.original_cache
            if not cache_snapshot:
                self._refresh_file_list()
                return None
            self._render_file_tree(cache_snapshot)
            return None
        result = {}
        with self.index_lock:
            index_entries = self.search_index
        for entry in index_entries:
            if keyword in entry["name"]:
                result.setdefault(entry["date"], []).append(entry["path"])
        if not result:
            self._render_file_tree({}, message="No matching files found!")
            return None
        self._render_file_tree(result)
        return None

    def _get_tree_item_path(self, item_id, item=None):
        try:
            if item is None:
                item = self.file_tree.item(item_id)
            tags = item.get("tags") or ()
            if "file" not in tags:
                return None
            values = item.get("values", [])
            if values and values[0]:
                return values[0]
            return None
        except Exception:
            return None

    def _on_delete_file(self, event):
        if self.is_working:
            return None
        selection = self.file_tree.selection()
        if not selection:
            return None
        for item_id in selection:
            try:
                item = self.file_tree.item(item_id)
                if "file" not in (item.get("tags") or ()):
                    continue
                file_path = self._get_tree_item_path(item_id, item)
                if not file_path:
                    continue
                try:
                    self.file_tree.item(
                        item_id, text="[Deleting...] " + item["text"],
                        values=item["values"],
                    )
                except Exception:
                    pass
                try:
                    self.thread_pool.submit(
                        self._background_delete_worker, item_id, file_path
                    )
                except Exception:
                    self.logger.exception("delete submit error")
                    try:
                        self.file_tree.item(item_id, text=item["text"])
                    except Exception:
                        pass
            except Exception:
                self.logger.exception("delete selection error")
                continue
        return None

    def _background_delete_worker(self, tree_item, file_path):
        try:
            if not file_path or not os.path.exists(file_path):
                self.root.after(
                    0, lambda: self._finalize_delete(tree_item, False)
                )
                return None
            with self.state_lock:
                self.stop_video_flag = True
                self.is_playing_video = False
                self.current_playing_video = None
            try:
                self.root.after(0, self._clear_preview)
            except Exception:
                pass
            success = False
            for _ in range(5):
                try:
                    os.chmod(file_path, stat.S_IWUSR | stat.S_IRUSR)
                    os.remove(file_path)
                    success = True
                    break
                except Exception:
                    time.sleep(0.1)
                    continue
            if success:
                self.write_log("delete", filename=os.path.basename(file_path))
            self.root.after(
                0,
                lambda: self._finalize_delete(tree_item, success, file_path)
            )
        except Exception:
            self.root.after(
                0, lambda: self._finalize_delete(tree_item, False, file_path)
            )
            return None

    def _finalize_delete(self, tree_item, success, file_path=None):
        try:
            if success:
                if file_path:
                    with self.cache_lock:
                        for date_str, files in list(
                            self.original_cache.items()
                        ):
                            if file_path in files:
                                files.remove(file_path)
                                if not files:
                                    self.original_cache.pop(date_str, None)
                                break
                    with self.index_lock:
                        self.search_index = [
                            i for i in self.search_index
                            if i.get("path") != file_path
                        ]
                try:
                    self.file_tree.delete(tree_item)
                except Exception:
                    pass
                self.log_queue.put("Delete completed")
                self._remove_empty_date_nodes()
            else:
                try:
                    text = self.file_tree.item(tree_item)["text"]
                    if text.startswith("[Deleting...]"):
                        self.file_tree.item(
                            tree_item, text=text.replace("[Deleting...] ", "")
                        )
                except Exception:
                    pass
                self.log_queue.put(
                    "Delete failed: file is occupied or read-only"
                )
            self._safe_refresh_after_delete()
        except Exception:
            self.logger.exception("finalize delete failed")
            return None

    def _safe_refresh_after_delete(self):
        try:
            keyword = self.search_entry.get().strip().lower()
            if keyword:
                self._filter_file_list()
                return None
        except Exception:
            self._refresh_file_list()
            return None

    def _remove_empty_date_nodes(self):
        try:
            for date_node in list(self.file_tree.get_children()):
                date_item = self.file_tree.item(date_node)
                if "date" not in (date_item.get("tags") or ()):
                    continue
                if self.file_tree.get_children(date_node):
                    continue
                text = date_item.get("text", "")
                if text.startswith(DATE_PREFIX):
                    self.date_tree_items.pop(text[len(DATE_PREFIX):], None)
                self.file_tree.delete(date_node)
        except Exception:
            self.logger.exception("_remove_empty_date_nodes failed")
            return None

    def _clear_media_display(self):
        label = getattr(self, "preview_media_label", None)
        if label:
            try:
                label.config(image="", text="")
                label.image = None
            except Exception:
                pass
        return None

    def _clear_preview(self):
        try:
            self._stop_video()
            try:
                self.text_view.tkraise()
            except Exception:
                pass
            self.preview_text.config(state=NORMAL)
            self.preview_text.delete("1.0", END)
            self.preview_text.config(state=DISABLED)
            with self.preview_lock:
                self.current_previewed_file = None
                self.current_previewed_mtime = None
        except Exception:
            self.logger.exception("clear preview failed")
            return None

    def _set_clipboard_text(self, text):
        self.root.clipboard_clear()
        self.root.clipboard_append(text)
        self.root.update()

    def _set_clipboard_files(self, paths):
        paths = [os.fspath(path) for path in paths]
        if sys.platform != "win32":
            try:
                self._set_clipboard_text("\n".join(paths))
                return True
            except Exception:
                self.logger.exception("set_clipboard_files failed")
                return False
        try:
            from ctypes import wintypes

            class DROPFILES(ctypes.Structure):
                _fields_ = [("pFiles", wintypes.DWORD), ("pt", wintypes.POINT),
                            ("fNC", wintypes.BOOL), ("fWide", wintypes.BOOL), ]

            dropfiles = DROPFILES()
            dropfiles.pFiles = ctypes.sizeof(DROPFILES)
            dropfiles.pt.x = 0
            dropfiles.pt.y = 0
            dropfiles.fNC = False
            dropfiles.fWide = True
            file_list = "\x00".join(paths) + "\x00\x00"
            payload = ctypes.string_at(
                ctypes.byref(dropfiles), ctypes.sizeof(DROPFILES)
            ) + file_list.encode("utf-16le")
            user32 = ctypes.windll.user32
            kernel32 = ctypes.windll.kernel32
            GMEM_MOVEABLE = 0x0002
            CF_HDROP = 15
            kernel32.GlobalAlloc.argtypes = [wintypes.UINT, ctypes.c_size_t]
            kernel32.GlobalAlloc.restype = wintypes.HGLOBAL
            kernel32.GlobalLock.argtypes = [wintypes.HGLOBAL]
            kernel32.GlobalLock.restype = wintypes.LPVOID
            kernel32.GlobalUnlock.argtypes = [wintypes.HGLOBAL]
            kernel32.GlobalUnlock.restype = wintypes.BOOL
            kernel32.GlobalFree.argtypes = [wintypes.HGLOBAL]
            kernel32.GlobalFree.restype = wintypes.HGLOBAL
            user32.OpenClipboard.argtypes = [wintypes.HWND]
            user32.OpenClipboard.restype = wintypes.BOOL
            user32.EmptyClipboard.argtypes = []
            user32.EmptyClipboard.restype = wintypes.BOOL
            user32.SetClipboardData.argtypes = [wintypes.UINT, wintypes.HANDLE]
            user32.SetClipboardData.restype = wintypes.HANDLE
            user32.CloseClipboard.argtypes = []
            user32.CloseClipboard.restype = wintypes.BOOL
            h_global = kernel32.GlobalAlloc(GMEM_MOVEABLE, len(payload))
            if not h_global:
                raise OSError("GlobalAlloc failed")
            try:
                p_global = kernel32.GlobalLock(h_global)
                if not p_global:
                    raise OSError("GlobalLock failed")
                try:
                    ctypes.memmove(p_global, payload, len(payload))
                finally:
                    kernel32.GlobalUnlock(h_global)
                opened = False
                for _ in range(5):
                    if user32.OpenClipboard(None):
                        opened = True
                        break
                    time.sleep(0.02)
                if not opened:
                    raise OSError("OpenClipboard failed")
                try:
                    if not user32.EmptyClipboard():
                        raise OSError("EmptyClipboard failed")
                    if not user32.SetClipboardData(CF_HDROP, h_global):
                        raise OSError("SetClipboardData failed")
                    h_global = None
                finally:
                    user32.CloseClipboard()
            finally:
                if h_global:
                    kernel32.GlobalFree(h_global)
            return True
        except Exception:
            self.logger.exception("set_clipboard_files failed")
            return False

    def _copy_selected_to_clipboard(self, event=None):
        try:
            focused = self.root.focus_get()
            if isinstance(focused, (tkinter.Text, tkinter.Entry)):
                try:
                    selection = focused.selection_get()
                    if selection:
                        self._set_clipboard_text(selection)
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
                file_path = self._get_tree_item_path(idx, item)
                if file_path and os.path.isfile(file_path):
                    paths.append(file_path)
            if not paths:
                self.log_queue.put("Copy: no valid file selected")
                return "break"
            if sys.platform == "win32":
                success = self._set_clipboard_files(paths)
                if success:
                    self.write_log("copy", filename=os.path.basename(paths[0]))
                    self.log_queue.put(
                        f"Copy: copied {len(paths)} file(s) to clipboard"
                    )
                    return "break"
                self.log_queue.put(
                    "Windows file list copy failed: falling back to text"
                )
            try:
                self._set_clipboard_text("\n".join(paths))
                self.write_log("copy", filename=os.path.basename(paths[0]))
                self.log_queue.put(
                    f"Copy: copied {len(paths)} file path(s) as text "
                    "(non-Windows)"
                )
            except Exception:
                self.logger.exception("copy fallback exception")
                return "break"
            return "break"
        except Exception:
            self.logger.exception("copy exception")
            return "break"

    def _on_file_click(self, event):
        selection = self.file_tree.selection()
        if not selection:
            return None
        item_id = selection[0]
        item = self.file_tree.item(item_id)
        file_path = self._get_tree_item_path(item_id, item)
        if file_path:
            self._preview_file(file_path)
            return None
        return None

    def _on_file_double_click(self, event):
        # Files are opened externally by right-click, not left double-click.
        return None

    def _on_file_right_click(self, event):
        try:
            item_id = self.file_tree.identify_row(event.y)
            if not item_id:
                return None
            item = self.file_tree.item(item_id)
            file_path = self._get_tree_item_path(item_id, item)
            if not file_path:
                return None
            self.file_tree.selection_set(item_id)
            self.file_tree.focus(item_id)
            ext = os.path.splitext(file_path)[-1].lower()
            if ext in BROWSER_TYPES:
                self.thread_pool.submit(self._open_in_browser, file_path)
            elif (
                ext in FILE_TYPES["video"] or ext in FILE_TYPES["direct_open"]
                or ext in FILE_TYPES["image"] or ext == ".txt"
            ):
                self.thread_pool.submit(self._open_with_default_app, file_path)
            return "break"
        except Exception:
            self.logger.exception("right click error")
            return None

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
                self.log_queue.put(
                    f"File opened: {os.path.basename(file_path)}"
                )
                return None
        except Exception:
            self.logger.exception("open file error")
            return None

    def _open_in_browser(self, file_path):
        try:
            if os.path.isfile(file_path):
                url = Path(file_path).resolve().as_uri()
                if webbrowser.open(url):
                    self.log_queue.put(
                        "File opened in browser: "
                        f"{os.path.basename(file_path)}"
                    )
                else:
                    self.log_queue.put(
                        "Failed to open in browser: "
                        f"{os.path.basename(file_path)}"
                    )
        except Exception:
            self.logger.exception("open file in browser error")
        return None

    def _start_preview_consumer(self):

        def consume():
            while self.preview_thread_running:
                try:
                    task = self.preview_queue.get(timeout=0.1)
                    if task is None:
                        return None
                    file_path, preview_type = task
                    self._execute_preview(file_path, preview_type)
                except queue.Empty:
                    continue
                except Exception:
                    self.logger.exception("preview consumer error")

        try:
            consume()
        except Exception:
            self.logger.exception("start_preview_consumer crashed")
            return None

    def _execute_preview(self, file_path, preview_type):
        try:
            if preview_type == "text":
                self._load_text_preview(file_path)
                return None
            elif preview_type == "markdown":
                self._load_markdown_preview(file_path)
                return None
            elif preview_type == "image":
                self._load_image_preview(file_path)
                return None
            elif preview_type == "info":
                self._show_file_info(file_path)
                return None
        except Exception:
            self.logger.exception("execute preview error")
            return None

    def _enqueue_preview(self, file_path, preview_type):
        try:
            while True:
                try:
                    self.preview_queue.get_nowait()
                except queue.Empty:
                    break
            self.preview_queue.put((file_path, preview_type))
            return None
        except Exception:
            self.logger.exception("enqueue preview failed")
            return None

    def _watch_preview_file(self):
        try:
            with self.preview_lock:
                file_path = self.current_previewed_file
                known_mtime = self.current_previewed_mtime
            if file_path and known_mtime is not None:
                try:
                    current_mtime = os.path.getmtime(file_path)
                except OSError:
                    current_mtime = None
                if (
                    current_mtime is not None and current_mtime != known_mtime
                    and not self.is_working
                ):
                    if os.path.isfile(file_path):
                        self._preview_file(file_path)
        except Exception:
            self.logger.exception("watch preview file failed")
        finally:
            if self.preview_thread_running and not self.stop_event.is_set():
                try:
                    self._preview_watch_after_id = self.root.after(
                        PREVIEW_REFRESH_INTERVAL_MS, self._watch_preview_file
                    )
                except Exception:
                    pass
        return None

    def _preview_file(self, file_path):
        try:
            if not os.path.isfile(file_path):
                return None
            with self.preview_lock:
                current_file = self.current_previewed_file
                current_mtime = self.current_previewed_mtime
            if file_path == current_file:
                try:
                    if current_mtime == os.path.getmtime(file_path):
                        return None
                except Exception:
                    pass
            ext = os.path.splitext(file_path)[-1].lower()
            if ext in FILE_TYPES["video"]:
                with self.state_lock:
                    if (
                        self.current_playing_video == file_path
                        and self.is_playing_video
                    ):
                        return None
                self._stop_video()
                self._prepare_video_preview()
                self._play_video(file_path)
                return None
            if ext in MARKDOWN_TYPES and HAS_MARKDOWN:
                self._switch_preview_type("text", file_path)
                preview_type = "markdown"
            elif ext in FILE_TYPES["text"]:
                self._switch_preview_type("text", file_path)
                preview_type = "text"
            elif ext in FILE_TYPES["image"]:
                self._switch_preview_type("media", file_path)
                self._image_preview_max_size = (
                    self._get_scaled_preview_max_size()
                )
                preview_type = "image"
            else:
                self._switch_preview_type("text", file_path)
                preview_type = "info"
            self._stop_video()
            self._enqueue_preview(file_path, preview_type)
            return None
        except Exception:
            self.logger.exception("preview error")
            return None

    def _switch_preview_type(self, preview_type, file_path=None):
        try:
            self._clear_media_display()
            if preview_type == "media":
                self.media_view.tkraise()
                with self.preview_lock:
                    self.current_previewed_file = None
                    self.current_previewed_mtime = None
                return None
            self.text_view.tkraise()
            if file_path and os.path.exists(file_path):
                ext = os.path.splitext(file_path)[-1].lower()
                is_text_preview = ext in FILE_TYPES["text"]
                self.preview_text.config(state=NORMAL)
                self.preview_text.delete("1.0", END)
                if is_text_preview:
                    self.preview_text.insert("1.0", "Loading...")
                else:
                    self.preview_text.insert(
                        "1.0", self._format_file_info(file_path)
                    )
                self.preview_text.config(state=DISABLED)
            with self.preview_lock:
                self.current_previewed_file = None
                self.current_previewed_mtime = None
            apply_func = self.mixed_font_apply.get(self.preview_text)
            if callable(apply_func):
                try:
                    self.root.after(10, apply_func)
                except Exception:
                    self.logger.exception(
                        "apply mixed font in switch_preview_type failed"
                    )
                    return None
                return None
            return None
        except Exception:
            self.logger.exception("switch preview type failed")
            return None

    def _init_mixed_fonts(self):
        self.en_font_14 = None
        self.cn_font_14 = None
        self.en_font_15 = None
        self.cn_font_15 = None
        self.en_font_10 = None
        self.label_font_10_bold = None
        self.default_ui_font = None
        try:
            en_family = "Times New Roman"
            if sys.platform == "win32":
                cn_family = "SimSun"
            else:
                if sys.platform == "darwin":
                    cn_family = "PingFang SC"
                else:
                    cn_family = "Noto Sans CJK SC"
            self.en_font_14 = tkfont.Font(family=en_family, size=14)
            self.cn_font_14 = tkfont.Font(family=cn_family, size=14)
            self.en_font_15 = tkfont.Font(family=en_family, size=15)
            self.cn_font_15 = tkfont.Font(family=cn_family, size=15)
            self.en_font_10 = tkfont.Font(family=en_family, size=10)
            self.label_font_10_bold = tkfont.Font(
                family=en_family, size=10, weight="bold"
            )
            self.default_ui_font = tkfont.Font(font="TkDefaultFont")
        except Exception:
            try:
                default_font = tkfont.nametofont("TkTextFont")
                self.en_font_14 = default_font
                self.cn_font_14 = default_font
                self.en_font_15 = default_font
                self.cn_font_15 = default_font
                self.en_font_10 = default_font
                self.label_font_10_bold = default_font
                self.default_ui_font = tkfont.nametofont("TkDefaultFont")
            except Exception:
                pass
        try:
            style = ttkbs.Style()
            if self.default_ui_font is not None:
                style.configure(".", font=self.default_ui_font)
                style.configure("NoBorder.Treeview", font=self.default_ui_font)
            style.configure("NoBorder.Treeview", rowheight=ui_px(20))
        except Exception:
            pass
        try:
            self.mixed_font_apply = weakref.WeakKeyDictionary()
        except Exception:
            self.mixed_font_apply = {}
            return None

    def _setup_mixed_fonts_for_widgets(self):
        try:
            if hasattr(self, "text_input"):
                self._attach_mixed_font(
                    self.text_input, en_font=self.en_font_14,
                    cn_font=self.cn_font_14,
                )
            if hasattr(self, "preview_text"):
                self._attach_mixed_font(
                    self.preview_text, en_font=self.en_font_15,
                    cn_font=self.cn_font_15,
                )
            if hasattr(self, "log_text"):
                self._attach_mixed_font(
                    self.log_text, en_font=self.en_font_14,
                    cn_font=self.cn_font_14,
                )
            if hasattr(self, "search_entry"):
                self._attach_mixed_font_to_entry(
                    self.search_entry, en_font=self.en_font_10
                )
        except Exception:
            self.logger.exception("setup mixed fonts failed")
            return None

    def _attach_mixed_font(self, text_widget, en_font, cn_font):
        try:
            text_widget.tag_configure("en", font=en_font)
            text_widget.tag_configure("cn", font=cn_font)
        except Exception:
            pass
        try:
            pending = {"id": None}

            def apply_tags():
                if not self._ui_ready:
                    return None
                state = None
                changed_state = False
                try:
                    state = text_widget.cget("state")
                    if state == "disabled":
                        text_widget.config(state="normal")
                        changed_state = True
                    try:
                        start = text_widget.index("@0,0")
                        end = text_widget.index(
                            "@%d,%d" % (
                                max(text_widget.winfo_width(),
                                    1), max(text_widget.winfo_height(), 1),
                            )
                        )
                        end = text_widget.index(f"{end} + 30 lines")
                    except Exception:
                        start, end = "1.0", "end"
                    text_widget.tag_remove("en", start, end)
                    text_widget.tag_remove("cn", start, end)
                    content = text_widget.get(start, end)
                    if content:
                        text_widget.tag_add("en", start, end)
                        base_line = int(start.split(".")[0])
                        base_col = int(start.split(".")[1])
                        line_starts = [0] + [
                            index + 1 for index, char in enumerate(content)
                            if char == "\n"
                        ]

                        def to_index(offset):
                            line_index = bisect_right(line_starts, offset) - 1
                            column = (
                                base_col +
                                offset if line_index == 0 else offset -
                                line_starts[line_index]
                            )
                            return f"{base_line + line_index}.{column}"

                        for match in CJK_PATTERN.finditer(content):
                            text_widget.tag_add(
                                "cn", to_index(match.start()),
                                to_index(match.end()),
                            )
                except Exception:
                    pass
                finally:
                    if changed_state and state is not None:
                        try:
                            text_widget.config(state=state)
                        except Exception:
                            pass

            def schedule_apply(event=None):
                if not self._ui_ready:
                    return None
                elif pending["id"] is not None:
                    try:
                        text_widget.after_cancel(pending["id"])
                    except Exception:
                        pass

                def run():
                    pending["id"] = None
                    apply_tags()

                pending["id"] = text_widget.after(120, run)

            self.mixed_font_apply[text_widget] = apply_tags
            text_widget.bind("<<Modified>>", schedule_apply, add="+")
            text_widget.bind("<Configure>", schedule_apply, add="+")
            text_widget.bind("<MouseWheel>", schedule_apply, add="+")
        except Exception:
            self.logger.exception("_attach_mixed_font failed")
            return None

    def _attach_mixed_font_to_entry(self, entry_widget, en_font):
        try:
            if en_font is not None:
                entry_widget.configure(font=en_font)
        except Exception:
            pass
        return None

    def _show_text_preview(self, content):
        state = None
        changed_state = False
        try:
            display_content = self._wrap_preview_text_lines(content)
            state = self.preview_text.cget("state")
            if state == "disabled":
                self.preview_text.config(state="normal")
                changed_state = True
            self.preview_text.delete("1.0", "end")
            if display_content:
                self.preview_text.insert("1.0", display_content)
            else:
                self.preview_text.insert("1.0", "Empty file")
            self.preview_text.see("1.0")
            apply_func = self.mixed_font_apply.get(self.preview_text)
            if callable(apply_func):
                try:
                    apply_func()
                except Exception:
                    self.logger.exception(
                        "apply mixed font in show_text_preview failed"
                    )
            return None
        except Exception:
            self.logger.exception("show text preview error")
            return None
        finally:
            if changed_state and state is not None:
                try:
                    self.preview_text.config(state=state)
                except Exception:
                    pass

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
            return "utf-8"
        except Exception:
            self.logger.exception("detect encoding failed")
            return "utf-8"

    @staticmethod
    def _format_daily_text_preview(file_path, content):
        try:
            if not DAILY_TEXT_FILENAME_PATTERN.fullmatch(
                os.path.basename(file_path)
            ):
                return content
            matches = []
            for match in DAILY_TEXT_TIMESTAMP_PATTERN.finditer(content):
                start = match.start()
                if (
                    start == 0 or content[max(0, start - 2):start] == "\n\n"
                    or content[max(0, start - 4):start] == "\r\n\r\n"
                ):
                    matches.append(match)
            if len(matches) < 2:
                return content
            entries = []
            for index, match in enumerate(matches):
                end = (
                    matches[index + 1].start() if index +
                    1 < len(matches) else len(content)
                )
                entries.append(content[match.start():end])
            prefix = content[:matches[0].start()]
            if prefix:
                entries[0] = prefix + entries[0]
            return "".join(reversed(entries))
        except Exception:
            return content

    @staticmethod
    def _truncate_preview_text(content):
        try:
            if not content:
                return content
            total_chars = len(content)
            total_lines = content.count("\n") + (
                0 if content.endswith("\n") else 1
            )
            shown = content[:MAX_TEXT_PREVIEW_CHARS]
            shown_lines = shown.splitlines(keepends=True)
            if len(shown_lines) > MAX_TEXT_PREVIEW_LINES:
                shown = "".join(shown_lines[:MAX_TEXT_PREVIEW_LINES])
            if len(shown) == total_chars:
                return content
            notice = (
                "\n\n[Preview truncated: showing at most "
                f"{MAX_TEXT_PREVIEW_CHARS:,} characters "
                f"and {MAX_TEXT_PREVIEW_LINES:,} lines. This file has "
                f"{total_chars:,} characters and {total_lines:,} lines. "
                "Open the file outside QuanLog to view the full content.]"
            )
            return shown + notice
        except Exception:
            return content[:MAX_TEXT_PREVIEW_CHARS]

    @staticmethod
    def _wrap_preview_text_lines(
        content, width=MAX_TEXT_PREVIEW_LINE_WIDTH, start_column=0
    ):
        try:
            if not content or width <= 0:
                return content
            column = max(0, int(start_column))
            wrapped = []
            for line in content.splitlines(keepends=True):
                body = line.rstrip("\r\n")
                ending = line[len(body):]
                remaining = body
                while remaining:
                    space = width - column
                    if space <= 0:
                        wrapped.append("\n")
                        column = 0
                        space = width
                    chunk = remaining[:space]
                    wrapped.append(chunk)
                    remaining = remaining[space:]
                    column += len(chunk)
                    if remaining:
                        wrapped.append("\n")
                        column = 0
                wrapped.append(ending)
                if ending:
                    column = 0
            return "".join(wrapped)
        except Exception:
            return content

    def _read_preview_text_content(self, file_path):
        file_size = self._get_file_size(file_path)
        if file_size > MAX_PREVIEW_SIZE_BYTES:
            return (
                "File is too large to preview "
                f"({round(file_size / (1024 * 1024), 2)} MB). "
                f"Maximum preview size is {MAX_PREVIEW_SIZE_MB} MB."
            )
        detected = self._detect_encoding(file_path)
        encodings = []
        seen = set()
        for enc in [detected] + list(ENCODINGS):
            if not enc:
                continue
            key = enc.lower().replace("_", "-")
            if key in seen:
                continue
            seen.add(key)
            encodings.append(enc)
        content = None
        for enc in encodings:
            try:
                with open(file_path, "r", encoding=enc) as file:
                    content = file.read()
                break
            except (UnicodeDecodeError, LookupError):
                continue
        if content is None:
            with open(
                file_path, "r", encoding="utf-8", errors="replace"
            ) as file:
                content = file.read()
        if content.startswith("\ufeff"):
            content = content[1:]
        content = self._format_daily_text_preview(file_path, content)
        return self._truncate_preview_text(content)

    def _load_text_preview(self, file_path):
        self._load_text_like_preview(
            file_path, self._update_text_preview, "load text preview error"
        )

    def _load_markdown_preview(self, file_path):
        self._load_text_like_preview(
            file_path, self._update_markdown_preview,
            "load markdown preview error",
        )

    def _load_text_like_preview(
        self, file_path, update_callback, error_message
    ):
        try:
            if not os.path.isfile(file_path):
                return None
            with self.preview_lock:
                self.current_previewed_file = file_path
                try:
                    self.current_previewed_mtime = os.path.getmtime(file_path)
                except Exception:
                    self.current_previewed_mtime = None
            content = self._read_preview_text_content(file_path)
            self.root.after(0, update_callback, content, file_path)
            return None
        except Exception:
            self.logger.exception(error_message)
            try:
                self.root.after(
                    0, self._update_text_preview,
                    f"Failed to load text: {os.path.basename(file_path)}",
                    file_path,
                )
            except Exception:
                pass
            return None

    def _update_text_preview(self, content, file_path):
        self._update_text_like_preview(
            content, file_path, self._show_text_preview,
            "_update_text_preview failed",
        )

    def _update_markdown_preview(self, content, file_path):
        self._update_text_like_preview(
            content, file_path, self._show_markdown_preview,
            "_update_markdown_preview failed",
        )

    def _update_text_like_preview(
        self, content, file_path, render_callback, error_message
    ):
        try:
            with self.preview_lock:
                current = self.current_previewed_file
            if file_path == current:
                if not os.path.exists(file_path):
                    self._clear_preview()
                    return None
                try:
                    self.text_view.tkraise()
                except Exception:
                    pass
                render_callback(content)
                return None
            return None
        except Exception:
            self.logger.exception(error_message)
            return None

    def _md_ensure_styles(self):
        if getattr(self, "_markdown_styles_ready", False):
            return None
        try:
            families = set(tkfont.families(self.root))
        except Exception:
            families = set()
        if sys.platform == "win32":
            body_candidates = (
                "Microsoft YaHei UI", "Microsoft YaHei", "SimSun", "Segoe UI",
            )
            code_candidates = ("Consolas", "Courier New")
        elif sys.platform == "darwin":
            body_candidates = ("PingFang SC", "Helvetica Neue")
            code_candidates = ("Menlo", "Monaco")
        else:
            body_candidates = ("Noto Sans CJK SC", "DejaVu Sans", "Arial")
            code_candidates = ("DejaVu Sans Mono", "Liberation Mono")
        self._md_body_family = next(
            (family for family in body_candidates if family in families),
            body_candidates[0],
        )
        self._md_code_family = next(
            (family for family in code_candidates if family in families),
            code_candidates[0],
        )
        self._md_body_size = 13
        self._md_code_size = 11
        self._md_heading_sizes = {1: 24, 2: 20, 3: 17, 4: 15, 5: 14, 6: 13}
        self._md_body_font = tkfont.Font(
            family=self._md_body_family, size=self._md_body_size
        )
        self._md_body_bold_font = tkfont.Font(
            family=self._md_body_family, size=self._md_body_size, weight="bold"
        )
        self._md_font_cache = {}
        self._md_fonts = []
        self._md_block_tag_cache = {}
        self._md_tag_counter = 0
        self._md_link_tags = {}
        self._md_list_stack = []
        self._md_quote_depth = 0
        self._md_list_step = max(1, ui_px(22))
        self._md_quote_step = max(1, ui_px(16))
        self._md_quote_bg = "#f4f5f7"
        self._md_code_bg = "#f6f8fa"
        self._md_inline_code_bg = "#eef1f4"
        self._md_marker_fg = "#57606a"
        self._md_link_fg = "#0b57d0"
        self._md_hr_fg = "#c9ced6"
        self._md_inline_code_tag = "md_inline_code_bg"
        self.preview_text.tag_configure(
            self._md_inline_code_tag, background=self._md_inline_code_bg
        )
        self._md_marker_tag = "md_marker"
        self.preview_text.tag_configure(
            self._md_marker_tag, foreground=self._md_marker_fg
        )
        self._md_strike_tag = "md_strike"
        self.preview_text.tag_configure(self._md_strike_tag, overstrike=1)
        self._md_hr_tag = "md_hr"
        self.preview_text.tag_configure(
            self._md_hr_tag, foreground=self._md_hr_fg
        )
        try:
            self._md_parser = MarkdownIt("commonmark").enable([
                "table", "strikethrough"
            ])
        except Exception:
            self._md_parser = MarkdownIt("commonmark")
        self._md_raise_semantic_tags()
        self._markdown_styles_ready = True
        return None

    def _md_raise_semantic_tags(self):
        tags = [
            getattr(self, "_md_inline_code_tag", None),
            getattr(self, "_md_marker_tag", None),
            getattr(self, "_md_strike_tag", None),
            getattr(self, "_md_hr_tag", None),
        ]
        tags.extend(list(getattr(self, "_md_link_tags", {}).values()))
        for tag in tags:
            if tag:
                try:
                    self.preview_text.tag_raise(tag)
                except Exception:
                    pass
        return None

    def _md_font_tag(self, size, bold=False, italic=False, code=False):
        self._md_ensure_styles()
        family = self._md_code_family if code else self._md_body_family
        key = (family, int(size), bool(bold), bool(italic))
        tag = self._md_font_cache.get(key)
        if tag:
            return tag
        self._md_tag_counter += 1
        tag = f"md_font_{self._md_tag_counter}"
        font = tkfont.Font(
            family=family, size=int(size), weight="bold" if bold else "normal",
            slant="italic" if italic else "roman",
        )
        self._md_fonts.append(font)
        self.preview_text.tag_configure(tag, font=font)
        try:
            self.preview_text.tag_raise(tag)
        except Exception:
            pass
        self._md_font_cache[key] = tag
        return tag

    def _md_block_tag(self, lmargin1, lmargin2, background=None, tabs=None):
        self._md_ensure_styles()
        tab_key = tuple(tabs) if tabs else None
        key = (int(lmargin1), int(lmargin2), background, tab_key)
        tag = self._md_block_tag_cache.get(key)
        if tag:
            return tag
        self._md_tag_counter += 1
        tag = f"md_block_{self._md_tag_counter}"
        options = {"lmargin1": int(lmargin1), "lmargin2": int(lmargin2)}
        if background:
            options["background"] = background
        if tab_key:
            options["tabs"] = tab_key
        self.preview_text.tag_configure(tag, **options)
        self._md_block_tag_cache[key] = tag
        self._md_raise_semantic_tags()
        return tag

    def _md_prepare_block(self, background=None, tabs=None):
        self._md_ensure_styles()
        quote_px = self._md_quote_depth * self._md_quote_step
        prefix = ""
        marker_indent = quote_px
        text_indent = quote_px
        if self._md_list_stack:
            context = self._md_list_stack[-1]
            level = len(self._md_list_stack) - 1
            marker_indent = quote_px + level * self._md_list_step
            prefix_px = context.get("item_prefix_px", 0)
            text_indent = marker_indent + prefix_px
            if context.get("item_first"):
                prefix = context.get("item_prefix") or ""
                context["item_first"] = False
        lmargin1 = marker_indent if prefix else text_indent
        lmargin2 = text_indent
        start = self.preview_text.index("end-1c")
        if prefix:
            self.preview_text.insert(
                "end-1c", prefix,
                (self._md_font_tag(self._md_body_size), self._md_marker_tag),
            )
            try:
                self.preview_text.tag_raise(self._md_marker_tag)
            except Exception:
                pass
        if background is None and self._md_quote_depth > 0:
            background = self._md_quote_bg
        block_tag = self._md_block_tag(lmargin1, lmargin2, background, tabs)
        return start, block_tag

    def _md_end_block(self, start, block_tag):
        end = self.preview_text.index("end-1c")
        if start != end:
            self.preview_text.tag_add(block_tag, start, end)
        self.preview_text.insert("end-1c", "\n")
        if not self._md_list_stack and self._md_quote_depth == 0:
            self.preview_text.insert("end-1c", "\n")
        return None

    def _md_append_gap(self):
        try:
            if self.preview_text.index("end-1c") != "1.0":
                self.preview_text.insert("end-1c", "\n")
        except Exception:
            pass
        return None

    def _md_insert_with_tags(self, text, font_tag, links, strike, extra=None):
        if not text:
            return None
        start = self.preview_text.index("end-1c")
        try:
            start_column = int(start.rsplit(".", 1)[1])
        except Exception:
            start_column = 0
        text = self._wrap_preview_text_lines(text, start_column=start_column)
        self.preview_text.insert("end-1c", text, (font_tag, ))
        end = self.preview_text.index("end-1c")
        for tag in links or ():
            if tag:
                self.preview_text.tag_add(tag, start, end)
        if strike:
            self.preview_text.tag_add(self._md_strike_tag, start, end)
        for tag in extra or ():
            if tag:
                self.preview_text.tag_add(tag, start, end)
        return None

    def _md_insert_text(
        self, text, heading_level, bold, italic, links, strike
    ):
        if not text:
            return None
        if heading_level:
            size = self._md_heading_sizes.get(
                heading_level, self._md_body_size
            )
            bold = True
        else:
            size = self._md_body_size
        self._md_insert_with_tags(
            text, self._md_font_tag(size, bold=bold, italic=italic), links,
            strike,
        )
        return None

    def _md_get_link_tag(self, href):
        if not href:
            return None
        if href in self._md_link_tags:
            return self._md_link_tags[href]
        self._md_tag_counter += 1
        tag = f"md_link_{self._md_tag_counter}"
        self.preview_text.tag_configure(
            tag, foreground=self._md_link_fg, underline=1
        )
        self._md_link_tags[href] = tag
        try:
            self.preview_text.tag_raise(tag)
        except Exception:
            pass

        def open_link(event=None, url=href):
            try:
                if re.match(r"^(https?|mailto|ftp):", url, re.I):
                    webbrowser.open(url)
                elif url.lower().startswith("file:"):
                    path = url[5:].lstrip("/").replace("/", os.sep)
                    if os.path.isfile(path):
                        self.thread_pool.submit(
                            self._open_with_default_app, path
                        )
                elif not url.startswith("#"):
                    base = os.path.dirname(self.current_previewed_file or "")
                    path = os.path.normpath(
                        os.path.join(base,
                                     url.split("#")[0])
                    )
                    if os.path.isfile(path):
                        self.thread_pool.submit(
                            self._open_with_default_app, path
                        )
            except Exception:
                pass
            return "break"

        self.preview_text.tag_bind(tag, "<Button-1>", open_link)
        return tag

    def _md_inline_plain_text(self, children):
        parts = []
        try:
            for token in children or []:
                token_type = token.type
                if token_type in ("text", "code_inline"):
                    parts.append(token.content or "")
                elif token_type in ("softbreak", "hardbreak"):
                    parts.append(" ")
                elif token_type == "image":
                    parts.append(
                        token.content
                        or os.path.basename(token.attrGet("src") or "")
                    )
                elif getattr(token, "children", None):
                    parts.append(self._md_inline_plain_text(token.children))
                elif token_type != "html_inline" and getattr(
                    token, "content", ""
                ):
                    parts.append(token.content)
        except Exception:
            pass
        return "".join(parts)

    def _md_insert_inline(self, children, heading_level=0, force_bold=False):
        try:
            if not children:
                return None
            strong = 0
            em = 0
            strike = 0
            links = []
            for token in children:
                token_type = token.type
                if token_type == "text":
                    self._md_insert_text(
                        token.content, heading_level, strong > 0 or force_bold,
                        em > 0, links, strike > 0,
                    )
                elif token_type == "code_inline":
                    self._md_insert_with_tags(
                        token.content,
                        self._md_font_tag(self._md_code_size, code=True),
                        links, strike > 0, (self._md_inline_code_tag, ),
                    )
                    try:
                        self.preview_text.tag_raise(self._md_inline_code_tag)
                    except Exception:
                        pass
                elif token_type in ("softbreak", "hardbreak"):
                    self.preview_text.insert("end-1c", "\n")
                elif token_type == "strong_open":
                    strong += 1
                elif token_type == "strong_close":
                    strong = max(0, strong - 1)
                elif token_type == "em_open":
                    em += 1
                elif token_type == "em_close":
                    em = max(0, em - 1)
                elif token_type == "s_open":
                    strike += 1
                elif token_type == "s_close":
                    strike = max(0, strike - 1)
                elif token_type == "link_open":
                    links.append(
                        self._md_get_link_tag(token.attrGet("href") or "")
                    )
                elif token_type == "link_close":
                    if links:
                        links.pop()
                elif token_type == "image":
                    src = token.attrGet("src") or ""
                    alt = token.content or ""
                    if not alt and token.children:
                        alt = self._md_inline_plain_text(token.children)
                    label = alt or os.path.basename(src) or "image"
                    self._md_insert_text(
                        f"[图片: {label}]", heading_level, strong > 0
                        or force_bold, True, links, strike > 0,
                    )
                elif token_type == "html_inline":
                    if (token.content or
                        "").strip().lower() in ("<br>", "<br/>", "<br />",
                                                ):
                        self.preview_text.insert("end-1c", "\n")
                elif getattr(token, "children", None):
                    self._md_insert_inline(
                        token.children, heading_level, force_bold
                    )
                elif getattr(token, "content", ""):
                    self._md_insert_text(
                        token.content, heading_level, strong > 0 or force_bold,
                        em > 0, links, strike > 0,
                    )
        except Exception:
            self.logger.exception("render markdown inline failed")
        return None

    def _md_render_table(self, tokens, start_index):
        i = start_index + 1
        rows = []
        current = None
        header = False
        while i < len(tokens):
            token = tokens[i]
            token_type = token.type
            if token_type == "table_close":
                i += 1
                break
            if token_type == "thead_open":
                header = True
                i += 1
            elif token_type == "thead_close":
                header = False
                i += 1
            elif token_type == "tr_open":
                current = {"header": header, "cells": []}
                i += 1
            elif token_type == "tr_close":
                if current is not None:
                    rows.append(current)
                current = None
                i += 1
            elif token_type in ("th_open", "td_open"):
                children = []
                if i + 1 < len(tokens) and tokens[i + 1].type == "inline":
                    children = tokens[i + 1].children or []
                    i += 3
                else:
                    i += 1
                if current is not None:
                    current["cells"].append(children)
                continue
            else:
                i += 1
        if rows:
            column_count = max(len(row["cells"]) for row in rows)
            widths = [0] * column_count
            for row in rows:
                font = (
                    self._md_body_bold_font
                    if row["header"] else self._md_body_font
                )
                for column, cell in enumerate(row["cells"]):
                    widths[column] = max(
                        widths[column],
                        font.measure(self._md_inline_plain_text(cell)),
                    )
            padding = max(1, ui_px(10))
            widths = [width + padding * 2 for width in widths]
            stops = []
            total = 0
            for width in widths[:-1]:
                total += width
                stops.append(total)
            start, block_tag = self._md_prepare_block(
                tabs=tuple(stops) if stops else None
            )
            for row_index, row in enumerate(rows):
                cells = row["cells"]
                for cell_index, cell in enumerate(cells):
                    self._md_insert_inline(cell, 0, row["header"])
                    if cell_index < len(cells) - 1:
                        self.preview_text.insert("end-1c", "\t")
                if row_index < len(rows) - 1:
                    self.preview_text.insert("end-1c", "\n")
            self._md_end_block(start, block_tag)
        return i

    def _md_render_tokens(self, tokens):
        self._md_list_stack = []
        self._md_quote_depth = 0
        i = 0
        total = len(tokens)
        while i < total:
            token = tokens[i]
            token_type = token.type
            if token_type == "paragraph_open":
                start, block_tag = self._md_prepare_block()
                inline = tokens[i + 1] if i + 1 < total else None
                if inline is not None and inline.type == "inline":
                    self._md_insert_inline(inline.children or [], 0)
                self._md_end_block(start, block_tag)
                i += 3
            elif token_type == "heading_open":
                level = int(token.tag[1:]) if token.tag[1:].isdigit() else 1
                start, block_tag = self._md_prepare_block()
                inline = tokens[i + 1] if i + 1 < total else None
                if inline is not None and inline.type == "inline":
                    self._md_insert_inline(inline.children or [], level)
                self._md_end_block(start, block_tag)
                i += 3
            elif token_type == "bullet_list_open":
                self._md_list_stack.append({
                    "kind": "bullet",
                    "next": 0,
                    "item_prefix": None,
                    "item_prefix_px": 0,
                    "item_first": False,
                })
                i += 1
            elif token_type == "ordered_list_open":
                start_number = token.attrGet("start") or 1
                try:
                    start_number = int(start_number)
                except Exception:
                    start_number = 1
                self._md_list_stack.append({
                    "kind": "ordered",
                    "next": start_number - 1,
                    "item_prefix": None,
                    "item_prefix_px": 0,
                    "item_first": False,
                })
                i += 1
            elif token_type == "list_item_open":
                if self._md_list_stack:
                    context = self._md_list_stack[-1]
                    context["next"] = context.get("next", 0) + 1
                    if context.get("kind") == "ordered":
                        prefix = f"{context['next']}. "
                    else:
                        markers = ("•", "◦", "▪")
                        prefix = (
                            markers[(len(self._md_list_stack) - 1) %
                                    len(markers)] + " "
                        )
                    context["item_prefix"] = prefix
                    context["item_prefix_px"] = self._md_body_font.measure(
                        prefix
                    )
                    context["item_first"] = True
                i += 1
            elif token_type == "list_item_close":
                i += 1
            elif token_type in ("bullet_list_close", "ordered_list_close"):
                if self._md_list_stack:
                    self._md_list_stack.pop()
                if not self._md_list_stack and self._md_quote_depth == 0:
                    self._md_append_gap()
                i += 1
            elif token_type == "blockquote_open":
                self._md_quote_depth += 1
                i += 1
            elif token_type == "blockquote_close":
                self._md_quote_depth = max(0, self._md_quote_depth - 1)
                if self._md_quote_depth == 0 and not self._md_list_stack:
                    self._md_append_gap()
                i += 1
            elif token_type in ("fence", "code_block"):
                start, block_tag = self._md_prepare_block(
                    background=self._md_code_bg
                )
                code = token.content or ""
                if code.endswith("\n"):
                    code = code[:-1]
                if code:
                    try:
                        code_column = int(
                            self.preview_text.index("end-1c").rsplit(".", 1)[1]
                        )
                    except Exception:
                        code_column = 0
                    code = self._wrap_preview_text_lines(
                        code, start_column=code_column
                    )
                    self.preview_text.insert(
                        "end-1c", code,
                        (self._md_font_tag(self._md_code_size, code=True), ),
                    )
                self._md_end_block(start, block_tag)
                i += 1
            elif token_type == "hr":
                start, block_tag = self._md_prepare_block()
                dash_count = 30
                try:
                    width = self.preview_text.winfo_width()
                    if width > 1:
                        try:
                            margin1 = self.preview_text.tag_cget(
                                block_tag, "lmargin1"
                            )
                            margin2 = self.preview_text.tag_cget(
                                block_tag, "lmargin2"
                            )
                            margin = max(
                                int(float(margin1 or 0)),
                                int(float(margin2 or 0)),
                            )
                        except Exception:
                            margin = 0
                        char_width = max(1, self._md_body_font.measure("─"))
                        dash_count = max(
                            4, int((width - margin - ui_px(16)) / char_width)
                        )
                except Exception:
                    dash_count = 30
                self.preview_text.insert(
                    "end-1c", "─" * dash_count,
                    (self._md_font_tag(self._md_body_size), self._md_hr_tag),
                )
                self._md_end_block(start, block_tag)
                i += 1
            elif token_type == "table_open":
                i = self._md_render_table(tokens, i)
            elif token_type == "html_block":
                text = re.sub(r"<[^>]+>", "", token.content or "").strip()
                if text:
                    start, block_tag = self._md_prepare_block()
                    self._md_insert_text(text, 0, False, False, [], False)
                    self._md_end_block(start, block_tag)
                i += 1
            elif token_type == "inline":
                start, block_tag = self._md_prepare_block()
                self._md_insert_inline(token.children or [], 0)
                self._md_end_block(start, block_tag)
                i += 1
            else:
                i += 1
        return None

    def _md_clear_transient_tags(self):
        tags = set(self._md_block_tag_cache.values())
        tags.update(self._md_link_tags.values())
        for tag in tags:
            try:
                self.preview_text.tag_delete(tag)
            except Exception:
                pass
        self._md_block_tag_cache.clear()
        self._md_link_tags.clear()
        return None

    def _show_markdown_preview(self, content):
        state = None
        changed_state = False
        try:
            state = self.preview_text.cget("state")
            if state == "disabled":
                self.preview_text.config(state="normal")
                changed_state = True
            self.preview_text.delete("1.0", "end")
            self._md_ensure_styles()
            self._md_clear_transient_tags()
            if not content:
                self.preview_text.insert(
                    "1.0", "Empty file",
                    (self._md_font_tag(self._md_body_size), ),
                )
            else:
                try:
                    tokens = self._md_parser.parse(content)
                    self._md_render_tokens(tokens)
                except Exception:
                    self.logger.exception("markdown render failed")
                    self.preview_text.delete("1.0", "end")
                    self.preview_text.insert(
                        "1.0", self._wrap_preview_text_lines(content),
                        (self._md_font_tag(self._md_body_size), ),
                    )
            self.preview_text.see("1.0")
            return None
        except Exception:
            self.logger.exception("show markdown preview error")
            return None
        finally:
            if changed_state and state is not None:
                try:
                    self.preview_text.config(state=state)
                except Exception:
                    pass

    @staticmethod
    def _get_file_size(file_path):
        try:
            return os.path.getsize(file_path)
        except Exception:
            return 0

    @staticmethod
    def _get_file_metadata(file_path):
        size_kb = round(os.path.getsize(file_path) / 1024, 2)
        modified = datetime.fromtimestamp(os.path.getmtime(file_path)
                                          ).strftime("%Y-%m-%d %H:%M:%S")
        return size_kb, modified

    def _format_file_info(self, file_path):
        size_kb, modified = self._get_file_metadata(file_path)
        return (
            f"File: {os.path.basename(file_path)}\n\n"
            f"Path:\n{file_path}\n\n"
            f"Size: {size_kb} KB\n\nModified: {modified}\n"
        )

    def _show_file_info(self, file_path):
        try:
            content = self._format_file_info(file_path)
            with self.preview_lock:
                self.current_previewed_file = file_path
                try:
                    self.current_previewed_mtime = os.path.getmtime(file_path)
                except Exception:
                    self.current_previewed_mtime = None
            self.root.after(0, self._update_text_preview, content, file_path)
        except Exception:
            self.logger.exception("_show_file_info failed")
            return None

    def _get_preview_max_size(self, min_width=480, min_height=480):
        try:
            width = self.media_view.winfo_width()
            height = self.media_view.winfo_height()
            if width <= 1:
                width = ui_px(min_width)
            if height <= 1:
                height = ui_px(min_height)
            return (max(1, int(width)), max(1, int(height)))
        except Exception:
            return (ui_px(min_width), ui_px(min_height))

    def _get_scaled_preview_max_size(self, factor=None):
        try:
            base_media = getattr(self, "_media_view_base_size", None)
            if base_media and base_media[0] > 1 and base_media[1] > 1:
                if factor is None:
                    factor = (
                        self._window_scale_factor
                        if self._window_scale_factor else 1.0
                    )
                return (
                    max(1, int(round(base_media[0] * factor))),
                    max(1, int(round(base_media[1] * factor))),
                )
        except Exception:
            pass
        return self._get_preview_max_size(480, 480)

    def _refresh_image_preview_for_scale(self, factor=None):
        try:
            with self.preview_lock:
                file_path = self.current_previewed_file
            if not file_path or not os.path.isfile(file_path):
                return None
            if (
                os.path.splitext(file_path)[-1].lower()
                not in FILE_TYPES["image"]
            ):
                return None
            self._image_preview_max_size = self._get_scaled_preview_max_size(
                factor
            )
            self._enqueue_preview(file_path, "image")
            return None
        except Exception:
            self.logger.exception("refresh image preview for scale failed")
            return None

    def _resume_video_after_scale(self):
        try:
            if (
                not self._video_display_suspended
                and self._pending_video_max_size is None
            ):
                return None
            self._video_display_suspended = False
            target = self._pending_video_max_size
            self._pending_video_max_size = None
            if target:
                with self.state_lock:
                    if self.current_playing_video:
                        self.video_max_size = target
            if (
                self._video_frame_slot is not None
                and not self._video_render_scheduled
            ):
                self._video_render_scheduled = True
                self.root.after(0, self._drain_video_frame)
            return None
        except Exception:
            self.logger.exception("resume video after scale failed")
            return None

    def _load_image_preview(self, file_path):
        try:
            with self.preview_lock:
                self.current_previewed_file = file_path
                try:
                    self.current_previewed_mtime = os.path.getmtime(file_path)
                except Exception:
                    self.current_previewed_mtime = None
            file_size = self._get_file_size(file_path)
            if file_size > MAX_PREVIEW_SIZE_BYTES:
                message = (
                    "Image is too large to preview "
                    f"({round(file_size / (1024 * 1024), 2)} MB). "
                    f"Maximum preview size is {MAX_PREVIEW_SIZE_MB} MB."
                )
                self.root.after(
                    0, self._update_text_preview, message, file_path
                )
                return None
            max_width, max_height = getattr(
                self, "_image_preview_max_size", (ui_px(480), ui_px(480))
            )
            with Image.open(file_path) as source:
                source.load()
                width, height = source.size
                if width <= 0 or height <= 0:
                    raise ValueError("Invalid image size")
                if source.mode in ("RGBA", "LA") or (
                    source.mode == "P" and "transparency" in source.info
                ):
                    img = source.convert("RGBA")
                else:
                    img = source.convert("RGB")
                scale = min(max_width / width, max_height / height, 1)
                new_size = (
                    max(1, int(width * scale)), max(1, int(height * scale)),
                )
                if new_size != img.size:
                    img = img.resize(new_size, Image.Resampling.LANCZOS)
            self.root.after(
                0,
                lambda image=img: self._update_image_preview(image, file_path),
            )
            return None
        except Exception:
            self.logger.exception("load image error")
            self.root.after(
                0, lambda: self._update_text_preview(
                    f"Failed to load image: {os.path.basename(file_path)}",
                    file_path,
                ),
            )
            return None

    def _update_image_preview(self, img, file_path):
        try:
            with self.preview_lock:
                if self.current_previewed_file != file_path:
                    return None
            if not os.path.exists(file_path):
                self._clear_preview()
                return None
            label = getattr(self, "preview_media_label", None)
            if label:
                tk_image = ImageTk.PhotoImage(img)
                label.config(image=tk_image, text="")
                label.image = tk_image
            return None
        except Exception:
            self.logger.exception("update image error")
            return None

    def _stop_video(self):
        with self.state_lock:
            self.stop_video_flag = True
            self.is_playing_video = False
            self.current_playing_video = None
            self.video_paused = False
            self.video_max_size = None
            self.video_position_ms = 0
            self.video_has_started = False
            self.video_resume_event.set()
        self._stop_audio()
        self._clear_media_display()
        self._video_frame_slot = None
        try:
            cv2.destroyAllWindows()
        except Exception:
            return None

    def _prepare_video_preview(self):
        try:
            self._clear_media_display()
            self.media_view.tkraise()
        except Exception:
            self.logger.exception("prepare video preview failed")
        with self.preview_lock:
            self.current_previewed_file = None
            self.current_previewed_mtime = None

    def _play_video(self, file_path):
        max_width, max_height = self._get_preview_max_size(480, 360)
        self._stop_audio()
        with self.state_lock:
            self.stop_video_flag = False
            self.current_playing_video = file_path
            self.video_paused = True
            self.video_max_size = (max_width, max_height)
            self.video_position_ms = 0
            self.video_has_started = False
            self.video_resume_event.clear()
        try:
            threading.Thread(
                target=self._video_worker,
                args=(file_path, max_width, max_height), daemon=True,
            ).start()
        except Exception:
            self.logger.exception("play video thread start failed")
            with self.state_lock:
                if self.current_playing_video == file_path:
                    self.current_playing_video = None
                    self.is_playing_video = False
                    self.stop_video_flag = True
                    self.video_max_size = None
                    self.video_position_ms = 0
                    self.video_has_started = False
                    self.video_resume_event.set()
            return None
        # Audio extraction reads and decodes the whole video, so start it only
        # when the user actually plays the video, not when it is first clicked.
        return None

    def _toggle_video_playback(self, event=None):
        try:
            with self.state_lock:
                if not self.current_playing_video:
                    return None
                self.video_paused = not self.video_paused
                paused = self.video_paused
                if paused:
                    self.video_resume_event.clear()
                else:
                    self.video_resume_event.set()
                playing_path = self.current_playing_video
                filename = os.path.basename(self.current_playing_video)
                started_before = self.video_has_started
                if not paused:
                    self.video_has_started = True
                position_ms = self.video_position_ms
            if paused:
                self._audio_pause()
                self.log_queue.put(f"Paused: {filename}")
            else:
                with self.audio_lock:
                    audio_ready = self.audio_ready
                    extraction_requested = (
                        self._audio_requested_generation ==
                        self.audio_generation
                    )
                if not audio_ready and not extraction_requested:
                    self._start_audio_extraction(playing_path)
                self._audio_play_from_position(position_ms)
                self.log_queue.put(
                    f"Resumed: {filename}"
                    if started_before else f"Playing: {filename}"
                )
        except Exception:
            self.logger.exception("toggle video playback failed")
        return None

    def _audio_command_worker(self):
        while True:
            item = self._audio_command_queue.get()
            if item is None:
                return None
            command, done, result = item
            try:
                result["value"] = self._mci_command_direct(command)
            except Exception as exc:
                result["error"] = exc
            finally:
                done.set()

    def _mci_command_direct(self, command):
        if sys.platform != "win32":
            return None
        try:
            buffer = ctypes.create_unicode_buffer(512)
            result = ctypes.windll.winmm.mciSendStringW(
                command, buffer, 511, 0
            )
            if result != 0:
                self.logger.debug(
                    f"audio command failed ({result}): {command}"
                )
                return None
            return buffer.value
        except Exception:
            self.logger.debug("audio command exception", exc_info=True)
            return None

    def _mci_command(self, command):
        if sys.platform != "win32":
            return None
        worker = getattr(self, "_audio_command_thread", None)
        if (
            worker is None or not worker.is_alive()
            or threading.current_thread() is worker
        ):
            return self._mci_command_direct(command)
        done = threading.Event()
        result = {}
        self._audio_command_queue.put((command, done, result))
        done.wait()
        if "error" in result:
            raise result["error"]
        return result.get("value")

    def _close_audio_locked(self):
        temp_path = self.audio_temp_path
        self.audio_temp_path = None
        if self.audio_ready:
            self._mci_command(f"stop {self.audio_alias}")
            self._mci_command(f"close {self.audio_alias}")
        self.audio_ready = False
        self.audio_started = False
        self.audio_playing = False
        if temp_path:
            _remove_file_silently(temp_path)
        return None

    def _stop_audio(self):
        with self.audio_lock:
            self.audio_generation += 1
            self._audio_requested_generation = None
            self._close_audio_locked()
        return None

    def _start_audio_extraction(self, file_path):
        if sys.platform != "win32":
            return None
        with self.audio_lock:
            self.audio_generation += 1
            generation = self.audio_generation
            self._audio_requested_generation = generation
            self._close_audio_locked()
        try:
            threading.Thread(
                target=self._extract_video_audio, args=(file_path, generation),
                daemon=True,
            ).start()
        except Exception:
            self.logger.exception("start audio extraction failed")
        return None

    @staticmethod
    def _get_audio_source_path(file_path):

        def get_short_path(value):
            try:
                buffer = ctypes.create_unicode_buffer(1024)
                length = ctypes.windll.kernel32.GetShortPathNameW(
                    value, buffer, 1024
                )
                if 0 < length < 1024 and buffer.value.isascii():
                    return buffer.value
            except Exception:
                pass
            return None

        path = os.fspath(file_path)
        if sys.platform != "win32" or path.isascii():
            return path, None
        short_path = get_short_path(path)
        if short_path:
            return short_path, None
        temp_copy = None
        try:
            suffix = os.path.splitext(path)[1]
            target_dir = os.path.join(
                os.environ.get("SystemRoot", r"C:\Windows"), "Temp"
            )
            if not os.path.isdir(target_dir
                                 ) or not os.access(target_dir, os.W_OK):
                target_dir = tempfile.gettempdir()
            fd, temp_copy = tempfile.mkstemp(
                prefix="quanlog_source_", suffix=suffix, dir=target_dir
            )
            os.close(fd)
            try:
                os.remove(temp_copy)
                os.link(path, temp_copy)
            except Exception:
                shutil.copyfile(path, temp_copy)
            resolved = get_short_path(temp_copy) or temp_copy
            if resolved.isascii():
                return resolved, temp_copy
        except Exception:
            if temp_copy:
                _remove_file_silently(temp_copy)
            return path, None
        if temp_copy:
            _remove_file_silently(temp_copy)
        return path, None

    def _extract_video_audio(self, file_path, generation):
        cap = None
        temp_path = None
        source_path = file_path
        source_copy = None
        try:
            with self.audio_lock:
                if generation != self.audio_generation:
                    return None
            source_path, source_copy = self._get_audio_source_path(file_path)
            params = np.asarray([
                cv2.CAP_PROP_AUDIO_STREAM, 0, cv2.CAP_PROP_VIDEO_STREAM, -1,
                cv2.CAP_PROP_AUDIO_DATA_DEPTH, cv2.CV_16S,
            ])
            apis = ((cv2.CAP_MSMF, cv2.CAP_ANY) if sys.platform == "win32" else
                    (cv2.CAP_ANY, ))
            opened = False
            for api in apis:
                cap = cv2.VideoCapture()
                try:
                    if cap.open(source_path, api, params) and cap.isOpened():
                        opened = True
                        break
                except Exception:
                    pass
                try:
                    cap.release()
                except Exception:
                    pass
                cap = None
            if not opened or cap is None:
                return None
            base_index = int(cap.get(cv2.CAP_PROP_AUDIO_BASE_INDEX))
            channels = int(cap.get(cv2.CAP_PROP_AUDIO_TOTAL_CHANNELS))
            sample_rate = int(cap.get(cv2.CAP_PROP_AUDIO_SAMPLES_PER_SECOND))
            if channels <= 0 or sample_rate <= 0:
                return None
            fd, temp_path = tempfile.mkstemp(
                prefix="quanlog_audio_", suffix=".wav"
            )
            os.close(fd)
            wrote_samples = 0
            with wave.open(temp_path, "wb") as wav:
                wav.setnchannels(channels)
                wav.setsampwidth(2)
                wav.setframerate(sample_rate)
                while True:
                    with self.audio_lock:
                        if generation != self.audio_generation:
                            return None
                    if not cap.grab():
                        break
                    channel_data = []
                    for channel in range(channels):
                        empty = np.array([], dtype=np.int16)
                        try:
                            ok, data = cap.retrieve(
                                empty, base_index + channel
                            )
                        except Exception:
                            ok, data = False, empty
                        if not ok:
                            continue
                        array = np.asarray(data).reshape(-1)
                        if array.size:
                            channel_data.append(array)
                    if len(channel_data) != channels:
                        continue
                    count = min(array.size for array in channel_data)
                    if count <= 0:
                        continue
                    interleaved = (
                        np.stack([array[:count] for array in channel_data],
                                 axis=1).astype(np.int16).reshape(-1)
                    )
                    wav.writeframes(interleaved.tobytes())
                    wrote_samples += count
            if wrote_samples <= 0:
                return None
            with self.audio_lock:
                if generation != self.audio_generation:
                    return None
            try:
                # Opening and starting the audio through MCI can take tens of
                # milliseconds, so keep it off the Tk main thread. MCI commands
                # run on one dedicated thread that owns the audio device.
                self._on_audio_ready(temp_path, generation)
                temp_path = None
            except Exception:
                pass
            return None
        except Exception:
            self.logger.debug("audio extraction failed", exc_info=True)
            return None
        finally:
            if cap is not None:
                try:
                    cap.release()
                except Exception:
                    pass
            if temp_path:
                _remove_file_silently(temp_path)
            if source_copy:
                _remove_file_silently(source_copy)

    def _on_audio_ready(self, temp_path, generation):
        try:
            with self.audio_lock:
                if generation != self.audio_generation:
                    _remove_file_silently(temp_path)
                    return None
                self._close_audio_locked()
                if (
                    self._mci_command(
                        f'open "{temp_path}" type waveaudio '
                        f"alias {self.audio_alias}"
                    ) is None
                ):
                    _remove_file_silently(temp_path)
                    return None
                self.audio_temp_path = temp_path
                self.audio_ready = True
                self.audio_started = False
                self.audio_playing = False
            with self.state_lock:
                playing = (
                    bool(self.current_playing_video) and not self.video_paused
                )
                position_ms = self.video_position_ms
            if playing:
                self._audio_play_from_position(position_ms)
        except Exception:
            self.logger.debug("audio ready callback failed", exc_info=True)
        return None

    def _audio_play_from_position(self, position_ms=0):
        with self.audio_lock:
            if not self.audio_ready or self.audio_playing:
                return None
            try:
                position = max(0, int(position_ms))
            except Exception:
                position = 0
            if self.audio_started:
                result = self._mci_command(f"resume {self.audio_alias}")
                if result is None:
                    result = self._mci_command(
                        f"play {self.audio_alias} from {position}"
                    )
            else:
                result = self._mci_command(
                    f"play {self.audio_alias} from {position}"
                )
            if result is not None:
                self.audio_started = True
                self.audio_playing = True
        return None

    def _audio_pause(self):
        with self.audio_lock:
            if self.audio_ready and self.audio_playing:
                if self._mci_command(f"pause {self.audio_alias}") is not None:
                    self.audio_playing = False
        return None

    def _audio_restart_from_zero(self, file_path=None):
        if file_path is not None:
            with self.state_lock:
                if (
                    self.current_playing_video != file_path
                    or self.video_paused or not self.is_playing_video
                ):
                    return None
        with self.audio_lock:
            if not self.audio_ready:
                return None
            if (
                self._mci_command(f"play {self.audio_alias} from 0")
                is not None
            ):
                self.audio_started = True
                self.audio_playing = True
        return None

    @staticmethod
    def _calc_scaled_size(frame_width, frame_height, max_width, max_height):
        try:
            scale = (
                min(max_width / frame_width, max_height /
                    frame_height, 1.0) if frame_width and frame_height else 1.0
            )
            return (int(frame_width * scale), int(frame_height * scale))
        except Exception:
            return (frame_width, frame_height)

    @staticmethod
    def _video_frame_to_image(frame, display_width, display_height):
        if frame is None:
            return None
        frame_height, frame_width = frame.shape[:2]
        if frame_width != display_width or frame_height != display_height:
            interpolation = (
                cv2.INTER_AREA if
                (display_width < frame_width
                 or display_height < frame_height) else cv2.INTER_LANCZOS4
            )
            frame = cv2.resize(
                frame, (display_width, display_height),
                interpolation=interpolation,
            )
        frame = cv2.cvtColor(frame, cv2.COLOR_BGR2RGB)
        return Image.fromarray(frame)

    def _video_worker(self, file_path, max_width=480, max_height=360):
        cap = None
        try:
            with self.video_lock:
                with self.state_lock:
                    if (
                        self.stop_video_flag
                        or self.current_playing_video != file_path
                    ):
                        return None
                    self.is_playing_video = True
                    if self.video_max_size:
                        max_width, max_height = self.video_max_size
                try:
                    cap = cv2.VideoCapture(file_path)
                    if not cap.isOpened():
                        self.log_queue.put(
                            "Failed to open video: "
                            f"{os.path.basename(file_path)}"
                        )
                        return None
                    fps = cap.get(cv2.CAP_PROP_FPS) or 30.0
                    try:
                        fps = float(fps)
                    except (TypeError, ValueError):
                        fps = 30.0
                    if fps <= 0:
                        fps = 30.0
                    delay = 1.0 / max(fps, 15.0)
                    total_frames = int(cap.get(cv2.CAP_PROP_FRAME_COUNT) or 0)
                    is_large_video = total_frames > 3000
                    if is_large_video:
                        self.root.after(0, self._show_video_loading_message)
                    width = int(cap.get(cv2.CAP_PROP_FRAME_WIDTH) or 0)
                    height = int(cap.get(cv2.CAP_PROP_FRAME_HEIGHT) or 0)
                    if width <= 0 or height <= 0:
                        self.log_queue.put(
                            "Failed to open video: "
                            f"{os.path.basename(file_path)}"
                        )
                        return None
                    display_width, display_height = self._calc_scaled_size(
                        width, height, max_width, max_height
                    )
                    if display_width <= 0 or display_height <= 0:
                        display_width, display_height = width, height
                    target_width, target_height = display_width, display_height
                    transition_from_width, transition_from_height = (
                        display_width, display_height,
                    )
                    transition_start = None
                    ret, first_frame = cap.read()
                    if ret:
                        try:
                            pil_first = self._video_frame_to_image(
                                first_frame, display_width, display_height
                            )
                            if pil_first is not None:
                                self.root.after(
                                    0,
                                    partial(
                                        self._convert_and_update_video_frame,
                                        pil_first,
                                        clear_loading=True,
                                    ),
                                )
                        except Exception:
                            self.logger.exception("first video frame error")
                        try:
                            cap.set(cv2.CAP_PROP_POS_FRAMES, 0)
                        except Exception:
                            pass
                    frame_count = 0
                    skip_frames = 1 if not is_large_video else 2
                    actual_delay = delay * skip_frames
                    next_frame_time = time.perf_counter()
                    position_frame_count = 0
                    while True:
                        with self.state_lock:
                            if (
                                self.stop_video_flag
                                or self.current_playing_video != file_path
                                or not self.is_playing_video
                            ):
                                break
                            paused = self.video_paused
                            target_max_size = self.video_max_size
                        if paused:
                            self.video_resume_event.wait(0.1)
                            next_frame_time = time.perf_counter()
                            continue
                        if target_max_size and target_max_size != (
                            max_width, max_height,
                        ):
                            max_width, max_height = target_max_size
                            new_width, new_height = self._calc_scaled_size(
                                width, height, max_width, max_height
                            )
                            if (
                                new_width > 0 and new_height > 0
                                and (new_width, new_height)
                                != (target_width, target_height)
                            ):
                                (
                                    transition_from_width,
                                    transition_from_height,
                                ) = display_width, display_height
                                target_width, target_height = (
                                    new_width, new_height,
                                )
                                transition_start = time.perf_counter()
                        ret, frame = cap.read()
                        looped = False
                        if not ret:
                            try:
                                cap.set(cv2.CAP_PROP_POS_FRAMES, 0)
                            except Exception:
                                break
                            ret, frame = cap.read()
                            if not ret:
                                break
                            looped = True
                        position_frame_count = (
                            1 if looped else position_frame_count + 1
                        )
                        with self.state_lock:
                            self.video_position_ms = int(
                                position_frame_count * 1000 / max(fps, 1.0)
                            )
                        if looped:
                            try:
                                self.root.after(
                                    0, self._audio_restart_from_zero, file_path
                                )
                            except Exception:
                                pass
                        frame_count += 1
                        if frame_count % skip_frames != 0:
                            continue
                        if transition_start is not None:
                            progress = min(
                                1.0,
                                (time.perf_counter() - transition_start) / 0.2,
                            )
                            eased = 1.0 - (1.0 - progress)**3
                            display_width = max(
                                1,
                                int(
                                    round(
                                        transition_from_width +
                                        (target_width -
                                         transition_from_width) * eased
                                    )
                                ),
                            )
                            display_height = max(
                                1,
                                int(
                                    round(
                                        transition_from_height + (
                                            target_height -
                                            transition_from_height
                                        ) * eased
                                    )
                                ),
                            )
                            if progress >= 1.0:
                                display_width, display_height = (
                                    target_width, target_height,
                                )
                                transition_start = None
                        try:
                            pil_img = self._video_frame_to_image(
                                frame, display_width, display_height
                            )
                            if pil_img is not None:
                                self.root.after(
                                    0,
                                    partial(
                                        self._convert_and_update_video_frame,
                                        pil_img,
                                    ),
                                )
                        except Exception:
                            pass
                        next_frame_time += actual_delay
                        now = time.perf_counter()
                        if next_frame_time < now - 0.25:
                            next_frame_time = now
                        while True:
                            remaining = next_frame_time - time.perf_counter()
                            if remaining <= 0:
                                break
                            with self.state_lock:
                                if (
                                    self.stop_video_flag
                                    or self.current_playing_video != file_path
                                    or not self.is_playing_video
                                    or self.video_paused
                                ):
                                    break
                            time.sleep(min(remaining, 0.02))
                except Exception:
                    self.logger.exception("video worker error")
                finally:
                    if cap is not None:
                        try:
                            cap.release()
                        except Exception:
                            pass
                    try:
                        cv2.destroyAllWindows()
                    except Exception:
                        pass
                    was_current = False
                    with self.state_lock:
                        if self.current_playing_video == file_path:
                            self.is_playing_video = False
                            self.current_playing_video = None
                            self.stop_video_flag = True
                            was_current = True
                    self.log_queue.put(
                        f"Stopped: {os.path.basename(file_path)}"
                    )
                    if was_current:
                        try:
                            self.root.after(0, self._stop_audio)
                            self.root.after(
                                0, self._clear_video_loading_message
                            )
                        except Exception:
                            pass
        except Exception:
            self.logger.exception("video worker error")
        return None

    def _convert_and_update_video_frame(self, pil_img, clear_loading=False):
        self._video_frame_slot = (pil_img, clear_loading)
        if self._video_display_suspended:
            return None
        if self._video_render_scheduled:
            return None
        self._video_render_scheduled = True
        self.root.after(0, self._drain_video_frame)

    def _drain_video_frame(self):
        self._video_render_scheduled = False
        if self._video_display_suspended:
            return None
        slot = self._video_frame_slot
        if slot is None:
            return None
        self._video_frame_slot = None
        pil_img, clear_loading = slot
        try:
            with self.state_lock:
                if self.stop_video_flag:
                    return None
            label = getattr(self, "preview_media_label", None)
            if not label:
                return None
            tk_img = ImageTk.PhotoImage(pil_img)
            if clear_loading:
                label.config(image=tk_img, text="")
            else:
                label.config(image=tk_img)
            label.image = tk_img
        except Exception:
            self.logger.exception("drain video frame failed")
            return None

    def _show_video_loading_message(self):
        label = getattr(self, "preview_media_label", None)
        if label and label.cget("text") == "":
            label.config(text="Loading video...", font=self.en_font_14)
        return None

    def _clear_video_loading_message(self):
        label = getattr(self, "preview_media_label", None)
        if label and label.cget("text") != "":
            label.config(text="")
        return None

    def stop(self):
        try:
            for attr in (
                "_preview_watch_after_id", "_resize_after_id",
                "_size_enforce_after_id", "search_delay",
                "_log_font_apply_after_id",
            ):
                after_id = getattr(self, attr, None)
                if after_id is not None:
                    try:
                        self.root.after_cancel(after_id)
                    except Exception:
                        pass
                    try:
                        setattr(self, attr, None)
                    except Exception:
                        pass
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
                self._audio_command_queue.put(None)
            except Exception:
                pass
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
            try:
                if getattr(self, "_audio_command_thread", None):
                    self._audio_command_thread.join(timeout=2)
            except Exception:
                pass
            return None
        except Exception:
            self.logger.exception("stop error")
            return None

    def __del__(self):
        try:
            self.stop()
        except Exception:
            return None


if __name__ == "__main__":
    app = ttkbs.Window(themename="flatly")
    apply_tk_scaling(app, SYSTEM_DPI)
    gui = QuanLog(app)
    try:
        app.mainloop()
    finally:
        gui.stop()
