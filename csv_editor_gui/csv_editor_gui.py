#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
CSV 表格编辑器（Inkscape 扩展 · 弹窗 GUI 版）

点击 Inkscape 菜单「扩展 → 文本 → CSV表格编辑器（弹窗GUI版）」后，
会启动一个独立的表格窗口：直接查看全部内容、双击单元格修改、增删行，
改完点窗口里的「保存」按钮写回 CSV 文件。支持即时关键字查找、表格字号可调。

本扩展只作为 CSV 编辑器使用，不修改当前 SVG 文档。

启动方式说明：
  * 作为 Inkscape 扩展被调用时，本脚本只负责「启动器」角色，
    通过 subprocess.Popen 拉起一个完全独立的子进程来显示 Tk 窗口，
    然后立即退出，让 Inkscape 主界面恢复响应。
  * 子进程以 `--standalone-gui` 参数启动，独立运行 Tk 窗口；
    也可以用普通 Python 直接运行：python csv_editor_gui.py --standalone-gui
"""

import csv
import os
import subprocess
import sys

try:
    import inkex
except ImportError:  # 允许在没有 inkex 的普通 Python 环境里独立运行 GUI
    inkex = None


# ---------------------------------------------------------------------------
# 0、可调参数
# ---------------------------------------------------------------------------

# 表格默认字号（点）。觉得小就改大这一行，例如 14、16。
DEFAULT_FONT_SIZE = 15
MIN_FONT_SIZE = 8
MAX_FONT_SIZE = 28

# 子进程用这个参数表示「我只需要弹 GUI 窗口，不要走 Inkscape 扩展流程」
STANDALONE_FLAG = "--standalone-gui"


# ---------------------------------------------------------------------------
# 一、CSV 读写（纯函数，可脱离界面独立测试）
# ---------------------------------------------------------------------------

KNOWN_ENCODINGS = ("utf-8-sig", "utf-8", "gb18030", "gbk")
SAVE_ENCODING_DEFAULT = "gb18030"


def read_csv(path, encoding=None):
    """读取 CSV，返回 (rows, encoding)。

    encoding 为 None 时按 KNOWN_ENCODINGS 顺序自动探测，兼容带 BOM 的 UTF-8
    与中文 GBK 文件。
    """
    tried = [encoding] if encoding else list(KNOWN_ENCODINGS)
    last_error = None
    for enc in tried:
        if not enc:
            continue
        try:
            with open(path, "r", encoding=enc, newline="") as handle:
                rows = [row for row in csv.reader(handle)]
            return rows, enc
        except (UnicodeDecodeError, LookupError) as error:
            last_error = error
    if last_error is not None:
        raise last_error
    raise IOError("无法读取 CSV 文件")


def normalize_rows(rows, column_count):
    """把每一行补齐或截断到 column_count 列，保证列数一致。"""
    result = []
    for row in rows:
        cells = list(row[:column_count])
        if len(cells) < column_count:
            cells.extend([""] * (column_count - len(cells)))
        result.append(cells)
    return result


def write_csv(path, rows, encoding=SAVE_ENCODING_DEFAULT):
    """把二维列表写入 CSV 文件。"""
    with open(path, "w", encoding=encoding, newline="") as handle:
        csv.writer(handle).writerows(rows)


# ---------------------------------------------------------------------------
# 二、Windows 高分屏适配
# ---------------------------------------------------------------------------

def _enable_high_dpi():
    if sys.platform != "win32":
        return
    try:
        import ctypes
    except Exception:
        return
    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(1)
        return
    except Exception:
        pass
    try:
        ctypes.windll.user32.SetProcessDPIAware()
    except Exception:
        pass


def _get_inkscape_window_rect():
    """返回 Inkscape 主窗口的 (x, y, width, height)；非 Windows 或未找到时返回 None。"""
    if sys.platform != "win32":
        return None
    try:
        import ctypes
        from ctypes import wintypes
    except Exception:
        return None

    try:
        user32 = ctypes.windll.user32
    except Exception:
        return None

    WNDENUMPROC = ctypes.WINFUNCTYPE(wintypes.BOOL, wintypes.HWND, wintypes.LPARAM)
    found = []

    def _callback(hwnd, lparam):
        try:
            if not user32.IsWindowVisible(hwnd):
                return True
            # 标题或窗口类名里含 inkscape，即认定为主窗口
            length = user32.GetWindowTextLengthW(hwnd)
            title = ""
            if length > 0:
                buffer = ctypes.create_unicode_buffer(length + 1)
                user32.GetWindowTextW(hwnd, buffer, length + 1)
                title = buffer.value or ""
            class_buffer = ctypes.create_unicode_buffer(256)
            user32.GetClassNameW(hwnd, class_buffer, 256)
            class_name = class_buffer.value or ""
            if "inkscape" not in title.lower() and "inkscape" not in class_name.lower():
                return True

            rect = wintypes.RECT()
            if not user32.GetWindowRect(hwnd, ctypes.byref(rect)):
                return True
            width = rect.right - rect.left
            height = rect.bottom - rect.top
            if width >= 400 and height >= 300:
                found.append((rect.left, rect.top, width, height))
                return False
        except Exception:
            pass
        return True

    try:
        user32.EnumWindows(WNDENUMPROC(_callback), 0)
    except Exception:
        return None
    return found[0] if found else None


# ---------------------------------------------------------------------------
# 三、表格窗口
# ---------------------------------------------------------------------------

class CsvTableWindow(object):
    """独立表格编辑窗口。"""

    def __init__(self, root, initial_path=None):
        import tkinter as tk
        from tkinter import filedialog, messagebox, ttk

        self.tk = tk
        self.ttk = ttk
        self.filedialog = filedialog
        self.messagebox = messagebox

        self.root = root
        self.header = []
        self.data_rows = []
        self.column_count = 0
        self.current_path = None
        self.current_encoding = SAVE_ENCODING_DEFAULT
        self.edit_entry = None
        self._match_indices = []
        self._current_match = 0
        self._column_widths = []
        self._default_size = (900, 560)

        self._build_style()
        self._build_widgets()

        if initial_path and os.path.exists(initial_path):
            self.load_path(initial_path)

    # -- 字体与样式 --------------------------------------------------------

    def _pick_font_family(self):
        """挑一个系统里确实存在的字体，避免落到不支持中文的默认字体。"""
        candidates = ("Microsoft YaHei UI", "Microsoft YaHei", "微软雅黑", "Segoe UI", "SimSun")
        try:
            import tkinter.font as tkfont

            available = set(tkfont.families(self.root))
            for name in candidates:
                if name in available:
                    return name
        except Exception:
            pass
        return candidates[0]

    def _build_style(self):
        try:
            self.root.option_add("*Font", ("Microsoft YaHei UI", 10))
        except Exception:
            pass

        self._font_family = self._pick_font_family()
        self._font_size = DEFAULT_FONT_SIZE
        self._row_height = DEFAULT_FONT_SIZE * 2 + 6

        try:
            style = self.ttk.Style(self.root)
            style.map("Treeview", background=[("selected", "#4a90e2")])
        except Exception:
            pass

        # 统一应用一次表格字体（含行高与用于测宽的字体对象）
        self._apply_table_font(DEFAULT_FONT_SIZE)

    def _apply_table_font(self, size):
        """把表格正文字体、表头字体和行高统一设成指定字号。"""
        self._font_size = int(size)
        self._row_height = int(self._font_size * 2 + 6)

        # 列宽测算用的字体对象，与显示字体保持一致
        try:
            import tkinter.font as tkfont

            self._cell_font = tkfont.Font(family=self._font_family, size=self._font_size)
        except Exception:
            self._cell_font = None

        try:
            style = self.ttk.Style(self.root)
            style.configure(
                "Treeview",
                font=(self._font_family, self._font_size),
                rowheight=self._row_height,
            )
            style.configure(
                "Treeview.Heading", font=(self._font_family, self._font_size)
            )
        except Exception:
            pass

    def _on_font_size_change(self, event=None):
        """字号框变化后即时应用：更新行高、重算列宽。"""
        try:
            size = int(float(self.font_size_var.get()))
        except Exception:
            self.font_size_var.set(str(self._font_size))
            return

        size = max(MIN_FONT_SIZE, min(size, MAX_FONT_SIZE))
        self.font_size_var.set(str(size))
        if size == self._font_size:
            return

        self._apply_table_font(size)
        if self.column_count:
            self._remeasure_columns()
        self.status("表格字号已设为 %d" % size)

    def _remeasure_columns(self):
        """按新字号重新测算所有列宽。"""
        self._column_widths = [60]
        for index in range(self.column_count):
            key = "c%d" % index
            title = self.header[index] if index < len(self.header) else ""
            width = self._measure_column_width(index, title)
            self._column_widths.append(width)
            self.tree.column(key, width=width)
        self._resize_window()

    def _build_widgets(self):
        tk = self.tk
        ttk = self.ttk

        self.root.title("CSV 表格编辑器")
        self._apply_default_geometry()

        toolbar = ttk.Frame(self.root, padding=6)
        toolbar.pack(side="top", fill="x")

        ttk.Label(toolbar, text="文件：").pack(side="left")
        self.path_var = tk.StringVar()
        ttk.Entry(toolbar, textvariable=self.path_var).pack(
            side="left", fill="x", expand=True, padx=4
        )
        ttk.Button(toolbar, text="打开", command=self.open_file).pack(side="left", padx=2)
        ttk.Button(toolbar, text="保存 (Ctrl+S)", command=self.save).pack(side="left", padx=2)
        ttk.Button(toolbar, text="另存为", command=lambda: self.save(save_as=True)).pack(
            side="left", padx=2
        )

        # ====== 表格字号（可调）======
        ttk.Separator(toolbar, orient="vertical").pack(side="left", fill="y", padx=8)
        ttk.Label(toolbar, text="字号：").pack(side="left", padx=(0, 2))
        self.font_size_var = tk.StringVar(value=str(self._font_size))
        try:
            self.font_spin = ttk.Spinbox(
                toolbar,
                from_=MIN_FONT_SIZE,
                to=MAX_FONT_SIZE,
                width=4,
                textvariable=self.font_size_var,
                command=self._on_font_size_change,
            )
        except Exception:
            self.font_spin = ttk.Entry(toolbar, width=4, textvariable=self.font_size_var)
        self.font_spin.pack(side="left")
        self.font_spin.bind("<Return>", self._on_font_size_change)
        self.font_spin.bind("<FocusOut>", self._on_font_size_change)

        toolbar2 = ttk.Frame(self.root, padding=(6, 0, 6, 6))
        toolbar2.pack(side="top", fill="x")
        ttk.Button(toolbar2, text="新增行", command=self.add_row).pack(side="left", padx=2)
        ttk.Button(toolbar2, text="删除选中行", command=self.delete_rows).pack(side="left", padx=2)
        ttk.Button(toolbar2, text="在选中行下方插入", command=self.insert_row).pack(side="left", padx=2)

        # ====== 查找功能区（放在第二排）======
        ttk.Separator(toolbar2, orient="vertical").pack(side="left", fill="y", padx=8)
        ttk.Label(toolbar2, text="查找：").pack(side="left")
        self.search_var = tk.StringVar()
        self.search_entry = ttk.Entry(toolbar2, textvariable=self.search_var, width=18)
        self.search_entry.pack(side="left", padx=2)
        ttk.Button(toolbar2, text="↑上一个", command=self.search_prev, width=6).pack(side="left", padx=1)
        ttk.Button(toolbar2, text="↓下一个", command=self.search_next, width=6).pack(side="left", padx=1)
        self.search_count_var = tk.StringVar()
        ttk.Label(toolbar2, textvariable=self.search_count_var, foreground="#666666").pack(side="left", padx=6)
        # 绑定实时搜索
        self.search_var.trace_add("write", lambda *args: self.do_search())
        self.search_entry.bind("<Return>", lambda e: self.search_next())
        self.search_entry.bind("<Shift-Return>", lambda e: self.search_prev())
        self.search_entry.bind("<Escape>", lambda e: self.search_var.set(""))

        ttk.Label(toolbar2, text="（双击单元格即可修改）", foreground="#666666").pack(
            side="left", padx=10
        )

        table_frame = ttk.Frame(self.root)
        table_frame.pack(side="top", fill="both", expand=True, padx=6, pady=(0, 6))

        self.tree = ttk.Treeview(table_frame, columns=(), show="headings", selectmode="extended")
        y_scroll = ttk.Scrollbar(table_frame, orient="vertical", command=self.tree.yview)
        x_scroll = ttk.Scrollbar(table_frame, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=y_scroll.set, xscrollcommand=x_scroll.set)

        self.tree.grid(row=0, column=0, sticky="nsew")
        y_scroll.grid(row=0, column=1, sticky="ns")
        x_scroll.grid(row=1, column=0, sticky="ew")
        table_frame.rowconfigure(0, weight=1)
        table_frame.columnconfigure(0, weight=1)

        self.tree.bind("<Double-1>", self.begin_edit)

        # 全局绑定 Ctrl+S 保存快捷键
        self.root.bind("<Control-s>", lambda e: self.save())
        self.root.bind("<Control-S>", lambda e: self.save())

        # 匹配行高亮样式
        self.tree.tag_configure("match", background="#fff3b0")

        self.status_var = tk.StringVar()
        self.status_var.set('点「打开」选择一个 CSV 文件，内容会直接显示在表格里。')
        ttk.Label(self.root, textvariable=self.status_var, anchor="w", padding=(8, 2)).pack(
            side="bottom", fill="x"
        )

    # -- 状态栏 ------------------------------------------------------------

    def status(self, text):
        self.status_var.set(text)

    # -- 打开 / 加载 -------------------------------------------------------

    def open_file(self):
        path = self.filedialog.askopenfilename(
            title="选择 CSV 文件",
            filetypes=[("CSV 文件", "*.csv"), ("所有文件", "*.*")],
        )
        if not path:
            return
        self.load_path(path)

    def load_path(self, path):
        try:
            rows, encoding = read_csv(path)
        except Exception as error:
            self.messagebox.showerror("读取失败", "无法读取文件：\n%s\n\n%s" % (path, error))
            return
        if not rows:
            self.messagebox.showwarning("空文件", "这个 CSV 文件里没有任何内容。")
            return

        self.column_count = max(len(row) for row in rows)
        self.header = normalize_rows([rows[0]], self.column_count)[0]
        self.data_rows = normalize_rows(rows[1:], self.column_count)
        self.current_path = path
        self.current_encoding = encoding
        self.path_var.set(path)
        # 清空搜索
        self.search_var.set("")

        self.rebuild_tree()
        self.status(
            "已加载：%s（编码 %s，共 %d 行 %d 列，字号 %d）"
            % (path, encoding, len(rows), self.column_count, self._font_size)
        )

    # -- 表格渲染 ---------------------------------------------------------

    def rebuild_tree(self):
        columns = ["seq"] + ["c%d" % index for index in range(self.column_count)]
        self.tree.configure(columns=columns)

        self.tree.heading("seq", text="序号")
        self.tree.column("seq", width=60, minwidth=50, anchor="center", stretch=False)
        self._column_widths = [60]
        for index in range(self.column_count):
            key = "c%d" % index
            title = self.header[index] if index < len(self.header) else ""
            self.tree.heading(key, text=title)
            # 按该列实际最长文字测算宽度，短内容列自动收窄，长内容列最多 340 像素
            width = self._measure_column_width(index, title)
            self._column_widths.append(width)
            self.tree.column(key, width=width, minwidth=40, anchor="w", stretch=False)

        self.refresh_rows()
        self._resize_window()

    def _measure_column_width(self, index, title):
        """取表头与该列所有单元格中最长的文字，换算成像素宽度作为列宽。"""
        max_px = self._text_pixel_width(str(title))
        for row in self.data_rows:
            if index < len(row):
                max_px = max(max_px, self._text_pixel_width(str(row[index])))
        return int(max(52, min(max_px + 20, 340)))

    def _text_pixel_width(self, text):
        """测量一段文字在当前字体下的像素宽度。"""
        font = getattr(self, "_cell_font", None)
        if font is not None:
            try:
                return font.measure(text)
            except Exception:
                pass
        # 退化方案：全角字符按 2 倍宽估算
        width = 0
        for ch in text:
            width += 2 if ord(ch) > 0x2E7F else 1
        return width * 7

    def refresh_rows(self):
        children = self.tree.get_children()
        if children:
            self.tree.delete(*children)
        for index, row in enumerate(self.data_rows):
            values = [str(index + 1)] + [str(cell) for cell in row]
            self.tree.insert("", "end", iid=str(index), values=values)
        # 刷新后重新应用搜索高亮
        self.do_search()

    def _apply_default_geometry(self):
        """把窗口默认尺寸设为 Inkscape 主窗口的 30%（找不到主窗口时用屏幕的 30%）。"""
        sw = self.root.winfo_screenwidth()
        sh = self.root.winfo_screenheight()

        rect = _get_inkscape_window_rect()
        if rect is not None:
            base_x, base_y, base_w, base_h = rect
            width = max(700, int(base_w * 0.3))
            height = max(450, int(base_h * 0.7))
            x = base_x + (base_w - width) // 2
            y = base_y + (base_h - height) // 2
        else:
            width = max(700, int(sw * 0.3))
            height = max(450, int(sh * 0.7))
            x = (sw - width) // 2
            y = (sh - height) // 2

        self._default_size = (width, height)
        self.root.geometry("%dx%d+%d+%d" % (width, height, x, y))
        # 只限制最小可用尺寸，拖拽缩放与最大化保持可用
        try:
            self.root.minsize(560, 360)
        except Exception:
            pass

    def _resize_window(self):
        """窗口大小交给用户掌控：打开时即为主窗口的 70%，
        之后可自由拖拽边框或直接最大化，内容超出时用滚动条查看，不再自动改变窗口大小。"""
        return

    # -- 查找功能 ----------------------------------------------------------

    def do_search(self):
        """实时搜索，高亮所有匹配行"""
        keyword = self.search_var.get().strip().lower()
        # 先清空所有标签
        for iid in self.tree.get_children():
            self.tree.item(iid, tags=())
        self._match_indices = []
        if not keyword:
            self.search_count_var.set("")
            return
        # 遍历所有行找匹配
        for idx, row in enumerate(self.data_rows):
            if any(keyword in str(cell).lower() for cell in row):
                self._match_indices.append(idx)
                self.tree.item(str(idx), tags=("match",))
        self.search_count_var.set(f"共{len(self._match_indices)}个匹配")
        if self._match_indices:
            self._current_match = 0
            self._jump_to_match()

    def _jump_to_match(self):
        """跳到当前匹配项"""
        if not self._match_indices:
            return
        idx = self._match_indices[self._current_match]
        self.tree.selection_set(str(idx))
        self.tree.see(str(idx))
        self.status(f"第{self._current_match+1}个/共{len(self._match_indices)}个匹配")

    def search_next(self):
        if not self._match_indices:
            return
        self._current_match = (self._current_match + 1) % len(self._match_indices)
        self._jump_to_match()

    def search_prev(self):
        if not self._match_indices:
            return
        self._current_match = (self._current_match - 1) % len(self._match_indices)
        self._jump_to_match()

    # -- 编辑单元格 -------------------------------------------------------

    def begin_edit(self, event):
        if self.tree.identify("region", event.x, event.y) != "cell":
            return
        column_id = self.tree.identify_column(event.x)
        row_id = self.tree.identify_row(event.y)
        if not row_id or column_id == "#1":
            return

        column_index = int(column_id[1:]) - 2
        if column_index < 0:
            return

        bbox = self.tree.bbox(row_id, column_id)
        if not bbox:
            return
        x, y, width, height = bbox

        row_index = int(row_id)
        current = ""
        if 0 <= row_index < len(self.data_rows) and column_index < len(self.data_rows[row_index]):
            current = self.data_rows[row_index][column_index]

        entry = self.tk.Entry(self.tree, font=(self._font_family, self._font_size))
        entry.insert(0, current)
        entry.select_range(0, "end")
        entry.place(x=x, y=y, width=width, height=height)
        entry.focus_set()
        self.edit_entry = entry

        def commit(event=None):
            if self.edit_entry is None:
                return
            value = entry.get()
            entry.destroy()
            self.edit_entry = None
            if 0 <= row_index < len(self.data_rows):
                while len(self.data_rows[row_index]) <= column_index:
                    self.data_rows[row_index].append("")
                self.data_rows[row_index][column_index] = value
                self.tree.set(row_id, column_id, value)
                self.status("已修改第 %d 行" % (row_index + 1))
                # 编辑后更新搜索高亮
                self.do_search()

        def save_from_edit(event=None):
            """编辑单元格时按 Ctrl+S：先提交当前编辑，再保存文件"""
            commit()
            self.save()
            return "break"  # 阻止事件继续传播，避免默认行为

        entry.bind("<Return>", commit)
        entry.bind("<FocusOut>", commit)
        entry.bind("<Escape>", lambda e: self._cancel_edit())
        entry.bind("<Control-s>", save_from_edit)
        entry.bind("<Control-S>", save_from_edit)

    def _cancel_edit(self):
        if self.edit_entry is not None:
            self.edit_entry.destroy()
            self.edit_entry = None

    # -- 增删行 -----------------------------------------------------------

    def _selected_indices(self):
        return sorted(int(item) for item in self.tree.selection())

    def add_row(self):
        if self.column_count == 0:
            self.messagebox.showinfo("提示", "请先打开一个 CSV 文件。")
            return
        self.data_rows.append([""] * self.column_count)
        self.refresh_rows()
        last = len(self.data_rows) - 1
        self.tree.selection_set(str(last))
        self.tree.see(str(last))
        self.status("已在末尾新增一行，共 %d 行" % len(self.data_rows))

    def insert_row(self):
        if self.column_count == 0:
            self.messagebox.showinfo("提示", "请先打开一个 CSV 文件。")
            return
        selected = self._selected_indices()
        position = (selected[-1] + 1) if selected else len(self.data_rows)
        self.data_rows.insert(position, [""] * self.column_count)
        self.refresh_rows()
        self.tree.selection_set(str(position))
        self.tree.see(str(position))
        self.status("已插入一行，共 %d 行" % len(self.data_rows))

    def delete_rows(self):
        selected = self._selected_indices()
        if not selected:
            self.messagebox.showinfo("提示", "请先选中要删除的行（按住 Ctrl 可多选）。")
            return
        for row_index in sorted(selected, reverse=True):
            if 0 <= row_index < len(self.data_rows):
                del self.data_rows[row_index]
        self.refresh_rows()
        self.status("已删除 %d 行，剩余 %d 行" % (len(selected), len(self.data_rows)))

    # -- 保存 -------------------------------------------------------------

    def save(self, save_as=False):
        if self.column_count == 0:
            self.messagebox.showinfo("提示", "还没有加载任何 CSV 文件。")
            return

        if save_as or not self.current_path:
            path = self.filedialog.asksaveasfilename(
                title="另存为 CSV",
                defaultextension=".csv",
                filetypes=[("CSV 文件", "*.csv"), ("所有文件", "*.*")],
                initialfile=os.path.basename(self.current_path) if self.current_path else "data.csv",
            )
            if not path:
                return
            encoding = SAVE_ENCODING_DEFAULT
        else:
            path = self.current_path
            encoding = self.current_encoding or SAVE_ENCODING_DEFAULT

        rows = [self.header] + self.data_rows
        try:
            write_csv(path, rows, encoding)
        except Exception as error:
            self.messagebox.showerror("保存失败", str(error))
            return

        self.current_path = path
        self.current_encoding = encoding
        self.path_var.set(path)
        self.status(
            "保存成功！共 %d 行 %d 列，已写回文件：%s" % (len(rows), self.column_count, path)
        )


# ---------------------------------------------------------------------------
# 四、GUI 启动（独立进程内执行）
# ---------------------------------------------------------------------------

def launch_gui(initial_path=None):
    """弹出表格编辑窗口，阻塞直到用户关闭窗口。仅在独立 GUI 进程里调用。"""
    import tkinter as tk

    _enable_high_dpi()
    root = tk.Tk()
    CsvTableWindow(root, initial_path)
    try:
        root.attributes("-topmost", True)
        root.after(400, lambda: root.attributes("-topmost", False))
        root.lift()
        root.focus_force()
    except Exception:
        pass
    root.mainloop()


# ---------------------------------------------------------------------------
# 五、子进程启动器（在 Inkscape 扩展进程里执行）
# ---------------------------------------------------------------------------

def _parse_standalone_args(argv):
    """从独立 GUI 进程的命令行参数里取出 open_path（如果有）。"""
    for index, arg in enumerate(argv):
        if arg == "--open_path":
            if index + 1 < len(argv):
                return argv[index + 1]
        elif arg.startswith("--open_path="):
            return arg.split("=", 1)[1]
    return None


def _resolve_python_executable():
    """优先复用当前解释器；若为空则回退到系统 python。"""
    exe = sys.executable
    if exe:
        return exe
    return "python" if sys.platform == "win32" else "python3"


def _detach_launch(initial_path=""):
    """启动一个与 Inkscape 完全解耦的独立 GUI 子进程，然后立即返回。

    关键点：
      * 所有标准流都重定向到 DEVNULL，避免子进程继承 Inkscape 的管道句柄，
        否则即使本进程退出，Inkscape 仍会等待管道 EOF 而卡住；
      * Windows 使用 DETACHED_PROCESS，子进程不依赖父进程控制台；
      * 类 Unix 使用 start_new_session=True，子进程脱离父进程会话；
      * close_fds=True 防止无关文件描述符泄漏；
      * 创建后把 returncode 标记为非 None，避免 Popen.__del__ 在父进程退出时
        发出 ResourceWarning("subprocess ... is still running")。
    """
    script_path = os.path.abspath(__file__)
    cmd = [_resolve_python_executable(), script_path, STANDALONE_FLAG]
    if initial_path:
        cmd.extend(["--open_path", initial_path])

    kwargs = {
        "stdin": subprocess.DEVNULL,
        "stdout": subprocess.DEVNULL,
        "stderr": subprocess.DEVNULL,
        "close_fds": True,
    }
    if sys.platform == "win32":
        DETACHED_PROCESS = 0x00000008
        CREATE_NEW_PROCESS_GROUP = 0x00000200
        kwargs["creationflags"] = DETACHED_PROCESS | CREATE_NEW_PROCESS_GROUP
    else:
        kwargs["start_new_session"] = True

    proc = subprocess.Popen(cmd, **kwargs)
    # 我们有意不等待子进程（它要独立运行 GUI）。
    # 把 returncode 标成非 None，让 Popen.__del__ 认为子进程已结束，
    # 从而跳过 ResourceWarning 检查。
    proc.returncode = 0


# ---------------------------------------------------------------------------
# 六、Inkscape 入口（仅负责启动子进程，立即返回）
# ---------------------------------------------------------------------------

if inkex is not None:

    class CsvGuiEditor(inkex.EffectExtension):
        """Inkscape 扩展入口：只负责拉起独立 GUI 子进程，不改动当前文档。"""

        def add_arguments(self, pars):
            pars.add_argument(
                "--open_path", type=str, default="", help="可选：启动时直接加载的 CSV 路径"
            )

        def effect(self):
            # 先在本进程内确认 tkinter 可用，避免子进程静默失败
            try:
                import tkinter  # noqa: F401
            except ImportError as error:
                inkex.errormsg("当前 Python 环境缺少 tkinter，无法显示表格窗口：%s" % error)
                return

            try:
                _detach_launch(self.options.open_path or "")
            except Exception as error:
                inkex.errormsg("无法启动 CSV 编辑器窗口：%s" % error)
            # 立即返回：Inkscape 会马上恢复响应，GUI 在独立进程中继续运行


# ---------------------------------------------------------------------------
# 七、脚本入口
# ---------------------------------------------------------------------------

if __name__ == "__main__":
    if STANDALONE_FLAG in sys.argv:
        # 独立 GUI 进程：只负责显示窗口
        launch_gui(_parse_standalone_args(sys.argv))
    elif inkex is None:
        sys.stderr.write(
            "未找到 inkex 模块：请在 Inkscape 扩展环境中运行，"
            "或使用 --standalone-gui 参数单独启动 GUI。\n"
        )
        sys.exit(1)
    else:
        CsvGuiEditor().run()