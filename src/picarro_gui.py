# -*- coding: utf-8 -*-
"""
Picarro 水同位素数据处理 - 图形界面

功能：
  - 选择单个/多个 CSV 或整个文件夹
  - 调整 水/标样/样品 的针数、存在性与顺序
  - 默认流程开关：开 -> 偏离默认结构必提示；无偏离时明确提示“走的是默认流程”
  - 处理完成后展示 置信度 / 偏离清单 / 问题清单
  - 输出到指定目录，文件名为“源文件日期+结果.xlsx”

依赖：tkinter（Python 自带）+ 同目录核心脚本 Picarro水同位素处理.py
"""

import ctypes
import json
import os
import queue
import subprocess
import sys
import tempfile
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

from manual_content import MANUAL

try:
    from ctypes import wintypes
except Exception:
    wintypes = None

APP_TITLE = 'Picarro 水同位素数据处理'
CORE_NAME = 'picarro_process.py'
# 核心脚本固定路径：部署时与界面放在同一个“软件”目录，界面不再提供手动选择，
# 保证始终使用随程序一起发布的最新核心脚本。
CORE_SCRIPT_FIXED = 'picarro_process.py'

FROZEN = bool(getattr(sys, 'frozen', False))
APP_DIR = (os.path.dirname(os.path.abspath(sys.executable)) if FROZEN
           else os.path.dirname(os.path.abspath(__file__)))

# ---- Windows 原生拖放支持（无需第三方库）----
WM_DROPFILES = 0x0233
GWLP_WNDPROC = -4

# 与核心脚本完全一致的默认配置（GUI 未保存设置时以此为准）
DEFAULT_CONFIG = {
    'SCRIPT_VERSION': '2.0.0',
    'OUT_DIR': '结果',
    'TH_H': 0.06,
    'TH_I': 0.5,
    'R2_MIN': 0.9999,
    'STD_INJECTIONS': 7,
    'STD_DISCARD_FIRST': 1,
    'USE_LAST': 3,
    'CAND_CNT': 4,
    'STD_NAME_KEYWORDS': ['GBW'],
    'STANDARD_VALUES': {
        'GBW-60': [-19.13, -144.0],
        'GBW-59': [-8.61, -63.4],
        'GBW-58': [-0.15, -1.7],
    },
    'MIN_DATA_ROWS': 20,
    'MAX_LEADING_WASH': 12,
    'TIME_JUMP_MIN': 15,
    'COEF_SLOPE_MIN': 0.90,
    'COEF_SLOPE_MAX': 1.10,
    'COEF_INTER18_MAX': 5.0,
    'COEF_INTERD_MAX': 30.0,
    'D18_RANGE': [-50.0, 10.0],
    'DD_RANGE': [-400.0, 100.0],
    'DEXCESS_RANGE': [-20.0, 30.0],
    'OUTLIER_MULT': 3.0,
    'OUTLIER_D18': 1.0,
    'BACKUP_ENABLED': True,
    'DEFAULT_FLOW': True,
    'SAMPLE_INJECTIONS': 6,
    'BLOCKS_DEFAULT': 2,
    'WASH_INJECTIONS': 10,
    'WASH_ENABLED': True,
    'SAMPLES_ENABLED': True,
    'STANDARD_ORDER': ['GBW-60', 'GBW-59', 'GBW-58'],
    'STANDARDS_ENABLED': ['GBW-60', 'GBW-59', 'GBW-58'],
}


def enable_dpi_awareness():
    """让 tkinter 在高分屏上显示清晰（不模糊、不浮夸）。"""
    try:
        if sys.platform == 'win32':
            try:
                ctypes.windll.shcore.SetProcessDpiAwareness(2)  # per-monitor
            except Exception:
                ctypes.windll.user32.SetProcessDPIAware()
    except Exception:
        pass


def find_core_script(explicit=None):
    """定位核心处理脚本：固定使用“软件”目录下的最新核心脚本；
    若目录被整体移动，则退回到与界面同目录的核心脚本。"""
    if FROZEN:
        return None  # exe 模式下核心逻辑已内嵌，无需外部脚本
    candidates = []
    here = os.path.dirname(os.path.abspath(__file__))
    candidates.append(CORE_SCRIPT_FIXED)
    candidates.append(os.path.join(here, CORE_NAME))
    candidates.append(os.path.join(os.path.dirname(here), CORE_NAME))
    for c in candidates:
        if c and os.path.isfile(c):
            return c
    return None


class ScrollableFrame(ttk.Frame):
    """可滚动容器，用于高分辨率下内容较多时仍保持整洁。"""

    def __init__(self, master, **kw):
        super().__init__(master, **kw)
        self.canvas = tk.Canvas(self, highlightthickness=0, bg='#f7f8fa')
        vsb = ttk.Scrollbar(self, orient='vertical', command=self.canvas.yview)
        self.inner = ttk.Frame(self.canvas)
        self.canvas.configure(yscrollcommand=vsb.set)
        vsb.pack(side='right', fill='y')
        self.canvas.pack(side='left', fill='both', expand=True)
        self.win = self.canvas.create_window((0, 0), window=self.inner, anchor='nw')
        self.inner.bind('<Configure>', self._on_inner)
        self.canvas.bind('<Configure>', self._on_canvas)
        self.canvas.bind('<MouseWheel>', self._on_wheel)
        self.inner.bind('<MouseWheel>', self._on_wheel)

    def _on_inner(self, _e):
        self.canvas.configure(scrollregion=self.canvas.bbox('all'))

    def _on_canvas(self, e):
        self.canvas.itemconfigure(self.win, width=e.width)

    def _on_wheel(self, e):
        if self.winfo_ismapped():
            self.canvas.yview_scroll(-1 * (e.delta // 120), 'units')


class StdRow:
    """标样编辑行：是否使用 / 名称 / δ18O / δD / 顺序 / 删除。"""

    def __init__(self, parent, name, d18, dD, order, on_remove):
        self.frame = ttk.Frame(parent)
        self.use = tk.BooleanVar(value=True)
        self.name = tk.StringVar(value=name)
        self.d18 = tk.StringVar(value='' if d18 in (None, '') else f'{d18:g}')
        self.dD = tk.StringVar(value='' if dD in (None, '') else f'{dD:g}')
        self.order = tk.IntVar(value=order)

        ttk.Checkbutton(self.frame, variable=self.use).grid(row=0, column=0, padx=(0, 4))
        ttk.Entry(self.frame, textvariable=self.name, width=12).grid(row=0, column=1, padx=2)
        ttk.Entry(self.frame, textvariable=self.d18, width=9).grid(row=0, column=2, padx=2)
        ttk.Entry(self.frame, textvariable=self.dD, width=9).grid(row=0, column=3, padx=2)
        ttk.Spinbox(self.frame, from_=1, to=12, textvariable=self.order, width=4).grid(row=0, column=4, padx=2)
        ttk.Button(self.frame, text='移除', width=5, command=lambda: on_remove(self)).grid(row=0, column=5, padx=(4, 0))
        self.frame.grid_columnconfigure(0, minsize=26)


class PicarroGUI:

    def __init__(self, root):
        self.root = root
        self.q = queue.Queue()
        self.proc = None
        self.running = False
        self._old_wndproc = None
        self._new_wndproc = None
        self.std_rows = []
        self.reports = []          # 本次运行的解析结果
        self.input_paths = []      # 用户选择的文件/文件夹

        root.title(APP_TITLE)
        root.geometry('1240x820')
        root.minsize(1080, 700)
        root.protocol('WM_DELETE_WINDOW', self._on_close)

        self._setup_style()
        self._build_layout()
        self._load_existing_config()
        self._install_drop_target()
        self._poll_queue()

    # ---------- 样式 ----------
    def _setup_style(self):
        style = ttk.Style(self.root)
        try:
            style.theme_use('vista')
        except Exception:
            pass
        self.f = ('Microsoft YaHei UI', 10)
        self.f_small = ('Microsoft YaHei UI', 9)
        self.f_title = ('Microsoft YaHei UI', 15, 'bold')
        self.f_badge = ('Microsoft YaHei UI', 11, 'bold')
        style.configure('TFrame', background='#f7f8fa')
        style.configure('TLabel', background='#f7f8fa', foreground='#24292f', font=self.f)
        style.configure('Card.TFrame', background='#ffffff', relief='flat')
        style.configure('Title.TLabel', background='#f7f8fa', foreground='#1f2328',
                        font=self.f_title)
        style.configure('Sub.TLabel', background='#f7f8fa', foreground='#57606a',
                        font=self.f_small)
        style.configure('Sec.TLabel', background='#ffffff', foreground='#1f2328',
                        font=('Microsoft YaHei UI', 11, 'bold'))
        style.configure('Hint.TLabel', background='#ffffff', foreground='#6e7781',
                        font=self.f_small)
        style.configure('Accent.TButton', font=self.f)
        style.configure('Treeview', font=self.f_small, rowheight=26)
        style.configure('Treeview.Heading', font=self.f_small)

    # ---------- 布局 ----------
    def _build_layout(self):
        outer = ttk.Frame(self.root, padding=(16, 12, 16, 12))
        outer.pack(fill='both', expand=True)

        # 顶部标题
        head = ttk.Frame(outer)
        head.pack(fill='x')
        ttk.Label(head, text=APP_TITLE, style='Title.TLabel').pack(side='left')
        ttk.Label(head, text='水 δ18O / δD 同位素数据 · 自动校准与质控',
                  style='Sub.TLabel').pack(side='left', padx=(12, 0), pady=(6, 0))
        ttk.Button(head, text='使用说明与证据', command=self._open_manual).pack(side='right')

        body = ttk.Frame(outer)
        body.pack(fill='both', expand=True, pady=(10, 0))
        body.grid_columnconfigure(1, weight=1)
        body.grid_rowconfigure(0, weight=1)

        # 左：设置区（可滚动）
        left_wrap = ttk.Frame(body, width=470)
        left_wrap.grid(row=0, column=0, sticky='ns', padx=(0, 12))
        left_wrap.grid_propagate(False)
        self.left = ScrollableFrame(left_wrap)
        self.left.pack(fill='both', expand=True)
        self._build_settings(self.left.inner)

        # 右：运行状态区
        right = ttk.Frame(body)
        right.grid(row=0, column=1, sticky='nsew')
        self._build_right(right)

    def _card(self, parent, title):
        card = ttk.Frame(parent, style='Card.TFrame', padding=(14, 10, 14, 12))
        card.pack(fill='x', pady=(0, 10))
        ttk.Label(card, text=title, style='Sec.TLabel').pack(anchor='w', pady=(0, 6))
        return card

    def _row(self, parent, label, widget, label_w=150):
        r = ttk.Frame(parent, style='Card.TFrame')
        r.pack(fill='x', pady=3)
        ttk.Label(r, text=label, style='Hint.TLabel', width=label_w).pack(side='left')
        widget.pack(side='left', fill='x', expand=True)
        return r

    def _build_settings(self, parent):
        # ---- 文件与输出 ----
        c1 = self._card(parent, '数据文件')
        self.file_entry = ttk.Entry(c1)
        self.file_entry.pack(fill='x')
        self.file_entry.bind('<KeyRelease>', lambda e: self._sync_entry_to_paths())
        btns = ttk.Frame(c1, style='Card.TFrame')
        btns.pack(fill='x', pady=(6, 0))
        ttk.Button(btns, text='选择 CSV 文件', command=self._pick_files).pack(side='left')
        ttk.Button(btns, text='选择文件夹', command=self._pick_folder).pack(side='left', padx=6)
        ttk.Button(btns, text='清空', command=self._clear_inputs).pack(side='left')
        ttk.Label(c1, text='支持批量多选，也可以直接把 CSV 文件或文件夹拖进窗口。',
                  style='Hint.TLabel').pack(anchor='w', pady=(6, 0))

        c2 = self._card(parent, '输出目录')
        self.out_dir = tk.StringVar(value=DEFAULT_CONFIG['OUT_DIR'])
        o = ttk.Frame(c2, style='Card.TFrame')
        o.pack(fill='x', pady=2)
        ttk.Entry(o, textvariable=self.out_dir).pack(side='left', fill='x', expand=True)
        ttk.Button(o, text='浏览', command=self._pick_outdir).pack(side='left', padx=(6, 0))
        if FROZEN:
            ttk.Label(c2, text='核心处理逻辑已内嵌在 exe 中（无需外部脚本）。',
                      style='Hint.TLabel').pack(anchor='w', pady=(2, 0))
        else:
            core = find_core_script()
            if core:
                ttk.Label(c2, text=f'核心脚本（固定）：{core}',
                          style='Hint.TLabel').pack(anchor='w', pady=(2, 0))
            else:
                ttk.Label(c2, text='未找到核心脚本 picarro_process.py，请检查程序目录。',
                          style='Hint.TLabel').pack(anchor='w', pady=(2, 0))

        # ---- 默认流程 ----
        c3 = self._card(parent, '运行模式')
        self.default_flow = tk.BooleanVar(value=DEFAULT_CONFIG['DEFAULT_FLOW'])
        ttk.Checkbutton(c3, text='严格按默认流程校验（水10针 / 标样7针 / 样品6针 / 2个标样块）',
                        variable=self.default_flow).pack(anchor='w')
        ttk.Label(c3, text='开启后：数据偏离默认结构会强制提示；完全无偏离时会明确提示“走的是默认流程”。',
                  style='Hint.TLabel').pack(anchor='w', pady=(2, 0))

        # ---- 本次数据构成 ----
        c4 = self._card(parent, '本次数据构成（可调整）')
        self.wash_enabled = tk.BooleanVar(value=DEFAULT_CONFIG['WASH_ENABLED'])
        self.wash_inj = tk.IntVar(value=DEFAULT_CONFIG['WASH_INJECTIONS'])
        w = ttk.Frame(c4, style='Card.TFrame')
        w.pack(fill='x', pady=2)
        ttk.Checkbutton(w, text='包含水（开头无名称行）', variable=self.wash_enabled).pack(side='left')
        ttk.Label(w, text='针数', style='Hint.TLabel').pack(side='left', padx=(10, 2))
        ttk.Spinbox(w, from_=0, to=30, textvariable=self.wash_inj, width=4).pack(side='left')

        self.std_enabled = tk.BooleanVar(value=True)
        self.std_inj = tk.IntVar(value=DEFAULT_CONFIG['STD_INJECTIONS'])
        self.blocks = tk.IntVar(value=DEFAULT_CONFIG['BLOCKS_DEFAULT'])
        s = ttk.Frame(c4, style='Card.TFrame')
        s.pack(fill='x', pady=2)
        ttk.Checkbutton(s, text='包含标样', variable=self.std_enabled,
                        command=self._toggle_std_master).pack(side='left')
        ttk.Label(s, text='每瓶针数', style='Hint.TLabel').pack(side='left', padx=(10, 2))
        ttk.Spinbox(s, from_=2, to=12, textvariable=self.std_inj, width=4).pack(side='left')
        ttk.Label(s, text='块数', style='Hint.TLabel').pack(side='left', padx=(10, 2))
        ttk.Spinbox(s, from_=1, to=6, textvariable=self.blocks, width=4).pack(side='left')

        self.sample_enabled = tk.BooleanVar(value=DEFAULT_CONFIG['SAMPLES_ENABLED'])
        self.sample_inj = tk.IntVar(value=DEFAULT_CONFIG['SAMPLE_INJECTIONS'])
        m = ttk.Frame(c4, style='Card.TFrame')
        m.pack(fill='x', pady=2)
        ttk.Checkbutton(m, text='包含样品', variable=self.sample_enabled).pack(side='left')
        ttk.Label(m, text='每组针数', style='Hint.TLabel').pack(side='left', padx=(10, 2))
        ttk.Spinbox(m, from_=2, to=12, textvariable=self.sample_inj, width=4).pack(side='left')

        # ---- 标样名单与标准值 ----
        c5 = self._card(parent, '标样名单、标准值与顺序')
        hdr = ttk.Frame(c5, style='Card.TFrame')
        hdr.pack(fill='x')
        for t, w in (('使用', 5), ('名称', 13), ('δ18O', 10), ('δD', 10), ('顺序', 6)):
            ttk.Label(hdr, text=t, style='Hint.TLabel', width=w).pack(side='left')
        self.std_container = ttk.Frame(c5, style='Card.TFrame')
        self.std_container.pack(fill='x', pady=(2, 4))
        self._reload_std_rows()
        b = ttk.Frame(c5, style='Card.TFrame')
        b.pack(fill='x')
        ttk.Button(b, text='＋ 添加标样', command=self._add_std_row).pack(side='left')
        ttk.Button(b, text='恢复默认', command=self._restore_std_rows).pack(side='left', padx=6)

        # ---- 质控阈值 ----
        c6 = self._card(parent, '质控阈值')
        g = ttk.Frame(c6, style='Card.TFrame')
        g.pack(fill='x')
        self.th_h = tk.StringVar(value='0.06')
        self.th_i = tk.StringVar(value='0.5')
        self.r2_min = tk.StringVar(value='0.9999')
        ttk.Label(g, text='δ18O SD 阈值', style='Hint.TLabel').pack(side='left')
        ttk.Entry(g, textvariable=self.th_h, width=7).pack(side='left', padx=(2, 14))
        ttk.Label(g, text='δD SD 阈值', style='Hint.TLabel').pack(side='left')
        ttk.Entry(g, textvariable=self.th_i, width=7).pack(side='left', padx=(2, 14))
        ttk.Label(g, text='R² 下限', style='Hint.TLabel').pack(side='left')
        ttk.Entry(g, textvariable=self.r2_min, width=8).pack(side='left', padx=(2, 0))
        self.backup_enabled = tk.BooleanVar(value=DEFAULT_CONFIG['BACKUP_ENABLED'])
        ttk.Checkbutton(c6, text='覆盖旧结果前自动备份（_旧版_时间戳）',
                        variable=self.backup_enabled).pack(anchor='w', pady=(6, 0))

        # ---- 操作按钮 ----
        c7 = self._card(parent, '操作')
        bbar = ttk.Frame(c7, style='Card.TFrame')
        bbar.pack(fill='x')
        self.start_btn = ttk.Button(bbar, text='开始处理', style='Accent.TButton',
                                    command=self.start_run)
        self.start_btn.pack(side='left', ipadx=14, ipady=4)
        self.stop_btn = ttk.Button(bbar, text='停止', command=self.stop_run, state='disabled')
        self.stop_btn.pack(side='left', padx=8)
        ttk.Button(bbar, text='保存为默认设置', command=self.save_default_config).pack(side='left', padx=8)
        ttk.Button(bbar, text='打开输出目录', command=self.open_outdir).pack(side='left')

    def _build_right(self, parent):
        # 结果表
        r_top = ttk.Frame(parent)
        r_top.pack(fill='both', expand=True)
        ttk.Label(r_top, text='处理结果', style='Sec.TLabel').pack(anchor='w')
        cols = ('src', 'status', 'conf', 'flow', 'dev', 'prob', 'out')
        self.tree = ttk.Treeview(r_top, columns=cols, show='headings', height=9)
        heads = {'src': '源文件', 'status': '状态', 'conf': '置信度',
                 'flow': '流程', 'dev': '偏离', 'prob': '问题', 'out': '输出文件'}
        widths = {'src': 250, 'status': 70, 'conf': 70, 'flow': 100, 'dev': 55, 'prob': 55, 'out': 300}
        for c in cols:
            self.tree.heading(c, text=heads[c])
            anchor = 'w' if c in ('src', 'out') else 'center'
            self.tree.column(c, width=widths[c], anchor=anchor, stretch=(c in ('src', 'out')))
        self.tree.tag_configure('ok', foreground='#1a7f37')
        self.tree.tag_configure('fail', foreground='#cf222e')
        self.tree.tag_configure('conf_good', foreground='#1a7f37')
        self.tree.tag_configure('conf_mid', foreground='#9a6700')
        self.tree.tag_configure('conf_low', foreground='#bf5b04')
        self.tree.tag_configure('conf_bad', foreground='#cf222e')
        self.tree.bind('<Double-1>', self._show_detail)
        vsb = ttk.Scrollbar(r_top, orient='vertical', command=self.tree.yview)
        self.tree.configure(yscrollcommand=vsb.set)
        self.tree.pack(side='left', fill='both', expand=True)
        vsb.pack(side='right', fill='y')

        # 运行日志
        log_frame = ttk.Frame(parent)
        log_frame.pack(fill='both', expand=True, pady=(10, 0))
        lh = ttk.Frame(log_frame)
        lh.pack(fill='x')
        ttk.Label(lh, text='运行日志', style='Sec.TLabel').pack(side='left')
        self.progress = ttk.Progressbar(lh, mode='indeterminate', length=180)
        self.progress.pack(side='right')
        self.log = tk.Text(log_frame, height=12, wrap='word', font=('Consolas', 9),
                           bg='#ffffff', fg='#24292f', relief='flat', padx=8, pady=6)
        self.log.pack(fill='both', expand=True, pady=(6, 0))
        self.log.configure(state='disabled')

    # ---------- 标样行管理 ----------
    def _reload_std_rows(self, values=None):
        for w in self.std_container.winfo_children():
            w.destroy()
        self.std_rows.clear()
        if values is None:
            values = []
            for name, (d18, dD) in DEFAULT_CONFIG['STANDARD_VALUES'].items():
                values.append((name, d18, dD, DEFAULT_CONFIG['STANDARD_ORDER'].index(name) + 1))
        for name, d18, dD, order in values:
            self._add_std_row(name=name, d18=d18, dD=dD, order=order)

    def _add_std_row(self, name='', d18='', dD='', order=None):
        if order is None:
            order = len(self.std_rows) + 1
        row = StdRow(self.std_container, name, d18, dD, order, self._remove_std_row)
        row.frame.pack(fill='x', pady=1)
        self.std_rows.append(row)

    def _remove_std_row(self, row):
        row.frame.destroy()
        self.std_rows.remove(row)
        self._renumber()

    def _renumber(self):
        for i, r in enumerate(self.std_rows, start=1):
            r.order.set(i)

    def _restore_std_rows(self):
        self._reload_std_rows()

    def _toggle_std_master(self):
        val = bool(self.std_enabled.get())
        for r in self.std_rows:
            r.use.set(val)

    # ---------- 文件选择 ----------
    def _pick_files(self):
        files = filedialog.askopenfilenames(
            title='选择 Picarro CSV（可多选）',
            filetypes=[('CSV 文件', '*.csv'), ('所有文件', '*.*')])
        if files:
            self.input_paths = list(files)
            self._refresh_entry()

    def _pick_folder(self):
        folder = filedialog.askdirectory(title='选择包含 CSV 的文件夹')
        if folder:
            self.input_paths = [folder]
            self._refresh_entry()

    def _clear_inputs(self):
        self.input_paths = []
        self.file_entry.delete(0, 'end')

    def _refresh_entry(self):
        self.file_entry.delete(0, 'end')
        self.file_entry.insert(0, ' | '.join(self.input_paths))

    def _sync_entry_to_paths(self):
        text = self.file_entry.get().strip()
        if not text:
            self.input_paths = []
            return
        parts = [p.strip().strip('"') for p in text.replace('\n', '|').split('|')]
        self.input_paths = [p for p in parts if p]

    def _pick_outdir(self):
        d = filedialog.askdirectory(title='选择结果输出目录')
        if d:
            self.out_dir.set(d)

    def _on_dropped(self, paths):
        """拖入的 CSV 文件或文件夹：追加到输入列表（自动去重）。"""
        paths = [p for p in paths if p]
        if not paths:
            return
        seen = set(os.path.normcase(os.path.abspath(p)) for p in self.input_paths)
        added = []
        for p in paths:
            ap = os.path.abspath(p)
            key = os.path.normcase(ap)
            if key not in seen:
                self.input_paths.append(ap)
                seen.add(key)
                added.append(ap)
        self._refresh_entry()
        self._log(f'已拖入 {len(paths)} 个项目（新增 {len(added)} 个），共 {len(self.input_paths)} 个输入项。')

    def _install_drop_target(self):
        """用 Windows 原生 WM_DROPFILES 实现拖放，不依赖第三方库。"""
        if sys.platform != 'win32':
            return
        try:
            user32 = ctypes.windll.user32
            shell32 = ctypes.windll.shell32
            user32.GetParent.restype = ctypes.c_void_p
            hwnd = user32.GetParent(self.root.winfo_id()) or self.root.winfo_id()
            shell32.DragAcceptFiles.argtypes = [wintypes.HWND, wintypes.BOOL]
            shell32.DragAcceptFiles(hwnd, True)

            WNDPROC = ctypes.WINFUNCTYPE(
                ctypes.c_longlong, wintypes.HWND, ctypes.c_uint,
                ctypes.c_void_p, ctypes.c_void_p)

            def wnd_proc(hw, msg, wp, lp):
                if msg == WM_DROPFILES:
                    try:
                        hdrop = ctypes.c_void_p(wp).value
                        count = shell32.DragQueryFileW(hdrop, 0xFFFFFFFF, None, 0)
                        files = []
                        for i in range(count):
                            buf = ctypes.create_unicode_buffer(2048)
                            got = shell32.DragQueryFileW(hdrop, i, buf, 2048)
                            if got:
                                files.append(buf.value)
                        shell32.DragFinish(hdrop)
                        if files:
                            # 只把数据放进队列，由 Tk 主循环的 _poll_queue 处理，
                            # 避免在窗口消息回调里重入 Tcl 导致程序闪退。
                            self.q.put(('dropped', files))
                    except Exception:
                        pass
                    return 0
                return user32.CallWindowProcW(self._old_wndproc, hw, msg, wp, lp)

            self._new_wndproc = WNDPROC(wnd_proc)
            set_long = getattr(user32, 'SetWindowLongPtrW', None) or user32.SetWindowLongW
            set_long.argtypes = [wintypes.HWND, ctypes.c_int, ctypes.c_void_p]
            set_long.restype = ctypes.c_void_p
            self._old_wndproc = set_long(hwnd, GWLP_WNDPROC, self._new_wndproc)
            user32.CallWindowProcW.argtypes = [
                ctypes.c_void_p, wintypes.HWND, ctypes.c_uint,
                ctypes.c_void_p, ctypes.c_void_p]
            user32.CallWindowProcW.restype = ctypes.c_longlong
            shell32.DragQueryFileW.argtypes = [
                wintypes.HANDLE, ctypes.c_uint, wintypes.LPWSTR, ctypes.c_uint]
            shell32.DragQueryFileW.restype = ctypes.c_uint
            shell32.DragFinish.argtypes = [wintypes.HANDLE]
            self._log('拖放支持已启用：可直接把 CSV 或文件夹拖进窗口。')
        except Exception as e:
            self._log(f'拖放支持启用失败（仍可用按钮选择）：{e}')

    def open_outdir(self):
        d = self.out_dir.get().strip()
        if not d:
            messagebox.showinfo('提示', '请先设置输出目录。')
            return
        os.makedirs(d, exist_ok=True)
        try:
            os.startfile(d)
        except Exception as e:
            messagebox.showerror('无法打开', str(e))

    def _open_manual(self):
        """内置《使用说明与证据》：左侧目录，右侧正文，点击目录跳转。"""
        win = tk.Toplevel(self.root)
        win.title('使用说明与证据')
        win.geometry('1020x720')
        win.minsize(840, 560)
        paned = ttk.Panedwindow(win, orient='horizontal')
        paned.pack(fill='both', expand=True, padx=10, pady=10)

        toc = ttk.Frame(paned, width=240)
        paned.add(toc, weight=0)
        tree = ttk.Treeview(toc, show='tree')
        tree.pack(side='left', fill='both', expand=True)
        tvsb = ttk.Scrollbar(toc, orient='vertical', command=tree.yview)
        tree.configure(yscrollcommand=tvsb.set)
        tvsb.pack(side='right', fill='y')

        body = ttk.Frame(paned)
        paned.add(body, weight=1)
        text = tk.Text(body, wrap='word', font=('Microsoft YaHei UI', 10),
                       bg='#ffffff', fg='#24292f', padx=14, pady=10,
                       spacing1=2, spacing3=2)
        text.pack(side='left', fill='both', expand=True)
        bsb = ttk.Scrollbar(body, orient='vertical', command=text.yview)
        text.configure(yscrollcommand=bsb.set)
        bsb.pack(side='right', fill='y')

        starts = {}
        text.configure(state='normal')
        for sec in MANUAL:
            sid = sec['id']
            tree.insert('', 'end', iid=sid, text=sec['title'], open=True)
            starts[sid] = text.index('end-1c')
            text.insert('end', sec['title'] + '\n', 'h')
            for ln in sec['lines']:
                tag = ()
                if ln[:2] in ('2.', '4.', '5.'):
                    tag = ('h2',)
                text.insert('end', ln + '\n', tag)
            text.insert('end', '\n')
        text.tag_configure('h', font=('Microsoft YaHei UI', 14, 'bold'),
                           foreground='#1f2328', spacing3=6)
        text.tag_configure('h2', font=('Microsoft YaHei UI', 11, 'bold'),
                           foreground='#1f2328', spacing1=8, spacing3=3)
        text.configure(state='disabled')

        def on_select(_e):
            sel = tree.selection()
            if not sel:
                return
            idx = starts.get(sel[0])
            if idx:
                text.see(idx)
                text.tag_remove('cur', '1.0', 'end')
                text.tag_add('cur', idx, f'{idx} lineend')
                text.tag_configure('cur', background='#fff3bf')

        tree.bind('<<TreeviewSelect>>', on_select)

    # ---------- 配置 ----------
    def _config_path(self):
        if FROZEN:
            return os.path.join(APP_DIR, 'config.json')
        core = find_core_script()
        return os.path.join(os.path.dirname(core) if core else APP_DIR, 'config.json')

    def _load_existing_config(self):
        cfg_path = self._config_path()
        try:
            if os.path.isfile(cfg_path):
                with open(cfg_path, 'r', encoding='utf-8') as f:
                    cfg = json.load(f)
                self._apply_cfg_to_ui(cfg)
        except Exception:
            pass

    def _save_settings_silent(self, cfg=None):
        """把当前界面设置持久化到 config.json（开始处理/关闭窗口时自动保存）。"""
        try:
            cfg = cfg or self.build_config()
            with open(self._config_path(), 'w', encoding='utf-8') as f:
                json.dump(cfg, f, ensure_ascii=False, indent=2)
        except Exception:
            pass

    def _on_close(self):
        self._save_settings_silent()
        try:
            self.root.destroy()
        except Exception:
            pass

    def _apply_cfg_to_ui(self, cfg):
        self.out_dir.set(cfg.get('OUT_DIR', DEFAULT_CONFIG['OUT_DIR']))
        self.default_flow.set(cfg.get('DEFAULT_FLOW', True))
        self.wash_enabled.set(cfg.get('WASH_ENABLED', True))
        self.wash_inj.set(cfg.get('WASH_INJECTIONS', 10))
        self.std_enabled.set(True)
        self.std_inj.set(cfg.get('STD_INJECTIONS', 7))
        self.blocks.set(cfg.get('BLOCKS_DEFAULT', 2))
        self.sample_enabled.set(cfg.get('SAMPLES_ENABLED', True))
        self.sample_inj.set(cfg.get('SAMPLE_INJECTIONS', 6))
        self.th_h.set(f'{cfg.get("TH_H", 0.06):g}')
        self.th_i.set(f'{cfg.get("TH_I", 0.5):g}')
        self.r2_min.set(f'{cfg.get("R2_MIN", 0.9999):g}')
        self.backup_enabled.set(cfg.get('BACKUP_ENABLED', True))
        vals = cfg.get('STANDARD_VALUES', DEFAULT_CONFIG['STANDARD_VALUES'])
        order = cfg.get('STANDARD_ORDER', DEFAULT_CONFIG['STANDARD_ORDER'])
        enabled = cfg.get('STANDARDS_ENABLED', DEFAULT_CONFIG['STANDARDS_ENABLED'])
        rows = []
        # 顺序表优先；config 中只写了标准值但没写进顺序表的标样也追加显示，
        # 避免手工编辑 config.json 时“新增标样”在界面里消失。
        seen = set()
        for name in order:
            if name in vals:
                d18, dD = vals[name]
                rows.append((name, d18, dD, order.index(name) + 1))
                seen.add(name)
        next_order = len(rows) + 1
        for name, (d18, dD) in vals.items():
            if name not in seen:
                rows.append((name, d18, dD, next_order))
                next_order += 1
        self._reload_std_rows(rows)
        for r in self.std_rows:
            r.use.set(r.name.get() in enabled)

    def build_config(self):
        """从界面读取参数，生成完整配置字典。"""
        cfg = dict(DEFAULT_CONFIG)
        cfg['OUT_DIR'] = self.out_dir.get().strip()
        cfg['DEFAULT_FLOW'] = bool(self.default_flow.get())
        cfg['WASH_ENABLED'] = bool(self.wash_enabled.get())
        cfg['WASH_INJECTIONS'] = int(self.wash_inj.get())
        cfg['STD_INJECTIONS'] = int(self.std_inj.get())
        cfg['BLOCKS_DEFAULT'] = int(self.blocks.get())
        cfg['SAMPLE_INJECTIONS'] = int(self.sample_inj.get())
        cfg['SAMPLES_ENABLED'] = bool(self.sample_enabled.get())
        cfg['TH_H'] = float(self.th_h.get())
        cfg['TH_I'] = float(self.th_i.get())
        cfg['R2_MIN'] = float(self.r2_min.get())
        cfg['BACKUP_ENABLED'] = bool(self.backup_enabled.get())

        std_values, order, enabled = {}, [], []
        order_vals = []
        for r in self.std_rows:
            name = r.name.get().strip()
            if not name:
                raise ValueError('标样名称不能为空。')
            if name in std_values:
                raise ValueError(f'标样名称重复：{name}')
            d18 = float(r.d18.get())
            dD = float(r.dD.get())
            std_values[name] = [d18, dD]
            o = int(r.order.get())
            order_vals.append(o)
            order.append((o, name))
            if r.use.get():
                enabled.append(name)
        if len(order_vals) != len(set(order_vals)):
            raise ValueError('标样“顺序”不能重复，请为每个标样设置不同的顺序号。')
        order.sort()
        cfg['STANDARD_VALUES'] = std_values
        cfg['STANDARD_ORDER'] = [n for _, n in order]
        cfg['STANDARDS_ENABLED'] = enabled
        return cfg

    def save_default_config(self):
        try:
            cfg = self.build_config()
            cfg_path = self._config_path()
            with open(cfg_path, 'w', encoding='utf-8') as f:
                json.dump(cfg, f, ensure_ascii=False, indent=2)
            messagebox.showinfo('已保存', f'当前设置已保存为默认：\n{cfg_path}')
        except Exception as e:
            messagebox.showerror('保存失败', str(e))

    # ---------- 运行 ----------
    def _validate(self):
        errs = []
        if not self.input_paths:
            errs.append('请先选择 CSV 文件或文件夹。')
        core = find_core_script()
        if not FROZEN and not core:
            errs.append('找不到核心脚本 picarro_process.py，请检查“软件”目录是否完整。')
        if not self.out_dir.get().strip():
            errs.append('请设置输出目录。')
        try:
            self.build_config()
        except Exception as e:
            errs.append(str(e))
        return errs, core

    def start_run(self):
        if self.running:
            messagebox.showinfo('提示', '正在处理中，请稍候。')
            return
        errs, core = self._validate()
        if errs:
            messagebox.showerror('请检查设置', '\n'.join(errs))
            return
        try:
            cfg = self.build_config()
            self._save_settings_silent(cfg)
            fd, cfg_path = tempfile.mkstemp(suffix='.json', prefix='picarro_cfg_')
            os.close(fd)
            with open(cfg_path, 'w', encoding='utf-8') as f:
                json.dump(cfg, f, ensure_ascii=False, indent=2)
        except Exception as e:
            messagebox.showerror('配置错误', str(e))
            return

        self.running = True
        self.start_btn.configure(state='disabled')
        self.stop_btn.configure(state='normal')
        self.progress.start(10)
        self.reports.clear()
        for iid in self.tree.get_children():
            self.tree.delete(iid)
        self._log(f'开始处理 {len(self.input_paths)} 个输入项……')
        self._log('处理引擎：exe 内置' if FROZEN else f'核心脚本：{core}')
        self._log(f'输出目录：{cfg["OUT_DIR"]}')
        self._log(f'默认流程：{"开启（严格校验）" if cfg["DEFAULT_FLOW"] else "关闭（自定义流程）"}')
        t = threading.Thread(target=self._worker, args=(list(self.input_paths), cfg_path, core),
                             daemon=True)
        t.start()

    def _worker(self, paths, cfg_path, core):
        try:
            creationflags = getattr(subprocess, 'CREATE_NO_WINDOW', 0)
            if FROZEN:
                # exe 自举：用自身启动后台处理模式，输出写入日志文件，避免窗口/管道问题
                log_path = cfg_path + '.log'
                cmd = [sys.executable, '--worker', '--report-json',
                       '--config-file', cfg_path, '--stdout-file', log_path] + paths
                self.proc = subprocess.Popen(cmd, stdin=subprocess.DEVNULL,
                                             creationflags=creationflags)
                self.proc.wait()
                lines = []
                try:
                    with open(log_path, encoding='utf-8', errors='replace') as f:
                        lines = f.read().splitlines()
                except OSError:
                    self.q.put(('log', '[警告] 未能读取后台处理日志文件。'))
                self._feed_lines(lines)
            else:
                cmd = [sys.executable, core, '--report-json',
                       '--config-file', cfg_path] + paths
                self.proc = subprocess.Popen(
                    cmd, stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
                    stdin=subprocess.DEVNULL, text=True, encoding='utf-8',
                    errors='replace', bufsize=1, creationflags=creationflags)
                lines = []
                for line in self.proc.stdout:
                    lines.append(line.rstrip('\n').rstrip('\r'))
                self.proc.wait()
                self._feed_lines(lines)
        except Exception as e:
            self.q.put(('log', f'[运行失败] {e}'))
        finally:
            try:
                os.remove(cfg_path)
            except Exception:
                pass
            self.q.put(('done', None))

    def _feed_lines(self, lines):
        """解析后台输出：普通行进日志，JSON 报告进结果表。"""
        collecting = False
        buf = []
        for line in lines:
            if '<<<PICARRO_REPORT_BEGIN>>>' in line:
                collecting = True
                buf = []
                continue
            if collecting and '<<<PICARRO_REPORT_END>>>' in line:
                collecting = False
                try:
                    self.q.put(('report', json.loads('\n'.join(buf))))
                except Exception as e:
                    self.q.put(('log', f'[解析报告失败] {e}'))
                continue
            if collecting:
                buf.append(line)
            else:
                self.q.put(('log', line))

    def stop_run(self):
        if self.proc and self.proc.poll() is None:
            try:
                self.proc.terminate()
                self._log('[已请求停止]')
            except Exception as e:
                self._log(f'[停止失败] {e}')

    # ---------- 队列与界面刷新 ----------
    def _poll_queue(self):
        try:
            while True:
                kind, data = self.q.get_nowait()
                if kind == 'log':
                    self._log(data)
                elif kind == 'report':
                    self._add_report(data)
                elif kind == 'dropped':
                    try:
                        self._on_dropped(data)
                    except Exception as e:
                        self._log(f'处理拖入文件时出错：{e}')
                elif kind == 'done':
                    self._finish_run()
        except queue.Empty:
            pass
        self.root.after(80, self._poll_queue)

    def _log(self, text):
        self.log.configure(state='normal')
        self.log.insert('end', text + '\n')
        self.log.see('end')
        self.log.configure(state='disabled')

    def _add_report(self, p):
        self.reports.append(p)
        ok = p.get('ok', False)
        conf = p.get('confidence')
        tier = p.get('confidence_tier')
        conf_txt = '—' if conf is None else (f'{conf}·{tier}' if tier else str(conf))
        flow = {'default': '默认流程', 'deviated': '偏离默认', 'custom': '自定义',
                'failed': '失败'}.get(p.get('flow_status'), p.get('flow_status', ''))
        dev = len(p.get('deviations', []))
        prob = len(p.get('problems', []))
        src = os.path.basename(p.get('src', ''))
        out = p.get('out', '') or p.get('reason', '')
        tags = ['fail'] if not ok else ['ok']
        if conf is not None:
            tags.append('conf_good' if conf >= 90 else 'conf_mid' if conf >= 75
                        else 'conf_low' if conf >= 50 else 'conf_bad')
        iid = self.tree.insert('', 'end', values=(src, '成功' if ok else '失败',
                                                   conf_txt, flow, dev, prob, out), tags=tags)
        self.tree.see(iid)
        if ok:
            self._log(f'✓ {src}：可用度 {conf_txt}，流程={flow}，偏离 {dev} 处，问题 {prob} 条 → {out}')
        else:
            self._log(f'✗ {src} 处理失败：{p.get("reason", "")}')

    def _finish_run(self):
        self.running = False
        self.start_btn.configure(state='normal')
        self.stop_btn.configure(state='disabled')
        self.progress.stop()
        if not self.reports:
            self._log('本次没有可用的处理结果。')
        else:
            bad = [r for r in self.reports if not r.get('ok')]
            dev_total = sum(len(r.get('deviations', [])) for r in self.reports)
            self._log('—' * 50)
            self._log(f'完成：共 {len(self.reports)} 个文件，失败 {len(bad)} 个，'
                      f'偏离累计 {dev_total} 处。')
            if dev_total:
                self._log('提示：默认流程下发现偏离，请双击结果行查看详细偏离与问题清单。')

    # ---------- 详情弹窗 ----------
    def _show_detail(self, _e):
        sel = self.tree.selection()
        if not sel:
            return
        idx = self.tree.index(sel[0])
        if idx >= len(self.reports):
            return
        p = self.reports[idx]
        win = tk.Toplevel(self.root)
        win.title('处理详情')
        win.geometry('860x560')
        txt = tk.Text(win, wrap='word', font=('Microsoft YaHei UI', 10),
                      padx=12, pady=10)
        txt.pack(fill='both', expand=True)
        sb = ttk.Scrollbar(win, command=txt.yview)
        sb.pack(side='right', fill='y')
        txt.configure(yscrollcommand=sb.set)
        txt.insert('end', f'源文件：{p.get("src", "")}\n')
        txt.insert('end', f'输出文件：{p.get("out", "")}\n')
        q = p.get('quality') or {}
        dims = q.get('dimensions') or {}
        tier = p.get('confidence_tier') or q.get('tier')
        txt.insert('end', f'可用度：{p.get("confidence", "—")} / 100'
                          f'（分级：{tier or "—"}）\n')
        txt.insert('end', '分维度明细（均为 0~1 因子，非线性和分）：\n')
        txt.insert('end', f'  标样有效性={dims.get("calib_factor", "—")}  '
                          f'覆盖率={dims.get("coverage", "—")}  '
                          f'精密度={dims.get("precision", "—")}\n')
        txt.insert('end', f'  中断邻近={dims.get("adjacency", "—")}  '
                          f'合理性={dims.get("plausibility", "—")}  '
                          f'数据完整性={dims.get("integrity", "—")}\n')
        txt.insert('end', f'  可信样品：{q.get("trusted_samples", "—")} / '
                          f'{q.get("total_samples", "—")}\n')
        for b in q.get('blocks', []):
            txt.insert('end', f'  块{b.get("block")}：'
                              f'{"可用" if b.get("gate") else "不可用"}'
                              f'（标样 {b.get("stds")}，R²达标={b.get("r2_ok")}，'
                              f'仍标黄={b.get("std_flagged")}）\n')
        notes = q.get('sample_notes', [])
        if notes:
            txt.insert('end', '  样品备注（低分原因）：\n')
            for s in notes[:30]:
                txt.insert('end', f'    {s.get("name")}: {s.get("score")} '
                                  f'{s.get("reasons", [])}\n')
        txt.insert('end', '\n')
        flow = {'default': '默认流程（无偏离）', 'deviated': '偏离默认流程',
                'custom': '自定义流程', 'failed': '失败'}.get(p.get('flow_status'), '')
        txt.insert('end', f'流程状态：{flow}\n\n')
        txt.insert('end', f'── 与默认流程的偏离（{len(p.get("deviations", []))} 处）──\n')
        for d in p.get('deviations', []):
            tag = '严重' if d.get('severity') == 'major' else '轻微'
            txt.insert('end', f'[{tag}] {d.get("message", "")}\n')
        txt.insert('end', f'\n── 问题清单（{len(p.get("problems", []))} 条）──\n')
        for pr in p.get('problems', []):
            lvl = {'error': '严重', 'warning': '提示', 'info': '信息'}.get(pr.get('level'), '')
            txt.insert('end', f'[{lvl}] {pr.get("message", "")}\n')
            sug = pr.get('suggestion')
            if sug:
                txt.insert('end', f'      建议：{sug}\n')
        txt.configure(state='disabled')


def main():
    enable_dpi_awareness()
    root = tk.Tk()
    try:
        dpi = root.winfo_fpixels('1i')
        if dpi >= 120:
            root.tk.call('tk', 'scaling', dpi / 72.0)
    except Exception:
        pass
    PicarroGUI(root)
    root.mainloop()


if __name__ == '__main__':
    try:
        main()
    except Exception as e:
        import traceback
        traceback.print_exc()
        try:
            messagebox.showerror('启动失败', f'{e}\n\n请确认已安装 Python 的 tkinter 支持。')
        except Exception:
            input('启动失败，按回车退出……')

