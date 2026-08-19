import tkinter as tk
from tkinter import ttk, filedialog, messagebox, simpledialog
import openpyxl
import os
import sys
import json
import threading
import time
import urllib.request
import urllib.error
import tempfile
import hashlib
import shutil

# ── 路径工具 ──────────────────────────────────────────────
def get_base_dir():
    if getattr(sys, 'frozen', False):
        return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.abspath(__file__))

CONFIG_FILE  = os.path.join(get_base_dir(), 'config.json')
DEFAULT_XLSX = os.path.join(get_base_dir(), '机台号刻字查询.xlsx')
CACHE_XLSX   = os.path.join(get_base_dir(), 'data_cache.xlsx')

# ★ 内置远程配置地址：服务端上传 client_config.json 到 GitHub 后，客户端从此处拉取数据URL
# 此行由服务端在"生成客户端"时自动替换，普通用户无法看到或修改
REMOTE_CONFIG_URL = "\\\\192.168.10.236\\lks\\IPQC\\find\\client_config.json"  # 由服务端写入后重新打包客户端

# ── 远程数据拉取 ──────────────────────────────────────────
def _file_md5(path):
    h = hashlib.md5()
    with open(path, 'rb') as f:
        for chunk in iter(lambda: f.read(65536), b''):
            h.update(chunk)
    return h.hexdigest()

def fetch_remote(url, timeout=10):
    """从 URL（HTTP/HTTPS）或 UNC 路径（\\192.168.x.x\共享文件夹）下载 xlsx，若比缓存新则更新缓存。
    返回 (changed: bool, local_path: str, error: str)"""
    try:
        # 判断是 HTTP 还是 UNC 路径
        if url.startswith('http://') or url.startswith('https://'):
            # HTTP 模式
            req = urllib.request.Request(url, headers={"User-Agent": "MachineQueryTool/1.0"})
            with urllib.request.urlopen(req, timeout=timeout) as resp:
                data = resp.read()
        else:
            # UNC 路径模式（\\192.168.x.x\共享文件夹\文件.xlsx）
            # 支持 // 开头，自动转为 \\
            unc_path = url.replace('/', '\\')
            if not os.path.exists(unc_path):
                return False, CACHE_XLSX if os.path.exists(CACHE_XLSX) else '', f"无法访问: {unc_path}"
            with open(unc_path, 'rb') as f:
                data = f.read()
        
        # 与缓存对比
        new_md5 = hashlib.md5(data).hexdigest()
        old_md5 = _file_md5(CACHE_XLSX) if os.path.exists(CACHE_XLSX) else ''
        if new_md5 != old_md5:
            with open(CACHE_XLSX, 'wb') as f:
                f.write(data)
            return True, CACHE_XLSX, ''
        return False, CACHE_XLSX, ''
    except Exception as e:
        return False, CACHE_XLSX if os.path.exists(CACHE_XLSX) else '', str(e)

def load_config():
    if os.path.exists(CONFIG_FILE):
        try:
            with open(CONFIG_FILE, 'r', encoding='utf-8') as f:
                return json.load(f)
        except Exception:
            pass
    return {}

def save_config(data):
    try:
        with open(CONFIG_FILE, 'w', encoding='utf-8') as f:
            json.dump(data, f, ensure_ascii=False, indent=2)
    except Exception:
        pass

# ── 数据加载 ──────────────────────────────────────────────
def load_data(path):
    """解析xlsx，返回 list of (机台号, 项目, 刻字)"""
    records = []
    if not path or not os.path.exists(path):
        return records
    try:
        wb = openpyxl.load_workbook(path, data_only=True)
        ws = wb.active
        # 第3行是表头（机台号/项目/刻字），第4行起为数据
        # 列布局：每4列一组，偏移1开始 (B,C,D / F,G,H / ...)
        for row in ws.iter_rows(min_row=4):
            vals = [cell.value for cell in row]
            i = 1
            while i + 2 < len(vals):
                machine = vals[i]
                project = vals[i+1]
                engrave = vals[i+2]
                if machine is not None:
                    m = str(machine).strip()
                    p = str(project).strip() if project else ''
                    e = str(engrave).strip() if engrave else ''
                    if m:
                        records.append((m, p, e))
                i += 4
    except Exception as e:
        pass
    return records

# ── 主界面 ────────────────────────────────────────────────
class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("机台号查询工具")
        self.geometry("860x620")
        self.minsize(720, 500)
        self.configure(bg="#f5f6fa")
        self.resizable(True, True)

        self.records = []
        self.xlsx_path = tk.StringVar(value="")
        self.status_text = tk.StringVar(value="未加载数据")
        self._watch_mtime = None
        self._watch_stop = threading.Event()
        self._remote_mode = False   # 是否启用远程模式

        self._build_ui()
        self._init_data()
        self._start_watcher()

        self.protocol("WM_DELETE_WINDOW", self._on_close)

    # ── UI构建 ────────────────────────────────────────────
    def _build_ui(self):
        # 顶部标题栏
        header = tk.Frame(self, bg="#1a1a2e", pady=14)
        header.pack(fill=tk.X)
        tk.Label(header, text="机台号查询工具", font=("微软雅黑", 20, "bold"),
                 bg="#1a1a2e", fg="white").pack(side=tk.LEFT, padx=24)

        # 数据来源信息栏
        info_bar = tk.Frame(self, bg="#eef2ff", pady=6)
        info_bar.pack(fill=tk.X)
        self.info_label = tk.Label(info_bar, textvariable=self.status_text,
                                   font=("微软雅黑", 9), bg="#eef2ff", fg="#3b5bdb",
                                   anchor="w")
        self.info_label.pack(side=tk.LEFT, padx=16)

        # 两栏查询区
        query_outer = tk.Frame(self, bg="#f5f6fa", padx=16, pady=10)
        query_outer.pack(fill=tk.X)
        query_outer.columnconfigure(0, weight=1)
        query_outer.columnconfigure(1, weight=1)

        # 左栏：按机台号查询
        left_card = tk.LabelFrame(query_outer, text="① 输入机台号  →  查项目和刻字",
                                   font=("微软雅黑", 10, "bold"), fg="#1971c2",
                                   bg="white", relief="solid", bd=1, padx=14, pady=10)
        left_card.grid(row=0, column=0, sticky="nsew", padx=(0,8))

        tk.Label(left_card, text="例如：A01、B02、C03", font=("微软雅黑", 9),
                 fg="#868e96", bg="white").pack(anchor="w")
        entry_frame_l = tk.Frame(left_card, bg="white")
        entry_frame_l.pack(fill=tk.X, pady=6)
        self.entry_machine = tk.Entry(entry_frame_l, font=("微软雅黑", 12),
                                      relief="solid", bd=1, fg="#495057")
        self.entry_machine.insert(0, "请输入机台号，如 A01")
        self.entry_machine.config(fg="#adb5bd")
        self.entry_machine.pack(side=tk.LEFT, fill=tk.X, expand=True, ipady=6)
        self.entry_machine.bind("<FocusIn>", lambda e: self._clear_placeholder(self.entry_machine, "请输入机台号，如 A01"))
        self.entry_machine.bind("<FocusOut>", lambda e: self._set_placeholder(self.entry_machine, "请输入机台号，如 A01"))
        self.entry_machine.bind("<Return>", lambda e: self._query_machine())
        tk.Button(entry_frame_l, text="查询", font=("微软雅黑", 11, "bold"),
                  bg="#1971c2", fg="white", relief="flat", padx=18, pady=6,
                  cursor="hand2", bd=0, activebackground="#1864ab",
                  command=self._query_machine).pack(side=tk.LEFT, padx=(8,0))
        tk.Label(left_card, text="（支持不区分大小写，也支持回车查询）",
                 font=("微软雅黑", 8), fg="#adb5bd", bg="white").pack(anchor="w")

        # 右栏：按刻字查询
        right_card = tk.LabelFrame(query_outer, text="② 输入刻字  →  查所有机台号和项目",
                                    font=("微软雅黑", 10, "bold"), fg="#2f9e44",
                                    bg="white", relief="solid", bd=1, padx=14, pady=10)
        right_card.grid(row=0, column=1, sticky="nsew", padx=(8,0))

        tk.Label(right_card, text="例如：L100、L125、L149", font=("微软雅黑", 9),
                 fg="#868e96", bg="white").pack(anchor="w")
        entry_frame_r = tk.Frame(right_card, bg="white")
        entry_frame_r.pack(fill=tk.X, pady=6)
        self.entry_engrave = tk.Entry(entry_frame_r, font=("微软雅黑", 12),
                                       relief="solid", bd=1, fg="#495057")
        self.entry_engrave.insert(0, "请输入刻字，如 L100")
        self.entry_engrave.config(fg="#adb5bd")
        self.entry_engrave.pack(side=tk.LEFT, fill=tk.X, expand=True, ipady=6)
        self.entry_engrave.bind("<FocusIn>", lambda e: self._clear_placeholder(self.entry_engrave, "请输入刻字，如 L100"))
        self.entry_engrave.bind("<FocusOut>", lambda e: self._set_placeholder(self.entry_engrave, "请输入刻字，如 L100"))
        self.entry_engrave.bind("<Return>", lambda e: self._query_engrave())
        tk.Button(entry_frame_r, text="查询", font=("微软雅黑", 11, "bold"),
                  bg="#2f9e44", fg="white", relief="flat", padx=18, pady=6,
                  cursor="hand2", bd=0, activebackground="#276d38",
                  command=self._query_engrave).pack(side=tk.LEFT, padx=(8,0))
        tk.Label(right_card, text="（支持不区分大小写，也支持回车查询）",
                 font=("微软雅黑", 8), fg="#adb5bd", bg="white").pack(anchor="w")

        # 工具按钮栏
        btn_bar = tk.Frame(self, bg="#f5f6fa", padx=16, pady=4)
        btn_bar.pack(fill=tk.X)
        tk.Button(btn_bar, text="汇总查询", font=("微软雅黑", 10),
                  bg="#868e96", fg="white", relief="flat", padx=14, pady=5,
                  cursor="hand2", bd=0, command=self._summary_query).pack(side=tk.LEFT, padx=(0,8))
        tk.Button(btn_bar, text="⟳ 刷新数据", font=("微软雅黑", 10),
                  bg="#e8590c", fg="white", relief="flat", padx=14, pady=5,
                  cursor="hand2", bd=0, command=self._manual_reload).pack(side=tk.LEFT, padx=(0,8))
        if not REMOTE_CONFIG_URL:
            tk.Button(btn_bar, text="📂 导入数据文件", font=("微软雅黑", 10),
                      bg="#5c7cfa", fg="white", relief="flat", padx=14, pady=5,
                      cursor="hand2", bd=0, command=self._import_file).pack(side=tk.LEFT, padx=(0,8))

        # 分隔线
        ttk.Separator(self, orient="horizontal").pack(fill=tk.X, padx=16, pady=4)

        # 结果区标题
        res_title = tk.Frame(self, bg="#f5f6fa", padx=16)
        res_title.pack(fill=tk.X)
        tk.Label(res_title, text="查询结果", font=("微软雅黑", 12, "bold"),
                 bg="#f5f6fa", fg="#212529").pack(side=tk.LEFT)
        self.result_count = tk.Label(res_title, text="", font=("微软雅黑", 9),
                                     bg="#f5f6fa", fg="#868e96")
        self.result_count.pack(side=tk.LEFT, padx=8)

        # 结果区域容器（表格和欢迎页共用同一个位置）
        self.result_container = tk.Frame(self, bg="#f5f6fa", padx=16, pady=4)
        self.result_container.pack(fill=tk.BOTH, expand=True)

        # 欢迎/说明页（Text组件，默认显示）
        self.welcome_frame = tk.Frame(self.result_container, bg="white", relief="solid", bd=1)
        self.welcome_text = tk.Text(self.welcome_frame, font=("微软雅黑", 10),
                                    bg="white", fg="#495057", relief="flat",
                                    wrap=tk.WORD, state=tk.DISABLED,
                                    padx=16, pady=12, cursor="arrow")
        welcome_vsb = ttk.Scrollbar(self.welcome_frame, orient="vertical",
                                     command=self.welcome_text.yview)
        self.welcome_text.configure(yscrollcommand=welcome_vsb.set)
        self.welcome_text.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        welcome_vsb.pack(side=tk.RIGHT, fill=tk.Y)
        self.welcome_frame.pack(fill=tk.BOTH, expand=True)

        # 结果表格（查询后显示，初始隐藏）
        table_frame = tk.Frame(self.result_container, bg="#f5f6fa")

        style = ttk.Style()
        style.theme_use("clam")
        style.configure("Treeview", font=("微软雅黑", 10), rowheight=26, background="white",
                         fieldbackground="white", borderwidth=0)
        style.configure("Treeview.Heading", font=("微软雅黑", 10, "bold"),
                         background="#e9ecef", foreground="#212529", relief="flat")
        style.map("Treeview", background=[("selected", "#d0ebff")])

        cols = ("机台号", "项目", "刻字")
        self.tree = ttk.Treeview(table_frame, columns=cols, show="headings")
        col_widths = {"机台号": 120, "项目": 320, "刻字": 200}
        for col in cols:
            self.tree.heading(col, text=col)
            self.tree.column(col, width=col_widths[col], anchor="center", minwidth=80)

        vsb = ttk.Scrollbar(table_frame, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=vsb.set)
        self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        vsb.pack(side=tk.RIGHT, fill=tk.Y)
        self.table_frame = table_frame

        # 显示欢迎页
        self._show_welcome()

    # ── 占位符处理 ────────────────────────────────────────
    def _clear_placeholder(self, widget, placeholder):
        if widget.get() == placeholder:
            widget.delete(0, tk.END)
            widget.config(fg="#212529")

    def _set_placeholder(self, widget, placeholder):
        if not widget.get():
            widget.insert(0, placeholder)
            widget.config(fg="#adb5bd")

    # ── 初始化数据 ────────────────────────────────────────
    def _init_data(self):
        # 优先：内置远程URL（由服务端配置，客户端无法修改）
        if REMOTE_CONFIG_URL:
            self._remote_mode = True
            self.status_text.set("正在连接数据服务器...")
            t = threading.Thread(target=self._fetch_remote_config_init, daemon=True)
            t.start()
            return

        cfg = load_config()
        saved_path = cfg.get('xlsx_path', '')

        # 本地模式：优先同目录
        if os.path.exists(DEFAULT_XLSX):
            self._set_xlsx(DEFAULT_XLSX)
        elif saved_path and os.path.exists(saved_path):
            self._set_xlsx(saved_path)
        elif os.path.exists(CACHE_XLSX):
            self._set_xlsx(CACHE_XLSX)
        else:
            self.status_text.set("未找到数据文件，请点击「导入数据文件」")

    def _set_xlsx(self, path):
        self.xlsx_path.set(path)
        save_config({'xlsx_path': path})
        self._reload_data(path)
        self._watch_mtime = self._get_mtime(path)

    def _get_mtime(self, path):
        try:
            return os.path.getmtime(path)
        except Exception:
            return None

    def _reload_data(self, path=None):
        if path is None:
            path = self.xlsx_path.get()
        self.records = load_data(path)
        count = len(self.records)
        short = os.path.basename(path)
        self.status_text.set(f"共 {count} 条记录  |  数据来源：{path}")
        self._watch_mtime = self._get_mtime(path)

    def _manual_reload(self):
        path = self.xlsx_path.get()
        if not path or not os.path.exists(path):
            messagebox.showwarning("提示", "未找到数据文件，请先导入")
            return
        self._reload_data(path)
        self._show_welcome()
        self.result_count.config(text="数据已刷新")

    # ── 导入文件 ──────────────────────────────────────────
    def _import_file(self):
        path = filedialog.askopenfilename(
            title="选择数据文件",
            filetypes=[("Excel文件", "*.xlsx *.xls"), ("所有文件", "*.*")]
        )
        if path:
            self._set_xlsx(path)
            self._show_welcome()
            self.result_count.config(text="已导入新数据文件")

    # ── 文件监控（后台线程）────────────────────────────────
    def _start_watcher(self):
        def watch():
            remote_interval = 0
            while not self._watch_stop.is_set():
                time.sleep(2)
                path = self.xlsx_path.get()
                if path and os.path.exists(path) and not self._remote_mode:
                    mtime = self._get_mtime(path)
                    if self._watch_mtime and mtime and mtime != self._watch_mtime:
                        self._watch_mtime = mtime
                        self.after(0, lambda p=path: self._auto_reload(p))
                # 远程轮询（每60秒），使用内置URL
                remote_interval += 1
                if remote_interval >= 30 and self._remote_mode and REMOTE_CONFIG_URL:
                    remote_interval = 0
                    threading.Thread(target=self._fetch_remote_config_bg, daemon=True).start()
        t = threading.Thread(target=watch, daemon=True)
        t.start()

    def _auto_reload(self, path):
        self._reload_data(path)
        self.result_count.config(text="检测到文件变化，数据已自动更新")

    # ── 远程数据方法 ──────────────────────────────────────
    def _get_data_url_from_config(self):
        """从 REMOTE_CONFIG_URL 拉取 client_config.json，返回数据文件URL"""
        try:
            # 判斷是 HTTP 還是 UNC 路徑
            if REMOTE_CONFIG_URL.startswith('http://') or REMOTE_CONFIG_URL.startswith('https://'):
                # HTTP 模式
                req = urllib.request.Request(REMOTE_CONFIG_URL,
                                             headers={"User-Agent": "MachineQueryTool/1.0"})
                with urllib.request.urlopen(req, timeout=10) as resp:
                    cfg = json.loads(resp.read().decode('utf-8'))
            else:
                # UNC 路徑模式（\\192.168.x.x\共享文件夾\client_config.json）
                unc_path = REMOTE_CONFIG_URL.replace('/', '\\')
                with open(unc_path, 'r', encoding='utf-8') as f:
                    cfg = json.load(f)
            return cfg.get('data_url', ''), ''
        except Exception as e:
            return '', str(e)

    def _fetch_remote_config_init(self):
        """启动时：先拉取config.json获取数据URL，再拉取xlsx"""
        data_url, err = self._get_data_url_from_config()
        if not data_url:
            # 降级：尝试使用缓存
            if os.path.exists(CACHE_XLSX):
                self.after(0, lambda: self._on_remote_loaded(CACHE_XLSX, False, err, startup=True))
            else:
                self.after(0, lambda: self.status_text.set(f"无法连接数据服务器（{err}）"))
            return
        changed, path, err2 = fetch_remote(data_url)
        self.after(0, lambda: self._on_remote_loaded(path, changed, err2, startup=True))

    def _fetch_remote_config_bg(self):
        """后台轮询：拉取最新数据"""
        data_url, err = self._get_data_url_from_config()
        if not data_url:
            return
        changed, path, err2 = fetch_remote(data_url)
        if changed and path:
            self.after(0, lambda: self._on_remote_loaded(path, changed, err2, startup=False))

    def _on_remote_loaded(self, path, changed, err, startup=False):
        """远程数据加载完成后更新UI（主线程）"""
        if path and os.path.exists(path):
            self.records = load_data(path)
            count = len(self.records)
            if startup:
                self.status_text.set(f"共 {count} 条记录  |  数据已就绪")
            elif changed:
                self.status_text.set(f"共 {count} 条记录  |  数据已自动更新")
                self.result_count.config(text="数据已自动同步")
        elif err:
            if os.path.exists(CACHE_XLSX):
                self.records = load_data(CACHE_XLSX)
                self.status_text.set(f"网络异常，使用本地缓存（共 {len(self.records)} 条）")
            else:
                self.status_text.set(f"加载失败，请检查网络连接")

    # ── 查询逻辑 ──────────────────────────────────────────
    def _query_machine(self):
        keyword = self.entry_machine.get().strip()
        placeholder = "请输入机台号，如 A01"
        if not keyword or keyword == placeholder:
            messagebox.showwarning("提示", "请输入机台号")
            return
        keyword_up = keyword.upper()
        results = [(m, p, e) for m, p, e in self.records if m.upper() == keyword_up]
        self._show_results(results, f"机台号「{keyword}」")

    def _query_engrave(self):
        keyword = self.entry_engrave.get().strip()
        placeholder = "请输入刻字，如 L100"
        if not keyword or keyword == placeholder:
            messagebox.showwarning("提示", "请输入刻字")
            return
        keyword_up = keyword.upper()
        results = [(m, p, e) for m, p, e in self.records if keyword_up in e.upper()]
        self._show_results(results, f"刻字「{keyword}」")

    def _show_results(self, results, label):
        # 切换到表格视图
        self.welcome_frame.pack_forget()
        self.table_frame.pack(fill=tk.BOTH, expand=True)

        for item in self.tree.get_children():
            self.tree.delete(item)
        if results:
            for i, (m, p, e) in enumerate(results):
                tag = "even" if i % 2 == 0 else "odd"
                self.tree.insert("", tk.END, values=(m, p, e), tags=(tag,))
            self.tree.tag_configure("even", background="white")
            self.tree.tag_configure("odd", background="#f8f9fa")
            self.result_count.config(text=f"查询 {label}，共找到 {len(results)} 条记录")
        else:
            self.tree.insert("", tk.END, values=("—", f"未找到 {label} 的记录", "—"))
            self.result_count.config(text=f"查询 {label}，未找到记录")

    def _clear_results(self):
        for item in self.tree.get_children():
            self.tree.delete(item)
        self.result_count.config(text="")
        self._show_welcome()

    def _summary_query(self):
        if not self.records:
            messagebox.showwarning("提示", "未加载数据，请先导入数据文件")
            return
        # 按项目名统计机台数
        from collections import Counter, defaultdict
        counter = Counter(p for _, p, _ in self.records if p)
        total = sum(counter.values())

        # 三级解析：大项目（BD6/23S）→ 产品名（MC/TOP/BTM）→ 工序（1.1/1.2L等）
        # 项目名格式：如 "BD6 MC1.1"、"BD6 TOP1.2L"
        import re
        def parse_proj(proj):
            parts = proj.split(None, 1)  # 最多分成两部分
            big = parts[0] if parts else proj
            if len(parts) > 1:
                m = re.match(r'^([A-Za-z]+)(.*)', parts[1])
                if m:
                    return big, m.group(1), m.group(2)
                return big, parts[1], ''
            return big, '', ''

        # 建立三级结构
        from collections import defaultdict
        tree = defaultdict(lambda: defaultdict(dict))
        for proj, cnt in counter.items():
            big, prod, proc = parse_proj(proj)
            tree[big][prod][proj] = cnt

        # 排序键：大项目按总台数降序，产品名按字母，工序按字母
        sorted_big = sorted(tree.keys(), key=lambda b: sum(sum(v.values()) for v in tree[b].values()), reverse=True)

        # 切换到欢迎页视图显示汇总
        self.table_frame.pack_forget()
        self.welcome_frame.pack(fill=tk.BOTH, expand=True)

        self.welcome_text.config(state=tk.NORMAL)
        self.welcome_text.delete("1.0", tk.END)

        self.welcome_text.tag_configure("title",    font=("微软雅黑", 12, "bold"), foreground="#1a1a2e", spacing1=4,  spacing3=8)
        self.welcome_text.tag_configure("total",    font=("微软雅黑", 10),         foreground="#868e96", spacing1=0,  spacing3=10)
        self.welcome_text.tag_configure("big",      font=("微软雅黑", 11, "bold"), foreground="#1864ab", spacing1=12, spacing3=2, lmargin1=2)
        self.welcome_text.tag_configure("prod",     font=("微软雅黑", 10, "bold"), foreground="#2f9e44", spacing1=6,  spacing3=1, lmargin1=16)
        self.welcome_text.tag_configure("proc",     font=("微软雅黑", 10),         foreground="#212529", spacing1=2,  lmargin1=32, lmargin2=32)
        self.welcome_text.tag_configure("proc_num", font=("微软雅黑", 10, "bold"), foreground="#1971c2")

        self.welcome_text.insert(tk.END, "各项目机台数汇总\n", "title")
        self.welcome_text.insert(tk.END, f"共 {len(counter)} 个项目，合计 {total} 台机\n", "total")

        for big in sorted_big:
            big_total = sum(sum(v.values()) for v in tree[big].values())
            self.welcome_text.insert(tk.END, f"▍{big}  共 {big_total} 台\n", "big")
            for prod in sorted(tree[big].keys()):
                prod_total = sum(tree[big][prod].values())
                self.welcome_text.insert(tk.END, f"  [{prod}]  共 {prod_total} 台\n", "prod")
                for proj in sorted(tree[big][prod].keys()):
                    cnt = tree[big][prod][proj]
                    self.welcome_text.insert(tk.END, f"    {proj}：", "proc")
                    self.welcome_text.insert(tk.END, f"{cnt} 台\n", "proc_num")

        self.welcome_text.config(state=tk.DISABLED)
        self.result_count.config(text=f"汇总完成，共 {len(counter)} 个项目")

    def _show_welcome(self):
        # 切换到欢迎页视图
        self.table_frame.pack_forget()
        self.welcome_frame.pack(fill=tk.BOTH, expand=True)

        self.welcome_text.config(state=tk.NORMAL)
        self.welcome_text.delete("1.0", tk.END)

        # 配置文字样式
        self.welcome_text.tag_configure("title", font=("微软雅黑", 11, "bold"), foreground="#212529", spacing1=4, spacing3=6)
        self.welcome_text.tag_configure("item", font=("微软雅黑", 10), foreground="#495057", spacing1=3, lmargin1=8, lmargin2=24)
        self.welcome_text.tag_configure("sub_title", font=("微软雅黑", 11, "bold"), foreground="#212529", spacing1=14, spacing3=6)
        self.welcome_text.tag_configure("tip", font=("微软雅黑", 10), foreground="#495057", spacing1=3, lmargin1=8, lmargin2=24)

        self.welcome_text.insert(tk.END, "使用说明\n", "title")
        self.welcome_text.insert(tk.END, "① 在左上角输入机台号（如 A01），点击「查询」或按回车，显示该机台的项目和刻字\n", "item")
        self.welcome_text.insert(tk.END, "② 在右上角输入刻字（如 L100），点击「查询」或按回车，显示所有对应机台号和项目\n", "item")
        self.welcome_text.insert(tk.END, "③ 点击「刷新数据」可重新读取 Excel 文件中的最新数据\n", "item")
        self.welcome_text.insert(tk.END, "④ 修改 Excel 后无需任何操作，程序检测到变化后自动更新数据\n", "item")

        self.welcome_text.insert(tk.END, "\n数据维护提示\n", "sub_title")
        self.welcome_text.insert(tk.END, "• Excel 文件与程序放同一目录时自动加载，无需任何设置\n", "tip")
        self.welcome_text.insert(tk.END, "• 不在同一目录时，点击「导入数据文件」选择 xlsx 文件，程序会记住该路径\n", "tip")
        self.welcome_text.insert(tk.END, "• 之后只要修改 Excel 并保存，程序 2 秒内自动检测并同步最新数据，无需手动刷新\n", "tip")

        self.welcome_text.config(state=tk.DISABLED)

    # ── 关闭 ──────────────────────────────────────────────
    def _on_close(self):
        self._watch_stop.set()
        self.destroy()

if __name__ == "__main__":
    app = App()
    app.mainloop()
