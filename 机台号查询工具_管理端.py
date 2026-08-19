import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import os, sys, json, threading, base64, urllib.request, urllib.error, hashlib, datetime

# ── 路径工具 ──────────────────────────────────────────────
def get_base_dir():
    if getattr(sys, 'frozen', False):
        return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.abspath(__file__))

SERVER_CONFIG = os.path.join(get_base_dir(), 'server_config.json')

def load_server_config():
    if os.path.exists(SERVER_CONFIG):
        try:
            with open(SERVER_CONFIG, 'r', encoding='utf-8') as f:
                return json.load(f)
        except Exception:
            pass
    return {}

def save_server_config(data):
    with open(SERVER_CONFIG, 'w', encoding='utf-8') as f:
        json.dump(data, f, ensure_ascii=False, indent=2)

# ── GitHub API ────────────────────────────────────────────
def github_upload(token, owner, repo, path_in_repo, local_file, branch='main'):
    import urllib.parse
    path_encoded = '/'.join(urllib.parse.quote(p, safe='') for p in path_in_repo.split('/'))
    api = f"https://api.github.com/repos/{owner}/{repo}/contents/{path_encoded}"
    headers = {
        "Authorization": f"token {token}",
        "Accept": "application/vnd.github.v3+json",
        "User-Agent": "MachineQueryServer/1.0",
        "Content-Type": "application/json"
    }
    with open(local_file, 'rb') as f:
        content_b64 = base64.b64encode(f.read()).decode('utf-8')
    sha = None
    try:
        req = urllib.request.Request(api, headers=headers)
        with urllib.request.urlopen(req, timeout=10) as resp:
            sha = json.loads(resp.read()).get('sha')
    except urllib.error.HTTPError as e:
        if e.code != 404:
            raise
    body = {"message": f"update {path_in_repo}", "content": content_b64, "branch": branch}
    if sha:
        body["sha"] = sha
    req = urllib.request.Request(api, data=json.dumps(body, ensure_ascii=False).encode('utf-8'), headers=headers, method='PUT')
    with urllib.request.urlopen(req, timeout=20) as resp:
        return json.loads(resp.read())

def github_upload_json(token, owner, repo, path_in_repo, obj, branch='main'):
    import tempfile
    tmp = tempfile.NamedTemporaryFile(mode='w', suffix='.json', encoding='utf-8', delete=False)
    json.dump(obj, tmp, ensure_ascii=False, indent=2)
    tmp.close()
    try:
        result = github_upload(token, owner, repo, path_in_repo, tmp.name, branch)
    finally:
        os.unlink(tmp.name)
    return result

# ── 云服务器上传（SCP/SFTP via paramiko，或 HTTP PUT）─────
def cloud_upload_http(url, local_file, auth_token=''):
    """向云服务器 HTTP PUT 上传文件"""
    with open(local_file, 'rb') as f:
        data = f.read()
    headers = {'Content-Type': 'application/octet-stream'}
    if auth_token:
        headers['Authorization'] = f'Bearer {auth_token}'
    req = urllib.request.Request(url, data=data, headers=headers, method='PUT')
    with urllib.request.urlopen(req, timeout=30) as resp:
        return resp.read()

def cloud_upload_json_http(url, obj, auth_token=''):
    """向云服务器 HTTP PUT 上传 JSON"""
    data = json.dumps(obj, ensure_ascii=False, indent=2).encode('utf-8')
    headers = {'Content-Type': 'application/json'}
    if auth_token:
        headers['Authorization'] = f'Bearer {auth_token}'
    req = urllib.request.Request(url, data=data, headers=headers, method='PUT')
    with urllib.request.urlopen(req, timeout=30) as resp:
        return resp.read()

# ── 主 UI ─────────────────────────────────────────────────
class ServerApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("机台号查询工具 · 管理端")
        self.geometry("760x660")
        self.minsize(700, 580)
        self.configure(bg="#f5f6fa")
        self.resizable(True, True)
        self.cfg = load_server_config()
        self._build_ui()
        self._refresh_status()

    def _build_ui(self):
        # 标题栏
        header = tk.Frame(self, bg="#1a1a2e", pady=12)
        header.pack(fill=tk.X)
        tk.Label(header, text="机台号查询工具 · 管理端",
                 font=("微软雅黑", 16, "bold"), bg="#1a1a2e", fg="white").pack(side=tk.LEFT, padx=24)
        tk.Label(header, text="（此程序仅供管理员使用，请勿分发）",
                 font=("微软雅黑", 9), bg="#1a1a2e", fg="#868e96").pack(side=tk.LEFT)

        # 主体滚动区
        outer = tk.Frame(self, bg="#f5f6fa")
        outer.pack(fill=tk.BOTH, expand=True)

        canvas = tk.Canvas(outer, bg="#f5f6fa", highlightthickness=0)
        vsb = ttk.Scrollbar(outer, orient="vertical", command=canvas.yview)
        canvas.configure(yscrollcommand=vsb.set)
        vsb.pack(side=tk.RIGHT, fill=tk.Y)
        canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        self.body = tk.Frame(canvas, bg="#f5f6fa", padx=20, pady=14)
        win_id = canvas.create_window((0, 0), window=self.body, anchor="nw")

        def on_configure(e):
            canvas.configure(scrollregion=canvas.bbox("all"))
        def on_canvas_resize(e):
            canvas.itemconfig(win_id, width=e.width)

        self.body.bind("<Configure>", on_configure)
        canvas.bind("<Configure>", on_canvas_resize)
        canvas.bind_all("<MouseWheel>", lambda e: canvas.yview_scroll(-1*(e.delta//120), "units"))

        self._build_mode_selector()
        self._build_xlsx_row()
        self._build_push_button()
        self._build_log()

        # 状态栏
        self.status_var = tk.StringVar(value="就绪")
        tk.Label(self, textvariable=self.status_var, font=("微软雅黑", 9),
                 bg="#e9ecef", fg="#495057", anchor="w", padx=12, pady=4).pack(fill=tk.X, side=tk.BOTTOM)

    def _build_mode_selector(self):
        """推送模式选择 + 对应设置区"""
        mode_frame = tk.LabelFrame(self.body, text="推送方式", font=("微软雅黑", 10, "bold"),
                                   fg="#1971c2", bg="white", relief="solid", bd=1, padx=16, pady=10)
        mode_frame.pack(fill=tk.X, pady=(0, 10))

        self.mode_var = tk.StringVar(value=self.cfg.get('mode', 'github'))

        rb_frame = tk.Frame(mode_frame, bg="white")
        rb_frame.pack(fill=tk.X, pady=(0, 10))
        tk.Radiobutton(rb_frame, text="GitHub 仓库", variable=self.mode_var, value="github",
                       font=("微软雅黑", 10), bg="white", fg="#1971c2",
                       command=self._on_mode_change).pack(side=tk.LEFT, padx=(0,24))
        tk.Radiobutton(rb_frame, text="云服务器 (HTTP)", variable=self.mode_var, value="cloud",
                       font=("微软雅黑", 10), bg="white", fg="#2f9e44",
                       command=self._on_mode_change).pack(side=tk.LEFT)

        # GitHub 设置面板
        self.github_frame = tk.Frame(mode_frame, bg="white")
        self._build_github_panel(self.github_frame)

        # 云服务器设置面板
        self.cloud_frame = tk.Frame(mode_frame, bg="white")
        self._build_cloud_panel(self.cloud_frame)

        self._on_mode_change()

    def _build_github_panel(self, parent):
        def row(label, var, show=''):
            f = tk.Frame(parent, bg="white")
            f.pack(fill=tk.X, pady=3)
            tk.Label(f, text=label, font=("微软雅黑", 10), bg="white",
                     width=16, anchor="e").pack(side=tk.LEFT)
            e = tk.Entry(f, textvariable=var, font=("微软雅黑", 10),
                         relief="solid", bd=1, show=show)
            e.pack(side=tk.LEFT, fill=tk.X, expand=True, ipady=5, padx=(6,0))

        self.var_token  = tk.StringVar(value=self.cfg.get('token', ''))
        self.var_owner  = tk.StringVar(value=self.cfg.get('owner', ''))
        self.var_repo   = tk.StringVar(value=self.cfg.get('repo', ''))
        self.var_branch = tk.StringVar(value=self.cfg.get('branch', 'main'))

        row("Personal Token：", self.var_token, show='*')
        row("GitHub 用户名：",   self.var_owner)
        row("仓库名：",          self.var_repo)
        row("分支：",            self.var_branch)

        hint = tk.Frame(parent, bg="#eef9ee", relief="solid", bd=1)
        hint.pack(fill=tk.X, pady=(6,2))
        tk.Label(hint,
                 text="Token 获取：GitHub → Settings → Developer settings → Personal access tokens → 勾选 repo 权限",
                 font=("微软雅黑", 8), bg="#eef9ee", fg="#2f9e44",
                 justify="left", padx=8, pady=4, wraplength=680).pack(anchor="w")

        tk.Button(parent, text="保存 GitHub 设置", font=("微软雅黑", 10, "bold"),
                  bg="#1971c2", fg="white", relief="flat", padx=14, pady=4,
                  cursor="hand2", command=self._save_github).pack(anchor="e", pady=(8,0))

    def _build_cloud_panel(self, parent):
        f = tk.Frame(parent, bg="white")
        f.pack(fill=tk.X, pady=3)
        tk.Label(f, text="文件夾地址：", font=("微软雅黑", 10), bg="white",
                 width=14, anchor="e").pack(side=tk.LEFT)
        self.var_cloud_folder = tk.StringVar(value=self.cfg.get('cloud_folder', ''))
        tk.Entry(f, textvariable=self.var_cloud_folder, font=("微软雅黑", 10),
                 relief="solid", bd=1).pack(side=tk.LEFT, fill=tk.X, expand=True, ipady=5, padx=(6,0))

        hint = tk.Frame(parent, bg="#fff4e0", relief="solid", bd=1)
        hint.pack(fill=tk.X, pady=(6,2))
        tk.Label(hint,
                 text="支持兩種格式：\n1. HTTP 地址：http://www.xx.com/jitaihao\n2. 內網共享：//192.168.10.236/共享文件夾",
                 font=("微软雅黑", 8), bg="#fff4e0", fg="#e67700",
                 justify="left", padx=8, pady=4, wraplength=680).pack(anchor="w")

        tk.Button(parent, text="保存雲服務器設置", font=("微软雅黑", 10, "bold"),
                  bg="#2f9e44", fg="white", relief="flat", padx=14, pady=4,
                  cursor="hand2", command=self._save_cloud).pack(anchor="e", pady=(8,0))

    def _on_mode_change(self):
        if self.mode_var.get() == 'github':
            self.cloud_frame.pack_forget()
            self.github_frame.pack(fill=tk.X)
        else:
            self.github_frame.pack_forget()
            self.cloud_frame.pack(fill=tk.X)

    def _build_xlsx_row(self):
        sec = tk.LabelFrame(self.body, text="数据文件", font=("微软雅黑", 10, "bold"),
                            fg="#2f9e44", bg="white", relief="solid", bd=1, padx=16, pady=10)
        sec.pack(fill=tk.X, pady=(0, 10))

        f = tk.Frame(sec, bg="white")
        f.pack(fill=tk.X)
        tk.Label(f, text="xlsx 文件：", font=("微软雅黑", 10), bg="white",
                 width=10, anchor="e").pack(side=tk.LEFT)
        self.var_xlsx = tk.StringVar(value=self.cfg.get('xlsx_path', ''))
        tk.Entry(f, textvariable=self.var_xlsx, font=("微软雅黑", 10),
                 relief="solid", bd=1, state="readonly").pack(side=tk.LEFT, fill=tk.X, expand=True, ipady=5, padx=(6,0))
        tk.Button(f, text="浏览", font=("微软雅黑", 9),
                  bg="#5c7cfa", fg="white", relief="flat", padx=10, pady=4,
                  cursor="hand2", command=self._browse_xlsx).pack(side=tk.LEFT, padx=(6,0))

    def _build_push_button(self):
        f = tk.Frame(self.body, bg="#f5f6fa")
        f.pack(fill=tk.X, pady=(0, 10))
        tk.Button(f, text="▲  推送数据（客户端将自动更新）",
                  font=("微软雅黑", 12, "bold"),
                  bg="#e67700", fg="white", relief="flat", padx=24, pady=10,
                  cursor="hand2", command=self._push_data).pack(side=tk.LEFT)

    def _build_log(self):
        sec = tk.LabelFrame(self.body, text="推送日志", font=("微软雅黑", 10, "bold"),
                            fg="#495057", bg="white", relief="solid", bd=1, padx=14, pady=10)
        sec.pack(fill=tk.BOTH, expand=True, pady=(0, 6))

        self.log_text = tk.Text(sec, font=("Consolas", 9), bg="#1e1e2e", fg="#a9b1d6",
                                relief="flat", state=tk.DISABLED, height=10, wrap=tk.WORD)
        vsb = ttk.Scrollbar(sec, orient="vertical", command=self.log_text.yview)
        self.log_text.configure(yscrollcommand=vsb.set)
        self.log_text.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        vsb.pack(side=tk.RIGHT, fill=tk.Y)

    # ── 辅助 ──────────────────────────────────────────────
    def _log(self, msg, color="#a9b1d6"):
        ts = datetime.datetime.now().strftime("%H:%M:%S")
        self.log_text.config(state=tk.NORMAL)
        tag = f"c_{color.replace('#','')}"
        self.log_text.tag_configure(tag, foreground=color)
        self.log_text.insert(tk.END, f"[{ts}] {msg}\n", tag)
        self.log_text.see(tk.END)
        self.log_text.config(state=tk.DISABLED)

    def _save_github(self):
        self.cfg.update({
            'mode':   'github',
            'token':  self.var_token.get().strip(),
            'owner':  self.var_owner.get().strip(),
            'repo':   self.var_repo.get().strip(),
            'branch': self.var_branch.get().strip() or 'main',
        })
        save_server_config(self.cfg)
        self._log("GitHub 设置已保存", "#7ec8e3")
        self.status_var.set("GitHub 设置已保存")
        messagebox.showinfo("保存成功", "GitHub 设置已保存")

    def _save_cloud(self):
        self.cfg.update({
            'mode':         'cloud',
            'cloud_folder': self.var_cloud_folder.get().strip().rstrip('/'),
        })
        save_server_config(self.cfg)
        self._log("雲服務器設置已保存", "#7ec8e3")
        self.status_var.set("雲服務器設置已保存")
        messagebox.showinfo("保存成功", "雲服務器設置已保存")

    def _browse_xlsx(self):
        path = filedialog.askopenfilename(
            title="选择数据文件",
            filetypes=[("Excel文件", "*.xlsx *.xls"), ("所有文件", "*.*")]
        )
        if path:
            self.var_xlsx.set(path)
            self.cfg['xlsx_path'] = path
            save_server_config(self.cfg)

    def _push_data(self):
        mode = self.mode_var.get()
        xlsx = self.var_xlsx.get().strip()
        if not xlsx or not os.path.exists(xlsx):
            messagebox.showwarning("提示", "请先选择要推送的 xlsx 数据文件")
            return

        self.cfg['mode'] = mode
        save_server_config(self.cfg)

        if mode == 'github':
            self._push_github(xlsx)
        else:
            self._push_cloud(xlsx)

    def _push_github(self, xlsx):
        token  = self.var_token.get().strip()
        owner  = self.var_owner.get().strip()
        repo   = self.var_repo.get().strip()
        branch = self.var_branch.get().strip() or 'main'
        if not all([token, owner, repo]):
            messagebox.showwarning("提示", "请先填写并保存 GitHub 设置")
            return

        xlsx_name = os.path.basename(xlsx)
        self._log(f"[GitHub] 推送：{xlsx_name} → {owner}/{repo} [{branch}]", "#ffd700")
        self.status_var.set("正在推送...")

        def do():
            try:
                self.after(0, lambda: self._log("  上传 xlsx ...", "#a9b1d6"))
                github_upload(token, owner, repo, xlsx_name, xlsx, branch)
                self.after(0, lambda: self._log("  ✓ xlsx 上传成功", "#9ece6a"))

                raw_url    = f"https://raw.githubusercontent.com/{owner}/{repo}/{branch}/{xlsx_name}"
                config_obj = {"data_url": raw_url, "version": 1}
                self.after(0, lambda: self._log("  上传 client_config.json ...", "#a9b1d6"))
                github_upload_json(token, owner, repo, "client_config.json", config_obj, branch)
                self.after(0, lambda: self._log("  ✓ client_config.json 上传成功", "#9ece6a"))

                config_url = f"https://raw.githubusercontent.com/{owner}/{repo}/{branch}/client_config.json"
                self.cfg['remote_config_url'] = config_url
                save_server_config(self.cfg)

                self.after(0, lambda: self._log(f"推送完成！客户端URL：{config_url}", "#7ec8e3"))
                self.after(0, lambda: self.status_var.set("推送完成"))
                self.after(0, lambda: self._show_client_url(config_url))
            except Exception as e:
                m = str(e)
                self.after(0, lambda: self._log(f"  ✗ 失败：{m}", "#f7768e"))
                self.after(0, lambda: self.status_var.set("推送失败"))
                self.after(0, lambda: messagebox.showerror("推送失败", m))

        threading.Thread(target=do, daemon=True).start()

    def _push_cloud(self, xlsx):
        folder = self.var_cloud_folder.get().strip().rstrip('/')
        if not folder:
            messagebox.showwarning("提示", "請先填寫並保存雲服務器設置（文件夾地址）")
            return

        xlsx_name = os.path.basename(xlsx)
        
        # 判斷是 HTTP 還是 UNC 路徑
        if folder.startswith('http://') or folder.startswith('https://'):
            # HTTP 模式：拼接 URL
            xlsx_url = f"{folder}/{xlsx_name}"
            config_url = f"{folder}/client_config.json"
            mode_desc = "HTTP"
        else:
            # UNC 路徑模式：拼接 Windows 路徑
            # 統一轉為 \\ 開頭
            unc_folder = folder.replace('/', '\\')
            if not unc_folder.startswith('\\\\'):
                unc_folder = '\\\\' + unc_folder.lstrip('\\')
            xlsx_url = f"{unc_folder}\\{xlsx_name}"
            config_url = f"{unc_folder}\\client_config.json"
            mode_desc = "內網共享"

        self._log(f"[{mode_desc}] 文件夾：{folder}", "#ffd700")
        self._log(f"  數據路徑：{xlsx_url}", "#a9b1d6")

        # client_config.json 只含模式和數據URL
        config_obj = {
            "mode": "cloud",
            "folder": folder,
            "xlsx_name": xlsx_name,
            "data_url": xlsx_url
        }

        self.cfg['remote_config_url'] = config_url
        self.cfg['cloud_folder'] = folder
        save_server_config(self.cfg)

        self._log(f"✓ 設置完成！客戶端配置路徑：{config_url}", "#9ece6a")
        
        # UNC 模式：自動複製文件到共享文件夾
        if mode_desc == "內網共享":
            try:
                # 確保目標文件夾存在
                if not os.path.exists(unc_folder):
                    self._log(f"✗ 無法訪問共享文件夾：{unc_folder}", "#ff6b6b")
                    self.status_var.set("推送失敗")
                    return
                
                # 複製 xlsx 文件
                import shutil
                shutil.copy2(xlsx, xlsx_url)
                self._log(f"✓ 已複製 xlsx 文件到：{xlsx_url}", "#9ece6a")
                
                # 生成並保存 client_config.json
                with open(config_url, 'w', encoding='utf-8') as f:
                    json.dump(config_obj, f, ensure_ascii=False, indent=2)
                self._log(f"✓ 已生成配置文件到：{config_url}", "#9ece6a")
                
                self._log("✓ 推送完成！客戶端可以立即同步數據", "#9ece6a")
                self.status_var.set("推送成功")
            except Exception as e:
                self._log(f"✗ 推送失敗：{e}", "#ff6b6b")
                self.status_var.set("推送失敗")
        else:
            # HTTP 模式：提示手動上傳
            self._log("注意：請手動將 xlsx 文件和 client_config.json 上傳到服務器文件夾", "#ffd700")
            self.status_var.set("設置完成")
            self._show_client_url_cloud(config_url, config_obj, xlsx)

    def _show_client_url_cloud(self, config_url, config_obj, xlsx):
        """雲服務器模式：生成 client_config.json 並提示用戶上傳"""
        # 將 client_config.json 保存到本地（同 xlsx 目錄）
        local_cfg = os.path.join(os.path.dirname(xlsx), 'client_config.json')
        with open(local_cfg, 'w', encoding='utf-8') as f:
            json.dump(config_obj, f, ensure_ascii=False, indent=2)

        win = tk.Toplevel(self)
        win.title("雲服務器設置 · 客戶端配置")
        win.geometry("700x420")
        win.configure(bg="#f5f6fa")
        win.grab_set()

        tk.Label(win, text="設置完成！", font=("微软雅黑", 13, "bold"),
                 bg="#f5f6fa", fg="#2f9e44").pack(pady=(16,4))
        tk.Label(win, text="請按以下步驟操作：",
                 font=("微软雅黑", 9), bg="#f5f6fa", fg="#495057").pack(padx=20)

        steps = tk.Frame(win, bg="#fff4e0", relief="solid", bd=1)
        steps.pack(fill=tk.X, padx=20, pady=8)

        folder = config_obj.get('folder', '')
        xlsx_name = config_obj.get('xlsx_name', '')
        tk.Label(steps,
            text=f"1. 將以下兩個文件上傳到服務器文件夾（{folder}）：\n"
                 f"   • {xlsx_name}  （xlsx 數據文件）\n"
                 f"   • client_config.json  （已生成到 {local_cfg}）\n\n"
                 f"2. 確認可以通過瀏覽器訪問以下 URL：\n"
                 f"   {folder}/{xlsx_name}\n"
                 f"   {config_url}\n\n"
                 f"3. 將客戶端配置URL寫入客戶端代碼 REMOTE_CONFIG_URL 並重新打包",
            font=("微软雅黑", 9), bg="#fff4e0", fg="#495057",
            justify="left", padx=12, pady=10, wraplength=640).pack(anchor="w")

        uf = tk.Frame(win, bg="#e8f4fd", relief="solid", bd=1)
        uf.pack(fill=tk.X, padx=20, pady=(0,8))
        tk.Label(uf, text="客戶端配置URL：", font=("微软雅黑", 9), bg="#e8f4fd",
                 fg="#495057", padx=8).pack(side=tk.LEFT)
        ue = tk.Entry(uf, font=("Consolas", 9), bg="#e8f4fd", fg="#1971c2", relief="flat")
        ue.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0,8), ipady=5)
        ue.insert(0, config_url)
        ue.config(state="readonly")

        def copy_url():
            self.clipboard_clear()
            self.clipboard_append(config_url)
            messagebox.showinfo("已複製", "URL 已複製到剪貼板")

        def open_folder():
            os.startfile(os.path.dirname(xlsx))

        btn_f = tk.Frame(win, bg="#f5f6fa")
        btn_f.pack(pady=6)
        tk.Button(btn_f, text="複製URL", font=("微软雅黑", 10, "bold"),
                  bg="#1971c2", fg="white", relief="flat", padx=14, pady=5,
                  cursor="hand2", command=copy_url).pack(side=tk.LEFT, padx=6)
        tk.Button(btn_f, text="打開文件夾", font=("微软雅黑", 10),
                  bg="#5c7cfa", fg="white", relief="flat", padx=14, pady=5,
                  cursor="hand2", command=open_folder).pack(side=tk.LEFT, padx=6)

    def _show_client_url(self, url):
        win = tk.Toplevel(self)
        win.title("推送成功 · 客户端配置")
        win.geometry("660x320")
        win.configure(bg="#f5f6fa")
        win.grab_set()

        tk.Label(win, text="推送成功！", font=("微软雅黑", 13, "bold"),
                 bg="#f5f6fa", fg="#2f9e44").pack(pady=(16,4))
        tk.Label(win, text="将以下 URL 写入客户端代码的 REMOTE_CONFIG_URL，然后重新打包客户端 EXE：",
                 font=("微软雅黑", 9), bg="#f5f6fa", fg="#495057", wraplength=620).pack(padx=20)

        uf = tk.Frame(win, bg="#e8f4fd", relief="solid", bd=1)
        uf.pack(fill=tk.X, padx=20, pady=8)
        ue = tk.Entry(uf, font=("Consolas", 9), bg="#e8f4fd", fg="#1971c2", relief="flat")
        ue.pack(fill=tk.X, padx=8, ipady=6)
        ue.insert(0, url)
        ue.config(state="readonly")

        tk.Label(win,
            text="打包步骤：\n"
                 "1. 用 IDE 打开 机台号查询工具.py\n"
                 '2. 找到 REMOTE_CONFIG_URL = "" 这一行，改为上方 URL\n'
                 "3. 重新运行打包命令生成客户端 EXE，分发给用户",
            font=("微软雅黑", 9), bg="#f5f6fa", fg="#495057",
            justify="left", anchor="w").pack(fill=tk.X, padx=20, pady=(0,8))

        def copy_url():
            self.clipboard_clear()
            self.clipboard_append(url)
            messagebox.showinfo("已复制", "URL 已复制到剪贴板")

        tk.Button(win, text="复制 URL", font=("微软雅黑", 10, "bold"),
                  bg="#1971c2", fg="white", relief="flat", padx=18, pady=6,
                  cursor="hand2", command=copy_url).pack(pady=6)

    def _refresh_status(self):
        url = self.cfg.get('remote_config_url', '')
        mode = self.cfg.get('mode', 'github')
        if url:
            self._log(f"[{mode}] 已配置客户端URL：{url}", "#7ec8e3")
        else:
            self._log("尚未推送数据，请配置推送方式后点击「推送数据」", "#ffd700")


if __name__ == "__main__":
    app = ServerApp()
    app.mainloop()
