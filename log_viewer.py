import datetime
import ctypes
import ctypes.wintypes
import fnmatch
import json
import os
import random
import re
import signal
import socket
import subprocess
import sys
import tkinter as tk
from tkinter import ttk, messagebox, simpledialog


BASE_DIR = os.path.dirname(os.path.abspath(__file__))
LOG_DIR = os.path.join(BASE_DIR, "logs")
AUTO_MONITOR = os.path.join(BASE_DIR, "auto_monitor.py")
SCHEDULE_MONITOR = os.path.join(BASE_DIR, "schedule_monitor.py")
DASHBOARD_SERVER = os.path.join(BASE_DIR, "dashboard_server.py")
PYTHON_EXE = os.path.join(BASE_DIR, ".venv", "Scripts", "python.exe")
PYTHONW_EXE = os.path.join(BASE_DIR, ".venv", "Scripts", "pythonw.exe")
SCHEDULE_PID_FILE = os.path.join(LOG_DIR, "schedule_monitor.pid")
DASHBOARD_PID_FILE = os.path.join(LOG_DIR, "dashboard_server.pid")
DASHBOARD_PORT = int(os.environ.get("QC_DASHBOARD_PORT", "8765"))
REFRESH_MS = 2000
TAIL_BYTES = 240_000
MAX_LOCAL_ROOMS = int(os.environ.get("QC_MAX_LOCAL_ROOMS", "4"))
TEST_LOG_PATTERNS = (
    "auto_monitor_manual_*.log",
    "manual_test_*.stop",
    "dashboard_server_manual_*.log",
    "dashboard_server_manual_*_err.log",
    "schedule_monitor_manual_*.log",
    "schedule_monitor_manual_*_err.log",
)
ASR_MODE_CHOICES = {
    "SenseVoiceSmall 本地增强": "sensevoice",
    "智能兜底（云端优先）": "hybrid",
    "阿里云百炼": "aliyun",
    "本地 Whisper": "local",
}

RECONNECT_WORDS = ("自动刷新取流", "刷新直播流", "断流重连", "重连中", "切片失败")
RECOVER_WORDS = ("重连成功", "直播流已恢复", "断流已恢复", "录制恢复")
WARNING_WORDS = ("WARNING", "WARN", "警告", "等待")
ERROR_WORDS = ("ERROR", "Traceback", "Exception", "异常", "错误", "FileNotFoundError", "长时间断流", "录制失败")
DONE_WORDS = ("REPORT_PATH=", "Excel 保存成功", "任务完成", "已完成")
KEY_LOG_WORDS = (
    "ASR来源",
    "当前10秒文本",
    "综合30秒文本",
    "综合20秒文本",
    "综合10秒文本",
    "发现问题",
    "正常 |",
    "报告数据已保存",
    "REPORT_PATH=",
    "Excel 保存成功",
    "重连成功",
    "断流重连",
)
NOISY_PREFIXES = ("W0000", "INFO: Created TensorFlow", "WARNING: All log messages")
SYSTEM_LOG_LABELS = {
    "schedule_monitor.log": "排播监听",
    "schedule_monitor_stdout.log": "调度输出",
    "schedule_monitor_stderr.log": "调度错误",
    "dashboard_server_stdout.log": "看板服务",
    "dashboard_server_stderr.log": "看板错误",
}
RUNNING_STATUSES = {"运行中/近期活跃", "运行中/已恢复", "断流重连中"}


class MEMORYSTATUSEX(ctypes.Structure):
    _fields_ = [
        ("dwLength", ctypes.c_ulong),
        ("dwMemoryLoad", ctypes.c_ulong),
        ("ullTotalPhys", ctypes.c_ulonglong),
        ("ullAvailPhys", ctypes.c_ulonglong),
        ("ullTotalPageFile", ctypes.c_ulonglong),
        ("ullAvailPageFile", ctypes.c_ulonglong),
        ("ullTotalVirtual", ctypes.c_ulonglong),
        ("ullAvailVirtual", ctypes.c_ulonglong),
        ("ullAvailExtendedVirtual", ctypes.c_ulonglong),
    ]


def _filetime_to_int(filetime):
    return (filetime.dwHighDateTime << 32) + filetime.dwLowDateTime


def read_system_cpu_times():
    if os.name != "nt":
        return None
    idle = ctypes.wintypes.FILETIME()
    kernel = ctypes.wintypes.FILETIME()
    user = ctypes.wintypes.FILETIME()
    ok = ctypes.windll.kernel32.GetSystemTimes(
        ctypes.byref(idle),
        ctypes.byref(kernel),
        ctypes.byref(user),
    )
    if not ok:
        return None
    return (_filetime_to_int(idle), _filetime_to_int(kernel), _filetime_to_int(user))


def read_memory_percent():
    if os.name != "nt":
        return None
    status = MEMORYSTATUSEX()
    status.dwLength = ctypes.sizeof(MEMORYSTATUSEX)
    if not ctypes.windll.kernel32.GlobalMemoryStatusEx(ctypes.byref(status)):
        return None
    return float(status.dwMemoryLoad)


def viewer_config():
    path = os.path.join(BASE_DIR, "feishu_config.json")
    try:
        with open(path, "r", encoding="utf-8-sig") as file:
            return json.load(file)
    except Exception:
        return {}


def config_bool(value, default=False):
    if value is None:
        return default
    if isinstance(value, bool):
        return value
    return str(value).strip().lower() in {"1", "true", "yes", "on", "启用", "是"}


def pressure_state(value):
    if value >= 95:
        return "极限", "#ff5b62", "建议停止新增任务"
    if value >= 80:
        return "压力高", "#ff9f43", "不建议新增直播间"
    if value >= 60:
        return "中等", "#ffd166", "谨慎新增"
    return "正常", "#62ffb1", "可以新增"


def safe_read_tail(path, max_bytes=TAIL_BYTES):
    try:
        size = os.path.getsize(path)
        with open(path, "rb") as f:
            if size > max_bytes:
                f.seek(size - max_bytes)
            data = f.read()
        return data.decode("utf-8", errors="replace")
    except Exception as exc:
        return f"读取日志失败: {exc}"


def is_pid_running(pid):
    try:
        if pid is None:
            return False
        pid = int(pid)
        if pid <= 0:
            return False
        if os.name == "nt":
            process = ctypes.windll.kernel32.OpenProcess(0x1000, False, pid)
            if not process:
                return False
            try:
                exit_code = ctypes.c_ulong()
                if not ctypes.windll.kernel32.GetExitCodeProcess(process, ctypes.byref(exit_code)):
                    return False
                return exit_code.value == 259
            finally:
                ctypes.windll.kernel32.CloseHandle(process)
        os.kill(pid, 0)
        return True
    except Exception:
        return False


def read_pid(path):
    try:
        with open(path, "r", encoding="utf-8") as f:
            return int(f.read().strip())
    except Exception:
        return None


def dashboard_port_open():
    try:
        with socket.create_connection(("127.0.0.1", DASHBOARD_PORT), timeout=0.5):
            return True
    except OSError:
        return False


def format_mtime(ts):
    return datetime.datetime.fromtimestamp(ts).strftime("%m-%d %H:%M:%S")


def infer_status(path, text):
    current_run = text
    if "===== START" in text:
        current_run = "===== START" + text.rsplit("===== START", 1)[-1]
    age_seconds = time_since_modified(path)
    if any(word in current_run for word in DONE_WORDS):
        return "已产出结果"
    for line in reversed(current_run.splitlines()):
        if not line.strip():
            continue
        if any(word in line for word in ERROR_WORDS):
            return "异常/需关注"
        if any(word in line for word in RECOVER_WORDS):
            return "运行中/已恢复"
        if any(word in line for word in RECONNECT_WORDS):
            return "断流重连中"
        break
    if age_seconds <= 180:
        return "运行中/近期活跃"
    return "暂无新输出"


def display_name_for_log(path, text):
    filename = os.path.basename(path)
    if filename in SYSTEM_LOG_LABELS:
        return SYSTEM_LOG_LABELS[filename]

    candidates = []
    for line in text.splitlines():
        match = re.match(r"^\[([^\]]{1,40})\]", line.strip())
        if not match:
            continue
        name = match.group(1).strip()
        if name in {"系统", "报告", "音频", "视频"}:
            continue
        if any(bad in name for bad in ("INFO", "WARNING", "ERROR")):
            continue
        candidates.append(name)

    if candidates:
        counts = {}
        for name in candidates:
            counts[name] = counts.get(name, 0) + 1
        return max(counts, key=counts.get)

    start_match = re.search(r"===== START .*? ([^\s=]+) =====", text)
    if start_match:
        return f"直播间 {start_match.group(1)}"
    return filename


def is_system_log(path):
    filename = os.path.basename(path)
    return filename in SYSTEM_LOG_LABELS or not filename.startswith("auto_monitor_")


def parse_session_label(text):
    report_match = re.search(r"质检报告_(\d{4})-(\d{4})\.xlsx", text)
    if report_match:
        start, end = report_match.groups()
        return f"{start[:2]}:{start[2:]}-{end[:2]}:{end[2:]}"
    start_match = re.search(r"===== START\s+(\d{4}-\d{2}-\d{2})\s+(\d{2}):(\d{2})", text)
    if start_match:
        return f"{start_match.group(2)}:{start_match.group(3)}"
    return ""


def status_rank(status):
    if status == "断流重连中":
        return 0
    if status in ("运行中/近期活跃", "运行中/已恢复"):
        return 1
    if status == "异常/需关注":
        return 2
    if status == "已产出结果":
        return 3
    return 4


def log_entry_for_path(path):
    text = safe_read_tail(path, 80_000)
    mtime_ts = os.path.getmtime(path)
    name = display_name_for_log(path, text)
    status = infer_status(path, text)
    is_system = is_system_log(path)
    today = datetime.date.today()
    log_date = datetime.datetime.fromtimestamp(mtime_ts).date()
    session = parse_session_label(text)
    if not is_system and session:
        name = f"{name}  {session}"
    if is_system:
        group = "system"
    elif status in RUNNING_STATUSES:
        group = "running"
    elif log_date == today:
        group = "today"
    else:
        group = "history"
    return {
        "path": path,
        "name": name,
        "status": status,
        "mtime": format_mtime(mtime_ts),
        "mtime_ts": mtime_ts,
        "group": group,
        "is_system": is_system,
    }


def time_since_modified(path):
    try:
        return max(0, (datetime.datetime.now().timestamp() - os.path.getmtime(path)))
    except OSError:
        return 999999


def list_log_files():
    os.makedirs(LOG_DIR, exist_ok=True)
    paths = []
    schedule_log = os.path.join(LOG_DIR, "schedule_monitor.log")
    if os.path.exists(schedule_log):
        paths.append(schedule_log)
    for name in sorted(os.listdir(LOG_DIR)):
        if name == "schedule_monitor.log":
            continue
        if name.lower().endswith(".log"):
            paths.append(os.path.join(LOG_DIR, name))
    return sorted(paths, key=lambda p: os.path.getmtime(p), reverse=True)


def stop_file_for_manual_log(path):
    filename = os.path.basename(path or "")
    if not fnmatch.fnmatch(filename, "auto_monitor_manual_*.log"):
        return None
    stop_name = filename.replace("auto_monitor_manual_", "manual_test_", 1).rsplit(".", 1)[0] + ".stop"
    return os.path.join(LOG_DIR, stop_name)


class LogViewer(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("CCD-智能直播质检 - 运行日志观察窗口")
        self.geometry("1180x760")
        self.minsize(980, 620)
        self.configure(bg="#07111f")

        self.selected_path = None
        self.autoscroll = tk.BooleanVar(value=True)
        self.paused = tk.BooleanVar(value=False)
        self._manual_scrolled = False
        self._tree_open_state = {}
        self._last_text_path = None
        self._last_text_content = None
        self.test_proc = None
        self.test_log_file = None
        self.test_log_path = None
        self.test_stop_file = None
        self.manual_tests = {}
        self.test_dialog = None
        self.test_status_var = None
        self.service_procs = {}
        self.service_log_files = []
        self.service_button = None
        self.service_status_label = None
        self.pressure_label = None
        self.pressure_detail_label = None
        self.pressure_bar = None
        self.pressure_bar_fill = None
        self._last_cpu_times = read_system_cpu_times()
        self._last_cpu_percent = 0.0

        self._build_style()
        self._build_ui()
        self.protocol("WM_DELETE_WINDOW", self.on_close)
        self.refresh_logs()
        if config_bool(viewer_config().get("auto_start_services"), True):
            self.after(500, self.ensure_background_services)

    def _build_style(self):
        style = ttk.Style(self)
        style.theme_use("clam")
        style.configure("TFrame", background="#07111f")
        style.configure("Panel.TFrame", background="#0d1c34")
        style.configure("TLabel", background="#07111f", foreground="#f4f8ff")
        style.configure("Muted.TLabel", background="#07111f", foreground="#9fb0c7")
        style.configure("TButton", padding=(12, 8), background="#1f66ff", foreground="#ffffff")
        style.configure(
            "Treeview",
            background="#0d1c34",
            fieldbackground="#0d1c34",
            foreground="#eaf2ff",
            rowheight=30,
            borderwidth=0,
        )
        style.configure(
            "Treeview.Heading",
            background="#112442",
            foreground="#cfe2ff",
            relief="flat",
            padding=(8, 8),
        )
        style.map("Treeview", background=[("selected", "#2454a6")])

    def _build_ui(self):
        header = ttk.Frame(self, padding=(18, 16, 18, 10))
        header.pack(fill="x")

        title = ttk.Label(header, text="CCD-智能直播质检运行监控", font=("Microsoft YaHei UI", 20, "bold"))
        title.pack(side="left")

        self.summary_label = ttk.Label(header, text="", style="Muted.TLabel", font=("Microsoft YaHei UI", 10))
        self.summary_label.pack(side="left", padx=(18, 0))

        pressure_box = tk.Frame(header, bg="#07111f")
        pressure_box.pack(side="left", padx=(18, 0))
        self.pressure_label = tk.Label(
            pressure_box,
            text="本机压力 --/100",
            bg="#07111f",
            fg="#9fb0c7",
            font=("Microsoft YaHei UI", 10, "bold"),
        )
        self.pressure_label.pack(anchor="w")
        pressure_bar_bg = tk.Frame(pressure_box, width=170, height=8, bg="#163151")
        pressure_bar_bg.pack(anchor="w", pady=(4, 2))
        pressure_bar_bg.pack_propagate(False)
        self.pressure_bar_fill = tk.Frame(pressure_bar_bg, width=0, height=8, bg="#62ffb1")
        self.pressure_bar_fill.pack(side="left", fill="y")
        self.pressure_detail_label = tk.Label(
            pressure_box,
            text="CPU --%  内存 --%  质检中 0路",
            bg="#07111f",
            fg="#9fb0c7",
            font=("Microsoft YaHei UI", 9),
        )
        self.pressure_detail_label.pack(anchor="w")

        service_box = ttk.Frame(header)
        service_box.pack(side="right")
        self.service_status_label = ttk.Label(service_box, text="服务检测中", style="Muted.TLabel", font=("Microsoft YaHei UI", 10))
        self.service_status_label.pack(side="left", padx=(0, 10))
        self.service_button = ttk.Button(service_box, text="启动服务", command=self.toggle_background_services)
        self.service_button.pack(side="left")

        toolbar = ttk.Frame(self, padding=(18, 0, 18, 10))
        toolbar.pack(fill="x")
        ttk.Label(toolbar, text="质检", style="Muted.TLabel").pack(side="left", padx=(0, 8))
        ttk.Button(toolbar, text="测试质检", command=self.open_test_dialog).pack(side="left", padx=(0, 18))
        ttk.Label(toolbar, text="日志", style="Muted.TLabel").pack(side="left", padx=(0, 8))
        ttk.Button(toolbar, text="清理测试日志", command=self.clean_test_logs).pack(side="left", padx=(0, 8))
        ttk.Button(toolbar, text="打开目录", command=self.open_log_dir).pack(side="left", padx=(0, 18))
        ttk.Label(toolbar, text="显示", style="Muted.TLabel").pack(side="left", padx=(0, 8))
        ttk.Checkbutton(toolbar, text="自动滚动", variable=self.autoscroll).pack(side="left", padx=(0, 8))
        ttk.Checkbutton(toolbar, text="暂停刷新", variable=self.paused).pack(side="left", padx=(0, 8))
        ttk.Button(toolbar, text="刷新", command=self.refresh_logs).pack(side="left")

        body = ttk.Frame(self, padding=(18, 0, 18, 18))
        body.pack(fill="both", expand=True)

        left = ttk.Frame(body, style="Panel.TFrame", padding=12)
        left.pack(side="left", fill="y", padx=(0, 12))

        ttk.Label(left, text="直播间列表", font=("Microsoft YaHei UI", 12, "bold")).pack(anchor="w", pady=(0, 8))

        columns = ("status", "mtime")
        self.tree = ttk.Treeview(left, columns=columns, show="tree headings", height=20)
        self.tree.heading("#0", text="直播间/任务")
        self.tree.heading("status", text="状态")
        self.tree.heading("mtime", text="更新时间")
        self.tree.column("#0", width=290, minwidth=240)
        self.tree.column("status", width=120, minwidth=100)
        self.tree.column("mtime", width=110, minwidth=100)
        self.tree.pack(fill="both", expand=True)
        self.tree.bind("<<TreeviewSelect>>", self.on_select_log)
        self.tree.tag_configure("group", background="#07111f", foreground="#9fb0c7", font=("Microsoft YaHei UI", 10, "bold"))
        self.tree.tag_configure("running", foreground="#62ffb1")
        self.tree.tag_configure("warning", foreground="#ffd166")
        self.tree.tag_configure("error", foreground="#ff6b6b")

        right = ttk.Frame(body, style="Panel.TFrame", padding=12)
        right.pack(side="left", fill="both", expand=True)

        self.current_label = ttk.Label(right, text="请选择一个日志文件", font=("Microsoft YaHei UI", 12, "bold"))
        self.current_label.pack(anchor="w", pady=(0, 8))

        text_frame = ttk.Frame(right)
        text_frame.pack(fill="both", expand=True)

        self.text = tk.Text(
            text_frame,
            bg="#07111f",
            fg="#d9e8ff",
            insertbackground="#ffffff",
            relief="flat",
            wrap="word",
            font=("Consolas", 11),
            padx=12,
            pady=12,
        )
        self.text.pack(side="left", fill="both", expand=True)

        scroll = tk.Scrollbar(
            text_frame,
            orient="vertical",
            command=self.text.yview,
            width=16,
            bg="#1f66ff",
            troughcolor="#07111f",
            activebackground="#5bdcff",
            highlightthickness=0,
            relief="flat",
        )
        scroll.pack(side="right", fill="y")
        self.text.configure(yscrollcommand=scroll.set)

        self.text.tag_configure("error", foreground="#ff6b6b", font=("Consolas", 11, "bold"))
        self.text.tag_configure("warning", foreground="#ffd166")
        self.text.tag_configure("reconnect", foreground="#ffb454", font=("Consolas", 11, "bold"))
        self.text.tag_configure("done", foreground="#62ffb1")
        self.text.tag_configure("time", foreground="#7db3ff")
        self.text.tag_configure("key", foreground="#5bdcff", font=("Consolas", 11, "bold"))
        self.text.tag_configure("current_text", foreground="#eaf2ff", lmargin1=16, lmargin2=16)
        self.text.tag_configure("window_text", foreground="#a7f3d0", lmargin1=16, lmargin2=16)
        self.text.tag_configure("muted", foreground="#64748b")
        self.text.bind("<MouseWheel>", self.on_text_scroll)
        self.text.bind("<Button-4>", self.on_text_scroll)
        self.text.bind("<Button-5>", self.on_text_scroll)

    def refresh_logs(self):
        if not self.paused.get():
            self._refresh_tree()
            self._refresh_text()
        self.update_service_button_state()
        self.after(REFRESH_MS, self.refresh_logs)

    def _refresh_tree(self):
        paths = list_log_files()
        selected = self.selected_path
        for iid in self.tree.get_children():
            if iid.startswith("__group_"):
                self._tree_open_state[iid] = self.tree.item(iid, "open")
        entries = [log_entry_for_path(path) for path in paths]
        grouped = {
            "running": [],
            "today": [],
            "history": [],
            "system": [],
        }
        for entry in entries:
            grouped[entry["group"]].append(entry)

        for group_entries in grouped.values():
            group_entries.sort(key=lambda item: (status_rank(item["status"]), -item["mtime_ts"]))
        grouped["today"].sort(key=lambda item: item["mtime_ts"], reverse=True)
        grouped["history"].sort(key=lambda item: item["mtime_ts"], reverse=True)
        grouped["system"].sort(key=lambda item: item["mtime_ts"], reverse=True)

        for iid in self.tree.get_children():
            self.tree.delete(iid)

        groups = [
            ("running", "运行中", "当前活跃/断流任务"),
            ("today", "今日场次", "按更新时间倒序"),
            ("history", "历史场次", "昨日及更早"),
            ("system", "系统日志", "排播/看板/调度"),
        ]
        path_to_iid = {}
        first_child = None
        for key, title, hint in groups:
            items = grouped[key]
            if not items and key != "running":
                continue
            group_iid = f"__group_{key}"
            group_text = f"{title}  ({len(items)}个)" if items else f"{title}  (暂无)"
            group_open = self._tree_open_state.get(group_iid, True)
            self.tree.insert("", "end", iid=group_iid, text=group_text, values=(hint, ""), open=group_open, tags=("group",))
            for entry in items:
                tags = []
                if entry["status"] in RUNNING_STATUSES:
                    tags.append("running")
                elif entry["status"] == "异常/需关注":
                    tags.append("error")
                elif entry["status"] == "暂无新输出":
                    tags.append("warning")
                self.tree.insert(
                    group_iid,
                    "end",
                    iid=entry["path"],
                    text=entry["name"],
                    values=(entry["status"], entry["mtime"]),
                    tags=tuple(tags),
                )
                path_to_iid[entry["path"]] = entry["path"]
                if first_child is None:
                    first_child = entry["path"]

        if selected and selected in path_to_iid:
            self.tree.selection_set(selected)
        elif first_child:
            self.selected_path = first_child
            self.tree.selection_set(first_child)

        qc_entries = [entry for entry in entries if not entry["is_system"]]
        active_count = sum(
            1
            for entry in qc_entries
            if entry["status"] in ("运行中/近期活跃", "运行中/已恢复")
        )
        reconnect_count = sum(1 for entry in qc_entries if entry["status"] == "断流重连中")
        error_count = sum(1 for entry in qc_entries if entry["status"] == "异常/需关注")
        self.summary_label.configure(text=f"日志 {len(paths)} 个 | 近期活跃 {active_count} 个 | 断流重连 {reconnect_count} 个 | 异常关注 {error_count} 个")
        self.update_pressure(active_count, reconnect_count, error_count)

    def current_cpu_percent(self):
        current = read_system_cpu_times()
        if not current:
            return None
        previous = self._last_cpu_times
        self._last_cpu_times = current
        if not previous:
            return self._last_cpu_percent
        idle_delta = current[0] - previous[0]
        kernel_delta = current[1] - previous[1]
        user_delta = current[2] - previous[2]
        total_delta = kernel_delta + user_delta
        if total_delta <= 0:
            return self._last_cpu_percent
        cpu = max(0.0, min(100.0, (1.0 - idle_delta / total_delta) * 100.0))
        self._last_cpu_percent = cpu
        return cpu

    def update_pressure(self, active_count, reconnect_count, error_count):
        cpu = self.current_cpu_percent()
        memory = read_memory_percent()
        cpu_for_score = cpu if cpu is not None else 0.0
        mem_for_score = memory if memory is not None else 0.0
        room_pressure = min(100.0, (active_count / max(1, MAX_LOCAL_ROOMS)) * 100.0)
        pressure = (
            cpu_for_score * 0.45
            + mem_for_score * 0.35
            + room_pressure * 0.20
            + reconnect_count * 5
            + error_count * 4
        )
        pressure = int(max(0, min(100, round(pressure))))
        state, color, advice = pressure_state(pressure)
        cpu_text = "--" if cpu is None else f"{cpu:.0f}"
        mem_text = "--" if memory is None else f"{memory:.0f}"
        if self.pressure_label:
            self.pressure_label.configure(
                text=f"本机压力 {pressure}/100  {state}",
                fg=color,
            )
        if self.pressure_detail_label:
            self.pressure_detail_label.configure(
                text=f"CPU {cpu_text}%  内存 {mem_text}%  质检中 {active_count}路  上限 {MAX_LOCAL_ROOMS}路  {advice}",
                fg="#c9d9ee" if pressure < 80 else color,
            )
        if self.pressure_bar_fill:
            self.pressure_bar_fill.configure(width=max(2, int(170 * pressure / 100)), bg=color)

    def _refresh_text(self):
        if not self.selected_path:
            return
        content = safe_read_tail(self.selected_path)
        display_name = display_name_for_log(self.selected_path, content)
        self.current_label.configure(text=f"{display_name} - {os.path.basename(self.selected_path)}")
        same_log = self._last_text_path == self.selected_path
        if same_log and self._last_text_content == content:
            return

        yview_before = self.text.yview()[0]
        should_follow_tail = self.autoscroll.get() and (self._is_text_at_bottom() or not self._manual_scrolled)
        self.text.configure(state="normal")
        self.text.delete("1.0", "end")
        for line in content.splitlines():
            display_line, tag = self._format_log_line(line)
            if display_line is None:
                continue
            self.text.insert("end", display_line + "\n", tag)
        self.text.configure(state="disabled")
        self._last_text_path = self.selected_path
        self._last_text_content = content
        if should_follow_tail:
            self.text.see("end")
            self._manual_scrolled = False
        elif same_log:
            self.text.yview_moveto(yview_before)
        else:
            self.text.yview_moveto(0.0)

    def _tag_for_line(self, line):
        if any(word in line for word in RECOVER_WORDS):
            return "done"
        if any(word in line for word in RECONNECT_WORDS):
            return "reconnect"
        if any(word in line for word in ERROR_WORDS):
            return "error"
        if any(word in line for word in WARNING_WORDS):
            return "warning"
        if any(word in line for word in DONE_WORDS):
            return "done"
        if line[:4].isdigit() and len(line) > 18:
            return "time"
        return None

    def _format_log_line(self, line):
        stripped = line.strip()
        if not stripped:
            return "", None
        if stripped.startswith(NOISY_PREFIXES):
            return "  " + stripped[:180], "muted"
        if "ASR来源" in stripped:
            return "[ASR] " + stripped, "key"
        if "当前10秒文本:" in stripped:
            return "  当前10秒：" + stripped.split("当前10秒文本:", 1)[1].strip(), "current_text"
        if re.search(r"综合\d+秒文本:", stripped):
            return "  " + re.sub(r".*?(综合\d+秒文本:)", r"\1 ", stripped).strip(), "window_text"
        if "发现问题" in stripped:
            return "[问题] " + stripped, "error"
        if "正常 |" in stripped:
            return "[正常] " + stripped, "done"
        if "REPORT_PATH=" in stripped:
            return "报告路径: " + stripped.split("REPORT_PATH=", 1)[1].strip(), "done"
        if "Excel 保存成功" in stripped:
            return "[报告] " + stripped, "done"
        if "报告数据已保存" in stripped:
            return "[报告] " + stripped, "done"
        if any(word in stripped for word in KEY_LOG_WORDS):
            return stripped, self._tag_for_line(stripped) or "key"
        tag = self._tag_for_line(stripped)
        if tag:
            return stripped, tag
        if len(stripped) > 160:
            return "  " + stripped[:160] + "...", "muted"
        return stripped, None

    def _is_text_at_bottom(self):
        try:
            return self.text.yview()[1] >= 0.995
        except Exception:
            return True

    def on_text_scroll(self, _event=None):
        self._manual_scrolled = not self._is_text_at_bottom()
        if self._manual_scrolled and self.autoscroll.get():
            self.autoscroll.set(False)
        return None

    def on_select_log(self, _event=None):
        selection = self.tree.selection()
        if not selection:
            return
        selected = selection[0]
        if selected.startswith("__group_"):
            return
        if selected != self.selected_path:
            self._manual_scrolled = False
            self._last_text_path = None
            self._last_text_content = None
        self.selected_path = selected
        self._refresh_text()

    def _hidden_startupinfo(self):
        if os.name != "nt":
            return None, 0
        startupinfo = subprocess.STARTUPINFO()
        startupinfo.dwFlags |= subprocess.STARTF_USESHOWWINDOW
        return startupinfo, getattr(subprocess, "CREATE_NO_WINDOW", 0)

    def _service_env(self, suppress_log_viewer=False):
        env = os.environ.copy()
        env["PYTHONIOENCODING"] = "utf-8"
        if suppress_log_viewer:
            env["CCD_LOG_VIEWER_ALREADY_OPEN"] = "1"
        for key in list(env.keys()):
            if key.lower().endswith("proxy"):
                env.pop(key, None)
        return env

    def _append_system_log(self, filename, message):
        os.makedirs(LOG_DIR, exist_ok=True)
        path = os.path.join(LOG_DIR, filename)
        line = f"{datetime.datetime.now():%Y-%m-%d %H:%M:%S} {message}\n"
        try:
            with open(path, "a", encoding="utf-8", errors="replace") as f:
                f.write(line)
        except OSError:
            return

    def _is_tracked_service_running(self, key):
        proc = self.service_procs.get(key)
        return bool(proc and proc.poll() is None)

    def _schedule_running(self):
        return self._is_tracked_service_running("排播监听") or is_pid_running(read_pid(SCHEDULE_PID_FILE))

    def _dashboard_running(self):
        return self._is_tracked_service_running("看板服务") or is_pid_running(read_pid(DASHBOARD_PID_FILE)) or dashboard_port_open()

    def services_running(self):
        return self._schedule_running(), self._dashboard_running()

    def update_service_button_state(self):
        if not self.service_button or not self.service_status_label:
            return
        schedule_ok, dashboard_ok = self.services_running()
        if schedule_ok and dashboard_ok:
            self.service_button.configure(text="停止服务")
            self.service_status_label.configure(text="服务运行中")
        elif schedule_ok or dashboard_ok:
            self.service_button.configure(text="停止服务")
            missing = "看板未启" if schedule_ok else "监听未启"
            self.service_status_label.configure(text=f"部分运行：{missing}")
        else:
            self.service_button.configure(text="启动服务")
            self.service_status_label.configure(text="服务未启动")

    def toggle_background_services(self):
        schedule_ok, dashboard_ok = self.services_running()
        if schedule_ok or dashboard_ok:
            self.stop_background_services(show_message=True)
        else:
            self.ensure_background_services(show_message=True)

    def _start_service(self, key, script_path, stdout_name, stderr_name, suppress_log_viewer=False):
        if not os.path.exists(script_path):
            return f"{key}: 脚本不存在"
        exe = PYTHON_EXE if os.path.exists(PYTHON_EXE) else sys.executable
        startupinfo, creationflags = self._hidden_startupinfo()
        stdout_path = os.path.join(LOG_DIR, stdout_name)
        stderr_path = os.path.join(LOG_DIR, stderr_name)
        try:
            stdout_file = open(stdout_path, "a", encoding="utf-8", errors="replace")
            stderr_file = open(stderr_path, "a", encoding="utf-8", errors="replace")
        except OSError:
            timestamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
            base = os.path.splitext(os.path.basename(script_path))[0]
            stdout_file = open(os.path.join(LOG_DIR, f"{base}_{timestamp}.log"), "a", encoding="utf-8", errors="replace")
            stderr_file = open(os.path.join(LOG_DIR, f"{base}_{timestamp}_err.log"), "a", encoding="utf-8", errors="replace")
        stdout_file.write(f"\n===== SERVICE START {datetime.datetime.now():%Y-%m-%d %H:%M:%S} {os.path.basename(script_path)} =====\n")
        stdout_file.flush()
        try:
            proc = subprocess.Popen(
                [exe, "-B", script_path],
                cwd=BASE_DIR,
                stdin=subprocess.DEVNULL,
                stdout=stdout_file,
                stderr=stderr_file,
                text=True,
                encoding="utf-8",
                errors="replace",
                env=self._service_env(suppress_log_viewer=suppress_log_viewer),
                startupinfo=startupinfo,
                creationflags=creationflags,
            )
        finally:
            stdout_file.close()
            stderr_file.close()
        self.service_procs[key] = proc
        return f"{key}: 已启动"

    def ensure_background_services(self, show_message=False):
        results = []
        schedule_pid = read_pid(SCHEDULE_PID_FILE)
        if self._is_tracked_service_running("排播监听") or is_pid_running(schedule_pid):
            results.append("排播监听: 已运行")
        else:
            try:
                results.append(
                    self._start_service(
                        "排播监听",
                        SCHEDULE_MONITOR,
                        "schedule_monitor_stdout.log",
                        "schedule_monitor_stderr.log",
                        suppress_log_viewer=True,
                    )
                )
            except Exception as exc:
                self._append_system_log("schedule_monitor_stderr.log", f"启动失败: {exc}")
                results.append(f"排播监听: 启动失败 {exc}")

        dashboard_pid = read_pid(DASHBOARD_PID_FILE)
        if self._is_tracked_service_running("看板服务") or is_pid_running(dashboard_pid) or dashboard_port_open():
            results.append("看板服务: 已运行")
        else:
            try:
                results.append(
                    self._start_service(
                        "看板服务",
                        DASHBOARD_SERVER,
                        "dashboard_server_stdout.log",
                        "dashboard_server_stderr.log",
                    )
                )
            except Exception as exc:
                self._append_system_log("dashboard_server_stderr.log", f"启动失败: {exc}")
                results.append(f"看板服务: 启动失败 {exc}")

        self._append_system_log("schedule_monitor.log", "[启动器] " + " | ".join(results))
        self._refresh_tree()
        self.update_service_button_state()
        if show_message:
            messagebox.showinfo("服务状态", "\n".join(results))

    def _stop_service(self, key, pid_file):
        stopped = False
        proc = self.service_procs.get(key)
        if proc and proc.poll() is None:
            proc.terminate()
            stopped = True
        pid = read_pid(pid_file)
        if pid and is_pid_running(pid):
            try:
                os.kill(pid, signal.SIGTERM)
                stopped = True
            except OSError as exc:
                return f"{key}: 停止失败 {exc}"
        try:
            if os.path.exists(pid_file):
                os.remove(pid_file)
        except OSError:
            pass
        return f"{key}: 已停止" if stopped else f"{key}: 未运行"

    def _stop_project_qc_processes(self):
        if os.name != "nt":
            return "质检子进程: 已跳过"
        escaped_base = BASE_DIR.replace("'", "''")
        script = (
            "$base='{0}'; "
            "Get-CimInstance Win32_Process | "
            "Where-Object {{ $_.CommandLine -like \"*$base*\" -and "
            "($_.CommandLine -like '*auto_monitor.py*' -or $_.Name -ieq 'ffmpeg.exe') }} | "
            "ForEach-Object {{ Stop-Process -Id $_.ProcessId -Force }}"
        ).format(escaped_base)
        startupinfo, creationflags = self._hidden_startupinfo()
        try:
            subprocess.run(
                ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-Command", script],
                cwd=BASE_DIR,
                stdin=subprocess.DEVNULL,
                stdout=subprocess.DEVNULL,
                stderr=subprocess.DEVNULL,
                startupinfo=startupinfo,
                creationflags=creationflags,
                timeout=10,
            )
            return "质检子进程: 已清理"
        except Exception as exc:
            return f"质检子进程: 清理失败 {exc}"

    def _stop_service(self, key, pid_file):
        stopped = False
        proc = self.service_procs.get(key)
        if proc and proc.poll() is None:
            proc.terminate()
            stopped = True
        pid = read_pid(pid_file)
        if pid and is_pid_running(pid):
            try:
                os.kill(pid, signal.SIGTERM)
                stopped = True
            except OSError as exc:
                return f"{key}: 停止失败 {exc}"
        try:
            if os.path.exists(pid_file):
                os.remove(pid_file)
        except OSError:
            pass
        if "排播" in key or "鎺掓挱" in key:
            self._stop_project_qc_processes()
        return f"{key}: 已停止" if stopped else f"{key}: 未运行"

    def stop_background_services(self, show_message=False):
        results = [
            self._stop_service("排播监听", SCHEDULE_PID_FILE),
            self._stop_service("看板服务", DASHBOARD_PID_FILE),
        ]
        self._append_system_log("schedule_monitor.log", "[启动器] " + " | ".join(results))
        self._refresh_tree()
        self.update_service_button_state()
        if show_message:
            messagebox.showinfo("服务状态", "\n".join(results))

    def clean_test_logs(self):
        os.makedirs(LOG_DIR, exist_ok=True)
        targets = []
        for pattern in TEST_LOG_PATTERNS:
            for name in os.listdir(LOG_DIR):
                if fnmatch.fnmatch(name, pattern):
                    path = os.path.join(LOG_DIR, name)
                    if os.path.isfile(path):
                        targets.append(path)
        targets = sorted(set(targets), key=lambda p: os.path.getmtime(p), reverse=True)
        if not targets:
            messagebox.showinfo("清理测试日志", "没有找到可清理的测试日志。")
            return

        code = str(random.randint(1000, 9999))
        answer = simpledialog.askstring(
            "确认清理测试日志",
            (
                f"将删除 {len(targets)} 个测试日志/停止标记文件。\n"
                "不会删除正式质检报告、证据视频和飞书排播主日志。\n\n"
                f"请输入验证码 {code} 继续："
            ),
            parent=self,
        )
        if answer != code:
            messagebox.showinfo("清理已取消", "验证码不正确，未删除任何文件。")
            return

        deleted = 0
        failed = []
        for path in targets:
            try:
                os.remove(path)
                deleted += 1
            except OSError as exc:
                failed.append(f"{os.path.basename(path)}: {exc}")

        if self.selected_path and not os.path.exists(self.selected_path):
            self.selected_path = None
            self._last_text_path = None
            self._last_text_content = None
            self.current_label.configure(text="请选择一个日志文件")
            self.text.configure(state="normal")
            self.text.delete("1.0", "end")
            self.text.configure(state="disabled")
        self._refresh_tree()
        self._refresh_text()
        if failed:
            messagebox.showwarning("清理完成", f"已删除 {deleted} 个文件，{len(failed)} 个删除失败。\n\n" + "\n".join(failed[:8]))
        else:
            messagebox.showinfo("清理完成", f"已删除 {deleted} 个测试日志文件。")

    def open_test_dialog(self):
        if self.test_dialog and self.test_dialog.winfo_exists():
            self.test_dialog.lift()
            self.test_dialog.focus_force()
            return

        dialog = tk.Toplevel(self)
        dialog.title("快捷测试质检")
        dialog.geometry("560x280")
        dialog.resizable(False, False)
        dialog.configure(bg="#07111f")
        dialog.transient(self)
        self.test_dialog = dialog

        frame = ttk.Frame(dialog, padding=18)
        frame.pack(fill="both", expand=True)

        ttk.Label(frame, text="快捷测试质检", font=("Microsoft YaHei UI", 14, "bold")).grid(
            row=0, column=0, columnspan=2, sticky="w", pady=(0, 14)
        )
        ttk.Label(frame, text="直播间 ID / 链接").grid(row=1, column=0, sticky="w", pady=(0, 10))
        input_var = tk.StringVar()
        input_entry = ttk.Entry(frame, textvariable=input_var, width=42)
        input_entry.grid(row=1, column=1, sticky="ew", pady=(0, 10))
        ttk.Label(frame, text="多个直播间可用逗号、空格或换行分隔", style="Muted.TLabel").grid(
            row=2, column=1, sticky="w", pady=(0, 10)
        )

        ttk.Label(frame, text="语音质检形式").grid(row=3, column=0, sticky="w", pady=(0, 10))
        mode_var = tk.StringVar(value="智能兜底（云端优先）")
        mode_box = ttk.Combobox(
            frame,
            textvariable=mode_var,
            values=list(ASR_MODE_CHOICES.keys()),
            state="readonly",
            width=39,
        )
        mode_box.grid(row=3, column=1, sticky="ew", pady=(0, 10))

        self.test_status_var = tk.StringVar(value=self._manual_test_status_text())
        ttk.Label(frame, textvariable=self.test_status_var, style="Muted.TLabel").grid(
            row=4, column=0, columnspan=2, sticky="w", pady=(4, 12)
        )

        actions = ttk.Frame(frame)
        actions.grid(row=5, column=0, columnspan=2, sticky="e")
        ttk.Button(actions, text="开始质检", command=lambda: self.start_manual_test(input_var.get(), mode_var.get())).pack(
            side="left", padx=(0, 8)
        )
        ttk.Button(actions, text="停止测试", command=self.stop_manual_test).pack(side="left", padx=(0, 8))
        ttk.Button(actions, text="关闭", command=dialog.destroy).pack(side="left")

        frame.columnconfigure(1, weight=1)
        input_entry.focus_set()

    def _manual_test_status_text(self):
        self._cleanup_manual_tests()
        running = [item for item in self.manual_tests.values() if item["proc"].poll() is None]
        if running:
            names = "、".join(item["label"] for item in running[:3])
            more = f" 等 {len(running)} 路" if len(running) > 3 else ""
            return f"测试运行中：{names}{more}"
        return "当前没有手动测试任务。"

    def parse_manual_inputs(self, raw_input):
        parts = re.split(r"[\s,，;；]+", raw_input or "")
        items = []
        seen = set()
        for part in parts:
            value = part.strip()
            if not value or value in seen:
                continue
            seen.add(value)
            items.append(value)
        return items

    def start_manual_test(self, raw_input, mode_label):
        inputs = self.parse_manual_inputs(raw_input)
        if not inputs:
            messagebox.showwarning("缺少直播间", "请先输入直播间 ID 或直播间链接。")
            return
        active_count = len([item for item in self.manual_tests.values() if item["proc"].poll() is None])
        if active_count + len(inputs) > MAX_LOCAL_ROOMS:
            messagebox.showwarning(
                "超过本机测试上限",
                f"当前已运行 {active_count} 路，本机建议上限 {MAX_LOCAL_ROOMS} 路。\n"
                f"请先停止部分测试，或减少本次输入数量。",
            )
            return
        if not os.path.exists(AUTO_MONITOR):
            messagebox.showerror("启动失败", f"找不到核心脚本：{AUTO_MONITOR}")
            return

        os.makedirs(LOG_DIR, exist_ok=True)
        mode = ASR_MODE_CHOICES.get(mode_label, "hybrid")
        exe = PYTHON_EXE if os.path.exists(PYTHON_EXE) else sys.executable
        env = os.environ.copy()
        env["PYTHONIOENCODING"] = "utf-8"
        for key in list(env.keys()):
            if key.lower().endswith("proxy"):
                env.pop(key, None)

        startupinfo = None
        creationflags = 0
        if os.name == "nt":
            startupinfo = subprocess.STARTUPINFO()
            startupinfo.dwFlags |= subprocess.STARTF_USESHOWWINDOW
            creationflags = getattr(subprocess, "CREATE_NO_WINDOW", 0)

        started = []
        try:
            for raw_item in inputs:
                timestamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
                safe_input = re.sub(r"[^0-9A-Za-z_-]+", "_", raw_item)[:36].strip("_") or "input"
                log_path = os.path.join(LOG_DIR, f"auto_monitor_manual_{timestamp}_{safe_input}.log")
                stop_file = os.path.join(LOG_DIR, f"manual_test_{timestamp}_{safe_input}.stop")
                try:
                    if os.path.exists(stop_file):
                        os.remove(stop_file)
                except OSError:
                    pass
                cmd = [
                    exe,
                    "-B",
                    AUTO_MONITOR,
                    "--headless",
                    "--inputs",
                    raw_item,
                    "--asr-mode",
                    mode,
                    "--stop-file",
                    stop_file,
                ]
                log_file = open(log_path, "a", encoding="utf-8", errors="replace")
                log_file.write(
                    f"\n===== START {datetime.datetime.now():%Y-%m-%d %H:%M:%S} {raw_item} =====\n"
                    f"[测试] 手动启动快捷质检 | ASR模式={mode}\n"
                )
                log_file.flush()
                proc = subprocess.Popen(
                    cmd,
                    cwd=BASE_DIR,
                    stdin=subprocess.DEVNULL,
                    stdout=log_file,
                    stderr=subprocess.STDOUT,
                    text=True,
                    encoding="utf-8",
                    errors="replace",
                    env=env,
                    startupinfo=startupinfo,
                    creationflags=creationflags,
                )
                self.manual_tests[log_path] = {
                    "proc": proc,
                    "log_file": log_file,
                    "stop_file": stop_file,
                    "label": f"直播间{safe_input}",
                }
                self.test_proc = proc
                self.test_log_file = log_file
                self.test_log_path = log_path
                self.test_stop_file = stop_file
                started.append(log_path)
        except Exception as exc:
            for path in started:
                item = self.manual_tests.get(path)
                if item:
                    try:
                        item["log_file"].close()
                    except Exception:
                        pass
            messagebox.showerror("启动失败", str(exc))
            return

        if self.test_status_var:
            self.test_status_var.set(self._manual_test_status_text())
        if started:
            self.selected_path = started[-1]
        self._last_text_path = None
        self._last_text_content = None
        self._refresh_tree()
        self._refresh_text()
        self.after(1000, self._poll_manual_test)

    def _write_stop_file(self, stop_file, reason="manual"):
        if not stop_file:
            return False
        try:
            os.makedirs(os.path.dirname(stop_file), exist_ok=True)
            with open(stop_file, "w", encoding="utf-8") as f:
                f.write(f"stop {reason} at {datetime.datetime.now():%Y-%m-%d %H:%M:%S}\n")
            return True
        except Exception:
            return False

    def _request_stop_for_selected_manual_log(self):
        stop_file = stop_file_for_manual_log(self.selected_path)
        if not stop_file:
            return False
        return self._write_stop_file(stop_file, "selected manual test")

    def _request_stop_for_active_manual_logs(self):
        stopped = 0
        for path in list_log_files():
            if not fnmatch.fnmatch(os.path.basename(path), "auto_monitor_manual_*.log"):
                continue
            text = safe_read_tail(path, 80_000)
            if infer_status(path, text) not in RUNNING_STATUSES:
                continue
            if self._write_stop_file(stop_file_for_manual_log(path), "active manual test"):
                stopped += 1
        return stopped

    def _cleanup_manual_tests(self):
        finished = []
        for path, item in list(self.manual_tests.items()):
            proc = item["proc"]
            if proc.poll() is None:
                continue
            try:
                item["log_file"].close()
            except Exception:
                pass
            finished.append(path)
        for path in finished:
            self.manual_tests.pop(path, None)

    def stop_manual_test(self, quiet=False, include_selected=True, include_all_active=False):
        stopped = 0
        if include_selected and self._request_stop_for_selected_manual_log():
            stopped += 1

        if include_all_active:
            stopped += self._request_stop_for_active_manual_logs()

        running_items = [item for item in self.manual_tests.values() if item["proc"].poll() is None]
        for item in running_items:
            if self._write_stop_file(item["stop_file"], "current manual test"):
                stopped += 1
            try:
                item["log_file"].write("[测试] 已发送停止请求，等待当前切片结束并生成报告。\n")
                item["log_file"].flush()
            except Exception:
                pass

        if not running_items:
            if self.test_status_var:
                if stopped:
                    self.test_status_var.set("已发送停止请求，等待当前切片结束。")
                else:
                    self.test_status_var.set("当前没有正在运行的手动测试任务。")
            if not stopped and not quiet:
                messagebox.showinfo("没有运行任务", "当前没有可停止的手动测试任务。")
            return

        if self.test_status_var:
            self.test_status_var.set(f"已发送停止请求，正在等待 {len(running_items)} 路测试结束。")

    def on_close(self):
        self.stop_manual_test(quiet=True, include_selected=True, include_all_active=True)
        self.destroy()

    def _poll_manual_test(self):
        if not self.manual_tests:
            return
        self._cleanup_manual_tests()
        if self.test_status_var:
            self.test_status_var.set(self._manual_test_status_text())
        self._refresh_tree()
        self._refresh_text()
        if self.manual_tests:
            self.after(1000, self._poll_manual_test)

    def open_log_dir(self):
        try:
            os.makedirs(LOG_DIR, exist_ok=True)
            if sys.platform.startswith("win"):
                os.startfile(LOG_DIR)
            elif sys.platform == "darwin":
                subprocess.Popen(["open", LOG_DIR])
            else:
                subprocess.Popen(["xdg-open", LOG_DIR])
        except Exception as exc:
            messagebox.showerror("打开失败", str(exc))


if __name__ == "__main__":
    LogViewer().mainloop()
