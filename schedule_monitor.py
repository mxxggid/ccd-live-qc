import datetime
import argparse
import atexit
import ctypes
import json
import os
import re
import subprocess
import sys
import time
import traceback

import openpyxl

from feishu_client import FeishuClient


BASE_DIR = os.path.dirname(os.path.abspath(__file__))
CONFIG_PATH = os.path.join(BASE_DIR, "feishu_config.json")
PYTHON_EXE = os.path.join(BASE_DIR, ".venv", "Scripts", "python.exe")
PYTHONW_EXE = os.path.join(BASE_DIR, ".venv", "Scripts", "pythonw.exe")
AUTO_MONITOR = os.path.join(BASE_DIR, "auto_monitor.py")
LOG_VIEWER = os.path.join(BASE_DIR, "log_viewer.py")
LOG_DIR = os.path.join(BASE_DIR, "logs")
PID_FILE = os.path.join(LOG_DIR, "schedule_monitor.pid")
LOG_VIEWER_PROCESS = None

DISPATCH_DEFAULTS = {
    "qc_mode": "质检方式",
    "sample_minutes": "抽检时长",
    "dispatch_status": "调度状态",
    "planned_sample_start": "计划抽检开始时间",
    "actual_sample_start": "实际抽检开始时间",
    "actual_sample_end": "实际抽检结束时间",
    "uncovered_reason": "未覆盖原因",
    "priority": "优先级",
    "machine": "所属机器",
}

DISPATCH_VALUES = {
    "not_queued": "未入队",
    "queued": "排队中",
    "running": "质检中",
    "done": "已完成",
    "uncovered": "未覆盖",
    "failed": "失败",
}


def load_config():
    if not os.path.exists(CONFIG_PATH):
        raise FileNotFoundError(
            f"未找到 {CONFIG_PATH}，请先复制 feishu_config.example.json 为 feishu_config.json 并填写飞书配置。"
        )
    with open(CONFIG_PATH, "r", encoding="utf-8-sig") as f:
        return json.load(f)


def config_bool(value, default=False):
    if value is None:
        return default
    if isinstance(value, bool):
        return value
    return str(value).strip().lower() in {"1", "true", "yes", "on", "启用", "是"}


def log(message):
    os.makedirs(LOG_DIR, exist_ok=True)
    line = f"{datetime.datetime.now():%Y-%m-%d %H:%M:%S} {message}"
    print(line, flush=True)
    with open(os.path.join(LOG_DIR, "schedule_monitor.log"), "a", encoding="utf-8") as f:
        f.write(line + "\n")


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


def write_pid(path):
    os.makedirs(os.path.dirname(path), exist_ok=True)
    with open(path, "w", encoding="utf-8") as f:
        f.write(str(os.getpid()))


def clear_pid(path):
    try:
        if read_pid(path) == os.getpid():
            os.remove(path)
    except OSError:
        pass


def ensure_log_viewer_open():
    global LOG_VIEWER_PROCESS
    if os.environ.get("LIVE_QC_LOG_VIEWER_ALREADY_OPEN") == "1":
        return
    if not os.path.exists(LOG_VIEWER):
        return
    if LOG_VIEWER_PROCESS and LOG_VIEWER_PROCESS.poll() is None:
        return
    exe = PYTHONW_EXE if os.path.exists(PYTHONW_EXE) else PYTHON_EXE
    startupinfo = None
    creationflags = 0
    if os.name == "nt":
        startupinfo = subprocess.STARTUPINFO()
        startupinfo.dwFlags |= subprocess.STARTF_USESHOWWINDOW
        creationflags = getattr(subprocess, "CREATE_NO_WINDOW", 0)
    try:
        LOG_VIEWER_PROCESS = subprocess.Popen(
            [exe, "-B", LOG_VIEWER],
            cwd=BASE_DIR,
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
            stdin=subprocess.DEVNULL,
            startupinfo=startupinfo,
            creationflags=creationflags,
        )
        log("[log_viewer] opened")
    except Exception as exc:
        log(f"[log_viewer] open failed: {exc}")


def field_value(fields, name):
    value = fields.get(name)
    if isinstance(value, list):
        if not value:
            return ""
        parts = []
        for item in value:
            if isinstance(item, dict):
                parts.append(str(item.get("text") or item.get("name") or item.get("link") or ""))
            else:
                parts.append(str(item))
        return "".join(parts)
    if isinstance(value, dict):
        return str(value.get("text") or value.get("name") or value.get("link") or value.get("value") or "")
    if value is None:
        return ""
    return value


def field_people(fields, name):
    if not name:
        return []
    value = fields.get(name)
    if not value:
        return []
    items = value if isinstance(value, list) else [value]
    people = []
    seen = set()
    for item in items:
        if not isinstance(item, dict):
            continue
        user_id = str(
            item.get("open_id")
            or item.get("openId")
            or item.get("id")
            or item.get("user_id")
            or item.get("userId")
            or item.get("member_id")
            or ""
        ).strip()
        name_text = str(
            item.get("name")
            or item.get("text")
            or item.get("en_name")
            or item.get("email")
            or ""
        ).strip()
        dedup_key = user_id or name_text
        if not dedup_key or dedup_key in seen:
            continue
        seen.add(dedup_key)
        people.append({"open_id": user_id, "name": name_text or "负责人"})
    return people


def alert_people_from_fields(fields, cfg):
    names = cfg.get("field_names") or {}
    candidates = [
        names.get("alert_owner"),
        names.get("warning_owner"),
        names.get("notification_owner"),
        "预警负责人",
    ]
    for field_name in candidates:
        people = field_people(fields, field_name)
        if people:
            return people
    return []


def configured_field_name(cfg, key):
    names = cfg.get("field_names") or {}
    dispatch_names = cfg.get("dispatch_field_names") or {}
    return dispatch_names.get(key) or names.get(key) or DISPATCH_DEFAULTS.get(key)


def configured_value(cfg, key):
    values = cfg.get("dispatch_status_values") or {}
    return values.get(key) or DISPATCH_VALUES.get(key)


def normalized_text(value):
    return str(value or "").strip()


def normalize_qc_mode(value):
    text = normalized_text(value)
    if text in ("全检", "full", "Full", "FULL"):
        return "full"
    return "sample" if text in ("", "抽检", "sample", "Sample", "SAMPLE") else "sample"


def normalize_machine(value):
    return normalized_text(value).upper()


def task_machine_matches(task, cfg):
    local_machine = normalize_machine(cfg.get("machine_id") or cfg.get("local_machine") or "A")
    task_machine = normalize_machine(task.get("machine"))
    return not task_machine or task_machine == local_machine


def parse_positive_int(value, default):
    try:
        number = int(float(str(value).strip()))
        return number if number > 0 else default
    except (TypeError, ValueError):
        return default


def priority_rank(value):
    text = normalized_text(value)
    ranks = {
        "高": 0,
        "high": 0,
        "High": 0,
        "HIGH": 0,
        "中": 1,
        "medium": 1,
        "Medium": 1,
        "MEDIUM": 1,
        "低": 2,
        "low": 2,
        "Low": 2,
        "LOW": 2,
    }
    if text in ranks:
        return ranks[text]
    try:
        return int(float(text))
    except (TypeError, ValueError):
        return 1


def dispatch_status_allows_start(status, cfg):
    text = normalized_text(status)
    allowed = {
        "",
        configured_value(cfg, "not_queued"),
        configured_value(cfg, "queued"),
        "未入队",
        "排队中",
    }
    return text in allowed


def effective_max_concurrency(cfg):
    scheduler_cfg = cfg.get("scheduler") or {}
    return max(
        1,
        parse_positive_int(
            scheduler_cfg.get("max_concurrent")
            or cfg.get("max_concurrent")
            or cfg.get("max_concurrent_tasks")
            or 4,
            4,
        ),
    )


def dispatch_update_fields(cfg, **values):
    fields = {}
    for key, value in values.items():
        name = configured_field_name(cfg, key)
        if name:
            fields[name] = "" if value is None else value
    return fields


def task_required_duration(task, now):
    if task.get("qc_mode") == "sample":
        return datetime.timedelta(minutes=parse_positive_int(task.get("sample_minutes"), 30))
    start_at = max(now, task.get("start_at") or now)
    return max(datetime.timedelta(seconds=0), task["scheduled_end_at"] - start_at)


def latest_sample_start(task, now):
    return task["scheduled_end_at"] - task_required_duration(task, now)


def coverage_sort_key(task, now):
    return (
        priority_rank(task.get("priority")),
        latest_sample_start(task, now),
        task["scheduled_end_at"],
        task["start_at"],
    )


def build_coverage_plan(candidates, active_items, now, max_concurrent):
    slot_times = []
    for item in active_items:
        proc = item.get("process")
        if proc and proc.poll() is None:
            end_at = item.get("task", {}).get("end_at") or now
            slot_times.append(max(now, end_at))
    while len(slot_times) < max_concurrent:
        slot_times.append(now)
    slot_times = sorted(slot_times[:max_concurrent])

    start_now = []
    queued = []
    uncovered = []
    for task in sorted(candidates, key=lambda item: coverage_sort_key(item, now)):
        duration = task_required_duration(task, now)
        slot_index = min(range(len(slot_times)), key=lambda idx: slot_times[idx])
        planned_start = max(task["start_at"], slot_times[slot_index], now)
        planned_end = planned_start + duration
        if task.get("qc_mode") == "sample":
            planned_end = min(planned_end, task["scheduled_end_at"])
        else:
            planned_end = task["scheduled_end_at"]

        task["_planned_start"] = planned_start
        task["_planned_end"] = planned_end
        task["_latest_start"] = latest_sample_start(task, now)

        if task.get("qc_mode") == "sample" and planned_start + duration > task["scheduled_end_at"]:
            task["_uncovered_reason"] = (
                f"按当前并发预计 {planned_start:%H:%M} 才能开始，"
                f"无法在 {task['scheduled_end_at']:%H:%M} 前完成 {task.get('sample_minutes', 30)} 分钟抽检"
            )
            uncovered.append(task)
            continue

        task["end_at"] = planned_end
        slot_times[slot_index] = planned_end
        if planned_start <= now + datetime.timedelta(seconds=2):
            start_now.append(task)
        else:
            queued.append(task)
    return start_now, queued, uncovered


def parse_date(value):
    if isinstance(value, (int, float)):
        return datetime.datetime.fromtimestamp(value / 1000).date()
    text = str(value).strip()
    if not text:
        return None
    for fmt in ("%Y-%m-%d", "%Y/%m/%d", "%Y.%m.%d"):
        try:
            return datetime.datetime.strptime(text[:10], fmt).date()
        except ValueError:
            pass
    if re.fullmatch(r"\d{13}", text):
        return datetime.datetime.fromtimestamp(int(text) / 1000).date()
    return None


def parse_time_or_datetime(value, base_date):
    if isinstance(value, (int, float)):
        dt = datetime.datetime.fromtimestamp(value / 1000)
        if base_date and dt.date() != base_date and dt.year == 1970:
            return datetime.datetime.combine(base_date, dt.time())
        return dt
    text = str(value).strip()
    if not text:
        return None
    for fmt in ("%Y-%m-%d %H:%M:%S", "%Y-%m-%d %H:%M", "%Y/%m/%d %H:%M:%S", "%Y/%m/%d %H:%M"):
        try:
            return datetime.datetime.strptime(text, fmt)
        except ValueError:
            pass
    for fmt in ("%H:%M:%S", "%H:%M"):
        try:
            parsed = datetime.datetime.strptime(text, fmt)
            return datetime.datetime.combine(base_date or datetime.date.today(), parsed.time())
        except ValueError:
            pass
    if re.fullmatch(r"\d{13}", text):
        return datetime.datetime.fromtimestamp(int(text) / 1000)
    return None


def normalize_asr_mode(value, default="hybrid"):
    text = str(value or "").strip().lower()
    aliases = {
        "sensevoice": "sensevoice",
        "sensevoicesmall": "sensevoice",
        "sensevoice-small": "sensevoice",
        "sv": "sensevoice",
        "local": "local",
        "whisper": "local",
        "本地": "local",
        "本地whisper": "local",
        "aliyun": "aliyun",
        "cloud": "aliyun",
        "阿里云": "aliyun",
        "阿里云百炼": "aliyun",
        "百炼": "aliyun",
        "hybrid": "hybrid",
        "auto": "hybrid",
        "智能": "hybrid",
        "智能兜底": "hybrid",
        "兜底": "hybrid",
    }
    return aliases.get(text, default)


def get_task_from_record(record, cfg):
    fields = record.get("fields") or {}
    names = cfg["field_names"]
    status_values = cfg["status_values"]
    status = str(field_value(fields, names["status"])).strip()
    pending_statuses = {
        status_values["pending"],
        "未质检",
        "待质检",
        "",
    }
    if status not in pending_statuses:
        return None

    live_id = str(field_value(fields, names["live_id"])).strip()
    live_url = str(field_value(fields, names["live_url"])).strip()
    if not live_id and not live_url:
        return None

    live_date = parse_date(field_value(fields, names["date"]))
    start_at = parse_time_or_datetime(field_value(fields, names["start_time"]), live_date)
    end_at = parse_time_or_datetime(field_value(fields, names["end_time"]), live_date)
    if not start_at:
        return None
    if not end_at:
        end_at = start_at + datetime.timedelta(minutes=cfg.get("default_duration_minutes", 60))
    default_asr_mode = normalize_asr_mode(cfg.get("asr_mode"), "hybrid")
    asr_field = names.get("asr_mode")
    row_asr_mode = field_value(fields, asr_field) if asr_field else ""
    if not row_asr_mode:
        for candidate in ("ASR模式", "质检模式", "识别模式"):
            row_asr_mode = field_value(fields, candidate)
            if row_asr_mode:
                break
    alert_people = alert_people_from_fields(fields, cfg)
    owner_field = names.get("owner") or names.get("responsible") or names.get("manager")
    owner = field_value(fields, owner_field) if owner_field else ""
    if not owner and alert_people:
        owner = "、".join(person["name"] for person in alert_people)
    if not owner:
        for candidate in ("负责人", "对应负责人", "直播负责人"):
            owner = field_value(fields, candidate)
            if owner:
                break

    return {
        "record_id": record["record_id"],
        "room_name": str(field_value(fields, names["room_name"])).strip(),
        "input": live_id or live_url,
        "start_at": start_at,
        "end_at": end_at,
        "status": status,
        "asr_mode": normalize_asr_mode(row_asr_mode, default_asr_mode),
        "owner": str(owner).strip(),
        "alert_people": alert_people,
    }


def get_dispatch_task_from_record(record, cfg):
    fields = record.get("fields") or {}
    names = cfg["field_names"]
    status_values = cfg["status_values"]
    status = normalized_text(field_value(fields, names["status"]))
    pending_statuses = {status_values["pending"], "未质检", "待质检", ""}
    if status not in pending_statuses:
        return None

    dispatch_status = normalized_text(field_value(fields, configured_field_name(cfg, "dispatch_status")))
    if not dispatch_status_allows_start(dispatch_status, cfg):
        return None

    live_id = str(field_value(fields, names["live_id"])).strip()
    live_url = str(field_value(fields, names["live_url"])).strip()
    if not live_id and not live_url:
        return None

    live_date = parse_date(field_value(fields, names["date"]))
    start_at = parse_time_or_datetime(field_value(fields, names["start_time"]), live_date)
    scheduled_end_at = parse_time_or_datetime(field_value(fields, names["end_time"]), live_date)
    if not start_at:
        return None
    if not scheduled_end_at:
        scheduled_end_at = start_at + datetime.timedelta(minutes=cfg.get("default_duration_minutes", 60))

    qc_mode = normalize_qc_mode(field_value(fields, configured_field_name(cfg, "qc_mode")))
    sample_minutes = parse_positive_int(
        field_value(fields, configured_field_name(cfg, "sample_minutes")),
        parse_positive_int((cfg.get("scheduler") or {}).get("default_sample_minutes"), 30),
    )
    end_at = scheduled_end_at
    if qc_mode == "sample":
        end_at = min(scheduled_end_at, datetime.datetime.now() + datetime.timedelta(minutes=sample_minutes))

    default_asr_mode = normalize_asr_mode(cfg.get("asr_mode"), "hybrid")
    row_asr_mode = field_value(fields, names.get("asr_mode")) if names.get("asr_mode") else ""
    if not row_asr_mode:
        for candidate in ("ASR模式", "质检模式", "识别模式"):
            row_asr_mode = field_value(fields, candidate)
            if row_asr_mode:
                break

    alert_people = alert_people_from_fields(fields, cfg)
    owner = ""
    owner_field = names.get("owner") or names.get("responsible") or names.get("manager")
    if owner_field:
        owner = field_value(fields, owner_field)
    if not owner and alert_people:
        owner = "、".join(person["name"] for person in alert_people)
    if not owner:
        for candidate in ("负责人", "对应负责人", "直播负责人"):
            owner = field_value(fields, candidate)
            if owner:
                break

    return {
        "record_id": record["record_id"],
        "room_name": str(field_value(fields, names["room_name"])).strip(),
        "input": live_id or live_url,
        "start_at": start_at,
        "scheduled_end_at": scheduled_end_at,
        "end_at": end_at,
        "status": status,
        "asr_mode": normalize_asr_mode(row_asr_mode, default_asr_mode),
        "owner": str(owner).strip(),
        "alert_people": alert_people,
        "qc_mode": qc_mode,
        "sample_minutes": sample_minutes,
        "dispatch_status": dispatch_status,
        "priority": str(field_value(fields, configured_field_name(cfg, "priority"))).strip(),
        "machine": str(field_value(fields, configured_field_name(cfg, "machine"))).strip(),
    }


def active_stop_reason(record, cfg, now):
    fields = record.get("fields") or {}
    names = cfg["field_names"]
    live_date = parse_date(field_value(fields, names["date"]))
    end_at = parse_time_or_datetime(field_value(fields, names["end_time"]), live_date)
    if end_at and end_at <= now:
        return "到达飞书结束时间"

    status = normalized_text(field_value(fields, names["status"]))
    stop_statuses = {
        "已跳过",
        "停止",
        "手动停止",
    }
    if status in stop_statuses:
        return f"飞书质检状态变更为 {status}"

    dispatch_status = normalized_text(field_value(fields, configured_field_name(cfg, "dispatch_status")))
    stop_dispatch_statuses = {
        "停止",
        "手动停止",
    }
    if dispatch_status in stop_dispatch_statuses:
        return f"飞书调度状态变更为 {dispatch_status}"
    return ""


def terminate_process(proc, timeout=20):
    if not proc or proc.poll() is not None:
        return
    try:
        proc.terminate()
        proc.wait(timeout=timeout)
    except Exception:
        try:
            proc.kill()
        except Exception:
            pass


def request_graceful_stop(item, reason, timeout=120):
    proc = item.get("process")
    if not proc or proc.poll() is not None:
        return True
    stop_file = item.get("stop_file")
    if stop_file:
        try:
            with open(stop_file, "w", encoding="utf-8") as file:
                file.write(reason or "调度器请求停止")
            log(f"[调度] 已发送温和停止信号，等待报告生成: {stop_file}")
        except OSError as exc:
            log(f"[调度] 无法创建停止信号文件，将强制停止: {exc}")
            terminate_process(proc)
            return False
    try:
        proc.wait(timeout=timeout)
        return proc.returncode == 0
    except subprocess.TimeoutExpired:
        log(f"[调度] 温和停止等待超过 {timeout}s，将强制结束进程。")
        terminate_process(proc)
        return False


def max_auto_retries(cfg):
    scheduler_cfg = cfg.get("scheduler") or {}
    return max(0, parse_positive_int(scheduler_cfg.get("max_auto_retries"), 2))


def should_retry_early_exit(item, now):
    task = item.get("task") or {}
    if item.get("stopped_by_scheduler"):
        return False
    end_at = task.get("end_at")
    if not end_at or now >= end_at:
        return False
    report_path = parse_report_path_from_file(item.get("log_path"))
    report_ready = bool(report_path and os.path.exists(report_path))
    proc = item.get("process")
    return not report_ready or (proc and proc.returncode not in (0, None))


def restart_active_task(item):
    if item.get("log_file") and not item["log_file"].closed:
        item["log_file"].close()
    proc, log_path, log_file, stop_file = start_qc_process(item["task"])
    item.update({
        "process": proc,
        "log_path": log_path,
        "log_file": log_file,
        "stop_file": stop_file,
        "stopped_by_scheduler": "",
        "graceful_stop_ok": False,
    })
    return proc


def finish_active_task(client, names, status_values, record_id, item, final_status=None, error_text=None):
    proc = item["process"]
    if item.get("log_file") and not item["log_file"].closed:
        item["log_file"].close()
    report_path = parse_report_path_from_file(item.get("log_path"))
    report_ready = bool(report_path and os.path.exists(report_path))
    summary = extract_report_summary(report_path)
    ok = proc.returncode == 0
    if not report_ready:
        ok = False
        final_status = status_values["error"]
        missing_report_error = f"本场质检未生成报告，详见日志 {item.get('log_path', '')}"
        error_text = f"{error_text}；{missing_report_error}" if error_text else missing_report_error
    status_value = final_status or (status_values["done"] if ok else status_values["error"])
    completed_normally = status_value == status_values["done"]
    fields = {
        names["status"]: status_value,
        names["actual_end"]: int(time.time() * 1000),
        names["score"]: (
            "" if not completed_normally or summary["score"] == "" else str(summary["score"])
        ),
        names["summary"]: summary["summary"] if completed_normally else "异常结束，不计分",
        names["report_path"]: report_path,
        names["evidence_dir"]: evidence_dir_for_report(report_path),
        names["error"]: error_text if error_text is not None else ("" if ok else f"任务异常，详见日志 {item.get('log_path', '')}"),
    }
    add_field_if_configured(fields, names, "evidence_count", summary.get("evidence_count"))
    add_field_if_configured(fields, names, "reconnect_count", summary.get("reconnect_count"))
    add_field_if_configured(fields, names, "audio_score", summary.get("audio_score"))
    add_field_if_configured(fields, names, "visual_score", summary.get("visual_score"))
    add_field_if_configured(fields, names, "live_score", summary.get("live_score"))
    add_field_if_configured(fields, names, "risk_stats", summary.get("risk_stats"))
    add_field_if_configured(fields, names, "latest_evidence_summary", summary.get("latest_evidence_summary"))
    add_field_if_configured(fields, names, "chunk_count", summary.get("chunk_count"))
    add_field_if_configured(fields, names, "visual_issue_count", summary.get("visual_issue_count"))
    add_field_if_configured(fields, names, "audio_issue_count", summary.get("audio_issue_count"))
    add_field_if_configured(fields, names, "latest_evidence_file", summary.get("latest_evidence_file"))
    update_record_safe(client, record_id, fields)
    stop_file = item.get("stop_file")
    if stop_file:
        try:
            if os.path.exists(stop_file):
                os.remove(stop_file)
        except OSError:
            pass


def classify_issue(issue_text):
    text = str(issue_text or "")
    if any(word in text for word in ("模糊", "水平", "方向", "无人", "正面", "离开", "画面", "镜头")):
        return "visual"
    if any(word in text for word in ("断流", "卡顿", "中断", "录制失败", "直播流")):
        return "live"
    return "audio"


def score_by_buckets(score, audio_count, visual_count, live_count):
    try:
        final_score = int(float(score))
    except (TypeError, ValueError):
        final_score = 100
    audio_penalty = min(80, audio_count * 4)
    visual_penalty = min(80, visual_count * 8)
    live_penalty = min(80, live_count * 5)
    audio_score = max(0, min(100, 100 - audio_penalty))
    visual_score = max(0, min(100, 100 - visual_penalty))
    live_score = max(0, min(100, 100 - live_penalty))
    if audio_count and not visual_count and not live_count:
        audio_score = final_score
    elif visual_count and not audio_count and not live_count:
        visual_score = final_score
    elif live_count and not audio_count and not visual_count:
        live_score = final_score
    return audio_score, visual_score, live_score


def latest_evidence_info(report_path):
    evidence_dir = evidence_dir_for_report(report_path)
    if not os.path.isdir(evidence_dir):
        return 0, "", ""
    files = [
        os.path.join(evidence_dir, name)
        for name in os.listdir(evidence_dir)
        if name.lower().endswith(".mp4")
    ]
    if not files:
        return 0, "", ""
    latest = max(files, key=os.path.getmtime)
    return len(files), os.path.basename(latest), latest


def extract_report_summary(report_path):
    if not report_path or not os.path.exists(report_path):
        return {
            "score": "",
            "summary": "",
            "evidence_count": 0,
            "reconnect_count": 0,
            "audio_score": "",
            "visual_score": "",
            "live_score": "",
            "risk_stats": "",
            "latest_evidence_summary": "",
            "chunk_count": 0,
            "visual_issue_count": 0,
            "audio_issue_count": 0,
            "latest_evidence_file": "",
        }
    wb = openpyxl.load_workbook(report_path, data_only=True)
    ws = wb["直播间汇总"] if "直播间汇总" in wb.sheetnames else wb.active
    headers = [cell.value for cell in ws[1]]
    row = [cell.value for cell in ws[2]] if ws.max_row >= 2 else []
    data = dict(zip(headers, row))

    details = []
    if "违规明细" in wb.sheetnames:
        detail_ws = wb["违规明细"]
        detail_headers = [cell.value for cell in detail_ws[1]]
        for detail_row in detail_ws.iter_rows(min_row=2, values_only=True):
            item = dict(zip(detail_headers, detail_row))
            issue = item.get("违规项") or ""
            if issue:
                details.append(item)

    issue_items = []
    latest_issue = ""
    latest_evidence_file = ""
    for item in details:
        issue_text = str(item.get("违规项") or "")
        if issue_text:
            latest_issue = issue_text
            issue_items.extend([part.strip() for part in re.split(r"[,，、]", issue_text) if part.strip()])
        evidence = str(item.get("证据文件") or "")
        if evidence and evidence != "-":
            latest_evidence_file = os.path.basename(evidence)

    counts = {"audio": 0, "visual": 0, "live": 0}
    risk_stats = {}
    for issue in issue_items:
        bucket = classify_issue(issue)
        counts[bucket] += 1
        risk_stats[issue] = risk_stats.get(issue, 0) + 1

    evidence_count, latest_evidence_name, _ = latest_evidence_info(report_path)
    if latest_evidence_name:
        latest_evidence_file = latest_evidence_name
    score = data.get("最终得分", "")
    audio_score, visual_score, live_score = score_by_buckets(score, counts["audio"], counts["visual"], counts["live"])
    chunk_count = len(details)
    risk_stats_text = "；".join(f"{name}:{count}" for name, count in risk_stats.items())
    latest_summary = latest_issue or data.get("违规摘要", "") or "未发现明显违规"

    return {
        "score": score,
        "summary": data.get("违规摘要", ""),
        "evidence_count": evidence_count,
        "reconnect_count": data.get("重连次数") or 0,
        "audio_score": audio_score,
        "visual_score": visual_score,
        "live_score": live_score,
        "risk_stats": risk_stats_text,
        "latest_evidence_summary": latest_summary,
        "chunk_count": chunk_count,
        "visual_issue_count": counts["visual"],
        "audio_issue_count": counts["audio"],
        "latest_evidence_file": latest_evidence_file,
    }


def parse_report_path(output):
    for line in reversed(output.splitlines()):
        if "REPORT_PATH=" in line:
            return line.split("REPORT_PATH=", 1)[1].strip()
    matches = re.findall(r"Excel 保存成功:\s*(.+\.xlsx)", output)
    return matches[-1].strip() if matches else ""


def parse_report_path_from_file(log_path):
    if not log_path or not os.path.exists(log_path):
        return ""
    with open(log_path, "r", encoding="utf-8", errors="replace") as f:
        return parse_report_path(f.read())


def latest_report_path():
    reports = [
        os.path.join(root, name)
        for root, _, files in os.walk(os.path.join(BASE_DIR, "质检输出留存"))
        for name in files
        if name.endswith(".xlsx")
    ]
    if not reports:
        reports = [
            os.path.join(BASE_DIR, name)
            for name in os.listdir(BASE_DIR)
            if name.startswith("质检报告_") and name.endswith(".xlsx")
        ]
    if not reports:
        return ""
    return max(reports, key=os.path.getmtime)


def evidence_dir_for_report(report_path):
    if not report_path:
        return os.path.join(BASE_DIR, "evidence")
    candidate = os.path.join(os.path.dirname(report_path), "evidence")
    return candidate if os.path.isdir(candidate) else os.path.join(BASE_DIR, "evidence")


def start_qc_process(task):
    os.makedirs(LOG_DIR, exist_ok=True)
    until = task["end_at"].strftime("%Y-%m-%d %H:%M:%S")
    stop_file = os.path.join(LOG_DIR, f"schedule_stop_{task['record_id']}.flag")
    try:
        if os.path.exists(stop_file):
            os.remove(stop_file)
    except OSError:
        pass
    cmd = [
        PYTHON_EXE,
        "-B",
        AUTO_MONITOR,
        "--headless",
        "--inputs",
        task["input"],
        "--until",
        until,
        "--stop-file",
        stop_file,
    ]
    if task.get("room_name"):
        cmd.extend(["--room-name", task["room_name"]])
    if task.get("owner"):
        cmd.extend(["--owner", task["owner"]])
    if task.get("alert_people"):
        cmd.extend([
            "--alert-people-json",
            json.dumps(task["alert_people"], ensure_ascii=False, separators=(",", ":")),
        ])
        recipients = "、".join(
            person.get("name") or person.get("open_id") or "负责人"
            for person in task["alert_people"]
        )
        log(f"[预警] 本场已绑定飞书预警负责人: {recipients}")
    elif task.get("owner"):
        log(f"[预警] 本场仅有负责人姓名“{task['owner']}”，未读取到预警负责人的飞书人员ID，无法真实@。")
    else:
        log("[预警] 本场未配置预警负责人。")
    if task.get("asr_mode"):
        cmd.extend(["--asr-mode", task["asr_mode"]])
    env = os.environ.copy()
    env["PYTHONIOENCODING"] = "utf-8"
    for key in list(env.keys()):
        if key.lower().endswith("proxy"):
            env.pop(key, None)
    log_path = os.path.join(LOG_DIR, f"auto_monitor_{task['record_id']}.log")
    log_file = open(log_path, "a", encoding="utf-8", errors="replace")
    log_file.write(f"\n===== START {datetime.datetime.now():%Y-%m-%d %H:%M:%S} {task['input']} =====\n")
    log_file.flush()
    proc = subprocess.Popen(
        cmd,
        cwd=BASE_DIR,
        stdout=log_file,
        stderr=subprocess.STDOUT,
        text=True,
        encoding="utf-8",
        errors="replace",
        env=env,
    )
    return proc, log_path, log_file, stop_file


def update_record_safe(client, record_id, fields):
    try:
        client.update_record(record_id, fields)
    except Exception as exc:
        log(f"[飞书] 回写失败 {record_id}: {exc}")


def add_field_if_configured(fields, names, key, value):
    field_name = names.get(key)
    if field_name:
        fields[field_name] = "" if value is None else value


def build_arg_parser():
    parser = argparse.ArgumentParser(description="飞书多维表格排播监听")
    parser.add_argument("--once", action="store_true", help="只扫描一次；如果启动了任务，则等待任务完成后退出")
    parser.add_argument("--test-minutes", type=float, help="测试模式：覆盖排播结束时间为当前时间 + N 分钟")
    return parser


def main(argv=None):
    args = build_arg_parser().parse_args(argv)
    existing_pid = read_pid(PID_FILE)
    if existing_pid and existing_pid != os.getpid() and is_pid_running(existing_pid):
        log(f"[排播] 已有飞书排播监听进程运行(pid={existing_pid})，本次启动退出。")
        return
    write_pid(PID_FILE)
    atexit.register(clear_pid, PID_FILE)
    cfg = load_config()
    names = cfg["field_names"]
    status_values = cfg["status_values"]
    client = FeishuClient(cfg["app_id"], cfg["app_secret"], cfg["app_token"], cfg["table_id"])
    active = {}
    log("[排播] 飞书排播监听已启动。")

    while True:
        now = datetime.datetime.now()

        finished = []
        for record_id, item in active.items():
            proc = item["process"]
            if proc.poll() is None:
                continue
            if item.get("log_file"):
                item["log_file"].close()
            report_path = parse_report_path_from_file(item.get("log_path"))
            summary = extract_report_summary(report_path)
            report_ready = bool(report_path and os.path.exists(report_path))
            task_ok = proc.returncode == 0 and report_ready
            fields = {
                names["status"]: status_values["done"] if task_ok else status_values["error"],
                names["actual_end"]: int(time.time() * 1000),
                names["score"]: "" if summary["score"] == "" else str(summary["score"]),
                names["summary"]: summary["summary"],
                names["report_path"]: report_path,
                names["evidence_dir"]: evidence_dir_for_report(report_path),
                names["error"]: "" if task_ok else f"本场质检未正常生成报告，详见日志: {item.get('log_path', '')}",
            }
            add_field_if_configured(fields, names, "evidence_count", summary.get("evidence_count"))
            add_field_if_configured(fields, names, "reconnect_count", summary.get("reconnect_count"))
            add_field_if_configured(fields, names, "audio_score", summary.get("audio_score"))
            add_field_if_configured(fields, names, "visual_score", summary.get("visual_score"))
            add_field_if_configured(fields, names, "live_score", summary.get("live_score"))
            add_field_if_configured(fields, names, "risk_stats", summary.get("risk_stats"))
            add_field_if_configured(fields, names, "latest_evidence_summary", summary.get("latest_evidence_summary"))
            add_field_if_configured(fields, names, "chunk_count", summary.get("chunk_count"))
            add_field_if_configured(fields, names, "visual_issue_count", summary.get("visual_issue_count"))
            add_field_if_configured(fields, names, "audio_issue_count", summary.get("audio_issue_count"))
            add_field_if_configured(fields, names, "latest_evidence_file", summary.get("latest_evidence_file"))
            update_record_safe(client, record_id, fields)
            log(f"[排播] 任务完成并回写: {record_id}")
            finished.append(record_id)
        for record_id in finished:
            active.pop(record_id, None)

        try:
            records = client.list_records()
            for record in records:
                task = get_task_from_record(record, cfg)
                if not task or task["record_id"] in active:
                    continue
                if task["end_at"] <= now:
                    update_record_safe(client, task["record_id"], {
                        names["status"]: status_values["skipped"],
                        names["error"]: "排播结束时间已过，未启动质检",
                    })
                    continue
                if task["start_at"] <= now:
                    if args.test_minutes:
                        task["end_at"] = now + datetime.timedelta(minutes=args.test_minutes)
                    ensure_log_viewer_open()
                    proc, log_path, log_file, stop_file = start_qc_process(task)
                    active[task["record_id"]] = {
                        "task": task,
                        "process": proc,
                        "log_path": log_path,
                        "log_file": log_file,
                        "stop_file": stop_file,
                        "retry_count": 0,
                    }
                    update_record_safe(client, task["record_id"], {
                        names["status"]: status_values["running"],
                        names["actual_start"]: int(time.time() * 1000),
                        names["error"]: "",
                    })
                    log(f"[排播] 已启动质检: {task['room_name'] or task['input']} | log={log_path}")
        except KeyboardInterrupt:
            raise
        except Exception:
            traceback.print_exc()

        if args.once and not active:
            log("[排播] 单次扫描结束。")
            break

        time.sleep(cfg.get("poll_seconds", 30))


def main_v2(argv=None):
    args = build_arg_parser().parse_args(argv)
    existing_pid = read_pid(PID_FILE)
    if existing_pid and existing_pid != os.getpid() and is_pid_running(existing_pid):
        log(f"[调度] 已有监听进程运行(pid={existing_pid})，本次启动退出。")
        return
    write_pid(PID_FILE)
    atexit.register(clear_pid, PID_FILE)
    cfg = load_config()
    if not config_bool(cfg.get("scheduler_enabled"), True):
        log("[调度] 当前电脑已禁用飞书排播监听(scheduler_enabled=false)，监听程序退出。")
        return
    names = cfg["field_names"]
    status_values = cfg["status_values"]
    client = FeishuClient(cfg["app_id"], cfg["app_secret"], cfg["app_token"], cfg["table_id"])
    active = {}
    local_machine = normalize_machine(cfg.get("machine_id") or cfg.get("local_machine") or "A")
    log(
        f"[调度] 飞书监听已启动，机器身份={local_machine}，"
        f"最大并发 {effective_max_concurrency(cfg)} 路。"
    )

    try:
        while True:
            now = datetime.datetime.now()
            try:
                records = client.list_records()
                records_by_id = {record["record_id"]: record for record in records}
            except Exception:
                traceback.print_exc()
                records = []
                records_by_id = {}

            finished = []
            for record_id, item in list(active.items()):
                proc = item["process"]
                record = records_by_id.get(record_id)
                if proc.poll() is None and record:
                    reason = active_stop_reason(record, cfg, now)
                    if reason:
                        log(f"[调度] 停止运行中质检: {item['task'].get('room_name') or item['task'].get('input')} | {reason}")
                        item["graceful_stop_ok"] = request_graceful_stop(item, reason)
                        item["stopped_by_scheduler"] = reason

                if proc.poll() is None:
                    continue

                if should_retry_early_exit(item, now):
                    retry_count = int(item.get("retry_count") or 0)
                    retry_limit = max_auto_retries(cfg)
                    if retry_count < retry_limit:
                        retry_count += 1
                        item["retry_count"] = retry_count
                        reason_text = (
                            f"质检进程在计划结束前异常退出，"
                            f"正在自动重试 {retry_count}/{retry_limit}"
                        )
                        log(
                            f"[调度] {reason_text}: "
                            f"{item['task'].get('room_name') or item['task'].get('input')}"
                        )
                        restart_active_task(item)
                        update_record_safe(client, record_id, {
                            names["status"]: status_values["running"],
                            names["error"]: reason_text,
                        })
                        continue

                reason = item.get("stopped_by_scheduler")
                final_status = (
                    status_values["done"]
                    if proc.returncode == 0 and (not reason or item.get("graceful_stop_ok", False))
                    else status_values["error"]
                )
                finish_active_task(
                    client,
                    names,
                    status_values,
                    record_id,
                    item,
                    final_status=final_status,
                    error_text=reason or None,
                )
                update_record_safe(client, record_id, dispatch_update_fields(
                    cfg,
                    dispatch_status=configured_value(cfg, "done") if final_status == status_values["done"] else configured_value(cfg, "failed"),
                    actual_sample_end=int(time.time() * 1000),
                    uncovered_reason=reason or "",
                ))
                log(f"[调度] 任务完成并回写: {record_id}")
                finished.append(record_id)
            for record_id in finished:
                active.pop(record_id, None)

            try:
                candidates = []
                for record in records:
                    task = get_dispatch_task_from_record(record, cfg)
                    if not task or task["record_id"] in active:
                        continue
                    if not task_machine_matches(task, cfg):
                        continue
                    if task["scheduled_end_at"] <= now:
                        update_record_safe(client, task["record_id"], {
                            names["status"]: status_values["skipped"],
                            names["error"]: "排播结束时间已过，未启动质检",
                            **dispatch_update_fields(
                                cfg,
                                dispatch_status=configured_value(cfg, "uncovered"),
                                uncovered_reason="排播结束时间已过，未启动质检",
                            ),
                        })
                        continue
                    if task["start_at"] <= now:
                        candidates.append(task)
                    else:
                        update_record_safe(client, task["record_id"], dispatch_update_fields(
                            cfg,
                            dispatch_status=configured_value(cfg, "not_queued"),
                            uncovered_reason="",
                        ))

                start_tasks, queued_tasks, uncovered_tasks = build_coverage_plan(
                    candidates,
                    active.values(),
                    now,
                    effective_max_concurrency(cfg),
                )
                for task in uncovered_tasks:
                    reason = task.get("_uncovered_reason") or "当前并发容量不足，无法完成抽检覆盖"
                    update_record_safe(client, task["record_id"], {
                        names["status"]: status_values["skipped"],
                        names["error"]: reason,
                        **dispatch_update_fields(
                            cfg,
                            dispatch_status=configured_value(cfg, "uncovered"),
                            uncovered_reason=reason,
                        ),
                    })

                for task in start_tasks:
                    if args.test_minutes:
                        task["end_at"] = min(task["end_at"], now + datetime.timedelta(minutes=args.test_minutes))
                    ensure_log_viewer_open()
                    proc, log_path, log_file, stop_file = start_qc_process(task)
                    active[task["record_id"]] = {
                        "task": task,
                        "process": proc,
                        "log_path": log_path,
                        "log_file": log_file,
                        "stop_file": stop_file,
                        "retry_count": 0,
                    }
                    start_ms = int(time.time() * 1000)
                    update_record_safe(client, task["record_id"], {
                        names["status"]: status_values["running"],
                        names["actual_start"]: start_ms,
                        names["error"]: "",
                        **dispatch_update_fields(
                            cfg,
                            dispatch_status=configured_value(cfg, "running"),
                            planned_sample_start=int(task.get("_planned_start", now).timestamp() * 1000),
                            actual_sample_start=start_ms,
                            uncovered_reason="",
                        ),
                    })
                    log(f"[调度] 已启动质检: {task['room_name'] or task['input']} | until={task['end_at']:%Y-%m-%d %H:%M:%S} | log={log_path}")

                for task in queued_tasks:
                    update_record_safe(client, task["record_id"], dispatch_update_fields(
                        cfg,
                        dispatch_status=configured_value(cfg, "queued"),
                        planned_sample_start=int(task.get("_planned_start", now).timestamp() * 1000),
                        uncovered_reason="",
                    ))
            except KeyboardInterrupt:
                raise
            except Exception:
                traceback.print_exc()

            if args.once and not active:
                log("[调度] 单次扫描结束。")
                break
            time.sleep(cfg.get("poll_seconds", 30))
    finally:
        for record_id, item in list(active.items()):
            request_graceful_stop(item, "监听服务停止", timeout=90)
            if item.get("log_file") and not item["log_file"].closed:
                item["log_file"].close()
            log(f"[调度] 监听退出，已请求子质检进程收尾: {record_id}")


if __name__ == "__main__":
    main_v2()
