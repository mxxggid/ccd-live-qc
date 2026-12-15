import datetime
import atexit
import ctypes
import json
import mimetypes
import os
import re
import socket
import subprocess
import sys
import traceback
from http.server import ThreadingHTTPServer, BaseHTTPRequestHandler
from urllib.parse import parse_qs, unquote, urlparse

import openpyxl

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
OUTPUT_ROOT = os.path.join(BASE_DIR, "质检输出留存")
LOG_DIR = os.path.join(BASE_DIR, "logs")
PID_FILE = os.path.join(LOG_DIR, "dashboard_server.pid")
HOST = os.environ.get("QC_DASHBOARD_HOST", "127.0.0.1")
PORT = int(os.environ.get("QC_DASHBOARD_PORT", "8765"))
ACTIVE_LOG_SECONDS = 180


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


def is_dashboard_port_open():
    try:
        with socket.create_connection(("127.0.0.1", PORT), timeout=0.5):
            return True
    except OSError:
        return False


def read_text(path, limit=160_000):
    try:
        size = os.path.getsize(path)
        with open(path, "rb") as f:
            if size > limit:
                f.seek(size - limit)
            data = f.read()
        return data.decode("utf-8", errors="replace")
    except Exception:
        return ""


def today_key():
    return datetime.date.today().strftime("%Y-%m-%d")


def date_range(range_key):
    today = datetime.date.today()
    if range_key == "yesterday":
        start = today - datetime.timedelta(days=1)
        end = start
        label = "昨日"
    elif range_key == "week":
        start = today - datetime.timedelta(days=today.weekday())
        end = today
        label = "本周"
    elif range_key == "month":
        start = today.replace(day=1)
        end = today
        label = "本月"
    else:
        start = today
        end = today
        range_key = "today"
        label = "当日"
    return range_key, start, end, label


def date_in_range(value, start, end):
    return value is not None and start <= value <= end


def as_int(value, default=0):
    try:
        if value in ("", None):
            return default
        return int(float(value))
    except (TypeError, ValueError):
        return default


def compact_path(path):
    if not path:
        return ""
    try:
        return os.path.relpath(path, BASE_DIR)
    except ValueError:
        return path


def parse_live_id(text):
    match = re.search(r"(\d{5,})", str(text or ""))
    return match.group(1) if match else ""


def status_rank(status):
    text = str(status or "")
    if "质检中" in text or "运行" in text:
        return 0
    if "异常" in text or "错误" in text:
        return 1
    if "待" in text or "未" in text:
        return 2
    if "完成" in text:
        return 3
    return 4


def normalize_status(status, has_report=False):
    text = str(status or "").strip()
    if not text and has_report:
        return "已完成"
    if not text:
        return "未质检"
    if "质检中" in text:
        return "质检中"
    if "完成" in text:
        return "已完成"
    if "异常" in text or "错误" in text:
        return "异常"
    if "跳过" in text:
        return "已跳过"
    if "待" in text or "未" in text:
        return "未质检"
    return text


def read_report(report_path):
    wb = openpyxl.load_workbook(report_path, data_only=True)
    ws = wb["直播间汇总"] if "直播间汇总" in wb.sheetnames else wb.active
    headers = [cell.value for cell in ws[1]]
    row = [cell.value for cell in ws[2]] if ws.max_row >= 2 else []
    data = dict(zip(headers, row))

    details = []
    if "违规明细" in wb.sheetnames:
        detail_ws = wb["违规明细"]
        detail_headers = [cell.value for cell in detail_ws[1]]
        for row in detail_ws.iter_rows(min_row=2, values_only=True):
            item = dict(zip(detail_headers, row))
            if any(item.values()):
                details.append(item)

    evidence_dir = os.path.join(os.path.dirname(report_path), "evidence")
    evidence_count = 0
    preview_video = ""
    if os.path.isdir(evidence_dir):
        evidence_files = [
            os.path.join(evidence_dir, name)
            for name in os.listdir(evidence_dir)
            if name.lower().endswith(".mp4")
        ]
        evidence_count = len(evidence_files)
        if evidence_files:
            preview_video = max(evidence_files, key=os.path.getmtime)

    return {
        "room": data.get("直播间") or os.path.basename(os.path.dirname(report_path)),
        "live_id": parse_live_id(data.get("输入来源")),
        "source": data.get("输入来源") or "",
        "start": data.get("开始时间") or "",
        "end": data.get("结束时间") or "",
        "end_reason": data.get("结束原因") or "",
        "score": data.get("最终得分"),
        "deduction": data.get("总扣分") or 0,
        "reconnect": data.get("重连次数") or 0,
        "summary": data.get("违规摘要") or "",
        "report_path": report_path,
        "evidence_dir": evidence_dir if os.path.isdir(evidence_dir) else "",
        "evidence_count": evidence_count,
        "preview_video": compact_path(preview_video),
        "details": details,
        "mtime": os.path.getmtime(report_path),
    }


def parse_output_dir_date(name):
    match = re.match(r"(\d{4}-\d{2}-\d{2})_", name)
    if not match:
        return None
    try:
        return datetime.datetime.strptime(match.group(1), "%Y-%m-%d").date()
    except ValueError:
        return None


def reports_for_range(start_date, end_date):
    reports = []
    if not os.path.isdir(OUTPUT_ROOT):
        return reports
    for day_name in os.listdir(OUTPUT_ROOT):
        day = parse_output_dir_date(day_name)
        if not date_in_range(day, start_date, end_date):
            continue
        day_dir = os.path.join(OUTPUT_ROOT, day_name)
        if not os.path.isdir(day_dir):
            continue
        for root, _, files in os.walk(day_dir):
            for name in files:
                if not name.lower().endswith(".xlsx"):
                    continue
                path = os.path.join(root, name)
                try:
                    report = read_report(path)
                    report["report_date"] = day.strftime("%Y-%m-%d")
                    reports.append(report)
                except Exception as exc:
                    reports.append({
                        "room": os.path.basename(root),
                        "status": "报告读取失败",
                        "summary": str(exc),
                        "report_path": path,
                        "evidence_count": 0,
                        "details": [],
                        "mtime": os.path.getmtime(path),
                        "report_date": day.strftime("%Y-%m-%d"),
                    })
    return reports


def latest_reports_by_room(reports):
    latest = {}
    for report in reports:
        key = report.get("live_id") or report.get("room") or report.get("report_path")
        old = latest.get(key)
        if not old or report.get("mtime", 0) > old.get("mtime", 0):
            latest[key] = report
    return latest


def parse_datetime_loose(value):
    text = str(value or "").strip()
    if not text:
        return None
    normalized = text.replace("/", "-").replace(".", "-")
    match = re.search(r"\d{4}-\d{2}-\d{2}\s+\d{1,2}:\d{2}(?::\d{2})?", normalized)
    if match:
        candidate = match.group(0)
        for fmt in ("%Y-%m-%d %H:%M:%S", "%Y-%m-%d %H:%M"):
            try:
                return datetime.datetime.strptime(candidate, fmt)
            except ValueError:
                pass
    match = re.search(r"\d{1,2}:\d{2}(?::\d{2})?", normalized)
    if match:
        candidate = f"{today_key()} {match.group(0)}"
        for fmt in ("%Y-%m-%d %H:%M:%S", "%Y-%m-%d %H:%M"):
            try:
                return datetime.datetime.strptime(candidate, fmt)
            except ValueError:
                pass
    for fmt in (
        "%Y-%m-%d %H:%M:%S",
        "%Y-%m-%d %H:%M",
        "%Y/%m/%d %H:%M:%S",
        "%Y/%m/%d %H:%M",
        "%Y.%m.%d %H:%M:%S",
        "%Y.%m.%d %H:%M",
    ):
        try:
            return datetime.datetime.strptime(normalized, fmt)
        except ValueError:
            pass
    return None


def path_key(path):
    return os.path.normcase(os.path.abspath(str(path or ""))) if path else ""


def task_session_key(task):
    if task.get("record_id"):
        return f"rec:{task['record_id']}"
    return "|".join(
        str(task.get(name) or "")
        for name in ("live_id", "room", "date", "start", "actual_start")
    )


def find_report_for_task(task, reports, used_reports):
    report_path = task.get("report_path")
    if report_path:
        wanted = path_key(report_path)
        for report in reports:
            report_key = path_key(report.get("report_path"))
            if report_key and report_key == wanted:
                return report

    live_id = str(task.get("live_id") or "")
    candidates = [
        report for report in reports
        if id(report) not in used_reports and (not live_id or str(report.get("live_id") or "") == live_id)
    ]
    if not candidates:
        return None

    target_dt = parse_datetime_loose(task.get("actual_start")) or parse_datetime_loose(
        f"{task.get('date', '')} {task.get('start', '')}".strip()
    )
    if target_dt:
        scored = []
        for report in candidates:
            report_dt = parse_datetime_loose(report.get("start"))
            if not report_dt:
                continue
            delta = abs((report_dt - target_dt).total_seconds())
            if delta <= 30 * 60:
                scored.append((delta, report))
        if scored:
            scored.sort(key=lambda item: item[0])
            return scored[0][1]

    if len(candidates) == 1:
        return candidates[0]
    return None


def extract_room_from_log(text):
    counts = {}
    for line in text.splitlines():
        match = re.match(r"^\[([^\]]{1,40})\]", line.strip())
        if not match:
            continue
        name = match.group(1).strip()
        if name in {"系统", "报告", "音频", "视频"}:
            continue
        counts[name] = counts.get(name, 0) + 1
    if counts:
        return max(counts, key=counts.get)
    return ""


def active_log_tasks():
    tasks = {}
    if not os.path.isdir(LOG_DIR):
        return tasks
    now = datetime.datetime.now().timestamp()
    for name in os.listdir(LOG_DIR):
        if not name.startswith("auto_monitor_") or not name.endswith(".log"):
            continue
        path = os.path.join(LOG_DIR, name)
        try:
            age = now - os.path.getmtime(path)
        except OSError:
            continue
        text = read_text(path, 120_000)
        current_run = text
        if "===== START" in text:
            current_run = "===== START" + text.rsplit("===== START", 1)[-1]
        finished = any(mark in current_run for mark in ("REPORT_PATH=", "线程已退出", "Excel 保存成功"))
        if age > ACTIVE_LOG_SECONDS or finished:
            continue
        room = extract_room_from_log(current_run) or name
        live_id = parse_live_id(current_run)
        record_id = name[len("auto_monitor_"):-len(".log")]
        key = f"rec:{record_id}" if record_id else (live_id or room)
        tasks[key] = {
            "record_id": record_id,
            "room": room,
            "live_id": live_id,
            "status": "质检中",
            "summary": "正在实时质检",
            "log_path": compact_path(path),
            "last_log_at": datetime.datetime.fromtimestamp(os.path.getmtime(path)).strftime("%Y-%m-%d %H:%M:%S"),
        }
    return tasks


def latest_evidence_video_for_range(start_date, end_date):
    latest = ""
    latest_mtime = 0
    if not os.path.isdir(OUTPUT_ROOT):
        return ""
    for day_name in os.listdir(OUTPUT_ROOT):
        day = parse_output_dir_date(day_name)
        if not date_in_range(day, start_date, end_date):
            continue
        day_dir = os.path.join(OUTPUT_ROOT, day_name)
        for root, _, files in os.walk(day_dir):
            if os.path.basename(root).lower() != "evidence":
                continue
            for name in files:
                if not name.lower().endswith(".mp4"):
                    continue
                path = os.path.join(root, name)
                try:
                    mtime = os.path.getmtime(path)
                except OSError:
                    continue
                if mtime > latest_mtime:
                    latest_mtime = mtime
                    latest = path
    return compact_path(latest)


def load_feishu_tasks(start_date, end_date):
    try:
        import schedule_monitor
        from feishu_client import FeishuClient

        cfg = schedule_monitor.load_config()
        names = cfg["field_names"]
        client = FeishuClient(cfg["app_id"], cfg["app_secret"], cfg["app_token"], cfg["table_id"])
        records = client.list_records()
        tasks = []
        def value(fields, key):
            field_name = names.get(key)
            return schedule_monitor.field_value(fields, field_name) if field_name else ""

        for record in records:
            fields = record.get("fields") or {}
            live_date = schedule_monitor.parse_date(schedule_monitor.field_value(fields, names["date"]))
            if not date_in_range(live_date, start_date, end_date):
                continue
            live_id = str(schedule_monitor.field_value(fields, names["live_id"])).strip()
            live_url = str(schedule_monitor.field_value(fields, names["live_url"])).strip()
            tasks.append({
                "record_id": record.get("record_id"),
                "room": str(schedule_monitor.field_value(fields, names["room_name"])).strip() or live_id or live_url or "未命名直播间",
                "live_id": live_id or parse_live_id(live_url),
                "live_url": live_url,
                "start": str(schedule_monitor.field_value(fields, names["start_time"]) or ""),
                "end": str(schedule_monitor.field_value(fields, names["end_time"]) or ""),
                "actual_start": str(schedule_monitor.field_value(fields, names["actual_start"]) or ""),
                "actual_end": str(schedule_monitor.field_value(fields, names["actual_end"]) or ""),
                "status": str(schedule_monitor.field_value(fields, names["status"]) or ""),
                "score": schedule_monitor.field_value(fields, names["score"]),
                "summary": str(schedule_monitor.field_value(fields, names["summary"]) or ""),
                "report_path": str(schedule_monitor.field_value(fields, names["report_path"]) or ""),
                "evidence_dir": str(schedule_monitor.field_value(fields, names["evidence_dir"]) or ""),
                "error": str(schedule_monitor.field_value(fields, names["error"]) or ""),
                "evidence_count": as_int(value(fields, "evidence_count")),
                "reconnect": as_int(value(fields, "reconnect_count")),
                "audio_score": value(fields, "audio_score"),
                "visual_score": value(fields, "visual_score"),
                "live_score": value(fields, "live_score"),
                "risk_stats": str(value(fields, "risk_stats") or ""),
                "latest_evidence_summary": str(value(fields, "latest_evidence_summary") or ""),
                "chunk_count": as_int(value(fields, "chunk_count")),
                "visual_issue_count": as_int(value(fields, "visual_issue_count")),
                "audio_issue_count": as_int(value(fields, "audio_issue_count")),
                "latest_evidence_file": str(value(fields, "latest_evidence_file") or ""),
                "date": live_date.strftime("%Y-%m-%d") if live_date else "",
            })
        return tasks, ""
    except Exception as exc:
        return [], f"飞书数据读取失败：{exc}"


def log_events(limit=18):
    events = []
    if not os.path.isdir(LOG_DIR):
        return events
    files = sorted(
        [os.path.join(LOG_DIR, name) for name in os.listdir(LOG_DIR) if name.endswith(".log")],
        key=lambda p: os.path.getmtime(p),
        reverse=True,
    )
    keywords = ("已启动质检", "任务完成", "发现问题", "断流重连", "重连成功", "Excel 保存成功", "REPORT_PATH")
    for path in files[:8]:
        text = read_text(path, 80_000)
        for line in text.splitlines():
            if any(key in line for key in keywords):
                events.append({
                    "file": os.path.basename(path),
                    "message": line,
                    "mtime": os.path.getmtime(path),
                })
    return events[-limit:][::-1]


def issue_bucket(text):
    text = str(text or "")
    buckets = {
        "语速过慢": text.count("语速过慢"),
        "无讲解/静音": text.count("无讲解") + text.count("静音"),
        "无效重复讲解": text.count("无效重复讲解"),
        "营销引导缺失": text.count("未出现营销引导"),
        "主播离场/无人": text.count("主播离开") + text.count("画面无人"),
        "未正面面对镜头": text.count("未正面面对镜头"),
        "镜头模糊": text.count("镜头模糊"),
    }
    return buckets


def infer_reconnect_count(*texts):
    combined = "\n".join(str(text or "") for text in texts)
    if not combined.strip():
        return 0
    explicit = []
    for pattern in (
        r"重连\s*(\d+)\s*次",
        r"重连次数[:：]?\s*(\d+)",
        r"累计重连[:：]?\s*(\d+)",
    ):
        explicit.extend(int(match) for match in re.findall(pattern, combined))
    if explicit:
        return max(explicit)

    count = 0
    for word in ("断流重连", "直播流长时间断流", "录制失败", "切片失败", "直播流卡顿", "画面中断"):
        count += combined.count(word)
    return count


def normalize_room_reconnect(room):
    reconnect = as_int(room.get("reconnect"))
    inferred = infer_reconnect_count(
        room.get("summary"),
        room.get("risk_stats"),
        room.get("latest_evidence_summary"),
        room.get("end_reason"),
    )
    room["reconnect"] = max(reconnect, inferred)
    return room


def build_dashboard_data(range_key="today"):
    range_key, start_date, end_date, range_label = date_range(range_key)
    reports = reports_for_range(start_date, end_date)
    tasks, feishu_error = load_feishu_tasks(start_date, end_date)
    active_tasks = active_log_tasks() if range_key == "today" else {}

    rooms = []
    seen = set()
    used_reports = set()
    for task in tasks:
        key = task_session_key(task)
        report = find_report_for_task(task, reports, used_reports)
        if report:
            used_reports.add(id(report))
        status = normalize_status(task.get("status"), has_report=bool(report))
        active_task = active_tasks.get(key)
        if active_task:
            status = "质检中"
        room = {
            **task,
            **(active_task or {}),
            "status": status,
            "score": task.get("score") if task.get("score") not in ("", None) else (report or {}).get("score"),
            "summary": task.get("summary") or task.get("latest_evidence_summary") or (report or {}).get("summary", ""),
            "report_path": task.get("report_path") or compact_path((report or {}).get("report_path", "")),
            "evidence_dir": task.get("evidence_dir") or compact_path((report or {}).get("evidence_dir", "")),
            "evidence_count": task.get("evidence_count") or (report or {}).get("evidence_count", 0),
            "preview_video": (report or {}).get("preview_video", ""),
            "deduction": (report or {}).get("deduction", 0),
            "reconnect": task.get("reconnect") or (report or {}).get("reconnect", 0),
            "end_reason": (report or {}).get("end_reason", ""),
            "audio_score": task.get("audio_score"),
            "visual_score": task.get("visual_score"),
            "live_score": task.get("live_score"),
            "risk_stats": task.get("risk_stats"),
            "latest_evidence_summary": task.get("latest_evidence_summary"),
            "chunk_count": task.get("chunk_count"),
            "visual_issue_count": task.get("visual_issue_count"),
            "audio_issue_count": task.get("audio_issue_count"),
            "latest_evidence_file": task.get("latest_evidence_file"),
        }
        rooms.append(room)
        seen.add(key)

    for key, active_task in active_tasks.items():
        if key in seen:
            continue
        rooms.append({
            **active_task,
            "score": None,
            "deduction": 0,
            "reconnect": 0,
            "evidence_count": 0,
            "preview_video": "",
            "date": today_key(),
        })
        seen.add(key)

    for report in reports:
        if id(report) in used_reports:
            continue
        rooms.append({
            "room": report.get("room"),
            "live_id": report.get("live_id"),
            "status": "已完成",
            "score": report.get("score"),
            "summary": report.get("summary"),
            "report_path": compact_path(report.get("report_path")),
            "evidence_dir": compact_path(report.get("evidence_dir")),
            "evidence_count": report.get("evidence_count", 0),
            "preview_video": report.get("preview_video", ""),
            "deduction": report.get("deduction", 0),
            "reconnect": report.get("reconnect", 0),
            "end_reason": report.get("end_reason", ""),
            "start": report.get("start"),
            "end": report.get("end"),
            "date": report.get("report_date", ""),
        })

    rooms = [normalize_room_reconnect(room) for room in rooms]

    def room_time(item):
        dt = (
            parse_datetime_loose(item.get("actual_start"))
            or parse_datetime_loose(item.get("start"))
            or parse_datetime_loose(f"{item.get('date', '')} {item.get('start', '')}".strip())
        )
        return dt.timestamp() if dt else 0

    def room_sort_key(item):
        # Running rooms should always stay above finished rooms; each group is newest first.
        status = str(item.get("status") or "")
        running_priority = 0 if "质检中" in status or "璐ㄦ涓" in status else 1
        return (running_priority, -room_time(item))

    rooms.sort(key=room_sort_key)

    completed_scores = [int(room["score"]) for room in rooms if str(room.get("score", "")).isdigit()]
    avg_score = round(sum(completed_scores) / len(completed_scores), 1) if completed_scores else None
    evidence_count = sum(int(room.get("evidence_count") or 0) for room in rooms)
    reconnect_count = sum(int(room.get("reconnect") or 0) for room in rooms)
    running_count = sum(1 for room in rooms if room.get("status") == "质检中")
    warning_count = sum(1 for room in rooms if room.get("status") in ("异常", "断流重连中"))

    buckets = {
        "语速过慢": 0,
        "无讲解/静音": 0,
        "无效重复讲解": 0,
        "营销引导缺失": 0,
        "主播离场/无人": 0,
        "未正面面对镜头": 0,
        "镜头模糊": 0,
    }
    for room in rooms:
        for name, count in issue_bucket(room.get("summary")).items():
            buckets[name] += count
        for name, count in issue_bucket(room.get("risk_stats")).items():
            buckets[name] += count

    latest_evidence_video = latest_evidence_video_for_range(start_date, end_date)
    featured_room = next((room for room in rooms if room.get("preview_video") == latest_evidence_video and latest_evidence_video), None)
    if not featured_room:
        featured_room = next((room for room in rooms if room.get("preview_video")), rooms[0] if rooms else {})
    if latest_evidence_video:
        featured_room = {**featured_room, "preview_video": latest_evidence_video}

    return {
        "date": today_key(),
        "range": range_key,
        "range_label": range_label,
        "range_start": start_date.strftime("%Y-%m-%d"),
        "range_end": end_date.strftime("%Y-%m-%d"),
        "updated_at": datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "feishu_error": feishu_error,
        "summary": {
            "rooms": len(rooms),
            "running": running_count,
            "avg_score": avg_score,
            "evidence": evidence_count,
            "reconnect": reconnect_count,
            "warning": warning_count,
        },
        "issue_buckets": buckets,
        "featured_room": featured_room,
        "active_log_count": len(active_tasks),
        "rooms": rooms,
    }


HTML = r"""<!doctype html>
<html lang="zh-CN">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>BBP-智能直播质检系统</title>
  <style>
    :root{--bg:#07111f;--panel:#0d1c34;--panel2:#112442;--line:#24466f;--text:#f4f8ff;--muted:#9fb0c7;--blue:#2c76ff;--green:#62ffb1;--yellow:#ffb32c;--red:#ff5b62;--cyan:#5bdcff;--purple:#8f6bff}
    *{box-sizing:border-box}body{margin:0;background:radial-gradient(circle at 22% 0,#143a73 0,#07111f 34%,#050b14 100%);color:var(--text);font-family:"Microsoft YaHei UI",Arial,sans-serif}
    .page{padding:22px 28px 28px;min-height:100vh}.top{display:flex;align-items:center;justify-content:space-between;margin-bottom:14px;border-bottom:1px solid rgba(102,139,190,.18);padding-bottom:14px}.brand{display:flex;align-items:center;gap:12px}.logo{width:42px;height:42px;border-radius:50%;border:1px solid #149fe4;display:grid;place-items:center;background:#06182a;overflow:hidden}.logo img{width:100%;height:100%;object-fit:contain;display:block}.brand h1{font-size:24px;margin:0}.meta{color:var(--muted);font-size:13px;margin-top:4px}.actions{display:flex;gap:10px}.btn{background:#1c62e8;color:white;border:1px solid #5a91ff;border-radius:4px;padding:10px 16px;font-weight:700;cursor:pointer}.btn.secondary{background:#10233f;color:#dceaff}.range-tabs{display:flex;gap:8px;margin:0 0 18px}.range-tab{background:rgba(16,35,63,.88);border:1px solid rgba(90,145,255,.38);color:#cfe2ff;border-radius:999px;padding:8px 16px;font-weight:800;cursor:pointer}.range-tab.active{background:#1c62e8;color:#fff;box-shadow:0 0 0 1px rgba(91,220,255,.25) inset}
    .hero{display:grid;grid-template-columns:minmax(520px,.95fr) minmax(640px,1.05fr);gap:22px;margin-bottom:14px;align-items:stretch}.hero-copy{padding:22px 6px 8px;display:flex;flex-direction:column;justify-content:center}.eyebrow{display:inline-flex;align-self:flex-start;color:#b9d5ff;background:rgba(48,104,214,.22);border:1px solid rgba(93,145,255,.35);border-radius:999px;padding:6px 12px;font-size:12px;margin-bottom:14px}.hero h2{font-size:50px;line-height:1.06;margin:0 0 14px;letter-spacing:0}.hero p{font-size:17px;line-height:1.85;color:#c9d9ee;max-width:800px;margin:0}.caps{display:grid;grid-template-columns:repeat(4,1fr);gap:10px;margin-top:22px}.cap{background:rgba(16,38,72,.78);border:1px solid rgba(95,135,190,.28);border-radius:8px;padding:13px}.cap b{display:block;font-size:14px}.cap span{display:block;color:#9fb0c7;font-size:12px;margin-top:6px}
    .showcase{background:rgba(13,28,52,.88);border:1px solid var(--line);border-radius:8px;padding:12px;display:grid;grid-template-columns:1.75fr .82fr;gap:12px;align-self:center}.video{position:relative;background:#050b14;border:1px solid rgba(91,145,255,.32);border-radius:6px;overflow:hidden;aspect-ratio:16/9;min-height:286px}.video video{width:100%;height:100%;object-fit:cover;display:block}.video .fallback{position:absolute;inset:0;display:grid;place-items:center;color:#9fb0c7}.video-bar{position:absolute;left:0;right:0;bottom:0;height:46px;background:linear-gradient(180deg,transparent,rgba(0,0,0,.82));display:flex;align-items:center;justify-content:space-between;padding:0 12px;font-size:12px}.dot{width:9px;height:9px;background:#ff4b4b;border-radius:50%;display:inline-block;margin-right:8px}.score-panel{background:#0b1c35;border:1px solid rgba(95,135,190,.24);border-radius:6px;padding:18px;min-width:240px}.score-panel label{color:#9fb0c7;font-size:13px}.big-score{font-size:48px;color:var(--green);font-weight:900;margin:4px 0}.score-line{display:grid;grid-template-columns:64px 1fr 34px;gap:9px;align-items:center;margin-top:16px;font-size:13px}.score-bar{height:7px;background:#163151;border-radius:99px;overflow:hidden}.score-bar i{display:block;height:100%;background:linear-gradient(90deg,#62ffb1,#5bdcff)}
    .stats{display:grid;grid-template-columns:repeat(5,1fr);gap:12px;margin-bottom:12px}.stat{background:linear-gradient(145deg,rgba(17,42,78,.94),rgba(11,26,49,.94));border:1px solid var(--line);border-radius:8px;padding:15px;min-height:96px}.stat label{display:block;color:#b7c7df;font-size:13px}.stat strong{font-size:32px;display:block;margin-top:8px}.stat span{font-size:12px;color:var(--green)}
    .grid{display:grid;grid-template-columns:1.48fr .98fr;gap:14px;align-items:start}.panel{background:rgba(13,28,52,.94);border:1px solid var(--line);border-radius:8px;overflow:hidden;align-self:start}.panel h3{font-size:18px;margin:0;padding:14px 16px;border-bottom:1px solid var(--line);display:flex;justify-content:space-between}.room-scroll{height:454px;overflow-y:auto;scrollbar-color:#2c76ff #0b1a31;scrollbar-width:thin}.room-scroll::-webkit-scrollbar{width:9px}.room-scroll::-webkit-scrollbar-track{background:#0b1a31}.room-scroll::-webkit-scrollbar-thumb{background:#2c76ff;border-radius:999px;border:2px solid #0b1a31}.rooms{width:100%;border-collapse:collapse}.rooms th,.rooms td{padding:12px 14px;border-bottom:1px solid rgba(82,123,176,.18);text-align:left;font-size:14px;vertical-align:top}.rooms thead th{position:sticky;top:0;z-index:2}.rooms th{color:#bcd1f0;background:#0b1a31}.rooms tbody tr{height:88px}.rooms tbody tr:first-child{background:rgba(44,118,255,.08)}.room-name{font-weight:800;font-size:15px}.sub{color:var(--muted);font-size:12px;margin-top:4px}.status{display:inline-flex;align-items:center;border-radius:999px;padding:4px 9px;font-size:12px;font-weight:800}.s-done{background:rgba(98,255,177,.12);color:var(--green)}.s-run{background:rgba(91,220,255,.12);color:var(--cyan)}.s-pending{background:rgba(255,179,44,.12);color:var(--yellow)}.s-error{background:rgba(255,91,98,.14);color:var(--red)}.score{font-size:22px;font-weight:900}.summary{max-width:350px;color:#c8d8ef;line-height:1.55;white-space:pre-line;max-height:70px;overflow:hidden}.bars{padding:10px 18px 18px}.bar-row{display:grid;grid-template-columns:92px 1fr 44px;align-items:center;gap:12px;margin:14px 0;color:#dceaff}.bar{height:9px;border-radius:99px;background:#163151;overflow:hidden}.bar i{display:block;height:100%;background:linear-gradient(90deg,#62ffb1,#5bdcff)}.risk-layout{display:grid;grid-template-columns:168px 1fr;gap:18px;align-items:center;min-height:454px;padding:18px}.donut{width:148px;height:148px;border-radius:50%;background:conic-gradient(var(--yellow) 0deg,var(--red) 0deg,var(--blue) 0deg,var(--purple) 0deg,#153050 0deg);display:grid;place-items:center;margin:auto;position:relative}.donut::before{content:"";width:84px;height:84px;background:#0d1c34;border-radius:50%;position:absolute}.donut-center{position:relative;text-align:center}.donut-center b{font-size:32px}.donut-center span{display:block;color:#9fb0c7;font-size:12px}.empty{padding:28px;color:var(--muted);text-align:center}.notice{margin-bottom:14px;color:#ffd166;background:rgba(255,209,102,.1);border:1px solid rgba(255,209,102,.25);padding:10px 14px;border-radius:8px;display:none}
    @media(max-width:1200px){.hero,.grid{grid-template-columns:1fr}.stats{grid-template-columns:repeat(2,1fr)}.showcase{grid-template-columns:1fr}.hero h2{font-size:42px}.caps{grid-template-columns:repeat(2,1fr)}}
  </style>
</head>
<body>
  <main class="page">
    <div class="top">
      <div class="brand"><div class="logo"><img src="/media?path=assets%2Fbbp-logo.png" alt="BBP"></div><div><h1>BBP-智能直播质检系统</h1><div class="meta" id="meta">正在读取数据...</div></div></div>
      <div class="actions"><button class="btn secondary" onclick="loadData()">立即刷新</button><button class="btn" onclick="window.open('/api/dashboard?range=' + encodeURIComponent(currentRange))">查看数据</button></div>
    </div>
    <nav class="range-tabs" aria-label="时间维度">
      <button class="range-tab active" data-range="today" onclick="setRange('today')">当日</button>
      <button class="range-tab" data-range="yesterday" onclick="setRange('yesterday')">昨日</button>
      <button class="range-tab" data-range="week" onclick="setRange('week')">本周</button>
      <button class="range-tab" data-range="month" onclick="setRange('month')">本月</button>
    </nav>
    <div id="notice" class="notice"></div>
    <section class="hero">
      <div class="hero-copy">
        <div class="eyebrow">AI赋能 · 实时守护 · 本地驾驶舱</div>
        <h2>BBP-智能直播质检系统</h2>
        <p>7 × 24 小时自动监听直播排播，持续识别直播风险，沉淀证据片段、质检报告和综合评分，让每一场直播都有据可查。</p>
        <div class="caps">
          <div class="cap"><b>实时监控</b><span>到点自动质检</span></div>
          <div class="cap"><b>AI智能识别</b><span>语音与画面双检</span></div>
          <div class="cap"><b>证据留存</b><span>违规片段归档</span></div>
          <div class="cap"><b>自动回传</b><span>飞书表格同步</span></div>
        </div>
      </div>
      <div class="showcase">
        <div class="video">
          <video id="previewVideo" controls muted preload="metadata"></video>
          <div class="fallback" id="videoFallback">暂无证据视频</div>
          <div class="video-bar"><span><i class="dot"></i>LIVE · 证据预览</span><span id="featuredName">自动质检中</span></div>
        </div>
        <div class="score-panel">
          <label>综合得分</label>
          <div class="big-score"><span id="heroScore">-</span><small>分</small></div>
          <div class="sub" id="heroStatus">状态：读取中</div>
          <div class="score-line"><span>音频评分</span><div class="score-bar"><i id="audioBar" style="width:96%"></i></div><b id="audioScore">96</b></div>
          <div class="score-line"><span>画面评分</span><div class="score-bar"><i id="visualBar" style="width:96%"></i></div><b id="visualScore">96</b></div>
          <div class="score-line"><span>直播评分</span><div class="score-bar"><i id="liveBar" style="width:100%"></i></div><b id="liveScore">100</b></div>
          <div class="score-line"><span>证据片段</span><div class="score-bar"><i id="evidenceBar" style="width:40%"></i></div><b id="heroEvidence">0</b></div>
        </div>
      </div>
    </section>
    <section class="stats">
      <div class="stat"><label id="roomsLabel">当日直播场次</label><strong id="rooms">0</strong><span>飞书+本地报告</span></div>
      <div class="stat"><label>当前平均得分</label><strong id="avg">-</strong><span>已产出报告</span></div>
      <div class="stat"><label>证据片段</label><strong id="evidence">0</strong><span>本地留存</span></div>
      <div class="stat"><label>断流恢复</label><strong id="reconnect">0</strong><span>累计重连</span></div>
      <div class="stat"><label>实时预警</label><strong id="warning">0</strong><span>需关注</span></div>
    </section>
    <section class="grid">
      <div class="panel"><h3><span id="listTitle">当日直播质检列表</span><small id="runningText"></small></h3><div id="roomBox"></div></div>
      <div>
        <div class="panel"><h3><span>风险预警分布</span><small>本场质检</small></h3><div class="risk-layout"><div><div class="donut" id="donut"><div class="donut-center"><b id="riskTotal">0</b><span>风险点</span></div></div></div><div class="bars" id="bars"></div></div></div>
      </div>
    </section>
  </main>
  <script>
    let currentRange = 'today';
    function statusClass(s){ if(s==='已完成')return 's-done'; if(s==='质检中')return 's-run'; if(s==='异常')return 's-error'; if(s==='未质检'||s==='待质检')return 's-pending'; return 's-pending'; }
    function esc(v){ return String(v ?? '').replace(/[&<>"']/g, m => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[m])); }
    function shortText(v){ v=String(v||''); return v.length>130 ? v.slice(0,130)+'...' : v; }
    function mediaUrl(path){ return path ? '/media?path=' + encodeURIComponent(path) : ''; }
    function scoreVal(v){ const n=parseInt(v,10); return Number.isFinite(n)?n:null; }
    function scoreFromPenalty(base, penalty){ return Math.max(0, Math.min(100, base - penalty)); }
    function setRange(range){
      currentRange = range;
      document.querySelectorAll('.range-tab').forEach(btn => btn.classList.toggle('active', btn.dataset.range === range));
      loadData();
    }
    async function loadData(){
      const res = await fetch('/api/dashboard?range=' + encodeURIComponent(currentRange) + '&ts=' + Date.now());
      const data = await res.json();
      const rangeText = data.range_start === data.range_end ? data.range_start : `${data.range_start} 至 ${data.range_end}`;
      document.getElementById('meta').textContent = `${data.range_label} ${rangeText} | 更新时间 ${data.updated_at} | 每 5 秒自动刷新`;
      document.getElementById('roomsLabel').textContent = data.range_label + '直播场次';
      document.getElementById('listTitle').textContent = data.range_label + '直播质检列表';
      const n = document.getElementById('notice');
      if(data.feishu_error){ n.style.display='block'; n.textContent=data.feishu_error + '，当前页面已回退到本地报告/日志数据。'; } else { n.style.display='none'; }
      document.getElementById('rooms').textContent = data.summary.rooms;
      document.getElementById('avg').textContent = data.summary.avg_score ?? '-';
      document.getElementById('evidence').textContent = data.summary.evidence;
      document.getElementById('reconnect').textContent = data.summary.reconnect;
      document.getElementById('warning').textContent = data.summary.warning;
      document.getElementById('runningText').textContent = `质检中 ${data.summary.running} 个`;

      const featured = data.featured_room || {};
      const heroScore = scoreVal(featured.score) ?? data.summary.avg_score ?? '-';
      document.getElementById('heroScore').textContent = heroScore;
      document.getElementById('heroStatus').textContent = `状态：${featured.status || '暂无任务'} · ${featured.room || data.range_label + '质检'}`;
      document.getElementById('featuredName').textContent = featured.room || '自动质检中';
      document.getElementById('heroEvidence').textContent = featured.evidence_count ?? 0;
      const audioPenalty =
        (data.issue_buckets['语速过慢'] || 0) * 10 +
        (data.issue_buckets['无讲解/静音'] || 0) * 20 +
        (data.issue_buckets['无效重复讲解'] || 0) * 20 +
        (data.issue_buckets['营销引导缺失'] || 0) * 10;
      const visualPenalty =
        (data.issue_buckets['主播离场/无人'] || 0) * 10 +
        (data.issue_buckets['未正面面对镜头'] || 0) * 10 +
        (data.issue_buckets['镜头模糊'] || 0) * 20;
      const audioScore = scoreVal(featured.audio_score) ?? Math.max(0, 100 - audioPenalty);
      const visualScore = scoreVal(featured.visual_score) ?? Math.max(0, 100 - visualPenalty);
      const liveScore = scoreVal(featured.live_score) ?? 100;
      document.getElementById('audioScore').textContent = audioScore; document.getElementById('audioBar').style.width = audioScore + '%';
      document.getElementById('visualScore').textContent = visualScore; document.getElementById('visualBar').style.width = visualScore + '%';
      document.getElementById('liveScore').textContent = liveScore; document.getElementById('liveBar').style.width = liveScore + '%';
      document.getElementById('evidenceBar').style.width = Math.min(100, (featured.evidence_count || 0) * 8) + '%';
      const video = document.getElementById('previewVideo');
      const fallback = document.getElementById('videoFallback');
      const src = mediaUrl(featured.preview_video);
      if(src && video.getAttribute('src') !== src){ video.setAttribute('src', src); video.load(); }
      video.style.display = src ? 'block' : 'none';
      fallback.style.display = src ? 'none' : 'grid';

      const roomBox = document.getElementById('roomBox');
      if(!data.rooms.length){ roomBox.innerHTML=`<div class="empty">${data.range_label}还没有质检任务或本地报告</div>`; } else {
        roomBox.innerHTML = '<div class="room-scroll"><table class="rooms"><thead><tr><th>直播间</th><th>状态</th><th>得分</th><th>证据/重连</th><th>扣分摘要</th></tr></thead><tbody>' +
          data.rooms.map(r => `<tr>
            <td><div class="room-name">${esc(r.room)}</div><div class="sub">${esc(r.date||'')} · ID ${esc(r.live_id||'-')} · ${esc(r.start||'-')}</div></td>
            <td><span class="status ${statusClass(r.status)}">${esc(r.status)}</span><div class="sub">${esc(r.end_reason||'')}</div></td>
            <td><span class="score">${esc(r.score ?? '-')}</span><div class="sub">扣分 ${esc(r.deduction ?? 0)}</div></td>
            <td>${esc(r.evidence_count ?? 0)} 段<div class="sub">重连 ${esc(r.reconnect ?? 0)} 次</div></td>
            <td><div class="summary">${esc(shortText(r.summary || r.error || '暂无异常'))}</div></td>
          </tr>`).join('') + '</tbody></table></div>';
      }

      const bars = document.getElementById('bars');
      const entries = Object.entries(data.issue_buckets);
      const total = entries.reduce((s, [,v]) => s + Number(v || 0), 0);
      const max = Math.max(1, ...entries.map(([,v]) => v));
      document.getElementById('riskTotal').textContent = total;
      bars.innerHTML = entries.map(([k,v]) => `<div class="bar-row"><span>${esc(k)}</span><div class="bar"><i style="width:${Math.round(v/max*100)}%"></i></div><b>${v}</b></div>`).join('');
      const colors = ['#ffb32c','#ff5b62','#2c76ff','#8f6bff','#5bdcff'];
      let deg = 0; const parts = [];
      entries.forEach(([k,v],i)=>{ const next = total ? deg + (v/total)*360 : deg; parts.push(`${colors[i]} ${deg}deg ${next}deg`); deg = next; });
      parts.push('#153050 ' + deg + 'deg 360deg');
      document.getElementById('donut').style.background = `conic-gradient(${parts.join(',')})`;
    }
    loadData();
    setInterval(loadData, 5000);
  </script>
</body>
</html>"""


class Handler(BaseHTTPRequestHandler):
    def log_message(self, _format, *args):
        return

    def _send(self, status, content, content_type):
        if isinstance(content, str):
            content = content.encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", content_type)
        self.send_header("Content-Length", str(len(content)))
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        self.wfile.write(content)

    def _send_file(self, path):
        requested = unquote(path or "")
        abs_path = os.path.abspath(os.path.join(BASE_DIR, requested))
        base = os.path.abspath(BASE_DIR)
        if not abs_path.startswith(base + os.sep) or not os.path.isfile(abs_path):
            self._send(404, "Not found", "text/plain; charset=utf-8")
            return
        content_type = mimetypes.guess_type(abs_path)[0] or "application/octet-stream"
        with open(abs_path, "rb") as f:
            data = f.read()
        self.send_response(200)
        self.send_header("Content-Type", content_type)
        self.send_header("Content-Length", str(len(data)))
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        self.wfile.write(data)

    def do_GET(self):
        parsed = urlparse(self.path)
        path = parsed.path
        try:
            if path == "/":
                self._send(200, HTML, "text/html; charset=utf-8")
            elif path == "/api/dashboard":
                range_key = parse_qs(parsed.query).get("range", ["today"])[0]
                self._send(200, json.dumps(build_dashboard_data(range_key), ensure_ascii=False), "application/json; charset=utf-8")
            elif path == "/media":
                media_path = parse_qs(parsed.query).get("path", [""])[0]
                self._send_file(media_path)
            else:
                self._send(404, "Not found", "text/plain; charset=utf-8")
        except (BrokenPipeError, ConnectionAbortedError, ConnectionResetError):
            return
        except Exception:
            traceback.print_exc()
            try:
                self._send(500, traceback.format_exc(), "text/plain; charset=utf-8")
            except (BrokenPipeError, ConnectionAbortedError, ConnectionResetError):
                return


def main():
    existing_pid = read_pid(PID_FILE)
    if existing_pid and existing_pid != os.getpid() and is_pid_running(existing_pid):
        print(f"CCD dashboard already running: pid={existing_pid}", flush=True)
        return
    if is_dashboard_port_open():
        print(f"CCD dashboard already running: http://127.0.0.1:{PORT}", flush=True)
        return
    write_pid(PID_FILE)
    atexit.register(clear_pid, PID_FILE)
    server = ThreadingHTTPServer((HOST, PORT), Handler)
    display_host = "127.0.0.1" if HOST in ("0.0.0.0", "::") else HOST
    print(f"CCD dashboard running: http://{display_host}:{PORT} (bind {HOST})", flush=True)
    server.serve_forever()


if __name__ == "__main__":
    main()
