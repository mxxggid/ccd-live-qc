import datetime
import difflib
import argparse
import asyncio
import base64
import contextlib
import hashlib
import hmac
import html
import io
import json
import math
import os
import re
import shutil
import ssl
import subprocess
import sys
import tempfile
import threading
import time
import traceback
import urllib.parse
import urllib.request
import warnings
import tkinter as tk
from tkinter import messagebox, scrolledtext, ttk

os.environ["GLOG_minloglevel"] = "2"
if os.name == "nt" and hasattr(asyncio, "WindowsSelectorEventLoopPolicy"):
    asyncio.set_event_loop_policy(asyncio.WindowsSelectorEventLoopPolicy())

import cv2
import mediapipe as mp
import mediapipe.python.solution_base as mp_solution_base
import numpy as np
import openpyxl
import whisper
from openpyxl.styles import Alignment, Font, PatternFill


# ================= 配置区域 =================
QC_CONFIG = {
    "chunk_duration": 10,
    "asr_mode": "hybrid",
    "aliyun_asr_model": "paraformer-realtime-v2",
    "sensevoice_model": "iic/SenseVoiceSmall",
    "text_window_seconds": 60,
    "stream_refresh_seconds": 240,
    "record_retry_count": 2,
    "record_timeout_extra": 10,
    "reconnect_sleep_seconds": 5,
    "reconnect_notice_seconds": 30,
    "warn_reconnect_seconds": 300,
    "max_reconnect_seconds": 600,
    "dead_stream_notice_seconds": 60,
    "dead_stream_end_seconds": 180,
    "dead_stream_min_frames": 50,
    "dead_stream_min_duration_seconds": 2,
    "face_absent_limit_seconds": 60,
    "not_front_limit_seconds": 60,
    "no_sales_limit_seconds": 300,
    "no_speech_limit_seconds": 30,
    "min_speed_per_minute": 180,
    "blur_threshold": 60,
    "max_head_pitch": 25,
    "max_head_yaw": 35,
    "max_head_roll": 20,
    "enable_not_front_check": True,
    "enable_screen_tilt_check": False,
    "near_face_height_ratio": 0.16,
    "near_face_area_ratio": 0.018,
    "presenter_roi_top_ratio": 0.18,
    "presenter_roi_bottom_ratio": 0.16,
    "presenter_roi_side_ratio": 0.04,
    "presenter_face_height_ratio": 0.028,
    "presenter_face_area_ratio": 0.0008,
    "presenter_body_area_ratio": 0.016,
    "presenter_pose_visibility": 0.40,
    "presenter_min_pose_points": 5,
    "presenter_absent_frame_ratio": 0.6,
    "presenter_detection_scale": 1.7,
    "tilt_angle_threshold": 7,
    "tilt_required_frames": 2,
    "expected_orientation": "portrait",
}

SCORE_RULES = {
    "face_absent": 10,
    "not_front": 10,
    "no_sales": 10,
    "no_speech": 20,
    "repetitive": 20,
    "low_speed": 10,
    "blur": 20,
}

SALES_KEYWORDS = [
    "下单", "加赠", "力度", "直降", "优惠", "优惠券", "赠品", "活动", "规则", "价保",
    "拍下", "链接", "库存", "限时", "秒杀", "到手", "买一送", "立减", "满减", "福利",
]

REPEAT_IGNORE_TEXTS = [
    "欢迎来到我的直播间",
    "喜欢可以点一下关注",
    "有问题打在公屏上",
]

TRADITIONAL_TO_SIMPLIFIED = str.maketrans({
    "這": "这", "個": "个", "為": "为", "來": "来", "會": "会", "後": "后", "還": "还",
    "們": "们", "說": "说", "話": "话", "聽": "听", "讓": "让", "對": "对", "開": "开",
    "關": "关", "買": "买", "賣": "卖", "價": "价", "優": "优", "惠": "惠", "贈": "赠",
    "單": "单", "裏": "里", "裡": "里", "點": "点", "時": "时", "間": "间", "過": "过",
    "麼": "么", "嗎": "吗", "沒": "没", "樣": "样", "種": "种", "應": "应", "該": "该",
    "親": "亲", "寶": "宝", "產": "产", "品": "品", "現": "现", "場": "场", "機": "机",
    "質": "质", "檢": "检", "異": "异", "常": "常", "師": "师", "護": "护", "頂": "顶",
    "飛": "飞", "鶴": "鹤", "奶": "奶", "粉": "粉", "輕": "轻", "鬆": "松", "與": "与",
    "歡": "欢", "迎": "迎", "國": "国", "廣": "广", "電": "电", "腦": "脑", "視": "视",
    "頻": "频", "號": "号", "圖": "图", "書": "书", "錄": "录", "實": "实", "驗": "验",
    "證": "证", "據": "据", "語": "语", "聲": "声", "無": "无", "長": "长", "短": "短",
    "斷": "断", "線": "线", "網": "网", "鏡": "镜", "頭": "头", "臉": "脸", "離": "离",
    "鐘": "钟", "內": "内", "數": "数", "報": "报", "告": "告",
})

warnings.filterwarnings("ignore")
IS_RUNNING = True
STOP_FILE = None
AI_LOCK = threading.Lock()
REPORT_LOCK = threading.Lock()
STATUS_LOCK = threading.Lock()
ALERT_LOCK = threading.Lock()
GLOBAL_REPORT_DATA = []
ROOM_STATUS = {}
ALERT_SENT_AT = {}
ENABLE_MESSAGEBOX = True


def get_base_path():
    if getattr(sys, "frozen", False):
        return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.abspath(__file__))


BASE_PATH = get_base_path()
FFMPEG_PATH = os.path.join(BASE_PATH, "ffmpeg.exe")
OUTPUT_ROOT = os.path.join(BASE_PATH, "质检输出留存")
FEISHU_CONFIG_PATH = os.path.join(BASE_PATH, "feishu_config.json")


def log(message):
    print(message, flush=True)


def str_to_bool(value, default=False):
    if value is None:
        return default
    if isinstance(value, bool):
        return value
    return str(value).strip().lower() in {"1", "true", "yes", "y", "on", "启用", "是"}


def load_json_file(path):
    try:
        if not os.path.exists(path):
            return {}
        with open(path, "r", encoding="utf-8-sig") as f:
            return json.load(f)
    except Exception as exc:
        log(f"[预警] 配置读取失败: {exc}")
        return {}


def load_alert_config():
    cfg = load_json_file(FEISHU_CONFIG_PATH)
    alert_cfg = cfg.get("alert") or cfg.get("feishu_alert") or {}
    webhook = (
        os.environ.get("FEISHU_ALERT_WEBHOOK")
        or alert_cfg.get("webhook")
        or alert_cfg.get("webhook_url")
        or cfg.get("feishu_alert_webhook")
        or ""
    )
    secret = os.environ.get("FEISHU_ALERT_SECRET") or alert_cfg.get("secret") or ""
    cooldown = (
        os.environ.get("FEISHU_ALERT_COOLDOWN_SECONDS")
        or alert_cfg.get("cooldown_seconds")
        or 300
    )
    try:
        cooldown = max(0, int(float(cooldown)))
    except (TypeError, ValueError):
        cooldown = 300
    return {
        "enabled": bool(webhook) and str_to_bool(alert_cfg.get("enabled"), True),
        "webhook": webhook,
        "secret": secret,
        "cooldown_seconds": cooldown,
        "default_owner": alert_cfg.get("default_owner") or cfg.get("default_owner") or "",
        "default_recipients": alert_cfg.get("default_recipients") or [],
        "at_all": str_to_bool(alert_cfg.get("at_all"), False),
    }


def feishu_bot_signature(secret, timestamp):
    string_to_sign = f"{timestamp}\n{secret}".encode("utf-8")
    digest = hmac.new(string_to_sign, b"", digestmod=hashlib.sha256).digest()
    return base64.b64encode(digest).decode("utf-8")


def normalize_alert_people(value):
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
            or ""
        ).strip()
        name = str(item.get("name") or item.get("text") or "").strip()
        dedup_key = user_id or name
        if not dedup_key or dedup_key in seen:
            continue
        seen.add(dedup_key)
        people.append({"open_id": user_id, "name": name or "负责人"})
    return people


def format_alert_owner(source, alert_cfg):
    people = normalize_alert_people(source.get("alert_people"))
    if not people:
        people = normalize_alert_people(alert_cfg.get("default_recipients"))
    if people:
        labels = []
        for person in people:
            user_id = person.get("open_id") or ""
            name = person.get("name") or "负责人"
            if user_id:
                labels.append(
                    f'<at user_id="{html.escape(user_id, quote=True)}">'
                    f"{html.escape(name)}</at>"
                )
            else:
                labels.append(name)
        return "、".join(labels)
    return (
        source.get("owner")
        or source.get("responsible")
        or alert_cfg.get("default_owner")
        or "未配置"
    )


def build_feishu_alert_text(room_name, source, issues, text="-", evidence="-"):
    alert_cfg = load_alert_config()
    owner = format_alert_owner(source, alert_cfg)
    live_id = source.get("live_id") or "-"
    room_link = f"https://zhibo.jd.com/liveroom?liveId={live_id}" if live_id != "-" else source_label(source)
    issue_text = "\n".join(f"- {issue}" for issue in issues)
    sample = str(text or "-").replace("\n", " | ")[:180]
    evidence_text = evidence if evidence and evidence != "-" else "证据片段保存失败或暂未生成"
    return (
        "【直播质检实时预警】\n"
        f"直播间：{room_name}\n"
        f"负责人：{owner}\n"
        f"时间：{datetime.datetime.now():%Y-%m-%d %H:%M:%S}\n"
        f"直播链接：{room_link}\n"
        f"违规项：\n{issue_text}\n"
        f"识别摘要：{sample}\n"
        f"证据片段：{evidence_text}\n"
        "请及时进入直播间核查并整改。"
    )


def send_feishu_bot_text(webhook, text, secret="", at_all=False):
    payload = {
        "msg_type": "text",
        "content": {"text": text + ("\n<at user_id=\"all\">所有人</at>" if at_all else "")},
    }
    if secret:
        timestamp = str(int(time.time()))
        payload["timestamp"] = timestamp
        payload["sign"] = feishu_bot_signature(secret, timestamp)
    data = json.dumps(payload, ensure_ascii=False).encode("utf-8")
    req = urllib.request.Request(
        webhook,
        data=data,
        headers={"Content-Type": "application/json"},
        method="POST",
    )
    with urllib.request.urlopen(req, timeout=8) as resp:
        return resp.read().decode("utf-8", errors="replace")


def alert_issue_bucket(issue):
    text = str(issue or "")
    if "语速" in text or "璇€" in text:
        return "语速过慢"
    if "无讲解" in text or "静音" in text or "闈欓煶" in text:
        return "无讲解/静音"
    if "营销" in text or "钀ラ攢" in text:
        return "营销引导缺失"
    if "重复" in text or "无效" in text or "閲嶅" in text:
        return "无效重复讲解"
    if "离开" in text or "无人" in text or "绂诲紑" in text or "鏃犱汉" in text:
        return "主播离场/无人"
    if "正面" in text or "姝ｉ潰" in text:
        return "未正面面对镜头"
    if "模糊" in text or "妯＄硦" in text:
        return "镜头模糊"
    return re.sub(r"\d+(\.\d+)?", "#", text)[:40] or "未知问题"


def maybe_send_realtime_alert(room_name, source, issues, text="-", evidence="-"):
    alert_cfg = load_alert_config()
    if not alert_cfg["enabled"]:
        return
    issue_key_text = "|".join(sorted(alert_issue_bucket(issue) for issue in issues))
    room_key = source.get("live_id") or room_name or source_label(source)
    dedup_key = f"{room_key}|{issue_key_text}"
    room_dedup_key = f"{room_key}|__any__"
    now_ts = time.time()
    with ALERT_LOCK:
        min_room_interval = max(600, int(alert_cfg.get("cooldown_seconds") or 0))
        last_room_ts = ALERT_SENT_AT.get(room_dedup_key, 0)
        if now_ts - last_room_ts < min_room_interval:
            return
        last_ts = ALERT_SENT_AT.get(dedup_key, 0)
        if now_ts - last_ts < alert_cfg["cooldown_seconds"]:
            return
        ALERT_SENT_AT[dedup_key] = now_ts
        ALERT_SENT_AT[room_dedup_key] = now_ts
    try:
        alert_text = build_feishu_alert_text(room_name, source, issues, text=text, evidence=evidence)
        send_feishu_bot_text(
            alert_cfg["webhook"],
            alert_text,
            secret=alert_cfg.get("secret") or "",
            at_all=alert_cfg.get("at_all", False),
        )
        log(f"[预警] 已发送飞书实时预警: {room_name} | {', '.join(issues)}")
    except Exception as exc:
        log(f"[预警] 飞书实时预警发送失败: {exc}")


def stop_requested_by_file():
    return bool(STOP_FILE and os.path.exists(STOP_FILE))


def now_time():
    return datetime.datetime.now().strftime("%H:%M:%S")


def safe_filename(text, max_len=60):
    cleaned = re.sub(r'[\\/:*?"<>|\s\(\)（）]', "", text)
    return cleaned[:max_len] or "异常"


def parse_report_datetime(value):
    if isinstance(value, datetime.datetime):
        return value
    for fmt in ("%Y-%m-%d %H:%M:%S", "%Y-%m-%d %H:%M"):
        try:
            return datetime.datetime.strptime(str(value), fmt)
        except ValueError:
            pass
    return datetime.datetime.now()


def day_output_dir(dt=None):
    dt = dt or datetime.datetime.now()
    folder = f"{dt:%Y-%m-%d}_直播质检记录输出留存"
    path = os.path.join(OUTPUT_ROOT, folder)
    os.makedirs(path, exist_ok=True)
    return path


def room_output_name(room_name, source):
    live_id = source.get("live_id") or ""
    base = safe_filename(room_name, 36)
    if live_id and live_id not in base:
        return safe_filename(f"{base}_{live_id}", 60)
    return base


def ensure_room_output_dirs(room_name, source, dt=None):
    root = day_output_dir(dt)
    room_dir = os.path.join(root, room_output_name(room_name, source))
    evidence_dir = os.path.join(room_dir, "evidence")
    os.makedirs(evidence_dir, exist_ok=True)
    return room_dir, evidence_dir


def prepare_mediapipe_resources():
    """Make MediaPipe resource loading work from non-ASCII project paths."""
    mp_root = os.path.dirname(mp.__file__)
    source_modules = os.path.join(mp_root, "modules")
    required_file = os.path.join(source_modules, "face_landmark", "face_landmark_front_cpu.binarypb")
    if not os.path.exists(required_file):
        return

    ascii_root = os.path.join(tempfile.gettempdir(), "live_qc_mediapipe_ascii")
    target_modules = os.path.join(ascii_root, "mediapipe", "modules")
    target_required = os.path.join(target_modules, "face_landmark", "face_landmark_front_cpu.binarypb")
    if not os.path.exists(target_required):
        shutil.copytree(source_modules, target_modules, dirs_exist_ok=True)

    # solution_base builds graph paths from its own __file__. Point it at the
    # ASCII resource mirror so MediaPipe's native loader can open binary graphs.
    mp_solution_base.__file__ = os.path.join(ascii_root, "mediapipe", "python", "solution_base.py")


def prepare_haar_cascade_path():
    source = os.path.join(cv2.data.haarcascades, "haarcascade_frontalface_default.xml")
    if not os.path.exists(source):
        return source
    ascii_dir = os.path.join(tempfile.gettempdir(), "bbp_live_qc_cv2_data")
    target = os.path.join(ascii_dir, "haarcascade_frontalface_default.xml")
    try:
        os.makedirs(ascii_dir, exist_ok=True)
        if not os.path.exists(target) or os.path.getsize(target) != os.path.getsize(source):
            shutil.copy2(source, target)
        return target
    except OSError as exc:
        log(f"[视觉] Haar模型复制到英文临时路径失败，将使用原路径: {exc}")
        return source


def update_room_status(room_name, **kwargs):
    with STATUS_LOCK:
        status = ROOM_STATUS.setdefault(
            room_name,
            {"状态": "准备中", "切片": 0, "重连": 0, "最近问题": "-", "当前流": "-"},
        )
        status.update(kwargs)


def normalize_text(text):
    simplified = (text or "").translate(TRADITIONAL_TO_SIMPLIFIED)
    return re.sub(r"\s+", "", simplified)


def normalize_asr_mode(value):
    aliases = {
        "local": "local",
        "whisper": "local",
        "sensevoice": "sensevoice",
        "sensevoicesmall": "sensevoice",
        "sensevoice-small": "sensevoice",
        "sv": "sensevoice",
        "aliyun": "aliyun",
        "cloud": "aliyun",
        "hybrid": "hybrid",
        "auto": "hybrid",
        "fallback": "hybrid",
    }
    return aliases.get(str(value or "").strip().lower(), "local")


def get_secret_env(name):
    value = os.getenv(name)
    if value:
        return value
    if os.name != "nt":
        return ""
    try:
        import winreg

        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, "Environment") as key:
            value, _ = winreg.QueryValueEx(key, name)
            return value or ""
    except Exception:
        return ""


def asr_mode_label(mode):
    return {
        "local": "本地Whisper",
        "sensevoice": "SenseVoiceSmall",
        "aliyun": "阿里云百炼",
        "hybrid": "智能兜底",
    }.get(mode, mode)


def split_user_inputs(raw_text):
    text = raw_text.replace("，", ",").replace("\n", ",").replace("\t", ",").replace(" ", ",")
    items = []
    seen = set()
    for item in text.split(","):
        value = "".join(ch for ch in item.strip() if ch.isprintable())
        if not value or value in seen:
            continue
        seen.add(value)
        items.append(value)
    return items


def parse_stream_source(value):
    value = value.strip()
    if re.fullmatch(r"\d{5,}", value):
        return {"type": "jd", "live_id": value, "original": value, "current_url": None, "last_refresh": 0, "screen": None}

    live_id_match = re.search(r"[?&]liveId=(\d+)", value)
    if "zhibo.jd.com" in value and live_id_match:
        live_id = live_id_match.group(1)
        return {"type": "jd", "live_id": live_id, "original": value, "current_url": None, "last_refresh": 0, "screen": None}

    if value.startswith(("http://", "https://", "rtmp://", "ws://", "wss://")):
        return {"type": "direct", "original": value, "current_url": value, "last_refresh": time.time(), "screen": None}

    return None


def source_label(source):
    if source["type"] == "jd":
        return f"京东直播ID {source['live_id']}"
    return source["original"]


def http_get_json(url, referer=None, timeout=15):
    headers = {
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36",
        "Accept": "application/json,text/plain,*/*",
    }
    if referer:
        headers["Referer"] = referer
        headers["Origin"] = "https://zhibo.jd.com"
    context = ssl._create_unverified_context()
    req = urllib.request.Request(url, headers=headers)
    opener = urllib.request.build_opener(
        urllib.request.ProxyHandler({}),
        urllib.request.HTTPSHandler(context=context),
    )
    with opener.open(req, timeout=timeout) as resp:
        data = resp.read().decode("utf-8", errors="replace")
    return json.loads(data)


def resolve_jd_stream(source, force=False):
    if source["type"] != "jd":
        return source["current_url"], None

    current_time = time.time()
    refresh_due = current_time - source.get("last_refresh", 0) >= QC_CONFIG["stream_refresh_seconds"]
    if source.get("current_url") and not force and not refresh_due:
        return source["current_url"], None

    live_id = source["live_id"]
    body = urllib.parse.quote(json.dumps({"liveId": live_id}, separators=(",", ":")))
    api_url = (
        "https://api.m.jd.com/api"
        f"?functionId=getImmediatePlayToM&appid=live_pc&body={body}&t={int(current_time * 1000)}"
    )
    referer = f"https://zhibo.jd.com/liveroom?liveId={live_id}"

    try:
        payload = http_get_json(api_url, referer=referer)
        data = payload.get("data") or {}
        stream_url = data.get("pcVideoUrl") or data.get("videoUrl") or data.get("h5VideoUrl")
        source["screen"] = data.get("screen")
        if payload.get("code") == "0" and stream_url:
            old_url = source.get("current_url")
            source["current_url"] = stream_url
            source["last_refresh"] = current_time
            if old_url and old_url != stream_url:
                return stream_url, "直播流地址已刷新"
            return stream_url, None
        status = data.get("status")
        return None, f"未获取到直播流(status={status})"
    except Exception as exc:
        return None, f"获取直播流失败: {exc}"


def build_ffmpeg_env():
    env = os.environ.copy()
    for key in list(env.keys()):
        if key.lower().endswith("proxy"):
            env.pop(key, None)
    return env


def record_stream(stream_url, filename, source):
    headers = []
    if source.get("type") == "jd":
        headers.extend([
            f"Referer: https://zhibo.jd.com/liveroom?liveId={source['live_id']}",
            "Origin: https://zhibo.jd.com",
        ])

    cmd = [
        FFMPEG_PATH,
        "-y",
        "-user_agent",
        "Mozilla/5.0",
    ]
    if headers:
        cmd.extend(["-headers", "\r\n".join(headers) + "\r\n"])
    cmd.extend([
        "-i",
        stream_url,
        "-t",
        str(QC_CONFIG["chunk_duration"]),
        "-c",
        "copy",
        filename,
        "-loglevel",
        "error",
    ])

    startupinfo = None
    if os.name == "nt":
        startupinfo = subprocess.STARTUPINFO()
        startupinfo.dwFlags |= subprocess.STARTF_USESHOWWINDOW

    try:
        subprocess.run(
            cmd,
            check=False,
            startupinfo=startupinfo,
            timeout=QC_CONFIG["chunk_duration"] + QC_CONFIG["record_timeout_extra"],
            env=build_ffmpeg_env(),
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
        )
        return os.path.exists(filename) and os.path.getsize(filename) > 1024
    except Exception:
        return False


def media_health(video_path):
    cap = cv2.VideoCapture(video_path)
    if not cap.isOpened():
        return [], {"width": 0, "height": 0, "fps": 0, "frames": 0, "duration": 0}

    width = int(cap.get(cv2.CAP_PROP_FRAME_WIDTH) or 0)
    height = int(cap.get(cv2.CAP_PROP_FRAME_HEIGHT) or 0)
    fps = cap.get(cv2.CAP_PROP_FPS) or 0
    frames = cap.get(cv2.CAP_PROP_FRAME_COUNT) or 0
    duration = (frames / fps) if fps else 0
    cap.release()

    return [], {"width": width, "height": height, "fps": fps, "frames": frames, "duration": duration}


def is_dead_stream_chunk(media_info):
    frames = float(media_info.get("frames") or 0)
    duration = float(media_info.get("duration") or 0)
    return (
        frames < QC_CONFIG["dead_stream_min_frames"]
        or duration < QC_CONFIG["dead_stream_min_duration_seconds"]
    )


class LiveQCSystem:
    def __init__(self, asr_mode=None):
        self.asr_mode = normalize_asr_mode(asr_mode or QC_CONFIG.get("asr_mode"))
        QC_CONFIG["asr_mode"] = self.asr_mode
        self.asr_model = None
        self.sensevoice_model = None
        self.aliyun_api_key = get_secret_env("DASHSCOPE_API_KEY")
        log(f"[系统] ASR模式: {asr_mode_label(self.asr_mode)}")
        log("[系统] 初始化智能直播质检引擎...")
        prepare_mediapipe_resources()
        if self.asr_mode in {"local", "hybrid"} or (self.asr_mode == "aliyun" and not self.aliyun_api_key):
            local_model_path = os.path.join(BASE_PATH, "base.pt")
            if os.path.exists(local_model_path):
                log(f"[系统] 发现本地 Whisper 模型: {local_model_path}")
                try:
                    self.asr_model = whisper.load_model(local_model_path)
                except Exception:
                    self.asr_model = whisper.load_model("base")
            else:
                log("[系统] 未找到 base.pt，将尝试在线加载 base 模型。")
                self.asr_model = whisper.load_model("base")

        if self.asr_mode in {"aliyun", "hybrid"} and not self.aliyun_api_key:
            log("[系统] 未读取到 DASHSCOPE_API_KEY，阿里云 ASR 不可用。")
            if self.asr_mode == "aliyun":
                log("[系统] 已自动切换为本地 Whisper，避免质检中断。")
                self.asr_mode = "local"
                QC_CONFIG["asr_mode"] = "local"

        self.mp_face_mesh = mp.solutions.face_mesh
        self.face_mesh = self.mp_face_mesh.FaceMesh(
            static_image_mode=True,
            max_num_faces=1,
            refine_landmarks=False,
            min_detection_confidence=0.1,
        )
        self.mp_face_detection = mp.solutions.face_detection
        self.face_detection = self.mp_face_detection.FaceDetection(
            model_selection=1,
            min_detection_confidence=0.3,
        )
        self.mp_pose = mp.solutions.pose
        self.pose = self.mp_pose.Pose(
            static_image_mode=True,
            model_complexity=1,
            enable_segmentation=False,
            min_detection_confidence=0.4,
        )
        log("[系统] AI 引擎就绪。")

    def get_head_pose(self, shape, landmarks):
        image_h, image_w, _ = shape
        face_3d = []
        face_2d = []
        key_indices = [1, 152, 33, 263, 61, 291]
        for idx, lm in enumerate(landmarks):
            if idx in key_indices:
                x, y = int(lm.x * image_w), int(lm.y * image_h)
                face_2d.append([x, y])
                face_3d.append([x, y, lm.z])
        face_2d = np.array(face_2d, dtype=np.float64)
        face_3d = np.array(face_3d, dtype=np.float64)
        focal_length = image_w
        cam_matrix = np.array([[focal_length, 0, image_w / 2], [0, focal_length, image_h / 2], [0, 0, 1]])
        dist_matrix = np.zeros((4, 1), dtype=np.float64)
        success, rot_vec, _ = cv2.solvePnP(face_3d, face_2d, cam_matrix, dist_matrix)
        if not success:
            return 0, 0, 0
        rmat, _ = cv2.Rodrigues(rot_vec)
        result = cv2.RQDecomp3x3(rmat)
        return result[0][0] * 360, result[0][1] * 360, result[0][2] * 360

    def check_visual_advanced(self, video_path):
        with AI_LOCK:
            cap = cv2.VideoCapture(video_path)
            if not cap.isOpened():
                return [], {"face_absent": False, "not_front": False}

            fps = cap.get(cv2.CAP_PROP_FPS) or 25
            check_points = [2, 5, 8]
            issues = set()
            total_blur_score = 0
            frames_checked = 0
            not_front_count = 0
            near_face_count = 0
            presenter_absent_count = 0
            presenter_face_count = 0
            presenter_body_count = 0
            tilt_angles = []

            for sec in check_points:
                cap.set(cv2.CAP_PROP_POS_FRAMES, int(fps * sec))
                ret, frame = cap.read()
                if not ret:
                    continue

                frames_checked += 1
                gray = cv2.cvtColor(frame, cv2.COLOR_BGR2GRAY)
                total_blur_score += cv2.Laplacian(gray, cv2.CV_64F).var()

                if QC_CONFIG["enable_screen_tilt_check"]:
                    angle = self.estimate_screen_tilt(frame)
                    if angle is not None:
                        tilt_angles.append(angle)

                rgb = cv2.cvtColor(frame, cv2.COLOR_BGR2RGB)
                face_mesh_results = self.face_mesh.process(rgb)
                if face_mesh_results.multi_face_landmarks:
                    lm = face_mesh_results.multi_face_landmarks[0].landmark
                    face_rect = self.face_rect_from_landmarks(lm)
                    is_near_face = self.is_near_face(face_rect)
                    if is_near_face:
                        near_face_count += 1
                    pitch, yaw, roll = self.get_head_pose(frame.shape, lm)
                    if QC_CONFIG["enable_not_front_check"] and is_near_face and (
                        abs(yaw) > QC_CONFIG["max_head_yaw"]
                        or pitch > QC_CONFIG["max_head_pitch"]
                        or abs(roll) > QC_CONFIG["max_head_roll"]
                    ):
                        not_front_count += 1
                else:
                    det_results = self.face_detection.process(rgb)
                    if not det_results.detections:
                        pass
                    else:
                        best_detection = max(
                            det_results.detections,
                            key=lambda d: d.score[0] if d.score else 0,
                        )
                        face_rect = self.face_rect_from_detection(best_detection)
                        if self.is_near_face(face_rect):
                            near_face_count += 1
                            if QC_CONFIG["enable_not_front_check"]:
                                not_front_count += 1

                presenter_present, presenter_type = self.detect_presenter_presence(frame)
                if presenter_present:
                    if presenter_type == "face":
                        presenter_face_count += 1
                    else:
                        presenter_body_count += 1
                else:
                    presenter_absent_count += 1

            cap.release()

            absent_required = max(
                1,
                math.ceil(frames_checked * QC_CONFIG["presenter_absent_frame_ratio"]),
            )
            presenter_present_count = presenter_face_count + presenter_body_count
            metrics = {
                "face_absent": frames_checked > 0 and presenter_absent_count >= absent_required,
                "not_front": near_face_count > 0 and not_front_count >= max(2, math.ceil(near_face_count * 0.67)),
                "presenter_present": presenter_present_count > 0,
                "presenter_type": "face" if presenter_face_count else ("body" if presenter_body_count else "none"),
                "presenter_face_frames": presenter_face_count,
                "presenter_body_frames": presenter_body_count,
                "presenter_absent_frames": presenter_absent_count,
                "frames_checked": frames_checked,
            }
            if frames_checked > 0:
                blur_score = total_blur_score / frames_checked
                if blur_score < QC_CONFIG["blur_threshold"]:
                    issues.add(f"镜头模糊({int(blur_score)})")
            return list(issues), metrics

    def presenter_roi(self, frame):
        height, width = frame.shape[:2]
        top = int(height * QC_CONFIG["presenter_roi_top_ratio"])
        bottom = int(height * (1 - QC_CONFIG["presenter_roi_bottom_ratio"]))
        left = int(width * QC_CONFIG["presenter_roi_side_ratio"])
        right = int(width * (1 - QC_CONFIG["presenter_roi_side_ratio"]))
        if bottom <= top or right <= left:
            return frame
        return frame[top:bottom, left:right]

    def detect_presenter_presence(self, frame):
        roi = self.presenter_roi(frame)
        if roi.size == 0:
            return False, "none"
        scale = float(QC_CONFIG.get("presenter_detection_scale", 1.0) or 1.0)
        detect_roi = roi
        if scale > 1.0:
            detect_roi = cv2.resize(roi, None, fx=scale, fy=scale, interpolation=cv2.INTER_CUBIC)
        rgb = cv2.cvtColor(detect_roi, cv2.COLOR_BGR2RGB)

        det_results = self.face_detection.process(rgb)
        if det_results.detections:
            best_detection = max(
                det_results.detections,
                key=lambda d: d.score[0] if d.score else 0,
            )
            face_rect = self.face_rect_from_detection(best_detection)
            if self.is_presenter_face(face_rect):
                return True, "face"

        face_mesh_results = self.face_mesh.process(rgb)
        if face_mesh_results.multi_face_landmarks:
            face_rect = self.face_rect_from_landmarks(face_mesh_results.multi_face_landmarks[0].landmark)
            if self.is_presenter_face(face_rect):
                return True, "face"

        if self.detect_small_face_by_haar(detect_roi):
            return True, "face"

        pose_results = self.pose.process(rgb)
        if pose_results.pose_landmarks and self.is_presenter_body(pose_results.pose_landmarks.landmark):
            return True, "body"
        return False, "none"

    def detect_small_face_by_haar(self, image):
        if not hasattr(self, "haar_face"):
            haar_path = prepare_haar_cascade_path()
            self.haar_face = cv2.CascadeClassifier(haar_path)
            if getattr(self.haar_face, "empty", lambda: True)():
                log(f"[视觉] Haar备用人脸模型加载失败: {haar_path}")
        if getattr(self.haar_face, "empty", lambda: True)():
            return False
        gray = cv2.cvtColor(image, cv2.COLOR_BGR2GRAY)
        gray = cv2.equalizeHist(gray)
        faces = self.haar_face.detectMultiScale(
            gray,
            scaleFactor=1.08,
            minNeighbors=4,
            minSize=(18, 18),
        )
        if len(faces) == 0:
            return False
        height, width = image.shape[:2]
        for x, y, w, h in faces:
            rect = (x / width, y / height, (x + w) / width, (y + h) / height)
            if self.is_presenter_face(rect):
                return True
        return False

    def is_presenter_face(self, face_rect):
        left, top, right, bottom = face_rect
        width = max(0, right - left)
        height = max(0, bottom - top)
        return (
            height >= QC_CONFIG["presenter_face_height_ratio"]
            or width * height >= QC_CONFIG["presenter_face_area_ratio"]
        )

    def is_presenter_body(self, landmarks):
        visible = [
            lm for lm in landmarks
            if 0 <= lm.x <= 1 and 0 <= lm.y <= 1 and getattr(lm, "visibility", 0) >= QC_CONFIG["presenter_pose_visibility"]
        ]
        if len(visible) < QC_CONFIG["presenter_min_pose_points"]:
            return False

        important_ids = [0, 11, 12, 13, 14, 15, 16, 23, 24, 25, 26]
        important_visible = [
            landmarks[idx] for idx in important_ids
            if getattr(landmarks[idx], "visibility", 0) >= QC_CONFIG["presenter_pose_visibility"]
        ]
        if len(important_visible) < max(5, QC_CONFIG["presenter_min_pose_points"] // 2):
            return False

        xs = [lm.x for lm in important_visible]
        ys = [lm.y for lm in important_visible]
        body_area = max(0, max(xs) - min(xs)) * max(0, max(ys) - min(ys))
        if body_area < QC_CONFIG["presenter_body_area_ratio"]:
            return False

        shoulder_visible = (
            getattr(landmarks[11], "visibility", 0) >= QC_CONFIG["presenter_pose_visibility"]
            or getattr(landmarks[12], "visibility", 0) >= QC_CONFIG["presenter_pose_visibility"]
        )
        upper_body_visible = any(
            getattr(landmarks[idx], "visibility", 0) >= QC_CONFIG["presenter_pose_visibility"]
            for idx in (13, 14, 15, 16)
        )
        hip_visible = (
            getattr(landmarks[23], "visibility", 0) >= QC_CONFIG["presenter_pose_visibility"]
            or getattr(landmarks[24], "visibility", 0) >= QC_CONFIG["presenter_pose_visibility"]
        )
        return shoulder_visible and (upper_body_visible or hip_visible)

    def face_rect_from_landmarks(self, landmarks):
        xs = [lm.x for lm in landmarks]
        ys = [lm.y for lm in landmarks]
        return min(xs), min(ys), max(xs), max(ys)

    def face_rect_from_detection(self, detection):
        box = detection.location_data.relative_bounding_box
        return box.xmin, box.ymin, box.xmin + box.width, box.ymin + box.height

    def is_near_face(self, face_rect):
        left, top, right, bottom = face_rect
        width = max(0, right - left)
        height = max(0, bottom - top)
        return (
            height >= QC_CONFIG["near_face_height_ratio"]
            or width * height >= QC_CONFIG["near_face_area_ratio"]
        )

    def estimate_screen_tilt(self, frame):
        height, width = frame.shape[:2]
        x1, x2 = int(width * 0.08), int(width * 0.92)
        y1, y2 = int(height * 0.22), int(height * 0.72)
        roi = frame[y1:y2, x1:x2]
        if roi.size == 0:
            return None
        gray = cv2.cvtColor(roi, cv2.COLOR_BGR2GRAY)
        gray = cv2.GaussianBlur(gray, (5, 5), 0)
        edges = cv2.Canny(gray, 50, 150, apertureSize=3)
        min_len = max(120, int((x2 - x1) * 0.22))
        lines = cv2.HoughLinesP(edges, 1, np.pi / 180, 90, minLineLength=min_len, maxLineGap=12)
        if lines is None:
            return None
        deviations = []
        total_length = 0
        for line in lines:
            x1, y1, x2, y2 = line[0]
            if x2 == x1:
                angle = 90.0
            else:
                angle = abs(math.degrees(math.atan2(y2 - y1, x2 - x1)))
            length = math.hypot(x2 - x1, y2 - y1)
            if angle <= 18:
                deviations.append(angle)
                total_length += length
            elif angle >= 72:
                deviations.append(abs(90 - angle))
                total_length += length
        if len(deviations) < 4 or total_length < (frame.shape[1] * 0.55):
            return None
        return float(np.median(deviations))

    def transcribe_local(self, video_path):
        if self.asr_model is None:
            local_model_path = os.path.join(BASE_PATH, "base.pt")
            if os.path.exists(local_model_path):
                log(f"[系统] 加载本地 Whisper 模型: {local_model_path}")
                self.asr_model = whisper.load_model(local_model_path)
            else:
                log("[系统] 未找到 base.pt，将加载 Whisper base。")
                self.asr_model = whisper.load_model("base")
        result = self.asr_model.transcribe(video_path, fp16=False, language="zh")
        return normalize_text(result.get("text", ""))

    def ensure_sensevoice_model(self):
        if self.sensevoice_model is not None:
            return self.sensevoice_model
        try:
            from funasr import AutoModel
        except Exception as exc:
            raise RuntimeError(f"SenseVoiceSmall 依赖未安装，请先安装 funasr/modelscope: {exc}")
        log(f"[系统] 正在加载 SenseVoiceSmall 模型: {QC_CONFIG['sensevoice_model']}")
        with contextlib.redirect_stdout(io.StringIO()), contextlib.redirect_stderr(io.StringIO()):
            self.sensevoice_model = AutoModel(
                model=QC_CONFIG["sensevoice_model"],
                trust_remote_code=True,
                disable_update=True,
            )
        return self.sensevoice_model

    def clean_sensevoice_text(self, value):
        if isinstance(value, list):
            parts = []
            for item in value:
                if isinstance(item, dict):
                    parts.append(str(item.get("text", "")))
                else:
                    parts.append(str(item))
            value = "".join(parts)
        elif isinstance(value, dict):
            value = str(value.get("text", ""))
        text = re.sub(r"<\|[^>]+?\|>", "", str(value or ""))
        return normalize_text(text)

    def transcribe_sensevoice(self, video_path):
        model = self.ensure_sensevoice_model()
        with tempfile.TemporaryDirectory() as temp_dir:
            wav_path = os.path.join(temp_dir, "chunk.wav")
            cmd = [
                FFMPEG_PATH,
                "-y",
                "-i",
                video_path,
                "-vn",
                "-ac",
                "1",
                "-ar",
                "16000",
                "-f",
                "wav",
                wav_path,
            ]
            subprocess.run(
                cmd,
                check=True,
                stdout=subprocess.DEVNULL,
                stderr=subprocess.DEVNULL,
                startupinfo=subprocess.STARTUPINFO() if os.name == "nt" else None,
            )
            with contextlib.redirect_stdout(io.StringIO()), contextlib.redirect_stderr(io.StringIO()):
                result = model.generate(
                    input=wav_path,
                    language="zh",
                    use_itn=True,
                    batch_size_s=60,
                )
            return self.clean_sensevoice_text(result)

    def transcribe_aliyun(self, video_path):
        if not self.aliyun_api_key:
            raise RuntimeError("DASHSCOPE_API_KEY is missing")

        import dashscope
        from dashscope.audio.asr import Recognition, RecognitionCallback

        class _Callback(RecognitionCallback):
            def on_error(self, result):
                pass

        dashscope.api_key = self.aliyun_api_key
        with tempfile.TemporaryDirectory() as temp_dir:
            wav_path = os.path.join(temp_dir, "chunk.wav")
            cmd = [
                FFMPEG_PATH,
                "-y",
                "-i",
                video_path,
                "-vn",
                "-ac",
                "1",
                "-ar",
                "16000",
                "-f",
                "wav",
                wav_path,
            ]
            subprocess.run(
                cmd,
                check=True,
                stdout=subprocess.DEVNULL,
                stderr=subprocess.DEVNULL,
                startupinfo=subprocess.STARTUPINFO() if os.name == "nt" else None,
            )
            recognizer = Recognition(
                model=QC_CONFIG["aliyun_asr_model"],
                format="wav",
                sample_rate=16000,
                callback=_Callback(),
                disfluency_removal_enabled=False,
            )
            result = recognizer.call(wav_path)
            status_code = getattr(result, "status_code", None)
            if status_code != 200:
                message = getattr(result, "message", "") or getattr(result, "code", "")
                raise RuntimeError(f"Aliyun ASR failed: {status_code} {message}")
            sentences = result.get_sentence() if hasattr(result, "get_sentence") else []
            text = "".join(item.get("text", "") for item in (sentences or []))
            return normalize_text(text)

    def transcribe_audio(self, video_path):
        if self.asr_mode == "sensevoice":
            try:
                return self.transcribe_sensevoice(video_path), "sensevoice"
            except Exception as exc:
                log(f"[音频] SenseVoiceSmall失败，自动回退本地Whisper: {exc}")
                return self.transcribe_local(video_path), "local_fallback"
        if self.asr_mode == "aliyun":
            return self.transcribe_aliyun(video_path), "aliyun"
        if self.asr_mode == "hybrid":
            try:
                return self.transcribe_aliyun(video_path), "aliyun"
            except Exception as exc:
                log(f"[音频] 阿里云ASR失败，自动回退本地Whisper: {exc}")
                return self.transcribe_local(video_path), "local_fallback"
        return self.transcribe_local(video_path), "local"

    def check_audio_advanced(self, video_path, text_window, last_text_context):
        with AI_LOCK:
            try:
                text, asr_source = self.transcribe_audio(video_path)
                window_items = list(text_window) + [text]
                max_window_chunks = max(1, int(math.ceil(QC_CONFIG["text_window_seconds"] / QC_CONFIG["chunk_duration"])))
                window_items = window_items[-max_window_chunks:]
                window_text = normalize_text("".join(item for item in window_items if item))
                window_seconds = min(QC_CONFIG["text_window_seconds"], len(window_items) * QC_CONFIG["chunk_duration"])
                log(
                    f"[音频] ASR来源: {asr_source} | 当前10秒文本长度: {len(text)} | "
                    f"综合{window_seconds}秒文本长度: {len(window_text)}"
                )
                issues = []
                has_sales_word = any(word in window_text for word in SALES_KEYWORDS)
                has_speech = len(text) >= 2

                if len(window_text) >= 2 and window_seconds > 0:
                    speed_npm = (len(window_text) / window_seconds) * 60
                    if speed_npm < QC_CONFIG["min_speed_per_minute"]:
                        issues.append(f"语速过慢({int(speed_npm)}字/分钟)")

                if has_speech and last_text_context:
                    seq = difflib.SequenceMatcher(None, text, last_text_context)
                    if seq.ratio() > 0.85 and not any(ignore in text for ignore in REPEAT_IGNORE_TEXTS):
                        issues.append("无效重复讲解")

                return issues, text, window_text, window_seconds, has_sales_word, has_speech
            except Exception as exc:
                log(f"[音频] 分析出错: {exc}")
                return [], "", "", 0, False, False


def issue_key(issue):
    if "无人" in issue or "离开" in issue:
        return "face_absent"
    if "未正面" in issue:
        return "not_front"
    if "无营销" in issue:
        return "no_sales"
    if "无讲解" in issue or "静音" in issue:
        return "no_speech"
    if "重复" in issue:
        return "repetitive"
    if "语速" in issue:
        return "low_speed"
    if "模糊" in issue:
        return "blur"
    return None


def calculate_score(history):
    total = 0
    for record in history:
        for issue in record["issues"]:
            key = issue_key(issue)
            if key:
                total += SCORE_RULES.get(key, 0)
    return max(0, 100 - total), total


def collect_report_data(room_name, source, history, start_time, end_reason, reconnect_count):
    end_time = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    score, deduction = calculate_score(history)
    start_dt = parse_report_datetime(start_time)
    output_dir = source.get("output_dir")
    evidence_dir = source.get("evidence_dir")
    if not output_dir or not evidence_dir:
        output_dir, evidence_dir = ensure_room_output_dirs(room_name, source, start_dt)
    with REPORT_LOCK:
        GLOBAL_REPORT_DATA.append(
            {
                "room": room_name,
                "source": source_label(source),
                "start": start_time,
                "end": end_time,
                "reason": end_reason,
                "score": score,
                "deduction": deduction,
                "reconnect": reconnect_count,
                "asr_mode": asr_mode_label(QC_CONFIG.get("asr_mode")),
                "history": list(history),
                "output_dir": output_dir,
                "evidence_dir": evidence_dir,
                "folder_name": os.path.basename(output_dir),
            }
        )
    log(f"[{room_name}] 报告数据已保存到内存。")


def report_filename_for(data):
    start_dt = parse_report_datetime(data.get("start"))
    end_dt = parse_report_datetime(data.get("end"))
    time_part = f"{start_dt:%H%M}-{end_dt:%H%M}"
    room_part = safe_filename(data.get("folder_name") or data.get("room") or "直播间", 60)
    return f"{room_part}_质检报告_{time_part}.xlsx"


def save_final_excel():
    log("\n[报告] 正在生成最终 Excel 报告...")
    if len(GLOBAL_REPORT_DATA) == 1:
        first_data = GLOBAL_REPORT_DATA[0]
        os.makedirs(first_data["output_dir"], exist_ok=True)
        filename = os.path.join(first_data["output_dir"], report_filename_for(first_data))
    else:
        root = day_output_dir()
        filename = os.path.join(root, f"多直播间质检报告_{datetime.datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx")
    try:
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "直播间汇总"
        ws.append(["直播间", "输入来源", "开始时间", "结束时间", "结束原因", "最终得分", "总扣分", "重连次数", "语音识别方式", "违规摘要"])
        ws.column_dimensions["A"].width = 16
        ws.column_dimensions["B"].width = 42
        ws.column_dimensions["C"].width = 20
        ws.column_dimensions["D"].width = 20
        ws.column_dimensions["E"].width = 18
        ws.column_dimensions["I"].width = 18
        ws.column_dimensions["J"].width = 80

        header_fill = PatternFill("solid", fgColor="B7D7A8")
        for cell in ws[1]:
            cell.fill = header_fill
            cell.font = Font(bold=True)

        detail_ws = wb.create_sheet("违规明细")
        detail_ws.append(["直播间", "时间", "违规项", "听写文本", "证据文件"])
        for cell in detail_ws[1]:
            cell.fill = header_fill
            cell.font = Font(bold=True)
        detail_ws.column_dimensions["A"].width = 16
        detail_ws.column_dimensions["B"].width = 16
        detail_ws.column_dimensions["C"].width = 42
        detail_ws.column_dimensions["D"].width = 60
        detail_ws.column_dimensions["E"].width = 50

        if not GLOBAL_REPORT_DATA:
            ws.append(["系统提示", "-", "-", "-", "本次运行未收集到有效数据", 100, 0, 0, "-", "-"])
        else:
            for data in GLOBAL_REPORT_DATA:
                summary_lines = []
                for record in data["history"]:
                    summary_lines.append(f"[{record['time']}] {', '.join(record['issues'])}")
                    detail_ws.append([
                        data["room"],
                        record["time"],
                        ", ".join(record["issues"]),
                        record.get("context", "-"),
                        record.get("evidence", "-"),
                    ])
                ws.append([
                    data["room"],
                    data["source"],
                    data["start"],
                    data["end"],
                    data["reason"],
                    data["score"],
                    data["deduction"],
                    data["reconnect"],
                    data.get("asr_mode", "-"),
                    "\n".join(summary_lines) if summary_lines else "未发现明显违规",
                ])

        for sheet in (ws, detail_ws):
            for row in sheet.iter_rows():
                for cell in row:
                    cell.alignment = Alignment(wrap_text=True, vertical="top")

        wb.save(filename)
        log(f"[报告] Excel 保存成功: {filename}")
        try:
            if ENABLE_MESSAGEBOX and threading.current_thread() is threading.main_thread():
                messagebox.showinfo("完成", f"质检报告已生成:\n{filename}")
        except Exception:
            pass
        return filename
    except Exception as exc:
        log(f"[报告] 保存 Excel 失败: {exc}")
        traceback.print_exc()
        return None


def add_violation(history, room_name, issues, text="-", evidence="-"):
    record = {
        "time": now_time(),
        "issues": issues,
        "context": text[:120] if text else "-",
        "evidence": evidence,
    }
    history.append(record)
    update_room_status(room_name, 最近问题=", ".join(issues))


def room_task(room_id, source, qc_system, start_time, stop_at=None):
    if source.get("room_name"):
        room_name = safe_filename(source["room_name"], 28)
    elif source.get("live_id"):
        room_name = f"直播间{source['live_id']}"
    else:
        room_name = f"直播间{room_id}"
    log(f"[{room_name}] 监控启动: {source_label(source)}")
    update_room_status(room_name, 状态="初始化", 当前流=source_label(source))

    output_dir, evidence_dir = ensure_room_output_dirs(room_name, source)
    source["output_dir"] = output_dir
    source["evidence_dir"] = evidence_dir
    violation_history = []
    temp_file = os.path.join(output_dir, f"temp_{safe_filename(room_name, 32)}_{os.getpid()}.mp4")
    last_text_context = ""
    text_window = []
    last_sales_time = time.time()
    no_speech_seconds = 0
    face_absent_seconds = 0
    not_front_seconds = 0
    no_speech_triggered = False
    face_absent_triggered = False
    not_front_triggered = False
    sales_warning_triggered = False
    reconnect_count = 0
    reconnect_started_at = None
    reconnect_notice_at = 0
    reconnect_failure_streak = 0
    dead_stream_seconds = 0
    chunk_count = 0
    has_saved_data = False

    try:
        while IS_RUNNING:
            if stop_requested_by_file():
                collect_report_data(room_name, source, violation_history, start_time, "测试手动停止", reconnect_count)
                has_saved_data = True
                break

            if stop_at and datetime.datetime.now() >= stop_at:
                collect_report_data(room_name, source, violation_history, start_time, "到达排播结束时间", reconnect_count)
                has_saved_data = True
                break

            stream_url, resolve_msg = resolve_jd_stream(source)
            if resolve_msg:
                log(f"[{room_name}] {resolve_msg}")
            if not stream_url:
                now_ts = time.time()
                if reconnect_started_at is None:
                    reconnect_started_at = now_ts
                    reconnect_notice_at = 0
                    log(f"[{room_name}] 直播流不可用，开始自动刷新取流并重连。原因：{resolve_msg or '未获取到流'}")
                reconnect_failure_streak += 1
                reconnect_count += 1
                elapsed = int(now_ts - reconnect_started_at)
                update_room_status(
                    room_name,
                    重连=reconnect_count,
                    状态=f"断流重连中({elapsed}s)",
                    最近问题=resolve_msg or "未获取到流",
                )
                if now_ts - reconnect_notice_at >= QC_CONFIG["reconnect_notice_seconds"]:
                    log(f"[{room_name}] 断流重连中：已持续 {elapsed}s，正在重新获取直播流。")
                    reconnect_notice_at = now_ts
                if elapsed >= QC_CONFIG["max_reconnect_seconds"]:
                    collect_report_data(room_name, source, violation_history, start_time, "直播长时间断流/结束", reconnect_count)
                    has_saved_data = True
                    break
                time.sleep(QC_CONFIG["reconnect_sleep_seconds"])
                continue

            update_room_status(room_name, 状态="录制中", 当前流=stream_url[:60] + "...")
            success = record_stream(stream_url, temp_file, source)

            if stop_requested_by_file():
                collect_report_data(room_name, source, violation_history, start_time, "测试手动停止", reconnect_count)
                has_saved_data = True
                break

            if not IS_RUNNING:
                collect_report_data(room_name, source, violation_history, start_time, "手动停止", reconnect_count)
                has_saved_data = True
                break

            if not success:
                now_ts = time.time()
                if reconnect_started_at is None:
                    reconnect_started_at = now_ts
                    reconnect_notice_at = 0
                    reconnect_failure_streak = 0
                    log(f"[{room_name}] 切片失败，开始自动刷新取流并重连。")
                reconnect_failure_streak += 1
                reconnect_count += 1
                elapsed = int(now_ts - reconnect_started_at)
                update_room_status(
                    room_name,
                    重连=reconnect_count,
                    状态=f"断流重连中({elapsed}s)",
                    最近问题=f"切片失败，连续失败 {reconnect_failure_streak} 次",
                )
                if now_ts - reconnect_notice_at >= QC_CONFIG["reconnect_notice_seconds"]:
                    log(
                        f"[{room_name}] 断流重连中：切片失败，正在自动刷新直播流 | "
                        f"连续失败 {reconnect_failure_streak} 次 | 已持续 {elapsed}s"
                    )
                    reconnect_notice_at = now_ts
                stream_url, resolve_msg = resolve_jd_stream(source, force=True)
                if resolve_msg:
                    log(f"[{room_name}] {resolve_msg}")
                if elapsed >= QC_CONFIG["warn_reconnect_seconds"]:
                    update_room_status(room_name, 最近问题=f"直播流断开已超过 {elapsed}s，仍在自动重连")
                if elapsed >= QC_CONFIG["max_reconnect_seconds"]:
                    collect_report_data(room_name, source, violation_history, start_time, "直播长时间断流/结束", reconnect_count)
                    has_saved_data = True
                    break
                time.sleep(QC_CONFIG["reconnect_sleep_seconds"])
                continue

            if reconnect_started_at is not None:
                elapsed = int(time.time() - reconnect_started_at)
                log(f"[{room_name}] 重连成功：直播流已恢复，断流持续 {elapsed}s，继续质检。")
                update_room_status(room_name, 状态="录制恢复", 最近问题=f"断流已恢复({elapsed}s)")
                reconnect_started_at = None
                reconnect_notice_at = 0
                reconnect_failure_streak = 0

            chunk_count += 1
            update_room_status(room_name, 状态="AI分析中", 切片=chunk_count)
            media_issues, media_info = media_health(temp_file)
            if is_dead_stream_chunk(media_info):
                dead_stream_seconds += QC_CONFIG["chunk_duration"]
                refreshed_url, refreshed_msg = resolve_jd_stream(source, force=True)
                if refreshed_msg:
                    log(f"[{room_name}] 无有效画面后刷新取流: {refreshed_msg}")
                log(
                    f"[{room_name}] 疑似直播已结束/无有效画面："
                    f"{int(media_info.get('frames') or 0)}帧，"
                    f"{float(media_info.get('duration') or 0):.1f}s，"
                    f"连续 {dead_stream_seconds}s"
                )
                status_text = "疑似直播结束" if dead_stream_seconds >= QC_CONFIG["dead_stream_notice_seconds"] else "短片异常观察中"
                update_room_status(
                    room_name,
                    状态=status_text,
                    最近问题=f"无有效画面连续 {dead_stream_seconds}s，已刷新取流",
                )
                try:
                    os.remove(temp_file)
                except OSError:
                    pass
                if dead_stream_seconds >= QC_CONFIG["dead_stream_end_seconds"]:
                    collect_report_data(room_name, source, violation_history, start_time, "直播已结束/无有效画面", reconnect_count)
                    has_saved_data = True
                    break
                time.sleep(QC_CONFIG["reconnect_sleep_seconds"])
                continue
            dead_stream_seconds = 0
            visual_issues, visual_metrics = qc_system.check_visual_advanced(temp_file)
            audio_issues, text, window_text, window_seconds, has_sales_word, has_speech = qc_system.check_audio_advanced(
                temp_file,
                text_window,
                last_text_context,
            )
            text_window.append(text)
            max_window_chunks = max(1, int(math.ceil(QC_CONFIG["text_window_seconds"] / QC_CONFIG["chunk_duration"])))
            text_window = text_window[-max_window_chunks:]
            log(f"[{room_name}] 当前10秒文本: {text[:120] or '-'}")
            log(f"[{room_name}] 综合{window_seconds}秒文本: {window_text[:180] or '-'}")

            if has_sales_word:
                last_sales_time = time.time()
                sales_warning_triggered = False

            if has_speech:
                no_speech_seconds = 0
                no_speech_triggered = False
            else:
                no_speech_seconds += QC_CONFIG["chunk_duration"]
                if no_speech_seconds >= QC_CONFIG["no_speech_limit_seconds"] and not no_speech_triggered:
                    audio_issues.append(f"{QC_CONFIG['no_speech_limit_seconds']}秒无讲解/静音")
                    no_speech_triggered = True

            if visual_metrics.get("face_absent"):
                face_absent_seconds += QC_CONFIG["chunk_duration"]
            else:
                face_absent_seconds = 0
                face_absent_triggered = False
            log(
                f"[{room_name}] [视觉] 主播在场: {'否' if visual_metrics.get('face_absent') else '是'} | "
                f"类型: {visual_metrics.get('presenter_type', '-')} | "
                f"人脸帧: {visual_metrics.get('presenter_face_frames', 0)}/{visual_metrics.get('frames_checked', 0)} | "
                f"人体帧: {visual_metrics.get('presenter_body_frames', 0)}/{visual_metrics.get('frames_checked', 0)} | "
                f"连续离场: {face_absent_seconds}s"
            )

            if visual_metrics.get("not_front"):
                not_front_seconds += QC_CONFIG["chunk_duration"]
            else:
                not_front_seconds = 0
                not_front_triggered = False

            timed_issues = []
            if face_absent_seconds >= QC_CONFIG["face_absent_limit_seconds"] and not face_absent_triggered:
                timed_issues.append(f"主播离开/画面无人超过{QC_CONFIG['face_absent_limit_seconds']}秒")
                face_absent_triggered = True
            if not_front_seconds >= QC_CONFIG["not_front_limit_seconds"] and not not_front_triggered:
                timed_issues.append(f"主播未正面面对镜头超过{QC_CONFIG['not_front_limit_seconds']}秒")
                not_front_triggered = True
            if time.time() - last_sales_time >= QC_CONFIG["no_sales_limit_seconds"] and not sales_warning_triggered:
                timed_issues.append(f"{QC_CONFIG['no_sales_limit_seconds'] // 60}分钟未出现营销引导")
                sales_warning_triggered = True

            all_issues = []
            for item in media_issues + visual_issues + audio_issues + timed_issues:
                if item not in all_issues:
                    all_issues.append(item)

            if all_issues:
                log(f"[{room_name}] 发现问题: {all_issues}")
                file_ts = datetime.datetime.now().strftime("%H_%M_%S")
                evi_filename = f"{file_ts}_{safe_filename('_'.join(all_issues))}.mp4"
                evi_path = os.path.join(evidence_dir, evi_filename)
                try:
                    shutil.move(temp_file, evi_path)
                except Exception:
                    evi_filename = "-"
                add_violation(
                    violation_history,
                    room_name,
                    all_issues,
                    text=(
                        f"当前10秒: {text or '(无有效听写)'}\n"
                        f"综合{window_seconds}秒: {window_text or '(无有效听写)'}"
                    ),
                    evidence=evi_path if evi_filename != "-" else "-",
                )
                maybe_send_realtime_alert(
                    room_name,
                    source,
                    all_issues,
                    text=(
                        f"当前10秒: {text or '(无有效听写)'}\n"
                        f"综合{window_seconds}秒: {window_text or '(无有效听写)'}"
                    ),
                    evidence=evi_path if evi_filename != "-" else "-",
                )
            else:
                update_room_status(room_name, 状态="正常", 最近问题="-")
                try:
                    os.remove(temp_file)
                except Exception:
                    pass
                log(
                    f"[{room_name}] 正常 | {media_info['width']}x{media_info['height']} | "
                    f"当前文本: {text[:30] or '-'} | 综合文本: {window_text[:40] or '-'}"
                )

            last_text_context = text

    except Exception as exc:
        log(f"[{room_name}] 错误: {exc}")
        traceback.print_exc()
        if not has_saved_data:
            collect_report_data(room_name, source, violation_history, start_time, f"异常: {exc}", reconnect_count)
            has_saved_data = True
    finally:
        if not has_saved_data:
            reason = "手动停止" if not IS_RUNNING else "意外终止"
            collect_report_data(room_name, source, violation_history, start_time, reason, reconnect_count)
        update_room_status(room_name, 状态="已结束")
        log(f"[{room_name}] 线程已退出。")


def get_user_input_gui():
    result = {"sources": None}
    root = tk.Tk()
    root.title("智能直播质检 - 任务配置")
    root.geometry("760x560")
    root.configure(bg="#f5f7fb")
    root.minsize(680, 500)

    style = ttk.Style(root)
    style.theme_use("clam")
    style.configure("Title.TLabel", background="#f5f7fb", foreground="#1f2937", font=("Microsoft YaHei UI", 18, "bold"))
    style.configure("Sub.TLabel", background="#f5f7fb", foreground="#6b7280", font=("Microsoft YaHei UI", 10))
    style.configure("Card.TFrame", background="#ffffff", relief="flat")
    style.configure("Primary.TButton", font=("Microsoft YaHei UI", 11, "bold"), padding=(16, 8))

    container = ttk.Frame(root, padding=24, style="Card.TFrame")
    container.pack(fill="both", expand=True, padx=24, pady=24)

    ttk.Label(container, text="智能直播质检", style="Title.TLabel").pack(anchor="w")
    ttk.Label(
        container,
        text="支持粘贴京东直播间ID、网页链接或原始 flv/m3u8/rtmp 流地址，一行或逗号分隔均可。例如：45629620",
        style="Sub.TLabel",
    ).pack(anchor="w", pady=(6, 16))

    text_box = scrolledtext.ScrolledText(container, height=12, font=("Consolas", 11), wrap=tk.WORD, relief="solid", bd=1)
    text_box.pack(fill="both", expand=True)

    rule_text = (
        "质检规则：语速过慢、30秒无讲解/静音、无效重复讲解、5分钟无营销、"
        "主播离开/无人超过60秒、主播未正面面对镜头超过60秒、镜头模糊。"
    )
    ttk.Label(container, text=rule_text, style="Sub.TLabel", wraplength=680).pack(anchor="w", pady=(12, 10))

    asr_frame = ttk.Frame(container, style="Card.TFrame")
    asr_frame.pack(fill="x", pady=(0, 10))
    ttk.Label(asr_frame, text="语音识别方式", style="Sub.TLabel").pack(side="left")
    asr_options = [
        ("智能兜底：阿里云优先，失败回退本地", "hybrid"),
        ("阿里云百炼：云端识别", "aliyun"),
        ("SenseVoiceSmall：本地增强识别", "sensevoice"),
        ("本地Whisper：离线识别", "local"),
    ]
    asr_label_to_value = dict(asr_options)
    asr_var = tk.StringVar(value=asr_options[0][0])
    asr_combo = ttk.Combobox(
        asr_frame,
        textvariable=asr_var,
        values=[label for label, _ in asr_options],
        state="readonly",
        width=34,
    )
    asr_combo.pack(side="left", padx=(12, 0))

    button_bar = ttk.Frame(container, style="Card.TFrame")
    button_bar.pack(fill="x", pady=(8, 0))

    def start():
        raw = text_box.get("1.0", tk.END)
        sources = []
        invalid = []
        seen = set()
        for item in split_user_inputs(raw):
            source = parse_stream_source(item)
            if source:
                key = source_label(source)
                if key not in seen:
                    sources.append(source)
                    seen.add(key)
            else:
                invalid.append(item)
        if invalid:
            messagebox.showwarning("输入有误", "以下内容无法识别:\n" + "\n".join(invalid[:8]))
            return
        if not sources:
            messagebox.showwarning("未检测到任务", "请至少输入一个直播间ID、网页链接或视频流地址。")
            return
        QC_CONFIG["asr_mode"] = asr_label_to_value.get(asr_var.get(), "hybrid")
        result["sources"] = sources
        root.destroy()

    ttk.Button(button_bar, text="开始质检", style="Primary.TButton", command=start).pack(side="right")
    ttk.Button(button_bar, text="退出", command=root.destroy).pack(side="right", padx=(0, 10))
    root.mainloop()
    return result["sources"] or []


def start_gui(active_threads):
    root = tk.Tk()
    root.title("直播质检 - 控制面板")
    root.geometry("780x460")
    root.configure(bg="#f5f7fb")
    root.attributes("-topmost", True)

    style = ttk.Style(root)
    style.theme_use("clam")
    style.configure("Top.TFrame", background="#1f2937")
    style.configure("Title.TLabel", background="#1f2937", foreground="#ffffff", font=("Microsoft YaHei UI", 16, "bold"))
    style.configure("Info.TLabel", background="#1f2937", foreground="#d1d5db", font=("Microsoft YaHei UI", 10))
    style.configure("Danger.TButton", font=("Microsoft YaHei UI", 11, "bold"), padding=(16, 8))

    top = ttk.Frame(root, style="Top.TFrame", padding=(20, 16))
    top.pack(fill="x")
    title_label = ttk.Label(top, text="直播质检运行中", style="Title.TLabel")
    title_label.pack(anchor="w")
    status_label = ttk.Label(top, text="正在初始化...", style="Info.TLabel")
    status_label.pack(anchor="w", pady=(4, 0))

    body = ttk.Frame(root, padding=18)
    body.pack(fill="both", expand=True)

    columns = ("room", "state", "chunks", "reconnect", "issue")
    tree = ttk.Treeview(body, columns=columns, show="headings", height=10)
    tree.heading("room", text="直播间")
    tree.heading("state", text="状态")
    tree.heading("chunks", text="切片数")
    tree.heading("reconnect", text="重连")
    tree.heading("issue", text="最近问题")
    tree.column("room", width=100, anchor="center")
    tree.column("state", width=120, anchor="center")
    tree.column("chunks", width=80, anchor="center")
    tree.column("reconnect", width=80, anchor="center")
    tree.column("issue", width=360, anchor="w")
    tree.pack(fill="both", expand=True)

    bottom = ttk.Frame(root, padding=(18, 0, 18, 18))
    bottom.pack(fill="x")

    def stop_sequence(auto_triggered=False):
        global IS_RUNNING
        if not IS_RUNNING:
            return
        IS_RUNNING = False
        stop_btn.config(text="正在结算中...", state="disabled")
        status_label.config(text="正在等待所有直播间提交数据，请勿强制关闭。")

        def wait_and_save():
            timeout_counter = 0
            while any(t.is_alive() for t in active_threads):
                time.sleep(1)
                timeout_counter += 1
                if timeout_counter > 45:
                    log("[系统] 等待线程超时，强制生成报告。")
                    break
            save_final_excel()
            if auto_triggered:
                time.sleep(2)
            root.quit()

        threading.Thread(target=wait_and_save, daemon=True).start()

    stop_btn = ttk.Button(bottom, text="停止并生成报告", style="Danger.TButton", command=lambda: stop_sequence(False))
    stop_btn.pack(side="right")

    def refresh_status():
        alive_count = sum(1 for t in active_threads if t.is_alive())
        status_label.config(text=f"正在监控 {alive_count} 个直播间")
        existing = set(tree.get_children())
        with STATUS_LOCK:
            snapshot = dict(ROOM_STATUS)
        for room_name, data in snapshot.items():
            values = (
                room_name,
                data.get("状态", "-"),
                data.get("切片", 0),
                data.get("重连", 0),
                data.get("最近问题", "-"),
            )
            item_id = room_name
            if item_id in existing:
                tree.item(item_id, values=values)
            else:
                tree.insert("", "end", iid=item_id, values=values)

        if IS_RUNNING and alive_count == 0 and active_threads:
            log("[系统] 所有直播间已结束，自动生成报告。")
            stop_sequence(auto_triggered=True)
            return
        root.after(1000, refresh_status)

    root.protocol("WM_DELETE_WINDOW", lambda: stop_sequence(False))
    root.after(500, refresh_status)
    root.mainloop()


def reset_runtime_state():
    global IS_RUNNING, GLOBAL_REPORT_DATA, ROOM_STATUS, ALERT_SENT_AT
    IS_RUNNING = True
    with REPORT_LOCK:
        GLOBAL_REPORT_DATA = []
    with STATUS_LOCK:
        ROOM_STATUS = {}
    with ALERT_LOCK:
        ALERT_SENT_AT = {}


def parse_datetime_arg(value):
    if not value:
        return None
    value = value.strip()
    for fmt in ("%Y-%m-%d %H:%M:%S", "%Y-%m-%d %H:%M", "%H:%M:%S", "%H:%M"):
        try:
            parsed = datetime.datetime.strptime(value, fmt)
            if fmt.startswith("%H"):
                today = datetime.date.today()
                return datetime.datetime.combine(today, parsed.time())
            return parsed
        except ValueError:
            continue
    raise ValueError(f"无法识别时间格式: {value}")


def parse_sources_from_text(raw_text):
    sources = []
    seen = set()
    invalid = []
    for item in split_user_inputs(raw_text):
        source = parse_stream_source(item)
        if not source:
            invalid.append(item)
            continue
        key = source_label(source)
        if key not in seen:
            sources.append(source)
            seen.add(key)
    return sources, invalid


def run_qc_sources(sources, show_gui=True, stop_at=None, asr_mode=None):
    global ENABLE_MESSAGEBOX
    reset_runtime_state()
    ENABLE_MESSAGEBOX = show_gui
    log(f"[系统] 成功创建 {len(sources)} 个质检任务。")
    for i, source in enumerate(sources, 1):
        log(f"  {i}. {source_label(source)}")

    log("[系统] 正在初始化 AI 引擎...")
    qc = LiveQCSystem(asr_mode=asr_mode)
    start_time = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    threads = []
    for i, source in enumerate(sources, 1):
        t = threading.Thread(target=room_task, args=(i, source, qc, start_time, stop_at), daemon=True)
        t.start()
        threads.append(t)

    if show_gui:
        start_gui(threads)
        return None

    try:
        while any(t.is_alive() for t in threads):
            time.sleep(1)
    finally:
        return save_final_excel()


def build_arg_parser():
    parser = argparse.ArgumentParser(description="智能直播质检")
    parser.add_argument("--inputs", help="直播间ID/网页链接/视频流地址，可用逗号或换行分隔")
    parser.add_argument("--headless", action="store_true", help="无界面运行，适合排播自动任务")
    parser.add_argument("--until", help="结束时间，支持 'YYYY-MM-DD HH:MM[:SS]' 或 'HH:MM[:SS]'")
    parser.add_argument("--max-minutes", type=float, help="最长运行分钟数")
    parser.add_argument("--room-name", help="直播间展示名称，用于报告和证据文件命名")
    parser.add_argument("--owner", help="直播间负责人，用于飞书群实时预警")
    parser.add_argument("--alert-people-json", help="飞书预警负责人列表（JSON）")
    parser.add_argument("--asr-mode", choices=["local", "sensevoice", "aliyun", "hybrid"], default=None, help="ASR mode: local/sensevoice/aliyun/hybrid")
    parser.add_argument("--stop-file", help="检测到该文件存在时温和停止并生成报告")
    return parser


def main(argv=None):
    global IS_RUNNING, STOP_FILE
    args = build_arg_parser().parse_args(argv)
    IS_RUNNING = True
    STOP_FILE = args.stop_file
    log("=" * 46)
    log("  智能直播质检 MXX版 V1.4 - 自动取流版")
    log("=" * 46)

    if args.inputs:
        sources, invalid = parse_sources_from_text(args.inputs)
        if invalid:
            log("[系统] 以下输入无法识别: " + ", ".join(invalid))
    else:
        sources = get_user_input_gui()

    if not sources:
        log("[系统] 未创建质检任务，程序退出。")
        return

    if args.room_name and len(sources) == 1:
        sources[0]["room_name"] = args.room_name
    if args.owner and len(sources) == 1:
        sources[0]["owner"] = args.owner
    if args.alert_people_json and len(sources) == 1:
        try:
            sources[0]["alert_people"] = normalize_alert_people(
                json.loads(args.alert_people_json)
            )
        except (TypeError, ValueError, json.JSONDecodeError) as exc:
            log(f"[预警] 预警负责人参数解析失败，将仅显示负责人姓名: {exc}")

    stop_at = parse_datetime_arg(args.until) if args.until else None
    if args.max_minutes:
        by_duration = datetime.datetime.now() + datetime.timedelta(minutes=args.max_minutes)
        stop_at = min(stop_at, by_duration) if stop_at else by_duration

    selected_asr_mode = normalize_asr_mode(args.asr_mode or QC_CONFIG.get("asr_mode"))
    report_path = run_qc_sources(sources, show_gui=not args.headless, stop_at=stop_at, asr_mode=selected_asr_mode)
    if report_path:
        log(f"[系统] REPORT_PATH={report_path}")


if __name__ == "__main__":
    try:
        main()
    except Exception as exc:
        traceback.print_exc()
        log(f"[系统] 主程序异常: {exc}")
        save_final_excel()
        input("程序发生错误，按回车退出...")
