import importlib
import json
import os
import platform
import struct
import sys


BASE_DIR = os.path.dirname(os.path.abspath(__file__))


def check_file(name, required=True):
    path = os.path.join(BASE_DIR, name)
    ok = os.path.exists(path)
    label = "正常" if ok else ("缺失" if required else "未提供")
    print(f"[{label}] {name}")
    return ok or not required


def main():
    print("=" * 56)
    print("BBP-智能直播质检系统 - 环境自检")
    print("=" * 56)
    print(f"Python: {sys.version.split()[0]}")
    print(f"系统: {platform.platform()}")
    print(f"架构: {struct.calcsize('P') * 8} 位")

    passed = sys.version_info >= (3, 9) and sys.version_info < (3, 12)
    if struct.calcsize("P") * 8 != 64:
        print("[错误] 必须使用 64 位 Python")
        passed = False

    required_modules = [
        "cv2",
        "mediapipe",
        "numpy",
        "openpyxl",
        "torch",
        "whisper",
        "dashscope",
        "funasr",
        "modelscope",
    ]
    for module in required_modules:
        try:
            importlib.import_module(module)
            print(f"[正常] Python依赖: {module}")
        except Exception as exc:
            print(f"[错误] Python依赖: {module} - {exc}")
            passed = False

    for filename in (
        "auto_monitor.py",
        "schedule_monitor.py",
        "log_viewer.py",
        "dashboard_server.py",
        "feishu_client.py",
        "ffmpeg.exe",
        "base.pt",
        os.path.join("assets", "bbp-logo.png"),
    ):
        passed = check_file(filename) and passed

    config_path = os.path.join(BASE_DIR, "feishu_config.json")
    if check_file("feishu_config.json"):
        try:
            with open(config_path, "r", encoding="utf-8") as file:
                config = json.load(file)
            required_keys = ("app_id", "app_secret", "app_token", "table_id")
            missing = [key for key in required_keys if not config.get(key)]
            if missing:
                print("[错误] 飞书配置缺少: " + ", ".join(missing))
                passed = False
            else:
                print("[正常] 飞书多维表格配置")
            alert = config.get("alert") or {}
            if alert.get("enabled") and alert.get("webhook"):
                print("[正常] 飞书群机器人预警已配置")
            else:
                print("[提示] 飞书群机器人预警未启用")
        except Exception as exc:
            print(f"[错误] feishu_config.json 无法读取: {exc}")
            passed = False

    aliyun_key = os.environ.get("DASHSCOPE_API_KEY") or os.environ.get("ALIYUN_API_KEY")
    print("[正常] 阿里云API Key已配置" if aliyun_key else "[提示] 未配置阿里云API Key，阿里云/智能兜底模式不可用")
    print("[提示] SenseVoiceSmall 模型会在首次使用时联网下载并缓存，约 900 MB。")

    os.makedirs(os.path.join(BASE_DIR, "logs"), exist_ok=True)
    os.makedirs(os.path.join(BASE_DIR, "质检输出留存"), exist_ok=True)

    print("=" * 56)
    print("自检通过，可以启动系统。" if passed else "自检未通过，请修复上述错误。")
    return 0 if passed else 1


if __name__ == "__main__":
    raise SystemExit(main())
