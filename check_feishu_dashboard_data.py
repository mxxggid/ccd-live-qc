import datetime

import schedule_monitor
from feishu_client import FeishuClient


def main():
    cfg = schedule_monitor.load_config()
    names = cfg["field_names"]
    client = FeishuClient(cfg["app_id"], cfg["app_secret"], cfg["app_token"], cfg["table_id"])
    records = client.list_records()
    today = datetime.date.today()

    print("Feishu connection: OK")
    print("Total records:", len(records))
    print("Today:", today)
    print("Configured field names:")
    for key, name in names.items():
        print(f"  {key}: {name}")

    parsed_dates = {}
    print("\nSample records:")
    for idx, record in enumerate(records[:10], 1):
        fields = record.get("fields") or {}
        raw_date = schedule_monitor.field_value(fields, names["date"])
        parsed_date = schedule_monitor.parse_date(raw_date)
        parsed_dates[str(parsed_date)] = parsed_dates.get(str(parsed_date), 0) + 1
        room = schedule_monitor.field_value(fields, names["room_name"])
        live_id = schedule_monitor.field_value(fields, names["live_id"])
        status = schedule_monitor.field_value(fields, names["status"])
        print(f"\n#{idx} {record.get('record_id')}")
        print("  available field keys:", ", ".join(fields.keys()))
        print("  date raw/parsed:", raw_date, "/", parsed_date)
        print("  room/live_id/status:", room, "/", live_id, "/", status)

    for record in records[10:]:
        fields = record.get("fields") or {}
        raw_date = schedule_monitor.field_value(fields, names["date"])
        parsed_date = schedule_monitor.parse_date(raw_date)
        parsed_dates[str(parsed_date)] = parsed_dates.get(str(parsed_date), 0) + 1

    print("\nParsed date distribution:")
    for date_text, count in sorted(parsed_dates.items()):
        print(f"  {date_text}: {count}")


if __name__ == "__main__":
    main()
