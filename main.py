import os
import re
import json
import requests
import openpyxl

TOKEN = os.environ["BOT_TOKEN"]
TARGET_CLASS = "10-2"
API = f"https://api.telegram.org/bot{TOKEN}"

DAY_MAP = {
    "понедельник": "1",
    "вторник": "2",
    "среда": "3",
    "четверг": "4",
    "пятница": "5",
    "суббота": "6",
}

def get_merged_value(ws, row, col):
    cell = ws.cell(row, col)
    if cell.value is not None:
        return cell.value
    for rng in ws.merged_cells.ranges:
        if rng.min_row <= row <= rng.max_row and rng.min_col <= col <= rng.max_col:
            return ws.cell(rng.min_row, rng.min_col).value
    return None

def clean_time(val):
    if not val:
        return ""
    m = re.search(r"(\d{1,2})[.:](\d{2})", str(val))
    return f"{int(m.group(1)):02d}:{m.group(2)}" if m else ""

def clean_room(val):
    if val is None:
        return ""
    s = str(val).strip()
    if s.endswith(".0"):
        s = s[:-2]
    return "" if s.lower() in ("none", "каб.", "каб") else s

def parse_excel(filepath):
    wb = openpyxl.load_workbook(filepath, data_only=True)
    ws = wb.active

    target_col = None
    for r in range(1, 10):
        for c in range(1, ws.max_column + 1):
            val = ws.cell(r, c).value
            if val and TARGET_CLASS in str(val):
                target_col = c
                break
        if target_col:
            break

    if not target_col:
        raise ValueError(f"Класс {TARGET_CLASS} не найден")

    days = {str(i): [] for i in range(1, 7)}
    current_day = None

    for r in range(3, ws.max_row + 1):
        day_raw = get_merged_value(ws, r, 1)
        if day_raw:
            day_key = str(day_raw).strip().lower()
            if day_key in DAY_MAP:
                current_day = DAY_MAP[day_key]

        num = ws.cell(r, 2).value
        if current_day is None and num == 0:
            current_day = "1"

        subj = ws.cell(r, target_col).value
        if not current_day or not subj:
            continue

        subj_str = str(subj).strip()
        if subj_str == TARGET_CLASS or subj_str.lower() == "none":
            continue

        days[current_day].append({
            "time": clean_time(ws.cell(r, 3).value),
            "name": subj_str,
            "room": clean_room(get_merged_value(ws, r, target_col + 1))
        })

    return {"days": days}

def main():
    updates = requests.get(f"{API}/getUpdates").json().get("result", [])
    if not updates:
        print("Новых сообщений нет.")
        return

    latest_file_id = None
    max_update_id = 0

    for u in updates:
        max_update_id = max(max_update_id, u["update_id"])
        msg = u.get("message", {})
        doc = msg.get("document")
        if doc and doc.get("file_name", "").endswith(".xlsx"):
            latest_file_id = doc["file_id"]

    if latest_file_id:
        file_info = requests.get(f"{API}/getFile", params={"file_id": latest_file_id}).json()
        file_path = file_info["result"]["file_path"]
        file_data = requests.get(f"https://api.telegram.org/file/bot{TOKEN}/{file_path}").content

        with open("latest.xlsx", "wb") as f:
            f.write(file_data)

        data = parse_excel("latest.xlsx")
        with open("schedule.json", "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, indent=2)
        print("Расписание успешно обновлено!")

    requests.get(f"{API}/getUpdates", params={"offset": max_update_id + 1})

if __name__ == "__main__":
    main()
