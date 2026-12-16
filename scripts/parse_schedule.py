#!/usr/bin/env python3
import glob
import html
import json
import os
import re
import subprocess
from datetime import date, datetime, timedelta, timezone
import xlrd

PERM_TZ = timezone(timedelta(hours=5))

GENITIVE_MONTHS = [
    "января", "февраля", "марта", "апреля", "мая", "июня",
    "июля", "августа", "сентября", "октября", "ноября", "декабря",
]

BELL_SCHEDULES = {
    "BULVAR": {
        "regular": {
            1: ("08:00", "08:45", "08:50", "09:35"),
            2: ("09:45", "10:30", "10:35", "11:20"),
            3: ("12:00", "12:45", "12:50", "13:35"),
            4: ("13:45", "14:30", "14:35", "15:20"),
            5: ("15:50", "16:35", "16:40", "17:25"),
            6: ("17:35", "18:20", "18:25", "19:10"),
        },
        "tuesday": {
            1: ("08:00", "08:45", "08:50", "09:35"),
            2: ("09:45", "10:30", "10:35", "11:20"),
            3: ("12:00", "12:45", "12:50", "13:35"),
            4: ("13:45", "14:30", "14:35", "15:20"),
            5: ("16:10", "16:55", "17:00", "17:45"),
            6: ("17:55", "18:40", "18:45", "19:30"),
        },
        "saturday": {
            1: ("08:00", "08:40", "08:45", "09:25"),
            2: ("09:35", "10:15", "10:20", "11:00"),
            3: ("11:30", "12:10", "12:15", "12:55"),
            4: ("13:25", "14:05", "14:10", "14:50"),
            5: ("15:00", "15:40", "15:45", "16:25"),
            6: ("16:35", "17:15", "17:20", "18:00"),
        },
    },
    "VEDENEEVA": {
        "regular": {
            1: ("09:00", "09:45", "09:50", "10:35"),
            2: ("10:45", "11:30", "11:35", "12:20"),
            3: ("13:00", "13:45", "13:50", "14:35"),
            4: ("14:55", "15:40", "15:45", "16:30"),
            5: ("16:40", "17:25", "17:30", "18:15"),
            6: ("18:25", "19:10", "19:15", "20:00"),
        },
        "saturday": {
            1: ("09:00", "09:35", "09:40", "10:25"),
            2: ("10:35", "11:20", "11:25", "12:10"),
            3: ("12:50", "13:35", "13:40", "14:25"),
            4: ("14:55", "15:30", "15:35", "16:20"),
            5: ("16:30", "17:15", "17:20", "18:05"),
            6: ("18:15", "19:00", "19:05", "19:50"),
        },
    },
}


def to_minutes(t: str) -> int:
    h, m = t.split(":")
    return int(h) * 60 + int(m)


def format_date_label(d_obj: date) -> str:
    return f"{d_obj.day:02d} {GENITIVE_MONTHS[d_obj.month - 1]}"


def get_bell_slot(campus: str, weekday: int, slot_num: int):
    if campus == "VEDENEEVA":
        grid = BELL_SCHEDULES["VEDENEEVA"]["saturday" if weekday == 5 else "regular"]
    else:
        if weekday == 5:
            grid = BELL_SCHEDULES["BULVAR"]["saturday"]
        elif weekday == 1:
            grid = BELL_SCHEDULES["BULVAR"]["tuesday"]
        else:
            grid = BELL_SCHEDULES["BULVAR"]["regular"]
    return grid.get(slot_num, grid[1])


def clean_cell(val) -> str:
    if val is None:
        return ""
    if isinstance(val, float):
        if val.is_integer():
            return str(int(val))
        return str(val).strip()
    s = str(val).strip()
    if re.fullmatch(r"\d+\.0", s):
        s = s[:-2]
    return re.sub(r"\s+", " ", s)


def is_distant_room(raw_room: str) -> bool:
    return clean_cell(raw_room).lower() in ("д", "дист", "дистант", "д.")


def format_room(raw_room: str) -> str:
    r = clean_cell(raw_room)
    if not r:
        return ""
    if is_distant_room(r):
        return "Дистант"
    if re.fullmatch(r"\d{3}[а-яА-Яa-zA-Z]?", r):
        return f"каб. {r}"
    return r


def is_fifth_floor(room: str) -> bool:
    m = re.search(r"\b(\d{3})\b", room)
    return bool(m and m.group(1).startswith("5"))


def parse_exam_block(raw_text: str, start_slot: int, end_slot: int, campus: str, weekday: int):
    cleaned = re.sub(r"\s+", " ", raw_text.replace("'", " ").strip())
    room_m = re.search(r"(?:каб\.?|к\.)\s*(\d{3}[а-яА-Яa-zA-Z]?)", cleaned, re.I)
    room_str = f"каб. {room_m.group(1)}" if room_m else ""
    teacher_m = re.search(r"([А-ЯЁ][а-яё\-]+\s+[А-ЯЁ]\.[А-ЯЁ]\.?)", cleaned)
    teacher_str = teacher_m.group(1).strip() if teacher_m else ""
    time_candidates = list(
        re.finditer(r"(?<!МДК\s)(?<!ПМ\s)(?<!\d)(0?[7-9]|1\d|2[0-1])[.:]([0-5]\d)(?!\d)", cleaned)
    )
    time_m = time_candidates[-1] if time_candidates else None

    title = cleaned
    for m in (teacher_m, time_m, room_m):
        if m:
            title = title.replace(m.group(0), " ")
    title = re.sub(r"^[эЭ]кзамен\s*", "", title)
    title = re.sub(r"\s*,\s*,+", ", ", title)
    title = re.sub(r"\s+", " ", title).strip(" ,;-") or cleaned

    s_slot = get_bell_slot(campus, weekday, start_slot)
    e_slot = get_bell_slot(campus, weekday, min(end_slot, 6))
    if time_m:
        hh, mm = int(time_m.group(1)), int(time_m.group(2))
        start_time = f"{hh:02d}:{mm:02d}"
        end_time = e_slot[3] if to_minutes(e_slot[3]) > hh * 60 + mm + 60 else f"{(hh + 3) % 24:02d}:{mm:02d}"
    else:
        start_time, end_time = s_slot[0], e_slot[3]

    return {
        "slot": start_slot,
        "title": title,
        "room": room_str or "ауд. уточн.",
        "teacher": teacher_str,
        "start": start_time,
        "end": end_time,
        "h1_start": start_time,
        "h1_end": end_time,
        "h2_start": start_time,
        "h2_end": end_time,
        "is_distant": False,
        "is_exam": True,
    }


def get_file_sort_key(filepath: str):
    try:
        out = subprocess.check_output(
            ["git", "log", "-1", "--format=%ct", "--", filepath],
            stderr=subprocess.DEVNULL,
            text=True,
        ).strip()
        if out.isdigit():
            return (int(out), os.path.basename(filepath))
    except Exception:
        pass
    return (int(os.path.getmtime(filepath)), os.path.basename(filepath))


def parse_xls_file(filepath: str):
    wb = xlrd.open_workbook(filepath, formatting_info=True)
    sh = wb.sheet_by_index(0)

    group_row = None
    for r in range(min(20, sh.nrows)):
        for c in range(min(10, sh.ncols)):
            if "группа" in clean_cell(sh.cell_value(r, c)).lower():
                group_row = r
                break
        if group_row is not None:
            break
    if group_row is None:
        raise ValueError(f"Не найдена строка с группами в файле {filepath}")

    groups = []
    for c in range(sh.ncols):
        v = clean_cell(sh.cell_value(group_row, c))
        if v and c >= 4 and v.lower() not in ("№", "группа:", "группа"):
            groups.append((c, v))

    merged_map = {(rlo, clo): (rhi, chi) for (rlo, rhi, clo, chi) in sh.merged_cells}

    day_starts = []
    for r in range(group_row + 1, sh.nrows):
        v0 = clean_cell(sh.cell_value(r, 0))
        m = re.search(r"(\d{2})\.(\d{2})\.(\d{4})", v0)
        if m:
            day_starts.append((r, date(int(m.group(3)), int(m.group(2)), int(m.group(1)))))

    result = {}
    for g_idx, (g_col, g_name) in enumerate(groups):
        next_g_col = groups[g_idx + 1][0] if g_idx + 1 < len(groups) else sh.ncols
        g_width = next_g_col - g_col
        room_offset = 3 if g_width >= 4 else max(1, g_width - 1)
        result.setdefault(g_name, {})

        for d_idx, (day_r, d_obj) in enumerate(day_starts):
            next_day_r = day_starts[d_idx + 1][0] if d_idx + 1 < len(day_starts) else min(day_r + 12, sh.nrows)
            pairs_count = min(12, next_day_r - day_r) // 2

            raw_lessons = []
            skip_until_row = -1
            for p in range(pairs_count):
                rp = day_r + p * 2
                if rp < skip_until_row:
                    continue
                slot_num = p + 1
                subj = clean_cell(sh.cell_value(rp, g_col))
                if not subj:
                    continue
                merge = merged_map.get((rp, g_col))
                if merge and (merge[0] - rp) >= 3:
                    rhi, _ = merge
                    end_slot = slot_num + max(1, (rhi - rp) // 2) - 1
                    skip_until_row = rhi
                    raw_lessons.append(("EXAM", slot_num, end_slot, subj))
                else:
                    raw_room = sh.cell_value(rp, g_col + room_offset) if (g_col + room_offset) < sh.ncols else ""
                    teacher = clean_cell(sh.cell_value(rp + 1, g_col)) if (rp + 1) < sh.nrows else ""
                    raw_lessons.append(("PAIR", slot_num, subj, raw_room, teacher))

            has_5xx = any(
                (item[0] == "PAIR" and is_fifth_floor(format_room(item[3])))
                or (item[0] == "EXAM" and bool(re.search(r"(?:каб\.?|к\.)\s*5\d{2}", item[3], re.I)))
                for item in raw_lessons
            )
            campus = "VEDENEEVA" if has_5xx else "BULVAR"

            lessons = []
            for item in raw_lessons:
                if item[0] == "EXAM":
                    _, s_slot, e_slot, text = item
                    lessons.append(parse_exam_block(text, s_slot, e_slot, campus, d_obj.weekday()))
                else:
                    _, slot_num, subj, raw_room, teacher = item
                    dist = is_distant_room(raw_room)
                    room_str = "Дистант" if dist else (format_room(raw_room) or "ауд. уточн.")
                    h1s, h1e, h2s, h2e = get_bell_slot(campus, d_obj.weekday(), slot_num)
                    lessons.append({
                        "slot": slot_num,
                        "title": subj,
                        "room": room_str,
                        "teacher": teacher,
                        "start": h1s,
                        "end": h2e,
                        "h1_start": h1s,
                        "h1_end": h1e,
                        "h2_start": h2s,
                        "h2_end": h2e,
                        "is_distant": dist,
                        "is_exam": False,
                    })

            iso_key = d_obj.isoformat()
            result[g_name][iso_key] = {
                "date_label": format_date_label(d_obj),
                "campus": campus,
                "is_day_distant": bool(lessons) and all(l["is_distant"] for l in lessons),
                "lessons": lessons,
            }
    return result


def apply_overrides(schedule_map: dict, overrides_data: dict):
    ov_groups = overrides_data.get("overrides", {})
    if not isinstance(ov_groups, dict):
        return
    for g_name, days_ov in ov_groups.items():
        if not isinstance(days_ov, dict):
            continue
        schedule_map.setdefault(g_name, {})
        for iso_key, day_patch in days_ov.items():
            if not isinstance(day_patch, dict):
                continue
            try:
                d_obj = date.fromisoformat(iso_key)
            except ValueError:
                continue

            base_day = schedule_map[g_name].get(iso_key, {
                "date_label": format_date_label(d_obj),
                "campus": "BULVAR",
                "is_day_distant": False,
                "lessons": [],
            })
            campus = day_patch.get("campus", base_day["campus"])
            if campus not in ("BULVAR", "VEDENEEVA"):
                campus = "BULVAR"

            raw_lessons = day_patch.get("lessons", base_day["lessons"])
            normalized = []
            for item in raw_lessons:
                slot_num = int(item.get("slot", 1))
                dist = bool(item.get("is_distant", False))
                is_exam = bool(item.get("is_exam", False))
                h1s, h1e, h2s, h2e = get_bell_slot(campus, d_obj.weekday(), slot_num)
                start_t = item.get("start") or h1s
                end_t = item.get("end") or h2e
                room_raw = item.get("room", "")
                room_str = "Дистант" if dist else (format_room(room_raw) or "ауд. уточн.")
                normalized.append({
                    "slot": slot_num,
                    "title": str(item.get("title", "")).strip(),
                    "room": room_str,
                    "teacher": str(item.get("teacher", "")).strip(),
                    "start": start_t,
                    "end": end_t,
                    "h1_start": item.get("h1_start") or (start_t if is_exam else h1s),
                    "h1_end": item.get("h1_end") or (end_t if is_exam else h1e),
                    "h2_start": item.get("h2_start") or (start_t if is_exam else h2s),
                    "h2_end": item.get("h2_end") or (end_t if is_exam else h2e),
                    "is_distant": dist,
                    "is_exam": is_exam,
                })
            normalized.sort(key=lambda x: (x["slot"], x["start"]))
            is_day_dist = day_patch.get(
                "is_day_distant",
                bool(normalized) and all(l["is_distant"] for l in normalized),
            )
            schedule_map[g_name][iso_key] = {
                "date_label": format_date_label(d_obj),
                "campus": campus,
                "is_day_distant": bool(is_day_dist),
                "lessons": normalized,
            }


def main():
    os.makedirs("public", exist_ok=True)
    xls_files = sorted(glob.glob(os.path.join("schedules", "*.xls")), key=get_file_sort_key)

    merged = {}
    parsed_files = []
    for path in xls_files:
        print(f"Parsing: {path}")
        data = parse_xls_file(path)
        for g_name, days in data.items():
            merged.setdefault(g_name, {}).update(days)
        parsed_files.append(os.path.basename(path))

    overrides_data = {"updated_at": "", "announcement": "", "overrides": {}}
    if os.path.exists("overrides.json"):
        with open("overrides.json", "r", encoding="utf-8") as f:
            overrides_data = json.load(f)

    apply_overrides(merged, overrides_data)

    all_dates = sorted({iso for days in merged.values() for iso in days.keys()})
    keep_dates = set(all_dates[-21:]) if len(all_dates) > 21 else set(all_dates)
    clean_schedule = {}
    for g_name in sorted(merged.keys()):
        clean_schedule[g_name] = {
            iso: merged[g_name][iso]
            for iso in sorted(merged[g_name].keys())
            if iso in keep_dates
        }

    now_perm = datetime.now(PERM_TZ)
    updated_at = now_perm.isoformat(timespec="seconds")
    updated_label = now_perm.strftime("%d.%m %H:%M")
    groups_sorted = sorted(clean_schedule.keys())
    dates_sorted = sorted(keep_dates)
    announcement = str(overrides_data.get("announcement", "")).strip()

    raw_push = overrides_data.get("push")
    push_payload = None
    if isinstance(raw_push, dict):
        p_id = str(raw_push.get("id", "")).strip()
        p_body = str(raw_push.get("body", "")).strip()
        if p_id and p_body:
            push_payload = {
                "id": p_id,
                "title": str(raw_push.get("title", "")).strip() or "ЭПОС Виджет",
                "body": p_body,
                "group": str(raw_push.get("group", "ALL")).strip() or "ALL",
                "target_id": str(raw_push.get("target_id", "")).strip(),
            }

    raw_rewards = overrides_data.get("rewards")
    rewards_payload = {}
    if isinstance(raw_rewards, dict):
        for r_target, r_list in raw_rewards.items():
            clean_target = str(r_target).strip()
            if not clean_target or not isinstance(r_list, list):
                continue
            cleaned_items = []
            for item in r_list:
                if not isinstance(item, dict):
                    continue
                rid = str(item.get("id", "")).strip()
                rorn = str(item.get("ornament", "")).strip()
                if rid and rorn:
                    cleaned_items.append({
                        "id": rid,
                        "ornament": rorn,
                        "note": str(item.get("note", "")).strip(),
                    })
            if cleaned_items:
                rewards_payload[clean_target] = cleaned_items

    event_bridge_url = str(overrides_data.get("event_bridge_url", "")).strip()

    schedule_payload = {
        "version": 1,
        "updated_at": updated_at,
        "updated_label": updated_label,
        "announcement": announcement,
        "push": push_payload,
        "rewards": rewards_payload,
        "event_bridge_url": event_bridge_url,
        "groups": groups_sorted,
        "dates": dates_sorted,
        "schedule": clean_schedule,
    }

    meta_payload = {
        "version": 1,
        "updated_at": updated_at,
        "updated_label": updated_label,
        "announcement": announcement,
        "push": push_payload,
        "rewards_targets_count": len(rewards_payload),
        "event_bridge_url": event_bridge_url,
        "groups_count": len(groups_sorted),
        "groups": groups_sorted,
        "dates": dates_sorted,
        "source_files": parsed_files,
    }

    with open(os.path.join("public", "schedule.json"), "w", encoding="utf-8") as f:
        json.dump(schedule_payload, f, ensure_ascii=False, separators=(",", ":"))

    with open(os.path.join("public", "meta.json"), "w", encoding="utf-8") as f:
        json.dump(meta_payload, f, ensure_ascii=False, indent=2)

    with open(os.path.join("public", "overrides.json"), "w", encoding="utf-8") as f:
        json.dump(overrides_data, f, ensure_ascii=False, indent=2)

    dates_range = f"{dates_sorted[0]} — {dates_sorted[-1]}" if dates_sorted else "нет данных"
    files_html = "".join(f"<li>{html.escape(fn)}</li>" for fn in parsed_files) or "<li>Файлы .xls ещё не загружены</li>"
    index_html = f"""<!doctype html>
<html lang="ru">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width,initial-scale=1">
  <title>ЭПОС Виджет — Сервер расписания</title>
  <style>
    body {{ font-family: system-ui, -apple-system, sans-serif; background: #0f131a; color: #eef2f8; max-width: 680px; margin: 40px auto; padding: 0 18px; line-height: 1.5; }}
    .card {{ background: #181e29; border: 1px solid #283244; border-radius: 18px; padding: 20px; margin-bottom: 16px; }}
    h1 {{ margin: 0 0 6px; font-size: 22px; }}
    .muted {{ color: #9aa7bd; font-size: 14px; }}
    a {{ color: #7cb8f7; text-decoration: none; }}
    a:hover {{ text-decoration: underline; }}
  </style>
</head>
<body>
  <div class="card">
    <h1>ЭПОС Виджет — Сервер расписания</h1>
    <div class="muted">Обновлено (Пермь): <b>{html.escape(updated_label)}</b></div>
  </div>
  <div class="card">
    <div>Групп: <b>{len(groups_sorted)}</b></div>
    <div>Даты: <b>{html.escape(dates_range)}</b></div>
    <p><a href="./schedule.json">schedule.json</a> · <a href="./meta.json">meta.json</a> · <a href="./overrides.json">overrides.json</a></p>
  </div>
  <div class="card">
    <div><b>Исходные файлы:</b></div>
    <ul>{files_html}</ul>
  </div>
</body>
</html>
"""
    with open(os.path.join("public", "index.html"), "w", encoding="utf-8") as f:
        f.write(index_html)

    print(f"Done! Groups: {len(groups_sorted)}, dates: {len(dates_sorted)}, files: {len(parsed_files)}")


if __name__ == "__main__":
    main()