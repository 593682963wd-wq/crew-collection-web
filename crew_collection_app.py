from __future__ import annotations

import datetime as dt
import io
import json
import os
import re
import shutil
import socket
import sqlite3
import sys
import tempfile
import zipfile
from pathlib import Path
from typing import Any

from flask import Flask, redirect, render_template, request, send_file, url_for
from openpyxl import Workbook, load_workbook
from werkzeug.middleware.proxy_fix import ProxyFix


APP_NAME = "空勤组环收集"


def _resource_base_dir() -> Path:
    return Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent))


def _runtime_base_dir() -> Path:
    configured = (
        os.environ.get("CREW_RUNTIME_DIR")
        or os.environ.get("RAILWAY_VOLUME_MOUNT_PATH")
        or ""
    ).strip()
    if configured:
        path = Path(configured).expanduser()
        path.mkdir(parents=True, exist_ok=True)
        return path
    if getattr(sys, "frozen", False):
        path = Path.home() / "Library" / "Application Support" / APP_NAME
        path.mkdir(parents=True, exist_ok=True)
        return path
    return Path(__file__).resolve().parent


BASE_DIR = Path(__file__).resolve().parent
RESOURCE_DIR = _resource_base_dir()
RUNTIME_DIR = _runtime_base_dir()
DB_PATH = RUNTIME_DIR / "crew_collection.db"
SEEDED_DB_PATH = RESOURCE_DIR / "crew_collection.db"
DEFAULT_PLAN_PATH = Path("/Users/amanda/Desktop/S26.xlsx")
app = Flask(
    __name__,
    template_folder=str(RESOURCE_DIR / "templates"),
    static_folder=str(RESOURCE_DIR / "static"),
)
app.wsgi_app = ProxyFix(app.wsgi_app, x_proto=1, x_host=1)  # type: ignore[assignment]
DEPARTMENTS = ("飞行部", "客舱服务部", "保卫部")
DEPT_COLORS = {
    "飞行部": "#2563eb",
    "客舱服务部": "#f97316",
    "保卫部": "#16a34a",
}
DEPT_CODE_TO_NAME = {
    "pilot": "飞行部",
    "cabin": "客舱服务部",
    "security": "保卫部",
}
DEPT_NAME_TO_CODE = {v: k for k, v in DEPT_CODE_TO_NAME.items()}
S26_COL_LETTERS = [chr(code) for code in range(ord("A"), ord("X") + 1)]
WEEKDAY_DIGITS = "1234567"
SELECTED_WEEK_OFFSET = 1_000_000
REMAIN_WEEK_OFFSET = 2_000_000
TRAVEL_MINUTES = {
    "昆明": 25,
    "版纳": 30,
    "长沙": 50,
    "青岛": 50,
    "南京": 20,
    "无锡": 30,
    "保山": 30,
    "南昌": 50,
    "深圳": 30,
    "成都天府": 40,
    "海拉尔": 40,
}
SIGNIN_RULES = {
    "客舱服务部": {"base": 60, "prep": 25},
    "保卫部": {"base": 60, "prep": 15},
    "飞行部": {"base": 60, "prep": 15},
}
DUTY_LIMIT_RULES = {
    "客舱服务部": {"base_hours": 14},
    "保卫部": {"base_hours": 14},
    "飞行部": None,
}
XINJIANG_KEYWORDS = {
    "乌鲁木齐",
    "喀什",
    "和田",
    "阿克苏",
    "库尔勒",
    "伊宁",
    "塔城",
    "阿勒泰",
    "克拉玛依",
    "哈密",
    "吐鲁番",
    "石河子",
    "图木舒克",
    "博乐",
    "库车",
    "且末",
    "富蕴",
    "那拉提",
}
INTERNATIONAL_KEYWORDS = {
    "首尔",
    "东京",
    "大阪",
    "名古屋",
    "福冈",
    "曼谷",
    "普吉",
    "清迈",
    "新加坡",
    "吉隆坡",
    "槟城",
    "雅加达",
    "巴厘",
    "胡志明",
    "河内",
    "岘港",
    "芽庄",
    "金边",
    "暹粒",
    "万象",
    "仰光",
    "加德满都",
    "迪拜",
    "多哈",
    "阿布扎比",
    "利雅得",
    "莫斯科",
    "符拉迪沃斯托克",
    "海参崴",
    "伦敦",
    "巴黎",
    "法兰克福",
    "阿姆斯特丹",
    "罗马",
    "米兰",
    "马德里",
    "巴塞罗那",
    "伊斯坦布尔",
    "悉尼",
    "墨尔本",
    "奥克兰",
    "温哥华",
    "多伦多",
    "纽约",
    "洛杉矶",
    "旧金山",
    "西雅图",
    "温哥华",
    "台北",
    "高雄",
    "香港",
    "澳门",
}


def _connect() -> sqlite3.Connection:
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    return conn


def _ensure_runtime_db() -> None:
    if DB_PATH.exists():
        return
    DB_PATH.parent.mkdir(parents=True, exist_ok=True)
    if SEEDED_DB_PATH.exists():
        shutil.copy2(SEEDED_DB_PATH, DB_PATH)


def _init_db() -> None:
    with _connect() as conn:
        conn.executescript(
            """
            CREATE TABLE IF NOT EXISTS plans (
                name TEXT PRIMARY KEY,
                source_file TEXT NOT NULL,
                loaded_at TEXT NOT NULL
            );

            CREATE TABLE IF NOT EXISTS flights (
                plan_name TEXT NOT NULL,
                group_no INTEGER NOT NULL,
                leg_no INTEGER NOT NULL,
                excel_row INTEGER NOT NULL,
                flight_no TEXT,
                overnight TEXT,
                route TEXT,
                dep_station TEXT,
                dep_time TEXT,
                arr_time TEXT,
                arr_station TEXT,
                raw_values TEXT,
                station_options TEXT NOT NULL,
                PRIMARY KEY (plan_name, excel_row)
            );

            CREATE TABLE IF NOT EXISTS group_entries (
                plan_name TEXT NOT NULL,
                department TEXT NOT NULL,
                group_no INTEGER NOT NULL,
                station TEXT,
                station_token TEXT,
                config_json TEXT,
                note TEXT,
                submitter TEXT,
                updated_at TEXT NOT NULL,
                PRIMARY KEY (plan_name, department, group_no)
            );

            CREATE TABLE IF NOT EXISTS bottom_rows (
                plan_name TEXT NOT NULL,
                department TEXT NOT NULL,
                excel_row INTEGER NOT NULL,
                bucket_no INTEGER NOT NULL DEFAULT 1,
                updated_at TEXT NOT NULL,
                PRIMARY KEY (plan_name, department, excel_row)
            );

            CREATE TABLE IF NOT EXISTS week_splits (
                plan_name TEXT NOT NULL,
                department TEXT NOT NULL,
                group_no INTEGER NOT NULL,
                weekdays TEXT NOT NULL,
                updated_at TEXT NOT NULL,
                PRIMARY KEY (plan_name, department, group_no)
            );

            CREATE TABLE IF NOT EXISTS meta (
                key TEXT PRIMARY KEY,
                value TEXT NOT NULL
            );
            """
        )


def _migrate_db() -> None:
    # Backward-compatible schema upgrade: existing DBs may miss station_token.
    with _connect() as conn:
        cols = {
            row["name"]
            for row in conn.execute("PRAGMA table_info(group_entries)").fetchall()
        }
        if "station_token" not in cols:
            try:
                conn.execute("ALTER TABLE group_entries ADD COLUMN station_token TEXT")
            except sqlite3.OperationalError as exc:
                if "duplicate column name" not in str(exc):
                    raise
        if "config_json" not in cols:
            try:
                conn.execute("ALTER TABLE group_entries ADD COLUMN config_json TEXT")
            except sqlite3.OperationalError as exc:
                if "duplicate column name" not in str(exc):
                    raise
        flight_cols = {
            row["name"]
            for row in conn.execute("PRAGMA table_info(flights)").fetchall()
        }
        if "raw_values" not in flight_cols:
            try:
                conn.execute("ALTER TABLE flights ADD COLUMN raw_values TEXT")
            except sqlite3.OperationalError as exc:
                if "duplicate column name" not in str(exc):
                    raise
        bottom_cols = {
            row["name"]
            for row in conn.execute("PRAGMA table_info(bottom_rows)").fetchall()
        }
        if bottom_cols and "bucket_no" not in bottom_cols:
            try:
                conn.execute(
                    "ALTER TABLE bottom_rows ADD COLUMN bucket_no INTEGER NOT NULL DEFAULT 1"
                )
            except sqlite3.OperationalError as exc:
                if "duplicate column name" not in str(exc):
                    raise


def _to_text(value: Any) -> str:
    if value is None:
        return ""
    return str(value).strip()


def _format_time(value: Any) -> str:
    if value is None or value == "":
        return ""
    if isinstance(value, dt.datetime):
        return value.strftime("%H:%M")
    if isinstance(value, dt.time):
        return value.strftime("%H:%M")
    if isinstance(value, (float, int)):
        number = float(value)
        if 0 <= number < 1:
            total_minutes = int(round(number * 24 * 60))
            hh = (total_minutes // 60) % 24
            mm = total_minutes % 60
            return f"{hh:02d}:{mm:02d}"
        text = str(int(number)).zfill(4)
        return f"{text[-4:-2]}:{text[-2:]}"
    text = _to_text(value)
    digits = "".join(ch for ch in text if ch.isdigit())
    if len(digits) == 3:
        digits = f"0{digits}"
    if len(digits) >= 4:
        return f"{digits[:2]}:{digits[2:4]}"
    return text


def _format_plan_time_text(value: Any) -> str:
    text = _to_text(value)
    if not text:
        return ""
    if ":" in text:
        parts = text.split(":")
        if len(parts) == 2 and parts[0].isdigit() and parts[1].isdigit():
            return f"{int(parts[0])}:{int(parts[1]):02d}"
        return text
    digits = "".join(ch for ch in text if ch.isdigit())
    if len(digits) == 3:
        digits = f"0{digits}"
    if len(digits) >= 4:
        hh = int(digits[:2])
        mm = int(digits[2:4])
        if 0 <= hh <= 23 and 0 <= mm <= 59:
            return f"{hh}:{mm:02d}"
    return text


def _parse_route_points(route: str) -> list[str]:
    if not route:
        return []
    parts = re.split(r"[-—－–→>]+", route)
    seen: dict[str, None] = {}
    for part in parts:
        station = part.strip()
        if station:
            seen[station] = None
    return list(seen.keys())


def _station_options(dep: str, arr: str, route: str, overnight: str) -> list[str]:
    ordered: dict[str, None] = {}
    for item in [dep, *_parse_route_points(route), arr, overnight]:
        item = item.strip()
        if item:
            ordered[item] = None
    return list(ordered.keys())


def _parse_flights(excel_path: Path) -> list[dict[str, Any]]:
    wb = load_workbook(excel_path, data_only=True)
    ws = wb[wb.sheetnames[0]]

    flights: list[dict[str, Any]] = []
    group_no = 0
    leg_no = 0
    in_group = False

    for row_idx in range(3, ws.max_row + 1):
        flight_no = _to_text(ws.cell(row_idx, 1).value)
        overnight = _to_text(ws.cell(row_idx, 3).value)
        route = _to_text(ws.cell(row_idx, 4).value)
        dep_station = _to_text(ws.cell(row_idx, 12).value)
        dep_time = _format_time(ws.cell(row_idx, 13).value)
        arr_time = _format_time(ws.cell(row_idx, 14).value)
        arr_station = _to_text(ws.cell(row_idx, 15).value)
        row_values = [_to_text(ws.cell(row_idx, c).value) for c in range(1, 25)]

        has_data = any([flight_no, route, dep_station, dep_time, arr_time, arr_station])
        if not has_data:
            in_group = False
            continue

        if not in_group:
            group_no += 1
            leg_no = 1
            in_group = True
        else:
            leg_no += 1

        options = _station_options(dep_station, arr_station, route, overnight)
        selectable_cells: list[dict[str, str]] = []
        for col_idx in (12, 15, 18):  # L, O, R
            station_name = _to_text(ws.cell(row_idx, col_idx).value)
            if not station_name:
                continue
            col_letter = S26_COL_LETTERS[col_idx - 1]
            selectable_cells.append(
                {
                    "name": station_name,
                    "col_letter": col_letter,
                    "token": f"R{row_idx}C{col_letter}",
                }
            )
        flights.append(
            {
                "group_no": group_no,
                "leg_no": leg_no,
                "excel_row": row_idx,
                "flight_no": flight_no,
                "overnight": overnight,
                "route": route,
                "dep_station": dep_station,
                "dep_time": dep_time,
                "arr_time": arr_time,
                "arr_station": arr_station,
                "station_options": options,
                "row_values": row_values,
                "selectable_cells": selectable_cells,
            }
        )

    return flights


def _save_plan(excel_path: Path, plan_name: str) -> tuple[int, int]:
    flights = _parse_flights(excel_path)
    if not flights:
        raise ValueError("未识别到可用航班数据，请检查Excel格式是否与S26一致。")

    now = dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    with _connect() as conn:
        conn.execute(
            """
            INSERT INTO plans (name, source_file, loaded_at)
            VALUES (?, ?, ?)
            ON CONFLICT(name) DO UPDATE SET
              source_file = excluded.source_file,
              loaded_at = excluded.loaded_at
            """,
            (plan_name, str(excel_path), now),
        )
        conn.execute("DELETE FROM flights WHERE plan_name = ?", (plan_name,))
        conn.execute("DELETE FROM group_entries WHERE plan_name = ?", (plan_name,))
        conn.execute("DELETE FROM bottom_rows WHERE plan_name = ?", (plan_name,))
        conn.execute("DELETE FROM week_splits WHERE plan_name = ?", (plan_name,))
        conn.executemany(
            """
            INSERT INTO flights (
                plan_name, group_no, leg_no, excel_row, flight_no, overnight, route,
                dep_station, dep_time, arr_time, arr_station, raw_values, station_options
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            [
                (
                    plan_name,
                    item["group_no"],
                    item["leg_no"],
                    item["excel_row"],
                    item["flight_no"],
                    item["overnight"],
                    item["route"],
                    item["dep_station"],
                    item["dep_time"],
                    item["arr_time"],
                    item["arr_station"],
                    json.dumps(item["row_values"], ensure_ascii=False),
                    json.dumps(item["station_options"], ensure_ascii=False),
                )
                for item in flights
            ],
        )
        conn.execute(
            """
            INSERT INTO meta (key, value) VALUES ('active_plan', ?)
            ON CONFLICT(key) DO UPDATE SET value = excluded.value
            """,
            (plan_name,),
        )

    group_count = len({item["group_no"] for item in flights})
    return len(flights), group_count


def _active_plan(conn: sqlite3.Connection) -> str | None:
    row = conn.execute("SELECT value FROM meta WHERE key = 'active_plan'").fetchone()
    if row and row["value"]:
        return row["value"]
    row = conn.execute("SELECT name FROM plans ORDER BY loaded_at DESC LIMIT 1").fetchone()
    return row["name"] if row else None


def _meta_get(conn: sqlite3.Connection, key: str) -> str | None:
    row = conn.execute("SELECT value FROM meta WHERE key = ?", (key,)).fetchone()
    if not row:
        return None
    return (row["value"] or "").strip() or None


def _meta_set(conn: sqlite3.Connection, key: str, value: str) -> None:
    conn.execute(
        """
        INSERT INTO meta (key, value) VALUES (?, ?)
        ON CONFLICT(key) DO UPDATE SET value = excluded.value
        """,
        (key, value.strip()),
    )


def _list_plans(conn: sqlite3.Connection) -> list[sqlite3.Row]:
    return conn.execute(
        """
        SELECT
            p.name,
            p.source_file,
            p.loaded_at,
            COALESCE(f.flight_count, 0) AS flight_count,
            COALESCE(f.group_count, 0) AS group_count
        FROM plans p
        LEFT JOIN (
            SELECT
                plan_name,
                COUNT(*) AS flight_count,
                COUNT(DISTINCT group_no) AS group_count
            FROM flights
            GROUP BY plan_name
        ) f ON p.name = f.plan_name
        ORDER BY p.loaded_at DESC
        """
    ).fetchall()


def _fetch_flights(conn: sqlite3.Connection, plan_name: str) -> list[dict[str, Any]]:
    rows = conn.execute(
        """
        SELECT *
        FROM flights
        WHERE plan_name = ?
        ORDER BY group_no, leg_no
        """,
        (plan_name,),
    ).fetchall()
    flights: list[dict[str, Any]] = []
    for row in rows:
        item = dict(row)
        item["station_options"] = json.loads(item["station_options"] or "[]")
        if item.get("raw_values"):
            try:
                item["row_values"] = json.loads(item["raw_values"])
            except Exception:
                item["row_values"] = []
        else:
            # Backward compatibility for old data before raw_values existed.
            row_values = [""] * 24
            row_values[0] = item.get("flight_no", "") or ""
            row_values[2] = item.get("overnight", "") or ""
            row_values[3] = item.get("route", "") or ""
            row_values[11] = item.get("dep_station", "") or ""
            row_values[12] = item.get("dep_time", "") or ""
            row_values[13] = item.get("arr_time", "") or ""
            row_values[14] = item.get("arr_station", "") or ""
            item["row_values"] = row_values
        selectable_cells: list[dict[str, str]] = []
        for col_idx in (12, 15, 18):
            if col_idx - 1 >= len(item["row_values"]):
                continue
            station_name = _to_text(item["row_values"][col_idx - 1])
            if not station_name:
                continue
            col_letter = S26_COL_LETTERS[col_idx - 1]
            selectable_cells.append(
                {
                    "name": station_name,
                    "col_letter": col_letter,
                    "token": f"R{item['excel_row']}C{col_letter}",
                }
            )
        item["selectable_cells"] = selectable_cells
        flights.append(item)
    return flights


def _grouped_flights(flights: list[dict[str, Any]]) -> list[dict[str, Any]]:
    groups: dict[int, dict[str, Any]] = {}
    for flight in flights:
        gno = int(flight["group_no"])
        if gno not in groups:
            groups[gno] = {
                "group_no": gno,
                "flights": [],
                "group_stations": [],
                "route_lines": [],
                "table_rows": [],
                "token_to_station": {},
            }
        groups[gno]["flights"].append(flight)

        line = flight["route"] or f"{flight['dep_station']}-{flight['arr_station']}"
        groups[gno]["route_lines"].append(line)
        groups[gno]["table_rows"].append(
            {
                "excel_row": int(flight["excel_row"]),
                "row_values": flight.get("row_values", []),
                "display_values": [
                    (
                        _format_plan_time_text(v)
                        if idx in (12, 13, 15, 16)
                        else _to_text(v)
                    )
                    for idx, v in enumerate(flight.get("row_values", []))
                ],
                "selectable_cells": flight.get("selectable_cells", []),
                "selectable_by_col": {
                    c.get("col_letter", ""): c for c in flight.get("selectable_cells", [])
                },
            }
        )
        for cell in flight.get("selectable_cells", []):
            token = cell.get("token", "").strip()
            name = cell.get("name", "").strip()
            if token and name:
                groups[gno]["token_to_station"][token] = name

        for station in flight["station_options"]:
            if station not in groups[gno]["group_stations"]:
                groups[gno]["group_stations"].append(station)

    sorted_groups = [groups[k] for k in sorted(groups)]
    for g in sorted_groups:
        g["route_block"] = "\n".join(g["route_lines"])
        visible_col_indexes: list[int] = []
        for idx in range(24):
            has_value = any(
                idx < len(row.get("row_values", []))
                and _to_text(row.get("row_values", [])[idx]) != ""
                for row in g["table_rows"]
            )
            if has_value:
                visible_col_indexes.append(idx)
        g["visible_col_indexes"] = visible_col_indexes
    return sorted_groups


def _fetch_group_entries(
    conn: sqlite3.Connection, plan_name: str, department: str | None = None
) -> list[sqlite3.Row]:
    if department:
        return conn.execute(
            """
            SELECT *
            FROM group_entries
            WHERE plan_name = ? AND department = ?
            """,
            (plan_name, department),
        ).fetchall()
    return conn.execute(
        "SELECT * FROM group_entries WHERE plan_name = ?",
        (plan_name,),
    ).fetchall()


def _fetch_bottom_rows(
    conn: sqlite3.Connection, plan_name: str, department: str | None = None
) -> list[sqlite3.Row]:
    if department:
        return conn.execute(
            """
            SELECT *
            FROM bottom_rows
            WHERE plan_name = ? AND department = ?
            ORDER BY bucket_no, excel_row
            """,
            (plan_name, department),
        ).fetchall()
    return conn.execute(
        """
        SELECT *
        FROM bottom_rows
        WHERE plan_name = ?
        ORDER BY department, bucket_no, excel_row
        """,
        (plan_name,),
    ).fetchall()


def _parse_int_list(raw: str) -> list[int]:
    text = (raw or "").strip()
    if not text:
        return []
    out: list[int] = []
    for part in text.split(","):
        token = part.strip()
        if token.isdigit():
            number = int(token)
            if number not in out:
                out.append(number)
    return out


def _parse_bottom_assignments(raw: str) -> dict[int, int]:
    text = (raw or "").strip()
    if not text:
        return {}
    out: dict[int, int] = {}
    for part in text.split(","):
        item = part.strip()
        if not item or ":" not in item:
            continue
        left, right = item.split(":", 1)
        if left.strip().isdigit() and right.strip().isdigit():
            excel_row = int(left.strip())
            bucket_no = int(right.strip())
            if bucket_no > 0:
                out[excel_row] = bucket_no
    return out


def _encode_bottom_assignments(assignments: dict[int, int]) -> str:
    pairs = [f"{excel_row}:{bucket}" for excel_row, bucket in sorted(assignments.items()) if bucket > 0]
    return ",".join(pairs)


def _normalize_weekdays(raw: str) -> str:
    text = "".join(ch for ch in _to_text(raw) if ch in WEEKDAY_DIGITS)
    seen: dict[str, None] = {}
    for ch in text:
        seen[ch] = None
    return "".join(ch for ch in WEEKDAY_DIGITS if ch in seen)


def _safe_int(raw: Any, default: int = 0) -> int:
    text = _to_text(raw)
    if not text:
        return default
    try:
        return int(float(text))
    except Exception:
        return default


def _parse_duration_input_to_minutes(raw: Any) -> int | None:
    text = _to_text(raw)
    if not text:
        return None
    if ":" in text:
        left, right = text.split(":", 1)
        if left.strip().isdigit() and right.strip().isdigit():
            return int(left.strip()) * 60 + int(right.strip())
        return None
    if re.fullmatch(r"\d+(\.\d+)?", text):
        value = float(text)
        return int(round(value * 60))
    return None


def _default_group_config() -> dict[str, str]:
    return {
        "aircraft_type": "",
        "extra_people": "0",
    }


def _normalize_group_config(raw: dict[str, Any] | None) -> dict[str, str]:
    config = _default_group_config()
    if not raw:
        return config
    for key in config:
        config[key] = _to_text(raw.get(key, config[key]))
    if config["aircraft_type"] not in {"", "A319", "A320", "A321"}:
        config["aircraft_type"] = ""
    config["extra_people"] = str(max(0, _safe_int(config["extra_people"], 0)))
    return config


def _config_has_values(config: dict[str, str]) -> bool:
    for key, value in config.items():
        if key == "extra_people":
            if _safe_int(value, 0) != 0:
                return True
        elif _to_text(value):
            return True
    return False


def _group_text_blob(group: dict[str, Any]) -> str:
    parts: list[str] = []
    for flight in group.get("flights", []):
        for key in ("route", "dep_station", "arr_station", "overnight"):
            value = _to_text(flight.get(key, ""))
            if value:
                parts.append(value)
        raw_values = flight.get("raw_values")
        if isinstance(raw_values, str) and raw_values:
            parts.append(raw_values)
    return " ".join(parts)


def _is_international_group(group: dict[str, Any]) -> bool:
    blob = _group_text_blob(group)
    return any(keyword in blob for keyword in INTERNATIONAL_KEYWORDS)


def _is_xinjiang_group(group: dict[str, Any]) -> bool:
    blob = _group_text_blob(group)
    return any(keyword in blob for keyword in XINJIANG_KEYWORDS)


def _suggest_group_config(department: str, group: dict[str, Any]) -> dict[str, str]:
    config = _default_group_config()
    if department == "客舱服务部":
        config["aircraft_type"] = "A320"
        config["extra_people"] = "0"
        return config
    if department == "保卫部":
        config["extra_people"] = "1" if (_is_international_group(group) or _is_xinjiang_group(group)) else "0"
        return config
    return config


def _week_text_from_row_values(row_values: list[Any]) -> str:
    days: list[str] = []
    for idx in range(4, 11):
        if idx < len(row_values):
            value = _to_text(row_values[idx]).replace(" ", "")
            if value:
                days.append(value)
    return _normalize_weekdays("".join(days))


def _fetch_week_splits(
    conn: sqlite3.Connection, plan_name: str, department: str | None = None
) -> list[sqlite3.Row]:
    if department:
        return conn.execute(
            """
            SELECT *
            FROM week_splits
            WHERE plan_name = ? AND department = ?
            ORDER BY group_no
            """,
            (plan_name, department),
        ).fetchall()
    return conn.execute(
        """
        SELECT *
        FROM week_splits
        WHERE plan_name = ?
        ORDER BY department, group_no
        """,
        (plan_name,),
    ).fetchall()


def _display_groups_for_department(
    flights: list[dict[str, Any]], bottom_assignments: dict[int, int]
) -> tuple[list[dict[str, Any]], dict[int, int], dict[int, int]]:
    all_group_nos = [int(item["group_no"]) for item in flights]
    bottom_group_start = max(all_group_nos) if all_group_nos else 0
    valid_rows = {int(item["excel_row"]) for item in flights}
    filtered_assignments = {
        row: bucket for row, bucket in bottom_assignments.items() if row in valid_rows and bucket > 0
    }

    remaining_flights: list[dict[str, Any]] = []
    bottom_by_bucket: dict[int, list[dict[str, Any]]] = {}
    for item in flights:
        excel_row = int(item["excel_row"])
        bucket = filtered_assignments.get(excel_row)
        if bucket:
            bottom_by_bucket.setdefault(bucket, []).append(item)
        else:
            remaining_flights.append(item)

    groups = _grouped_flights(remaining_flights)
    for group in groups:
        group["is_bottom_group"] = False
        group["display_name"] = f"第 {group['group_no']} 架（连线组）"
        for row in group.get("table_rows", []):
            row["is_bottom_row"] = False

    bucket_to_group_no: dict[int, int] = {}
    for bucket in sorted(bottom_by_bucket):
        bucket_group_no = bottom_group_start + bucket
        bucket_to_group_no[bucket] = bucket_group_no
        virtual_flights: list[dict[str, Any]] = []
        for idx, item in enumerate(bottom_by_bucket[bucket], start=1):
            copied = dict(item)
            copied["group_no"] = bucket_group_no
            copied["leg_no"] = idx
            virtual_flights.append(copied)
        bottom_group = _grouped_flights(virtual_flights)[0]
        bottom_group["is_bottom_group"] = True
        bottom_group["bottom_bucket_no"] = bucket
        bottom_group["display_name"] = f"第 {bucket_group_no} 架（置底组{bucket}）"
        for row in bottom_group.get("table_rows", []):
            row["is_bottom_row"] = True
            row["bottom_bucket_no"] = bucket
        groups.append(bottom_group)

    return groups, filtered_assignments, bucket_to_group_no


def _display_group_no(base_group_no: int, split_kind: str) -> int:
    if split_kind == "selected":
        return SELECTED_WEEK_OFFSET + int(base_group_no)
    if split_kind == "remain":
        return REMAIN_WEEK_OFFSET + int(base_group_no)
    return int(base_group_no)


def _split_group_by_weekdays(
    group: dict[str, Any], selected_weekdays: str
) -> list[dict[str, Any]]:
    weekdays = _normalize_weekdays(selected_weekdays)
    base_group_no = int(group["group_no"])
    base_name = group.get("display_name") or f"第 {base_group_no} 架（连线组）"
    base_table_rows = group.get("table_rows", [])
    base_flights = group.get("flights", [])
    base_route_lines = group.get("route_lines", [])

    if not weekdays:
        plain_group = dict(group)
        plain_group["base_group_no"] = base_group_no
        plain_group["group_no"] = _display_group_no(base_group_no, "plain")
        plain_group["week_selected"] = ""
        plain_group["split_kind"] = "plain"
        plain_group["display_name"] = base_name
        return [plain_group]

    selected_set = set(weekdays)
    selected_rows: list[dict[str, Any]] = []
    remain_rows: list[dict[str, Any]] = []
    selected_routes: list[str] = []
    remain_routes: list[str] = []
    selected_flights: list[dict[str, Any]] = []
    remain_flights: list[dict[str, Any]] = []

    for idx, row in enumerate(base_table_rows):
        week_text = _week_text_from_row_values(row.get("row_values", []))
        selected_text = "".join(ch for ch in week_text if ch in selected_set)
        remain_text = "".join(ch for ch in week_text if ch not in selected_set)

        route_line = base_route_lines[idx] if idx < len(base_route_lines) else ""
        flight = base_flights[idx] if idx < len(base_flights) else None

        if selected_text:
            row_copy = dict(row)
            row_copy["week_display"] = selected_text
            selected_rows.append(row_copy)
            if route_line:
                selected_routes.append(route_line)
            if flight is not None:
                selected_flights.append(flight)
        if remain_text or not selected_text:
            row_copy = dict(row)
            row_copy["week_display"] = remain_text or week_text
            remain_rows.append(row_copy)
            if route_line:
                remain_routes.append(route_line)
            if flight is not None:
                remain_flights.append(flight)

    out: list[dict[str, Any]] = []
    if selected_rows:
        item = dict(group)
        item["base_group_no"] = base_group_no
        item["group_no"] = _display_group_no(base_group_no, "selected")
        item["split_kind"] = "selected"
        item["week_selected"] = weekdays
        item["display_name"] = f"{base_name} - 已选班期"
        item["table_rows"] = selected_rows
        item["route_lines"] = selected_routes
        item["route_block"] = "\n".join(selected_routes)
        item["flights"] = selected_flights
        out.append(item)
    if remain_rows:
        item = dict(group)
        item["base_group_no"] = base_group_no
        item["group_no"] = _display_group_no(base_group_no, "remain")
        item["split_kind"] = "remain"
        item["week_selected"] = weekdays
        item["display_name"] = f"{base_name} - 剩余班期"
        item["table_rows"] = remain_rows
        item["route_lines"] = remain_routes
        item["route_block"] = "\n".join(remain_routes)
        item["flights"] = remain_flights
        out.append(item)
    return out


def _apply_week_splits(
    groups: list[dict[str, Any]], week_selection_map: dict[int, str]
) -> list[dict[str, Any]]:
    out: list[dict[str, Any]] = []
    for group in groups:
        base_group_no = int(group["group_no"])
        week_text = _normalize_weekdays(week_selection_map.get(base_group_no, ""))
        out.extend(_split_group_by_weekdays(group, week_text))
    return out


def _build_union_bottom_groups(
    flights: list[dict[str, Any]], bottom_assignments_by_department: dict[str, dict[int, int]]
) -> list[dict[str, Any]]:
    union_assignments: dict[int, int] = {}
    for assignments in bottom_assignments_by_department.values():
        for excel_row, bucket in assignments.items():
            union_assignments[excel_row] = bucket
    if not union_assignments:
        return []
    groups, _, _ = _display_groups_for_department(flights, union_assignments)
    return [group for group in groups if group.get("is_bottom_group")]


def _department_display_groups(
    conn: sqlite3.Connection, plan_name: str, department: str, flights: list[dict[str, Any]]
) -> list[dict[str, Any]]:
    bottom_assignments = {
        int(row["excel_row"]): int(row["bucket_no"] or 1)
        for row in _fetch_bottom_rows(conn, plan_name, department)
    }
    week_selection_map = {
        int(row["group_no"]): _normalize_weekdays(row["weekdays"] or "")
        for row in _fetch_week_splits(conn, plan_name, department)
    }
    base_groups, _, _ = _display_groups_for_department(flights, bottom_assignments)
    return _apply_week_splits(base_groups, week_selection_map)


def _build_department_fill_state(
    conn: sqlite3.Connection, plan_name: str, department: str, flights: list[dict[str, Any]] | None = None
) -> dict[str, Any]:
    if flights is None:
        flights = _fetch_flights(conn, plan_name)
    bottom_assignments = {
        int(row["excel_row"]): int(row["bucket_no"] or 1)
        for row in _fetch_bottom_rows(conn, plan_name, department)
    }
    week_selection_map = {
        int(row["group_no"]): _normalize_weekdays(row["weekdays"] or "")
        for row in _fetch_week_splits(conn, plan_name, department)
    }
    base_groups, bottom_assignments, _ = _display_groups_for_department(flights, bottom_assignments)
    groups = _apply_week_splits(base_groups, week_selection_map)

    entries = _fetch_group_entries(conn, plan_name, department)
    entry_map = {
        int(row["group_no"]): {
            "station": row["station"] or "",
            "station_tokens": _parse_token_list(row["station_token"] or ""),
            "config": _normalize_group_config(
                (
                    json.loads(row["config_json"])
                    if row["config_json"]
                    else {}
                )
                if not isinstance(row["config_json"], bytes)
                else {}
            ),
            "note": row["note"] or "",
            "submitter": row["submitter"] or "",
            "updated_at": row["updated_at"] or "",
        }
        for row in entries
    }

    for group in groups:
        group_no = int(group["group_no"])
        entry = entry_map.get(group_no)
        if entry is None:
            entry = {
                "station": "",
                "station_tokens": [],
                "config": _suggest_group_config(department, group),
                "note": "",
                "submitter": "",
                "updated_at": "",
            }
            entry_map[group_no] = entry

        raw_tokens = entry.get("station_tokens", [])
        valid_tokens: list[str] = []
        for token in raw_tokens:
            if token in group.get("token_to_station", {}) and token not in valid_tokens:
                valid_tokens.append(token)
        station_names: list[str] = []
        for token in valid_tokens:
            station = _to_text(group.get("token_to_station", {}).get(token, ""))
            if station and station not in station_names:
                station_names.append(station)
        entry["station_tokens"] = valid_tokens
        entry["station"] = "、".join(station_names)
        normalized_config = _normalize_group_config(entry.get("config", {}))
        suggested_config = _suggest_group_config(department, group)
        if not _to_text(normalized_config.get("aircraft_type", "")) and _to_text(suggested_config.get("aircraft_type", "")):
            normalized_config["aircraft_type"] = suggested_config["aircraft_type"]
        if _safe_int(normalized_config.get("extra_people", "0"), 0) == 0 and _safe_int(suggested_config.get("extra_people", "0"), 0) > 0:
            normalized_config["extra_people"] = suggested_config["extra_people"]
        entry["config"] = normalized_config

        segments = _ring_segments_for_group(group, valid_tokens)
        group["selected_ring_lines"] = [s["line"] for s in segments]
        group["signin_text"] = _signin_text_for_segments(segments, department)
        group["duty_margin_text"] = _duty_margin_text_for_segments(
            segments, department, entry["config"]
        )
        group["summary_rows"] = _segment_summary_rows(
            segments, department, entry["config"]
        )
        group["summary_text"] = _summary_text_for_group(
            station_names, segments, department, entry["config"]
        )
        group["week_selected"] = _normalize_weekdays(
            week_selection_map.get(int(group.get("base_group_no", group_no)), "")
        )
        js_rows = []
        for row in group.get("table_rows", []):
            row_values = row.get("row_values", [])
            display_values = row.get("display_values", [])
            route_text = _to_text(row_values[3] if len(row_values) > 3 else "")
            points = _parse_route_points(route_text)
            if not points:
                dep = _to_text(row_values[11] if len(row_values) > 11 else "")
                arr = _to_text(row_values[14] if len(row_values) > 14 else "")
                points = [x for x in [dep, arr] if x]
            js_rows.append(
                {
                    "excel_row": int(row.get("excel_row", 0)),
                    "points": points,
                    "dep_station": _to_text(row_values[11] if len(row_values) > 11 else ""),
                    "dep_time": _to_text(display_values[12] if len(display_values) > 12 else ""),
                    "end_time": _row_leg_end_time(display_values),
                }
            )
        group["js_rows"] = js_rows

    return {
        "groups": groups,
        "entries": entry_map,
        "bottom_assignments": bottom_assignments,
        "week_selection_map": week_selection_map,
    }


def _display_group_sort_key(group: dict[str, Any]) -> tuple[int, int]:
    base_group_no = int(group.get("base_group_no", group.get("group_no", 0)))
    split_kind = group.get("split_kind", "plain")
    split_order = {"plain": 0, "selected": 1, "remain": 2}.get(split_kind, 9)
    return (base_group_no, split_order)


def _completion(
    conn: sqlite3.Connection, plan_name: str, total_groups: int
) -> dict[str, dict[str, int]]:
    rows = conn.execute(
        """
        SELECT department, COUNT(*) AS done_count
        FROM group_entries
        WHERE plan_name = ? AND TRIM(COALESCE(station, '')) <> ''
        GROUP BY department
        """,
        (plan_name,),
    ).fetchall()
    done_map = {row["department"]: int(row["done_count"]) for row in rows}
    bottom_rows = conn.execute(
        """
        SELECT department, COUNT(DISTINCT bucket_no) AS bucket_count
        FROM bottom_rows
        WHERE plan_name = ?
        GROUP BY department
        """,
        (plan_name,),
    ).fetchall()
    bottom_map = {
        row["department"]: int(row["bucket_count"]) for row in bottom_rows
    }
    return {
        dept: {"done": done_map.get(dept, 0), "total": total_groups + bottom_map.get(dept, 0)}
        for dept in DEPARTMENTS
    }


def _local_ip() -> str | None:
    try:
        s = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
        s.connect(("8.8.8.8", 80))
        ip = s.getsockname()[0]
        s.close()
        return ip
    except OSError:
        return None


def _normalize_base_url(raw: str) -> str:
    text = (raw or "").strip()
    if not text:
        return ""
    if not text.startswith(("http://", "https://")):
        text = f"https://{text}"
    return text.rstrip("/")


def _current_base_url() -> str:
    configured = _normalize_base_url(os.environ.get("PUBLIC_BASE_URL", ""))
    if configured:
        return configured
    return _normalize_base_url(request.url_root)


def _request_base_url() -> str:
    return _normalize_base_url(request.url_root)


def _lan_base_url() -> str:
    ip = _local_ip()
    if not ip:
        return ""
    port = int(os.environ.get("PORT", "5051"))
    return f"http://{ip}:{port}"


def _is_public_host(base_url: str) -> bool:
    text = (base_url or "").lower()
    if not text:
        return False
    return not any(
        marker in text
        for marker in (
            "127.0.0.1",
            "localhost",
            "192.168.",
            "10.",
            "172.16.",
            "172.17.",
            "172.18.",
            "172.19.",
            "172.2",
            "172.30.",
            "172.31.",
        )
    )


def _fill_path(plan_name: str, department: str, external: bool = False) -> str:
    code = DEPT_NAME_TO_CODE.get(department)
    if code:
        return url_for("fill_form_by_code", dept_code=code, plan=plan_name, _external=external)
    return url_for("fill_form", plan=plan_name, department=department, _external=external)


def _parse_token_list(raw: str) -> list[str]:
    text = (raw or "").strip()
    if not text:
        return []
    if text.startswith("["):
        try:
            values = json.loads(text)
            if isinstance(values, list):
                out: list[str] = []
                for item in values:
                    token = _to_text(item)
                    if token and token not in out:
                        out.append(token)
                return out
        except Exception:
            pass
    return [text]


def _ring_lines_for_group(group: dict[str, Any], selected_tokens: list[str]) -> list[str]:
    selected = {token for token in selected_tokens if token}
    rows = group.get("table_rows", [])
    token_to_station = group.get("token_to_station", {})
    lines: list[str] = []
    current: list[str] = []

    for row in rows:
        excel_row = int(row.get("excel_row", 0))
        row_values = row.get("row_values", [])
        route_text = _to_text(row_values[3] if len(row_values) > 3 else "")
        points = _parse_route_points(route_text)
        if not points:
            dep = _to_text(row_values[11] if len(row_values) > 11 else "")
            arr = _to_text(row_values[14] if len(row_values) > 14 else "")
            points = [x for x in [dep, arr] if x]
        if not points:
            continue

        token_l = f"R{excel_row}CL"
        if token_l in selected and current:
            if len(current) >= 2:
                lines.append("-".join(current))
            current = [points[0]]

        if not current:
            current = [points[0]]
        elif current[-1] != points[0]:
            current.append(points[0])

        for point in points[1:]:
            if current[-1] != point:
                current.append(point)

        for col in ("O", "R"):
            token = f"R{excel_row}C{col}"
            if token in selected:
                station = _to_text(token_to_station.get(token, ""))
                if station and current and current[-1] != station:
                    current.append(station)
                if len(current) >= 2:
                    lines.append("-".join(current))
                current = []
                break

    if len(current) >= 2:
        lines.append("-".join(current))

    return lines


def _parse_hhmm_to_minutes(text: str) -> int | None:
    t = _to_text(text)
    if not t:
        return None
    if ":" in t:
        parts = t.split(":")
        if len(parts) == 2 and parts[0].isdigit() and parts[1].isdigit():
            hh = int(parts[0])
            mm = int(parts[1])
            if 0 <= hh <= 23 and 0 <= mm <= 59:
                return hh * 60 + mm
            return None
    digits = "".join(ch for ch in t if ch.isdigit())
    if len(digits) == 3:
        digits = f"0{digits}"
    if len(digits) >= 4:
        hh = int(digits[:2])
        mm = int(digits[2:4])
        if 0 <= hh <= 23 and 0 <= mm <= 59:
            return hh * 60 + mm
    return None


def _minutes_to_hhmm(total: int) -> str:
    n = total % (24 * 60)
    hh = n // 60
    mm = n % 60
    return f"{hh}:{mm:02d}"


def _minutes_to_signed_hhmm(total: int) -> str:
    sign = "-" if total < 0 else ""
    n = abs(total)
    hh = n // 60
    mm = n % 60
    return f"{sign}{hh}:{mm:02d}"


def _row_leg_end_time(display_values: list[str]) -> str:
    for idx in (16, 13):
        if idx < len(display_values):
            text = _to_text(display_values[idx])
            if text:
                return text
    return ""


def _leg_duration_minutes(dep_time: str, arr_time: str) -> int | None:
    dep_mins = _parse_hhmm_to_minutes(dep_time)
    arr_mins = _parse_hhmm_to_minutes(arr_time)
    if dep_mins is None or arr_mins is None:
        return None
    diff = arr_mins - dep_mins
    if diff < 0:
        diff += 24 * 60
    return diff


def _segment_signin_minutes(
    segment: dict[str, str], department: str
) -> tuple[int | None, str | None]:
    rule = SIGNIN_RULES.get(department)
    if rule is None:
        return None, "待定"
    start_station = _to_text(segment.get("start_station", ""))
    travel = TRAVEL_MINUTES.get(start_station)
    if travel is None:
        return None, "未配置车程"
    dep_mins = _parse_hhmm_to_minutes(_to_text(segment.get("start_dep_time", "")))
    if dep_mins is None:
        return None, "未识别计划时间"
    offset = int(rule["base"]) + int(travel) + int(rule["prep"])
    return dep_mins - offset, None


def _allowed_duty_minutes(department: str, config: dict[str, str]) -> tuple[int | None, str | None]:
    extra_people = max(0, _safe_int(config.get("extra_people", "0"), 0))
    if department == "客舱服务部":
        aircraft_type = _to_text(config.get("aircraft_type", ""))
        if aircraft_type not in {"A319", "A320", "A321"}:
            return None, "未选机型"
        allowed = 14 * 60 + extra_people * 120
        if aircraft_type == "A321":
            allowed = min(20 * 60, allowed)
        return allowed, None
    if department == "保卫部":
        return 14 * 60 + extra_people * 120, None
    return None, "待定"


def _allowed_flight_minutes_for_segment(
    segment: dict[str, Any], department: str
) -> tuple[int | None, str | None]:
    if department != "飞行部":
        return None, "不适用"
    signin_mins, signin_err = _segment_signin_minutes(segment, department)
    if signin_err or signin_mins is None:
        return None, signin_err or "未生成"
    minute_of_day = signin_mins % (24 * 60)
    if 0 <= minute_of_day <= 299:
        return 8 * 60, None
    if 300 <= minute_of_day <= 1199:
        return 9 * 60, None
    return 8 * 60, None


def _allowed_duty_minutes_for_segment(
    segment: dict[str, Any], department: str, config: dict[str, str]
) -> tuple[int | None, str | None]:
    if department != "飞行部":
        return _allowed_duty_minutes(department, config)
    signin_mins, signin_err = _segment_signin_minutes(segment, department)
    if signin_err or signin_mins is None:
        return None, signin_err or "未生成"
    minute_of_day = signin_mins % (24 * 60)
    if 0 <= minute_of_day <= 299:
        return 12 * 60, None
    if 300 <= minute_of_day <= 719:
        return 14 * 60, None
    return 13 * 60, None


def _ring_segments_for_group(group: dict[str, Any], selected_tokens: list[str]) -> list[dict[str, str]]:
    selected = {token for token in selected_tokens if token}
    rows = group.get("table_rows", [])
    segments: list[dict[str, str]] = []
    current_points: list[str] = []
    start_station = ""
    start_dep_time = ""
    end_arr_time = ""
    total_flight_minutes = 0
    leg_count = 0

    for row in rows:
        excel_row = int(row.get("excel_row", 0))
        row_values = row.get("row_values", [])
        display_values = row.get("display_values", [])
        route_text = _to_text(row_values[3] if len(row_values) > 3 else "")
        points = _parse_route_points(route_text)
        if not points:
            dep = _to_text(row_values[11] if len(row_values) > 11 else "")
            arr = _to_text(row_values[14] if len(row_values) > 14 else "")
            points = [x for x in [dep, arr] if x]
        if not points:
            continue
        dep_station = _to_text(row_values[11] if len(row_values) > 11 else "")
        dep_time = _to_text(display_values[12] if len(display_values) > 12 else "")
        row_end_time = _row_leg_end_time(display_values)
        leg_minutes = _leg_duration_minutes(dep_time, row_end_time) or 0

        token_l = f"R{excel_row}CL"
        if token_l in selected and current_points:
            if len(current_points) >= 2:
                segments.append(
                    {
                        "line": "-".join(current_points),
                        "swap_station": start_station,
                        "start_station": start_station,
                        "start_dep_time": start_dep_time,
                        "end_arr_time": end_arr_time,
                        "flight_minutes": str(total_flight_minutes),
                        "leg_count": leg_count,
                    }
                )
            current_points = [points[0]]
            start_station = dep_station or points[0]
            start_dep_time = dep_time
            end_arr_time = row_end_time
            total_flight_minutes = 0
            leg_count = 0

        if not current_points:
            current_points = [points[0]]
            start_station = dep_station or points[0]
            start_dep_time = dep_time
            end_arr_time = row_end_time
        elif current_points[-1] != points[0]:
            current_points.append(points[0])
        for point in points[1:]:
            if current_points[-1] != point:
                current_points.append(point)
        if row_end_time:
            end_arr_time = row_end_time
        total_flight_minutes += leg_minutes
        leg_count += 1

        token_o = f"R{excel_row}CO"
        token_r = f"R{excel_row}CR"
        if token_o in selected or token_r in selected:
            if len(current_points) >= 2:
                segments.append(
                    {
                        "line": "-".join(current_points),
                        "swap_station": start_station,
                        "start_station": start_station,
                        "start_dep_time": start_dep_time,
                        "end_arr_time": end_arr_time,
                        "flight_minutes": str(total_flight_minutes),
                        "leg_count": leg_count,
                    }
                )
            current_points = []
            start_station = ""
            start_dep_time = ""
            end_arr_time = ""
            total_flight_minutes = 0
            leg_count = 0

    if len(current_points) >= 2:
        segments.append(
            {
                "line": "-".join(current_points),
                "swap_station": start_station,
                "start_station": start_station,
                "start_dep_time": start_dep_time,
                "end_arr_time": end_arr_time,
                "flight_minutes": str(total_flight_minutes),
                "leg_count": leg_count,
            }
        )

    return segments


def _signin_text_for_segments(
    segments: list[dict[str, str]], department: str | None = None
) -> str:
    target_depts = [department] if department in DEPARTMENTS else list(DEPARTMENTS)
    out: list[str] = []
    for dept in target_depts:
        items: list[str] = []
        rule = SIGNIN_RULES.get(dept)
        for seg in segments:
            start_station = _to_text(seg.get("start_station", ""))
            start_dep = _to_text(seg.get("start_dep_time", ""))
            line = _to_text(seg.get("line", ""))
            if not line:
                continue
            if rule is None:
                items.append(f"待定（{line}）")
                continue
            travel = TRAVEL_MINUTES.get(start_station)
            if travel is None:
                items.append(f"未配置车程（{line}）")
                continue
            mins = _parse_hhmm_to_minutes(start_dep)
            if mins is None:
                items.append(f"未识别计划时间（{line}）")
                continue
            offset = int(rule["base"]) + int(travel) + int(rule["prep"])
            sign_in = _minutes_to_hhmm(mins - offset)
            items.append(f"{sign_in}（{line}）")
        if items:
            out.append("；".join(items))
    return "；".join(out)


def _duty_margin_text_for_segments(
    segments: list[dict[str, str]], department: str | None = None, config: dict[str, str] | None = None
) -> str:
    target_depts = [department] if department in DEPARTMENTS else list(DEPARTMENTS)
    out: list[str] = []
    cfg = _normalize_group_config(config)
    for dept in target_depts:
        items: list[str] = []
        for seg in segments:
            end_arr = _to_text(seg.get("end_arr_time", ""))
            line = _to_text(seg.get("line", ""))
            if not line:
                continue
            signin_mins, signin_err = _segment_signin_minutes(seg, dept)
            if signin_err:
                items.append(f"{signin_err}（{line}）")
                continue
            allowed, allow_err = _allowed_duty_minutes(dept, cfg)
            if allow_err:
                items.append(f"{allow_err}（{line}）")
                continue
            arr_mins = _parse_hhmm_to_minutes(end_arr)
            if signin_mins is None or arr_mins is None or allowed is None:
                items.append(f"未识别计划时间（{line}）")
                continue
            actual_duty = arr_mins - signin_mins
            if actual_duty < 0:
                actual_duty += 24 * 60
            margin = allowed - actual_duty
            items.append(f"{_minutes_to_signed_hhmm(margin)}（{line}）")
        if items:
            out.append("；".join(items))
    return "；".join(out)


def _segment_summary_rows(
    segments: list[dict[str, str]], department: str, config: dict[str, str] | None = None
) -> list[dict[str, str]]:
    cfg = _normalize_group_config(config)
    rows: list[dict[str, str]] = []
    for index, seg in enumerate(segments, start=1):
        line = _to_text(seg.get("line", ""))
        if not line:
            continue
        signin_mins, signin_err = _segment_signin_minutes(seg, department)
        signin_text = signin_err or (
            _minutes_to_hhmm(signin_mins) if signin_mins is not None else "未生成"
        )

        flight_text = ""
        if department == "飞行部":
            allowed_flight, flight_err = _allowed_flight_minutes_for_segment(seg, department)
            flight_minutes = _safe_int(seg.get("flight_minutes", 0), 0)
            if flight_err:
                flight_text = flight_err
            elif allowed_flight is None:
                flight_text = "未生成"
            else:
                flight_text = _minutes_to_signed_hhmm(allowed_flight - flight_minutes)

        allowed, allow_err = _allowed_duty_minutes_for_segment(seg, department, cfg)
        arr_mins = _parse_hhmm_to_minutes(_to_text(seg.get("end_arr_time", "")))
        if allow_err:
            duty_text = allow_err
        elif signin_mins is None or arr_mins is None or allowed is None:
            duty_text = "未生成"
        else:
            actual_duty = arr_mins - signin_mins
            if actual_duty < 0:
                actual_duty += 24 * 60
            duty_text = _minutes_to_signed_hhmm(allowed - actual_duty)

        rows.append(
            {
                "index": str(index),
                "swap_station": _to_text(seg.get("swap_station", "")) or "未识别",
                "line": line,
                "signin": signin_text,
                "flight_margin": flight_text,
                "duty_margin": duty_text,
            }
        )
    return rows


def _summary_text_for_group(
    station_names: list[str], segments: list[dict[str, str]], department: str, config: dict[str, str] | None = None
) -> str:
    if not segments:
        return "未选择换组点，暂未形成机组拆分结果。"
    parts = [f"已形成 {len(segments)} 套组"]
    if station_names:
        parts.append(f"换组地点：{'、'.join(station_names)}")
    cfg = _normalize_group_config(config)
    if department == "客舱服务部" and cfg.get("aircraft_type"):
        parts.append(f"机型：{cfg['aircraft_type']}")
    extra = _safe_int(cfg.get("extra_people", "0"), 0)
    if extra > 0:
        parts.append(f"额外人数：{extra}")
    return "；".join(parts) + "。"


@app.route("/", methods=["GET"])
def home():
    notice = (request.args.get("notice") or "").strip()
    current_base_url = _current_base_url()
    request_base_url = _request_base_url()
    lan_base_url = _lan_base_url()
    share_home_url = ""
    with _connect() as conn:
        active_plan = _active_plan(conn)
        plans = _list_plans(conn)
        summary = None
        fill_links: dict[str, str] = {}
        department_entries: list[dict[str, Any]] = []
        completion = {}
        share_tip = None
        saved_public_base_url = _normalize_base_url(_meta_get(conn, "public_base_url") or "")
        if active_plan:
            row = conn.execute(
                """
                SELECT
                    COUNT(*) AS flight_count,
                    COUNT(DISTINCT group_no) AS group_count
                FROM flights
                WHERE plan_name = ?
                """,
                (active_plan,),
            ).fetchone()
            flight_count = int(row["flight_count"]) if row else 0
            group_count = int(row["group_count"]) if row else 0
            summary = {
                "plan_name": active_plan,
                "flight_count": flight_count,
                "group_count": group_count,
            }
            completion = _completion(conn, active_plan, group_count)
            fill_links = {
                dept: f"{current_base_url}{_fill_path(active_plan, dept, external=False)}"
                for dept in DEPARTMENTS
            }
            for dept in DEPARTMENTS:
                dept_completion = completion.get(dept, {})
                department_entries.append(
                    {
                        "name": dept,
                        "path": _fill_path(active_plan, dept, external=False),
                        "url": fill_links[dept],
                        "done": int(dept_completion.get("done", 0) or 0),
                        "total": int(dept_completion.get("total", 0) or 0),
                        "color": DEPT_COLORS.get(dept, "#3b82f6"),
                    }
                )
            if _is_public_host(request_base_url):
                share_home_url = request_base_url
                share_tip = "当前页面已是公网地址，把这个首页发给同事即可，下面三个部门按钮可直接进入填写。"
            elif _is_public_host(current_base_url):
                share_home_url = current_base_url
                share_tip = "已配置公网基地址，把这个首页发给同事即可，下面三个部门按钮可直接进入填写。"
            elif lan_base_url:
                share_home_url = lan_base_url
                share_tip = f"不要发 127.0.0.1。同一内网同事请打开 {lan_base_url}，再点对应部门填写。"
            else:
                share_home_url = request_base_url
                share_tip = "当前还是本地地址。要让任何网络都能访问，请恢复 Railway/Render 公网部署。"
    return render_template(
        "crew_home.html",
        notice=notice,
        default_plan_path=str(DEFAULT_PLAN_PATH),
        active_plan=active_plan,
        summary=summary,
        plans=plans,
        fill_links=fill_links,
        department_entries=department_entries,
        completion=completion,
        departments=DEPARTMENTS,
        dept_colors=DEPT_COLORS,
        share_tip=share_tip,
        current_base_url=current_base_url,
        request_base_url=request_base_url,
        lan_base_url=lan_base_url,
        share_home_url=share_home_url,
        saved_public_base_url=saved_public_base_url,
        current_base_is_public=_is_public_host(share_home_url),
    )


@app.route("/healthz", methods=["GET"])
def healthz():
    return {"ok": True, "app": APP_NAME}, 200


@app.route("/load-plan", methods=["POST"])
def load_plan():
    upload = request.files.get("plan_file")
    source_path = (request.form.get("source_path") or "").strip()
    plan_name = (request.form.get("plan_name") or "").strip()

    try:
        if upload and upload.filename:
            stem = Path(upload.filename).stem.strip() or "航班计划"
            save_name = f"{stem}.xlsx"
            with tempfile.TemporaryDirectory(prefix="crew_plan_") as tmp:
                local_path = Path(tmp) / save_name
                upload.save(local_path)
                final_name = plan_name or stem
                flight_count, group_count = _save_plan(local_path, final_name)
        else:
            path = Path(source_path) if source_path else DEFAULT_PLAN_PATH
            if not path.exists():
                raise FileNotFoundError(f"找不到文件：{path}")
            final_name = plan_name or path.stem
            flight_count, group_count = _save_plan(path, final_name)
    except Exception as exc:
        return redirect(url_for("home", notice=f"导入失败：{exc}"))

    return redirect(
        url_for(
            "home",
            notice=f"导入成功：{final_name}，共 {group_count} 架飞机、{flight_count} 条航段。",
        )
    )


@app.route("/set-public-base", methods=["POST"])
def set_public_base():
    base = _normalize_base_url((request.form.get("public_base_url") or "").strip())
    with _connect() as conn:
        if base:
            _meta_set(conn, "public_base_url", base)
            notice = f"已保存外网地址：{base}"
        else:
            _meta_set(conn, "public_base_url", "")
            notice = "已清空外网地址。"
    return redirect(url_for("home", notice=notice))


def _fill_form_impl(plan_name: str, department: str):
    notice = ""
    with _connect() as conn:
        if not plan_name:
            plan_name = _active_plan(conn) or ""
        if not plan_name:
            return redirect(url_for("home", notice="请先在首页导入航班计划。"))

        flights = _fetch_flights(conn, plan_name)
        if not flights:
            return redirect(url_for("home", notice=f"计划 {plan_name} 没有可填报航段。"))
        saved_bottom_assignments = {
            int(row["excel_row"]): int(row["bucket_no"] or 1)
            for row in _fetch_bottom_rows(conn, plan_name, department)
        }
        week_selection_map = {
            int(row["group_no"]): _normalize_weekdays(row["weekdays"] or "")
            for row in _fetch_week_splits(conn, plan_name, department)
        }
        base_groups, bottom_assignments, _ = _display_groups_for_department(
            flights, saved_bottom_assignments
        )
        groups = _apply_week_splits(base_groups, week_selection_map)

        if request.method == "POST":
            submitter = (request.form.get("submitter") or "").strip()
            now = dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            submitted_bottom_assignments = _parse_bottom_assignments(
                request.form.get("bottom_assignments") or ""
            )
            submitted_week_map: dict[int, str] = {}
            base_groups, bottom_assignments, _ = _display_groups_for_department(
                flights, submitted_bottom_assignments
            )
            for group in base_groups:
                base_group_no = int(group["group_no"])
                submitted_week_map[base_group_no] = _normalize_weekdays(
                    request.form.get(f"week_days_group_{base_group_no}") or ""
                )
            groups = _apply_week_splits(base_groups, submitted_week_map)
            conn.execute(
                "DELETE FROM bottom_rows WHERE plan_name = ? AND department = ?",
                (plan_name, department),
            )
            if bottom_assignments:
                conn.executemany(
                    """
                    INSERT INTO bottom_rows (
                        plan_name, department, excel_row, bucket_no, updated_at
                    ) VALUES (?, ?, ?, ?, ?)
                    """,
                    [
                        (plan_name, department, excel_row, bucket_no, now)
                        for excel_row, bucket_no in sorted(bottom_assignments.items())
                    ],
                )
            conn.execute(
                "DELETE FROM week_splits WHERE plan_name = ? AND department = ?",
                (plan_name, department),
            )
            week_rows = [
                (plan_name, department, base_group_no, weekdays, now)
                for base_group_no, weekdays in submitted_week_map.items()
                if weekdays
            ]
            if week_rows:
                conn.executemany(
                    """
                    INSERT INTO week_splits (
                        plan_name, department, group_no, weekdays, updated_at
                    ) VALUES (?, ?, ?, ?, ?)
                    """,
                    week_rows,
                )
            week_selection_map = submitted_week_map
            conn.execute(
                "DELETE FROM group_entries WHERE plan_name = ? AND department = ?",
                (plan_name, department),
            )
            rows_to_insert = []
            for group in groups:
                group_no = int(group["group_no"])
                tokens_raw = (request.form.get(f"station_tokens_group_{group_no}") or "").strip()
                selected_tokens: list[str] = []
                for token in tokens_raw.split(","):
                    token = token.strip()
                    if token and token not in selected_tokens:
                        selected_tokens.append(token)
                station_names: list[str] = []
                for token in selected_tokens:
                    station = group.get("token_to_station", {}).get(token, "")
                    if station and station not in station_names:
                        station_names.append(station)
                station = "、".join(station_names)
                station_token = json.dumps(selected_tokens, ensure_ascii=False)
                config = _normalize_group_config(
                    {
                        "aircraft_type": request.form.get(f"aircraft_type_group_{group_no}") or "",
                        "extra_people": request.form.get(f"extra_people_group_{group_no}") or "0",
                    }
                )
                config_json = json.dumps(config, ensure_ascii=False)
                note = (request.form.get(f"note_group_{group_no}") or "").strip()
                if not station and not note and not selected_tokens and not _config_has_values(config):
                    continue
                rows_to_insert.append(
                    (
                        plan_name,
                        department,
                        group_no,
                        station,
                        station_token,
                        config_json,
                        note,
                        submitter,
                        now,
                    )
                )
            if rows_to_insert:
                conn.executemany(
                    """
                    INSERT INTO group_entries (
                        plan_name, department, group_no, station, station_token, config_json, note, submitter, updated_at
                    ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
                    """,
                    rows_to_insert,
                )
            notice = (
                f"保存成功，{department} 已提交 {len(rows_to_insert)} 个连线组，"
                f"其中置底航班 {len(bottom_assignments)} 条，置底组 {len(set(bottom_assignments.values()))} 个。"
            )

        state = _build_department_fill_state(conn, plan_name, department, flights)
        groups = state["groups"]
        entry_map = state["entries"]
        bottom_assignments = state["bottom_assignments"]
        week_selection_map = state["week_selection_map"]

    return render_template(
        "crew_fill.html",
        departments=DEPARTMENTS,
        dept_code_to_name=DEPT_CODE_TO_NAME,
        dept_name_to_code=DEPT_NAME_TO_CODE,
        dept_colors=DEPT_COLORS,
        s26_col_letters=S26_COL_LETTERS,
        department=department,
        plan_name=plan_name,
        submit_path=_fill_path(plan_name, department, external=False),
        department_export_path=url_for("export_department_xlsx", plan=plan_name, dept_code=DEPT_NAME_TO_CODE[department]),
        department_package_path=url_for("export_department_package", plan=plan_name, dept_code=DEPT_NAME_TO_CODE[department]),
        notice=notice,
        groups=groups,
        entries=entry_map,
        bottom_assignments=bottom_assignments,
        week_selection_map=week_selection_map,
    )


@app.route("/fill", methods=["GET", "POST"])
def fill_form():
    plan_name = (request.args.get("plan") or "").strip()
    department = (request.args.get("department") or "").strip()
    if department not in DEPARTMENTS:
        department = DEPARTMENTS[0]
    return _fill_form_impl(plan_name, department)


@app.route("/d/<dept_code>", methods=["GET", "POST"])
def fill_form_by_code(dept_code: str):
    plan_name = (request.args.get("plan") or "").strip()
    department = DEPT_CODE_TO_NAME.get((dept_code or "").strip().lower(), DEPARTMENTS[0])
    return _fill_form_impl(plan_name, department)


@app.route("/admin", methods=["GET"])
def admin():
    plan_name = (request.args.get("plan") or "").strip()
    with _connect() as conn:
        if not plan_name:
            plan_name = _active_plan(conn) or ""
        if not plan_name:
            return redirect(url_for("home", notice="请先在首页导入航班计划。"))

        flights = _fetch_flights(conn, plan_name)
        groups_by_dept = {
            dept: _department_display_groups(conn, plan_name, dept, flights)
            for dept in DEPARTMENTS
        }
        group_map: dict[int, dict[str, Any]] = {}
        for dept_groups in groups_by_dept.values():
            for group in dept_groups:
                gno = int(group["group_no"])
                if gno not in group_map:
                    group_map[gno] = group
        groups = sorted(group_map.values(), key=_display_group_sort_key)
        entries = _fetch_group_entries(conn, plan_name)
        entry_map = {
            (row["department"], int(row["group_no"])): {
                "station": row["station"] or "",
                "station_tokens": _parse_token_list(row["station_token"] or ""),
                "note": row["note"] or "",
                "submitter": row["submitter"] or "",
                "updated_at": row["updated_at"] or "",
            }
            for row in entries
        }

        rows = []
        for group in groups:
            item: dict[str, Any] = {
                "group_no": group["group_no"],
                "display_name": group.get("display_name") or f"第 {group['group_no']} 架",
                "route_block": group["route_block"],
                "route_count": len(group["route_lines"]),
                "group_stations": group["group_stations"],
            }
            station_depts: dict[str, list[str]] = {
                station: [] for station in group["group_stations"]
            }
            for dept in DEPARTMENTS:
                entry = entry_map.get((dept, int(group["group_no"])), {})
                token_list = entry.get("station_tokens", [])
                station_list: list[str] = []
                for token in token_list:
                    station = group.get("token_to_station", {}).get(token, "")
                    if station and station not in station_list:
                        station_list.append(station)
                if not station_list and entry.get("station", ""):
                    station_list = [s for s in _to_text(entry.get("station", "")).split("、") if s]
                item[f"{dept}_stations"] = station_list
                item[f"{dept}_station"] = "、".join(station_list)
                item[f"{dept}_note"] = entry.get("note", "")
                item[f"{dept}_submitter"] = entry.get("submitter", "")
                item[f"{dept}_updated_at"] = entry.get("updated_at", "")
                for station in station_list:
                    station_depts.setdefault(station, [])
                    if dept not in station_depts[station]:
                        station_depts[station].append(dept)
            item["station_marks"] = [
                {"station": st, "departments": station_depts.get(st, [])}
                for st in group["group_stations"]
            ]
            rows.append(item)

        base_group_count = len({int(item["group_no"]) for item in _grouped_flights(flights)})
        completion = _completion(conn, plan_name, base_group_count)
        plan_options = _list_plans(conn)

    return render_template(
        "crew_admin.html",
        plan_name=plan_name,
        rows=rows,
        completion=completion,
        departments=DEPARTMENTS,
        dept_colors=DEPT_COLORS,
        plan_options=plan_options,
    )


@app.route("/export.xlsx", methods=["GET"])
def export_xlsx():
    plan_name = (request.args.get("plan") or "").strip()
    with _connect() as conn:
        if not plan_name:
            plan_name = _active_plan(conn) or ""
        if not plan_name:
            return redirect(url_for("home", notice="暂无可导出数据，请先导入并填报。"))

        flights = _fetch_flights(conn, plan_name)
        groups_by_dept = {
            dept: _department_display_groups(conn, plan_name, dept, flights)
            for dept in DEPARTMENTS
        }
        group_map: dict[int, dict[str, Any]] = {}
        for dept_groups in groups_by_dept.values():
            for group in dept_groups:
                gno = int(group["group_no"])
                if gno not in group_map:
                    group_map[gno] = group
        groups = sorted(group_map.values(), key=_display_group_sort_key)
        entries = _fetch_group_entries(conn, plan_name)
        entry_map = {
            (row["department"], int(row["group_no"])): {
                "station": row["station"] or "",
                "station_tokens": _parse_token_list(row["station_token"] or ""),
                "note": row["note"] or "",
                "submitter": row["submitter"] or "",
                "updated_at": row["updated_at"] or "",
            }
            for row in entries
        }

    wb = Workbook()
    ws = wb.active
    ws.title = "驻组汇总"
    ws.append(
        [
            "连线组",
            "显示名称",
            "航线清单",
            "候选驻组点",
            "飞行部驻组",
            "飞行部备注",
            "客舱服务部驻组",
            "客舱服务部备注",
            "保卫部驻组",
            "保卫部备注",
        ]
    )

    for group in groups:
        group_no = int(group["group_no"])
        f_entry = entry_map.get(("飞行部", group_no), {})
        c_entry = entry_map.get(("客舱服务部", group_no), {})
        s_entry = entry_map.get(("保卫部", group_no), {})

        def _entry_station_text(entry: dict[str, Any]) -> str:
            stations: list[str] = []
            for token in entry.get("station_tokens", []):
                station = group.get("token_to_station", {}).get(token, "")
                if station and station not in stations:
                    stations.append(station)
            if stations:
                return "、".join(stations)
            return _to_text(entry.get("station", ""))

        ws.append(
            [
                group_no,
                group.get("display_name") or f"第 {group_no} 架",
                group["route_block"],
                "、".join(group["group_stations"]),
                _entry_station_text(f_entry),
                f_entry.get("note", ""),
                _entry_station_text(c_entry),
                c_entry.get("note", ""),
                _entry_station_text(s_entry),
                s_entry.get("note", ""),
            ]
        )

    ws_log = wb.create_sheet("填报日志")
    ws_log.append(["部门", "连线组", "驻组地点", "备注", "填报人", "更新时间"])
    for group in groups:
        group_no = int(group["group_no"])
        for dept in DEPARTMENTS:
            entry = entry_map.get((dept, group_no))
            if not entry:
                continue
            ws_log.append(
                [
                    dept,
                    group_no,
                    _entry_station_text(entry),
                    entry.get("note", ""),
                    entry.get("submitter", ""),
                    entry.get("updated_at", ""),
                ]
            )

    for sheet in [ws, ws_log]:
        for col in sheet.columns:
            max_len = max(len(str(cell.value or "")) for cell in col)
            sheet.column_dimensions[col[0].column_letter].width = min(max_len + 2, 40)

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    filename = f"{plan_name}_驻组收集汇总.xlsx"
    return send_file(
        output,
        as_attachment=True,
        download_name=filename,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


def _department_package_payload(
    conn: sqlite3.Connection, plan_name: str, department: str
) -> dict[str, Any]:
    bottom_rows = [
        {
            "excel_row": int(row["excel_row"]),
            "bucket_no": int(row["bucket_no"] or 1),
        }
        for row in _fetch_bottom_rows(conn, plan_name, department)
    ]
    week_splits = [
        {
            "group_no": int(row["group_no"]),
            "weekdays": _normalize_weekdays(row["weekdays"] or ""),
        }
        for row in _fetch_week_splits(conn, plan_name, department)
    ]
    group_entries = []
    for row in _fetch_group_entries(conn, plan_name, department):
        config = {}
        if row["config_json"] and not isinstance(row["config_json"], bytes):
            try:
                config = _normalize_group_config(json.loads(row["config_json"]))
            except Exception:
                config = _default_group_config()
        else:
            config = _default_group_config()
        group_entries.append(
            {
                "group_no": int(row["group_no"]),
                "station": row["station"] or "",
                "station_tokens": _parse_token_list(row["station_token"] or ""),
                "config": config,
                "note": row["note"] or "",
                "submitter": row["submitter"] or "",
                "updated_at": row["updated_at"] or "",
            }
        )
    return {
        "version": 1,
        "plan_name": plan_name,
        "department": department,
        "exported_at": dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "bottom_rows": bottom_rows,
        "week_splits": week_splits,
        "group_entries": group_entries,
    }


def _department_summary_workbook(plan_name: str, department: str, state: dict[str, Any]) -> Workbook:
    wb = Workbook()
    ws = wb.active
    ws.title = f"{department}结果"
    headers = ["连线组", "显示名称", "套组", "换组地点", "组环连线", "签到时间"]
    if department == "飞行部":
        headers.append("飞行时间余度")
    headers.extend(["值勤期余度", "备注", "填报人"])
    ws.append(headers)

    groups = sorted(state["groups"], key=_display_group_sort_key)
    entries = state["entries"]
    for group in groups:
        group_no = int(group["group_no"])
        entry = entries.get(group_no, {})
        note = _to_text(entry.get("note", ""))
        submitter = _to_text(entry.get("submitter", ""))
        rows = group.get("summary_rows") or []
        if not rows:
            row = [
                group_no,
                group.get("display_name") or f"第 {group_no} 架",
                "",
                "",
                "",
                "",
            ]
            if department == "飞行部":
                row.append("")
            row.extend(["", note, submitter])
            ws.append(row)
            continue
        for item in rows:
            row = [
                group_no,
                group.get("display_name") or f"第 {group_no} 架",
                item.get("index", ""),
                item.get("swap_station", ""),
                item.get("line", ""),
                item.get("signin", ""),
            ]
            if department == "飞行部":
                row.append(item.get("flight_margin", ""))
            row.extend([item.get("duty_margin", ""), note, submitter])
            ws.append(row)
    return wb


@app.route("/department/<dept_code>/export.xlsx", methods=["GET"])
def export_department_xlsx(dept_code: str):
    plan_name = (request.args.get("plan") or "").strip()
    department = DEPT_CODE_TO_NAME.get((dept_code or "").strip().lower())
    if not department:
        return redirect(url_for("home", notice="部门参数无效。"))
    with _connect() as conn:
        if not plan_name:
            plan_name = _active_plan(conn) or ""
        if not plan_name:
            return redirect(url_for("home", notice="暂无可导出数据，请先导入并填报。"))
        flights = _fetch_flights(conn, plan_name)
        state = _build_department_fill_state(conn, plan_name, department, flights)
    wb = _department_summary_workbook(plan_name, department, state)
    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    filename = f"{plan_name}_{department}_结果.xlsx"
    return send_file(
        output,
        as_attachment=True,
        download_name=filename,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


@app.route("/department/<dept_code>/package.json", methods=["GET"])
def export_department_package(dept_code: str):
    plan_name = (request.args.get("plan") or "").strip()
    department = DEPT_CODE_TO_NAME.get((dept_code or "").strip().lower())
    if not department:
        return redirect(url_for("home", notice="部门参数无效。"))
    with _connect() as conn:
        if not plan_name:
            plan_name = _active_plan(conn) or ""
        if not plan_name:
            return redirect(url_for("home", notice="暂无可导出数据，请先导入并填报。"))
        payload = _department_package_payload(conn, plan_name, department)
    raw = json.dumps(payload, ensure_ascii=False, indent=2).encode("utf-8")
    return send_file(
        io.BytesIO(raw),
        as_attachment=True,
        download_name=f"{plan_name}_{department}_回传包.json",
        mimetype="application/json",
    )


@app.route("/import-packages", methods=["POST"])
def import_packages():
    files = request.files.getlist("result_files")
    if not files:
        return redirect(url_for("home", notice="请先选择至少一个回传包。"))
    imported: list[str] = []
    with _connect() as conn:
        for file in files:
            if not file or not file.filename:
                continue
            try:
                payload = json.loads(file.read().decode("utf-8"))
            except Exception as exc:
                return redirect(url_for("home", notice=f"导入失败：{file.filename} 不是有效JSON：{exc}"))
            plan_name = _to_text(payload.get("plan_name", ""))
            department = _to_text(payload.get("department", ""))
            if not plan_name or not department:
                return redirect(url_for("home", notice=f"导入失败：{file.filename} 缺少计划名或部门。"))
            if department not in DEPARTMENTS:
                return redirect(url_for("home", notice=f"导入失败：{file.filename} 部门无效。"))
            exists = conn.execute(
                "SELECT 1 FROM plans WHERE name = ?",
                (plan_name,),
            ).fetchone()
            if not exists:
                return redirect(url_for("home", notice=f"导入失败：系统内不存在计划 {plan_name}。请先导入原始航班计划。"))
            now = dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            conn.execute(
                "DELETE FROM bottom_rows WHERE plan_name = ? AND department = ?",
                (plan_name, department),
            )
            conn.execute(
                "DELETE FROM week_splits WHERE plan_name = ? AND department = ?",
                (plan_name, department),
            )
            conn.execute(
                "DELETE FROM group_entries WHERE plan_name = ? AND department = ?",
                (plan_name, department),
            )

            bottom_rows = payload.get("bottom_rows") or []
            if bottom_rows:
                conn.executemany(
                    """
                    INSERT INTO bottom_rows (
                        plan_name, department, excel_row, bucket_no, updated_at
                    ) VALUES (?, ?, ?, ?, ?)
                    """,
                    [
                        (
                            plan_name,
                            department,
                            int(item.get("excel_row", 0)),
                            max(1, int(item.get("bucket_no", 1))),
                            now,
                        )
                        for item in bottom_rows
                        if int(item.get("excel_row", 0)) > 0
                    ],
                )

            week_splits = payload.get("week_splits") or []
            if week_splits:
                conn.executemany(
                    """
                    INSERT INTO week_splits (
                        plan_name, department, group_no, weekdays, updated_at
                    ) VALUES (?, ?, ?, ?, ?)
                    """,
                    [
                        (
                            plan_name,
                            department,
                            int(item.get("group_no", 0)),
                            _normalize_weekdays(item.get("weekdays", "")),
                            now,
                        )
                        for item in week_splits
                        if int(item.get("group_no", 0)) > 0 and _normalize_weekdays(item.get("weekdays", ""))
                    ],
                )

            group_entries = payload.get("group_entries") or []
            if group_entries:
                rows = []
                for item in group_entries:
                    group_no = int(item.get("group_no", 0))
                    if group_no <= 0:
                        continue
                    station_tokens = []
                    for token in item.get("station_tokens") or []:
                        text = _to_text(token)
                        if text and text not in station_tokens:
                            station_tokens.append(text)
                    config = _normalize_group_config(item.get("config") or {})
                    rows.append(
                        (
                            plan_name,
                            department,
                            group_no,
                            _to_text(item.get("station", "")),
                            json.dumps(station_tokens, ensure_ascii=False),
                            json.dumps(config, ensure_ascii=False),
                            _to_text(item.get("note", "")),
                            _to_text(item.get("submitter", "")),
                            _to_text(item.get("updated_at", "")) or now,
                        )
                    )
                if rows:
                    conn.executemany(
                        """
                        INSERT INTO group_entries (
                            plan_name, department, group_no, station, station_token, config_json, note, submitter, updated_at
                        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
                        """,
                        rows,
                    )
            imported.append(f"{department}-{plan_name}")
    notice = f"导入成功：{len(imported)} 个回传包。"
    return redirect(url_for("home", notice=notice))


@app.route("/offline-bundle.zip", methods=["GET"])
def offline_bundle():
    plan_name = (request.args.get("plan") or "").strip()
    with _connect() as conn:
        if not plan_name:
            plan_name = _active_plan(conn) or ""
        if not plan_name:
            return redirect(url_for("home", notice="暂无可打包计划，请先导入航班计划。"))
    output = io.BytesIO()
    app_name = "crew_collection_app.py"
    readme = f"""S26 离线填报包

1. 电脑需安装 Python 3。
2. 运行命令：
   python3 {app_name}
3. 打开浏览器访问：
   http://127.0.0.1:5051
4. 进入对应部门页面填报。
5. 填完后在部门页面导出：
   - 本部门结果Excel
   - 本部门回传包JSON
6. 把 JSON 回传给汇总人导入。

当前计划：{plan_name}
"""
    start_sh = f"""#!/bin/zsh
cd "$(dirname "$0")"
python3 "{app_name}"
"""
    with zipfile.ZipFile(output, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.write(BASE_DIR / "crew_collection_app.py", arcname="crew_collection_app.py")
        zf.write(BASE_DIR / "crew_collection.db", arcname="crew_collection.db")
        for template_path in (BASE_DIR / "templates").glob("crew_*.html"):
            zf.write(template_path, arcname=f"templates/{template_path.name}")
        zf.writestr("README_离线使用.txt", readme)
        zf.writestr("启动系统.command", start_sh)
    output.seek(0)
    return send_file(
        output,
        as_attachment=True,
        download_name=f"{plan_name}_离线填报包.zip",
        mimetype="application/zip",
    )


def _bootstrap_default_plan() -> None:
    with _connect() as conn:
        exists = conn.execute("SELECT 1 FROM plans LIMIT 1").fetchone()
    if exists:
        return
    if not DEFAULT_PLAN_PATH.exists():
        return
    try:
        _save_plan(DEFAULT_PLAN_PATH, DEFAULT_PLAN_PATH.stem)
    except Exception:
        return


_ensure_runtime_db()
_init_db()
_migrate_db()
_bootstrap_default_plan()


if __name__ == "__main__":
    port = int(os.environ.get("PORT", "5051"))
    app.run(host="0.0.0.0", port=port, debug=False)
