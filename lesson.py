#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""lesson-tracker —— 按天记录课时、按年级段规则自动计费，并导出 Excel。

数据文件：data/lessons.json（课时记录）、data/pricing.json（课时费规则）
导出目录：exports/（日表 + 总表）
总览页面：workspace 根目录的 课时表总览.html

常用命令：
    python lesson.py add --date 2026-11-28 --time "10:10-12:10" \
        --subject 英语 --students 许洛奇,毛俊杰 --grade 初三
    python lesson.py list --date 2026-11-28
    python lesson.py pricing show
    python lesson.py serve --open        # 可编辑规则的总览（本地服务）
    python lesson.py export --all
"""

from __future__ import annotations

import argparse
import hashlib
import json
import os
import re
import shutil
import subprocess
import sys
import uuid
import webbrowser
from datetime import date, datetime, timedelta
from decimal import Decimal, ROUND_HALF_UP
from html import escape as html_escape
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from io import BytesIO
from pathlib import Path
from urllib.parse import parse_qs, quote, unquote, urlparse

BASE_DIR = Path(__file__).resolve().parent
FROZEN = bool(getattr(sys, "frozen", False))
APP_NAME = "ReLesson"


def app_home() -> Path | None:
    """应用数据目录：RE_LESSON_HOME 覆盖 > 打包运行时的系统目录 > 开发态 None（用脚本同级目录）。"""
    override = os.environ.get("RE_LESSON_HOME", "").strip()
    if override:
        return Path(override).expanduser()
    if not FROZEN:
        return None
    if sys.platform == "darwin":
        return Path.home() / "Library" / "Application Support" / APP_NAME
    if os.name == "nt":
        base = os.environ.get("APPDATA") or str(Path.home() / "AppData" / "Roaming")
        return Path(base) / APP_NAME
    return Path(os.environ.get("XDG_DATA_HOME") or (Path.home() / ".local" / "share")) / APP_NAME


HOME = app_home()
DATA_DIR = (HOME / "data") if HOME else BASE_DIR / "data"
EXPORT_DIR = (HOME / "exports") if HOME else BASE_DIR / "exports"
GALLERY_FILE = (HOME / "课时表总览.html") if HOME else BASE_DIR.parent / "课时表总览.html"

WEEKDAYS = ("周一", "周二", "周三", "周四", "周五", "周六", "周日")
MERIDIEM_KEYS = ("凌晨", "早上", "上午", "中午", "下午", "傍晚", "晚上", "今晚")

# 年级段固定三段：小学 / 初中 / 高中，每段独立配置单价与 1vN 规则。
TIER_DEFS = (
    (
        "primary",
        "小学",
        (
            "一年级", "二年级", "三年级", "四年级", "五年级", "六年级",
            "小一", "小二", "小三", "小四", "小五", "小六",
        ),
    ),
    (
        "junior",
        "初中",
        ("初一", "初二", "初三"),
    ),
    ("senior", "高中", ("高一", "高二", "高三")),
)

GRADE_ALIASES = {
    "七年级": "初一",
    "八年级": "初二",
    "九年级": "初三",
    "7年级": "初一",
    "8年级": "初二",
    "9年级": "初三",
    "七": "初一",
    "八": "初二",
    "九": "初三",
    "初中一年级": "初一",
    "初中二年级": "初二",
    "初中三年级": "初三",
}

GRADE_TOKENS = {grade for _, _, grades in TIER_DEFS for grade in grades} | set(GRADE_ALIASES)

try:  # openpyxl 只在导出时需要
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.worksheet.properties import PageSetupProperties

    OPENPYXL_OK = True
    OPENPYXL_ERROR = ""
except ImportError as exc:  # pragma: no cover - 正常环境有 openpyxl
    OPENPYXL_OK = False
    OPENPYXL_ERROR = f"{type(exc).__name__}: {exc}"

FONT_NAME = "Microsoft YaHei"


# --------------------------------------------------------------------------
# 错误类型
# --------------------------------------------------------------------------
class LessonError(Exception):
    """工具内部错误，exit_code 供 CLI 返回。"""

    exit_code = 2


class ValidationError(LessonError):
    exit_code = 2


class ConflictError(LessonError):
    exit_code = 2


class NotFoundError(LessonError):
    exit_code = 3


# --------------------------------------------------------------------------
# 基础工具
# --------------------------------------------------------------------------
def now_iso() -> str:
    return datetime.now().astimezone().isoformat(timespec="seconds")


def weekday_cn(day: date) -> str:
    return WEEKDAYS[day.weekday()]


def time_minutes(hhmm: str) -> int:
    hour, minute = str(hhmm).split(":")
    return int(hour) * 60 + int(minute)


_CN_DIGITS = {
    "零": 0, "〇": 0, "一": 1, "二": 2, "两": 2, "三": 3, "四": 4,
    "五": 5, "六": 6, "七": 7, "八": 8, "九": 9,
}
_CN_NUM = r"[零〇一二两三四五六七八九十]+"
_CN_NUM_WIDE = r"[零〇一二两三四五六七八九十百千万]+"
_CN_NUM_UNIT = re.compile(rf"(?P<num>{_CN_NUM})\s*(?P<unit>[点时時月号日分])")


def cn_to_int(text: str) -> int:
    """把「八 / 十 / 十二 / 二十三 / 两」这种数字转成 int。"""
    text = str(text).strip()
    if not text:
        raise ValueError("空数字")
    if "十" in text:
        left, _, right = text.partition("十")
        tens = _CN_DIGITS[left] if left else 1
        if left and left not in _CN_DIGITS:
            raise ValueError(text)
        ones = 0
        if right:
            if len(right) != 1 or right not in _CN_DIGITS:
                raise ValueError(text)
            ones = _CN_DIGITS[right]
        return tens * 10 + ones
    value = 0
    for char in text:
        if char not in _CN_DIGITS:
            raise ValueError(text)
        value = value * 10 + _CN_DIGITS[char]
    return value


def normalize_cn_numbers(text: str) -> str:
    """把「八点 / 十二点 / 十一月三号」里的中文数字换成阿拉伯数字（只动时间日期单位前面的）。"""

    def replace(match: re.Match) -> str:
        try:
            return f"{cn_to_int(match.group('num'))}{match.group('unit')}"
        except ValueError:
            return match.group(0)

    return _CN_NUM_UNIT.sub(replace, str(text or ""))


def open_with_system(target) -> bool:
    """用系统默认程序打开文件（Windows / macOS / Linux）。"""
    path = str(target)
    try:
        if os.name == "nt" and hasattr(os, "startfile"):
            os.startfile(path)  # type: ignore[attr-defined]
            return True
        if sys.platform == "darwin":
            subprocess.Popen(["open", path])
            return True
        if os.name == "posix":
            subprocess.Popen(["xdg-open", path])
            return True
    except OSError:
        return False
    return False


def _init_console() -> None:
    """保证中文输出不被 Windows 控制台代码页截断。"""
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding="utf-8")  # type: ignore[attr-defined]
        except Exception:
            pass


# --------------------------------------------------------------------------
# 时间解析
# --------------------------------------------------------------------------
_TIME_COLON = re.compile(r"^(?P<h>\d{1,2}):(?P<m>\d{2})(?::\d{2})?\s*(?P<ap>am|pm)?$")
_TIME_POINT = re.compile(
    r"^(?P<h>\d{1,2})\s*[点時时]\s*(?:(?P<half>半)|(?P<quarter>一刻|三刻)|(?P<m>\d{1,2})\s*分?)?\s*(?P<ap>am|pm)?$"
)
_RANGE_SPLIT = re.compile(r"\s*(?:-|－|—|~|～|到|至)\s*")


def _apply_meridiem(hour: int, meridiem: str | None, marker: str | None) -> int:
    if marker:  # am / pm 优先
        if hour == 12:
            hour = 0
        if marker == "pm":
            hour += 12
        return hour
    if not meridiem:
        return hour
    if meridiem in ("下午", "傍晚", "晚上", "今晚"):
        return hour + 12 if hour < 12 else hour
    if meridiem == "中午":
        if hour == 12:
            return 12
        return hour + 12 if hour < 6 else hour
    return hour  # 凌晨 / 早上 / 上午


def parse_time(value, meridiem_hint: str | None = None) -> str:
    """把 14:00 / 14点30 / 下午2点 / 晚上7点半 / 2:30pm 归一成 HH:MM。"""
    if value is None or str(value).strip() == "":
        raise ValidationError("时间为空")
    raw = str(value).strip().lower().replace("：", ":").replace("．", ".")
    raw = normalize_cn_numbers(raw)
    meridiem: str | None = None
    for key in MERIDIEM_KEYS:
        if raw.startswith(key):
            meridiem = key
            raw = raw[len(key):].strip()
            break
    if raw.endswith("整"):
        raw = raw[:-1].strip()
    match = _TIME_COLON.match(raw)
    if match:
        hour, minute = int(match["h"]), int(match["m"])
        hour = _apply_meridiem(hour, meridiem or meridiem_hint, match["ap"])
    else:
        match = _TIME_POINT.match(raw)
        if not match:
            raise ValidationError(f"时间格式无法识别：{value}")
        hour = int(match["h"])
        if match["half"]:
            minute = 30
        elif match["quarter"]:
            minute = 15 if match["quarter"] == "一刻" else 45
        elif match["m"]:
            minute = int(match["m"])
        else:
            minute = 0
        hour = _apply_meridiem(hour, meridiem or meridiem_hint, match["ap"])
    if not (0 <= hour <= 23 and 0 <= minute <= 59):
        raise ValidationError(f"时间超出范围：{value}")
    return f"{hour:02d}:{minute:02d}"


def parse_time_range(value) -> tuple[str, str]:
    """解析 '14:00-15:30' / '下午2点到3点半' / '八点到十点' 这类时间段。"""
    raw = normalize_cn_numbers(str(value).strip())
    parts = _RANGE_SPLIT.split(raw)
    if len(parts) != 2 or not parts[0] or not parts[1]:
        raise ValidationError(f"时间段格式应为「开始-结束」：{value}")
    hint = None
    for key in MERIDIEM_KEYS:
        if raw.startswith(key):
            hint = key
            break
    start = parse_time(parts[0])
    end = parse_time(parts[1], meridiem_hint=hint)
    if time_minutes(end) <= time_minutes(start):
        try:
            alt = parse_time(parts[1], meridiem_hint="下午")
            if time_minutes(alt) > time_minutes(start):
                end = alt
        except ValidationError:
            pass
    return start, end


# --------------------------------------------------------------------------
# 日期解析
# --------------------------------------------------------------------------
_RELATIVE_DAYS = {
    "今天": 0,
    "今日": 0,
    "昨天": -1,
    "昨日": -1,
    "前天": -2,
    "明天": 1,
    "明日": 1,
    "后天": 2,
}


def parse_date(value=None) -> date:
    if value is None or str(value).strip() == "":
        return date.today()
    text = normalize_cn_numbers(str(value).strip())
    if text in _RELATIVE_DAYS:
        return date.today() + timedelta(days=_RELATIVE_DAYS[text])
    normalized = (
        text.replace("/", "-")
        .replace(".", "-")
        .replace("年", "-")
        .replace("月", "-")
        .replace("日", "")
        .replace("号", "")
    )
    try:
        match = re.fullmatch(r"(\d{4})-(\d{1,2})-(\d{1,2})", normalized)
        if match:
            return date(int(match[1]), int(match[2]), int(match[3]))
        match = re.fullmatch(r"(\d{1,2})-(\d{1,2})", normalized)
        if match:
            return date(date.today().year, int(match[1]), int(match[2]))
    except ValueError as exc:
        raise ValidationError(f"日期不存在：{value}") from exc
    raise ValidationError(f"日期格式无法识别：{value}（应为 YYYY-MM-DD）")


# --------------------------------------------------------------------------
# 数据读写
# --------------------------------------------------------------------------
def empty_db() -> dict:
    return {"schema": 2, "updated_at": None, "records": []}


def migrate_db(db: dict) -> None:
    """数据迁移：年级归一化；旧数据把备注里单独写的年级搬到 grade 字段。"""
    db.setdefault("schema", 1)
    old_schema = int(db.get("schema") or 1) < 2
    for record in db.get("records", []):
        if str(record.get("grade", "")).strip():
            record["grade"] = normalize_grade(record["grade"])
        elif old_schema:
            note = str(record.get("note", "")).strip()
            if note in GRADE_TOKENS:
                record["grade"] = normalize_grade(note)
                record["note"] = ""
    if old_schema:
        db["schema"] = 2


def load_db(data_dir) -> dict:
    path = Path(data_dir) / "lessons.json"
    if not path.exists():
        return empty_db()
    try:
        raw = path.read_text(encoding="utf-8-sig")
        db = json.loads(raw)
    except (OSError, json.JSONDecodeError) as exc:
        raise LessonError(f"数据文件读取失败（原文件未改动）：{exc}") from exc
    if not isinstance(db, dict) or not isinstance(db.get("records"), list):
        raise LessonError("数据文件结构异常：缺少 records 数组")
    db.setdefault("schema", 1)
    db.setdefault("updated_at", None)
    migrate_db(db)
    return db


def _atomic_write_json(path: Path, payload: dict, backup_suffix: str = ".bak") -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    text = json.dumps(payload, ensure_ascii=False, indent=2) + "\n"
    if path.exists():
        shutil.copy2(path, path.with_name(path.name + backup_suffix))
    tmp = path.with_name(path.name + ".tmp")
    tmp.write_text(text, encoding="utf-8")
    os.replace(tmp, path)


def save_db(db: dict, data_dir) -> Path:
    path = Path(data_dir) / "lessons.json"
    db["schema"] = 2
    db["updated_at"] = now_iso()
    _atomic_write_json(path, db)
    return path


# --------------------------------------------------------------------------
# 老师名单（一个老师 = 一套 data / exports / 总览页）
#   base 为空表示历史数据老师：沿用原来的 data、exports 和总览页，不搬文件。
# --------------------------------------------------------------------------
ROSTER_FILE = "teachers.json"
# 全局课时费规则库（不带名字的年级段单价还在各老师的 data/pricing.json 里）
RULES_FILE = "pricing_rules.json"
RULE_NAME_LIMIT = 24
RULE_CLASS_TYPES = ("big", "small")
# 规则里可以按年级段单独设每小时单价（只有小班课用得到），跟「年级单价」页一样分三段
RULE_SEGMENTS = ("小学", "初中", "高中")
SEGMENT_ALIASES = {
    "小学": "小学", "初中": "初中", "高中": "高中",
    "小": "小学", "初": "初中", "高": "高中",
}
TRASH_DIR = "trash"
TEACHER_NAME_LIMIT = 24
TEACHER_COLORS = ("#2f5597", "#c2410c", "#15803d", "#7c3aed", "#be185d", "#0f766e")


def empty_roster() -> dict:
    return {"schema": 1, "updated_at": None, "current": None, "teachers": []}


def _clean_teacher_name(value) -> str:
    text = re.sub(r"[\x00-\x1f\x7f]", "", str(value or "")).strip()
    if not text:
        raise ValidationError("老师名字不能为空")
    if len(text) > TEACHER_NAME_LIMIT:
        raise ValidationError(f"老师名字最多 {TEACHER_NAME_LIMIT} 个字")
    return text


def load_roster(root) -> dict:
    path = Path(root) / ROSTER_FILE
    if not path.exists():
        return empty_roster()
    try:
        roster = json.loads(path.read_text(encoding="utf-8-sig"))
    except (OSError, json.JSONDecodeError) as exc:
        raise LessonError(
            f"老师名单读取失败（原文件未改动，可用 {ROSTER_FILE}.bak 恢复）：{exc}"
        ) from exc
    if not isinstance(roster, dict) or not isinstance(roster.get("teachers"), list):
        raise LessonError("老师名单结构异常：缺少 teachers 数组")
    teachers = []
    for item in roster["teachers"]:
        if not isinstance(item, dict):
            continue
        tid = str(item.get("id") or "").strip()
        name = str(item.get("name") or "").strip()
        if not tid or not name:
            continue
        base = item.get("base")
        teachers.append(
            {
                "id": tid,
                "name": name,
                "color": str(item.get("color") or ""),
                "created_at": item.get("created_at"),
                "base": str(base).strip() if isinstance(base, str) and base.strip() else None,
            }
        )
    roster["teachers"] = teachers
    roster.setdefault("schema", 1)
    roster.setdefault("current", None)
    roster.setdefault("updated_at", None)
    return roster


def save_roster(root, roster: dict) -> Path:
    path = Path(root) / ROSTER_FILE
    roster["schema"] = 1
    roster["updated_at"] = now_iso()
    _atomic_write_json(path, roster)
    return path


def find_teacher(roster: dict, ref) -> dict | None:
    """按 id 或名字找老师（名字精确匹配，忽略首尾空格）。"""
    key = str(ref or "").strip()
    if not key:
        return None
    for teacher in roster.get("teachers", []):
        if teacher.get("id") == key:
            return teacher
    for teacher in roster.get("teachers", []):
        if teacher.get("name") == key:
            return teacher
    return None


def current_teacher(roster: dict) -> dict | None:
    teacher = find_teacher(roster, roster.get("current"))
    if teacher is not None:
        return teacher
    teachers = roster.get("teachers") or []
    return teachers[0] if teachers else None


def teacher_base(root, teacher) -> Path:
    """老师的工作区目录：新老师在 <root>/teachers/<id>，历史数据老师就是 root。"""
    root_path = Path(root).resolve()
    base = (teacher or {}).get("base")
    if not base:
        return root_path
    target = (root_path / base).resolve()
    if target != root_path and root_path not in target.parents:
        raise LessonError(f"老师目录不在数据根目录里：{base}")
    return target


def teacher_paths(root, teacher, defaults) -> tuple[Path, Path, Path]:
    """返回 (数据目录, 导出目录, 总览页)。defaults 是历史数据老师用的三个路径。"""
    data_dir, export_dir, gallery_file = (Path(item) for item in defaults)
    if not teacher or not teacher.get("base"):
        return data_dir, export_dir, gallery_file
    base = teacher_base(root, teacher)
    return base / "data", base / "exports", base / "课时表总览.html"


def next_teacher_id(roster: dict, root) -> str:
    used = {str(item.get("id")) for item in roster.get("teachers", [])}
    number = 1
    while True:
        candidate = f"t{number}"
        if candidate not in used and not (Path(root) / "teachers" / candidate).exists():
            return candidate
        number += 1


def ensure_legacy_teacher(root, defaults) -> dict:
    """第一次启用老师管理时，把已有的课时数据接管成「默认老师」，不动任何文件。

    名单文件存在时不接管（哪怕老师已被删光），避免删完又自动冒出来。
    """
    root_path = Path(root)
    if (root_path / ROSTER_FILE).exists():
        return load_roster(root_path)
    data_dir = Path(defaults[0])
    if not (data_dir / "lessons.json").is_file():
        return empty_roster()
    roster = empty_roster()
    roster["teachers"] = [
        {
            "id": "t0",
            "name": "默认老师",
            "color": TEACHER_COLORS[0],
            "created_at": now_iso(),
            "base": None,
        }
    ]
    roster["current"] = "t0"
    save_roster(root_path, roster)
    return roster


def add_teacher(root, name, template_teacher=None, defaults=None) -> dict:
    root = Path(root)
    roster = load_roster(root)
    clean = _clean_teacher_name(name)
    for teacher in roster.get("teachers", []):
        if teacher.get("name") == clean:
            raise ConflictError(f"已经有同名老师：{clean}")
    tid = next_teacher_id(roster, root)
    base_dir = root / "teachers" / tid
    (base_dir / "data").mkdir(parents=True, exist_ok=True)
    (base_dir / "exports").mkdir(parents=True, exist_ok=True)
    # 新老师继承当前老师的课时费规则（单价通常一样，不必从零填）
    pricing_target = base_dir / "data" / "pricing.json"
    copied = False
    if template_teacher is not None and defaults is not None:
        src = teacher_paths(root, template_teacher, defaults)[0] / "pricing.json"
        if src.is_file():
            shutil.copy2(src, pricing_target)
            copied = True
    if not copied:
        save_pricing(empty_pricing(), base_dir / "data")
    teacher = {
        "id": tid,
        "name": clean,
        "color": TEACHER_COLORS[len(roster.get("teachers", [])) % len(TEACHER_COLORS)],
        "created_at": now_iso(),
        "base": f"teachers/{tid}",
    }
    roster.setdefault("teachers", []).append(teacher)
    roster["current"] = tid
    save_roster(root, roster)
    return teacher


def rename_teacher(root, ref, name) -> dict:
    roster = load_roster(root)
    teacher = find_teacher(roster, ref)
    if teacher is None:
        raise NotFoundError(f"找不到老师：{ref}")
    clean = _clean_teacher_name(name)
    for other in roster.get("teachers", []):
        if other.get("id") != teacher["id"] and other.get("name") == clean:
            raise ConflictError(f"已经有同名老师：{clean}")
    teacher["name"] = clean
    save_roster(root, roster)
    return teacher


def select_teacher(root, ref) -> dict:
    roster = load_roster(root)
    teacher = find_teacher(roster, ref)
    if teacher is None:
        raise NotFoundError(f"找不到老师：{ref}")
    roster["current"] = teacher["id"]
    save_roster(root, roster)
    return teacher


def delete_teacher(root, ref, defaults=None) -> dict:
    """把老师整个工作区移到 trash/（可手动找回），名单里删掉。"""
    root = Path(root)
    roster = load_roster(root)
    teacher = find_teacher(roster, ref)
    if teacher is None:
        raise NotFoundError(f"找不到老师：{ref}")
    stamp = datetime.now().strftime("%Y%m%d-%H%M%S")
    trash = root / TRASH_DIR / f"{teacher['id']}-{stamp}"
    suffix = 2
    while trash.exists():
        trash = root / TRASH_DIR / f"{teacher['id']}-{stamp}-{suffix}"
        suffix += 1
    trash.mkdir(parents=True, exist_ok=True)
    moved: list[tuple[Path, Path]] = []
    try:
        if teacher.get("base"):
            source = teacher_base(root, teacher)
            if source.exists():
                target = trash / "workspace"
                shutil.move(str(source), str(target))
                moved.append((source, target))
        else:
            if not defaults:
                raise LessonError("删除历史数据老师需要知道数据目录")
            data_dir, export_dir, gallery_file = (Path(item) for item in defaults)
            for source in (data_dir, export_dir, gallery_file):
                if not source.exists():
                    continue
                target = trash / source.name
                if target.exists():
                    target = trash / (source.name + "-2")
                shutil.move(str(source), str(target))
                moved.append((source, target))
    except OSError as exc:
        for source, target in reversed(moved):
            try:
                source.parent.mkdir(parents=True, exist_ok=True)
                shutil.move(str(target), str(source))
            except OSError:
                pass
        raise LessonError(
            f"删除失败（数据没丢）：{exc.strerror or exc}；"
            "如果 Excel/WPS 正开着这位老师的表格，先关掉再试"
        ) from exc
    roster["teachers"] = [item for item in roster.get("teachers", []) if item["id"] != teacher["id"]]
    remaining = roster.get("teachers") or []
    if roster.get("current") == teacher["id"]:
        roster["current"] = remaining[0]["id"] if remaining else None
    save_roster(root, roster)
    return {
        "teacher": teacher,
        "trash": str(trash),
        "current": roster.get("current"),
        "teachers": remaining,
    }


def teacher_stats(root, teacher, defaults) -> dict:
    """主页卡片用的统计（读不到就当空数据，单张卡出错不影响整页）。"""
    data_dir, _export_dir, _gallery = teacher_paths(root, teacher, defaults)
    data_dir = Path(data_dir)
    stats = {
        "id": teacher["id"],
        "name": teacher["name"],
        "color": teacher.get("color") or TEACHER_COLORS[0],
        "base": teacher.get("base"),
        "created_at": teacher.get("created_at"),
        "dir_exists": data_dir.is_dir(),
        "sessions": 0,
        "students": 0,
        "minutes": 0,
        "hours": 0.0,
        "amount": 0.0,
        "expenses": 0.0,
        "expense_count": 0,
        "last_date": "",
        "error": "",
    }
    try:
        db = load_db(data_dir)
        summary = summarize(db.get("records", []), load_pricing(data_dir))
        stats.update(summary)
        stats["last_date"] = max(
            (str(record.get("date") or "") for record in db.get("records", [])),
            default="",
        )
        stats["hours"] = round(summary["minutes"] / 60, 2)
    except LessonError:
        stats["error"] = "课时数据异常"
    try:
        expenses = load_expenses(data_dir).get("expenses", [])
        stats["expenses"] = summarize_expenses(expenses)["total"]
        stats["expense_count"] = len(expenses)
    except LessonError:
        stats["error"] = (stats["error"] + "；报销数据异常").strip("；")
    return stats


def roster_stats(root, roster, defaults) -> list[dict]:
    return [teacher_stats(root, teacher, defaults) for teacher in roster.get("teachers", [])]


# --------------------------------------------------------------------------
# 课时费规则
# --------------------------------------------------------------------------
def default_tiers() -> list[dict]:
    return [
        {
            "id": tier_id,
            "name": name,
            "grades": list(grades),
            "hourly": 0.0,
            "group": {"start_from": 2, "extra_per_student": 0.0},
        }
        for tier_id, name, grades in TIER_DEFS
    ]


def empty_pricing() -> dict:
    return {"schema": 1, "updated_at": None, "default_rule": "", "tiers": default_tiers()}


def _to_number(value, field: str, minimum: float = 0.0) -> float:
    try:
        number = float(str(value).strip())
    except (TypeError, ValueError):
        raise ValidationError(f"{field}必须是数字") from None
    if number != number or number in (float("inf"), float("-inf")):
        raise ValidationError(f"{field}不是有效数字")
    if number < minimum:
        raise ValidationError(f"{field}不能小于 {minimum:g}")
    return round(number, 2)


def _to_int(value, field: str, minimum: int = 1) -> int:
    try:
        number = int(str(value).strip())
    except (TypeError, ValueError):
        raise ValidationError(f"{field}必须是整数") from None
    if number < minimum:
        raise ValidationError(f"{field}不能小于 {minimum}")
    return number


def _clean_grades(value) -> list[str]:
    if isinstance(value, str):
        items = re.split(r"[,，、/／\s]+", value)
    elif isinstance(value, (list, tuple)):
        items = value
    else:
        items = []
    grades: list[str] = []
    for item in items:
        text = normalize_grade(item)
        if text and text not in grades:
            grades.append(text)
    return grades


def normalize_pricing(payload) -> dict:
    """校验并归一化规则；段名固定，未知字段忽略。"""
    if not isinstance(payload, dict):
        raise ValidationError("规则数据必须是 JSON 对象")
    raw_tiers = payload.get("tiers")
    by_key: dict = {}
    if isinstance(raw_tiers, list):
        for item in raw_tiers:
            if not isinstance(item, dict):
                continue
            for key in (str(item.get("id", "")).strip(), str(item.get("name", "")).strip()):
                if key:
                    by_key[key] = item

    tiers: list[dict] = []
    for tier_id, name, grades in TIER_DEFS:
        source = by_key.get(tier_id) or by_key.get(name) or {}
        tiers.append(
            {
                "id": tier_id,
                "name": name,
                "grades": _clean_grades(source.get("grades", grades)),
                "hourly": _to_number(source.get("hourly", 0), f"{name}的每小时课时费", 0),
                "group": {
                    "start_from": _to_int(
                        (source.get("group") or {}).get("start_from", 2),
                        f"{name}的起始人数",
                        1,
                    ),
                    "extra_per_student": _to_number(
                        (source.get("group") or {}).get("extra_per_student", 0),
                        f"{name}的每人加价",
                        0,
                    ),
                },
            }
        )

    owner: dict[str, str] = {}
    for tier in tiers:
        for grade in tier["grades"]:
            if grade in owner:
                raise ValidationError(
                    f"年级「{grade}」同时出现在「{owner[grade]}」和「{tier['name']}」，请只保留一处"
                )
            owner[grade] = tier["name"]
    default_rule = str(payload.get("default_rule") or "").strip()
    if len(default_rule) > 40:
        raise ValidationError("默认课时费规则的编号太长（最多 40 个字符）")
    return {
        "schema": 1,
        "updated_at": now_iso(),
        "default_rule": default_rule,
        "tiers": tiers,
    }


def load_pricing(data_dir, root=None) -> dict:
    path = Path(data_dir) / "pricing.json"
    if not path.exists():
        pricing = empty_pricing()
    else:
        try:
            raw = json.loads(path.read_text(encoding="utf-8-sig"))
        except (OSError, json.JSONDecodeError) as exc:
            raise LessonError(f"价格规则文件读取失败（原文件未改动）：{exc}") from exc
        pricing = normalize_pricing(raw)
        if isinstance(raw, dict) and raw.get("updated_at"):
            pricing["updated_at"] = raw["updated_at"]
    # 命名的课时费规则库放在数据根目录，所有老师共用；打包进 pricing 里，
    # 这样 compute_price / 导出 / 总览页都能直接拿到，不用到处传参数。
    rules_root = Path(root) if root is not None else _find_data_root(data_dir)
    rules_data = load_pricing_rules(rules_root)
    pricing["rules"] = rules_data.get("rules", [])
    if rules_data.get("error"):
        pricing["rules_error"] = rules_data["error"]
    return pricing


def save_pricing(pricing: dict, data_dir) -> Path:
    path = Path(data_dir) / "pricing.json"
    # rules 是读的时候临时挂上来的，别写进老师自己的单价文件
    payload = {
        key: value for key, value in pricing.items() if key not in ("rules", "rules_error")
    }
    payload["schema"] = 1
    payload["updated_at"] = now_iso()
    _atomic_write_json(path, payload)
    return path


# --------------------------------------------------------------------------
# 课时费规则库（主页管理：规则名 / 是否固定 / 大班小班 / 第几人起加价 / 每人加价）
# --------------------------------------------------------------------------
def empty_pricing_rules() -> dict:
    return {"schema": 1, "updated_at": None, "rules": []}


def _find_data_root(data_dir) -> Path:
    """从某个 data 目录往上找数据根目录（含 teachers.json 的那层）。"""
    path = Path(data_dir).resolve()
    for parent in (path.parent, path.parent.parent, path.parent.parent.parent):
        if (parent / ROSTER_FILE).is_file():
            return parent
    return path.parent


def _to_bool(value) -> bool:
    if isinstance(value, bool):
        return value
    if isinstance(value, (int, float)):
        return bool(value)
    return str(value or "").strip().lower() in {"1", "true", "yes", "on", "是", "固定"}


def _clean_rule_name(value) -> str:
    text = re.sub(r"[\x00-\x1f\x7f]", "", str(value or "")).strip()
    if not text:
        raise ValidationError("规则名不能为空")
    if len(text) > RULE_NAME_LIMIT:
        raise ValidationError(f"规则名最多 {RULE_NAME_LIMIT} 个字")
    return text


def segment_of_grade(grade, pricing: dict | None = None) -> str:
    """把这个年级落到「小学 / 初中 / 高中」哪一段（认 初二、小六 这些写法）。"""
    text = normalize_grade(grade)
    if not text:
        return ""
    if text in SEGMENT_ALIASES:
        return SEGMENT_ALIASES[text]
    tier = find_tier(pricing, text) if pricing else None
    if tier:
        return tier["name"]
    for _tier_id, name, grades in TIER_DEFS:
        if text in grades:
            return name
    return ""


def _canonical_rule_segment(value) -> str:
    text = segment_of_grade(value)
    if not text:
        raise ValidationError(
            f"规则里不认识的年级段：{str(value or '').strip() or '（空）'}（只能是小学 / 初中 / 高中）"
        )
    return text


def normalize_rule_rates(value, rule_name: str) -> list[dict]:
    """小班课的「按年级段每小时单价」，只留填了金额的段。"""
    if isinstance(value, dict):
        items = [{"grade": grade, "hourly": hourly} for grade, hourly in value.items()]
    elif isinstance(value, (list, tuple)):
        items = [item for item in value if isinstance(item, dict)]
    else:
        items = []
    rates: list[dict] = []
    seen: set[str] = set()
    for item in items:
        segment = _canonical_rule_segment(item.get("grade") or item.get("segment"))
        if segment in seen:
            raise ValidationError(f"「{rule_name}」里年级段「{segment}」写了两遍")
        seen.add(segment)
        hourly = _to_number(item.get("hourly", 0), f"「{rule_name}」{segment}的每小时金额", 0)
        if hourly > 0:
            rates.append({"grade": segment, "hourly": hourly})
    rates.sort(key=lambda row: RULE_SEGMENTS.index(row["grade"]))
    return rates


def normalize_rule(item, rule_id: str | None = None, taken: set[str] | None = None) -> dict:
    """校验一条规则；taken 是已占用的名字（重名直接报错）。"""
    if not isinstance(item, dict):
        raise ValidationError("规则数据必须是 JSON 对象")
    name = _clean_rule_name(item.get("name") or item.get("rule_name"))
    taken = taken or set()
    if name in taken:
        raise ValidationError(f"已经有叫「{name}」的规则了，换个名字")
    class_type = str(item.get("class_type") or item.get("classType") or "small").strip().lower()
    if class_type in ("大班课", "大班"):
        class_type = "big"
    elif class_type in ("小班课", "小班"):
        class_type = "small"
    if class_type not in RULE_CLASS_TYPES:
        raise ValidationError("班型只能是「大班课」或「小班课」")
    return {
        "id": str(rule_id or item.get("id") or "").strip() or ("r" + uuid.uuid4().hex[:8]),
        "name": name,
        "fixed": _to_bool(item.get("fixed")),
        "class_type": class_type,
        "amount": _to_number(item.get("amount", 0), f"「{name}」的每小时金额", 0),
        "rates": normalize_rule_rates(item.get("rates"), name),
        "start_from": _to_int(item.get("start_from", 2), f"「{name}」的起始人数", 1),
        "extra_per_student": _to_number(
            item.get("extra_per_student", 0), f"「{name}」的每人加价", 0
        ),
    }


def normalize_pricing_rules(payload) -> dict:
    if not isinstance(payload, dict):
        raise ValidationError("规则库数据必须是 JSON 对象")
    raw_rules = payload.get("rules")
    if raw_rules is None:
        raw_rules = []
    if not isinstance(raw_rules, list):
        raise ValidationError("rules 必须是数组")
    rules: list[dict] = []
    taken: set[str] = set()
    seen_ids: set[str] = set()
    for item in raw_rules:
        rule = normalize_rule(item, taken=taken)
        if rule["id"] in seen_ids:
            raise ValidationError(f"规则 id 重复：{rule['id']}")
        seen_ids.add(rule["id"])
        taken.add(rule["name"])
        rules.append(rule)
    return {"schema": 1, "updated_at": now_iso(), "rules": rules}


def load_pricing_rules(root) -> dict:
    """读规则库；文件坏了不算致命——页面照常打开，只把错误带给界面。"""
    path = Path(root) / RULES_FILE
    if not path.exists():
        return empty_pricing_rules()
    try:
        raw = json.loads(path.read_text(encoding="utf-8-sig"))
        data = normalize_pricing_rules(raw)
    except (OSError, json.JSONDecodeError) as exc:
        return {"schema": 1, "updated_at": None, "rules": [], "error": f"规则库读取失败：{exc}"}
    except LessonError as exc:
        return {"schema": 1, "updated_at": None, "rules": [], "error": f"规则库格式不对：{exc}"}
    if isinstance(raw, dict) and raw.get("updated_at"):
        data["updated_at"] = raw["updated_at"]
    return data


def save_pricing_rules(data: dict, root) -> Path:
    path = Path(root) / RULES_FILE
    payload = {
        "schema": 1,
        "updated_at": now_iso(),
        "rules": data.get("rules", []),
    }
    _atomic_write_json(path, payload)
    return path


def find_rule(pricing: dict, rule_id) -> dict | None:
    target = str(rule_id or "").strip()
    if not target:
        return None
    for rule in pricing.get("rules", []) or []:
        if str(rule.get("id")) == target:
            return rule
    return None


def default_rule_of(pricing: dict | None) -> str:
    """这位老师设的默认课时费规则；没设或规则被删了都返回空字符串。"""
    if not pricing:
        return ""
    rule_id = str(pricing.get("default_rule") or "").strip()
    if not rule_id:
        return ""
    return rule_id if find_rule(pricing, rule_id) else ""


def rule_usage(root, roster: dict, defaults) -> dict[str, int]:
    """统计每条规则被多少节课引用（跨老师），主页删除前提示用。"""
    usage: dict[str, int] = {}
    for teacher in roster.get("teachers", []):
        try:
            data_dir, _export, _gallery = teacher_paths(root, teacher, defaults)
            db = load_db(data_dir)
        except (LessonError, OSError):
            continue
        for record in db.get("records", []):
            rid = str(record.get("rule") or "").strip()
            if rid:
                usage[rid] = usage.get(rid, 0) + 1
    return usage


def find_tier(pricing: dict, grade: str) -> dict | None:
    target = str(grade or "").strip()
    if not target:
        return None
    for tier in pricing.get("tiers", []):
        if target in tier.get("grades", []):
            return tier
    return None


def rule_grade_rate(rule: dict | None, grade, pricing: dict | None = None) -> float:
    """小班课规则里按年级段填的每小时单价；没填就返回 0（回落到规则金额/年级段）。"""
    if not rule or rule.get("class_type") != "small":
        return 0.0
    segment = segment_of_grade(grade, pricing)
    if not segment:
        return 0.0
    for item in rule.get("rates") or []:
        if str(item.get("grade")) == segment:
            return float(item.get("hourly") or 0)
    return 0.0


def compute_price(record: dict, pricing: dict | None = None) -> dict:
    """按当前规则现算一节课的费用，不落库。"""
    pricing = pricing or empty_pricing()
    grade = str(record.get("grade", "")).strip()
    try:
        minutes = duration_minutes(record)
    except (KeyError, ValueError, TypeError):
        minutes = 0
    result = {
        "grade": grade,
        "tier": None,
        "hourly": 0.0,
        "minutes": minutes,
        "base": 0.0,
        "extra": 0.0,
        "extra_count": 0,
        "total": None,
        "reason": "",
        "rule": None,
        "rule_rate": 0.0,
        "headcount": 0,
        "rule_missing": False,
    }
    rule = find_rule(pricing, record.get("rule"))
    if rule is None and str(record.get("rule") or "").strip():
        result["rule_missing"] = True
    count = len(record.get("students", []))
    if rule is not None and rule["class_type"] == "big":
        count = 1
    elif not count:
        count = 1
    overridden_hourly = 0.0
    rule_rate = 0.0
    if rule is not None:
        result["rule"] = {
            "id": rule["id"],
            "name": rule["name"],
            "fixed": bool(rule["fixed"]),
            "class_type": rule["class_type"],
            "amount": float(rule.get("amount") or 0),
            "rates": list(rule.get("rates") or []),
        }
        # 小班课优先用「这个年级段」的每小时单价，其次用规则里统一的每小时金额
        rule_rate = rule_grade_rate(rule, grade, pricing)
        overridden_hourly = rule_rate if rule_rate > 0 else float(rule.get("amount") or 0)
        result["rule_rate"] = rule_rate

    # 规则里填的金额是「每小时多少钱」：替换年级段单价，时长照算。
    tier = find_tier(pricing, grade) if grade else None
    if overridden_hourly > 0:
        hourly = overridden_hourly
        result["tier"] = "规则单价" if rule_rate > 0 else (tier["name"] if tier else "规则单价")
        result["hourly"] = hourly
    else:
        if not grade:
            result["reason"] = "缺少年级"
            return result
        if tier is None:
            result["reason"] = "年级未归类"
            return result
        result["tier"] = tier["name"]
        result["hourly"] = tier["hourly"]
        if tier["hourly"] <= 0:
            if rule is not None and rule["class_type"] == "small" and rule.get("rates"):
                result["reason"] = f"规则没设{tier['name']}的单价"
            else:
                result["reason"] = "未设置单价"
            return result
        hourly = tier["hourly"]

    # 大班课整班算 1 组，本来就不会「多一个人多钱」；固定规则同理。
    no_head_charge = rule is not None and (rule["fixed"] or rule["class_type"] == "big")
    if rule is not None and not no_head_charge:
        start_from = int(rule["start_from"])
        per_extra = float(rule["extra_per_student"])
    elif rule is None:
        start_from = int(tier["group"]["start_from"])
        per_extra = float(tier["group"]["extra_per_student"])
    else:
        start_from, per_extra = 1, 0.0
    extra_count = 0 if no_head_charge else max(0, count - start_from + 1)
    base = (Decimal(str(hourly)) * Decimal(minutes) / Decimal(60)).quantize(
        Decimal("0.01"), rounding=ROUND_HALF_UP
    )
    extra = (Decimal(str(per_extra)) * extra_count).quantize(
        Decimal("0.01"), rounding=ROUND_HALF_UP
    )
    result.update(
        {
            "base": float(base),
            "extra": float(extra),
            "extra_count": extra_count,
            "headcount": count,
            "total": float(base + extra),
        }
    )
    return result


def format_money(value) -> str:
    if value is None:
        return "待定价"
    text = f"{float(value):,.2f}".rstrip("0").rstrip(".")
    return f"¥{text}"


def pricing_summary(pricing: dict) -> str:
    parts = []
    for tier in pricing.get("tiers", []):
        if tier["hourly"] > 0:
            parts.append(
                f"{tier['name']} {format_money(tier['hourly'])}/时 · "
                f"第{tier['group']['start_from']}人起 +{format_money(tier['group']['extra_per_student'])}/人"
            )
        else:
            parts.append(f"{tier['name']} 未设置单价")
    rules = pricing.get("rules") or []
    if rules:
        parts.append(f"规则 {len(rules)} 条")
    default_rule = find_rule(pricing, pricing.get("default_rule")) if pricing.get("default_rule") else None
    if default_rule:
        parts.append(f"默认规则：{default_rule['name']}")
    return "；".join(parts)


# --------------------------------------------------------------------------
# 记录操作
# --------------------------------------------------------------------------
def parse_students(value) -> list[str]:
    if isinstance(value, (list, tuple)):
        items = value
    else:
        items = re.split(r"[,，、/／;；\s]+", str(value or ""))
    names: list[str] = []
    for item in items:
        name = str(item).strip()
        if name and name not in names:
            names.append(name)
    return names


def normalize_grade(value) -> str:
    text = str(value or "").strip()
    return GRADE_ALIASES.get(text, text)


def duration_minutes(record: dict) -> int:
    return time_minutes(record["end"]) - time_minutes(record["start"])


def summarize(records: list[dict], pricing: dict | None = None) -> dict:
    minutes = 0
    people = 0
    amount = 0.0
    priced = 0
    for record in records:
        try:
            minutes += duration_minutes(record)
        except (KeyError, ValueError, TypeError):
            continue
        people += len(record.get("students", []))
        price = compute_price(record, pricing)
        if price["total"] is not None:
            amount += price["total"]
            priced += 1
    return {
        "sessions": len(records),
        "students": people,
        "minutes": minutes,
        "hours": round(minutes / 60, 2),
        "amount": round(amount, 2),
        "priced": priced,
        "unpriced": len(records) - priced,
    }


def record_key(record: dict) -> tuple:
    return (
        record.get("date", ""),
        time_minutes(record["start"]) if record.get("start") else 0,
        time_minutes(record["end"]) if record.get("end") else 0,
        record.get("id", ""),
    )


def next_id(db: dict, day: date) -> str:
    prefix = f"L{day.strftime('%Y%m%d')}-"
    numbers = []
    for rec in db["records"]:
        rid = str(rec.get("id", ""))
        if rid.startswith(prefix) and rid[len(prefix):].isdigit():
            numbers.append(int(rid[len(prefix):]))
    return f"{prefix}{max(numbers, default=0) + 1:02d}"


def find_record(db: dict, record_id: str) -> dict:
    for rec in db["records"]:
        if rec.get("id") == record_id:
            return rec
    raise NotFoundError(f"找不到编号 {record_id}")


def _check_conflicts(db: dict, candidate: dict, exclude_id: str | None = None) -> tuple[list, list]:
    """返回 (warnings, conflicts)。conflicts 需要用户确认（--force）。"""
    warnings: list[str] = []
    conflicts: list[str] = []
    c_start = time_minutes(candidate["start"])
    c_end = time_minutes(candidate["end"])
    c_students = set(candidate["students"])
    for other in db["records"]:
        if exclude_id is not None and other.get("id") == exclude_id:
            continue
        if other.get("date") != candidate["date"]:
            continue
        try:
            o_start = time_minutes(other["start"])
            o_end = time_minutes(other["end"])
        except (KeyError, ValueError, TypeError):
            continue
        if not (c_start < o_end and o_start < c_end):
            continue
        o_students = set(other.get("students", []))
        duplicate = (
            other.get("start") == candidate["start"]
            and other.get("end") == candidate["end"]
            and other.get("subject") == candidate["subject"]
            and o_students == c_students
        )
        shared = [name for name in candidate["students"] if name in o_students]
        if duplicate:
            conflicts.append(f"与 {other['id']} 完全重复")
        elif shared:
            conflicts.append(
                f"与 {other['id']}（{other['start']}-{other['end']} {other['subject']}）"
                f"在 {'、'.join(shared)} 上时间重叠"
            )
        else:
            warnings.append(
                f"与 {other['id']}（{other['start']}-{other['end']} {other['subject']}）时间重叠"
            )
    return warnings, conflicts


def add_record(
    db: dict,
    date_value=None,
    start=None,
    end=None,
    subject: str = "",
    students=None,
    grade: str = "",
    note: str = "",
    force: bool = False,
    time_range=None,
    rule=None,
) -> tuple[dict, list]:
    day = parse_date(date_value)
    if time_range:
        start, end = parse_time_range(time_range)
    else:
        if start is None or end is None:
            raise ValidationError('需要开始和结束时间（--start/--end 或 --time "14:00-15:30"）')
        start = parse_time(start)
        end = parse_time(end)
    if time_minutes(end) <= time_minutes(start):
        raise ValidationError(f"结束时间 {end} 必须晚于开始时间 {start}")

    subject = str(subject or "").strip()
    if not subject:
        raise ValidationError("科目不能为空")
    names = parse_students(students)
    if not names:
        raise ValidationError("至少要填写一个学生")

    candidate = {
        "id": next_id(db, day),
        "date": day.isoformat(),
        "start": start,
        "end": end,
        "subject": subject,
        "students": names,
        "grade": normalize_grade(grade),
        "note": str(note or "").strip(),
        "created_at": now_iso(),
        "updated_at": now_iso(),
    }
    if rule:
        candidate["rule"] = str(rule).strip()
    warnings, conflicts = _check_conflicts(db, candidate)
    if conflicts and not force:
        raise ConflictError("；".join(conflicts) + "（确认要记录请加 --force）")
    db["records"].append(candidate)
    return candidate, warnings


def update_record(
    db: dict,
    record_id: str,
    date_value=None,
    start=None,
    end=None,
    subject=None,
    students=None,
    grade=None,
    note=None,
    time_range=None,
    force: bool = False,
    rule=None,
) -> tuple[dict, list]:
    rec = find_record(db, record_id)
    candidate = dict(rec)
    if date_value is not None:
        candidate["date"] = parse_date(date_value).isoformat()
    if time_range:
        candidate["start"], candidate["end"] = parse_time_range(time_range)
    else:
        if start is not None:
            candidate["start"] = parse_time(start)
        if end is not None:
            candidate["end"] = parse_time(end)
    if subject is not None:
        candidate["subject"] = str(subject).strip()
    if students is not None:
        candidate["students"] = parse_students(students)
    if grade is not None:
        candidate["grade"] = normalize_grade(grade)
    if note is not None:
        candidate["note"] = str(note).strip()
    if rule is not None:
        candidate["rule"] = str(rule).strip()

    if not candidate.get("subject"):
        raise ValidationError("科目不能为空")
    if not candidate.get("students"):
        raise ValidationError("至少要填写一个学生")
    if time_minutes(candidate["end"]) <= time_minutes(candidate["start"]):
        raise ValidationError(
            f"结束时间 {candidate['end']} 必须晚于开始时间 {candidate['start']}"
        )

    warnings, conflicts = _check_conflicts(db, candidate, exclude_id=rec["id"])
    if conflicts and not force:
        raise ConflictError("；".join(conflicts) + "（确认要修改请加 --force）")

    if candidate["date"] != rec.get("date"):
        # 换日期后重排编号，保持「编号里的日期 = 记录日期」
        rec["id"] = next_id(db, date.fromisoformat(candidate["date"]))
        candidate["id"] = rec["id"]
    rec.update(candidate)
    rec["updated_at"] = now_iso()
    return rec, warnings


def delete_record(db: dict, record_id: str) -> dict:
    rec = find_record(db, record_id)
    db["records"].remove(rec)
    return rec


# --------------------------------------------------------------------------
# 报销（路费 / 住宿）
#
# 路费按「一段时间」记一条：同一个周末/同一趟出门的来回路费 + 杂项一起算，
# 所以一条路费 = 起止日期 + 总金额（不是每天一条）。
# 住宿按「一天」记一条：一个晚上一条，金额就是那晚的房费。
# --------------------------------------------------------------------------
EXPENSE_FILE = "expenses.json"
UI_STATE_FILE = "ui-state.json"
EXPENSE_KINDS = ("travel", "lodging")
EXPENSE_LABELS = {"travel": "路费", "lodging": "住宿"}


def empty_expenses() -> dict:
    return {"schema": 1, "updated_at": None, "expenses": []}


def load_ui_state(data_dir) -> dict:
    """界面小状态（当前页签），让页面刷新/被预览器重载后还能回到原来那页。"""
    path = Path(data_dir) / UI_STATE_FILE
    if not path.exists():
        return {}
    try:
        payload = json.loads(path.read_text(encoding="utf-8-sig"))
    except (OSError, json.JSONDecodeError):
        return {}
    return payload if isinstance(payload, dict) else {}


def save_ui_state(data_dir, payload: dict) -> None:
    path = Path(data_dir) / UI_STATE_FILE
    path.parent.mkdir(parents=True, exist_ok=True)
    tmp = path.with_name(path.name + ".tmp")
    tmp.write_text(json.dumps(payload, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    os.replace(tmp, path)


def load_expenses(data_dir) -> dict:
    path = Path(data_dir) / EXPENSE_FILE
    if not path.exists():
        return empty_expenses()
    try:
        raw = path.read_text(encoding="utf-8-sig")
        data = json.loads(raw)
    except (OSError, json.JSONDecodeError) as exc:
        raise LessonError(f"报销数据读取失败（原文件未改动）：{exc}") from exc
    if not isinstance(data, dict) or not isinstance(data.get("expenses"), list):
        raise LessonError("报销数据文件结构异常：缺少 expenses 数组")
    data.setdefault("schema", 1)
    data.setdefault("updated_at", None)
    return data


def save_expenses(data: dict, data_dir) -> Path:
    path = Path(data_dir) / EXPENSE_FILE
    data["schema"] = 1
    data["updated_at"] = now_iso()
    _atomic_write_json(path, data)
    return path


def _expense_amount(value) -> float:
    """金额：去 ¥ / 元 / 千分位后按分四舍五入，不允许负数。"""
    if value is None or str(value).strip() == "":
        raise ValidationError("金额不能为空")
    text = str(value).strip().replace("¥", "").replace("￥", "").replace("元", "").replace(",", "")
    try:
        amount = Decimal(text)
    except Exception as exc:  # noqa: BLE001 - Decimal 的异常类型不固定
        raise ValidationError(f"金额格式无法识别：{value}") from exc
    if amount < 0:
        raise ValidationError("金额不能是负数")
    if amount > Decimal("1000000"):
        raise ValidationError("金额太大了，请检查")
    return float(amount.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


def expense_span(expense: dict) -> tuple[date, date]:
    """这条报销覆盖的日期区间（路费=起止，住宿=当天）。"""
    if expense.get("kind") == "travel":
        return date.fromisoformat(expense["from"]), date.fromisoformat(expense["to"])
    day = date.fromisoformat(expense["date"])
    return day, day


def expense_days(expense: dict) -> list[date]:
    start, end = expense_span(expense)
    return [start + timedelta(days=i) for i in range((end - start).days + 1)]


def _expense_ok(expense: dict) -> bool:
    try:
        expense_span(expense)
        return True
    except (KeyError, ValueError, TypeError):
        return False


def _expense_sort_key(expense: dict) -> tuple:
    try:
        return (expense_span(expense)[0], str(expense.get("id", "")))
    except (KeyError, ValueError, TypeError):
        return (date.max, str(expense.get("id", "")))


def expense_month(expense: dict) -> str:
    """按月归档：路费算在开始月份（跨月只出现一次）。"""
    return expense_span(expense)[0].strftime("%Y-%m")


def expense_in_range(expense: dict, start: date | None, end: date | None) -> bool:
    """按区间筛选：路费只要和区间有交集就算进来，住宿看当天是否在区间内。"""
    first, last = expense_span(expense)
    if start is not None and last < start:
        return False
    if end is not None and first > end:
        return False
    return True


def next_expense_id(data: dict, day: date) -> str:
    prefix = f"E{day.strftime('%Y%m%d')}-"
    numbers = []
    for exp in data.get("expenses", []):
        eid = str(exp.get("id", ""))
        if eid.startswith(prefix) and eid[len(prefix):].isdigit():
            numbers.append(int(eid[len(prefix):]))
    return f"{prefix}{max(numbers, default=0) + 1:02d}"


def find_expense(data: dict, expense_id: str) -> dict:
    for exp in data.get("expenses", []):
        if exp.get("id") == expense_id:
            return exp
    raise NotFoundError(f"找不到报销编号 {expense_id}")


def _travel_overlaps(data: dict, candidate: dict, exclude_id: str | None = None) -> list[str]:
    """同一天被两条路费覆盖 = 可能重复记，返回提示（不阻断）。"""
    if candidate.get("kind") != "travel":
        return []
    first, last = expense_span(candidate)
    warnings: list[str] = []
    for other in data.get("expenses", []):
        if other.get("kind") != "travel" or other.get("id") == exclude_id:
            continue
        try:
            o_first, o_last = expense_span(other)
        except (KeyError, ValueError):
            continue
        if first <= o_last and o_first <= last:
            warnings.append(
                f"{other.get('id')}（{o_first.isoformat()}~{o_last.isoformat()} 路费 "
                f"{format_money(other.get('amount'))}）和这条日期重叠，注意别重复算"
            )
    return warnings


def _clean_expense_fields(payload: dict) -> dict:
    """把一条报销的字段校验成内部格式（不做 id/时间戳）。"""
    kind = str(payload.get("kind") or "").strip()
    if kind not in EXPENSE_KINDS:
        raise ValidationError(f"报销类型只能是 travel（路费）或 lodging（住宿），收到：{kind!r}")
    amount = _expense_amount(payload.get("amount"))
    note = str(payload.get("note") or "").strip()
    if len(note) > 300:
        raise ValidationError("备注太长了（最多 300 字）")
    if kind == "travel":
        from_s = str(payload.get("from") or "").strip()
        to_s = str(payload.get("to") or "").strip()
        if not from_s or not to_s:
            raise ValidationError("路费需要开始日期和结束日期")
        first = parse_date(from_s)
        last = parse_date(to_s)
        if last < first:
            first, last = last, first
        return {
            "kind": "travel",
            "from": first.isoformat(),
            "to": last.isoformat(),
            "amount": amount,
            "note": note,
        }
    day_s = str(payload.get("date") or "").strip()
    if not day_s:
        raise ValidationError("住宿需要日期")
    return {
        "kind": "lodging",
        "date": parse_date(day_s).isoformat(),
        "amount": amount,
        "note": note,
    }


def add_expense(
    data: dict,
    kind: str,
    amount=0,
    date_value: str | None = None,
    from_value: str | None = None,
    to_value: str | None = None,
    note: str = "",
) -> tuple[dict, list[str]]:
    fields = _clean_expense_fields(
        {
            "kind": kind,
            "amount": amount,
            "date": date_value,
            "from": from_value,
            "to": to_value,
            "note": note,
        }
    )
    warnings = _travel_overlaps(data, fields)
    expense = {
        "id": next_expense_id(data, expense_span(fields)[0]),
        **fields,
        "created_at": now_iso(),
        "updated_at": now_iso(),
    }
    data.setdefault("expenses", []).append(expense)
    return expense, warnings


def update_expense(data: dict, expense_id: str, **changes) -> tuple[dict, list[str]]:
    current = find_expense(data, expense_id)
    merged = dict(current)
    for key, value in changes.items():
        if value is None:
            continue
        merged[key] = value
    # 换类型时把不属于该类型的日期字段丢掉，避免残留
    if merged.get("kind") == "travel":
        merged.pop("date", None)
    else:
        merged.pop("from", None)
        merged.pop("to", None)
    fields = _clean_expense_fields(merged)
    warnings = _travel_overlaps(data, fields, exclude_id=expense_id)
    old_first = expense_span(current)[0]
    new_first = expense_span(fields)[0]
    current.update(fields)
    current["updated_at"] = now_iso()
    # 改到别的月份时补新编号（编号跟日期走，方便口头引用）
    if new_first != old_first:
        current["id"] = next_expense_id(data, new_first)
    return current, warnings


def delete_expense(data: dict, expense_id: str) -> dict:
    expense = find_expense(data, expense_id)
    data["expenses"].remove(expense)
    return expense


def summarize_expenses(expenses: list[dict]) -> dict:
    travel = lodging = 0.0
    travel_count = lodging_count = travel_days = 0
    by_month: dict[str, dict] = {}
    for exp in expenses:
        try:
            amount = float(exp.get("amount") or 0)
            month = expense_month(exp)
            days = expense_days(exp)
        except (KeyError, ValueError, TypeError):
            continue
        bucket = by_month.setdefault(
            month,
            {"travel": 0.0, "lodging": 0.0, "total": 0.0, "travel_count": 0, "lodging_count": 0},
        )
        if exp.get("kind") == "travel":
            travel += amount
            travel_count += 1
            travel_days += len(days)
            bucket["travel"] += amount
            bucket["travel_count"] += 1
        else:
            lodging += amount
            lodging_count += 1
            bucket["lodging"] += amount
            bucket["lodging_count"] += 1
        bucket["total"] = bucket["travel"] + bucket["lodging"]
    for bucket in by_month.values():
        for key in ("travel", "lodging", "total"):
            bucket[key] = round(bucket[key], 2)
    return {
        "travel": round(travel, 2),
        "lodging": round(lodging, 2),
        "total": round(travel + lodging, 2),
        "travel_count": travel_count,
        "lodging_count": lodging_count,
        "travel_days": travel_days,
        "nights": lodging_count,
        "by_month": dict(sorted(by_month.items())),
    }


# --------------------------------------------------------------------------
# 自然语言识别（说一句话就记账）
#   「11月3号到5号路费100，4号酒店20」→ 一条路费 + 一条住宿
# --------------------------------------------------------------------------
_EXPENSE_TRAVEL_WORDS = (
    "路费", "车费", "交通费", "交通", "打车", "滴滴", "高铁", "火车票", "火车",
    "机票", "飞机", "油费", "加油", "过路费", "高速费", "地铁", "公交", "停车费", "停车",
)
_EXPENSE_LODGING_WORDS = (
    "住宿费", "住宿", "酒店", "宾馆", "民宿", "旅馆", "旅店", "客栈", "房费", "住店", "房间",
)
_EXPENSE_FILLER = (
    "一共", "总共", "合计", "大约", "大概", "左右", "差不多", "花了", "用了", "花费",
    "的", "是", "了", "钱", "费用", "付了", "报销", "记一下", "记上", "帮我", "记",
    "住", "花", "付", "交", "买", "吃", "用", "在", "去", "花了钱",
)
_REL_DAY_WORDS = {
    "大前天": -3, "前天": -2, "昨天": -1, "昨日": -1,
    "今天": 0, "今日": 0,
    "明天": 1, "后天": 2, "大后天": 3,
}
_WEEKDAY_WORDS = {"一": 0, "二": 1, "三": 2, "四": 3, "五": 4, "六": 5, "日": 6, "天": 6}
_EXPENSE_DATE_TOKEN = (
    r"(?:\d{4}-\d{1,2}-\d{1,2}"
    r"|(?:\d{4}年)?\d{1,2}月\d{1,2}[号日]?"
    r"|\d{1,2}[号日]"
    r"|大前天|前天|昨天|昨日|今天|今日|明天|后天|大后天"
    r"|(?:上|这|本)?(?:周|星期|礼拜)[一二三四五六日天])"
)
_EXPENSE_RANGE_RE = re.compile(
    rf"(?P<a>{_EXPENSE_DATE_TOKEN})(?:\s*(?:到|至|~|～|-|—|－|直到)\s*(?P<b>{_EXPENSE_DATE_TOKEN}))?"
)
_EXPENSE_AMOUNT_RE = re.compile(r"(?:¥|￥)?\s*(\d+(?:\.\d+)?)\s*(块钱|块|元|人民币)?")
_EXPENSE_NOTE_RE = re.compile(r"备注[：:]\s*([^\s，,。;；]+)")


def _detect_expense_kind(text: str) -> str | None:
    """按关键词判断这段说的是路费还是住宿；两个都沾就取先出现的。"""
    hits: list[tuple[int, str]] = []
    for word in _EXPENSE_TRAVEL_WORDS:
        pos = text.find(word)
        if pos >= 0:
            hits.append((pos, "travel"))
    for word in _EXPENSE_LODGING_WORDS:
        pos = text.find(word)
        if pos >= 0:
            hits.append((pos, "lodging"))
    if not hits:
        return None
    hits.sort(key=lambda item: item[0])
    return hits[0][1]


def _parse_date_token(token: str, base: date, month_hint: int | None = None) -> date:
    """把「11月3号 / 3号 / 昨天 / 周三 / 2026-11-03」变成日期。"""
    token = token.strip()
    if token in _REL_DAY_WORDS:
        return base + timedelta(days=_REL_DAY_WORDS[token])
    week = re.fullmatch(r"(?:上|这|本)?(?:周|星期|礼拜)([一二三四五六日天])", token)
    if week:
        target = _WEEKDAY_WORDS[week.group(1)]
        # Python 周一=0；「周三」取本周（含今天）最近的那个周三
        delta = (base.weekday() - target) % 7
        return base - timedelta(days=delta)
    iso = re.fullmatch(r"(\d{4})-(\d{1,2})-(\d{1,2})", token)
    if iso:
        return date(int(iso.group(1)), int(iso.group(2)), int(iso.group(3)))
    md = re.fullmatch(r"(?:(\d{4})年)?(\d{1,2})月(\d{1,2})[号日]?", token)
    if md:
        year = int(md.group(1)) if md.group(1) else None
        month, day = int(md.group(2)), int(md.group(3))
        return _fill_year(base, year, month, day)
    bare = re.fullmatch(r"(\d{1,2})[号日]", token)
    if bare:
        month = month_hint if month_hint is not None else base.month
        return _fill_year(base, None, month, int(bare.group(1)))
    raise ValidationError(f"认不出这个日期：{token}")


def _fill_year(base: date, year: int | None, month: int, day: int) -> date:
    """没写年份时按最近的日子推（跨年不会算错）。"""
    if year is not None:
        return date(year, month, day)
    candidate = date(base.year, month, day)
    if (candidate - base).days > 200:
        candidate = date(base.year - 1, month, day)
    elif (base - candidate).days > 200:
        candidate = date(base.year + 1, month, day)
    return candidate


_DOT_DATE_RANGE_RE = re.compile(
    r"(?<![\d.])(?:(?P<y1>\d{4})\.)?(?P<m1>\d{1,2})\.(?P<d1>\d{1,2})"
    r"\s*(?:到|至|~|～|-|—|－)\s*"
    r"(?:(?P<y2>\d{4})\.)?(?P<m2>\d{1,2})\.(?P<d2>\d{1,2})(?![\d.])"
)
_DOT_DATE_TAIL_RE = re.compile(
    r"(?<![\d.])(?:(?P<y>\d{4})\.)?(?P<m>\d{1,2})\.(?P<d>\d{1,2})"
    r"\s*(?:到|至|~|～|-|—|－)\s*(?P<d2>\d{1,2})(?![\d.])"
)
_DOT_DATE_SUFFIX_RE = re.compile(
    r"(?<![\d.])(?:(?P<y>\d{4})\.)?(?P<m>\d{1,2})\.(?P<d>\d{1,2})\s*[号日]"
)
_DOT_DATE_YEAR_RE = re.compile(r"(?<![\d.])(?P<y>\d{4})\.(?P<m>\d{1,2})\.(?P<d>\d{1,2})(?![\d.])")
# 裸的「11.13」：既可能是日期也可能是小数金额，所以只在前文不是金额词、后面不接元/块时当日期
_DOT_DATE_BARE_RE = re.compile(
    r"(?<![\d.])(?<!路费)(?<!住宿)(?<!酒店)(?<!车费)(?<!花了)(?<!一共)(?<!合计)(?<!金额)(?<!¥)(?<!￥)"
    r"(?:(?P<y>\d{4})\.)?(?P<m>\d{1,2})\.(?P<d>\d{1,2})(?![\d.元块%])"
)


def _dot_parts_ok(year: str | None, month: str, day: str) -> bool:
    try:
        month_i, day_i = int(month), int(day)
    except (TypeError, ValueError):
        return False
    return 1 <= month_i <= 12 and 1 <= day_i <= 31


def normalize_dot_dates(text: str) -> str:
    """把「11.13」「11.13到15」「2026.11.13」换成「11月13号」这种写法。

    只认能确定是日期的形状（带年份、带「号/日」、或成对出现/带范围），
    免得把小数金额（如 329.9）误当成日期。
    """

    def with_year(year: str | None, month: str, day: str) -> str:
        prefix = f"{year}年" if year else ""
        return f"{prefix}{int(month)}月{int(day)}号"

    def range_repl(match: re.Match) -> str:
        if not (_dot_parts_ok(match.group("y1"), match.group("m1"), match.group("d1"))
                and _dot_parts_ok(match.group("y2"), match.group("m2"), match.group("d2"))):
            return match.group(0)
        return (
            with_year(match.group("y1"), match.group("m1"), match.group("d1"))
            + "到"
            + with_year(match.group("y2"), match.group("m2"), match.group("d2"))
        )

    def tail_repl(match: re.Match) -> str:
        if not (_dot_parts_ok(match.group("y"), match.group("m"), match.group("d"))
                and _dot_parts_ok(match.group("y"), match.group("m"), match.group("d2"))):
            return match.group(0)
        return with_year(match.group("y"), match.group("m"), match.group("d")) + "到" + f"{int(match.group('d2'))}号"

    def suffix_repl(match: re.Match) -> str:
        if not _dot_parts_ok(match.group("y"), match.group("m"), match.group("d")):
            return match.group(0)
        return with_year(match.group("y"), match.group("m"), match.group("d"))

    def year_repl(match: re.Match) -> str:
        if not _dot_parts_ok(match.group("y"), match.group("m"), match.group("d")):
            return match.group(0)
        return with_year(match.group("y"), match.group("m"), match.group("d"))

    text = _DOT_DATE_RANGE_RE.sub(range_repl, text)
    text = _DOT_DATE_SUFFIX_RE.sub(suffix_repl, text)
    text = _DOT_DATE_YEAR_RE.sub(year_repl, text)
    text = _DOT_DATE_TAIL_RE.sub(tail_repl, text)
    text = _DOT_DATE_BARE_RE.sub(year_repl, text)
    return text


def _clean_expense_note(text: str) -> str:
    note = text
    for word in _EXPENSE_FILLER:
        note = note.replace(word, "")
    note = re.sub(r"[\s，,。;；:：、!！?？]+", "", note)
    if len(note) < 2:  # 单个字基本都是「住 / 花」这类口头语
        return ""
    return note[:40]


def _expense_dates_in(text: str, base: date) -> list[tuple[date, date]]:
    """找出文字里的日期（含「A 到 B」这种段）。"""
    dates: list[tuple[date, date]] = []
    for match in _EXPENSE_RANGE_RE.finditer(text):
        first = _parse_date_token(match.group("a"), base)
        if match.group("b"):
            second = _parse_date_token(match.group("b"), base, month_hint=first.month)
            if second < first:
                second = date(
                    second.year + (1 if second.month < first.month else 0), second.month, second.day
                )
            dates.append((first, second))
        else:
            dates.append((first, first))
    return dates


def _expense_amount_in(text: str) -> tuple[float, str]:
    """把日期文字抠掉后，把最后（优先带「元 / 块」）的数字当金额。返回金额和剩余文字。"""
    pairs = list(_EXPENSE_RANGE_RE.finditer(text))
    rest = text
    for match in sorted(pairs, key=lambda m: -m.start()):
        rest = rest[: match.start()] + " " + rest[match.end():]
    amounts = []
    for match in _EXPENSE_AMOUNT_RE.finditer(rest):
        amounts.append((float(match.group(1)), bool(match.group(2)), match))
    if not amounts:
        return None, rest
    with_unit = [item for item in amounts if item[1]]
    value, _, match = (with_unit or amounts)[-1]
    rest = rest[: match.start()] + " " + rest[match.end():]
    return _expense_amount(value), rest


def parse_expense_text(text: str, today: date | None = None) -> tuple[list[dict], list[str]]:
    """把一句话拆成若干条报销（不含 id）。认不出就抛 ValidationError 说明缺什么。"""
    base = today or date.today()
    warnings: list[str] = []
    raw = normalize_dot_dates(normalize_cn_numbers(str(text or "").strip()))
    if not raw:
        raise ValidationError("没听到内容，举个例：11月3号到5号路费100，4号酒店20")
    segments = [seg.strip() for seg in re.split(r"[，,、;；。\n]+", raw) if seg.strip()]
    infos: list[dict] = []
    for seg in segments:
        infos.append(
            {
                "seg": seg,
                "kind": _detect_expense_kind(seg),
                "dates": _expense_dates_in(seg, base),
                "borrowed": False,
            }
        )

    kind_indexes = [i for i, info in enumerate(infos) if info["kind"]]
    if not kind_indexes:
        raise ValidationError(
            f"「{raw}」没看出是路费还是住宿——说「路费」或「住宿 / 酒店」就行"
        )
    # 只有日期没有类型的段落（「路费100，11月3号到5号」里的后半句）让最近的那条借用
    for idx, info in enumerate(infos):
        if info["kind"] or not info["dates"]:
            continue
        targets = [i for i in kind_indexes if not infos[i]["dates"] and not infos[i]["borrowed"]]
        if not targets:
            continue
        nearest = sorted(targets, key=lambda i: abs(i - idx))[0]
        infos[nearest]["dates"] = info["dates"]
        infos[nearest]["borrowed"] = True

    items: list[dict] = []
    for info in infos:
        seg, kind = info["seg"], info["kind"]
        if not kind:
            if info["dates"] and not info["borrowed"]:
                warnings.append(f"「{seg}」只有日期没说是路费还是住宿，跳过了")
            continue
        if not info["dates"]:
            raise ValidationError(f"「{seg}」没说日期——加上「11月3号」这种")
        first_day = min(start for start, _ in info["dates"])
        last_day = max(end for _, end in info["dates"])
        amount, note_source = _expense_amount_in(seg)
        if amount is None:
            if re.search(rf"{_CN_NUM_WIDE}\s*(块|元)", seg):
                raise ValidationError(
                    f"「{seg}」的金额请用数字写（比如 100）——中文数字容易算错"
                )
            raise ValidationError(f"「{seg}」没说金额——加上「100」或「100块」")
        for word in _EXPENSE_TRAVEL_WORDS + _EXPENSE_LODGING_WORDS:
            note_source = note_source.replace(word, "")
        explicit = _EXPENSE_NOTE_RE.search(seg)
        note = _clean_expense_note(explicit.group(1) if explicit else note_source)
        if len(info["dates"]) > 1:
            warnings.append(f"「{seg}」里有好几段日期，按最早到最晚算了")

        if kind == "travel":
            items.append(
                {
                    "kind": "travel",
                    "from": first_day.isoformat(),
                    "to": last_day.isoformat(),
                    "amount": amount,
                    "note": note,
                }
            )
        else:
            nights = (last_day - first_day).days + 1
            if nights > 1:
                warnings.append(
                    f"住宿 {first_day.isoformat()}~{last_day.isoformat()} 给了日期段，"
                    f"按每晚 {format_money(amount)} 拆成 {nights} 条"
                )
            for offset in range(nights):
                items.append(
                    {
                        "kind": "lodging",
                        "date": (first_day + timedelta(days=offset)).isoformat(),
                        "amount": amount,
                        "note": note,
                    }
                )
    if not items:
        raise ValidationError(f"「{raw}」里没凑出完整的报销记录（要日期 + 类型 + 金额）")
    return items, warnings


def add_expenses_from_text(data: dict, text: str, today: date | None = None) -> tuple[list[dict], list[str]]:
    """一句话 → 多条报销，直接写进 data（调用方负责保存）。"""
    items, warnings = parse_expense_text(text, today)
    created: list[dict] = []
    for item in items:
        expense, more = add_expense(
            data,
            item["kind"],
            amount=item["amount"],
            date_value=item.get("date"),
            from_value=item.get("from"),
            to_value=item.get("to"),
            note=item.get("note", ""),
        )
        created.append(expense)
        warnings.extend(more)
    return created, warnings


# --------------------------------------------------------------------------
# 一句话记课时（自然语言）
#   「11月3号下午2点到3点半教了张三初二数学」
#   课时费不用报，按规则自动算；说到的金额会被忽略并提醒。
# --------------------------------------------------------------------------
LESSON_SUBJECT_WORDS = (
    "数学", "语文", "英语", "物理", "化学", "生物", "政治", "历史", "地理", "科学",
    "信息技术", "信息", "编程", "奥数", "作文", "阅读", "口语", "听力", "语法",
    "钢琴", "美术", "音乐", "体育", "书法", "思维", "综合",
)
_LESSON_TIME_TOKEN = (
    r"(?:凌晨|早上|上午|中午|下午|傍晚|晚上|今晚)?\s*"
    r"\d{1,2}(?::\d{1,2}|点(?:半|\d{1,2}分?)?|点)"
)
_LESSON_TIME_RE = re.compile(
    rf"(?P<a>{_LESSON_TIME_TOKEN})\s*(?:到|至|-|~|～|—|－)\s*(?P<b>{_LESSON_TIME_TOKEN})"
)
_LESSON_STOP_WORDS = (
    "教了", "教我", "教", "给", "帮", "上课", "补课", "辅导", "一共", "今天", "上午",
    "下午", "晚上", "中午", "早上", "凌晨", "傍晚", "的", "了", "学生", "同学",
    "和", "跟", "与", "及", "课", "节", "小时", "分钟", "从", "到", "在",
    "家", "线上", "线下", "上课了", "补",
)
# 数词 + 量词不算人名：「两名」「3位」「一个」先把整段抹掉
_LESSON_COUNTER_RE = re.compile(r"[0-9零一二三四五六七八九十几两]+\s*[名位个]")
# 这些是合法的学生名，不能被当成占位词拆掉（「佚名」里的「名」曾经被量词规则吃掉）
_LESSON_PROTECTED_NAMES = ("佚名", "匿名")
_LESSON_GRADE_SORTED = sorted(GRADE_TOKENS, key=len, reverse=True)
# 人名分隔符：顿号/逗号/空白/连词/斜杠/各种括号与引号。
# 括号必须算分隔符：「毛俊杰(初三)」去掉年级后剩下「毛俊杰(」，
# 不拆的话括号会粘在名字上导致认不出学生。
_LESSON_NAME_SPLIT_RE = re.compile(
    r"[、,，;；\s和跟与及/()（）\[\]【】「」『』《》<>·.．。:：!！?？\"'“”‘’]+"
)


def _lesson_grade_in(text: str) -> tuple[str, int]:
    """找年级词：取句子中**最靠前**的那个（同位置取更长的写法）。

    不能只按长度排完取第一个命中的词——那样「初三…初二」两个年级都出现时，
    结果取决于集合的遍历顺序，同样的输入可能给出不同年级。
    """
    best = ("", -1)
    for token in _LESSON_GRADE_SORTED:
        index = text.find(token)
        if index < 0:
            continue
        if best[1] < 0 or index < best[1] or (index == best[1] and len(token) > len(best[0])):
            best = (token, index)
    return best


def _lesson_subject_in(text: str) -> tuple[str, int]:
    best = ("", -1)
    for word in sorted(LESSON_SUBJECT_WORDS, key=len, reverse=True):
        index = text.find(word)
        if index >= 0 and len(word) > len(best[0]):
            best = (word, index)
    return best


def _lesson_names(text: str) -> list[str]:
    """从「教了张三和李四」里抠出名字（已提前删掉日期/时间/科目/年级）。"""
    rest = text
    # 「佚名」「匿名」先用私用区占位符保护起来，等过完量词/停用词清洗再还原
    protected: dict[str, str] = {}
    for index, word in enumerate(_LESSON_PROTECTED_NAMES):
        token = chr(0xE000 + index)
        if word in rest:
            rest = rest.replace(word, token)
            protected[token] = word
    rest = _LESSON_COUNTER_RE.sub(" ", rest)
    for word in _LESSON_STOP_WORDS:
        rest = rest.replace(word, " ")
    # 括号也要当分隔符：「毛俊杰(初三)」里年级被抹掉后会剩下光秃秃的括号，
    # 不拆开的话整段「毛俊杰(」都过不了纯中文的人名校验。
    chunks = [chunk.strip() for chunk in _LESSON_NAME_SPLIT_RE.split(rest) if chunk.strip()]
    names: list[str] = []
    for chunk in chunks:
        restored = "".join(protected.get(char, char) for char in chunk)
        if 2 <= len(restored) <= 4 and re.fullmatch(r"[\u4e00-\u9fa5]+", restored):
            names.append(restored)
    return names


def _lesson_units(raw: str, base: date) -> list[str]:
    """把一句话切成「一节课」为单位的片段。

    一句话里信息常常分散在几个分句（「今天下午2点到3点半，教了张三和李四初三英语」），
    所以按「出现时间段」切块：时间段开头算一节，后面没有时间段的句子补给它；
    只有日期、没有科目年级的句子（「11月4号，」）留给下一节当日期前缀。
    """
    clauses = [clause.strip() for clause in re.split(r"[，,；;。\n]+", raw) if clause.strip()]
    units: list[str] = []
    pending: list[str] = []
    for clause in clauses:
        has_time = bool(_LESSON_TIME_RE.search(clause))
        has_date = bool(_expense_dates_in(clause, base))
        has_body = bool(_lesson_subject_in(clause)[0]) or bool(_lesson_grade_in(clause)[0])
        if has_time:
            units.append(" ".join(pending + [clause]).strip())
            pending = []
        elif has_date and not has_body:
            pending.append(clause)
        elif units:
            units[-1] = (units[-1] + " " + clause).strip()
        else:
            pending.append(clause)
    if pending:
        if units:
            units[-1] = (units[-1] + " " + " ".join(pending)).strip()
        else:
            raise ValidationError(f"「{raw}」没看到上课时间——说「下午2点到3点半」这样")
    return units


def parse_lesson_text(text: str, today: date | None = None) -> tuple[list[dict], list[str]]:
    """把一句话拆成课时记录（不含编号）。缺什么就报什么。"""
    base = today or date.today()
    raw = normalize_dot_dates(normalize_cn_numbers(str(text or "").strip()))
    if not raw:
        raise ValidationError("没听到内容，举个例：11月3号下午2点到3点半教了张三初二数学")
    segments = [seg.strip() for seg in re.split(r"[，,;；。\n]+", raw) if seg.strip()]
    items: list[dict] = []
    warnings: list[str] = []
    for seg in _lesson_units(raw, base):
        spans: list[tuple[int, int]] = []
        dates = _expense_dates_in(seg, base)
        date_matches = list(_EXPENSE_RANGE_RE.finditer(seg))
        for match in date_matches:
            spans.append((match.start(), match.end()))
        if not dates:
            warnings.append(f"「{seg}」没说日期，按今天 {base.isoformat()} 算")
            dates = [(base, base)]
        first_day = min(start for start, _ in dates)
        if len(dates) > 1:
            warnings.append(f"「{seg}」里有好几段日期，按最早那天的 {first_day.isoformat()} 算")

        time_match = _LESSON_TIME_RE.search(seg)
        if not time_match:
            raise ValidationError(f"「{seg}」没看到上课时间——说「下午2点到3点半」这样")
        spans.append((time_match.start(), time_match.end()))
        try:
            start, end = parse_time_range(time_match.group(0))
        except LessonError as exc:
            raise ValidationError(f"「{time_match.group(0)}」这个时间看不懂：{exc}") from exc
        if time_minutes(end) <= time_minutes(start):
            raise ValidationError(
                f"「{time_match.group(0)}」结束时间不晚于开始时间（{start}-{end}）"
            )

        subject, subject_index = _lesson_subject_in(seg)
        if not subject:
            raise ValidationError(f"「{seg}」没认出科目——说「数学 / 英语」这种")
        spans.append((subject_index, subject_index + len(subject)))

        grade_token, grade_index = _lesson_grade_in(seg)
        if not grade_token:
            raise ValidationError(f"「{seg}」没认出年级——说「初二 / 高一」这种")
        spans.append((grade_index, grade_index + len(grade_token)))
        grade = normalize_grade(grade_token)
        # 句子里可能出现不止一个年级（两位学生不同年级）：把**所有**年级词都从
        # 「学生名」候选里抹掉，否则第二个年级会被当成学生名。
        for token in _LESSON_GRADE_SORTED:
            cursor = 0
            while True:
                index = seg.find(token, cursor)
                if index < 0:
                    break
                spans.append((index, index + len(token)))
                cursor = index + len(token)
        others = sorted({normalize_grade(t) for t in _LESSON_GRADE_SORTED if t in seg} - {grade})
        if others:
            warnings.append(
                f"「{seg}」里有多个年级（{'/'.join([grade] + others)}），这节按最先出现的「{grade}」记；"
                "一起上课的学生都合在同一条课里"
            )

        chars = list(seg)
        for first, last in spans:
            for i in range(first, min(last, len(chars))):
                chars[i] = " "
        names = _lesson_names("".join(chars))
        if not names:
            raise ValidationError(f"「{seg}」里没认出学生名字——说「教了张三」这样")
        if len(names) > 8:
            warnings.append(f"「{seg}」认出 {len(names)} 个名字，确认一下有没有把别的词当人名")

        if _EXPENSE_AMOUNT_RE.search("".join(chars)):
            warnings.append("句子里有金额——课时费按规则自动算，金额已忽略")

        items.append(
            {
                "date": first_day.isoformat(),
                "start": start,
                "end": end,
                "subject": subject,
                "students": names,
                "grade": grade,
                "note": "",
            }
        )
    if not items:
        raise ValidationError(f"「{raw}」里没凑出完整的课时记录")
    return items, warnings


def _same_lesson_slot(record: dict, item: dict) -> bool:
    """同一天、同一时间段、同一科目 = 同一节课（学生/年级不同也算同一节）。"""
    return (
        str(record.get("date", "")) == str(item.get("date", ""))
        and str(record.get("start", "")) == str(item.get("start", ""))
        and str(record.get("end", "")) == str(item.get("end", ""))
        and str(record.get("subject", "")) == str(item.get("subject", ""))
    )


def add_lessons_from_text(db: dict, text: str, today: date | None = None, force: bool = False, rule=None):
    """一句话 → 课时记录，直接写进 db（调用方负责保存）。

    同一节课（同一天 + 同一时间段 + 同一科目）的多名学生只算一条：
    - 对话助手按学生/年级分多次调用时，后一次的学生并进已有记录；
    - 一句话里重复写了同一个时间段（只要日期和科目相同）也并进同一条。
    以前不同学生同时段是「各记一条、只给警告」，会把同一节课拆成多门课。
    """
    items, warnings = parse_lesson_text(text, today)
    records: list[dict] = []
    seen_ids: set[str] = set()
    for item in items:
        existing = next(
            (rec for rec in db.get("records", []) if _same_lesson_slot(rec, item)),
            None,
        )
        if existing is not None:
            current = list(existing.get("students") or [])
            added = [name for name in item["students"] if name not in current]
            if added:
                existing["students"] = current + added
                existing["updated_at"] = now_iso()
                warnings.append(
                    f"同一时间段已有这节课（{existing.get('id')}），已把 {'、'.join(added)} 并入，"
                    f"共 {len(existing['students'])} 人"
                )
                item_grade = str(item.get("grade") or "")
                existing_grade = str(existing.get("grade") or "")
                if item_grade and not existing_grade:
                    existing["grade"] = item_grade
                elif item_grade and existing_grade and item_grade != existing_grade:
                    warnings.append(
                        f"这节按最早记的年级「{existing_grade}」算，"
                        f"{'、'.join(added)} 的「{item_grade}」不再单独成课"
                    )
            else:
                warnings.append(
                    f"同一时间段的这节课已经记过了（{existing.get('id')}），没有重复记"
                )
            if existing.get("id") not in seen_ids:
                seen_ids.add(existing.get("id"))
                records.append(existing)
            continue

        record, more = add_record(
            db,
            item["date"],
            start=item["start"],
            end=item["end"],
            subject=item["subject"],
            students=item["students"],
            grade=item["grade"],
            note=item["note"],
            force=force,
            rule=rule,
        )
        warnings.extend(more)
        if record.get("id") not in seen_ids:
            seen_ids.add(record.get("id"))
            records.append(record)
    return records, warnings


def lesson_add_message(before: dict, records: list[dict]) -> str:
    """一句话记课后的提示语：分清「新记了」和「并进同一时间段已有的课」。"""
    added = [rec for rec in records if str(rec.get("id")) not in before]
    merged = [rec for rec in records if str(rec.get("id")) in before]
    changed = [
        rec for rec in merged
        if before.get(str(rec.get("id"))) != list(rec.get("students") or [])
    ]
    unchanged = [
        rec for rec in merged
        if before.get(str(rec.get("id"))) == list(rec.get("students") or [])
    ]
    parts: list[str] = []
    if added:
        parts.append(f"记好了 {len(added)} 节")
    if changed:
        parts.append(f"同一时间段的 {len(changed)} 节已并入新的学生")
    if unchanged:
        parts.append(f"同一时间段的 {len(unchanged)} 节已经记过，没有重复记")
    return "；".join(parts) or "记好了"


# --------------------------------------------------------------------------
# 一句话删除（「11月30号的删除」「11月30号张三那节删掉」）
# --------------------------------------------------------------------------
_DELETE_WORDS_RE = re.compile(r"(删除|删掉|删了|删去|删|去掉|移除|作废|撤销)")


def is_delete_request(text: str) -> bool:
    """这句话是不是要删记录（而不是记一笔）。"""
    return bool(_DELETE_WORDS_RE.search(str(text or "")))


def _strip_delete_words(text: str) -> str:
    text = _DELETE_WORDS_RE.sub(" ", text)
    return re.sub(r"[，,。;；\s]+", " ", text).strip()


def parse_lesson_delete(text: str, today: date | None = None) -> dict:
    """从「11月30号的删除」里取出要删的条件（日期段 + 可选的学生/科目/年级/时间）。"""
    base = today or date.today()
    raw = normalize_dot_dates(normalize_cn_numbers(str(text or "").strip()))
    if not raw:
        raise ValidationError("删除要说明删哪天，比如「11月30号的删除」")
    dates = _expense_dates_in(raw, base)
    if not dates:
        raise ValidationError(f"「{raw}」没说是哪天的——加上「11月30号」这种")
    first_day = min(start for start, _ in dates)
    last_day = max(end for _, end in dates)

    spans: list[tuple[int, int]] = []
    for match in _EXPENSE_RANGE_RE.finditer(raw):
        spans.append((match.start(), match.end()))
    time_match = _LESSON_TIME_RE.search(raw)
    start = end = ""
    if time_match:
        spans.append((time_match.start(), time_match.end()))
        start, end = parse_time_range(time_match.group(0))
    subject, subject_index = _lesson_subject_in(raw)
    if subject:
        spans.append((subject_index, subject_index + len(subject)))
    grade_token, grade_index = _lesson_grade_in(raw)
    if grade_token:
        spans.append((grade_index, grade_index + len(grade_token)))

    chars = list(raw)
    for first, last in spans:
        for i in range(first, min(last, len(chars))):
            chars[i] = " "
    names = _lesson_names(_strip_delete_words("".join(chars)))
    return {
        "from": first_day,
        "to": last_day,
        "students": names,
        "subject": subject,
        "grade": normalize_grade(grade_token) if grade_token else "",
        "start": start,
        "end": end,
    }


def match_lessons(db: dict, filters: dict) -> list[dict]:
    """按条件挑出要删的课时（日期段 + 可选学生/科目/年级/时间段）。"""
    first = filters["from"].isoformat()
    last = filters["to"].isoformat()
    picked: list[dict] = []
    for record in db.get("records", []):
        day = str(record.get("date", ""))
        if not (first <= day <= last):
            continue
        if filters.get("students") and not set(filters["students"]) & set(record.get("students", [])):
            continue
        if filters.get("subject") and str(record.get("subject", "")) != filters["subject"]:
            continue
        if filters.get("grade") and str(record.get("grade", "")) != filters["grade"]:
            continue
        if filters.get("start") and filters.get("end"):
            try:
                if not (
                    time_minutes(record["start"]) < time_minutes(filters["end"])
                    and time_minutes(filters["start"]) < time_minutes(record["end"])
                ):
                    continue
            except (KeyError, ValueError):
                continue
        picked.append(record)
    return sorted(picked, key=record_key)


def delete_lessons(db: dict, records: list[dict]) -> list[dict]:
    """从库里删掉这些记录，返回删掉的列表。"""
    ids = {record.get("id") for record in records}
    removed = [record for record in db.get("records", []) if record.get("id") in ids]
    db["records"] = [record for record in db.get("records", []) if record.get("id") not in ids]
    return removed


def parse_expense_delete(text: str, today: date | None = None) -> dict:
    """报销侧的删除条件：日期段 + 可选类型（路费/住宿）。"""
    base = today or date.today()
    raw = normalize_dot_dates(normalize_cn_numbers(str(text or "").strip()))
    if not raw:
        raise ValidationError("删除要说明删哪天的报销，比如「11月4号酒店删除」")
    dates = _expense_dates_in(raw, base)
    if not dates:
        raise ValidationError(f"「{raw}」没说是哪天的——加上「11月4号」这种")
    return {
        "from": min(start for start, _ in dates),
        "to": max(end for _, end in dates),
        "kind": _detect_expense_kind(raw) or "",
    }


def match_expenses(expenses: list[dict], filters: dict) -> list[dict]:
    picked = []
    for expense in expenses:
        if not _expense_ok(expense):
            continue
        if filters.get("kind") and expense.get("kind") != filters["kind"]:
            continue
        if not expense_in_range(expense, filters["from"], filters["to"]):
            continue
        picked.append(expense)
    return sorted(picked, key=_expense_sort_key)


def render_expenses_md(expenses: list[dict], start: date | None = None, end: date | None = None) -> str:
    picked = [exp for exp in expenses if expense_in_range(exp, start, end)]
    picked.sort(key=lambda exp: (expense_span(exp)[0], str(exp.get("id", ""))))
    stats = summarize_expenses(picked)
    if start or end:
        title = f"{start.isoformat() if start else '最早'} ~ {end.isoformat() if end else '最新'} 报销"
    else:
        title = "全部报销"
    lines = [f"**{title}**", ""]
    if not picked:
        return "\n".join(lines + ["_这段时间没有报销记录。_"])
    lines.append("| 编号 | 类型 | 日期 | 天数 | 金额 | 备注 |")
    lines.append("|---|---|---|---|---|---|")
    for exp in picked:
        first, last = expense_span(exp)
        span = f"{first.isoformat()} ~ {last.isoformat()}" if exp["kind"] == "travel" else first.isoformat()
        days = len(expense_days(exp)) if exp["kind"] == "travel" else 1
        lines.append(
            "| {} | {} | {} | {} | {} | {} |".format(
                _md_cell(exp.get("id", "")),
                EXPENSE_LABELS.get(exp.get("kind"), "?"),
                span,
                days,
                format_money(exp.get("amount")),
                _md_cell(exp.get("note", "")),
            )
        )
    lines.append("")
    lines.append(
        f"共 {len(picked)} 条 · 路费 {format_money(stats['travel'])}（{stats['travel_days']} 天）"
        f" · 住宿 {format_money(stats['lodging'])}（{stats['nights']} 晚）"
        f" · 合计 {format_money(stats['total'])}"
    )
    return "\n".join(lines)


# --------------------------------------------------------------------------
# Markdown 渲染
# --------------------------------------------------------------------------
def _md_cell(value) -> str:
    return str(value).replace("|", "\\|").replace("\n", " ").strip()


def _hours_text(minutes: int) -> str:
    if minutes < 60:
        return f"{minutes} 分钟"
    return f"{minutes / 60:.2f}".rstrip("0").rstrip(".") + " 小时"


def _stats_line(stats: dict) -> str:
    line = (
        f"共 {stats['sessions']} 节 · {stats['students']} 人次 · "
        f"合计 {_hours_text(stats['minutes'])}"
    )
    if stats["priced"]:
        line += f" · 课时费 {format_money(stats['amount'])}"
        if stats["unpriced"]:
            line += f"（另有 {stats['unpriced']} 节待定价）"
    elif stats["unpriced"]:
        line += " · 课时费 待定价"
    return line


def render_day_md(records: list[dict], day: date, pricing: dict | None = None) -> str:
    lines = [f"**{day.year}年{day.month}月{day.day}日（{weekday_cn(day)}）课时表**", ""]
    if not records:
        lines.append("_当日暂无课时记录。_")
        return "\n".join(lines)
    lines.append("| 时间 | 科目 | 学生 | 年级 | 时长 | 课时费 | 备注 |")
    lines.append("|---|---|---|---|---|---|---|")
    for rec in records:
        price = compute_price(rec, pricing)
        lines.append(
            "| {time} | {subject} | {students} | {grade} | {duration} | {price} | {note} |".format(
                time=_md_cell(f"{rec['start']}-{rec['end']}"),
                subject=_md_cell(rec.get("subject", "")),
                students=_md_cell("、".join(rec.get("students", []))),
                grade=_md_cell(rec.get("grade", "")),
                duration=f"{duration_minutes(rec)} 分钟",
                price=format_money(price["total"]),
                note=_md_cell(rec.get("note", "")),
            )
        )
    lines.append("")
    lines.append(_stats_line(summarize(records, pricing)))
    return "\n".join(lines)


def render_range_md(records: list[dict], start_day: date, end_day: date, pricing: dict | None = None) -> str:
    lines = [
        f"**{start_day.isoformat()} ~ {end_day.isoformat()} 课时记录（{len(records)} 节）**",
        "",
    ]
    if not records:
        lines.append("_该时间段暂无课时记录。_")
        return "\n".join(lines)
    lines.append("| 日期 | 时间 | 科目 | 学生 | 年级 | 时长 | 课时费 | 备注 |")
    lines.append("|---|---|---|---|---|---|---|---|")
    for rec in records:
        price = compute_price(rec, pricing)
        lines.append(
            "| {date} | {time} | {subject} | {students} | {grade} | {duration} | {price} | {note} |".format(
                date=_md_cell(rec.get("date", "")),
                time=_md_cell(f"{rec['start']}-{rec['end']}"),
                subject=_md_cell(rec.get("subject", "")),
                students=_md_cell("、".join(rec.get("students", []))),
                grade=_md_cell(rec.get("grade", "")),
                duration=f"{duration_minutes(rec)} 分钟",
                price=format_money(price["total"]),
                note=_md_cell(rec.get("note", "")),
            )
        )
    lines.append("")
    lines.append(_stats_line(summarize(records, pricing)))
    return "\n".join(lines)


# --------------------------------------------------------------------------
# Excel 导出
# --------------------------------------------------------------------------
def _require_openpyxl() -> None:
    if not OPENPYXL_OK:
        raise LessonError(
            "导出 Excel 需要 openpyxl"
            f"（当前 Python：{sys.executable}，{sys.version.split()[0]}；导入错误：{OPENPYXL_ERROR or '未知'}）"
            "，请使用装了 openpyxl 的 Python 运行（见 README）"
        )


def _thin():
    side = Side(style="thin", color="A6A6A6")
    return Border(left=side, right=side, top=side, bottom=side)


def day_export_path(export_dir, day: date) -> Path:
    return Path(export_dir) / f"课时表-{day.isoformat()}.xlsx"


def master_export_path(export_dir) -> Path:
    return Path(export_dir) / "课时表-总表.xlsx"


def export_day_xlsx(records: list[dict], day: date, path, pricing: dict | None = None) -> Path:
    _require_openpyxl()
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)

    wb = Workbook()
    ws = wb.active
    ws.title = day.strftime("%m-%d")
    ws.sheet_view.showGridLines = False

    headers = ["时间", "科目", "学生", "年级", "时长(分钟)", "课时费", "备注"]
    widths = [18, 14, 26, 10, 12, 12, 30]
    for index, width in enumerate(widths, start=1):
        ws.column_dimensions[chr(64 + index)].width = width

    last_col = len(headers)
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=last_col)
    title = ws.cell(
        row=1,
        column=1,
        value=f"{day.year}年{day.month}月{day.day}日（{weekday_cn(day)}）课时表",
    )
    title.font = Font(name=FONT_NAME, size=16, bold=True)
    title.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 34

    border = _thin()
    header_fill = PatternFill("solid", fgColor="D9E2F3")
    for col, text in enumerate(headers, start=1):
        cell = ws.cell(row=2, column=col, value=text)
        cell.font = Font(name=FONT_NAME, size=11, bold=True)
        cell.fill = header_fill
        cell.border = border
        cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[2].height = 24

    if records:
        for offset, rec in enumerate(records):
            row = 3 + offset
            price = compute_price(rec, pricing)
            values = [
                f"{rec['start']}-{rec['end']}",
                rec.get("subject", ""),
                "、".join(rec.get("students", [])),
                rec.get("grade", ""),
                duration_minutes(rec),
                price["total"] if price["total"] is not None else "待定价",
                rec.get("note", ""),
            ]
            for col, value in enumerate(values, start=1):
                cell = ws.cell(row=row, column=col, value=value)
                cell.border = border
                cell.font = Font(name=FONT_NAME, size=11)
                cell.alignment = Alignment(
                    horizontal="left" if col == 7 else "center",
                    vertical="center",
                    wrap_text=(col == 7),
                )
                if col == 6 and isinstance(value, (int, float)):
                    cell.number_format = "¥#,##0.00"
            ws.row_dimensions[row].height = 22
        footer_row = 3 + len(records)
    else:
        ws.merge_cells(start_row=3, start_column=1, end_row=3, end_column=last_col)
        empty = ws.cell(row=3, column=1, value="当日暂无课时")
        empty.font = Font(name=FONT_NAME, size=11, italic=True, color="808080")
        empty.alignment = Alignment(horizontal="center", vertical="center")
        for col in range(1, last_col + 1):
            ws.cell(row=3, column=col).border = border
        ws.row_dimensions[3].height = 24
        footer_row = 4

    stats = summarize(records, pricing)
    ws.merge_cells(start_row=footer_row, start_column=1, end_row=footer_row, end_column=last_col)
    footer = ws.cell(row=footer_row, column=1, value=_stats_line(stats))
    footer.font = Font(name=FONT_NAME, size=11, bold=True)
    footer.fill = PatternFill("solid", fgColor="F2F2F2")
    footer.alignment = Alignment(horizontal="center", vertical="center")
    for col in range(1, last_col + 1):
        ws.cell(row=footer_row, column=col).border = border
    ws.row_dimensions[footer_row].height = 24

    ws.freeze_panes = "A3"
    ws.print_title_rows = "1:2"
    ws.print_area = f"A1:{chr(64 + last_col)}{footer_row}"
    ws.page_setup.orientation = "portrait"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)

    wb.save(path)
    return path


def _master_stats_line(stats: dict, travel: float = 0.0, lodging: float = 0.0) -> str:
    """总表最后一行的合计文案（跟页面底部一致）。"""
    parts = [f"共 {stats['sessions']} 节", f"合计 {_hours_text(stats['minutes'])}"]
    if stats["priced"]:
        text = f"课时费 {format_money(stats['amount'])}"
        if stats["unpriced"]:
            text += f"（另有 {stats['unpriced']} 节待定价）"
        parts.append(text)
    elif stats["unpriced"]:
        parts.append("课时费 待定价")
    if travel > 0:
        parts.append(f"路费 {format_money(travel)}")
    if lodging > 0:
        parts.append(f"住宿 {format_money(lodging)}")
    if travel > 0 or lodging > 0:
        parts.append(f"全部合计 {format_money(stats['amount'] + travel + lodging)}")
    return " · ".join(parts)


EXCEL_COLUMNS = [
    ("date", "日期", 12),
    ("week", "星期", 7),
    ("time", "时间段", 18),
    ("subject", "科目", 14),
    ("students", "学生", 26),
    ("grade", "年级", 10),
    ("duration", "时长(分钟)", 12),
    ("rule", "规则", 14),
    ("price", "课时费", 12),
    ("note", "备注", 26),
    ("id", "编号", 14),
    ("lodging", "住宿费", 12),
    ("travel", "路费", 12),
]
EXCEL_MONEY_COLUMNS = {"price", "lodging", "travel"}
EXCEL_LEFT_COLUMNS = {"students", "note", "rule"}


def _excel_columns(columns: dict | None) -> list[tuple[str, str, int]]:
    """按页面「显示列」的勾选筛出要导出的列（日期固定保留）。"""
    chosen = columns or {}
    specs: list[tuple[str, str, int]] = []
    for key, label, width in EXCEL_COLUMNS:
        if key != "date" and chosen.get(key) is False:
            continue
        specs.append((key, label, width))
    return specs


def build_master_workbook(
    db: dict,
    pricing: dict | None = None,
    records: list[dict] | None = None,
    with_total: bool = False,
    expenses: list[dict] | None = None,
    columns: dict | None = None,
):
    """生成总表工作簿（跟页面同样的排版：同一天的课合并、路费跨天合并、住宿按天）。

    records 给定时只包含这些记录；expenses 是报销记录；columns 是页面「显示列」的勾选。
    """
    _require_openpyxl()
    if records is None:
        records = db.get("records", [])
    expenses = expenses or []
    specs = _excel_columns(columns)
    position = {key: index + 1 for index, (key, _label, _width) in enumerate(specs)}

    wb = Workbook()
    ws = wb.active
    ws.title = "全部记录"
    ws.sheet_view.showGridLines = False

    for index, (_key, _label, width) in enumerate(specs, start=1):
        ws.column_dimensions[chr(64 + index)].width = width

    border = _thin()
    header_fill = PatternFill("solid", fgColor="D9E2F3")
    for col, (_key, label, _width) in enumerate(specs, start=1):
        cell = ws.cell(row=1, column=col, value=label)
        cell.font = Font(name=FONT_NAME, size=11, bold=True)
        cell.fill = header_fill
        cell.border = border
        cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 24

    # ── 行模型：课时行 + 只有住宿没有课的天 ──
    rows: list[dict] = []
    for rec in sorted(records, key=record_key):
        rows.append({"record": rec, "date": str(rec.get("date", ""))})
    lodging_by_day: dict[str, float] = {}
    travels: list[dict] = []
    for exp in expenses:
        if exp.get("kind") == "travel":
            travels.append(exp)
            continue
        day = str(exp.get("date", "")).strip()
        if day:
            lodging_by_day[day] = round(lodging_by_day.get(day, 0.0) + float(exp.get("amount") or 0), 2)
    lesson_days = {row["date"] for row in rows}
    if rows:
        first_day, last_day = rows[0]["date"], rows[-1]["date"]
        for day in sorted(lodging_by_day):
            if day in lesson_days or day < first_day or day > last_day:
                continue
            rows.append({"record": None, "date": day})
    rows.sort(key=lambda row: (row["date"], str(row["record"]["start"]) if row["record"] else ""))

    day_groups: list[tuple[int, int, str]] = []
    index = 0
    while index < len(rows):
        day = rows[index]["date"]
        end = index
        while end + 1 < len(rows) and rows[end + 1]["date"] == day:
            end += 1
        day_groups.append((index, end, day))
        index = end + 1

    travel_span: dict[int, tuple[int, dict]] = {}
    for exp in travels:
        first = str(exp.get("from", "")).strip()
        last = str(exp.get("to") or exp.get("from") or "").strip()
        covered_rows = [i for i, row in enumerate(rows) if first <= row["date"] <= last]
        if not covered_rows:
            continue
        start, end = covered_rows[0], covered_rows[-1]
        if start in travel_span:
            continue
        travel_span[start] = (end, exp)

    travel_total = 0.0
    for offset, row in enumerate(rows):
        excel_row = 2 + offset
        rec = row["record"]
        day_text = row["date"]
        try:
            weekday = weekday_cn(date.fromisoformat(day_text))
        except (ValueError, TypeError):
            weekday = ""
        values: dict[str, object] = {"date": day_text, "week": weekday}
        if rec:
            try:
                duration = duration_minutes(rec) if rec.get("start") and rec.get("end") else ""
            except (KeyError, ValueError, TypeError):
                duration = ""
            price = compute_price(rec, pricing)
            rule_info = price.get("rule")
            values.update(
                {
                    "time": f"{rec.get('start', '')}-{rec.get('end', '')}",
                    "subject": rec.get("subject", ""),
                    "students": "、".join(rec.get("students", [])),
                    "grade": rec.get("grade", ""),
                    "duration": duration,
                    "rule": (rule_info or {}).get("name") or "默认",
                    "price": price["total"] if price["total"] is not None else "待定价",
                    "note": rec.get("note", ""),
                }
            )
        else:
            values.update({"time": "", "subject": "", "students": "", "grade": "",
                           "duration": "", "rule": "", "price": "", "note": ""})

        if offset in travel_span:
            end_row, exp = travel_span[offset]
            amount = round(float(exp.get("amount") or 0), 2)
            values["travel"] = amount
            travel_total += amount
            travel_col = position.get("travel")
            if travel_col and end_row > offset:
                ws.merge_cells(start_row=excel_row, start_column=travel_col,
                               end_row=2 + end_row, end_column=travel_col)

        for key, _label, _width in specs:
            if key not in values:
                continue
            cell = ws.cell(row=excel_row, column=position[key], value=values[key])
            cell.border = border
            cell.font = Font(name=FONT_NAME, size=11)
            cell.alignment = Alignment(
                horizontal="left" if key in EXCEL_LEFT_COLUMNS else "center",
                vertical="center",
                wrap_text=(key == "note"),
            )
            if key in EXCEL_MONEY_COLUMNS and isinstance(values[key], (int, float)):
                cell.number_format = "¥#,##0.00"
            if key in ("lodging", "travel") and values.get(key) is not None:
                cell.font = Font(name=FONT_NAME, size=11, bold=True)

    lodging_total = 0.0
    for start, end, day in day_groups:
        excel_start = 2 + start
        excel_end = 2 + end
        if day in lodging_by_day:
            amount = lodging_by_day[day]
            lodging_total += amount
            col = position.get("lodging")
            if col:
                cell = ws.cell(row=excel_start, column=col, value=amount)
                cell.number_format = "¥#,##0.00"
                cell.border = border
                cell.font = Font(name=FONT_NAME, size=11, bold=True)
                cell.alignment = Alignment(horizontal="center", vertical="center")
        if end > start:
            for key in ("date", "week", "lodging", "id"):
                col = position.get(key)
                if not col:
                    continue
                ws.merge_cells(start_row=excel_start, start_column=col, end_row=excel_end, end_column=col)
                ws.cell(row=excel_start, column=col).alignment = Alignment(
                    horizontal="center", vertical="center")
        if rows[start]["record"]:
            col = position.get("id")
            if col:
                first_id = str(rows[start]["record"].get("id", ""))
                cell = ws.cell(row=excel_start, column=col, value=first_id.split("-")[0])
                cell.alignment = Alignment(horizontal="center", vertical="center")
                cell.font = Font(name=FONT_NAME, size=11)

    column_count = len(specs)
    # 合并区域里的每个格子都要有边框，否则 Excel 合并后四周会出现缺口
    for r in range(2, 2 + max(len(rows), 1)):
        for c in range(1, column_count + 1):
            ws.cell(row=r, column=c).border = border
    total_row = 3 if not rows else 2 + len(rows)
    if not rows:
        ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max(column_count, 1))
        empty = ws.cell(row=2, column=1, value="暂无记录")
        empty.font = Font(name=FONT_NAME, size=11, italic=True, color="808080")
        empty.alignment = Alignment(horizontal="center", vertical="center")
        for col in range(1, column_count + 1):
            ws.cell(row=2, column=col).border = border
        total_row = 3

    if with_total:
        ws.merge_cells(start_row=total_row, start_column=1, end_row=total_row, end_column=max(column_count, 1))
        footer = ws.cell(row=total_row, column=1, value=_master_stats_line(
            summarize(records, pricing), travel_total, lodging_total))
        footer.font = Font(name=FONT_NAME, size=11, bold=True)
        footer.fill = PatternFill("solid", fgColor="F2F2F2")
        footer.alignment = Alignment(horizontal="center", vertical="center")
        for col in range(1, column_count + 1):
            ws.cell(row=total_row, column=col).border = border
        ws.row_dimensions[total_row].height = 24

    ws.freeze_panes = "A2"
    ws.print_title_rows = "1:1"
    return wb


def export_master_xlsx(
    db: dict,
    path,
    pricing: dict | None = None,
    expenses: list[dict] | None = None,
    columns: dict | None = None,
) -> Path:
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    wb = build_master_workbook(db, pricing, with_total=True, expenses=expenses, columns=columns)
    wb.save(path)
    return path


# --------------------------------------------------------------------------
# 报销 Excel
# --------------------------------------------------------------------------
EXPENSE_MASTER_NAME = "报销总表.xlsx"


def expense_export_path(export_dir, month: str | None = None) -> Path:
    if month:
        return Path(export_dir) / f"报销-{month}.xlsx"
    return Path(export_dir) / EXPENSE_MASTER_NAME


def _expense_sheet(ws, headers: list[str], widths: list[int], title: str, rows: list[list], footer: str = "") -> None:
    ws.sheet_view.showGridLines = False
    for index, width in enumerate(widths, start=1):
        ws.column_dimensions[chr(64 + index)].width = width
    last_col = len(headers)
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=last_col)
    cell = ws.cell(row=1, column=1, value=title)
    cell.font = Font(name=FONT_NAME, size=15, bold=True)
    cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 30

    border = _thin()
    header_fill = PatternFill("solid", fgColor="D9E2F3")
    for col, text in enumerate(headers, start=1):
        head = ws.cell(row=2, column=col, value=text)
        head.font = Font(name=FONT_NAME, size=11, bold=True)
        head.fill = header_fill
        head.border = border
        head.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[2].height = 24

    if rows:
        for offset, values in enumerate(rows):
            row = 3 + offset
            for col, value in enumerate(values, start=1):
                body = ws.cell(row=row, column=col, value=value)
                body.border = border
                body.font = Font(name=FONT_NAME, size=11)
                body.alignment = Alignment(
                    horizontal="center" if col != last_col else "left",
                    vertical="center",
                )
                if isinstance(value, float):
                    body.number_format = "¥#,##0.00"
        total_row = 3 + len(rows)
    else:
        ws.merge_cells(start_row=3, start_column=1, end_row=3, end_column=last_col)
        empty = ws.cell(row=3, column=1, value="暂无记录")
        empty.font = Font(name=FONT_NAME, size=11, italic=True, color="808080")
        empty.alignment = Alignment(horizontal="center", vertical="center")
        total_row = 4

    if footer:
        ws.merge_cells(start_row=total_row, start_column=1, end_row=total_row, end_column=last_col)
        foot = ws.cell(row=total_row, column=1, value=footer)
        foot.font = Font(name=FONT_NAME, size=11, bold=True)
        foot.fill = PatternFill("solid", fgColor="F2F2F2")
        foot.alignment = Alignment(horizontal="center", vertical="center")
        for col in range(1, last_col + 1):
            ws.cell(row=total_row, column=col).border = border
        ws.row_dimensions[total_row].height = 24
    ws.freeze_panes = "A3"


def build_expense_workbook(expenses: list[dict], month: str | None = None):
    _require_openpyxl()
    picked = [exp for exp in expenses if month is None or expense_month(exp) == month]
    picked.sort(key=lambda exp: (expense_span(exp)[0], str(exp.get("id", ""))))
    stats = summarize_expenses(picked)
    travel_rows: list[list] = []
    lodging_rows: list[list] = []
    for exp in picked:
        first, last = expense_span(exp)
        if exp.get("kind") == "travel":
            days = len(expense_days(exp))
            travel_rows.append(
                [
                    str(exp.get("id", "")),
                    first.isoformat(),
                    last.isoformat(),
                    days,
                    round(float(exp.get("amount") or 0), 2),
                    str(exp.get("note", "")),
                ]
            )
        else:
            lodging_rows.append(
                [
                    str(exp.get("id", "")),
                    first.isoformat(),
                    weekday_cn(first),
                    round(float(exp.get("amount") or 0), 2),
                    str(exp.get("note", "")),
                ]
            )

    wb = Workbook()
    ws_travel = wb.active
    ws_travel.title = "路费"
    _expense_sheet(
        ws_travel,
        ["编号", "开始日期", "结束日期", "天数", "金额", "备注"],
        [16, 14, 14, 8, 12, 34],
        f"路费{('（' + month + '）') if month else '（全部）'}",
        travel_rows,
        f"共 {stats['travel_count']} 条 · 覆盖 {stats['travel_days']} 天 · 合计 {format_money(stats['travel'])}",
    )

    ws_lodging = wb.create_sheet("住宿")
    _expense_sheet(
        ws_lodging,
        ["编号", "日期", "星期", "金额", "备注"],
        [16, 14, 10, 12, 34],
        f"住宿{('（' + month + '）') if month else '（全部）'}",
        lodging_rows,
        f"共 {stats['lodging_count']} 晚 · 合计 {format_money(stats['lodging'])}",
    )

    ws_month = wb.create_sheet("月度汇总")
    month_rows = []
    for key, bucket in (stats["by_month"] or {}).items():
        if month is not None and key != month:
            continue
        month_rows.append(
            [key, bucket["travel"], bucket["lodging"], round(bucket["travel"] + bucket["lodging"], 2)]
        )
    month_rows.sort(key=lambda r: r[0])
    _expense_sheet(
        ws_month,
        ["月份", "路费", "住宿", "合计"],
        [14, 14, 14, 14],
        "按月汇总",
        month_rows,
        f"合计：路费 {format_money(stats['travel'])} · 住宿 {format_money(stats['lodging'])}"
        f" · 总计 {format_money(stats['total'])}",
    )
    return wb


def export_expenses_xlsx(expenses: list[dict], path, month: str | None = None) -> Path:
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    build_expense_workbook(expenses, month).save(path)
    return path


# --------------------------------------------------------------------------
# 总览页（模板）
# --------------------------------------------------------------------------
GALLERY_TEMPLATE = r"""<!doctype html>
<html lang="zh-CN">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>课时表总览</title>
<style>
  :root { --ink:#1f2937; --muted:#6b7280; --line:#d7dce4; --head:#dbe5f4; --accent:#2f5597; --bg:#f4f6f9; --card:#fff; --warn:#b45309; }
  * { box-sizing:border-box; }
  body { margin:0; color:var(--ink); background:var(--bg); font-family:"Microsoft YaHei","PingFang SC",system-ui,-apple-system,sans-serif; font-size:14px; }
  header { background:var(--card); border-bottom:1px solid var(--line); padding:18px 26px 14px; }
  .title-row { display:flex; align-items:baseline; gap:12px; flex-wrap:wrap; }
  h1 { margin:0; font-size:20px; letter-spacing:.5px; }
  .updated { color:var(--muted); font-size:12px; }
  .rate-line { color:var(--muted); font-size:12px; margin-top:6px; }
  .stats { display:flex; gap:10px; margin-top:12px; flex-wrap:wrap; }
  .stat { background:#f8fafc; border:1px solid var(--line); border-radius:8px; padding:8px 14px; min-width:96px; }
  .stat b { display:block; font-size:18px; color:var(--accent); }
  .stat span { color:var(--muted); font-size:12px; }
  .toolbar { display:flex; gap:10px; align-items:center; margin-top:12px; flex-wrap:wrap; }
  .toolbar input { flex:1 1 260px; max-width:360px; padding:8px 12px; border:1px solid var(--line); border-radius:6px; font:inherit; }
  .toolbar .spacer { flex:1; }
  .say-bar { display:flex; gap:8px; margin-top:10px; flex-wrap:wrap; }
  .say-bar input { flex:1 1 420px; max-width:680px; padding:8px 12px; border:1px solid var(--line); border-radius:6px; font:inherit; }
  .say-confirm { margin-top:10px; border:1px solid #f3c7c7; background:#fff7f7; border-radius:8px; padding:10px 14px; }
  .say-confirm h4 { margin:0 0 6px; font-size:13px; color:#b91c1c; }
  .say-confirm ul { margin:0 0 8px; padding-left:18px; font-size:13px; line-height:1.7; }
  .say-confirm .actions { display:flex; gap:8px; }
  .say-hint { margin-top:6px; color:var(--muted); font-size:12px; }
  .rule-select { padding:5px 8px; border:1px solid var(--line); border-radius:6px; background:#fff; font:inherit; font-size:13px; max-width:190px; }
  .rule-select.missing { border-color:#f3c7c7; color:#b91c1c; }
  .day-rule-bar { display:flex; gap:8px; align-items:center; flex-wrap:wrap; margin-bottom:12px; padding:8px 12px; background:#f7f9fc; border:1px solid var(--line); border-radius:8px; font-size:13px; }
  .day-rule-bar select { padding:6px 8px; border:1px solid var(--line); border-radius:6px; font:inherit; background:#fff; max-width:240px; }
  .day-rule-bar .hint { margin-left:auto; }
  .date-pick { padding:6px 10px; border:1px solid var(--line); border-radius:6px; background:#fff; font:inherit; cursor:pointer; color:var(--ink); white-space:nowrap; }
  .date-pick:hover { border-color:var(--accent); color:var(--accent); }
  .cal-pop { position:fixed; z-index:200; width:330px; background:#fff; border:1px solid var(--line); border-radius:10px; box-shadow:0 12px 34px rgba(0,0,0,.18); padding:12px; }
  .col-bar { display:flex; gap:10px; align-items:center; flex-wrap:wrap; margin-bottom:10px; font-size:12px; color:var(--muted); }
  .col-bar .col-check { display:inline-flex; align-items:center; gap:4px; cursor:pointer; white-space:nowrap; }
  .col-bar input { margin:0; }
  .all-table td.exp-cell { background:#fbfcfe; font-weight:600; }
  .table-scroll { overflow-x:auto; }
  .all-table { min-width:780px; }
  .all-table th, .all-table td.nowrap { white-space:nowrap; }
  .all-table td.note { white-space:normal; min-width:140px; word-break:break-word; }
  .btn, .tab { border:1px solid var(--line); background:#fff; color:var(--ink); padding:7px 12px; border-radius:6px; cursor:pointer; font:inherit; text-decoration:none; }
  .btn:hover, .tab:hover { border-color:var(--accent); color:var(--accent); }
  .tab.active { background:var(--accent); border-color:var(--accent); color:#fff; }
  main { display:flex; gap:18px; padding:18px 26px 40px; align-items:flex-start; }
  nav { width:230px; flex:0 0 230px; position:sticky; top:12px; }
  .month { margin-bottom:14px; }
  .month h3 { margin:0 0 6px; font-size:12px; color:var(--muted); font-weight:600; letter-spacing:.4px; }
  .date-btn { display:flex; justify-content:space-between; width:100%; background:#fff; border:1px solid var(--line); border-radius:6px; padding:8px 10px; margin-bottom:6px; cursor:pointer; font:inherit; color:var(--ink); }
  .date-btn small { color:var(--muted); }
  .date-btn.active { border-color:var(--accent); box-shadow:inset 3px 0 0 var(--accent); color:var(--accent); }
  section.panel { flex:1; background:#fff; border:1px solid var(--line); border-radius:10px; padding:20px 22px; min-height:240px; }
  .day-head { display:flex; align-items:center; justify-content:space-between; gap:12px; flex-wrap:wrap; margin-bottom:14px; }
  .day-head h2 { margin:0; font-size:17px; }
  .day-actions { display:flex; gap:8px; }
  table { width:100%; border-collapse:collapse; }
  th, td { border:1px solid var(--line); padding:8px 10px; text-align:center; vertical-align:middle; }
  th { background:var(--head); font-weight:600; }
  td.left { text-align:left; }
  tfoot td { background:#fafafa; font-weight:600; }
  .empty { color:var(--muted); text-align:center; padding:48px 10px; line-height:2; }
  .hint { color:var(--muted); font-size:12px; }
  footer { color:var(--muted); font-size:12px; padding:0 26px 28px; }
  .rules-head { display:flex; align-items:baseline; justify-content:space-between; gap:12px; flex-wrap:wrap; margin-bottom:14px; }
  .rules-head h2 { margin:0; font-size:17px; }
  .tier-card { border:1px solid var(--line); border-radius:10px; padding:14px 16px; margin-bottom:12px; background:#fbfcfe; }
  .tier-title { font-weight:700; color:var(--accent); margin-bottom:10px; }
  .tier-card label { display:block; margin-bottom:8px; color:var(--muted); font-size:13px; }
  .tier-card input { padding:6px 10px; border:1px solid var(--line); border-radius:6px; font:inherit; min-width:220px; margin-left:6px; }
  .tier-card input.mini { min-width:64px; width:74px; }
  .rules-actions { display:flex; gap:10px; align-items:center; margin-top:6px; flex-wrap:wrap; }
  /* ── 规则管理页签 ── */
  .rm-card { border:1px solid var(--line); border-radius:10px; padding:14px 16px; margin-bottom:12px; background:#fbfcfe; }
  .rm-head { display:flex; align-items:baseline; gap:12px; flex-wrap:wrap; margin-bottom:10px; }
  .rm-head b { font-size:14px; }
  .rm-head .hint { flex:1 1 260px; }
  .rm-actions { display:flex; align-items:center; gap:10px; flex-wrap:wrap; }
  .rm-select { padding:7px 10px; border:1px solid var(--line); border-radius:6px; font:inherit; background:#fff; min-width:260px; max-width:100%; }
  .rm-now { margin-top:8px; }
  .pie-wrap { display:flex; align-items:center; gap:26px; flex-wrap:wrap; }
  .donut { width:168px; height:168px; flex:0 0 auto; }
  .donut-total { font-size:22px; font-weight:700; fill:var(--accent); }
  .donut-unit { font-size:11px; fill:var(--muted); }
  .pie-empty { color:var(--muted); font-size:13px; padding:24px 8px; }
  .pie-legend { flex:0 1 460px; min-width:240px; max-width:520px; }
  .pie-row { display:flex; align-items:center; gap:8px; padding:4px 0; font-size:13px; }
  .pie-dot { width:10px; height:10px; border-radius:50%; flex:0 0 auto; }
  .pie-name { flex:1 1 auto; min-width:0; overflow:hidden; text-overflow:ellipsis; white-space:nowrap; }
  .pie-meta { color:var(--muted); font-size:12px; white-space:nowrap; }
  .tier-fold { border:1px dashed var(--line); border-radius:10px; padding:10px 14px; margin-bottom:12px; background:#fff; }
  .tier-fold summary { cursor:pointer; color:var(--muted); font-size:13px; }
  .tier-fold[open] summary { margin-bottom:12px; }
  .tier-fold .tier-card { margin-top:12px; }
  /* ── 全部记录：规则筛选 ── */
  .filter-trigger { min-width:150px; }
  .filter-pop { width:280px; max-height:360px; overflow:auto; }
  .filter-head { display:flex; align-items:center; justify-content:space-between; gap:8px; margin-bottom:8px; }
  .filter-head b { font-size:13px; }
  .filter-actions { display:flex; gap:6px; }
  .filter-actions .btn { padding:3px 8px; font-size:12px; }
  .filter-list label { display:flex; align-items:center; gap:8px; padding:5px 0; font-size:13px; cursor:pointer; }
  .filter-list input { margin:0; }
  .filter-list .hint { margin-left:auto; }
  .range-bar { display:flex; gap:10px; align-items:center; flex-wrap:wrap; margin-bottom:12px; }
  .range-widget { position:relative; }
  .range-trigger { min-width:230px; text-align:left; }
  .range-trigger .caret { color:var(--muted); float:right; margin-left:8px; }
  .range-pop { position:absolute; z-index:50; top:calc(100% + 6px); left:0; width:330px; background:#fff; border:1px solid var(--line); border-radius:10px; box-shadow:0 10px 30px rgba(0,0,0,.14); padding:12px; }
  .cal-head { display:flex; align-items:center; justify-content:space-between; margin-bottom:8px; font-weight:600; }
  .cal-nav { border:1px solid var(--line); background:#fff; border-radius:6px; width:30px; height:28px; cursor:pointer; font:inherit; }
  .cal-nav:hover { border-color:var(--accent); color:var(--accent); }
  .cal-week { display:grid; grid-template-columns:repeat(7,1fr); text-align:center; color:var(--muted); font-size:12px; margin-bottom:4px; }
  .cal-grid { display:grid; grid-template-columns:repeat(7,1fr); gap:2px; }
  .cal-day { border:none; background:transparent; border-radius:6px; height:34px; cursor:pointer; font:inherit; color:var(--ink); position:relative; }
  .cal-day:hover { background:#eef2f9; }
  .cal-day.edge { background:var(--accent); color:#fff; }
  .cal-day.in-range { background:#dbe5f4; }
  .cal-day.has-data::after { content:''; position:absolute; bottom:4px; left:50%; width:4px; height:4px; margin-left:-2px; border-radius:50%; background:var(--accent); opacity:.65; }
  .cal-day.edge.has-data::after { background:#fff; }
  .cal-empty { height:34px; }
  .cal-foot { display:flex; align-items:center; justify-content:space-between; gap:8px; margin-top:10px; flex-wrap:wrap; }
  .cal-actions { display:flex; gap:6px; }
  .exp-head { display:flex; align-items:center; justify-content:space-between; gap:12px; flex-wrap:wrap; margin-bottom:12px; }
  .exp-head h2 { margin:0; font-size:17px; }
  .exp-cards { display:flex; gap:10px; flex-wrap:wrap; margin-bottom:14px; }
  .exp-card { background:#f8fafc; border:1px solid var(--line); border-radius:8px; padding:8px 14px; min-width:110px; }
  .exp-card b { display:block; font-size:18px; color:var(--accent); }
  .exp-card span { color:var(--muted); font-size:12px; }
  .exp-add { border:1px dashed var(--line); border-radius:10px; padding:12px 14px; margin-bottom:16px; background:#fbfcfe; }
  .exp-add h3 { margin:0 0 8px; font-size:13px; color:var(--muted); font-weight:600; }
  .exp-form { display:flex; gap:8px; align-items:center; flex-wrap:wrap; }
  .exp-form input { padding:6px 8px; border:1px solid var(--line); border-radius:6px; font:inherit; }
  .exp-form input[type=date] { width:150px; }
  .exp-form input.amount { width:100px; text-align:right; }
  .exp-form input.note { flex:1 1 160px; min-width:120px; }
  .exp-month { margin-bottom:16px; }
  .exp-month h3 { margin:0 0 8px; font-size:13px; color:var(--muted); font-weight:600; letter-spacing:.4px; }
  .exp-row { display:flex; gap:8px; align-items:center; flex-wrap:wrap; padding:8px 10px; border:1px solid var(--line); border-radius:8px; margin-bottom:6px; background:#fff; }
  .exp-row input { padding:5px 8px; border:1px solid var(--line); border-radius:6px; font:inherit; }
  .exp-row input[type=date] { width:146px; }
  .exp-row input.amount { width:96px; text-align:right; }
  .exp-row input.note { flex:1 1 160px; min-width:110px; }
  .exp-tag { font-size:12px; padding:2px 8px; border-radius:999px; background:#eef2f9; color:var(--accent); white-space:nowrap; }
  .exp-tag.lodging { background:#e8f5ec; color:#2f7d4f; }
  .exp-days { color:var(--muted); font-size:12px; white-space:nowrap; }
  .btn.danger { border-color:#f3c7c7; color:#b91c1c; }
  .btn.danger:hover { border-color:#b91c1c; }
  .btn.primary { background:var(--accent); border-color:var(--accent); color:#fff; }
  .banner { background:#fff7ed; border:1px solid #fed7aa; color:var(--warn); border-radius:8px; padding:10px 14px; margin-bottom:14px; }
  .warn-box { background:#fffbeb; border:1px solid #fde68a; border-radius:8px; padding:10px 14px; margin:10px 0 14px; }
  .warn-box ul { margin:6px 0 0; padding-left:20px; }
  .error { color:#b91c1c; }
  .toast { position:fixed; right:20px; bottom:20px; background:#1f2937; color:#fff; padding:10px 14px; border-radius:8px; font-size:13px; z-index:99; box-shadow:0 4px 12px rgba(0,0,0,.2); }
  @media (max-width: 760px) { main { flex-direction:column; padding:14px; } nav { width:100%; position:static; } section.panel { padding:14px; } .tier-card input { min-width:140px; } }
  @media print {
    header, nav, footer, .toolbar, .day-actions, .range-bar { display:none !important; }
    body { background:#fff; }
    main { padding:0; display:block; }
    section.panel { border:none; padding:0; min-height:0; }
    th, td { border:1px solid #999; }
  }
</style>
</head>
<body>
<header>
  <div class="title-row"><a class="btn" id="home-link" href="/" style="display:none">← 老师列表</a><h1 id="page-title">课时表总览</h1><span class="updated">数据更新：__GENERATED_AT__</span><span class="updated" id="service-state"></span></div>
  <div class="rate-line" id="rate-line"></div>
  <div class="stats" id="stats"></div>
  <div class="toolbar">
    <input id="q" type="search" placeholder="搜索：学生 / 科目 / 备注 / 日期">
    <button class="tab active" data-view="day">按天查看</button>
    <button class="tab" data-view="all">全部记录</button>
    <button class="tab" data-view="expense">报销</button>
    <button class="tab" data-view="rules">规则管理</button>
    <span class="spacer"></span>
    <a class="btn" id="master-link" href="__MASTER_LINK__" rel="noopener">打开总表 Excel</a>
  </div>
  <div class="say-bar">
    <input id="lesson-say" placeholder="说一句记课时：11月3号下午2点到3点半教了张三初二数学（「八点到十点」也认）">
    <button class="btn primary" onclick="sayLesson()">识别并记录课时</button>
  </div>
  <div class="say-hint">小班课这栏写学生名字；大班课写授课内容（如「笔试」「面试」），并在下方「规则」里选大班课规则。</div>
  <div class="say-confirm" id="say-confirm" style="display:none"></div>
</header>
<main>
  <nav id="dates"></nav>
  <section class="panel" id="panel"></section>
</main>
<footer>数据在 lesson-tracker/data/lessons.json · 默认规则与年级段兜底单价在 data/pricing.json · 课时费规则库在数据根目录 pricing_rules.json · 本页由 lesson.py 自动生成 · 构建 __BUILD_ID__（__GENERATED_AT__）</footer>
<div class="toast" id="toast" style="display:none"></div>
<div class="cal-pop" id="calpick" style="display:none"></div>
<script type="application/json" id="lesson-data">__DATA_JSON__</script>
<script>
const DATA = JSON.parse(document.getElementById('lesson-data').textContent);
  // 桌面应用里页面被 file:// 顶层 iframe 包住时，SameSite cookie 可能被浏览器拦下，
  // 这里给同源 /api/ 请求自动补 token（普通浏览器访问时 DATA.token 为空，不影响）。
  if (DATA.token) {
    const __reLessonFetch = window.fetch ? window.fetch.bind(window) : null;
    if (__reLessonFetch) {
      window.fetch = function (url, options) {
        try {
          const text = String(url);
          if (text.indexOf('/api/') >= 0 && text.indexOf('token=') < 0) {
            const sep = text.indexOf('?') >= 0 ? '&' : '?';
            return __reLessonFetch(text + sep + 'token=' + encodeURIComponent(DATA.token), options);
          }
        } catch (err) { /* 忽略 */ }
        return __reLessonFetch(url, options);
      };
    }
  }
const PRICING = DATA.pricing || { tiers: [] };
const WEEKDAYS = ['周日', '周一', '周二', '周三', '周四', '周五', '周六'];
const TEACHER = DATA.teacher || null;

// 老师页：标题带上老师名字，并露出「返回老师列表」（静态文件打开时没有本地服务，直接隐藏）。
(function initTeacherHeader() {
  if (!TEACHER) return;
  try {
    const heading = document.getElementById('page-title');
    if (heading) heading.textContent = '课时表总览 · ' + TEACHER.name;
    document.title = TEACHER.name + ' · 课时表总览';
    const back = document.getElementById('home-link');
    if (back && location.protocol !== 'file:') {
      const home = DATA.homeLink || '/';
      back.href = DATA.token ? home + '?token=' + encodeURIComponent(DATA.token) : home;
      back.style.display = '';
    }
  } catch (error) { /* 忽略 */ }
})();

function esc(value) {
  return String(value == null ? '' : value).replace(/[&<>"']/g, function (c) {
    return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c];
  });
}
function weekLabel(iso) {
  const p = iso.split('-').map(Number);
  return WEEKDAYS[new Date(p[0], p[1] - 1, p[2]).getDay()];
}
function dayLabel(iso) {
  const p = iso.split('-').map(Number);
  return p[0] + '年' + p[1] + '月' + p[2] + '日（' + weekLabel(iso) + '）';
}
function minutes(t) { const p = String(t).split(':'); return Number(p[0]) * 60 + Number(p[1]); }
function duration(r) { return minutes(r.end) - minutes(r.start); }
function hours(total) {
  return total % 60 === 0 ? String(total / 60) : (total / 60).toFixed(2).replace(/0+$/, '').replace(/\.$/, '');
}
function money(value) {
  if (value == null) return '待定价';
  return '¥' + Number(value).toLocaleString('zh-CN', { maximumFractionDigits: 2 });
}
function tierForGrade(grade) {
  const g = String(grade || '').trim();
  if (!g) return null;
  for (let i = 0; i < PRICING.tiers.length; i++) {
    if ((PRICING.tiers[i].grades || []).indexOf(g) !== -1) return PRICING.tiers[i];
  }
  return null;
}
/* LESSON-RULE-BEGIN */
// 命名的课时费规则（在老师主页管理，所有老师共用）：
// 只决定「要不要按人头加价」和「大班/小班」，每小时单价仍按年级段。
const RULES = (PRICING && PRICING.rules) || [];
const SEGMENT_NAMES = ['小学', '初中', '高中'];
const RULE_TYPE_TEXT = { small: '小班课', big: '大班课' };
function ruleById(id) {
  const target = String(id || '');
  if (!target) return null;
  for (let i = 0; i < RULES.length; i++) {
    if (String(RULES[i].id) === target) return RULES[i];
  }
  return null;
}
function ruleRateFor(rule, grade) {
  // 小班课规则里按年级段填的每小时单价；没填返回 0（回落到规则金额 / 年级段）
  if (!rule || rule.class_type !== 'small') return 0;
  const list = rule.rates || [];
  if (!list.length) return 0;
  const target = String(grade || '').trim();
  if (!target) return 0;
  const tier = tierForGrade(target);
  const segment = SEGMENT_NAMES.indexOf(target) !== -1 ? target : (tier ? tier.name : '');
  if (!segment) return 0;
  for (let i = 0; i < list.length; i++) {
    if (String(list[i].grade) === segment) return Number(list[i].hourly) || 0;
  }
  return 0;
}
function ruleRateRangeText(rates) {
  const list = (rates || []).filter(function (row) { return Number(row.hourly) > 0; });
  if (!list.length) return '';
  if (list.length === 1) {
    return '按段 ' + list[0].grade + ' ¥' + Number(list[0].hourly).toLocaleString('zh-CN') + '/时';
  }
  const values = list.map(function (row) { return Number(row.hourly); });
  const min = Math.min.apply(null, values);
  const max = Math.max.apply(null, values);
  return '按段 ¥' + min.toLocaleString('zh-CN') +
    (max > min ? '~' + max.toLocaleString('zh-CN') : '') + '/时';
}
function ruleShortText(rule) {
  if (!rule) return '';
  const parts = [rule.name];
  const rates = (rule.class_type === 'small' && rule.rates) || [];
  if (rates.length) parts.push(ruleRateRangeText(rates));
  else if (Number(rule.amount) > 0) parts.push('¥' + Number(rule.amount).toLocaleString('zh-CN') + '/时');
  if (rule.class_type === 'big') parts.push('大班');
  if (rule.fixed) parts.push('固定');
  return parts.join(' · ');
}
function ruleHintText(rule) {
  if (!rule) return '';
  const parts = [];
  const rates = (rule.class_type === 'small' && rule.rates) || [];
  if (rates.length) {
    parts.push('按年级段：' + rates.map(function (row) {
      return row.grade + ' ¥' + Number(row.hourly).toLocaleString('zh-CN');
    }).join('、'));
  } else if (Number(rule.amount) > 0) {
    parts.push('每小时 ¥' + Number(rule.amount).toLocaleString('zh-CN') + '（时长照算）');
  }
  if (rule.class_type === 'big') parts.push('大班课：整班按 1 组算');
  else if (rule.fixed) parts.push('固定：不按人头加价');
  else parts.push('第 ' + rule.start_from + ' 人起，每多 1 人加 ¥' + (Number(rule.extra_per_student) || 0));
  return parts.join('；');
}
function recordsAllBigClass(recs) {
  if (!recs || !recs.length) return false;
  return recs.every(function (r) {
    const rule = ruleById(r.rule);
    return !!rule && rule.class_type === 'big';
  });
}
function ruleOptionsHtml(selectedId) {
  const current = String(selectedId || '');
  let html = '<option value=""' + (current ? '' : ' selected') + '>按年级段</option>';
  RULES.forEach(function (rule) {
    const id = String(rule.id);
    html += '<option value="' + esc(id) + '"' + (id === current ? ' selected' : '') + '>' +
      esc(ruleShortText(rule)) + '</option>';
  });
  return html;
}
// 一节课归到哪个桶：空规则 = 按年级段；规则被删了 = __gone__（饼图和筛选共用）
function ruleBucketKey(record) {
  const id = String((record && record.rule) || '');
  if (!id) return '';
  return ruleById(id) ? id : '__gone__';
}
function ruleBucketLabel(key) {
  if (!key) return '按年级段';
  if (key === '__gone__') return '规则已删除';
  const rule = ruleById(key);
  return rule ? rule.name : '规则已删除';
}
function ruleBuckets(records) {
  const order = [];
  const map = {};
  (records || []).forEach(function (record) {
    const key = ruleBucketKey(record);
    if (!map[key]) {
      map[key] = { key: key, label: ruleBucketLabel(key), sessions: 0, minutes: 0, hours: 0, share: 0 };
      order.push(key);
    }
    map[key].sessions += 1;
    map[key].minutes += duration(record);
  });
  const buckets = order.map(function (key) { return map[key]; });
  const totalMinutes = buckets.reduce(function (sum, b) { return sum + b.minutes; }, 0);
  buckets.forEach(function (b) {
    b.hours = Math.round(b.minutes / 6) / 10;
    b.share = totalMinutes > 0 ? b.minutes / totalMinutes : 0;
  });
  buckets.sort(function (a, b) { return b.minutes - a.minutes || a.label.localeCompare(b.label); });
  return buckets;
}
function ruleSelectHtml(record) {
  const id = String((record && record.id) || '');
  const current = String((record && record.rule) || '');
  const missing = !!current && !ruleById(current);
  let options = '';
  if (missing) options += '<option value="" selected>规则已删除（按年级段）</option>';
  options += ruleOptionsHtml(missing ? '' : current);
  return '<select class="rule-select' + (missing ? ' missing' : '') + '" data-id="' + esc(id) +
    '" title="' + esc(missing ? '规则已删除' : ruleHintText(ruleById(current))) + '"' +
    ' onchange="setLessonRule(this.getAttribute(\'data-id\'), this.value)">' + options + '</select>';
}
// 纯函数：给定年级段和规则，算出一节课的钱（和 Python compute_price 同一套公式）
function priceBreakdown(record, tier, rulesList) {
  const mins = duration(record);
  const target = String((record && record.rule) || '');
  let rule = null;
  if (target) {
    for (let i = 0; i < (rulesList || []).length; i++) {
      if (String(rulesList[i].id) === target) { rule = rulesList[i]; break; }
    }
  }
  let count = ((record && record.students) || []).length;
  if (rule && rule.class_type === 'big') count = 1;
  if (!count) count = 1;
  // 规则里的金额是「每小时多少钱」：小班课优先用规则里这个年级的单价，再退到统一金额
  const ruleRate = ruleRateFor(rule, (record && record.grade) || '');
  const hourlyOverride = ruleRate > 0 ? ruleRate : (rule ? (Number(rule.amount) || 0) : 0);
  const hourly = hourlyOverride > 0 ? hourlyOverride : (tier ? Number(tier.hourly) || 0 : 0);
  if (!(hourly > 0)) {
    return { tier: tier ? tier.name : '', base: 0, extra: 0, extraCount: 0, headcount: count, total: null, rule: rule, ruleMissing: false };
  }
  // 大班课整班算 1 组，本来就不会「多一个人多钱」；固定规则同理。
  const noHeadCharge = !!rule && (rule.fixed || rule.class_type === 'big');
  let startFrom = tier ? Number(tier.group.start_from) || 1 : 1;
  let perExtra = tier ? Number(tier.group.extra_per_student) || 0 : 0;
  if (rule && !noHeadCharge) {
    startFrom = Number(rule.start_from) || 1;
    perExtra = Number(rule.extra_per_student) || 0;
  } else if (rule) {
    startFrom = 1;
    perExtra = 0;
  }
  const extraCount = noHeadCharge ? 0 : Math.max(0, count - startFrom + 1);
  const base = Math.round(hourly * mins / 60 * 100) / 100;
  const extra = Math.round(extraCount * perExtra * 100) / 100;
  return {
    tier: hourlyOverride > 0 && ruleRate > 0 ? '规则单价' : (tier ? tier.name : '规则单价'),
    base: base,
    extra: extra,
    extraCount: extraCount,
    headcount: count,
    total: Math.round((base + extra) * 100) / 100,
    rule: rule,
    ruleMissing: !rule && !!target
  };
}
function priceOf(r) {
  const rule = ruleById(r.rule);
  const grade = String(r.grade || '').trim();
  const tier = grade ? tierForGrade(grade) : null;
  // 规则写了每小时金额（或这个年级段的单价）：不用年级段单价（年级有就照常显示）
  if (rule && (Number(rule.amount) > 0 || ruleRateFor(rule, grade) > 0)) return priceBreakdown(r, tier, RULES);
  if (!grade) return { reason: '缺少年级', total: null };
  if (!tier) return { reason: '年级未归类', total: null };
  if (!(Number(tier.hourly) > 0)) {
    if (rule && rule.class_type === 'small' && (rule.rates || []).length) {
      return { reason: '规则没设' + tier.name + '的单价', tier: tier.name, total: null };
    }
    return { reason: '未设置单价', tier: tier.name, total: null };
  }
  return priceBreakdown(r, tier, RULES);
}
function findRecordById(id) {
  const target = String(id || '');
  const list = (DATA.records || []);
  for (let i = 0; i < list.length; i++) {
    if (String(list[i].id) === target) return list[i];
  }
  return null;
}
function postLessonRule(action, payload) {
  const body = Object.assign({ action: action }, payload || {});
  return fetch(apiBase() + '/api/lessons', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify(body)
  }).then(function (response) {
    return response.json().then(function (data) { return { status: response.status, data: data }; });
  }).then(function (result) {
    if (!result.data || !result.data.ok) {
      showToast('设置失败：' + ((result.data && result.data.error) || ('HTTP ' + result.status)));
      return null;
    }
    return result.data;
  }).catch(function () {
    showToast('设置失败：本地服务没开，先双击启动课时表.cmd');
    return null;
  });
}
function setLessonRule(id, ruleId) {
  const record = findRecordById(id);
  if (!record) return null;
  return postLessonRule('set_rule', { id: id, rule: String(ruleId || '') }).then(function (data) {
    if (!data) { render(); return null; }
    record.rule = String(ruleId || '');
    showToast(data.message || '已设置规则');
    render();
    return data;
  });
}
function dayRuleValue(recs) {
  if (!recs || !recs.length) return '';
  const first = String(recs[0].rule || '');
  for (let i = 1; i < recs.length; i++) {
    if (String(recs[i].rule || '') !== first) return '__mixed__';
  }
  return first;
}
function dayRuleBarHtml(recs) {
  const value = dayRuleValue(recs);
  const mixed = value === '__mixed__';
  let options = '';
  if (mixed) options += '<option value="__mixed__" selected>各自不同</option>';
  options += '<option value=""' + (!mixed && !value ? ' selected' : '') + '>按年级段</option>';
  RULES.forEach(function (rule) {
    const id = String(rule.id);
    options += '<option value="' + esc(id) + '"' + (!mixed && value === id ? ' selected' : '') + '>' +
      esc(ruleShortText(rule)) + '</option>';
  });
  return '<div class="day-rule-bar"><span>当天课时费规则：</span>' +
    '<select id="day-rule-select">' + options + '</select>' +
    '<button class="btn primary" onclick="applyDayRule()">应用到当天</button>' +
    '<span class="hint">给这一天的所有课统一换规则</span></div>';
}
function applyDayRule() {
  const box = document.getElementById('day-rule-select');
  if (!box || !currentDate) return null;
  const value = String(box.value || '');
  if (value === '__mixed__') return null;
  return postLessonRule('set_day_rule', { date: currentDate, rule: value }).then(function (data) {
    if (!data) return null;
    (DATA.records || []).forEach(function (r) {
      if (r.date === currentDate) r.rule = value;
    });
    showToast(data.message || '已应用到当天');
    render();
    return data;
  });
}
/* LESSON-RULE-END */

const byDate = new Map();
(DATA.records || []).forEach(function (r) {
  if (!byDate.has(r.date)) byDate.set(r.date, []);
  byDate.get(r.date).push(r);
});
byDate.forEach(function (list) {
  list.sort(function (a, b) { return a.start.localeCompare(b.start) || a.end.localeCompare(b.end); });
});

let view = 'day';
let query = '';
let currentDate = [...byDate.keys()].sort().pop() || null;
let draft = null;
let allFrom = '';
let allTo = '';

function clone(obj) { return JSON.parse(JSON.stringify(obj)); }
function apiBase() {
  // 老师页由 /t/<id>/ 提供，接口和导出都挂在这个前缀下；静态文件打开时回落到本地服务。
  const http = location.protocol === 'http:' || location.protocol === 'https:';
  const prefix = (typeof DATA !== 'undefined' && DATA && DATA.apiPrefix) || '';
  if (prefix) return http ? prefix : 'http://127.0.0.1:8765' + prefix;
  return http ? '' : 'http://127.0.0.1:8765';
}
const API_URL = apiBase() + '/api/pricing';

function showToast(text) {
  const toast = document.getElementById('toast');
  if (!toast) return;
  toast.textContent = text;
  toast.style.display = 'block';
  clearTimeout(showToast.timer);
  showToast.timer = setTimeout(function () { toast.style.display = 'none'; }, 2800);
}
function openViaServer(url) {
  showToast('正在用系统程序打开…');
  fetch(url).then(function (response) {
    return response.json().then(function (body) { return { status: response.status, body: body }; });
  }).then(function (result) {
    if (result.body && result.body.ok) { showToast('已用系统默认程序打开 Excel'); return; }
    showToast('打开失败：' + ((result.body && result.body.error) || '未知错误'));
  }).catch(function () {
    showToast('打开失败：请用 http://127.0.0.1:8765/ 打开本页（不要用本地文件），或双击 启动课时表.cmd 后重试');
  });
}
function openDay(url, day) {
  openViaServer(apiBase() + '/api/open?day=' + encodeURIComponent(day));
  return false;
}
function openMaster() {
  if (allFrom || allTo) {
    const params = [];
    if (allFrom) params.push('from=' + encodeURIComponent(allFrom));
    if (allTo) params.push('to=' + encodeURIComponent(allTo));
    openViaServer(apiBase() + '/api/open-range?' + params.join('&'));
  } else {
    openViaServer(apiBase() + '/api/open?master=1');
  }
}
function checkService() {
  const el = document.getElementById('service-state');
  if (!el) return;
  fetch(apiBase() + '/api/ping').then(function (response) {
    return response.json();
  }).then(function (body) {
    if (body && body.ok) { el.textContent = '· 本地服务已连接'; el.className = 'updated'; }
    else { el.textContent = '· 本地服务异常'; el.className = 'updated error'; }
  }).catch(function () {
    el.textContent = '· 本地服务未连接，请用 http://127.0.0.1:8765/ 打开本页';
    el.className = 'updated error';
  });
}
function syncMasterLink() {
  const link = document.getElementById('master-link');
  if (!link) return;
  if (location.protocol === 'file:') {
    link.textContent = '打开总表 Excel';
    link.href = DATA.masterLink || '';
    return;
  }
  if (allFrom || allTo) {
    const params = [];
    if (allFrom) params.push('from=' + encodeURIComponent(allFrom));
    if (allTo) params.push('to=' + encodeURIComponent(allTo));
    link.href = apiBase() + '/api/export-range?' + params.join('&');
    link.textContent = '导出区间总表';
  } else {
    link.textContent = '打开总表 Excel';
    link.href = DATA.masterLink || '';
  }
}

function matches(r) {
  if (!query) return true;
  const hay = [r.date, r.subject, (r.students || []).join(' '), r.grade || '', r.note || ''].join(' ').toLowerCase();
  return hay.indexOf(query.toLowerCase()) !== -1;
}
function visibleDates() {
  return [...byDate.keys()].filter(function (d) {
    return !query || byDate.get(d).some(matches);
  }).sort();
}
function dayTotals(recs) {
  const mins = recs.reduce(function (s, r) { return s + duration(r); }, 0);
  const people = recs.reduce(function (s, r) { return s + (r.students || []).length; }, 0);
  let amount = 0, unpriced = 0, priced = 0;
  recs.forEach(function (r) {
    const p = priceOf(r);
    if (p.total == null) unpriced += 1; else { amount += p.total; priced += 1; }
  });
  return { mins: mins, people: people, amount: Math.round(amount * 100) / 100, priced: priced, unpriced: unpriced };
}
function priceSuffix(t) {
  if (t.priced === 0 && t.unpriced > 0) return ' · 课时费 待定价';
  if (t.priced > 0) {
    return ' · 课时费 ' + money(t.amount) + (t.unpriced ? '（另有 ' + t.unpriced + ' 节待定价）' : '');
  }
  return '';
}
function renderRateLine() {
  const parts = [];
  const defaultRule = ruleById(PRICING.default_rule);
  if (defaultRule) parts.push('默认规则：' + defaultRule.name);
  (PRICING.tiers || []).forEach(function (t) {
    if (Number(t.hourly) > 0) {
      parts.push(t.name + ' ' + money(Number(t.hourly)) + '/时 · 第' + t.group.start_from + '人起 +' +
        money(Number(t.group.extra_per_student)) + '/人');
    } else {
      parts.push(t.name + ' 未设置');
    }
  });
  const line = document.getElementById('rate-line');
  if (line) line.textContent = parts.join('　·　');
}
function renderStats() {
  const all = DATA.records || [];
  const people = all.reduce(function (s, r) { return s + (r.students || []).length; }, 0);
  const mins = all.reduce(function (s, r) { return s + duration(r); }, 0);
  let amount = 0, unpriced = 0, priced = 0;
  all.forEach(function (r) {
    const p = priceOf(r);
    if (p.total == null) unpriced += 1; else { amount += p.total; priced += 1; }
  });
  const amountText = (priced === 0 && unpriced > 0) ? '待定价' : money(Math.round(amount * 100) / 100);
  const cards = [
    ['总节数', all.length],
    ['学生人次', people],
    ['累计时长', hours(mins) + ' 小时'],
    ['有课天数', byDate.size + ' 天'],
    ['累计课时费', amountText]
  ];
  document.getElementById('stats').innerHTML = cards.map(function (c) {
    return '<div class="stat"><b>' + c[1] + '</b><span>' + c[0] + '</span></div>';
  }).join('');
}
function renderNav() {
  const nav = document.getElementById('dates');
  const dates = visibleDates().slice().reverse();
  if (!dates.length) { nav.innerHTML = '<div class="hint">没有匹配的记录</div>'; return; }
  const groups = new Map();
  dates.forEach(function (d) {
    const key = d.slice(0, 7);
    if (!groups.has(key)) groups.set(key, []);
    groups.get(key).push(d);
  });
  let html = '';
  groups.forEach(function (list, key) {
    html += '<div class="month"><h3>' + key.replace('-', ' 年 ') + ' 月</h3>';
    list.forEach(function (d) {
      const recs = byDate.get(d).filter(matches);
      const t = dayTotals(recs);
      const active = (view === 'day' && d === currentDate) ? ' active' : '';
      const dayAmount = (t.priced === 0 && t.unpriced > 0) ? '待定价' : money(t.amount);
      html += '<button class="date-btn' + active + '" data-date="' + d + '"><span>' + d.slice(5) + ' ' + weekLabel(d) +
        '</span><small>' + recs.length + ' 节 · ' + dayAmount + '</small></button>';
    });
    html += '</div>';
  });
  nav.innerHTML = html;
}
function dayTable(recs) {
  const t = dayTotals(recs);
  const studentsLabel = recordsAllBigClass(recs) ? '授课内容' : '学生';
  let html = '<table class="day-table"><thead><tr>' +
    '<th style="width:15%">时间</th><th style="width:10%">科目</th><th style="width:18%">' + studentsLabel + '</th>' +
    '<th style="width:8%">年级</th><th style="width:9%">时长</th><th style="width:18%">规则</th>' +
    '<th style="width:10%">课时费</th><th>备注</th>' +
    '</tr></thead><tbody>';
  recs.forEach(function (r) {
    const p = priceOf(r);
    html += '<tr><td>' + esc(r.start + '-' + r.end) + '</td><td>' + esc(r.subject) + '</td><td class="left">' +
      esc((r.students || []).join('、')) + '</td><td>' + esc(r.grade) + '</td><td>' + duration(r) + ' 分钟</td><td>' +
      ruleSelectHtml(r) + '</td><td>' +
      money(p.total) + '</td><td class="left">' + esc(r.note) + '</td></tr>';
  });
  html += '</tbody><tfoot><tr><td colspan="8">共 ' + recs.length + ' 节 · ' + t.people + ' 人次 · 合计 ' +
    hours(t.mins) + ' 小时' + priceSuffix(t) + '</td></tr></tfoot></table>';
  return html;
}
function inRange(r) {
  if (allFrom && r.date < allFrom) return false;
  if (allTo && r.date > allTo) return false;
  return true;
}
function rangeLabel() {
  if (allFrom || allTo) return (allFrom || '最早') + ' ~ ' + (allTo || '最新');
  return '全部时间';
}
function rangeBar(recs, t, extra) {
  const badRange = allFrom && allTo && allFrom > allTo;
  let summary;
  if (badRange) summary = '起始日期晚于结束日期，请调整';
  else {
    summary = '共 ' + recs.length + ' 节 · ' + t.people + ' 人次 · 合计 ' + hours(t.mins) + ' 小时' + priceSuffix(t);
    if (extra && (extra.travel > 0 || extra.lodging > 0)) {
      summary += ' · 路费 ' + money(extra.travel) + ' · 住宿 ' + money(extra.lodging) +
        ' · 合计 ' + money(Math.round((t.amount + extra.travel + extra.lodging) * 100) / 100);
    }
  }
  return '<div class="range-bar">' +
    '<div class="range-widget">' +
      '<button type="button" class="btn range-trigger" id="range-trigger">' + esc(rangeLabel()) + '<span class="caret">▾</span></button>' +
      '<div class="range-pop" id="range-pop" style="display:none">' +
        '<div class="cal-head"><button type="button" class="cal-nav" data-nav="-1">‹</button><span id="cal-title"></span><button type="button" class="cal-nav" data-nav="1">›</button></div>' +
        '<div class="cal-week"><span>日</span><span>一</span><span>二</span><span>三</span><span>四</span><span>五</span><span>六</span></div>' +
        '<div class="cal-grid" id="cal-grid"></div>' +
        '<div class="cal-foot"><span class="hint" id="cal-hint"></span><div class="cal-actions">' +
          '<button type="button" class="btn" id="cal-clear">清除</button>' +
          '<button type="button" class="btn" id="cal-cancel">取消</button>' +
          '<button type="button" class="btn primary" id="cal-apply">确定</button>' +
        '</div></div>' +
      '</div>' +
    '</div>' +
    ruleFilterBarHtml() +
    '<span class="hint">' + summary + '</span></div>';
}
/* RANGE-CAL-BEGIN */
let calMonth = null;
let calOpen = false;
let draftFrom = '';
let draftTo = '';
function isoOf(y, m, d) { return y + '-' + (m + 1 < 10 ? '0' : '') + (m + 1) + '-' + (d < 10 ? '0' : '') + d; }
function calBaseDate() {
  const last = (DATA.records && DATA.records.length) ? DATA.records[DATA.records.length - 1].date : '';
  return String(allFrom || allTo || currentDate || last || '').slice(0, 10);
}
function openCal() {
  const pop = document.getElementById('range-pop');
  if (!pop) return;
  draftFrom = allFrom || '';
  draftTo = allTo || '';
  const base = calBaseDate();
  const parts = /^\d{4}-\d{2}-\d{2}$/.test(base) ? base.split('-').map(Number) : [];
  const now = new Date();
  calMonth = { y: parts.length ? parts[0] : now.getFullYear(), m: parts.length ? parts[1] - 1 : now.getMonth() };
  showCal();
}
function showCal() {
  const pop = document.getElementById('range-pop');
  if (!pop) { calOpen = false; return; }
  renderCal();
  pop.style.display = 'block';
  calOpen = true;
}
function closeCal() {
  const pop = document.getElementById('range-pop');
  if (pop) pop.style.display = 'none';
  calOpen = false;
}
function isCalOpen() {
  const pop = document.getElementById('range-pop');
  return !!pop && pop.style.display !== 'none';
}
function toggleCal() {
  if (isCalOpen()) closeCal();
  else openCal();
}
function renderCal() {
  const title = document.getElementById('cal-title');
  const grid = document.getElementById('cal-grid');
  if (!title || !grid || !calMonth) return;
  title.textContent = calMonth.y + ' 年 ' + (calMonth.m + 1) + ' 月';
  const firstWeekday = new Date(calMonth.y, calMonth.m, 1).getDay();
  const daysInMonth = new Date(calMonth.y, calMonth.m + 1, 0).getDate();
  const daySet = new Set((DATA.records || []).map(function (r) { return r.date; }));
  let html = '';
  for (let i = 0; i < firstWeekday; i++) html += '<span class="cal-empty"></span>';
  for (let d = 1; d <= daysInMonth; d++) {
    const iso = isoOf(calMonth.y, calMonth.m, d);
    let cls = 'cal-day';
    if (iso === draftFrom || iso === draftTo) cls += ' edge';
    else if (draftFrom && draftTo && iso > draftFrom && iso < draftTo) cls += ' in-range';
    if (daySet.has(iso)) cls += ' has-data';
    html += '<button type="button" class="' + cls + '" data-iso="' + iso + '">' + d + '</button>';
  }
  grid.innerHTML = html;
  const hint = document.getElementById('cal-hint');
  if (hint) {
    hint.textContent = (draftFrom && draftTo) ? (draftFrom + ' ~ ' + draftTo)
      : (draftFrom ? '已选开始：' + draftFrom + '，再点结束日期' : '先点开始日期');
  }
}
function selectCalDay(iso) {
  if (!iso) return;
  if (!draftFrom || (draftFrom && draftTo)) {
    draftFrom = iso;
    draftTo = '';
  } else if (iso < draftFrom) {
    draftTo = draftFrom;
    draftFrom = iso;
  } else {
    draftTo = iso;
  }
  renderCal();
}
function shiftCalMonth(step) {
  if (!calMonth || !step) return;
  let month = calMonth.m + step;
  let year = calMonth.y;
  while (month < 0) { month += 12; year -= 1; }
  while (month > 11) { month -= 12; year += 1; }
  calMonth = { y: year, m: month };
  renderCal();
}
function applyCal() {
  allFrom = draftFrom;
  allTo = draftTo;
  closeCal();
  renderPanel();
  syncMasterLink();
}
function clearCal() {
  draftFrom = '';
  draftTo = '';
  renderCal();
}
function initRangeWidget() {
  // 所有点击统一由 document 级的 onRangeClick 委托处理（重新渲染也不会丢监听）；
  // 这里只负责：如果日历正开着而面板被重建，就让新日历继续显示。
  if (calOpen) showCal();
}
function onRangeClick(event) {
  const target = event.target;
  if (!target || typeof target.closest !== 'function') return;
  if (target.closest('#range-trigger')) { toggleCal(); return; }
  if (!isCalOpen()) return;
  const inPop = !!target.closest('#range-pop');
  if (inPop) {
    const day = target.closest('.cal-day');
    if (day && day.dataset && day.dataset.iso) { selectCalDay(day.dataset.iso); return; }
    const nav = target.closest('.cal-nav');
    if (nav) { shiftCalMonth(Number(nav.dataset.nav)); return; }
    if (target.closest('#cal-apply')) { applyCal(); return; }
    if (target.closest('#cal-cancel')) { closeCal(); return; }
    if (target.closest('#cal-clear')) { clearCal(); return; }
    return;
  }
  // 元素已被这次渲染摘掉（如点日期后网格重建）时无法判断归属，一律不当作“点在外面”。
  if (target.isConnected === false) return;
  closeCal();
}
if (typeof document.addEventListener === 'function') {
  document.addEventListener('click', onRangeClick);
}
/* RANGE-CAL-END */
/* ALL-RECORDS-BEGIN */
const COLUMN_DEFS = [
  { key: 'week', label: '星期' },
  { key: 'time', label: '时间' },
  { key: 'subject', label: '科目' },
  { key: 'students', label: '学生' },
  { key: 'grade', label: '年级' },
  { key: 'duration', label: '时长' },
  { key: 'rule', label: '规则' },
  { key: 'price', label: '课时费' },
  { key: 'note', label: '备注' },
  { key: 'id', label: '编号' },
  { key: 'lodging', label: '住宿费' },
  { key: 'travel', label: '路费' }
];
const columnPrefs = {};
COLUMN_DEFS.forEach(function (col) { columnPrefs[col.key] = true; });
function initColumnPrefs() {
  try {
    const fromServer = (DATA && DATA.columns) || {};
    Object.keys(fromServer).forEach(function (key) { if (key in columnPrefs) columnPrefs[key] = !!fromServer[key]; });
  } catch (error) { /* 忽略 */ }
  try {
    const local = JSON.parse((typeof localStorage !== 'undefined' && localStorage.getItem('lessonColumns')) || '{}') || {};
    Object.keys(local).forEach(function (key) { if (key in columnPrefs) columnPrefs[key] = !!local[key]; });
  } catch (error) { /* 忽略 */ }
}
function colOn(key) { return columnPrefs[key] !== false; }
function toggleColumn(key, on) {
  columnPrefs[key] = !!on;
  try {
    if (typeof localStorage !== 'undefined') localStorage.setItem('lessonColumns', JSON.stringify(columnPrefs));
  } catch (error) { /* 忽略 */ }
  try {
    if (typeof fetch === 'function') {
      fetch(apiBase() + '/api/ui-state', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ columns: columnPrefs })
      }).catch(function () { /* 忽略 */ });
    }
  } catch (error) { /* 忽略 */ }
  renderPanel();
}
function columnBarHtml() {
  let html = '<div class="col-bar"><span class="hint">显示列：</span>';
  COLUMN_DEFS.forEach(function (col) {
    html += '<label class="col-check"><input type="checkbox"' + (colOn(col.key) ? ' checked' : '') +
      ' onchange="toggleColumn(\'' + col.key + '\', this.checked)">' + esc(col.label) + '</label>';
  });
  return html + '<span class="hint">（日期列固定显示）</span></div>';
}
function expenseTotalsByDay(recs) {
  // 住宿按天累计；路费按「一条记录覆盖哪些行」合并
  const lodging = {};
  const travels = [];
  (DATA.expenses || []).forEach(function (exp) {
    if (exp.kind === 'travel') {
      travels.push({
        from: String(exp.from || '').slice(0, 10),
        to: String(exp.to || exp.from || '').slice(0, 10),
        amount: Number(exp.amount) || 0,
        note: exp.note || ''
      });
      return;
    }
    const day = String(exp.date || '').slice(0, 10);
    if (!day) return;
    lodging[day] = Math.round(((lodging[day] || 0) + (Number(exp.amount) || 0)) * 100) / 100;
  });
  const startAt = {};
  const placements = [];
  travels.forEach(function (item) {
    let first = -1;
    let last = -1;
    recs.forEach(function (record, index) {
      if (record.date >= item.from && record.date <= item.to) {
        if (first < 0) first = index;
        last = index;
      }
    });
    if (first >= 0) {
      const placement = { first: first, last: last, item: item };
      placements.push(placement);
      if (!startAt[first]) startAt[first] = [];
      startAt[first].push(placement);
    }
  });
  return { lodging: lodging, travels: travels, startAt: startAt, placements: placements };
}
/* RULE-FILTER-BEGIN */
// 全部记录：只显示勾选的规则的课（默认全选）
let ruleFilterAll = true;
let ruleFilterKeys = {};
let rulePopOpen = false;
function ruleFilterActive() { return !ruleFilterAll; }
function ruleVisible(record) { return ruleFilterAll || !!ruleFilterKeys[ruleBucketKey(record)]; }
function ruleFilterKeysOf() {
  const keys = [''];
  RULES.forEach(function (rule) { keys.push(String(rule.id)); });
  const hasGone = (DATA.records || []).some(function (r) { return !!r.rule && !ruleById(r.rule); });
  if (hasGone) keys.push('__gone__');
  return keys;
}
function ruleFilterCounts() {
  const counts = {};
  (DATA.records || []).forEach(function (record) {
    const key = ruleBucketKey(record);
    counts[key] = (counts[key] || 0) + 1;
  });
  return counts;
}
function ruleFilterLabel() {
  if (ruleFilterAll) return '规则：全部';
  const all = ruleFilterKeysOf();
  const picked = all.filter(function (key) { return ruleFilterKeys[key]; });
  if (!picked.length) return '规则：未选';
  if (picked.length === all.length) return '规则：全部';
  return '规则：' + picked.length + ' 条';
}
function rulePopHtml() {
  const counts = ruleFilterCounts();
  let html = '<div class="filter-head"><b>只看勾选的规则</b><span class="filter-actions">' +
    '<button type="button" class="btn" onclick="selectAllRules()">全选</button>' +
    '<button type="button" class="btn" onclick="clearRuleFilter()">清空</button></span></div>' +
    '<div class="filter-list">';
  ruleFilterKeysOf().forEach(function (key) {
    const checked = ruleFilterAll || !!ruleFilterKeys[key];
    html += '<label><input type="checkbox"' + (checked ? ' checked' : '') +
      ' onchange="toggleRuleFilter(\'' + esc(key) + '\', this.checked)">' +
      '<span>' + esc(ruleBucketLabel(key)) + '</span>' +
      '<span class="hint">' + Number(counts[key] || 0) + ' 节</span></label>';
  });
  html += '</div>';
  if (!RULES.length) html += '<div class="hint">还没有课时费规则，去老师主页的「课时费规则」新建。</div>';
  return html;
}
function ruleFilterBarHtml() {
  return '<div class="range-widget">' +
    '<button type="button" class="btn range-trigger filter-trigger" id="rule-filter-trigger">' +
      esc(ruleFilterLabel()) + '<span class="caret">▾</span></button>' +
    '<div class="range-pop filter-pop" id="rule-pop"' + (rulePopOpen ? '' : ' style="display:none"') + '>' +
      rulePopHtml() + '</div>' +
  '</div>';
}
function toggleRuleFilter(key, on) {
  if (ruleFilterAll) {
    // 从「全选」切到自定义：先把其它键都当成已勾上，只把这一条拿掉/加上
    ruleFilterAll = false;
    ruleFilterKeys = {};
    ruleFilterKeysOf().forEach(function (other) {
      if (other !== key) ruleFilterKeys[other] = true;
    });
  }
  if (on) ruleFilterKeys[key] = true;
  else delete ruleFilterKeys[key];
  if (ruleFilterKeysOf().every(function (other) { return ruleFilterKeys[other]; })) {
    ruleFilterAll = true;
    ruleFilterKeys = {};
  }
  rulePopOpen = true;
  renderPanel();
}
function selectAllRules() {
  ruleFilterAll = true;
  ruleFilterKeys = {};
  rulePopOpen = true;
  renderPanel();
}
function clearRuleFilter() {
  ruleFilterAll = false;
  ruleFilterKeys = {};
  rulePopOpen = true;
  renderPanel();
}
function toggleRulePop() {
  rulePopOpen = !rulePopOpen;
  renderPanel();
}
function initRuleFilter() {
  const pop = document.getElementById('rule-pop');
  if (pop) pop.style.display = rulePopOpen ? 'block' : 'none';
}
function onRuleFilterClick(event) {
  const target = event.target;
  if (!target || typeof target.closest !== 'function') return;
  if (target.closest('#rule-filter-trigger')) { toggleRulePop(); return; }
  if (target.closest('#rule-pop')) return;
  if (!rulePopOpen) return;
  if (target.isConnected === false) return;
  rulePopOpen = false;
  const pop = document.getElementById('rule-pop');
  if (pop) pop.style.display = 'none';
}
if (typeof document.addEventListener === 'function') {
  document.addEventListener('click', onRuleFilterClick);
}
/* RULE-FILTER-END */
function renderAll() {
  const recs = (DATA.records || []).filter(function (r) { return matches(r) && inRange(r) && ruleVisible(r); }).slice().sort(function (a, b) {
    return a.date !== b.date ? a.date.localeCompare(b.date) : a.start.localeCompare(b.start);
  });
  const totals = dayTotals(recs);
  // 报销：住宿按天、路费按覆盖的日期段
  const lodging = {};
  const travels = [];
  (DATA.expenses || []).forEach(function (exp) {
    if (exp.kind === 'travel') {
      travels.push({
        from: String(exp.from || '').slice(0, 10),
        to: String(exp.to || exp.from || '').slice(0, 10),
        amount: Number(exp.amount) || 0,
        note: exp.note || ''
      });
      return;
    }
    const day = String(exp.date || '').slice(0, 10);
    if (!day) return;
    lodging[day] = Math.round(((lodging[day] || 0) + (Number(exp.amount) || 0)) * 100) / 100;
  });
  // 行 = 课时行 + 「只有住宿、没有课」的天（住宿费按天也要露出来）
  const rows = recs.map(function (record) { return { record: record, date: record.date }; });
  // 判断「这天有没有课」要用没被规则筛掉的全部课时，避免整天的课被筛掉后冒出住宿空行
  const lessonDays = {};
  (DATA.records || []).forEach(function (record) {
    if (!matches(record) || !inRange(record)) return;
    lessonDays[record.date] = true;
  });
  const extraDays = [];
  const searching = typeof query !== 'undefined' && query !== '';
  Object.keys(lodging).sort().forEach(function (day) {
    if (searching) return;
    if (lessonDays[day]) return;
    if (allFrom && day < allFrom) return;
    if (allTo && day > allTo) return;
    rows.push({ record: null, date: day });
    extraDays.push(day);
  });
  rows.sort(function (a, b) {
    if (a.date !== b.date) return a.date < b.date ? -1 : 1;
    if (!a.record && !b.record) return 0;
    if (!a.record) return -1;
    if (!b.record) return 1;
    if (a.record.start === b.record.start) return 0;
    return a.record.start < b.record.start ? -1 : 1;
  });
  // 路费覆盖到哪些行
  const startAt = {};
  const placements = [];
  travels.forEach(function (item) {
    let first = -1;
    let last = -1;
    rows.forEach(function (row, index) {
      if (row.date >= item.from && row.date <= item.to) {
        if (first < 0) first = index;
        last = index;
      }
    });
    if (first >= 0) {
      const placement = { first: first, last: last, item: item };
      placements.push(placement);
      if (!startAt[first]) startAt[first] = [];
      startAt[first].push(placement);
    }
  });
  const travelTotal = placements.reduce(function (sum, p) { return sum + p.item.amount; }, 0);
  const lodgingTotal = Object.keys(lodging).reduce(function (sum, day) {
    if (allFrom && day < allFrom) return sum;
    if (allTo && day > allTo) return sum;
    return sum + lodging[day];
  }, 0);

  let html = rangeBar(recs, totals, { travel: travelTotal, lodging: lodgingTotal });
  html += columnBarHtml();
  if (!rows.length) {
    return html + '<div class="empty">' + (ruleFilterActive() ? '勾选的规则下没有课时' : '这段时间没有课时记录') + '</div>';
  }

  const showTravel = colOn('travel');
  const showLodging = colOn('lodging');
  const travelSpan = {};
  const travelHidden = {};
  if (showTravel) {
    const covered = {};
    rows.forEach(function (row, index) {
      if (covered[index]) return;
      const starts = startAt[index];
      if (!starts || !starts.length) return;
      const lastRow = Math.max.apply(null, starts.map(function (p) { return p.last; }));
      let span = 1;
      while (index + span <= lastRow && !startAt[index + span]) span += 1;
      travelSpan[index] = span;
      for (let k = 1; k < span; k++) covered[index + k] = true;
    });
    rows.forEach(function (_row, index) { if (covered[index]) travelHidden[index] = true; });
  }
  // 同一天的几节课：日期/星期/编号/住宿合并成一格
  const dayGroupSpan = {};
  const dayGroupHidden = {};
  {
    let index = 0;
    while (index < rows.length) {
      const day = rows[index].date;
      let end = index;
      while (end + 1 < rows.length && rows[end + 1].date === day) end += 1;
      if (end > index) {
        dayGroupSpan[index] = end - index + 1;
        for (let k = index + 1; k <= end; k++) dayGroupHidden[k] = true;
      }
      index = end + 1;
    }
  }

  const studentsLabel = recordsAllBigClass(recs) ? '授课内容' : '学生';
  const headers = ['日期'];
  if (colOn('week')) headers.push('星期');
  if (colOn('time')) headers.push('时间');
  if (colOn('subject')) headers.push('科目');
  if (colOn('students')) headers.push(studentsLabel);
  if (colOn('grade')) headers.push('年级');
  if (colOn('duration')) headers.push('时长');
  if (colOn('rule')) headers.push('规则');
  if (colOn('price')) headers.push('课时费');
  if (colOn('note')) headers.push('备注');
  if (colOn('id')) headers.push('编号');
  if (showLodging) headers.push('住宿费');
  if (showTravel) headers.push('路费');
  html += '<div class="table-scroll"><table class="all-table"><thead><tr>';
  headers.forEach(function (label) { html += '<th>' + esc(label) + '</th>'; });
  html += '</tr></thead><tbody>';

  rows.forEach(function (row, index) {
    const record = row.record;
    const day = row.date;
    html += '<tr' + (record ? '' : ' class="lodging-only"') + '>';
    if (dayGroupHidden[index]) {
      /* 日期被上面同一天的 rowspan 覆盖 */
    } else if (dayGroupSpan[index]) {
      html += '<td class="nowrap" rowspan="' + dayGroupSpan[index] + '">' + esc(day) + '</td>';
    } else {
      html += '<td class="nowrap">' + esc(day) + '</td>';
    }
    if (colOn('week')) {
      if (!dayGroupHidden[index]) {
        html += '<td class="nowrap"' + (dayGroupSpan[index] ? ' rowspan="' + dayGroupSpan[index] + '"' : '') + '>' +
          weekLabel(day) + '</td>';
      }
    }
    if (colOn('time')) html += record ? '<td class="nowrap">' + esc(record.start + '-' + record.end) + '</td>' : '<td></td>';
    if (colOn('subject')) html += record ? '<td class="nowrap">' + esc(record.subject) + '</td>' : '<td></td>';
    if (colOn('students')) html += record ? '<td class="left nowrap">' + esc((record.students || []).join('、')) + '</td>' : '<td></td>';
    if (colOn('grade')) html += record ? '<td class="nowrap">' + esc(record.grade) + '</td>' : '<td></td>';
    if (colOn('duration')) html += record ? '<td class="nowrap">' + duration(record) + ' 分钟</td>' : '<td></td>';
    if (colOn('rule')) html += record ? '<td class="nowrap">' + ruleSelectHtml(record) + '</td>' : '<td></td>';
    if (colOn('price')) html += record ? '<td class="nowrap">' + money(priceOf(record).total) + '</td>' : '<td></td>';
    if (colOn('note')) html += record ? '<td class="left note">' + esc(record.note) + '</td>' : '<td class="note"></td>';
    if (colOn('id')) {
      if (!dayGroupHidden[index]) {
        let ids = '';
        for (let k = index; k < index + (dayGroupSpan[index] || 1); k += 1) {
          if (!rows[k].record) continue;
          ids += (ids ? '、' : '') + String(rows[k].record.id || '');
        }
        const dayLabel = record ? (String(record.id || '').split('-')[0] || String(day).replace(/-/g, '')) : '';
        html += '<td class="nowrap"' + (dayGroupSpan[index] ? ' rowspan="' + dayGroupSpan[index] + '"' : '') +
          ' title="' + esc(ids) + '">' + esc(dayLabel) + '</td>';
      }
    }
    if (showLodging) {
      // 住宿费按天：每天固定一格（同一天多节课合并），没有住宿也是空的一格
      if (dayGroupHidden[index]) {
        /* 被当天第一行的 rowspan 覆盖 */
      } else {
        const span = dayGroupSpan[index] ? ' rowspan="' + dayGroupSpan[index] + '"' : '';
        if (lodging[day] !== undefined) {
          html += '<td class="exp-cell nowrap"' + span + '>' + money(lodging[day]) + '</td>';
        } else {
          html += '<td' + span + '></td>';
        }
      }
    }
    if (showTravel) {
      if (travelHidden[index]) {
        /* 被上一行的 rowspan 覆盖 */
      } else if (travelSpan[index]) {
        const starts = (startAt[index] || []).slice().sort(function (a, b) { return a.item.from < b.item.from ? -1 : 1; });
        let cell = '';
        starts.forEach(function (placement, order) {
          const item = placement.item;
          if (order > 0) cell += '<br>';
          cell += money(item.amount);
          if (item.from !== item.to) cell += '<div class="hint">' + esc(item.from.slice(5) + '~' + item.to.slice(5)) + '</div>';
          if (item.note) cell += '<div class="hint">' + esc(item.note) + '</div>';
        });
        html += '<td class="exp-cell nowrap" rowspan="' + travelSpan[index] + '">' + cell + '</td>';
      } else {
        html += '<td></td>';
      }
    }
    html += '</tr>';
  });

  const footParts = ['共 ' + recs.length + ' 节 · 合计 ' + hours(totals.mins) + ' 小时' + priceSuffix(totals)];
  if (extraDays.length) footParts.push('另有 ' + extraDays.length + ' 天只有住宿');
  if (showTravel && travelTotal > 0) footParts.push('路费 ' + money(travelTotal));
  if (showLodging && lodgingTotal > 0) footParts.push('住宿 ' + money(lodgingTotal));
  if ((showTravel && travelTotal > 0) || (showLodging && lodgingTotal > 0)) {
    const grand = Math.round((totals.amount + travelTotal + lodgingTotal) * 100) / 100;
    footParts.push('全部合计 ' + money(grand));
  }
  html += '</tbody><tfoot><tr><td colspan="' + headers.length + '">' + footParts.join(' · ') + '</td></tr></tfoot></table></div>';
  return html;
}
/* ALL-RECORDS-END */
/* CALPICK-BEGIN */
// 报销页的日期选择：路费选范围（允许只选一天）、住宿选一天；样式和筛选日历一致。
const pickerValues = {};
let pickerState = null;
function pickerDayCount(value) {
  if (!value || !value.from) return 0;
  const from = String(value.from).slice(0, 10);
  const to = String(value.to || value.from).slice(0, 10);
  const a = Date.parse(from + 'T00:00:00');
  const b = Date.parse(to + 'T00:00:00');
  if (!isFinite(a) || !isFinite(b) || b < a) return 1;
  return Math.round((b - a) / 86400000) + 1;
}
function pickerText(value) {
  if (!value || !value.from) return '选日期';
  const from = String(value.from).slice(0, 10);
  const to = value.to ? String(value.to).slice(0, 10) : '';
  if (!to || to === from) return from.slice(5);
  return from.slice(5) + ' ~ ' + to.slice(5) + '（' + pickerDayCount(value) + ' 天）';
}
function datePickBtn(key, mode, value) {
  return '<button type="button" class="date-pick" data-key="' + esc(key) + '" data-mode="' + esc(mode) +
    '" onclick="openPickerFor(this)">' + esc(pickerText(value)) + ' ▾</button>';
}
function pickerIso(year, month, day) {
  const m = month + 1;
  return year + '-' + (m < 10 ? '0' : '') + m + '-' + (day < 10 ? '0' : '') + day;
}
function pickerMonthOf(iso) {
  const matched = /^(\d{4})-(\d{2})-\d{2}$/.exec(String(iso || ''));
  if (matched) return { y: Number(matched[1]), m: Number(matched[2]) - 1 };
  const now = new Date();
  return { y: now.getFullYear(), m: now.getMonth() };
}
function findPickerButton(key) {
  if (typeof document.querySelector !== 'function') return null;
  try { return document.querySelector('.date-pick[data-key="' + key + '"]'); } catch (error) { return null; }
}
function openPickerFor(btn) {
  if (!btn || typeof btn.getAttribute !== 'function') return;
  const key = btn.getAttribute('data-key');
  const mode = btn.getAttribute('data-mode') === 'range' ? 'range' : 'day';
  const pop = document.getElementById('calpick');
  if (pickerState && pickerState.key === key && pop && pop.style.display === 'block') { closePicker(); return; }
  const current = pickerValues[key] || {};
  pickerState = {
    key: key,
    mode: mode,
    anchor: btn,
    from: String(current.from || '').slice(0, 10),
    to: String(current.to || '').slice(0, 10),
    month: pickerMonthOf(current.from),
  };
  renderPicker();
  if (!pop) return;
  pop.style.display = 'block';
  pickerPosition();
}
// 日历浮层是 position:fixed，坐标只在打开时算一次；页面一滚它就会停在原地，
// 所以滚动/改窗口大小时按按钮当前位置重新摆一次，按钮滚出视野就收起来。
function pickerPosition() {
  const pop = document.getElementById('calpick');
  const st = pickerState;
  if (!pop || !st || !st.anchor) return;
  if (typeof window === 'undefined') return;
  if (pop.style.display === 'none') return;
  if (typeof st.anchor.getBoundingClientRect !== 'function') return;
  const rect = st.anchor.getBoundingClientRect();
  const viewW = window.innerWidth || 1200;
  const viewH = window.innerHeight || 800;
  const margin = 8;
  if (rect.bottom < 0 || rect.top > viewH) { closePicker(); return; }
  const width = pop.offsetWidth || 330;
  const height = pop.offsetHeight || 0;
  const left = Math.max(margin, Math.min(rect.left, viewW - width - margin));
  let top = rect.bottom + 6;
  if (height && top + height > viewH - margin) {
    const above = rect.top - 6 - height;
    top = above >= margin ? above : Math.max(margin, viewH - height - margin);
  }
  pop.style.left = Math.round(left) + 'px';
  pop.style.top = Math.round(top) + 'px';
}
function renderPicker() {
  const pop = document.getElementById('calpick');
  if (!pop || !pickerState) return;
  const st = pickerState;
  const firstWeekday = new Date(st.month.y, st.month.m, 1).getDay();
  const daysInMonth = new Date(st.month.y, st.month.m + 1, 0).getDate();
  let grid = '';
  for (let i = 0; i < firstWeekday; i++) grid += '<span class="cal-empty"></span>';
  for (let d = 1; d <= daysInMonth; d++) {
    const iso = pickerIso(st.month.y, st.month.m, d);
    let cls = 'cal-day';
    if (st.mode === 'day') {
      if (iso === st.from) cls += ' edge';
    } else if (iso === st.from || iso === st.to) {
      cls += ' edge';
    } else if (st.from && st.to && iso > st.from && iso < st.to) {
      cls += ' in-range';
    }
    grid += '<button type="button" class="' + cls + '" data-pick="' + iso + '">' + d + '</button>';
  }
  let hint;
  if (st.mode === 'day') hint = st.from ? '已选 ' + st.from : '点一天';
  else if (st.from && st.to) hint = st.from + ' ~ ' + st.to;
  else if (st.from) hint = '已选开始 ' + st.from + '；再点结束日期，只上一天就直接点确定';
  else hint = '先点开始日期';
  pop.innerHTML = '<div class="cal-head"><button type="button" class="cal-nav" data-pnav="-1">‹</button>' +
    '<span>' + st.month.y + ' 年 ' + (st.month.m + 1) + ' 月</span>' +
    '<button type="button" class="cal-nav" data-pnav="1">›</button></div>' +
    '<div class="cal-week"><span>日</span><span>一</span><span>二</span><span>三</span><span>四</span><span>五</span><span>六</span></div>' +
    '<div class="cal-grid" id="pick-grid">' + grid + '</div>' +
    '<div class="cal-foot"><span class="hint">' + esc(hint) + '</span><div class="cal-actions">' +
    '<button type="button" class="btn" onclick="clearPicker()">清除</button>' +
    '<button type="button" class="btn" onclick="closePicker()">取消</button>' +
    '<button type="button" class="btn primary" onclick="applyPicker()">确定</button>' +
    '</div></div>';
  // 月份切换后浮层高度可能变（5 行→6 行），重新摆一次位置，避免超出窗口底部
  pickerPosition();
}
function pickerPick(iso) {
  const st = pickerState;
  if (!st || !iso) return;
  if (st.mode === 'day') {
    st.from = iso;
    st.to = iso;
  } else if (!st.from || st.to) {
    st.from = iso;
    st.to = '';
  } else if (iso < st.from) {
    st.to = st.from;
    st.from = iso;
  } else {
    st.to = iso;
  }
  renderPicker();
}
function pickerShift(step) {
  if (!pickerState || !step) return;
  let month = pickerState.month.m + step;
  let year = pickerState.month.y;
  while (month < 0) { month += 12; year -= 1; }
  while (month > 11) { month -= 12; year += 1; }
  pickerState.month = { y: year, m: month };
  renderPicker();
}
function applyPicker() {
  if (!pickerState) return;
  const st = pickerState;
  const from = st.from || '';
  const to = st.mode === 'range' ? (st.to || from) : from;
  pickerValues[st.key] = { from: from, to: to };
  closePicker();
  const btn = findPickerButton(st.key);
  if (btn) btn.textContent = pickerText(pickerValues[st.key]) + ' ▾';
  if (st.key.indexOf('row:') === 0) renderExpensePanel();
}
function clearPicker() {
  if (!pickerState) return;
  pickerState.from = '';
  pickerState.to = '';
  pickerValues[pickerState.key] = { from: '', to: '' };
  renderPicker();
  const btn = findPickerButton(pickerState.key);
  if (btn) btn.textContent = '选日期 ▾';
}
function closePicker() {
  const pop = document.getElementById('calpick');
  if (pop) { pop.style.display = 'none'; pop.innerHTML = ''; }
  pickerState = null;
}
function onPickerClick(event) {
  const target = event.target;
  if (!target || typeof target.closest !== 'function') return;
  if (target.closest('.date-pick')) return;  // 由按钮自己的 onclick 打开/收起
  const pop = document.getElementById('calpick');
  if (!pop || pop.style.display === 'none') return;
  if (target.closest('#calpick')) {
    const nav = target.closest('[data-pnav]');
    if (nav) { pickerShift(Number(nav.getAttribute('data-pnav'))); return; }
    const day = target.closest('[data-pick]');
    if (day) { pickerPick(day.getAttribute('data-pick')); return; }
    return;
  }
  if (target.isConnected === false) return;
  closePicker();
}
if (typeof document.addEventListener === 'function') {
  document.addEventListener('click', onPickerClick);
}
// 滚动事件不冒泡，但捕获阶段能经过 window，所以用 capture 监听，页面内滚动容器也覆盖得到。
if (typeof window !== 'undefined' && typeof window.addEventListener === 'function') {
  window.addEventListener('scroll', pickerPosition, true);
  window.addEventListener('resize', pickerPosition);
}
/* CALPICK-END */
/* EXPENSE-BEGIN */
const EXPENSE_API = apiBase() + '/api/expenses';
const EXPENSE_KIND_LABEL = { travel: '路费', lodging: '住宿' };
function expenseLabel(e) { return EXPENSE_KIND_LABEL[e.kind] || e.kind; }
function expenseFirst(e) { return String(e.kind === 'travel' ? e.from : e.date).slice(0, 10); }
function expenseLast(e) { return String(e.kind === 'travel' ? e.to : e.date).slice(0, 10); }
function expenseMonth(e) { return expenseFirst(e).slice(0, 7); }
function expenseDays(e) {
  if (e.kind !== 'travel') return 1;
  const a = Date.parse(expenseFirst(e) + 'T00:00:00');
  const b = Date.parse(expenseLast(e) + 'T00:00:00');
  if (!isFinite(a) || !isFinite(b) || b < a) return 0;
  return Math.round((b - a) / 86400000) + 1;
}
function expenseTotals(list) {
  let travel = 0, lodging = 0;
  list.forEach(function (e) {
    const v = Number(e.amount) || 0;
    if (e.kind === 'travel') travel += v; else lodging += v;
  });
  travel = Math.round(travel * 100) / 100;
  lodging = Math.round(lodging * 100) / 100;
  return { travel: travel, lodging: lodging, total: Math.round((travel + lodging) * 100) / 100, count: list.length };
}
function monthText(m) { return m.slice(0, 4) + ' 年 ' + Number(m.slice(5, 7)) + ' 月'; }
function expenseRoute(e) { return 'E' + expenseFirst(e).replace(/-/g, ''); }
function expenseRowHtml(e) {
  const id = esc(e.id);
  const kind = e.kind === 'travel' ? 'travel' : 'lodging';
  const key = 'row:' + e.id;
  const picked = pickerValues[key] || { from: expenseFirst(e), to: expenseLast(e) };
  const dates = datePickBtn(key, kind === 'travel' ? 'range' : 'day', picked) +
    '<span class="exp-days">' + (kind === 'travel' ? pickerDayCount(picked) + ' 天' : '1 晚') + '</span>';
  return '<div class="exp-row" data-id="' + id + '" data-kind="' + kind + '">' +
    '<span class="exp-tag ' + kind + '">' + expenseLabel(e) + '</span>' + dates +
    '<input type="number" class="amount" min="0" step="0.01" value="' + esc(e.amount) + '"><span>元</span>' +
    '<input class="note" value="' + esc(e.note || '') + '" placeholder="备注（可选）">' +
    '<button class="btn" onclick="saveExpenseRow(\'' + id + '\')">保存</button>' +
    '<button class="btn danger" onclick="deleteExpenseRow(\'' + id + '\')">删除</button>' +
    '</div>';
}
function expenseAddHtml() {
  if (!pickerValues['new-travel']) pickerValues['new-travel'] = { from: '', to: '' };
  if (!pickerValues['new-lodging']) pickerValues['new-lodging'] = { from: '', to: '' };
  return '<div class="exp-add exp-say"><h3>说一句话，自动识别（路费按时间段、住宿按天）</h3><div class="exp-form">' +
    '<input class="note" id="expense-say" placeholder="例：11月3号到5号路费100，4号酒店20">' +
    '<button class="btn primary" onclick="sayExpense()">识别并记录</button>' +
    '</div><div class="hint">认得出「11月3号到5号路费100」「4号酒店20块」「昨天打车35」「上周五到周日路费300」这类说法。</div></div>' +
    '<div class="exp-add"><h3>加一条路费（一段时间的来回路费一起算）</h3><div class="exp-form">' +
    datePickBtn('new-travel', 'range', pickerValues['new-travel']) +
    '<input type="number" id="new-travel-amount" class="amount" min="0" step="0.01" placeholder="金额"><span>元</span>' +
    '<input class="note" id="new-travel-note" placeholder="备注，如「杭州来回 + 打车」">' +
    '<button class="btn primary" onclick="addTravel()">添加路费</button>' +
    '</div><div class="hint">选开始和结束日期；只上一天的话选一天直接确定。</div></div>' +
    '<div class="exp-add"><h3>加一条住宿（一天一条）</h3><div class="exp-form">' +
    datePickBtn('new-lodging', 'day', pickerValues['new-lodging']) +
    '<input type="number" id="new-lodging-amount" class="amount" min="0" step="0.01" placeholder="金额"><span>元</span>' +
    '<input class="note" id="new-lodging-note" placeholder="备注，如「汉庭」">' +
    '<button class="btn primary" onclick="addLodging()">添加住宿</button>' +
    '</div></div>';
}
function renderExpensePanel() {
  const panel = document.getElementById('panel');
  const list = (DATA.expenses || []).slice().sort(function (a, b) {
    return expenseFirst(a).localeCompare(expenseFirst(b)) || String(a.id).localeCompare(String(b.id));
  });
  // 每行的日期选择器回填当前值（已改过的不覆盖；保存成功会重载页面）
  list.forEach(function (e) {
    const key = 'row:' + e.id;
    if (!pickerValues[key]) {
      pickerValues[key] = e.kind === 'travel' ? { from: e.from, to: e.to } : { from: e.date, to: e.date };
    }
  });
  const totals = expenseTotals(list);
  const travelCount = list.filter(function (e) { return e.kind === 'travel'; }).length;
  let html = '<div class="exp-head"><h2>报销</h2><div class="day-actions">';
  if (DATA.expenseLinks && DATA.expenseLinks.master) {
    html += '<a class="btn" href="' + DATA.expenseLinks.master + '" rel="noopener" onclick="return openExpenseMaster()">打开报销总表 Excel</a>';
  }
  html += '</div></div>';
  html += '<div class="exp-cards">' +
    '<div class="exp-card"><b>' + money(totals.travel) + '</b><span>路费 · ' + travelCount + ' 条</span></div>' +
    '<div class="exp-card"><b>' + money(totals.lodging) + '</b><span>住宿 · ' + (list.length - travelCount) + ' 晚</span></div>' +
    '<div class="exp-card"><b>' + money(totals.total) + '</b><span>合计</span></div>' +
    '</div>';
  html += expenseAddHtml();
  if (!list.length) {
    html += '<div class="empty">还没有报销记录。<br><span class="hint">跟我说一句「11月3号到5号路费100，4号酒店20」，这里就会出现。</span></div>';
  } else {
    const groups = new Map();
    list.forEach(function (e) {
      const key = expenseMonth(e);
      if (!groups.has(key)) groups.set(key, []);
      groups.get(key).push(e);
    });
    const keys = [...groups.keys()].sort().reverse();
    keys.forEach(function (key) {
      const items = groups.get(key);
      const sub = expenseTotals(items);
      html += '<div class="exp-month"><h3>' + monthText(key) + ' · 合计 ' + money(sub.total) +
        '（路费 ' + money(sub.travel) + ' / 住宿 ' + money(sub.lodging) + '）</h3>';
      items.forEach(function (e) { html += expenseRowHtml(e); });
      html += '</div>';
    });
  }
  panel.innerHTML = html;
}
function expenseInput(id) { const el = document.getElementById(id); return el ? el.value : ''; }
function expenseRequest(body) {
  return fetch(EXPENSE_API, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify(body)
  }).then(function (response) {
    return response.json().then(function (data) { return { status: response.status, data: data }; });
  });
}
function handleExpenseResult(result, doneText) {
  if (result.data && result.data.ok) {
    const warnings = (result.data.warnings || []).concat(result.data.exports && result.data.exports.warnings ? result.data.exports.warnings : []);
    if (warnings.length) { showToast(doneText + '；' + warnings.join('；')); }
    location.reload();
    return;
  }
  showToast('保存失败：' + ((result.data && result.data.error) || '未知错误'));
}
function collectExpenseRow(id) {
  const row = document.querySelector('.exp-row[data-id="' + id + '"]');
  if (!row) return null;
  const kind = row.getAttribute('data-kind');
  const picked = pickerValues['row:' + id] || {};
  const payload = { id: id, kind: kind };
  if (kind === 'travel') {
    payload.from = picked.from || '';
    payload.to = picked.to || picked.from || '';
  } else {
    payload.date = picked.from || '';
  }
  payload.amount = row.querySelector('.amount').value;
  payload.note = row.querySelector('.note').value;
  return payload;
}
function saveExpenseRow(id) {
  const payload = collectExpenseRow(id);
  if (!payload) return;
  expenseRequest({ action: 'save', expense: payload }).then(function (result) {
    handleExpenseResult(result, '已保存');
  }).catch(function () { showToast('保存失败：本地服务未启动（双击 启动课时表.cmd）'); });
}
let pendingExpenseDelete = null;
function deleteExpenseRow(id) {
  // 页面内两次点击确认（不用浏览器弹窗：内嵌预览的 iframe 常常把 confirm 拦掉）
  if (pendingExpenseDelete !== id) {
    pendingExpenseDelete = id;
    if (typeof document.querySelectorAll === 'function') {
      document.querySelectorAll('.exp-row').forEach(function (row) {
        const btn = row.querySelector('.btn.danger');
        if (btn) btn.textContent = row.getAttribute('data-id') === id ? '再点一次确认' : '删除';
      });
    }
    showToast('再点一次那条记录上的「再点一次确认」就删除');
    return;
  }
  pendingExpenseDelete = null;
  expenseRequest({ action: 'delete', id: id }).then(function (result) {
    handleExpenseResult(result, '已删除');
  }).catch(function () { showToast('删除失败：本地服务未启动（双击 启动课时表.cmd）'); });
}
function addTravel() {
  const picked = pickerValues['new-travel'] || {};
  const from = picked.from || '';
  const to = picked.to || from;
  const amount = expenseInput('new-travel-amount');
  if (!from) { showToast('路费要先选日期（起止可以同一天）'); return; }
  if (amount === '' || Number(amount) <= 0) { showToast('填一下路费金额'); return; }
  expenseRequest({ action: 'save', expense: { kind: 'travel', from: from, to: to, amount: amount, note: expenseInput('new-travel-note') } })
    .then(function (result) { handleExpenseResult(result, '已添加路费'); })
    .catch(function () { showToast('添加失败：本地服务未启动（双击 启动课时表.cmd）'); });
}
function addLodging() {
  const picked = pickerValues['new-lodging'] || {};
  const day = picked.from || '';
  const amount = expenseInput('new-lodging-amount');
  if (!day) { showToast('住宿要先选日期'); return; }
  if (amount === '' || Number(amount) <= 0) { showToast('填一下住宿金额'); return; }
  expenseRequest({ action: 'save', expense: { kind: 'lodging', date: day, amount: amount, note: expenseInput('new-lodging-note') } })
    .then(function (result) { handleExpenseResult(result, '已添加住宿'); })
    .catch(function () { showToast('添加失败：本地服务未启动（双击 启动课时表.cmd）'); });
}
function openExpenseMaster() {
  openViaServer(apiBase() + '/api/open-expense?master=1');
  return false;
}
function expenseSayDone(result) {
  if (result.data && result.data.ok) {
    if (typeof setView === 'function') setView('expense', true);  // 钉住报销页签
    if (result.data.intent === 'delete') {
      const ids = (result.data.deleted || []).map(function (row) { return row.id; });
      DATA.expenses = (DATA.expenses || []).filter(function (row) { return ids.indexOf(row.id) === -1; });
      renderExpensePanel();
      const warnings = result.data.warnings || [];
      showToast((result.data.message || '删掉了') + (warnings.length ? '；' + warnings.join('；') : ''));
      return;
    }
    (result.data.created || []).forEach(function (row) { DATA.expenses.push(row); });
    renderExpensePanel();
    const warnings = (result.data.warnings || []).concat(result.data.exports && result.data.exports.warnings ? result.data.exports.warnings : []);
    const count = (result.data.created || []).length;
    showToast((result.data.message || (count ? '记好了 ' + count + ' 条' : '记好了')) + (warnings.length ? '；' + warnings.join('；') : ''));
    return;
  }
  showToast('没识别出来：' + ((result.data && result.data.error) || '换个说法试试'));
}
function sayExpense() {
  const el = document.getElementById('expense-say');
  const text = el ? String(el.value || '').trim() : '';
  if (!text) { showToast('先说一句，比如「11月3号到5号路费100」，或者「11月4号酒店删除」'); return; }
  expenseRequest({ action: 'say', text: text }).then(function (result) {
    const body = result.data || {};
    if (body.ok && body.intent === 'delete') {
      const matches = body.matches || [];
      if (!matches.length) { showToast(body.message || '这段时间没有匹配的报销'); return; }
      showSayConfirm('expense', text, body.message, matches);
      return;
    }
    expenseSayDone(result);
  }).catch(function () {
    showToast('识别失败：本地服务未启动（双击 启动课时表.cmd）');
  });
}
/* EXPENSE-END */
/* SAY-CONFIRM-BEGIN */
let sayPending = null;
function showSayConfirm(kind, text, message, matches) {
  const box = document.getElementById('say-confirm');
  sayPending = { kind: kind, text: text, matches: matches };
  if (!box) return;
  const rows = matches.map(function (item) {
    if (kind === 'expense') {
      const span = item.kind === 'travel' ? item.from + '~' + item.to : item.date;
      return '<li>' + esc(item.id) + ' ' + esc(item.kind === 'travel' ? '路费' : '住宿') + ' ' +
        esc(span) + ' ' + money(item.amount) + '</li>';
    }
    return '<li>' + esc(item.date) + ' ' + esc(item.start + '-' + item.end) + ' ' +
      esc(item.subject) + ' ' + esc((item.students || []).join('、')) + '</li>';
  }).join('');
  box.innerHTML = '<h4>' + esc(message || '确认删除') + '</h4><ul>' + rows + '</ul>' +
    '<div class="actions">' +
      '<button class="btn danger" onclick="confirmSayDelete()">确认删除 ' + matches.length + ' 条</button>' +
      '<button class="btn" onclick="cancelSayDelete()">取消</button>' +
    '</div>';
  box.style.display = 'block';
}
function clearSayConfirm() {
  const box = document.getElementById('say-confirm');
  if (box) { box.style.display = 'none'; box.innerHTML = ''; }
  sayPending = null;
}
function cancelSayDelete() {
  clearSayConfirm();
  showToast('已取消，没有删除');
}
function confirmSayDelete() {
  if (!sayPending) return;
  const pending = sayPending;
  clearSayConfirm();
  if (pending.kind === 'expense') {
    expenseRequest({ action: 'say', text: pending.text, confirm: true }).then(expenseSayDone).catch(function () {
      showToast('删除失败：本地服务未启动（双击 启动课时表.cmd）');
    });
    return;
  }
  lessonSayRequest({ action: 'say', text: pending.text, confirm: true }).then(lessonSayDone).catch(function () {
    showToast('删除失败：本地服务未启动（双击 启动课时表.cmd）');
  });
}
/* SAY-CONFIRM-END */
/* LESSON-SAY-BEGIN */
function lessonSayRequest(payload) {
  return fetch(apiBase() + '/api/lessons', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify(payload)
  }).then(function (response) {
    return response.json().then(function (data) { return { status: response.status, data: data }; });
  });
}
function lessonSayDone(result) {
  const body = result.data || {};
  if (body.ok) {
    const added = body.records || [];
    added.forEach(function (record) {
      const index = DATA.records.findIndex(function (item) { return item.id === record.id; });
      if (index >= 0) DATA.records[index] = record;
      else DATA.records.push(record);
    });
    byDate.clear();
    DATA.records.forEach(function (record) {
      if (!byDate.has(record.date)) byDate.set(record.date, []);
      byDate.get(record.date).push(record);
    });
    DATA.records.forEach(function (record) {
      const list = byDate.get(record.date);
      if (list) list.sort(function (a, b) {
        return a.start.localeCompare(b.start) || a.end.localeCompare(b.end);
      });
    });
    if (body.intent === 'delete') {
      const ids = (body.deleted || []).map(function (record) { return record.id; });
      DATA.records = DATA.records.filter(function (record) { return ids.indexOf(record.id) === -1; });
      byDate.clear();
      DATA.records.forEach(function (record) {
        if (!byDate.has(record.date)) byDate.set(record.date, []);
        byDate.get(record.date).push(record);
      });
    }
    if (added.length) currentDate = added[0].date;
    render();  // 就地刷新（不重载页面，页签不会被重置）
    const warnings = body.warnings || [];
    showToast((body.message || '记好了') + (warnings.length ? '；' + warnings.join('；') : ''));
    return;
  }
  showToast('没识别出来：' + ((body.error) || '换个说法试试'));
}
function sayLesson() {
  const el = document.getElementById('lesson-say');
  const text = el ? String(el.value || '').trim() : '';
  if (!text) {
    showToast('先说一句，比如「11月3号下午2点到3点半教了张三初二数学」，或者「11月30号的删除」');
    return;
  }
  lessonSayRequest({ action: 'say', text: text }).then(function (result) {
    const body = result.data || {};
    if (body.ok && body.intent === 'delete') {
      const matches = body.matches || [];
      if (!matches.length) { showToast(body.message || '这段时间没有匹配的课时'); return; }
      showSayConfirm('lesson', text, body.message, matches);
      return;
    }
    lessonSayDone(result);
  }).catch(function () {
    showToast('识别失败：本地服务未启动（双击 启动课时表.cmd）');
  });
}
/* LESSON-SAY-END */
function renderPanel() {
  const panel = document.getElementById('panel');
  if (view !== 'all') calOpen = false;
  if (view === 'rules') { renderRules(); return; }
  if (view === 'expense') { renderExpensePanel(); return; }
  if (!DATA.records || !DATA.records.length) {
    panel.innerHTML = '<div class="empty">还没有课时记录。<br><span class="hint">跟我说一句「今天下午 2 点到 3 点半，教了张三数学」，这里就会出现。</span></div>';
    return;
  }
  if (view === 'all') {
    panel.innerHTML = renderAll();
    initRangeWidget();
    initRuleFilter();
    return;
  }
  const dates = visibleDates();
  if (!dates.length) { panel.innerHTML = '<div class="empty">没有匹配的记录</div>'; return; }
  if (dates.indexOf(currentDate) === -1) currentDate = dates[dates.length - 1];
  const recs = byDate.get(currentDate).filter(matches);
  const link = (DATA.dayLinks || {})[currentDate];
  let html = '<div class="day-head"><h2>' + dayLabel(currentDate) + '</h2><div class="day-actions">';
  if (link) html += '<a class="btn" href="' + link + '" rel="noopener" onclick="return openDay(this.href, \'' + currentDate + '\')">打开当日 Excel</a>';
  html += '<button class="btn" onclick="window.print()">打印本页</button></div></div>';
  if (recs.length) html += dayRuleBarHtml(recs);
  html += recs.length ? dayTable(recs) : '<div class="empty">该日没有匹配的记录</div>';
  panel.innerHTML = html;
}
function examplePrice(index, people, mins) {
  const t = draft.tiers[index];
  if (!t) return '';
  const hourly = Number(t.hourly) || 0;
  if (hourly <= 0) return '待定价';
  const n = Number(t.group.start_from) || 1;
  const m = Number(t.group.extra_per_student) || 0;
  const extraCount = Math.max(0, people - n + 1);
  const total = Math.round((hourly * mins / 60 + extraCount * m) * 100) / 100;
  return money(total);
}
function updateDraft(index, field, value) {
  const t = draft.tiers[index];
  if (!t) return;
  if (field === 'grades') {
    t.grades = String(value).split(/[,，、\s]+/).filter(function (g) { return g; });
  } else if (field === 'hourly') {
    t.hourly = Number(value) || 0;
  } else if (field === 'start_from') {
    t.group.start_from = Math.max(1, parseInt(value, 10) || 1);
  } else if (field === 'extra') {
    t.group.extra_per_student = Number(value) || 0;
  }
  const example = document.getElementById('ex-' + index);
  if (example) {
    example.textContent = '示例：2 人 2 小时 → ' + examplePrice(index, 2, 120) + '；3 人 → ' + examplePrice(index, 3, 120);
  }
}
function unmatchedHtml() {
  const groups = new Map();
  let count = 0;
  (DATA.records || []).forEach(function (r) {
    const p = priceOf(r);
    if (p.total != null) return;
    count += 1;
    const key = (r.grade || '（未填年级）') + ' · ' + p.reason;
    if (!groups.has(key)) groups.set(key, []);
    groups.get(key).push(r);
  });
  if (!groups.size) return '';
  let html = '<div class="warn-box"><b>待定价 ' + count + ' 节</b><ul>';
  groups.forEach(function (list, key) {
    html += '<li>' + esc(key) + '：' + list.length + ' 节（' + list.slice(0, 3).map(function (r) {
      return esc(r.date.slice(5) + ' ' + r.subject);
    }).join('、') + (list.length > 3 ? '…' : '') + '）</li>';
  });
  return html + '</ul></div>';
}
/* RULE-STATS-BEGIN */
// 规则管理：默认规则 + 各规则课时占比（环形图）+ 折叠的兜底单价
const DONUT_COLORS = ['#2f5597', '#c2410c', '#15803d', '#7c3aed', '#be185d', '#0f766e', '#b45309', '#0369a1'];
function percentText(share) {
  const value = Math.round((Number(share) || 0) * 1000) / 10;
  return (value % 1 === 0 ? String(Math.round(value)) : value.toFixed(1)) + '%';
}
function donutHtml(buckets) {
  const list = buckets || [];
  const totalMinutes = list.reduce(function (sum, b) { return sum + Number(b.minutes || 0); }, 0);
  if (!list.length || totalMinutes <= 0) {
    return '<div class="pie-empty">还没有课时，记一节就有图了</div>';
  }
  const size = 168;
  const r = 62;
  const cx = size / 2;
  const cy = size / 2;
  const circumference = 2 * Math.PI * r;
  let offset = 0;
  let rings = '';
  list.forEach(function (bucket, index) {
    const length = Math.max(0, Number(bucket.share) || 0) * circumference;
    const color = DONUT_COLORS[index % DONUT_COLORS.length];
    rings += '<circle cx="' + cx + '" cy="' + cy + '" r="' + r + '" fill="none" stroke="' + color +
      '" stroke-width="22" stroke-dasharray="' + length.toFixed(2) + ' ' + (circumference - length).toFixed(2) +
      '" stroke-dashoffset="' + (-offset).toFixed(2) + '"></circle>';
    offset += length;
  });
  return '<svg class="donut" viewBox="0 0 ' + size + ' ' + size + '" role="img" aria-label="各规则课时占比">' +
    '<g transform="rotate(-90 ' + cx + ' ' + cy + ')">' + rings + '</g>' +
    '<text x="' + cx + '" y="' + (cy - 2) + '" text-anchor="middle" class="donut-total">' + esc(hours(totalMinutes)) + '</text>' +
    '<text x="' + cx + '" y="' + (cy + 16) + '" text-anchor="middle" class="donut-unit">小时</text>' +
  '</svg>';
}
function ruleLegendHtml(buckets) {
  const list = buckets || [];
  if (!list.length) return '';
  let html = '<div class="pie-legend">';
  list.forEach(function (bucket, index) {
    const color = DONUT_COLORS[index % DONUT_COLORS.length];
    html += '<div class="pie-row"><span class="pie-dot" style="background:' + color + '"></span>' +
      '<span class="pie-name">' + esc(bucket.label) + '</span>' +
      '<span class="pie-meta">' + Number(bucket.sessions) + ' 节 · ' + esc(hours(bucket.minutes || 0)) +
        ' 小时 · ' + percentText(bucket.share) + '</span></div>';
  });
  return html + '</div>';
}
function defaultRuleOptionsHtml() {
  const current = String((PRICING && PRICING.default_rule) || '');
  const missing = !!current && !ruleById(current);
  let html = '<option value=""' + (!current ? ' selected' : '') + '>按年级段（不设默认）</option>';
  if (missing) html += '<option value="" selected>规则已删除（按年级段）</option>';
  RULES.forEach(function (rule) {
    const id = String(rule.id);
    html += '<option value="' + esc(id) + '"' + (id === current ? ' selected' : '') + '>' +
      esc(ruleShortText(rule)) + '</option>';
  });
  return html;
}
/* RULE-STATS-END */
/* RULES-VIEW-BEGIN */
function tierEditorHtml() {
  let html = '';
  (draft.tiers || []).forEach(function (t, i) {
    html += '<div class="tier-card"><div class="tier-title">' + esc(t.name) + '</div>' +
      '<label>适用年级<input data-i="' + i + '" data-f="grades" value="' + esc((t.grades || []).join('，')) + '"></label>' +
      ((t.grades || []).length ? '' : '<div class="hint error">该段没有适用年级，不会被使用</div>') +
      '<label>每小时课时费（元）<input type="number" min="0" step="1" data-i="' + i + '" data-f="hourly" value="' + esc(t.hourly) + '"></label>' +
      '<label>从第 <input type="number" min="1" step="1" class="mini" data-i="' + i + '" data-f="start_from" value="' + esc(t.group.start_from) + '"> 个学生起，每多 1 人加 <input type="number" min="0" step="1" class="mini" data-i="' + i + '" data-f="extra" value="' + esc(t.group.extra_per_student) + '"> 元</label>' +
      '<div class="hint" id="ex-' + i + '">示例：2 人 2 小时 → ' + examplePrice(i, 2, 120) + '；3 人 → ' + examplePrice(i, 3, 120) + '</div></div>';
  });
  html += '<div class="rules-actions"><button class="btn primary" id="save-rules" onclick="saveRules()">保存单价</button>' +
    '<button class="btn" id="reset-rules" onclick="resetRules()">恢复默认</button>' +
    '<button class="btn" id="cancel-rules" onclick="cancelRules()">取消</button>' +
    '<span id="rule-msg" class="hint"></span></div>';
  return html;
}
function ruleAdminHtml() {
  if (!draft) draft = clone(PRICING);
  const defaultRule = ruleById(PRICING.default_rule);
  const buckets = ruleBuckets(DATA.records || []);
  let html = '<div class="rules-head"><h2>规则管理</h2><div class="hint">这节课按哪条规则算钱；新记的课时默认用下面选的这条。</div></div>';
  if (location.protocol === 'file:') {
    html += '<div class="banner">规则可以直接改；保存需要本地服务在运行（双击 <b>启动课时表.cmd</b>，或让助手帮你启动）。</div>';
  }
  html += '<div class="rm-card">' +
    '<div class="rm-head"><b>默认课时费规则</b><span class="hint">' +
      (RULES.length ? '新记的课时自动用它；已经记过的课不受影响' : '还没有可用规则——先去老师主页的「课时费规则」新建一条') +
    '</span></div>' +
    '<div class="rm-actions"><select class="rm-select" id="default-rule-select">' + defaultRuleOptionsHtml() + '</select>' +
    '<button class="btn primary" onclick="saveDefaultRule()">保存默认规则</button>' +
    '<span class="hint" id="default-rule-msg"></span></div>' +
    (defaultRule ? '<div class="hint rm-now">现在默认：' + esc(ruleShortText(defaultRule)) + '</div>' : '') +
    '</div>';
  html += '<div class="rm-card">' +
    '<div class="rm-head"><b>各规则课时占比</b><span class="hint">按累计小时算；「全部记录」里可以按规则筛选</span></div>' +
    '<div class="pie-wrap">' + donutHtml(buckets) + ruleLegendHtml(buckets) + '</div>' +
    '</div>';
  html += '<details class="tier-fold"><summary>年级段兜底单价（没有规则、或规则没填这一段时用）</summary>' +
    tierEditorHtml() + '</details>';
  html += unmatchedHtml();
  return html;
}
function renderRules() {
  const panel = document.getElementById('panel');
  if (!panel) return;
  panel.innerHTML = ruleAdminHtml();
  if (typeof panel.querySelectorAll === 'function') {
    panel.querySelectorAll('input[data-f]').forEach(function (input) {
      input.addEventListener('input', function () {
        updateDraft(input.dataset.i, input.dataset.f, input.value);
      });
    });
  }
}
function defaultRuleState() {
  return String((PRICING && PRICING.default_rule) || '');
}
function tierPayload(tiers) {
  return (tiers || []).map(function (t) {
    return {
      id: t.id,
      name: t.name,
      grades: t.grades,
      hourly: Number(t.hourly) || 0,
      group: {
        start_from: Number(t.group.start_from) || 1,
        extra_per_student: Number(t.group.extra_per_student) || 0
      }
    };
  });
}
function saveDefaultRule() {
  const box = document.getElementById('default-rule-select');
  const msg = document.getElementById('default-rule-msg');
  if (!box) return null;
  const value = String(box.value || '');
  if (msg) { msg.textContent = '保存中…'; msg.className = 'hint'; }
  return fetch(API_URL, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ tiers: tierPayload(PRICING.tiers), default_rule: value })
  }).then(function (response) {
    return response.json().then(function (body) { return { status: response.status, body: body }; });
  }).then(function (result) {
    if (result.body && result.body.ok) {
      PRICING.default_rule = value;
      renderRateLine();
      renderRules();
      showToast(value ? '默认规则已保存' : '已取消默认规则');
      return result.body;
    }
    if (msg) {
      msg.textContent = (result.body && result.body.error) || '保存失败';
      msg.className = 'hint error';
    }
    return null;
  }).catch(function () {
    if (msg) {
      msg.textContent = '保存失败：本地服务没启动。双击 启动课时表.cmd 后重试。';
      msg.className = 'hint error';
    }
    return null;
  });
}
function saveRules() {
  const msg = document.getElementById('rule-msg');
  if (msg) { msg.textContent = '保存中…'; msg.className = 'hint'; }
  fetch(API_URL, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ tiers: tierPayload(draft.tiers), default_rule: defaultRuleState() })
  }).then(function (response) {
    return response.json().then(function (body) { return { status: response.status, body: body }; });
  }).then(function (result) {
    if (result.body && result.body.ok) { location.reload(); return; }
    if (msg) {
      msg.textContent = (result.body && result.body.error) || '保存失败';
      msg.className = 'hint error';
    }
  }).catch(function () {
    if (msg) {
      msg.textContent = '保存失败：本地服务未启动。双击 启动课时表.cmd 后重试。';
      msg.className = 'hint error';
    }
  });
}
function resetRules() {
  if (DATA.defaults && DATA.defaults.tiers) {
    draft = clone(DATA.defaults);
    renderRules();
  }
}
function cancelRules() {
  draft = clone(PRICING);
  renderRules();
}
/* RULES-VIEW-END */
function render() { renderRateLine(); renderStats(); renderNav(); renderPanel(); syncMasterLink(); }
/* VIEW-STATE-BEGIN */
const VIEW_IDS = ['day', 'all', 'expense', 'rules'];
function savedViewMemory() {
  try {
    const raw = String((typeof location !== 'undefined' && location.hash) || '').replace('#', '');
    if (VIEW_IDS.indexOf(raw) >= 0) return raw;
  } catch (error) { /* 忽略 */ }
  try {
    const saved = JSON.parse((typeof window !== 'undefined' && window.name) || '{}') || {};
    if (VIEW_IDS.indexOf(saved.lessonView) >= 0) return saved.lessonView;
  } catch (error) { /* 忽略 */ }
  try {
    const saved = String((typeof sessionStorage !== 'undefined' && sessionStorage.getItem('lessonView')) || '');
    if (VIEW_IDS.indexOf(saved) >= 0) return saved;
  } catch (error) { /* 忽略 */ }
  return '';
}
function viewFromHash() {
  const memory = savedViewMemory();
  if (memory) return memory;
  try {
    const fromServer = String((typeof DATA !== 'undefined' && DATA && DATA.lastView) || '');
    if (VIEW_IDS.indexOf(fromServer) >= 0) return fromServer;
  } catch (error) { /* 忽略 */ }
  return 'day';
}
// 页面被浏览器/预览器整页重载时（比如预览器盯着文件变动自动刷新），
// 本地记忆可能丢；这时向服务端问一下上次停留的页签。
function restoreViewFromServer() {
  if (savedViewMemory()) return;
  if (typeof fetch !== 'function') return;
  try {
    fetch(apiBase() + '/api/ui-view').then(function (response) { return response.json(); }).then(function (body) {
      const serverView = body && body.lastView;
      if (VIEW_IDS.indexOf(serverView) >= 0 && serverView !== view) {
        setView(serverView, true);
        render();
      }
    }).catch(function () { /* 忽略 */ });
  } catch (error) { /* 忽略 */ }
}
function rememberView(name) {
  try {
    if (typeof window === 'undefined') return;
    let state = {};
    try { state = JSON.parse(window.name || '{}') || {}; } catch (error) { state = {}; }
    state.lessonView = name;
    window.name = JSON.stringify(state);
  } catch (error) { /* 忽略 */ }
}
function markActiveTab() {
  if (typeof document.querySelectorAll !== 'function') return;
  document.querySelectorAll('.tab').forEach(function (b) {
    b.classList.toggle('active', b.dataset.view === view);
  });
}
function setView(next, silent) {
  view = VIEW_IDS.indexOf(next) >= 0 ? next : 'day';
  markActiveTab();
  rememberView(view);
  try {
    if (typeof sessionStorage !== 'undefined') sessionStorage.setItem('lessonView', view);
  } catch (error) { /* 忽略 */ }
  if (!silent) {
    try {
      if (typeof history !== 'undefined' && history.replaceState) history.replaceState(null, '', '#' + view);
    } catch (error) { /* file:// 下可能被拒，忽略 */ }
    render();
  }
  try {
    if (typeof fetch === 'function') {
      fetch(apiBase() + '/api/ui-view?view=' + encodeURIComponent(view)).catch(function () { /* 忽略 */ });
    }
  } catch (error) { /* 忽略 */ }
}
/* VIEW-STATE-END */

document.querySelectorAll('.tab').forEach(function (btn) {
  btn.addEventListener('click', function () {
    setView(btn.dataset.view);
  });
});
document.getElementById('dates').addEventListener('click', function (e) {
  const btn = e.target.closest('.date-btn');
  if (!btn) return;
  currentDate = btn.dataset.date;
  setView('day');
});
document.getElementById('q').addEventListener('input', function (e) {
  query = e.target.value.trim();
  render();
});

if (!DATA.masterLink) {
  const masterLink = document.getElementById('master-link');
  if (masterLink) masterLink.style.display = 'none';
}
const masterEl = document.getElementById('master-link');
if (masterEl) masterEl.addEventListener('click', function (event) {
  event.preventDefault();
  openMaster();
});
initColumnPrefs();
setView(viewFromHash(), true);  // 刷新/重载后回到上次的页签（例如 #expense）
render();
syncMasterLink();
checkService();
restoreViewFromServer();
</script>
</body>
</html>
"""


# --------------------------------------------------------------------------
# 老师主页（启动页）：列出所有老师，添加 / 改名 / 删除 / 进入
# --------------------------------------------------------------------------
HOME_TEMPLATE = r"""<!doctype html>
<html lang="zh-CN">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>老师管理 · ReLesson</title>
<style>
  :root { --ink:#1f2937; --muted:#6b7280; --line:#d7dce4; --head:#dbe5f4; --accent:#2f5597; --bg:#f4f6f9; --card:#fff; }
  * { box-sizing:border-box; }
  body { margin:0; color:var(--ink); background:var(--bg); font-family:"Microsoft YaHei","PingFang SC",system-ui,-apple-system,sans-serif; font-size:14px; }
  header { background:var(--card); border-bottom:1px solid var(--line); padding:20px 26px 16px; }
  .title-row { display:flex; align-items:baseline; gap:12px; flex-wrap:wrap; }
  .brand { font-weight:700; color:var(--accent); letter-spacing:.5px; }
  h1 { margin:0; font-size:20px; letter-spacing:.5px; }
  .updated { color:var(--muted); font-size:12px; }
  .total { color:var(--muted); font-size:12px; margin-top:8px; }
  main { padding:20px 26px 48px; max-width:1180px; }
  .add-bar { display:flex; gap:10px; align-items:center; flex-wrap:wrap; background:var(--card); border:1px solid var(--line); border-radius:12px; padding:14px 16px; margin-bottom:18px; }
  .add-bar label { color:var(--muted); font-size:13px; }
  .add-bar input { flex:1 1 240px; max-width:360px; padding:8px 12px; border:1px solid var(--line); border-radius:6px; font:inherit; }
  .grid { display:grid; grid-template-columns:repeat(auto-fill,minmax(290px,1fr)); gap:14px; }
  .card { background:var(--card); border:1px solid var(--line); border-left:4px solid var(--accent); border-radius:12px; padding:16px 18px; display:flex; flex-direction:column; gap:12px; }
  .card h3 { margin:0; font-size:17px; }
  .card .count { color:var(--muted); font-size:12px; margin-top:4px; }
  .card .count b { color:var(--ink); }
  .money { display:flex; gap:18px; flex-wrap:wrap; }
  .money div { min-width:78px; }
  .money span { display:block; color:var(--muted); font-size:12px; }
  .money b { font-size:15px; color:var(--accent); font-weight:600; }
  .err { color:#b91c1c; font-size:12px; }
  .card-actions { display:flex; gap:8px; flex-wrap:wrap; margin-top:auto; }
  .btn { border:1px solid var(--line); background:#fff; color:var(--ink); padding:7px 12px; border-radius:6px; cursor:pointer; font:inherit; }
  .btn:hover { border-color:var(--accent); color:var(--accent); }
  .btn.primary { background:var(--accent); border-color:var(--accent); color:#fff; }
  .btn.primary:hover { color:#fff; opacity:.92; }
  .btn.danger { border-color:#f3c7c7; color:#b91c1c; }
  .btn.danger:hover { border-color:#b91c1c; }
  .empty-home { grid-column:1 / -1; text-align:center; color:var(--muted); border:1px dashed var(--line); border-radius:12px; padding:52px 20px; background:#fbfcfe; line-height:1.9; }
  .empty-home h2 { margin:0 0 4px; color:var(--ink); font-size:17px; }
  footer { color:var(--muted); font-size:12px; padding:0 26px 30px; max-width:1180px; }
  .toast { position:fixed; right:20px; bottom:20px; background:#1f2937; color:#fff; padding:10px 14px; border-radius:8px; font-size:13px; z-index:99; box-shadow:0 4px 12px rgba(0,0,0,.2); max-width:70vw; }
  .modal { position:fixed; inset:0; background:rgba(15,23,42,.35); display:flex; align-items:center; justify-content:center; z-index:120; padding:20px; }
  .modal[hidden] { display:none; }
  .modal-box { background:#fff; border-radius:12px; padding:18px 20px; width:380px; max-width:100%; box-shadow:0 18px 40px rgba(0,0,0,.22); }
  .modal-box h3 { margin:0 0 10px; font-size:16px; }
  .modal-box p { margin:0 0 12px; color:var(--muted); font-size:13px; line-height:1.7; white-space:pre-line; }
  .modal-box input { width:100%; padding:8px 10px; border:1px solid var(--line); border-radius:6px; font:inherit; margin-bottom:14px; }
  .modal-actions { display:flex; justify-content:flex-end; gap:8px; }
  /* ── 课时费规则库 ── */
  .head-actions { display:flex; gap:10px; align-items:center; margin-top:14px; flex-wrap:wrap; }
  .btn.ghost { background:transparent; border-color:transparent; color:var(--muted); padding:7px 10px; }
  .btn.ghost:hover { background:#fff; border-color:var(--line); color:var(--accent); }
  .rules-view[hidden] { display:none; }
  .rules-head { display:flex; align-items:baseline; gap:10px; flex-wrap:wrap; margin-bottom:6px; }
  .rules-head h2 { margin:0; font-size:18px; letter-spacing:.3px; }
  .chip { display:inline-block; padding:2px 10px; border-radius:999px; background:#eef2f9; color:var(--accent); font-size:12px; font-weight:600; white-space:nowrap; }
  .rules-lead { color:var(--muted); font-size:12.5px; line-height:1.9; margin:0 0 16px; max-width:920px; }
  .rule-new { background:var(--card); border:1px solid var(--line); border-radius:14px; padding:16px 18px; margin-bottom:18px; box-shadow:0 1px 2px rgba(15,23,42,.04); }
  .rule-new h3 { margin:0 0 14px; font-size:14px; }
  .rule-grid { display:grid; grid-template-columns:minmax(220px,1.6fr) minmax(160px,1fr) minmax(130px,.7fr); gap:12px 14px; align-items:end; }
  .field { display:flex; flex-direction:column; gap:6px; min-width:0; }
  .field > span { color:var(--muted); font-size:12px; }
  .field input[type=text], .field input[type=number], .field select { width:100%; padding:8px 11px; border:1px solid var(--line); border-radius:8px; font:inherit; color:var(--ink); background:#fff; }
  .field input:disabled { background:#f1f3f7; color:#9aa3b2; cursor:not-allowed; }
  .field .nums { display:flex; align-items:center; gap:6px; color:var(--muted); font-size:12.5px; flex-wrap:wrap; }
  .field .nums input { width:62px; padding:7px 8px; border:1px solid var(--line); border-radius:8px; font:inherit; color:var(--ink); text-align:center; }
  .field .nums input:disabled { background:#f1f3f7; color:#9aa3b2; cursor:not-allowed; }
  .seg { display:inline-flex; gap:3px; padding:3px; background:#eef2f9; border-radius:10px; width:100%; }
  .seg-btn { flex:1 1 0; border:0; background:transparent; color:var(--muted); font:inherit; font-size:13px; padding:7px 10px; border-radius:8px; cursor:pointer; white-space:nowrap; transition:background .15s ease, color .15s ease, box-shadow .15s ease; }
  .seg-btn:hover { color:var(--accent); }
  .seg-btn.active { background:#fff; color:var(--accent); font-weight:600; box-shadow:0 1px 3px rgba(15,23,42,.14); }
  .field-hint { color:var(--muted); font-size:11.5px; line-height:1.5; }
  .check-field { display:flex; align-items:center; gap:8px; font-size:13px; padding:9px 0; cursor:pointer; }
  .rule-form-actions { display:flex; justify-content:flex-end; margin-top:14px; }
  .rule-form-actions .btn { min-width:110px; }
  /* 课时费怎么算：大班写一个每小时金额，小班按小学/初中/高中三段填 */
  .pay-panel { grid-column:1 / -1; border:1px solid var(--line); border-radius:12px; padding:12px 14px 14px; background:#fbfcfe; display:flex; flex-direction:column; gap:10px; }
  .pay-head { display:flex; align-items:baseline; gap:10px; flex-wrap:wrap; }
  .pay-head b { font-size:12.5px; color:var(--ink); font-weight:600; }
  .pay-head .field-hint { flex:1 1 260px; min-width:200px; }
  .pay-panel .field { max-width:300px; }
  .rate-rows { display:flex; flex-direction:column; gap:8px; }
  .rate-row { display:flex; align-items:center; gap:8px; flex-wrap:wrap; }
  .rate-row select { width:118px; padding:7px 9px; border:1px solid var(--line); border-radius:8px; font:inherit; color:var(--ink); background:#fff; }
  .rate-row input { width:118px; padding:7px 9px; border:1px solid var(--line); border-radius:8px; font:inherit; color:var(--ink); text-align:center; }
  .rate-row .rate-unit { color:var(--muted); font-size:12px; }
  .rate-row .rate-del { border:1px solid transparent; background:transparent; color:#9aa3b2; width:28px; height:28px; border-radius:8px; cursor:pointer; font:inherit; font-size:15px; line-height:1; }
  .rate-row .rate-del:hover { color:#b91c1c; border-color:#f3c7c7; background:#fff; }
  .rate-add { align-self:flex-start; }
  .rate-empty { color:var(--muted); font-size:12px; line-height:1.7; }
  .rules-view input:focus, .rules-view select:focus { outline:none; border-color:var(--accent); box-shadow:0 0 0 3px rgba(47,85,151,.12); }
  .rule-list { display:flex; flex-direction:column; gap:14px; }
  .rule-card { position:relative; background:var(--card); border:1px solid var(--line); border-radius:14px; padding:16px 18px 14px; display:flex; flex-direction:column; gap:12px; transition:box-shadow .16s ease; }
  .rule-card::before { content:''; position:absolute; left:0; top:16px; bottom:16px; width:3px; border-radius:3px; background:var(--accent); }
  .rule-card:hover { box-shadow:0 10px 26px rgba(15,23,42,.08); }
  .rule-card .field input[type=text] { font-weight:600; }
  .rule-foot { display:flex; align-items:center; gap:12px; flex-wrap:wrap; border-top:1px dashed var(--line); padding-top:12px; }
  .rule-foot .usage { font-size:12px; color:var(--muted); }
  .rule-foot .usage b { color:var(--accent); }
  .rule-actions { margin-left:auto; display:flex; gap:8px; }
  .rule-empty { border:1px dashed var(--line); border-radius:14px; padding:46px 20px; text-align:center; color:var(--muted); background:#fbfcfe; line-height:1.9; }
  .rule-empty .big { font-size:15px; color:var(--ink); margin-bottom:4px; }
  @media (max-width: 640px) { header { padding:16px; } main { padding:16px; } }
</style>
</head>
<body>
<header>
  <div class="title-row"><span class="brand">ReLesson</span><h1>老师管理</h1><span class="updated">数据更新：__GENERATED_AT__</span></div>
  <div class="total" id="home-total"></div>
  <div class="head-actions">
    <button class="btn" id="open-rules">课时费规则</button>
    <button class="btn" id="back-teachers" style="display:none">返回老师列表</button>
  </div>
</header>
<main>
  <section id="teacher-view">
    <div class="add-bar">
      <label for="teacher-name">添加老师</label>
      <input id="teacher-name" placeholder="老师名字，例如：张三" maxlength="24" autocomplete="off">
      <button class="btn primary" id="add-teacher">添加老师</button>
    </div>
    <div class="grid" id="teacher-list"></div>
  </section>
  <section class="rules-view" id="rules-view" hidden>
    <div class="rules-head"><h2>课时费规则</h2><span class="chip" id="rules-count">0 条</span></div>
    <p class="rules-lead">
      规则决定「这节课按什么算钱」，所有老师共用。<br>
      小班课可以按小学 / 初中 / 高中三段分别填每小时课时费（没填的段回落到这位老师「年级单价」页的段单价）；大班课填一个整班每小时金额。<br>
      勾「固定」或选「大班课」都不按人头加价；否则从第几个人起、每多一人加多少钱，按规则里填的算。
    </p>
    <div class="rule-new">
      <h3>新建规则</h3>
      <div class="rule-grid">
        <label class="field"><span>规则名</span>
          <input type="text" id="new-rule-name" placeholder="例如：小班按段" maxlength="24" autocomplete="off">
        </label>
        <div class="field"><span>班型</span>
          <div class="seg" id="new-rule-type" data-value="small">
            <button type="button" class="seg-btn active" data-value="small" onclick="setRuleType('new', 'small')">小班课</button>
            <button type="button" class="seg-btn" data-value="big" onclick="setRuleType('new', 'big')">大班课</button>
          </div>
          <span class="field-hint" id="new-rule-type-hint">学生栏记学生名字</span>
        </div>
        <label class="check-field"><input type="checkbox" id="new-rule-fixed" onchange="syncRuleInputs('new')"> 课时费固定</label>
        <div class="pay-panel">
          <div class="pay-head"><b>课时费怎么算</b>
            <span class="field-hint" id="new-rule-pay-hint">小班课按小学 / 初中 / 高中填每小时课时费；没填的段回落到「年级单价」页的段单价</span>
          </div>
          <div class="field" id="new-rule-amount-wrap" style="display:none"><span>每小时金额（元，可空）</span>
            <input type="number" min="0" step="0.01" id="new-rule-amount" placeholder="留空 = 用年级段单价" oninput="syncRuleInputs('new')">
          </div>
          <div class="rate-editor" id="new-rule-rates">
            <div class="rate-rows" id="new-rule-rate-rows"></div>
            <button type="button" class="btn ghost rate-add" onclick="addRateRow('new')">＋ 添加年级段</button>
          </div>
        </div>
        <div class="field" style="grid-column:1/-1">
          <span>人头加价（勾了固定或选大班课时不用）</span>
          <span class="nums">从第 <input type="number" min="1" step="1" id="new-rule-from" value="2"> 人起，每多 1 人加
            <input type="number" min="0" step="1" id="new-rule-extra" value="0"> 元</span>
        </div>
      </div>
      <div class="rule-form-actions"><button class="btn primary" id="create-rule" onclick="createRule()">添加规则</button></div>
      <div class="hint" id="rules-error" style="display:none"></div>
    </div>
    <div class="rule-list" id="rule-list"></div>
  </section>
</main>
<footer>
  每位老师的课时、报销、课时费规则和导出 Excel 都单独保存。删除老师会把数据移到数据目录下的 trash/（可以手动找回）。
</footer>
<div class="modal" id="dialog" hidden>
  <div class="modal-box" role="dialog" aria-modal="true" aria-labelledby="dialog-title">
    <h3 id="dialog-title">改名</h3>
    <p id="dialog-message" style="display:none"></p>
    <input id="dialog-input" maxlength="24" autocomplete="off" style="display:none">
    <div class="modal-actions">
      <button class="btn" id="dialog-cancel">取消</button>
      <button class="btn primary" id="dialog-ok">确定</button>
    </div>
  </div>
</div>
<div class="toast" id="toast" style="display:none"></div>
<script type="application/json" id="home-data">__DATA_JSON__</script>
<script>
/* HOME-BEGIN */
const DATA = JSON.parse(document.getElementById('home-data').textContent);
const WEEKDAYS = ['周日', '周一', '周二', '周三', '周四', '周五', '周六'];

function esc(value) {
  return String(value == null ? '' : value).replace(/[&<>"']/g, function (c) {
    return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c];
  });
}
function money(value) {
  const n = Number(value || 0);
  return '¥' + n.toLocaleString('zh-CN', { maximumFractionDigits: 2 });
}
function hoursText(minutes) {
  const total = Number(minutes || 0);
  return total % 60 === 0 ? String(total / 60) : (total / 60).toFixed(2).replace(/0+$/, '').replace(/\.$/, '');
}
function dayText(iso) {
  if (!iso) return '还没有记录';
  const p = String(iso).split('-').map(Number);
  if (p.length !== 3 || !p[0]) return esc(iso);
  return p[0] + '年' + p[1] + '月' + p[2] + '日（' + WEEKDAYS[new Date(p[0], p[1] - 1, p[2]).getDay()] + '）';
}
function teacherLink(id) {
  const token = DATA.token ? '?token=' + encodeURIComponent(DATA.token) : '';
  return '/t/' + encodeURIComponent(id) + '/' + token;
}
function cardHtml(t) {
  const color = t.color || '#2f5597';
  const id = esc(t.id);
  const name = esc(t.name);
  const error = t.error ? '<div class="err">' + esc(t.error) + '</div>' : '';
  const missing = t.dir_exists === false
    ? '<div class="err">数据目录不见了，进入后会重新建一个空目录</div>' : '';
  return '<article class="card" style="border-left-color:' + esc(color) + '" data-id="' + id + '">' +
    '<div><h3>' + name + '</h3>' +
    '<div class="count"><b>' + Number(t.sessions || 0) + '</b> 节课 · <b>' + Number(t.students || 0) + '</b> 人次 · <b>' + hoursText(t.minutes) + '</b> 小时</div></div>' +
    '<div class="money">' +
    '<div><span>课时费</span><b>' + money(t.amount) + '</b></div>' +
    '<div><span>报销</span><b>' + money(t.expenses) + '</b></div>' +
    '<div><span>最近上课</span><b style="font-size:13px">' + dayText(t.last_date) + '</b></div>' +
    '</div>' +
    error +
    missing +
    '<div class="card-actions">' +
    '<button class="btn primary" data-action="enter" data-id="' + id + '">进入</button>' +
    '<button class="btn" data-action="rename" data-id="' + id + '" data-name="' + name + '">改名</button>' +
    '<button class="btn danger" data-action="delete" data-id="' + id + '" data-name="' + name + '" data-sessions="' + Number(t.sessions || 0) + '">删除</button>' +
    '</div></article>';
}
function renderSummary(list) {
  const box = document.getElementById('home-total');
  if (!box) return;
  if (!list || !list.length) { box.textContent = '还没有老师'; return; }
  let sessions = 0, minutes = 0, amount = 0, expenses = 0;
  list.forEach(function (t) {
    sessions += Number(t.sessions || 0);
    minutes += Number(t.minutes || 0);
    amount += Number(t.amount || 0);
    expenses += Number(t.expenses || 0);
  });
  box.textContent = list.length + ' 位老师 · 共 ' + sessions + ' 节 · ' + hoursText(minutes) + ' 小时 · 课时费 ' + money(amount) + ' · 报销 ' + money(expenses);
}
function renderHome(list) {
  const box = document.getElementById('teacher-list');
  if (!box) return;
  if (!list || !list.length) {
    box.innerHTML = '<div class="empty-home"><h2>还没有老师</h2>' +
      '<p>在上面填一个名字，点「添加老师」就能开始记课时。</p></div>';
  } else {
    box.innerHTML = list.map(cardHtml).join('');
  }
  renderSummary(list);
}
function showToast(text) {
  const toast = document.getElementById('toast');
  if (!toast) return;
  toast.textContent = text;
  toast.style.display = 'block';
  clearTimeout(showToast.timer);
  showToast.timer = setTimeout(function () { toast.style.display = 'none'; }, 3200);
}
function apiUrl() {
  return '/api/teachers' + (DATA.token ? '?token=' + encodeURIComponent(DATA.token) : '');
}
function postTeachers(action, payload, onOk) {
  const body = Object.assign({ action: action }, payload || {});
  return fetch(apiUrl(), {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify(body)
  }).then(function (response) {
    return response.json().then(function (data) { return { status: response.status, data: data }; });
  }).then(function (result) {
    if (!result.data || !result.data.ok) {
      showToast('操作失败：' + ((result.data && result.data.error) || ('HTTP ' + result.status)));
      return null;
    }
    if (onOk) onOk(result.data);
    return result.data;
  }).catch(function () {
    showToast('操作失败：请通过本地服务打开本页（双击启动课时表.cmd）');
    return null;
  });
}
function enterTeacher(id) {
  location.href = teacherLink(id);
}
function addTeacher() {
  const input = document.getElementById('teacher-name');
  const name = String((input && input.value) || '').trim();
  if (!name) { showToast('先填一个老师名字'); return; }
  return postTeachers('create', { name: name }, function (data) {
    if (input) input.value = '';
    renderHome(data.teachers || []);
    showToast('已添加「' + ((data.teacher && data.teacher.name) || name) + '」');
  });
}
// Electron 里 window.prompt / window.confirm 不可靠（prompt 会被直接忽略），
// 所以改名和删除确认都用页面内的小对话框。
let dialogMode = 'message';
let dialogResolve = null;
function openDialog(options) {
  const opts = options || {};
  dialogMode = opts.input ? 'input' : 'message';
  const box = document.getElementById('dialog');
  const title = document.getElementById('dialog-title');
  const message = document.getElementById('dialog-message');
  const input = document.getElementById('dialog-input');
  const ok = document.getElementById('dialog-ok');
  if (title) title.textContent = opts.title || '确认';
  if (message) {
    message.textContent = opts.message || '';
    message.style.display = opts.message ? 'block' : 'none';
  }
  if (input) {
    input.value = opts.value == null ? '' : String(opts.value);
    input.style.display = dialogMode === 'input' ? 'block' : 'none';
  }
  if (ok) {
    ok.textContent = opts.confirmText || '确定';
    ok.className = 'btn ' + (opts.danger ? 'danger' : 'primary');
  }
  if (box) box.hidden = false;
  if (input && dialogMode === 'input') {
    try { input.focus(); input.select(); } catch (error) { /* 忽略 */ }
  }
  return new Promise(function (resolve) { dialogResolve = resolve; });
}
function closeDialog(value) {
  const box = document.getElementById('dialog');
  if (box) box.hidden = true;
  const resolve = dialogResolve;
  dialogResolve = null;
  if (resolve) resolve(value);
}
function dialogConfirm() {
  const input = document.getElementById('dialog-input');
  closeDialog(dialogMode === 'input' ? String((input && input.value) || '') : true);
}
function dialogCancel() {
  closeDialog(dialogMode === 'input' ? null : false);
}
function renameTeacher(id, oldName) {
  return openDialog({
    title: '给老师改名',
    input: true,
    value: oldName || '',
    confirmText: '保存'
  }).then(function (next) {
    if (next == null) return null;
    const name = String(next).trim();
    if (!name || name === oldName) return null;
    return postTeachers('rename', { id: id, name: name }, function (data) {
      renderHome(data.teachers || []);
      showToast('已改名');
    });
  });
}
function deleteTeacher(id, name, sessions) {
  const extra = Number(sessions || 0) ? ('这位老师有 ' + Number(sessions) + ' 节课，') : '';
  return openDialog({
    title: '删除「' + name + '」',
    message: '「' + name + '」' + extra + '数据会移到数据目录的 trash/ 里（可以手动找回），名单里不再显示。',
    danger: true,
    confirmText: '删除'
  }).then(function (ok) {
    if (!ok) return null;
    return postTeachers('delete', { id: id, confirm: true }, function (data) {
      renderHome(data.teachers || []);
      showToast('已删除「' + name + '」');
    });
  });
}
function handleCardAction(event) {
  let node = event && event.target;
  while (node && node.getAttribute && !node.getAttribute('data-action')) node = node.parentNode;
  if (!node || !node.getAttribute) return;
  const action = node.getAttribute('data-action');
  const id = node.getAttribute('data-id');
  if (action === 'enter') enterTeacher(id);
  else if (action === 'rename') renameTeacher(id, node.getAttribute('data-name') || '');
  else if (action === 'delete') deleteTeacher(id, node.getAttribute('data-name') || '', node.getAttribute('data-sessions'));
}
/* HOME-RULES-BEGIN */
// 课时费规则库：主页统一管理，所有老师共用（存在数据根目录 pricing_rules.json）。
const RULE_TYPE_TEXT = { small: '小班课', big: '大班课' };
let rulesState = (function () {
  const raw = (DATA && DATA.pricingRules) || {};
  return {
    rules: (raw.rules || []).slice(),
    usage: raw.usage || {},
    error: raw.error || ''
  };
})();
function rulesApiUrl() {
  return '/api/pricing-rules' + (DATA.token ? '?token=' + encodeURIComponent(DATA.token) : '');
}
function ruleUsage(id) {
  return Number((rulesState.usage || {})[id] || 0);
}
function ruleTypeText(rule) {
  return RULE_TYPE_TEXT[rule && rule.class_type] || '小班课';
}
// 小班课可选的年级段（和后端 RULE_SEGMENTS 一致）
const RULE_GRADES = ['小学', '初中', '高中'];
function rateRangeText(rates) {
  const list = (rates || []).filter(function (row) { return Number(row.hourly) > 0; });
  if (!list.length) return '';
  if (list.length === 1) {
    return '按段 ' + list[0].grade + ' ¥' + Number(list[0].hourly).toLocaleString('zh-CN') + '/时';
  }
  const values = list.map(function (row) { return Number(row.hourly); });
  const min = Math.min.apply(null, values);
  const max = Math.max.apply(null, values);
  return '按段 ¥' + min.toLocaleString('zh-CN') +
    (max > min ? '~' + max.toLocaleString('zh-CN') : '') + '/时';
}
function ruleSummary(rule) {
  const parts = [String((rule && rule.name) || '')];
  const amount = Number(rule && rule.amount) || 0;
  const rates = (rule && rule.rates) || [];
  if (rule && rule.class_type !== 'big' && rates.length) parts.push(rateRangeText(rates));
  else if (amount > 0) parts.push('¥' + amount.toLocaleString('zh-CN') + '/时');
  if (rule && rule.class_type === 'big') parts.push('大班');
  if (rule && rule.fixed) parts.push('固定');
  return parts.join(' · ');
}
function ruleFieldId(scope, name) {
  return scope === 'new' ? 'new-rule-' + name : 'rule-' + name + '-' + scope;
}
function ruleTypeValue(scope) {
  const box = document.getElementById(ruleFieldId(scope, 'type'));
  if (!box || typeof box.getAttribute !== 'function') return 'small';
  const value = box.getAttribute('data-value');
  return value === 'big' ? 'big' : 'small';
}
// ── 小班课的「按年级段每小时课时费」编辑器 ──
function gradeOptionsHtml(selected) {
  return RULE_GRADES.map(function (grade) {
    return '<option value="' + esc(grade) + '"' + (grade === selected ? ' selected' : '') + '>' +
      esc(grade) + '</option>';
  }).join('');
}
function rateRowHtml(scope, grade, hourly) {
  return '<div class="rate-row" data-scope="' + esc(scope) + '">' +
    '<select class="rate-grade" aria-label="年级段">' + gradeOptionsHtml(grade) + '</select>' +
    '<input class="rate-hourly" type="number" min="0" step="0.01" placeholder="每小时" value="' +
      (Number(hourly) > 0 ? esc(hourly) : '') + '">' +
    '<span class="rate-unit">元/时</span>' +
    '<button type="button" class="rate-del" title="删掉这个年级段" onclick="removeRateRow(this)">×</button>' +
  '</div>';
}
function rateRowsBox(scope) {
  return document.getElementById(ruleFieldId(scope, 'rate-rows'));
}
function readRateRows(scope) {
  const box = rateRowsBox(scope);
  if (!box || typeof box.querySelectorAll !== 'function') return [];
  const rows = box.querySelectorAll('.rate-row');
  const out = [];
  Array.prototype.forEach.call(rows, function (row) {
    const gradeEl = row.querySelector('.rate-grade');
    const hourlyEl = row.querySelector('.rate-hourly');
    const grade = gradeEl ? String(gradeEl.value || '') : '';
    if (!grade) return;
    out.push({ grade: grade, hourly: Number((hourlyEl && hourlyEl.value) || 0) || 0 });
  });
  return out;
}
function refreshRateEmpty(scope) {
  const box = rateRowsBox(scope);
  if (!box || typeof box.querySelectorAll !== 'function') return;
  const has = box.querySelectorAll('.rate-row').length > 0;
  const empty = box.querySelector('.rate-empty');
  if (has) {
    if (empty) box.removeChild(empty);
    return;
  }
  if (empty) return;
  box.insertAdjacentHTML('beforeend',
    '<div class="rate-empty">还没加年级段：点下面「＋ 添加年级段」，小学 / 初中 / 高中 各填一个每小时课时费</div>');
}
function addRateRow(scope, grade, hourly) {
  const box = rateRowsBox(scope);
  if (!box) return null;
  const used = readRateRows(scope).map(function (row) { return row.grade; });
  let target = String(grade || '');
  if (!target) {
    for (let i = 0; i < RULE_GRADES.length; i++) {
      if (used.indexOf(RULE_GRADES[i]) === -1) { target = RULE_GRADES[i]; break; }
    }
  }
  if (!target) target = RULE_GRADES[0];
  box.insertAdjacentHTML('beforeend', rateRowHtml(scope, target, hourly));
  refreshRateEmpty(scope);
  const rows = box.querySelectorAll('.rate-row');
  const last = rows[rows.length - 1];
  const input = last && last.querySelector('.rate-hourly');
  if (input && input.focus) input.focus();
  return last || null;
}
function removeRateRow(button) {
  const row = button && button.parentNode;
  const box = row && row.parentNode;
  if (!row || !box || !box.removeChild) return null;
  const scope = row.getAttribute('data-scope') || 'new';
  box.removeChild(row);
  refreshRateEmpty(scope);
  syncRuleInputs(scope);
  return null;
}
// 大班课写一个每小时金额；小班课按三段逐个填
function syncRuleInputs(scope) {
  const fixedEl = document.getElementById(ruleFieldId(scope, 'fixed'));
  const fixed = !!(fixedEl && fixedEl.checked);
  const big = ruleTypeValue(scope) === 'big';
  const lock = fixed || big;
  const from = document.getElementById(ruleFieldId(scope, 'from'));
  const extra = document.getElementById(ruleFieldId(scope, 'extra'));
  if (from) from.disabled = lock;
  if (extra) extra.disabled = lock;
  const amountWrap = document.getElementById(ruleFieldId(scope, 'amount-wrap'));
  if (amountWrap && amountWrap.style) amountWrap.style.display = big ? '' : 'none';
  const rateBox = document.getElementById(ruleFieldId(scope, 'rates'));
  if (rateBox && rateBox.style) rateBox.style.display = big ? 'none' : '';
  const payHint = document.getElementById(ruleFieldId(scope, 'pay-hint'));
  if (payHint) {
    payHint.textContent = big
      ? '大班课写整班的每小时金额；留空就按「年级单价」页的段单价'
      : '小班课按小学 / 初中 / 高中填每小时课时费；没填的段回落到「年级单价」页的段单价';
  }
}
function setRuleType(scope, value) {
  const type = value === 'big' ? 'big' : 'small';
  const box = document.getElementById(ruleFieldId(scope, 'type'));
  if (box) {
    if (typeof box.setAttribute === 'function') box.setAttribute('data-value', type);
    if (typeof box.querySelectorAll === 'function') {
      box.querySelectorAll('.seg-btn').forEach(function (btn) {
        const active = btn.getAttribute('data-value') === type;
        btn.className = 'seg-btn' + (active ? ' active' : '');
      });
    }
  }
  const hint = document.getElementById(ruleFieldId(scope, 'type-hint'));
  if (hint) hint.textContent = type === 'big' ? '整班 1 组算，学生栏写笔试/面试这类内容' : '学生栏记学生名字，人多按人头加价';
  syncRuleInputs(scope);
}
function ruleTypeSegHtml(scope, current) {
  const big = current === 'big';
  return '<div class="seg" id="' + ruleFieldId(scope, 'type') + '" data-value="' + (big ? 'big' : 'small') + '">' +
    '<button type="button" class="seg-btn' + (big ? '' : ' active') + '" data-value="small" onclick="setRuleType(\'' +
      scope + '\', \'small\')">小班课</button>' +
    '<button type="button" class="seg-btn' + (big ? ' active' : '') + '" data-value="big" onclick="setRuleType(\'' +
      scope + '\', \'big\')">大班课</button>' +
  '</div>' +
  '<span class="field-hint" id="' + ruleFieldId(scope, 'type-hint') + '">' +
    (big ? '整班 1 组算，学生栏写笔试/面试这类内容' : '学生栏记学生名字，人多按人头加价') + '</span>';
}
// 固定 / 大班课 → 都不按人头加价，两个输入框灰掉
function ruleCardHtml(rule) {
  const id = esc(rule.id);
  const fixed = !!rule.fixed;
  const big = rule.class_type === 'big';
  const amount = Number(rule.amount) || 0;
  const lock = fixed || big;
  const used = ruleUsage(rule.id);
  const usedHtml = used ? '使用中：<b>' + used + '</b> 节课' : '还没被使用';
  const rates = (rule.rates || []).filter(function (row) { return Number(row.hourly) > 0; });
  const rateRows = rates.map(function (row) { return rateRowHtml(id, row.grade, row.hourly); }).join('');
  return '<article class="rule-card" data-id="' + id + '">' +
    '<div class="rule-grid">' +
      '<label class="field"><span>规则名</span>' +
        '<input type="text" id="rule-name-' + id + '" value="' + esc(rule.name) + '" maxlength="24" autocomplete="off">' +
      '</label>' +
      '<div class="field"><span>班型</span>' + ruleTypeSegHtml(id, rule.class_type) + '</div>' +
      '<label class="check-field"><input type="checkbox" id="rule-fixed-' + id + '"' + (fixed ? ' checked' : '') +
        ' onchange="syncRuleInputs(\'' + id + '\')"> 课时费固定</label>' +
      '<div class="pay-panel">' +
        '<div class="pay-head"><b>课时费怎么算</b>' +
          '<span class="field-hint" id="rule-pay-hint-' + id + '">' +
            (big ? '大班课写整班的每小时金额；留空就按「年级单价」页的段单价'
                 : '小班课按小学 / 初中 / 高中填每小时课时费；没填的段回落到「年级单价」页的段单价') +
          '</span></div>' +
        '<div class="field" id="rule-amount-wrap-' + id + '"' + (big ? '' : ' style="display:none"') + '>' +
          '<span>每小时金额（元，可空）</span>' +
          '<input type="number" min="0" step="0.01" id="rule-amount-' + id + '" value="' + (amount ? esc(amount) : '') +
            '" placeholder="留空 = 用年级段单价" oninput="syncRuleInputs(\'' + id + '\')"></div>' +
        '<div class="rate-editor" id="rule-rates-' + id + '"' + (big ? ' style="display:none"' : '') + '>' +
          '<div class="rate-rows" id="rule-rate-rows-' + id + '">' + rateRows + '</div>' +
          '<button type="button" class="btn ghost rate-add" onclick="addRateRow(\'' + id + '\')">＋ 添加年级段</button>' +
        '</div>' +
      '</div>' +
      '<div class="field" style="grid-column:1/-1"><span>人头加价</span><span class="nums">' +
        '从第 <input type="number" min="1" step="1" id="rule-from-' + id + '" value="' + esc(rule.start_from) + '"' +
          (lock ? ' disabled' : '') + '> 人起，每多 1 人加 ' +
        '<input type="number" min="0" step="1" id="rule-extra-' + id + '" value="' + esc(rule.extra_per_student) + '"' +
          (lock ? ' disabled' : '') + '> 元</span></div>' +
    '</div>' +
    '<div class="rule-foot">' +
      '<span class="chip">' + esc(ruleSummary(rule)) + '</span>' +
      '<span class="usage">' + usedHtml + '</span>' +
      '<span class="rule-actions">' +
        '<button class="btn" onclick="saveRule(\'' + id + '\')">保存</button>' +
        '<button class="btn danger" onclick="deleteRule(\'' + id + '\')">删除</button>' +
      '</span>' +
    '</div></article>';
}
function renderRulesView() {
  const list = document.getElementById('rule-list');
  const errorBox = document.getElementById('rules-error');
  const countChip = document.getElementById('rules-count');
  if (countChip) countChip.textContent = (rulesState.rules || []).length + ' 条';
  if (errorBox) {
    if (rulesState.error) { errorBox.textContent = rulesState.error; errorBox.style.display = 'block'; }
    else { errorBox.textContent = ''; errorBox.style.display = 'none'; }
  }
  if (!list) return;
  if (!rulesState.rules.length) {
    list.innerHTML = '<div class="rule-empty"><div class="big">还没有课时费规则</div>' +
      '在上面填个名字点「添加规则」就行；之后在老师的「按天查看 / 全部记录」里给课选规则。</div>';
    return;
  }
  list.innerHTML = rulesState.rules.map(ruleCardHtml).join('');
  (rulesState.rules || []).forEach(function (rule) {
    const id = String(rule.id);
    refreshRateEmpty(id);
    syncRuleInputs(id);
  });
}
function showRules(show) {
  const teacherView = document.getElementById('teacher-view');
  const rulesView = document.getElementById('rules-view');
  const openBtn = document.getElementById('open-rules');
  const backBtn = document.getElementById('back-teachers');
  if (teacherView) teacherView.hidden = !!show;
  if (rulesView) rulesView.hidden = !show;
  if (openBtn) openBtn.style.display = show ? 'none' : '';
  if (backBtn) backBtn.style.display = show ? '' : 'none';
  if (show) renderRulesView();
}
function postRules(action, payload, onOk) {
  const body = Object.assign({ action: action }, payload || {});
  return fetch(rulesApiUrl(), {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify(body)
  }).then(function (response) {
    return response.json().then(function (data) { return { status: response.status, data: data }; });
  }).then(function (result) {
    if (!result.data || !result.data.ok) {
      showToast('操作失败：' + ((result.data && result.data.error) || ('HTTP ' + result.status)));
      return null;
    }
    rulesState.rules = result.data.rules || [];
    rulesState.usage = result.data.usage || {};
    rulesState.error = '';
    renderRulesView();
    if (onOk) onOk(result.data);
    return result.data;
  }).catch(function () {
    showToast('操作失败：请通过本地服务打开本页（双击启动课时表.cmd）');
    return null;
  });
}
function ruleFromInputs(scope) {
  const read = function (name) { return document.getElementById(ruleFieldId(scope, name)); };
  const nameInput = read('name');
  const fixedBox = read('fixed');

  const amountBox = read('amount');
  const fromBox = read('from');
  const extraBox = read('extra');
  return {
    name: String((nameInput && nameInput.value) || '').trim(),
    fixed: !!(fixedBox && fixedBox.checked),
    class_type: ruleTypeValue(scope),
    amount: Number((amountBox && amountBox.value) || 0) || 0,
    rates: readRateRows(scope).filter(function (row) { return row.hourly > 0; }),
    start_from: Number((fromBox && fromBox.value) || 1) || 1,
    extra_per_student: Number((extraBox && extraBox.value) || 0) || 0
  };
}
function createRule() {
  const rule = ruleFromInputs('new');
  if (!rule.name) { showToast('先给规则起个名字'); return null; }
  return postRules('create', { rule: rule }, function (data) {
    const nameInput = document.getElementById('new-rule-name');
    const amountInput = document.getElementById('new-rule-amount');
    if (nameInput) nameInput.value = '';
    if (amountInput) amountInput.value = '';
    const rowsBox = rateRowsBox('new');
    if (rowsBox) rowsBox.innerHTML = '';
    refreshRateEmpty('new');
    syncRuleInputs('new');
    showToast(data.message || '已添加规则');
  });
}
function saveRule(id) {
  const rule = ruleFromInputs(id);
  if (!rule.name) { showToast('规则名不能为空'); return null; }
  return postRules('update', { id: id, rule: rule }, function (data) {
    showToast(data.message || '已保存');
  });
}
function deleteRule(id) {
  const rule = (rulesState.rules || []).find(function (item) { return String(item.id) === String(id); }) || {};
  const used = ruleUsage(id);
  const extra = used ? ('还有 ' + used + ' 节课在用，删除后这些课会回退按年级段规则算。') : '删除后不能恢复。';
  return openDialog({
    title: '删除规则「' + (rule.name || '') + '」',
    message: extra,
    danger: true,
    confirmText: '删除'
  }).then(function (ok) {
    if (!ok) return null;
    return postRules('delete', { id: id }, function (data) {
      showToast(data.message || '已删除');
    });
  });
}
/* HOME-RULES-END */
/* HOME-END */

renderHome(DATA.teachers || []);
renderRulesView();
(function bindHomeEvents() {
  const list = document.getElementById('teacher-list');
  if (list && list.addEventListener) list.addEventListener('click', handleCardAction);
  const add = document.getElementById('add-teacher');
  if (add) add.addEventListener('click', function () { addTeacher(); });
  const name = document.getElementById('teacher-name');
  if (name && name.addEventListener) name.addEventListener('keydown', function (event) {
    if (event.key === 'Enter') addTeacher();
  });
  const openRules = document.getElementById('open-rules');
  if (openRules && openRules.addEventListener) openRules.addEventListener('click', function () { showRules(true); });
  const backTeachers = document.getElementById('back-teachers');
  if (backTeachers && backTeachers.addEventListener) backTeachers.addEventListener('click', function () { showRules(false); });
  const newRuleName = document.getElementById('new-rule-name');
  if (newRuleName && newRuleName.addEventListener) newRuleName.addEventListener('keydown', function (event) {
    if (event.key === 'Enter') createRule();
  });
  const newRuleFixed = document.getElementById('new-rule-fixed');
  if (newRuleFixed && newRuleFixed.addEventListener) newRuleFixed.addEventListener('change', function () { syncRuleInputs('new'); });
  const newRuleType = document.getElementById('new-rule-type');
  if (newRuleType && newRuleType.addEventListener) newRuleType.addEventListener('change', function () { syncRuleInputs('new'); });
  const newRuleAmount = document.getElementById('new-rule-amount');
  if (newRuleAmount && newRuleAmount.addEventListener) newRuleAmount.addEventListener('input', function () { syncRuleInputs('new'); });
  refreshRateEmpty('new');
  syncRuleInputs('new');
  const dialogOk = document.getElementById('dialog-ok');
  if (dialogOk && dialogOk.addEventListener) dialogOk.addEventListener('click', function () { dialogConfirm(); });
  const dialogCancelBtn = document.getElementById('dialog-cancel');
  if (dialogCancelBtn && dialogCancelBtn.addEventListener) {
    dialogCancelBtn.addEventListener('click', function () { dialogCancel(); });
  }
  const dialogInput = document.getElementById('dialog-input');
  if (dialogInput && dialogInput.addEventListener) dialogInput.addEventListener('keydown', function (event) {
    if (event.key === 'Enter') dialogConfirm();
  });
  const dialogBox = document.getElementById('dialog');
  if (dialogBox && dialogBox.addEventListener) dialogBox.addEventListener('click', function (event) {
    if (event.target === dialogBox) dialogCancel();
  });
})();
</script>
</body>
</html>
"""


# --------------------------------------------------------------------------
# 总览页生成
# --------------------------------------------------------------------------
def _gallery_records(db: dict) -> list[dict]:
    """给总览页用的精简记录（脏数据直接跳过，保证页面可用）。"""
    rows: list[dict] = []
    for rec in db.get("records", []):
        try:
            day = date.fromisoformat(str(rec.get("date")))
            start = parse_time(rec.get("start"))
            end = parse_time(rec.get("end"))
        except (LessonError, ValueError):
            continue
        if time_minutes(end) <= time_minutes(start):
            continue
        rows.append(
            {
                "id": str(rec.get("id", "")),
                "date": day.isoformat(),
                "start": start,
                "end": end,
                "subject": str(rec.get("subject", "")),
                "students": [str(name) for name in rec.get("students", [])],
                "grade": str(rec.get("grade", "")),
                "note": str(rec.get("note", "")),
                "rule": str(rec.get("rule") or ""),
            }
        )
    return rows


def _url_link(target: Path, base: Path) -> str:
    relative = os.path.relpath(target, base).replace("\\", "/")
    return quote(relative, safe="/:")


def _build_day_links(records: list[dict], export_dir: Path, gallery_dir: Path) -> dict:
    links: dict = {}
    for rec in records:
        day = rec["date"]
        if day in links:
            continue
        path = day_export_path(export_dir, date.fromisoformat(day))
        if path.exists():
            links[day] = _url_link(path, gallery_dir)
    return links


def _gallery_expenses(expenses_db: dict | None) -> list[dict]:
    """给总览页用的报销记录（脏数据跳过）。"""
    rows: list[dict] = []
    for exp in (expenses_db or {}).get("expenses", []):
        kind = str(exp.get("kind") or "")
        if kind not in EXPENSE_KINDS:
            continue
        try:
            amount = round(float(exp.get("amount") or 0), 2)
            if kind == "travel":
                first = date.fromisoformat(str(exp.get("from")))
                last = date.fromisoformat(str(exp.get("to")))
            else:
                first = last = date.fromisoformat(str(exp.get("date")))
        except (KeyError, ValueError, TypeError):
            continue
        if last < first:
            continue
        row = {
            "id": str(exp.get("id", "")),
            "kind": kind,
            "amount": amount,
            "note": str(exp.get("note", "")),
        }
        if kind == "travel":
            row["from"] = first.isoformat()
            row["to"] = last.isoformat()
        else:
            row["date"] = first.isoformat()
        rows.append(row)
    rows.sort(key=lambda item: (item.get("from") or item.get("date") or "", item.get("id", "")))
    return rows


def build_gallery_html(
    db: dict,
    export_dir,
    gallery_dir,
    pricing: dict | None = None,
    expenses_db: dict | None = None,
    teacher: dict | None = None,
) -> str:
    export_dir = Path(export_dir)
    gallery_dir = Path(gallery_dir)
    pricing = pricing or empty_pricing()
    records = _gallery_records(db)
    master = master_export_path(export_dir)
    expense_master = expense_export_path(export_dir)
    teacher_info = None
    if teacher:
        teacher_info = {
            "id": str(teacher.get("id") or ""),
            "name": str(teacher.get("name") or ""),
            "color": str(teacher.get("color") or ""),
        }
    payload = {
        "records": records,
        "pricing": pricing,
        "defaults": {"tiers": default_tiers()},
        "dayLinks": _build_day_links(records, export_dir, gallery_dir),
        "masterLink": _url_link(master, gallery_dir) if master.exists() else "",
        "expenses": _gallery_expenses(expenses_db),
        "expenseLinks": {
            "master": _url_link(expense_master, gallery_dir) if expense_master.exists() else "",
        },
        "lastView": load_ui_state(export_dir.parent / "data").get("lastView", ""),
        "columns": load_ui_state(export_dir.parent / "data").get("columns", {}),
        "generatedAt": datetime.now().strftime("%Y-%m-%d %H:%M"),
        "token": "__RELESSON_TOKEN__",
        "teacher": teacher_info,
        "apiPrefix": f"/t/{teacher_info['id']}" if teacher_info and teacher_info["id"] else "",
        "homeLink": "/",
    }
    data_json = json.dumps(payload, ensure_ascii=False).replace("<", "\\u003c")
    build_id = hashlib.sha1(GALLERY_TEMPLATE.encode("utf-8")).hexdigest()[:6]
    return (
        GALLERY_TEMPLATE.replace("__DATA_JSON__", data_json)
        .replace("__GENERATED_AT__", payload["generatedAt"])
        .replace("__BUILD_ID__", build_id)
        .replace("__MASTER_LINK__", payload["masterLink"])
    )


def write_gallery(
    db: dict,
    export_dir,
    gallery_file=None,
    pricing: dict | None = None,
    expenses_db: dict | None = None,
    teacher: dict | None = None,
) -> Path:
    gallery_file = Path(gallery_file) if gallery_file else GALLERY_FILE
    gallery_file.parent.mkdir(parents=True, exist_ok=True)
    if expenses_db is None:
        candidate = Path(export_dir).parent / "data" / EXPENSE_FILE
        if candidate.is_file():
            try:
                expenses_db = load_expenses(candidate.parent)
            except LessonError:
                expenses_db = None
    html = build_gallery_html(db, export_dir, gallery_file.parent, pricing, expenses_db, teacher)
    gallery_file.write_text(html, encoding="utf-8")
    return gallery_file


def all_days(db: dict) -> list[date]:
    days = set()
    for rec in _gallery_records(db):
        try:
            days.add(date.fromisoformat(rec["date"]))
        except ValueError:
            continue
    return sorted(days)


def refresh_exports(
    db: dict,
    days,
    export_dir,
    gallery_file=None,
    pricing: dict | None = None,
    expenses_db: dict | None = None,
    skip_master: bool = False,
    teacher: dict | None = None,
) -> dict:
    export_dir = Path(export_dir)
    export_dir.mkdir(parents=True, exist_ok=True)
    pricing = pricing or empty_pricing()
    if expenses_db is None:
        # 没显式传就按「导出目录的兄弟目录 data/」找报销数据，保持调用方零改动
        candidate = export_dir.parent / "data" / EXPENSE_FILE
        if candidate.is_file():
            try:
                expenses_db = load_expenses(candidate.parent)
            except LessonError:
                expenses_db = None
    columns_pref = load_ui_state(export_dir.parent / "data").get("columns") or {}
    result: dict = {"days": {}, "master": None, "expenses": None, "gallery": None, "warnings": []}
    for day in sorted(set(days)):
        records = sorted(
            [rec for rec in db["records"] if rec.get("date") == day.isoformat()],
            key=record_key,
        )
        file_path = day_export_path(export_dir, day)
        try:
            export_day_xlsx(records, day, file_path, pricing)
            result["days"][day.isoformat()] = str(file_path)
        except OSError as exc:
            result["warnings"].append(
                f"{day.isoformat()} 的日表没更新（文件可能正被 Excel/WPS 打开）："
                f"{exc.strerror or exc}"
            )
    if not skip_master:
        master = master_export_path(export_dir)
        try:
            export_master_xlsx(db, master, pricing, expenses=(expenses_db or {}).get("expenses", []), columns=columns_pref)
            result["master"] = str(master)
        except OSError as exc:
            result["warnings"].append(
                f"总表没更新（文件可能正被 Excel/WPS 打开）：{exc.strerror or exc}"
            )
    expenses = (expenses_db or {}).get("expenses", [])
    expense_path = expense_export_path(export_dir)
    try:
        export_expenses_xlsx(expenses, expense_path)
        result["expenses"] = str(expense_path)
    except OSError as exc:
        result["warnings"].append(
            f"报销总表没更新（文件可能正被 Excel/WPS 打开）：{exc.strerror or exc}"
        )
    try:
        result["gallery"] = str(
            write_gallery(
                db, export_dir, gallery_file, pricing,
                expenses_db=expenses_db, teacher=teacher,
            )
        )
    except OSError as exc:
        result["warnings"].append(f"总览页没更新：{exc.strerror or exc}")
    return result


def roster_payload(root, roster, defaults) -> dict:
    """老师名单 + 每人统计 + 合计，主页和 /api/teachers 共用。"""
    teachers = roster_stats(root, roster, defaults)
    return {
        "teachers": teachers,
        "current": roster.get("current"),
        "total": {
            "teachers": len(teachers),
            "sessions": sum(int(item.get("sessions") or 0) for item in teachers),
            "minutes": sum(int(item.get("minutes") or 0) for item in teachers),
            "amount": round(sum(float(item.get("amount") or 0) for item in teachers), 2),
            "expenses": round(sum(float(item.get("expenses") or 0) for item in teachers), 2),
        },
    }


def build_home_html(root, roster, defaults, token_value: str = "__RELESSON_TOKEN__") -> str:
    payload = roster_payload(root, roster, defaults)
    rules_data = load_pricing_rules(root)
    payload.update(
        {
            "generatedAt": datetime.now().strftime("%Y-%m-%d %H:%M"),
            "token": token_value,
            "homeLink": "/",
            "pricingRules": {
                "rules": rules_data.get("rules", []),
                "usage": rule_usage(root, roster, defaults),
                "error": rules_data.get("error", ""),
            },
        }
    )
    data_json = json.dumps(payload, ensure_ascii=False).replace("<", "\\u003c")
    return HOME_TEMPLATE.replace("__DATA_JSON__", data_json).replace(
        "__GENERATED_AT__", payload["generatedAt"]
    )


# --------------------------------------------------------------------------
# 体检
# --------------------------------------------------------------------------
def check_db(db: dict) -> list[str]:
    issues: list[str] = []
    seen_ids: set[str] = set()
    by_day: dict[str, list[dict]] = {}
    for rec in db.get("records", []):
        rid = str(rec.get("id", ""))
        if not rid:
            issues.append("存在没有编号的记录")
        elif rid in seen_ids:
            issues.append(f"编号重复：{rid}")
        seen_ids.add(rid)
        try:
            day = parse_date(rec.get("date"))
        except LessonError:
            issues.append(f"{rid} 日期无效：{rec.get('date')!r}")
            continue
        try:
            start = parse_time(rec.get("start"))
            end = parse_time(rec.get("end"))
        except LessonError as exc:
            issues.append(f"{rid} 时间无效：{exc}")
            continue
        if time_minutes(end) <= time_minutes(start):
            issues.append(f"{rid} 结束时间不晚于开始时间（{start}-{end}）")
        if not str(rec.get("subject", "")).strip():
            issues.append(f"{rid} 科目为空")
        if not rec.get("students"):
            issues.append(f"{rid} 没有学生")
        if not str(rec.get("grade", "")).strip():
            issues.append(f"{rid} 未设置年级（无法计费）")
        by_day.setdefault(day.isoformat(), []).append(rec)
    for day_str, recs in by_day.items():
        for i, left in enumerate(recs):
            for right in recs[i + 1:]:
                try:
                    a1, a2 = time_minutes(left["start"]), time_minutes(left["end"])
                    b1, b2 = time_minutes(right["start"]), time_minutes(right["end"])
                except (KeyError, ValueError, TypeError):
                    continue
                if a1 < b2 and b1 < a2:
                    shared = set(left.get("students", [])) & set(right.get("students", []))
                    if shared:
                        issues.append(
                            f"{day_str} {left.get('id')} 与 {right.get('id')} 时间重叠，"
                            f"共同学生：{'、'.join(sorted(shared))}"
                        )
    return issues


def check_pricing(db: dict, pricing: dict) -> list[str]:
    issues: list[str] = []
    for tier in pricing.get("tiers", []):
        if tier["hourly"] <= 0:
            issues.append(f"年级段「{tier['name']}」未设置每小时课时费")
    if pricing.get("rules_error"):
        issues.append(str(pricing["rules_error"]))
    rules = {str(rule.get("id")): rule for rule in (pricing.get("rules") or [])}
    default_rule = str(pricing.get("default_rule") or "").strip()
    if default_rule and default_rule not in rules:
        issues.append(f"默认课时费规则不存在（{default_rule}），新记的课会按年级段单价算")
    for rec in db.get("records", []):
        grade = str(rec.get("grade", "")).strip()
        rid = rec.get("id", "")
        if grade and find_tier(pricing, grade) is None:
            issues.append(f"{rid} 的年级「{grade}」未归入任何年级段")
        rule_id = str(rec.get("rule") or "").strip()
        if rule_id and rule_id not in rules:
            issues.append(f"{rid} 用的课时费规则不存在（{rule_id}），已按年级段计算")
        rule = rules.get(rule_id)
        if rule and rule.get("class_type") == "big" and len(rec.get("students", [])) > 1:
            issues.append(
                f"{rid} 选的是大班课规则，但「授课内容」填了 {len(rec.get('students', []))} 项"
            )
    return issues


# --------------------------------------------------------------------------
# 本地服务（可编辑规则）
# --------------------------------------------------------------------------
class _LessonHandler(BaseHTTPRequestHandler):
    data_dir: Path = DATA_DIR
    export_dir: Path = EXPORT_DIR
    gallery_file: Path = GALLERY_FILE
    token: str | None = None
    server_version = "LessonTracker/2.0"

    # -- helpers ---------------------------------------------------------
    def _client_token(self) -> str:
        header = self.headers.get("X-ReLesson-Token") or ""
        if header:
            return header.strip()
        query = parse_qs(urlparse(self.path).query)
        from_query = str((query.get("token") or [""])[0]).strip()
        if from_query:
            return from_query
        for part in str(self.headers.get("Cookie") or "").split(";"):
            name, _, value = part.strip().partition("=")
            if name == "relesson_token":
                return value.strip()
        return ""

    def _ensure_token(self, path: str) -> bool:
        token = getattr(self, "token", None)
        # 老师页的接口在 /t/<id>/api/ 下，所以不能只看开头
        if not token or "/api/" not in path:
            return True
        if self._client_token() == token:
            return True
        self._send_json(403, {"ok": False, "error": "缺少或错误的访问令牌"})
        return False

    def _cors_headers(self) -> None:
        origin = str(self.headers.get("Origin") or "")
        token = getattr(self, "token", None)
        if origin.startswith("http://127.0.0.1:") or origin.startswith("http://localhost:"):
            self.send_header("Access-Control-Allow-Origin", origin)
            self.send_header("Vary", "Origin")
        elif origin == "null" and not token:
            self.send_header("Access-Control-Allow-Origin", "*")
        self.send_header("Access-Control-Allow-Methods", "GET, POST, OPTIONS")
        self.send_header("Access-Control-Allow-Headers", "Content-Type, X-ReLesson-Token")
        self.send_header("Access-Control-Allow-Private-Network", "true")

    def _send_page(self) -> None:
        data = Path(self.gallery_file).read_bytes()
        token_value = getattr(self, "token", None) or ""
        if b"__RELESSON_TOKEN__" in data:
            data = data.replace(b"__RELESSON_TOKEN__", token_value.encode("utf-8"))
        self.send_response(200)
        self.send_header("Content-Type", "text/html; charset=utf-8")
        self.send_header("Content-Length", str(len(data)))
        self.send_header("Cache-Control", "no-store, must-revalidate")
        token = getattr(self, "token", None)
        if token:
            self.send_header("Set-Cookie", f"relesson_token={token}; Path=/; HttpOnly; SameSite=Strict")
        self._cors_headers()
        self.end_headers()
        self.wfile.write(data)

    def _send_json(self, status: int, payload: dict) -> None:
        body = json.dumps(payload, ensure_ascii=False).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self._cors_headers()
        self.end_headers()
        self.wfile.write(body)

    def _send_file(self, path: Path, content_type: str, attachment_name: str = "") -> None:
        data = path.read_bytes()
        self.send_response(200)
        self.send_header("Content-Type", content_type)
        self.send_header("Content-Length", str(len(data)))
        self.send_header("Cache-Control", "no-store, must-revalidate")
        if attachment_name:
            self.send_header(
                "Content-Disposition",
                "attachment; filename*=UTF-8''" + quote(attachment_name),
            )
        self._cors_headers()
        self.end_headers()
        self.wfile.write(data)

    def do_OPTIONS(self):  # noqa: N802
        self.send_response(204)
        self._cors_headers()
        self.end_headers()

    # -- 老师上下文 ------------------------------------------------------
    def _defaults(self) -> tuple[Path, Path, Path]:
        configured = getattr(self, "defaults", None)
        if configured:
            data_dir, export_dir, gallery_file = configured
            return Path(data_dir), Path(export_dir), Path(gallery_file)
        return Path(self.data_dir), Path(self.export_dir), Path(self.gallery_file)

    def _root_dir(self) -> Path:
        configured = getattr(self, "root", None)
        if configured:
            return Path(configured)
        return Path(self.data_dir).resolve().parent

    def _resolve_request(self) -> str:
        """解析 /t/<id>/ 前缀，切好本次请求的数据目录，返回剥掉前缀后的路径。"""
        raw = unquote(urlparse(self.path).path)
        root = self._root_dir()
        defaults = self._defaults()
        self.root_path = root
        self.teacher = None
        self.prefix = ""
        parts = [part for part in raw.split("/") if part]
        if len(parts) >= 2 and parts[0] == "t":
            try:
                roster = load_roster(root)
            except LessonError:
                roster = empty_roster()
            teacher = next(
                (item for item in roster.get("teachers", []) if item["id"] == parts[1]),
                None,
            )
            if teacher is not None:
                self.teacher = teacher
                self.prefix = f"/t/{teacher['id']}"
                data_dir, export_dir, gallery_file = teacher_paths(root, teacher, defaults)
                self.data_dir = Path(data_dir)
                self.export_dir = Path(export_dir)
                self.gallery_file = Path(gallery_file)
                return "/" + "/".join(parts[2:])
            self.data_dir, self.export_dir, self.gallery_file = (Path(item) for item in defaults)
            return "/" + "/".join(parts[1:])
        try:
            roster = ensure_legacy_teacher(root, defaults)
            teacher = current_teacher(roster)
        except LessonError:
            teacher = None
        self.teacher = teacher
        if teacher is None:
            data_dir, export_dir, gallery_file = defaults
        else:
            data_dir, export_dir, gallery_file = teacher_paths(root, teacher, defaults)
        self.data_dir = Path(data_dir)
        self.export_dir = Path(export_dir)
        self.gallery_file = Path(gallery_file)
        return raw

    def _page_allowed(self) -> bool:
        token = getattr(self, "token", None)
        if not token or self._client_token() == token:
            return True
        self._send_json(401, {"ok": False, "error": "请从桌面应用打开（缺少访问令牌）"})
        return False

    def _token_query(self) -> str:
        token = getattr(self, "token", None)
        return "?token=" + quote(token) if token else ""

    def _redirect(self, location: str) -> None:
        self.send_response(302)
        self.send_header("Location", location)
        self.send_header("Content-Length", "0")
        self._cors_headers()
        self.end_headers()

    def _send_html(self, text: str, status: int = 200) -> None:
        data = str(text).encode("utf-8")
        token_value = (getattr(self, "token", None) or "").encode("utf-8")
        if b"__RELESSON_TOKEN__" in data:
            data = data.replace(b"__RELESSON_TOKEN__", token_value)
        self.send_response(status)
        self.send_header("Content-Type", "text/html; charset=utf-8")
        self.send_header("Content-Length", str(len(data)))
        self.send_header("Cache-Control", "no-store, must-revalidate")
        token = getattr(self, "token", None)
        if token:
            self.send_header("Set-Cookie", f"relesson_token={token}; Path=/; HttpOnly; SameSite=Strict")
        self._cors_headers()
        self.end_headers()
        self.wfile.write(data)

    def _send_teacher_missing(self) -> None:
        token = getattr(self, "token", None)
        home = "/" + (f"?token={quote(token)}" if token else "")
        self._send_html(
            '<!doctype html><html lang="zh-CN"><head><meta charset="utf-8">'
            "<title>老师不存在</title></head>"
            '<body style="font-family:sans-serif;padding:48px;line-height:2">'
            "<h2>这位老师不存在或已被删除</h2>"
            f'<p><a href="{home}">← 返回老师列表</a></p>'
            "</body></html>",
            status=404,
        )

    def _send_teacher_page(self) -> None:
        teacher = self.teacher
        if teacher is None:
            self._send_teacher_missing()
            return
        try:
            db = load_db(self.data_dir)
            pricing = load_pricing(self.data_dir)
            expenses_db = load_expenses(self.data_dir)
            write_gallery(
                db,
                self.export_dir,
                self.gallery_file,
                pricing,
                expenses_db=expenses_db,
                teacher=teacher,
            )
        except LessonError as exc:
            if not Path(self.gallery_file).is_file():
                self._send_json(400, {"ok": False, "error": str(exc)})
                return
        except OSError as exc:
            if not Path(self.gallery_file).is_file():
                self._send_json(500, {"ok": False, "error": f"页面生成失败：{exc.strerror or exc}"})
                return
        try:
            roster = load_roster(self.root_path)
            if roster.get("current") != teacher["id"]:
                roster["current"] = teacher["id"]
                save_roster(self.root_path, roster)
        except (LessonError, OSError):
            pass
        self._send_page()

    def _teachers_post(self) -> None:
        try:
            length = int(self.headers.get("Content-Length") or 0)
        except ValueError:
            length = 0
        if length <= 0 or length > 65536:
            self._send_json(400, {"ok": False, "error": "请求数据为空或过大"})
            return
        try:
            payload = json.loads(self.rfile.read(length).decode("utf-8-sig"))
        except (UnicodeDecodeError, json.JSONDecodeError):
            self._send_json(400, {"ok": False, "error": "数据不是合法 JSON"})
            return
        if not isinstance(payload, dict):
            self._send_json(400, {"ok": False, "error": "数据格式不对"})
            return
        action = str(payload.get("action") or "").strip()
        root = self.root_path
        defaults = self._defaults()
        try:
            roster = load_roster(root)
            ref = str(payload.get("id") or payload.get("teacher") or "").strip()
            created = None
            if action == "create":
                created = add_teacher(
                    root,
                    str(payload.get("name") or ""),
                    template_teacher=current_teacher(roster),
                    defaults=defaults,
                )
            elif action == "rename":
                created = rename_teacher(root, ref, str(payload.get("name") or ""))
            elif action == "select":
                created = select_teacher(root, ref)
            elif action == "delete":
                teacher = find_teacher(roster, ref)
                if teacher is None:
                    raise NotFoundError(f"找不到老师：{ref}")
                if not bool(payload.get("confirm")):
                    stats = teacher_stats(root, teacher, defaults)
                    self._send_json(
                        200,
                        {
                            "ok": True,
                            "preview": True,
                            "teacher": teacher,
                            "sessions": stats["sessions"],
                            "expense_count": stats["expense_count"],
                        },
                    )
                    return
                delete_teacher(root, teacher["id"], defaults)
            else:
                self._send_json(400, {"ok": False, "error": f"不支持的操作：{action or '（空）'}"})
                return
            roster = load_roster(root)
            result = roster_payload(root, roster, defaults)
            result.update({"ok": True, "action": action})
            if created:
                result["teacher"] = created
            self._send_json(200, result)
        except LessonError as exc:
            self._send_json(400, {"ok": False, "error": str(exc)})
        except OSError as exc:
            self._send_json(500, {"ok": False, "error": f"保存失败：{exc.strerror or exc}"})

    def _tool_post(self) -> None:
        try:
            length = int(self.headers.get("Content-Length") or 0)
        except ValueError:
            length = 0
        try:
            payload = json.loads(self.rfile.read(length).decode("utf-8") or "{}")
        except (json.JSONDecodeError, UnicodeDecodeError) as exc:
            self._send_json(400, {"ok": False, "error": f"JSON 解析失败：{exc}"})
            return
        if not isinstance(payload, dict):
            self._send_json(400, {"ok": False, "error": "请求体必须是 JSON 对象"})
            return
        name = str(payload.get("name") or "")
        arguments = payload.get("arguments")
        if not isinstance(arguments, dict):
            arguments = {}
        try:
            result = run_tool(
                name,
                arguments,
                self.data_dir,
                self.export_dir,
                self.gallery_file,
                root=self.root_path,
                teacher=self.teacher,
            )
        except (LessonError, ValidationError) as exc:
            self._send_json(400, {"ok": False, "error": str(exc)})
            return
        except OSError as exc:
            self._send_json(500, {"ok": False, "error": f"执行失败：{exc}"})
            return
        self._send_json(200, result)

    def _launch(self, target: Path) -> None:
        try:
            if not target.is_file():
                self._send_json(404, {"ok": False, "error": "文件不存在，请先刷新页面或重建导出"})
                return
            if not open_with_system(target):
                self._send_json(500, {"ok": False, "error": "当前系统打不开这个文件"})
                return
        except OSError as exc:
            self._send_json(500, {"ok": False, "error": f"系统打不开这个文件：{exc.strerror or exc}"})
            return
        self._send_json(200, {"ok": True, "path": str(target)})

    def _open_excel(self) -> None:
        query = parse_qs(urlparse(self.path).query)
        day_s = str((query.get("day") or [""])[0]).strip()
        master = str((query.get("master") or [""])[0]).strip()
        if day_s:
            try:
                day = date.fromisoformat(day_s)
            except ValueError:
                self._send_json(400, {"ok": False, "error": "日期格式应为 YYYY-MM-DD"})
                return
            self._launch(day_export_path(self.export_dir, day))
            return
        if master:
            # 打开前先重建总表，保证看到的是最新数据和最新列设置
            try:
                db = load_db(self.data_dir)
                pricing = load_pricing(self.data_dir)
                export_master_xlsx(
                    db,
                    master_export_path(self.export_dir),
                    pricing,
                    expenses=load_expenses(self.data_dir).get("expenses", []),
                    columns=load_ui_state(self.data_dir).get("columns") or {},
                )
            except OSError as exc:
                self._send_json(500, {"ok": False, "error": f"总表被 Excel/WPS 占用，先关掉那个文件再点一次（{exc.strerror or exc}）"})
                return
            self._launch(master_export_path(self.export_dir))
            return
        self._send_json(400, {"ok": False, "error": "缺少 day 或 master 参数"})

    def _open_range(self) -> None:
        query = parse_qs(urlparse(self.path).query)
        from_s = str((query.get("from") or [""])[0]).strip()
        to_s = str((query.get("to") or [""])[0]).strip()
        try:
            if from_s:
                date.fromisoformat(from_s)
            if to_s:
                date.fromisoformat(to_s)
        except ValueError:
            self._send_json(400, {"ok": False, "error": "日期格式应为 YYYY-MM-DD"})
            return
        if from_s and to_s and from_s > to_s:
            self._send_json(400, {"ok": False, "error": "起始日期晚于结束日期"})
            return
        try:
            db = load_db(self.data_dir)
            pricing = load_pricing(self.data_dir)
            records = [
                rec
                for rec in db.get("records", [])
                if (not from_s or str(rec.get("date", "")) >= from_s)
                and (not to_s or str(rec.get("date", "")) <= to_s)
            ]
            workbook = build_master_workbook(
                db, pricing, records=records, with_total=True,
                expenses=load_expenses(self.data_dir).get("expenses", []),
                columns=load_ui_state(self.data_dir).get("columns") or {},
            )
            export_dir = Path(self.export_dir)
            export_dir.mkdir(parents=True, exist_ok=True)
            target = export_dir / f"课时表-区间-{from_s or '最早'}至{to_s or '最新'}.xlsx"
            workbook.save(target)
        except LessonError as exc:
            self._send_json(400, {"ok": False, "error": str(exc)})
            return
        except OSError as exc:
            self._send_json(500, {"ok": False, "error": f"生成失败：{exc.strerror or exc}"})
            return
        self._launch(target)

    def _export_range(self) -> None:
        query = parse_qs(urlparse(self.path).query)
        from_s = str((query.get("from") or [""])[0]).strip()
        to_s = str((query.get("to") or [""])[0]).strip()
        try:
            if from_s:
                date.fromisoformat(from_s)
            if to_s:
                date.fromisoformat(to_s)
        except ValueError:
            self._send_json(400, {"ok": False, "error": "日期格式应为 YYYY-MM-DD"})
            return
        if from_s and to_s and from_s > to_s:
            self._send_json(400, {"ok": False, "error": "起始日期晚于结束日期"})
            return
        try:
            db = load_db(self.data_dir)
            pricing = load_pricing(self.data_dir)
            records = [
                rec
                for rec in db.get("records", [])
                if (not from_s or str(rec.get("date", "")) >= from_s)
                and (not to_s or str(rec.get("date", "")) <= to_s)
            ]
            workbook = build_master_workbook(
                db, pricing, records=records, with_total=True,
                expenses=load_expenses(self.data_dir).get("expenses", []),
                columns=load_ui_state(self.data_dir).get("columns") or {},
            )
            buffer = BytesIO()
            workbook.save(buffer)
            data = buffer.getvalue()
            name = f"课时表-总表-{from_s or '最早'}至{to_s or '最新'}.xlsx"
            self.send_response(200)
            self.send_header(
                "Content-Type",
                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )
            self.send_header("Content-Length", str(len(data)))
            self.send_header("Content-Disposition", "attachment; filename*=UTF-8''" + quote(name))
            self._cors_headers()
            self.end_headers()
            self.wfile.write(data)
        except LessonError as exc:
            self._send_json(400, {"ok": False, "error": str(exc)})
        except OSError as exc:
            self._send_json(500, {"ok": False, "error": f"生成失败：{exc}"})

    def _open_expense(self) -> None:
        query = parse_qs(urlparse(self.path).query)
        month = str((query.get("month") or [""])[0]).strip()
        master = str((query.get("master") or [""])[0]).strip()
        if month and not re.fullmatch(r"\d{4}-\d{2}", month):
            self._send_json(400, {"ok": False, "error": "月份格式应为 YYYY-MM"})
            return
        try:
            expenses = load_expenses(self.data_dir).get("expenses", [])
            target = expense_export_path(self.export_dir, month or None)
            export_expenses_xlsx(expenses, target, month or None)
        except LessonError as exc:
            self._send_json(400, {"ok": False, "error": str(exc)})
            return
        except OSError as exc:
            self._send_json(500, {"ok": False, "error": f"生成失败：{exc.strerror or exc}"})
            return
        self._launch(target)

    def _lesson_rule_action(self, action: str, payload: dict) -> None:
        """给一节课或某一天的所有课指定课时费规则（空字符串 = 恢复按年级段算）。"""
        rule_id = str(payload.get("rule") or "").strip()
        try:
            db = load_db(self.data_dir)
            pricing = load_pricing(self.data_dir)
            rule = find_rule(pricing, rule_id) if rule_id else None
            if rule_id and rule is None:
                raise ValidationError(f"找不到规则：{rule_id}")
            if action == "set_rule":
                record_id = str(payload.get("id") or "").strip()
                if not record_id:
                    raise ValidationError("缺少课时编号")
                record, warnings = update_record(db, record_id, rule=rule_id)
                days = [date.fromisoformat(record["date"])]
                touched = [record]
                message = f"这节已设为「{rule['name']}」" if rule else "这节已恢复按年级段算"
            else:
                day_text = str(payload.get("date") or "").strip()
                try:
                    day = date.fromisoformat(day_text)
                except ValueError:
                    raise ValidationError("日期格式应为 YYYY-MM-DD") from None
                touched = [rec for rec in db.get("records", []) if rec.get("date") == day.isoformat()]
                if not touched:
                    raise ValidationError("这一天没有课时")
                for rec in touched:
                    rec["rule"] = rule_id
                    rec["updated_at"] = now_iso()
                days = [day]
                warnings = []
                message = (
                    f"当天 {len(touched)} 节课已设为「{rule['name']}」"
                    if rule
                    else f"当天 {len(touched)} 节课已恢复按年级段算"
                )
            save_db(db, self.data_dir)
            exports = refresh_exports(
                db, days, self.export_dir, self.gallery_file, pricing, teacher=self.teacher
            )
            warnings = list(warnings) + list(exports.get("warnings", []))
        except NotFoundError as exc:
            self._send_json(404, {"ok": False, "error": str(exc)})
            return
        except LessonError as exc:
            self._send_json(400, {"ok": False, "error": str(exc)})
            return
        except OSError as exc:
            self._send_json(500, {"ok": False, "error": f"保存失败：{exc.strerror or exc}"})
            return
        self._send_json(
            200,
            {
                "ok": True,
                "message": message,
                "count": len(touched),
                "records": touched,
                "prices": {str(rec.get("id")): compute_price(rec, pricing) for rec in touched},
                "warnings": warnings,
                "exports": exports,
            },
        )

    def _lessons_post(self) -> None:
        try:
            length = int(self.headers.get("Content-Length") or 0)
        except ValueError:
            length = 0
        if length <= 0 or length > 65536:
            self._send_json(400, {"ok": False, "error": "请求数据为空或过大"})
            return
        raw = self.rfile.read(length)
        try:
            payload = json.loads(raw.decode("utf-8-sig"))
        except (UnicodeDecodeError, json.JSONDecodeError):
            self._send_json(400, {"ok": False, "error": "数据不是合法 JSON"})
            return
        if not isinstance(payload, dict):
            self._send_json(400, {"ok": False, "error": "数据格式不对"})
            return
        action = str(payload.get("action") or "say").strip()
        if action in ("set_rule", "set_day_rule"):
            self._lesson_rule_action(action, payload)
            return
        if action != "say":
            self._send_json(400, {"ok": False, "error": f"不支持的课时操作：{action}"})
            return
        text = str(payload.get("text") or "").strip()
        confirm = bool(payload.get("confirm"))
        try:
            db = load_db(self.data_dir)
            pricing = load_pricing(self.data_dir)
            if is_delete_request(text):
                filters = parse_lesson_delete(text)
                matches = match_lessons(db, filters)
                if not matches:
                    self._send_json(
                        200,
                        {
                            "ok": True,
                            "intent": "delete",
                            "preview": True,
                            "message": "这段时间没有匹配的课时",
                            "count": 0,
                            "matches": [],
                        },
                    )
                    return
                if not confirm:
                    self._send_json(
                        200,
                        {
                            "ok": True,
                            "intent": "delete",
                            "preview": True,
                            "message": f"会删除 {len(matches)} 条，确认后执行",
                            "count": len(matches),
                            "matches": matches,
                            "range": [filters["from"].isoformat(), filters["to"].isoformat()],
                        },
                    )
                    return
                removed = delete_lessons(db, matches)
                save_db(db, self.data_dir)
                days = sorted({date.fromisoformat(record["date"]) for record in removed})
                exports = refresh_exports(db, days, self.export_dir, self.gallery_file, pricing)
                self._send_json(
                    200,
                    {
                        "ok": True,
                        "intent": "delete",
                        "deleted": removed,
                        "count": len(removed),
                        "message": f"删掉了 {len(removed)} 条",
                        "warnings": exports.get("warnings", []),
                        "exports": exports,
                    },
                )
                return
            before = {str(rec.get("id")): list(rec.get("students") or [])
                      for rec in db.get("records", [])}
            records, warnings = add_lessons_from_text(
                db, text, force=bool(payload.get("force")), rule=default_rule_of(pricing)
            )
            save_db(db, self.data_dir)
            days = sorted({date.fromisoformat(record["date"]) for record in records})
            exports = refresh_exports(db, days, self.export_dir, self.gallery_file, pricing)
            warnings.extend(exports.get("warnings", []))
            message = lesson_add_message(before, records)
        except LessonError as exc:
            self._send_json(400, {"ok": False, "error": str(exc)})
            return
        except OSError as exc:
            self._send_json(500, {"ok": False, "error": f"保存失败：{exc.strerror or exc}"})
            return
        self._send_json(
            200,
            {
                "ok": True,
                "message": message,
                "records": records,
                "prices": {record["id"]: compute_price(record, pricing) for record in records},
                "warnings": warnings,
                "exports": exports,
            },
        )

    def _ui_state_post(self) -> None:
        try:
            length = int(self.headers.get("Content-Length") or 0)
        except ValueError:
            length = 0
        if length <= 0 or length > 65536:
            self._send_json(400, {"ok": False, "error": "请求数据为空或过大"})
            return
        try:
            payload = json.loads(self.rfile.read(length).decode("utf-8-sig"))
        except (UnicodeDecodeError, json.JSONDecodeError):
            self._send_json(400, {"ok": False, "error": "数据不是合法 JSON"})
            return
        if not isinstance(payload, dict):
            self._send_json(400, {"ok": False, "error": "数据格式不对"})
            return
        try:
            state = load_ui_state(self.data_dir)
            columns = payload.get("columns")
            if isinstance(columns, dict):
                state["columns"] = {str(key): bool(value) for key, value in columns.items()}
            view = str(payload.get("view") or "").strip()
            if view in {"day", "all", "expense", "rules"}:
                state["lastView"] = view
            save_ui_state(self.data_dir, state)
        except OSError as exc:
            self._send_json(500, {"ok": False, "error": f"保存失败：{exc.strerror or exc}"})
            return
        self._send_json(200, {"ok": True, "state": state})

    def _ui_view(self) -> None:
        query = parse_qs(urlparse(self.path).query)
        view = str((query.get("view") or [""])[0]).strip()
        allowed = {"day", "all", "expense", "rules"}
        try:
            if view:
                if view not in allowed:
                    self._send_json(400, {"ok": False, "error": "未知页签"})
                    return
                state = load_ui_state(self.data_dir)
                state["lastView"] = view
                save_ui_state(self.data_dir, state)
                self._send_json(200, {"ok": True, "lastView": view})
                return
            self._send_json(200, {"ok": True, "lastView": load_ui_state(self.data_dir).get("lastView", "")})
        except OSError as exc:
            self._send_json(500, {"ok": False, "error": f"保存失败：{exc.strerror or exc}"})

    # -- 课时费规则库（全局，所有老师共用）----------------------------------
    def _pricing_rules_get(self) -> None:
        root = self._root_dir()
        try:
            data = load_pricing_rules(root)
            roster = load_roster(root)
        except (LessonError, OSError) as exc:
            self._send_json(500, {"ok": False, "error": f"读取失败：{exc}"})
            return
        self._send_json(
            200,
            {
                "ok": True,
                "rules": data.get("rules", []),
                "updated_at": data.get("updated_at"),
                "error": data.get("error", ""),
                "usage": rule_usage(root, roster, self._defaults()),
            },
        )

    def _pricing_rules_post(self) -> None:
        try:
            length = int(self.headers.get("Content-Length") or 0)
        except ValueError:
            length = 0
        if length <= 0 or length > 65536:
            self._send_json(400, {"ok": False, "error": "请求数据为空或过大"})
            return
        try:
            payload = json.loads(self.rfile.read(length).decode("utf-8-sig"))
        except (UnicodeDecodeError, json.JSONDecodeError):
            self._send_json(400, {"ok": False, "error": "规则数据不是合法 JSON"})
            return
        if not isinstance(payload, dict):
            self._send_json(400, {"ok": False, "error": "数据格式不对"})
            return
        action = str(payload.get("action") or "").strip()
        root = self._root_dir()
        try:
            data = load_pricing_rules(root)
            if data.get("error"):
                raise ValidationError(data["error"])
            rules = list(data.get("rules") or [])
            if action == "create":
                rule = normalize_rule(payload.get("rule") or payload, taken={r["name"] for r in rules})
                rules.append(rule)
                message = f"已添加规则「{rule['name']}」"
            elif action == "update":
                rule_id = str(payload.get("id") or (payload.get("rule") or {}).get("id") or "").strip()
                index = next((i for i, item in enumerate(rules) if str(item["id"]) == rule_id), -1)
                if index < 0:
                    raise NotFoundError(f"找不到规则：{rule_id or '（没给 id）'}")
                taken = {r["name"] for r in rules if str(r["id"]) != rule_id}
                merged = dict(rules[index])
                merged.update(payload.get("rule") or payload)
                rules[index] = normalize_rule(merged, rule_id=rule_id, taken=taken)
                message = f"已保存规则「{rules[index]['name']}」"
            elif action == "delete":
                rule_id = str(payload.get("id") or "").strip()
                index = next((i for i, item in enumerate(rules) if str(item["id"]) == rule_id), -1)
                if index < 0:
                    raise NotFoundError(f"找不到规则：{rule_id or '（没给 id）'}")
                removed = rules.pop(index)
                message = f"已删除规则「{removed['name']}」"
            else:
                raise ValidationError(f"不支持的规则操作：{action or '（空）'}")
            save_pricing_rules({"rules": rules}, root)
            roster = load_roster(root)
            usage = rule_usage(root, roster, self._defaults())
        except NotFoundError as exc:
            self._send_json(404, {"ok": False, "error": str(exc)})
            return
        except LessonError as exc:
            self._send_json(400, {"ok": False, "error": str(exc)})
            return
        except OSError as exc:
            self._send_json(500, {"ok": False, "error": f"保存失败：{exc.strerror or exc}"})
            return
        self._send_json(
            200,
            {
                "ok": True,
                "message": message,
                "rules": rules,
                "usage": usage,
                "in_use": usage.get(str(payload.get("id") or ""), 0) if action == "delete" else 0,
            },
        )

    def _expenses_get(self) -> None:
        try:
            data = load_expenses(self.data_dir)
        except LessonError as exc:
            self._send_json(400, {"ok": False, "error": str(exc)})
            return
        expenses = sorted(data.get("expenses", []), key=_expense_sort_key)
        self._send_json(
            200,
            {
                "ok": True,
                "expenses": expenses,
                "summary": summarize_expenses(expenses),
                "updated_at": data.get("updated_at"),
            },
        )

    def _expenses_post(self) -> None:
        try:
            length = int(self.headers.get("Content-Length") or 0)
        except ValueError:
            length = 0
        if length <= 0 or length > 65536:
            self._send_json(400, {"ok": False, "error": "请求数据为空或过大"})
            return
        raw = self.rfile.read(length)
        try:
            payload = json.loads(raw.decode("utf-8-sig"))
        except (UnicodeDecodeError, json.JSONDecodeError):
            self._send_json(400, {"ok": False, "error": "数据不是合法 JSON"})
            return
        if not isinstance(payload, dict):
            self._send_json(400, {"ok": False, "error": "数据格式不对"})
            return
        action = str(payload.get("action") or "save").strip()
        try:
            data = load_expenses(self.data_dir)
            warnings: list[str] = []
            created: list[dict] = []
            if action == "say":
                text = str(payload.get("text") or "").strip()
                confirm = bool(payload.get("confirm"))
                if is_delete_request(text):
                    filters = parse_expense_delete(text)
                    matches = match_expenses(data.get("expenses", []), filters)
                    if not matches:
                        self._send_json(
                            200,
                            {
                                "ok": True,
                                "intent": "delete",
                                "preview": True,
                                "message": "这段时间没有匹配的报销",
                                "count": 0,
                                "matches": [],
                            },
                        )
                        return
                    if not confirm:
                        self._send_json(
                            200,
                            {
                                "ok": True,
                                "intent": "delete",
                                "preview": True,
                                "message": f"会删除 {len(matches)} 条报销，确认后执行",
                                "count": len(matches),
                                "matches": matches,
                            },
                        )
                        return
                    ids = {item.get("id") for item in matches}
                    data["expenses"] = [item for item in data.get("expenses", []) if item.get("id") not in ids]
                    save_expenses(data, self.data_dir)
                    db = load_db(self.data_dir)
                    pricing = load_pricing(self.data_dir)
                    exports = refresh_exports(
                        db, [], self.export_dir, self.gallery_file, pricing,
                        expenses_db=data, skip_master=True,
                    )
                    self._send_json(
                        200,
                        {
                            "ok": True,
                            "intent": "delete",
                            "deleted": matches,
                            "count": len(matches),
                            "message": f"删掉了 {len(matches)} 条报销",
                            "warnings": exports.get("warnings", []),
                            "exports": exports,
                        },
                    )
                    return
                created, warnings = add_expenses_from_text(data, text)
                if not created:
                    raise ValidationError("这句话里没识别出报销记录")
                expense = created[0] if len(created) == 1 else {"ids": [item["id"] for item in created]}
                message = f"识别到 {len(created)} 条报销"
            elif action == "delete":
                expense = delete_expense(data, str(payload.get("id") or "").strip())
                message = f"已删除 {expense.get('id')}"
            else:
                body = payload.get("expense") or payload
                if not isinstance(body, dict):
                    raise ValidationError("报销数据格式不对")
                expense_id = str(body.get("id") or "").strip()
                if expense_id:
                    expense, warnings = update_expense(
                        data,
                        expense_id,
                        kind=str(body.get("kind") or "").strip() or None,
                        amount=body.get("amount"),
                        date_value=str(body.get("date") or "").strip() or None,
                        from_value=str(body.get("from") or "").strip() or None,
                        to_value=str(body.get("to") or "").strip() or None,
                        note=body.get("note"),
                    )
                    message = f"已保存 {expense.get('id')}"
                else:
                    expense, warnings = add_expense(
                        data,
                        str(body.get("kind") or "").strip(),
                        amount=body.get("amount"),
                        date_value=str(body.get("date") or "").strip() or None,
                        from_value=str(body.get("from") or "").strip() or None,
                        to_value=str(body.get("to") or "").strip() or None,
                        note=str(body.get("note") or ""),
                    )
                    message = f"已添加 {expense.get('id')}"
            save_expenses(data, self.data_dir)
            db = load_db(self.data_dir)
            pricing = load_pricing(self.data_dir)
            exports = refresh_exports(
                db,
                [],
                self.export_dir,
                self.gallery_file,
                pricing,
                expenses_db=data,
                skip_master=True,
            )
            warnings.extend(exports.get("warnings", []))
        except LessonError as exc:
            self._send_json(400, {"ok": False, "error": str(exc)})
            return
        except OSError as exc:
            self._send_json(500, {"ok": False, "error": f"保存失败：{exc.strerror or exc}"})
            return
        self._send_json(
            200,
            {
                "ok": True,
                "message": message,
                "expense": expense,
                "created": created,
                "warnings": warnings,
                "exports": exports,
            },
        )

    def log_message(self, fmt, *args):  # noqa: N802 - 安静模式
        pass

    # -- routes ----------------------------------------------------------
    def do_GET(self):  # noqa: N802
        raw_path = unquote(urlparse(self.path).path)
        if not self._ensure_token(raw_path):
            return
        try:
            path = self._resolve_request()
            if raw_path in ("/", "/index.html", "/课时表总览.html"):
                if raw_path == "/课时表总览.html":
                    self._redirect("/" + self._token_query())
                    return
                if not self._page_allowed():
                    return
                root = self._root_dir()
                self._send_html(build_home_html(root, load_roster(root), self._defaults()))
                return
            if self.teacher is None and raw_path.startswith("/t/"):
                self._send_teacher_missing()
                return
            if self.prefix and path == "/":
                if not raw_path.endswith("/"):
                    self._redirect(self.prefix + "/" + self._token_query())
                    return
                if not self._page_allowed():
                    return
                self._send_teacher_page()
                return
            if path == "/api/ping":
                self._send_json(200, {"ok": True})
            elif path == "/api/teachers":
                root = self._root_dir()
                payload = roster_payload(root, load_roster(root), self._defaults())
                payload["ok"] = True
                self._send_json(200, payload)
            elif path == "/api/export-range":
                self._export_range()
            elif path == "/api/expenses":
                self._expenses_get()
            elif path == "/api/ui-view":
                self._ui_view()
            elif path == "/api/pricing-rules":
                self._pricing_rules_get()
            elif path == "/api/open-expense":
                self._open_expense()
            elif path == "/api/open":
                self._open_excel()
            elif path == "/api/open-range":
                self._open_range()
            elif "/exports/" in path:
                name = path.rsplit("/exports/", 1)[-1]
                target = Path(self.export_dir) / name
                if not name or name != Path(name).name or not target.is_file():
                    self._send_json(404, {"ok": False, "error": "文件不存在"})
                    return
                self._send_file(
                    target,
                    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    attachment_name=name,
                )
            elif path == "/favicon.ico":
                self.send_response(204)
                self.end_headers()
            else:
                self._send_json(404, {"ok": False, "error": "页面不存在"})
        except LessonError as exc:
            if "/api/" in raw_path:
                self._send_json(400, {"ok": False, "error": str(exc)})
            else:
                self._send_html(
                    '<!doctype html><meta charset="utf-8"><title>读取失败</title>'
                    '<body style="font-family:sans-serif;padding:40px;line-height:2">'
                    "<h2>读取失败</h2><p>"
                    + html_escape(str(exc))
                    + "</p><p>数据文件没有改动，修好后刷新本页。</p></body>",
                    status=500,
                )
        except (OSError, ValueError) as exc:
            self._send_json(500, {"ok": False, "error": f"读取失败：{exc}"})

    def do_POST(self):  # noqa: N802
        raw_path = unquote(urlparse(self.path).path)
        if not self._ensure_token(raw_path):
            return
        try:
            path = self._resolve_request()
        except LessonError as exc:
            self._send_json(400, {"ok": False, "error": str(exc)})
            return
        if self.teacher is None and raw_path.startswith("/t/"):
            self._send_json(404, {"ok": False, "error": "这位老师不存在或已被删除"})
            return
        if path == "/api/teachers":
            self._teachers_post()
            return
        if path == "/api/tool":
            self._tool_post()
            return
        if path == "/api/expenses":
            self._expenses_post()
            return
        if path == "/api/lessons":
            self._lessons_post()
            return
        if path == "/api/ui-state":
            self._ui_state_post()
            return
        if path == "/api/pricing-rules":
            self._pricing_rules_post()
            return
        if path != "/api/pricing":
            self._send_json(404, {"ok": False, "error": "接口不存在"})
            return
        try:
            length = int(self.headers.get("Content-Length") or 0)
        except ValueError:
            length = 0
        if length <= 0 or length > 65536:
            self._send_json(400, {"ok": False, "error": "请求数据为空或过大"})
            return
        raw = self.rfile.read(length)
        try:
            payload = json.loads(raw.decode("utf-8-sig"))
        except (UnicodeDecodeError, json.JSONDecodeError):
            self._send_json(400, {"ok": False, "error": "规则数据不是合法 JSON"})
            return
        try:
            pricing = normalize_pricing(payload)
            # 默认规则必须是规则库里真实存在的（规则被删了就先别存）
            if pricing["default_rule"]:
                known = load_pricing_rules(self._root_dir()).get("rules") or []
                if not any(str(item.get("id")) == pricing["default_rule"] for item in known):
                    raise ValidationError("默认课时费规则不存在（可能刚被删了），刷新页面再选一次")
            save_pricing(pricing, self.data_dir)
            db = load_db(self.data_dir)
            exports = refresh_exports(
                db, all_days(db), self.export_dir, self.gallery_file, pricing,
                teacher=self.teacher,
            )
        except LessonError as exc:
            self._send_json(400, {"ok": False, "error": str(exc)})
            return
        except OSError as exc:
            self._send_json(500, {"ok": False, "error": f"保存失败：{exc}"})
            return
        self._send_json(
            200,
            {
                "ok": True,
                "updated_at": pricing["updated_at"],
                "default_rule": pricing["default_rule"],
                "warnings": exports.get("warnings", []),
            },
        )


def _make_server(data_dir, export_dir, gallery_file, port: int, token: str | None = None, root=None):
    data_path = Path(data_dir)
    export_path = Path(export_dir)
    gallery_path = Path(gallery_file)
    root_path = Path(root).resolve() if root else data_path.resolve().parent
    handler = type(
        "LessonHandler",
        (_LessonHandler,),
        {
            "data_dir": data_path,
            "export_dir": export_path,
            "gallery_file": gallery_path,
            "defaults": (data_path, export_path, gallery_path),
            "root": root_path,
            "token": token or None,
        },
    )
    last_error = None
    candidates = [0] if port == 0 else range(port, port + 11)
    for candidate in candidates:
        try:
            httpd = ThreadingHTTPServer(("127.0.0.1", candidate), handler)
            return httpd, httpd.server_address[1]
        except OSError as exc:  # 端口被占用，顺延
            last_error = exc
    raise LessonError(f"端口 {port}-{port + 10} 都被占用，无法启动：{last_error}")


# --------------------------------------------------------------------------
# CLI
# --------------------------------------------------------------------------
TOOL_NAMES = (
    "add_lesson_text",
    "add_expense_text",
    "list_lessons",
    "summarize",
    "delete_lessons",
    "get_pricing",
    "set_pricing",
    "expense_summary",
    "list_teachers",
    "add_teacher",
    "rename_teacher",
    "delete_teacher",
    "select_teacher",
)

TEACHER_TOOL_NAMES = {
    "list_teachers",
    "add_teacher",
    "rename_teacher",
    "delete_teacher",
    "select_teacher",
}


def _run_teacher_tool(name: str, args: dict, root: Path, roster: dict, defaults) -> dict:
    if name == "list_teachers":
        payload = roster_payload(root, roster, defaults)
        payload["ok"] = True
        payload["message"] = (
            "当前老师：" + (current_teacher(roster) or {}).get("name", "（还没有老师）")
            if roster.get("teachers") else "还没有老师，可以直接说「新建一个老师张三」"
        )
        return payload

    if name == "add_teacher":
        created = add_teacher(
            root,
            str(args.get("name") or args.get("teacher") or ""),
            template_teacher=current_teacher(roster),
            defaults=defaults,
        )
        teachers = roster_payload(root, load_roster(root), defaults)["teachers"]
        return {
            "ok": True,
            "teacher": created,
            "teachers": teachers,
            "message": f"已创建老师「{created['name']}」，之后的课时会记到这位老师名下",
        }

    if name == "rename_teacher":
        teacher = rename_teacher(
            root,
            str(args.get("teacher") or args.get("id") or ""),
            str(args.get("name") or ""),
        )
        return {"ok": True, "teacher": teacher, "message": f"已改名为「{teacher['name']}」"}

    if name == "select_teacher":
        teacher = select_teacher(root, str(args.get("teacher") or args.get("id") or ""))
        return {
            "ok": True,
            "teacher": teacher,
            "message": f"已切到「{teacher['name']}」，之后的课时和报销都会记到这位老师名下",
        }

    if name == "delete_teacher":
        ref = str(args.get("teacher") or args.get("id") or "").strip()
        teacher = find_teacher(roster, ref)
        if teacher is None:
            raise NotFoundError(f"找不到老师：{ref}")
        stats = teacher_stats(root, teacher, defaults)
        if not bool(args.get("confirm")):
            return {
                "ok": True,
                "preview": True,
                "teacher": teacher,
                "sessions": stats["sessions"],
                "amount": stats["amount"],
                "expense_count": stats["expense_count"],
                "message": (
                    f"会删除「{teacher['name']}」：{stats['sessions']} 节课 · "
                    f"{stats['expense_count']} 条报销；数据会移到 trash/，确认请带 confirm"
                ),
            }
        result = delete_teacher(root, teacher["id"], defaults)
        return {
            "ok": True,
            "deleted": teacher,
            "trash": result["trash"],
            "current": result["current"],
            "message": f"已删除「{teacher['name']}」，数据在回收站：{result['trash']}",
        }

    raise ValidationError(f"未知老师工具：{name}")


def run_tool(
    name: str,
    arguments: dict,
    data_dir,
    export_dir,
    gallery_file=None,
    root=None,
    teacher=None,
) -> dict:
    """桌面端对话用的工具入口：参数与返回值都是 JSON。"""
    args = dict(arguments or {})
    root_path = Path(root).resolve() if root else Path(data_dir).resolve().parent
    defaults = (
        Path(data_dir),
        Path(export_dir),
        Path(gallery_file) if gallery_file else GALLERY_FILE,
    )
    try:
        roster = load_roster(root_path)
    except LessonError:
        roster = empty_roster()

    if name in TEACHER_TOOL_NAMES:
        return _run_teacher_tool(name, args, root_path, roster, defaults)

    # 普通工具默认作用于「当前老师」；对话里说了「给张三记一节课」就现切过去
    ref = str(args.pop("teacher", "") or "").strip()
    if ref:
        target = find_teacher(roster, ref)
        if target is None:
            names = "、".join(item["name"] for item in roster.get("teachers", [])) or "（还没有老师）"
            raise NotFoundError(f"找不到老师：{ref}；可用：{names}")
        teacher = target
    if teacher is None:
        teacher = current_teacher(roster)
    if teacher is None and (root_path / ROSTER_FILE).exists():
        raise ValidationError("还没有老师：请先在老师主页「添加老师」，再记课时或报销")
    data_dir, export_dir, gallery_file = (
        Path(item) for item in teacher_paths(root_path, teacher, defaults)
    )
    pricing = load_pricing(data_dir)

    if name == "add_lesson_text":
        db = load_db(data_dir)
        before = {str(rec.get("id")): list(rec.get("students") or [])
                  for rec in db.get("records", [])}
        records, warnings = add_lessons_from_text(
            db,
            str(args.get("text") or ""),
            force=bool(args.get("force")),
            rule=default_rule_of(pricing),
        )
        save_db(db, data_dir)
        days = sorted({date.fromisoformat(str(rec["date"])) for rec in records})
        refresh_exports(db, days, export_dir, gallery_file, pricing, teacher=teacher)
        return {
            "ok": True,
            "message": lesson_add_message(before, records),
            "records": records,
            "prices": {str(rec.get("id")): compute_price(rec, pricing) for rec in records},
            "warnings": warnings,
        }

    if name == "add_expense_text":
        data = load_expenses(data_dir)
        created, warnings = add_expenses_from_text(
            data, str(args.get("text") or ""), today=None
        )
        save_expenses(data, data_dir)
        db = load_db(data_dir)
        refresh_exports(
            db, [], export_dir, gallery_file, pricing,
            expenses_db=data, skip_master=True, teacher=teacher,
        )
        return {
            "ok": True,
            "created": created,
            "summary": summarize_expenses(data.get("expenses", [])),
            "warnings": warnings,
        }

    if name in ("list_lessons", "summarize"):
        db = load_db(data_dir)
        start = parse_date(str(args["from"])) if args.get("from") else None
        end = parse_date(str(args["to"])) if args.get("to") else None
        records = [
            rec for rec in db.get("records", [])
            if (start is None or str(rec.get("date", "")) >= start.isoformat())
            and (end is None or str(rec.get("date", "")) <= end.isoformat())
        ]
        records.sort(key=record_key)
        stats = summarize(records, pricing)
        if name == "summarize":
            return {"ok": True, "summary": stats, "from": start and start.isoformat(),
                    "to": end and end.isoformat()}
        return {
            "ok": True,
            "records": records,
            "summary": stats,
            "prices": {str(rec.get("id")): compute_price(rec, pricing) for rec in records},
        }

    if name == "delete_lessons":
        db = load_db(data_dir)
        filters = parse_lesson_delete(str(args.get("text") or ""))
        matched = match_lessons(db, filters)
        if not bool(args.get("confirm")):
            return {"ok": True, "preview": True, "count": len(matched), "matches": matched}
        removed = delete_lessons(db, matched)
        save_db(db, data_dir)
        days = sorted({date.fromisoformat(str(rec["date"])) for rec in removed})
        refresh_exports(db, days, export_dir, gallery_file, pricing, teacher=teacher)
        return {"ok": True, "deleted": removed, "count": len(removed)}

    if name == "get_pricing":
        return {"ok": True, "pricing": pricing, "summary": pricing_summary(pricing)}

    if name == "set_pricing":
        tiers = args.get("tiers")
        if not isinstance(tiers, dict) or not tiers:
            raise ValidationError("set_pricing 需要 tiers（小学/初中/高中 三段规则）")
        merged = dict(pricing.get("tiers") or {})
        for key, value in tiers.items():
            if not isinstance(value, dict) or key not in merged:
                raise ValidationError(f"未知学段：{key}")
            merged[key] = {**merged[key], **value}
        new_pricing = normalize_pricing(
            {"tiers": merged, "default_rule": pricing.get("default_rule")}
        )
        save_pricing(new_pricing, data_dir)
        return {"ok": True, "pricing": new_pricing, "summary": pricing_summary(new_pricing)}

    if name == "expense_summary":
        data = load_expenses(data_dir)
        return {
            "ok": True,
            "summary": summarize_expenses(data.get("expenses", [])),
            "expenses": data.get("expenses", []),
        }

    raise ValidationError(f"未知工具：{name}")


def resolve_workspace(args):
    """按 --teacher / 当前老师解析出 (root, teacher, data_dir, export_dir, gallery_file)。"""
    data_dir = Path(args.data_dir) if getattr(args, "data_dir", None) else DATA_DIR
    export_dir = Path(args.export_dir) if getattr(args, "export_dir", None) else EXPORT_DIR
    custom_gallery = getattr(args, "gallery_file", None)
    gallery = Path(custom_gallery) if custom_gallery else GALLERY_FILE
    root = data_dir.resolve().parent
    defaults = (data_dir, export_dir, gallery)
    ensure_legacy_teacher(root, defaults)
    roster = load_roster(root)
    ref = getattr(args, "teacher", None)
    teacher = find_teacher(roster, ref) if ref else current_teacher(roster)
    if ref and teacher is None:
        names = "、".join(item["name"] for item in roster.get("teachers", [])) or "（还没有老师）"
        raise NotFoundError(f"找不到老师：{ref}；可用：{names}")
    if teacher is None:
        return root, None, data_dir, export_dir, gallery
    resolved_data, resolved_export, resolved_gallery = teacher_paths(root, teacher, defaults)
    return root, teacher, resolved_data, resolved_export, resolved_gallery


def resolve_dirs(args) -> tuple[Path, Path]:
    """兼容旧调用：顺便把全局 GALLERY_FILE 指向当前老师的总览页。"""
    global GALLERY_FILE
    _root, teacher, data_dir, export_dir, gallery = resolve_workspace(args)
    if teacher is not None:
        GALLERY_FILE = Path(gallery)
    elif getattr(args, "gallery_file", None):
        GALLERY_FILE = Path(getattr(args, "gallery_file"))
    return data_dir, export_dir


def emit(payload: dict) -> None:
    print(json.dumps(payload, ensure_ascii=False, indent=2))


def _apply_json_file(args) -> None:
    path = getattr(args, "json_file", None)
    if not path:
        return
    try:
        payload = json.loads(Path(path).read_text(encoding="utf-8-sig"))
    except (OSError, json.JSONDecodeError) as exc:
        raise LessonError(f"--json-file 读取失败：{exc}") from exc
    if not isinstance(payload, dict):
        raise LessonError("--json-file 内容必须是 JSON 对象")
    aliases = {"time": "time_range", "from": "date_from", "to": "date_to"}
    for key, value in payload.items():
        setattr(args, aliases.get(key, key), value)


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="lesson.py",
        description="课时表工具：记录每天课时，按年级段规则自动计费并导出 Excel。",
    )
    parser.add_argument("--version", action="version", version="lesson-tracker 2.0")
    sub = parser.add_subparsers(dest="command", required=True)

    def common(sp: argparse.ArgumentParser) -> None:
        sp.add_argument("--data-dir", default=None, help="数据目录（默认 lesson-tracker/data）")
        sp.add_argument("--export-dir", default=None, help="导出目录（默认 lesson-tracker/exports）")
        sp.add_argument("--gallery-file", default=None, help="总览页输出路径（默认工作区根目录）")
        sp.add_argument("--teacher", default=None, help="老师（id 或名字）；不写就用当前老师")

    add = sub.add_parser("add", help="新增一条课时记录")
    common(add)
    add.add_argument("--date", default="今天", help="日期，默认今天")
    add.add_argument("--start", default=None, help="开始时间，如 14:00 / 下午2点")
    add.add_argument("--end", default=None, help="结束时间，如 15:30 / 3点半")
    add.add_argument("--time", dest="time_range", default=None, help='时间段简写，如 "14:00-15:30"')
    add.add_argument("--subject", default="", help="科目")
    add.add_argument("--students", default="", help="学生，逗号/顿号分隔")
    add.add_argument("--grade", default="", help="年级，如 初三 / 高一")
    add.add_argument("--note", default="", help="备注")
    add.add_argument("--force", action="store_true", help="与已有记录冲突时强制写入")
    add.add_argument("--json-file", default=None, help="从 UTF-8 JSON 文件读取参数")

    say = sub.add_parser("say", help="说一句话记课时（自动识别日期/时间/科目/学生/年级）")
    common(say)
    say.add_argument("text", nargs="?", default=None, help="要识别的一句话")
    say.add_argument("--text", dest="say_text", default=None, help="同位置参数（避免转义问题）")
    say.add_argument("--force", action="store_true", help="同一学生时间重叠时强制写入")
    say.add_argument("--format", choices=("md", "json"), default="json")
    say.add_argument("--json-file", default=None)

    listing = sub.add_parser("list", help="查询课时（默认今天）")
    common(listing)
    listing.add_argument("--date", default=None, help="某一天")
    listing.add_argument("--from", dest="date_from", default=None, help="起始日期")
    listing.add_argument("--to", dest="date_to", default=None, help="结束日期")
    listing.add_argument("--format", choices=("md", "json"), default="md")
    listing.add_argument("--json-file", default=None)

    edit = sub.add_parser("edit", help="修改一条记录")
    common(edit)
    edit.add_argument("id")
    edit.add_argument("--date", default=None)
    edit.add_argument("--start", default=None)
    edit.add_argument("--end", default=None)
    edit.add_argument("--time", dest="time_range", default=None)
    edit.add_argument("--subject", default=None)
    edit.add_argument("--students", default=None)
    edit.add_argument("--grade", default=None)
    edit.add_argument("--note", default=None)
    edit.add_argument("--force", action="store_true")
    edit.add_argument("--json-file", default=None)

    remove = sub.add_parser("remove", help="删除一条记录")
    common(remove)
    remove.add_argument("id")

    export = sub.add_parser("export", help="导出 Excel")
    common(export)
    export.add_argument("--date", default=None, help="导出某一天的日表")
    export.add_argument("--all", action="store_true", help="导出全量总表（默认行为）")

    gallery = sub.add_parser("gallery", help="生成课时表总览网页（含所有日期）")
    common(gallery)
    gallery.add_argument("--open", action="store_true", help="生成后用默认浏览器打开")

    pricing = sub.add_parser("pricing", help="查看或修改课时费规则")
    common(pricing)
    pricing.add_argument("action", nargs="?", default="show", choices=("show", "set"),
                         help="show=查看（默认），set=修改")
    pricing.add_argument("--tier", default=None, help="年级段名称，如 初中")
    pricing.add_argument("--hourly", default=None, help="每小时课时费")
    pricing.add_argument("--from", dest="start_from", default=None, help="从第几个学生起加价")
    pricing.add_argument("--extra", default=None, help="每多一人加价")
    pricing.add_argument("--file", dest="rules_file", default=None, help="用 JSON 文件整体替换规则")
    pricing.add_argument("--format", choices=("text", "json"), default="text")

    expenses = sub.add_parser("expense", help="报销：路费（按时间段）/ 住宿（按天）")
    common(expenses)
    expenses.add_argument("action", nargs="?", default="list",
                          choices=("add", "say", "list", "edit", "remove", "summary", "export"),
                          help="list=查看（默认），say=说一句话自动识别，add=新增，edit=改，remove=删，summary=合计，export=导出 Excel")
    expenses.add_argument("id", nargs="?", default=None,
                          help="edit / remove 用的报销编号；say 时也可把整句话放这里")
    expenses.add_argument("--text", dest="say_text", default=None, help="say 用：要识别的一句话")
    expenses.add_argument("--kind", default=None, help="类型：travel=路费，lodging=住宿")
    expenses.add_argument("--from", dest="date_from", default=None, help="路费开始日期（或筛选起始日期）")
    expenses.add_argument("--to", dest="date_to", default=None, help="路费结束日期（或筛选结束日期）")
    expenses.add_argument("--date", default=None, help="住宿日期")
    expenses.add_argument("--amount", default=None, help="金额（路费是整段合计）")
    expenses.add_argument("--note", default=None, help="备注")
    expenses.add_argument("--month", default=None, help="导出某个月 YYYY-MM（默认全部）")
    expenses.add_argument("--force", action="store_true", help="say 识别到删除意图时，确认真的删")
    expenses.add_argument("--format", choices=("md", "json"), default="md")
    expenses.add_argument("--open", action="store_true", help="导出后用系统程序打开")
    expenses.add_argument("--json-file", default=None)

    serve = sub.add_parser("serve", help="启动本地服务（可编辑课时费规则）")
    common(serve)
    serve.add_argument("--port", type=int, default=8765, help="端口，默认 8765；0 表示由系统分配")
    serve.add_argument("--open", action="store_true", help="启动后用默认浏览器打开")
    serve.add_argument("--token", default=None, help="访问令牌（桌面应用传入；设置后 /api/* 需要校验）")
    serve.add_argument("--print-ready", action="store_true", help="首行输出一行 JSON（端口/令牌），供桌面壳解析")

    check = sub.add_parser("check", help="检查数据与规则完整性")
    common(check)

    teacher = sub.add_parser("teacher", help="老师管理：查看 / 新增 / 改名 / 删除 / 切换")
    teacher.add_argument("action", nargs="?", default="list",
                         choices=("list", "add", "rename", "remove", "use", "show"),
                         help="list=查看（默认），add=新增，rename=改名，remove=删除，use=切换当前老师")
    teacher.add_argument("name", nargs="?", default=None, help="add 时是新名字；rename/remove/use 时是老师 id 或名字")
    teacher.add_argument("new_name", nargs="?", default=None, help="rename 用的新名字")
    teacher.add_argument("--yes", action="store_true", help="remove 时真正执行（否则只预览）")
    teacher.add_argument("--data-dir", default=None, help="数据目录（默认 lesson-tracker/data）")
    teacher.add_argument("--export-dir", default=None, help="导出目录（默认 lesson-tracker/exports）")
    teacher.add_argument("--gallery-file", default=None, help="总览页输出路径（默认工作区根目录）")
    teacher.add_argument("--format", choices=("text", "json"), default="text")

    home = sub.add_parser("home", help="生成可离线打开的老师主页 HTML")
    home.add_argument("--out", required=True, help="输出 HTML 路径")
    home.add_argument("--data-dir", default=None, help="数据目录（默认 lesson-tracker/data）")
    home.add_argument("--export-dir", default=None, help="导出目录（默认 lesson-tracker/exports）")
    home.add_argument("--gallery-file", default=None, help="总览页输出路径（默认工作区根目录）")

    sub.add_parser("selftest", help="运行内置自检")

    return parser


def cmd_add(args) -> int:
    data_dir, export_dir = resolve_dirs(args)
    db = load_db(data_dir)
    pricing = load_pricing(data_dir)
    record, warnings = add_record(
        db,
        args.date,
        start=args.start,
        end=args.end,
        subject=args.subject,
        students=args.students,
        grade=args.grade,
        note=args.note,
        force=args.force,
        time_range=args.time_range,
        rule=default_rule_of(pricing),
    )
    save_db(db, data_dir)
    exports: dict = {}
    try:
        exports = refresh_exports(db, [date.fromisoformat(record["date"])], export_dir, pricing=pricing)
        warnings.extend(exports.get("warnings", []))
    except LessonError as exc:
        warnings.append(f"数据已保存，但 Excel 导出失败：{exc}")
    emit({"ok": True, "record": record, "price": compute_price(record, pricing), "warnings": warnings, "exports": exports})
    return 0


def cmd_say(args) -> int:
    data_dir, export_dir = resolve_dirs(args)
    db = load_db(data_dir)
    pricing = load_pricing(data_dir)
    text = str(args.say_text or args.text or "").strip()

    if is_delete_request(text):
        filters = parse_lesson_delete(text)
        matches = match_lessons(db, filters)
        span = f"{filters['from'].isoformat()} ~ {filters['to'].isoformat()}"
        if not matches:
            emit({"ok": True, "intent": "delete", "preview": True, "text": text,
                  "message": f"{span} 没有匹配的课时", "count": 0, "matches": []})
            return 0
        if not args.force:
            if args.format == "json":
                emit({"ok": True, "intent": "delete", "preview": True, "text": text,
                      "message": f"会删除 {len(matches)} 条，确认请加 --force",
                      "count": len(matches), "matches": matches})
            else:
                print(f"会删除 {len(matches)} 条（{span}）：")
                for record in matches:
                    print(f"- {record['id']} {record['date']} {record['start']}-{record['end']} "
                          f"{record['subject']} {'、'.join(record.get('students', []))} {record.get('grade', '')}")
                print("确认无误就加 --force 再执行一次。")
            return 0
        removed = delete_lessons(db, matches)
        save_db(db, data_dir)
        days = sorted({date.fromisoformat(record["date"]) for record in removed})
        exports: dict = {}
        try:
            exports = refresh_exports(db, days, export_dir, pricing=pricing)
        except LessonError as exc:
            exports = {"warnings": [f"数据已删除，但 Excel 导出失败：{exc}"]}
        if args.format == "json":
            emit({"ok": True, "intent": "delete", "text": text, "deleted": removed,
                  "count": len(removed), "message": f"删掉了 {len(removed)} 条", "exports": exports})
        else:
            print(f"删掉了 {len(removed)} 条（{span}）：")
            for record in removed:
                print(f"- {record['id']} {record['date']} {record['start']}-{record['end']} "
                      f"{record['subject']} {'、'.join(record.get('students', []))} {record.get('grade', '')}")
            for warning in exports.get("warnings", []):
                print(f"  ! {warning}")
        return 0

    records, warnings = add_lessons_from_text(db, text, force=args.force, rule=default_rule_of(pricing))
    save_db(db, data_dir)
    days = sorted({date.fromisoformat(record["date"]) for record in records})
    exports: dict = {}
    try:
        exports = refresh_exports(db, days, export_dir, pricing=pricing)
        warnings.extend(exports.get("warnings", []))
    except LessonError as exc:
        warnings.append(f"数据已保存，但 Excel 导出失败：{exc}")
    prices = {record["id"]: compute_price(record, pricing) for record in records}
    if args.format == "json":
        emit(
            {
                "ok": True,
                "text": text,
                "records": records,
                "prices": prices,
                "warnings": warnings,
                "exports": exports,
            }
        )
        return 0
    print(f"识别到 {len(records)} 节课：")
    for record in records:
        price = prices[record["id"]]
        total = "待定价" if price["total"] is None else format_money(price["total"])
        print(
            f"- {record['id']} {record['date']} {record['start']}-{record['end']} "
            f"{record['subject']} {'、'.join(record['students'])} {record['grade']} → {total}"
        )
    for warning in warnings:
        print(f"  ! {warning}")
    return 0


def cmd_list(args) -> int:
    data_dir, _ = resolve_dirs(args)
    db = load_db(data_dir)
    pricing = load_pricing(data_dir)
    if args.date and (args.date_from or args.date_to):
        raise ValidationError("--date 与 --from/--to 不能同时使用")
    if not args.date and not args.date_from and not args.date_to:
        args.date = date.today().isoformat()  # 默认看今天
    if args.date:
        day = parse_date(args.date)
        records = sorted(
            [rec for rec in db["records"] if rec.get("date") == day.isoformat()],
            key=record_key,
        )
        if args.format == "json":
            emit(
                {
                    "ok": True,
                    "date": day.isoformat(),
                    "records": records,
                    "prices": {rec["id"]: compute_price(rec, pricing) for rec in records},
                    "summary": summarize(records, pricing),
                }
            )
        else:
            print(render_day_md(records, day, pricing))
        return 0

    start_day = parse_date(args.date_from) if args.date_from else date.today()
    end_day = parse_date(args.date_to) if args.date_to else date.today()
    if start_day > end_day:
        start_day, end_day = end_day, start_day
    records = sorted(
        [
            rec
            for rec in db["records"]
            if start_day.isoformat() <= str(rec.get("date", "")) <= end_day.isoformat()
        ],
        key=record_key,
    )
    if args.format == "json":
        emit(
            {
                "ok": True,
                "from": start_day.isoformat(),
                "to": end_day.isoformat(),
                "records": records,
                "prices": {rec["id"]: compute_price(rec, pricing) for rec in records},
                "summary": summarize(records, pricing),
            }
        )
    else:
        print(render_range_md(records, start_day, end_day, pricing))
    return 0


def cmd_edit(args) -> int:
    data_dir, export_dir = resolve_dirs(args)
    db = load_db(data_dir)
    pricing = load_pricing(data_dir)
    old = find_record(db, args.id)
    old_date = old.get("date")
    record, warnings = update_record(
        db,
        args.id,
        date_value=args.date,
        start=args.start,
        end=args.end,
        subject=args.subject,
        students=args.students,
        grade=args.grade,
        note=args.note,
        time_range=args.time_range,
        force=args.force,
    )
    save_db(db, data_dir)
    days = [date.fromisoformat(old_date)] if old_date else []
    days.append(date.fromisoformat(record["date"]))
    exports: dict = {}
    try:
        exports = refresh_exports(db, days, export_dir, pricing=pricing)
        warnings.extend(exports.get("warnings", []))
    except LessonError as exc:
        warnings.append(f"数据已保存，但 Excel 导出失败：{exc}")
    emit({"ok": True, "record": record, "price": compute_price(record, pricing), "warnings": warnings, "exports": exports})
    return 0


def cmd_remove(args) -> int:
    data_dir, export_dir = resolve_dirs(args)
    db = load_db(data_dir)
    pricing = load_pricing(data_dir)
    record = delete_record(db, args.id)
    save_db(db, data_dir)
    exports: dict = {}
    try:
        exports = refresh_exports(db, [date.fromisoformat(record["date"])], export_dir, pricing=pricing)
    except LessonError as exc:
        emit({"ok": True, "removed": record, "warning": f"数据已删除，但 Excel 导出失败：{exc}"})
        return 0
    emit(
        {
            "ok": True,
            "removed": record,
            "exports": exports,
            "warnings": exports.get("warnings", []),
        }
    )
    return 0


def cmd_export(args) -> int:
    data_dir, export_dir = resolve_dirs(args)
    db = load_db(data_dir)
    pricing = load_pricing(data_dir)
    if args.date:
        day = parse_date(args.date)
        records = sorted(
            [rec for rec in db["records"] if rec.get("date") == day.isoformat()],
            key=record_key,
        )
        path = day_export_path(export_dir, day)
        export_day_xlsx(records, day, path, pricing)
        gallery = write_gallery(db, export_dir, pricing=pricing)
        emit(
            {
                "ok": True,
                "day": day.isoformat(),
                "path": str(path),
                "count": len(records),
                "summary": summarize(records, pricing),
                "gallery": str(gallery),
            }
        )
        return 0
    exports = refresh_exports(db, all_days(db), export_dir, pricing=pricing)
    emit(
        {
            "ok": True,
            "path": exports["master"],
            "count": len(db["records"]),
            "gallery": exports["gallery"],
            "warnings": exports.get("warnings", []),
        }
    )
    return 0


def cmd_gallery(args) -> int:
    data_dir, export_dir = resolve_dirs(args)
    db = load_db(data_dir)
    pricing = load_pricing(data_dir)
    exports = refresh_exports(db, all_days(db), export_dir, pricing=pricing)
    gallery = Path(exports["gallery"]) if exports.get("gallery") else None
    opened = False
    if getattr(args, "open", False) and gallery:
        opened = open_with_system(gallery)
    emit(
        {
            "ok": True,
            "gallery": str(gallery) if gallery else None,
            "days": len(exports["days"]),
            "records": len(db["records"]),
            "pricing": pricing_summary(pricing),
            "warnings": exports.get("warnings", []),
            "opened": opened,
        }
    )
    return 0


def cmd_pricing(args) -> int:
    data_dir, export_dir = resolve_dirs(args)
    pricing = load_pricing(data_dir)
    changed = False

    if args.rules_file:
        try:
            payload = json.loads(Path(args.rules_file).read_text(encoding="utf-8-sig"))
        except (OSError, json.JSONDecodeError) as exc:
            raise LessonError(f"规则文件读取失败：{exc}") from exc
        pricing = normalize_pricing(payload)
        changed = True
    elif args.tier:
        target = None
        for tier in pricing["tiers"]:
            if args.tier in (tier["id"], tier["name"]):
                target = tier
                break
        if target is None:
            raise ValidationError(f"找不到年级段「{args.tier}」（可选：小学 / 初中 / 高中）")
        if args.hourly is not None:
            target["hourly"] = _to_number(args.hourly, f"{target['name']}的每小时课时费", 0)
        if args.start_from is not None:
            target["group"]["start_from"] = _to_int(args.start_from, f"{target['name']}的起始人数", 1)
        if args.extra is not None:
            target["group"]["extra_per_student"] = _to_number(args.extra, f"{target['name']}的每人加价", 0)
        pricing = normalize_pricing(pricing)
        changed = True

    if changed:
        save_pricing(pricing, data_dir)
        db = load_db(data_dir)
        refresh_exports(db, all_days(db), export_dir, pricing=pricing)
    elif getattr(args, "action", "show") == "set":
        raise ValidationError("请用 --tier/--hourly/--from/--extra 或 --file 指定要修改的规则")

    if args.format == "json":
        emit({"ok": True, "changed": changed, "pricing": pricing, "summary": pricing_summary(pricing)})
        return 0

    print("课时费规则：")
    for tier in pricing["tiers"]:
        if tier["hourly"] > 0:
            print(
                f"- {tier['name']}：{format_money(tier['hourly'])}/小时，从第 "
                f"{tier['group']['start_from']} 个学生起每多一人 +"
                f"{format_money(tier['group']['extra_per_student'])}"
            )
        else:
            print(f"- {tier['name']}：未设置单价")
        print(f"  适用年级：{'、'.join(tier['grades']) or '（空）'}")
    if changed:
        print("已保存，并重算了所有表格。")
    return 0


def _pick_expenses(data: dict, args) -> list[dict]:
    """按 --month / --from / --to 过滤报销记录。"""
    picked = list(data.get("expenses", []))
    month = getattr(args, "month", None)
    if month:
        if not re.fullmatch(r"\d{4}-\d{2}", str(month)):
            raise ValidationError("月份格式应为 YYYY-MM，例如 2026-11")
        picked = [exp for exp in picked if _expense_ok(exp) and expense_month(exp) == month]
    start = parse_date(args.date_from) if getattr(args, "date_from", None) else None
    end = parse_date(args.date_to) if getattr(args, "date_to", None) else None
    if start and end and start > end:
        start, end = end, start
    if start or end:
        picked = [exp for exp in picked if _expense_ok(exp) and expense_in_range(exp, start, end)]
    return sorted(picked, key=_expense_sort_key)


def cmd_expense(args) -> int:
    data_dir, export_dir = resolve_dirs(args)
    data = load_expenses(data_dir)
    action = args.action or "list"

    if action == "say":
        text = (args.say_text or args.id or "").strip()
        if is_delete_request(text):
            filters = parse_expense_delete(text)
            matches = match_expenses(data.get("expenses", []), filters)
            span = f"{filters['from'].isoformat()} ~ {filters['to'].isoformat()}"
            if not matches:
                emit({"ok": True, "intent": "delete", "preview": True, "text": text,
                      "message": f"{span} 没有匹配的报销", "count": 0, "matches": []})
                return 0
            if not args.force:
                emit({"ok": True, "intent": "delete", "preview": True, "text": text,
                      "message": f"会删除 {len(matches)} 条报销，确认请加 --force",
                      "count": len(matches), "matches": matches})
                return 0
            data["expenses"] = [
                exp for exp in data.get("expenses", []) if exp.get("id") not in {m.get("id") for m in matches}
            ]
            save_expenses(data, data_dir)
            db = load_db(data_dir)
            pricing = load_pricing(data_dir)
            exports: dict = {}
            try:
                exports = refresh_exports(
                    db, [], export_dir, pricing=pricing, expenses_db=data, skip_master=True
                )
            except LessonError as exc:
                exports = {"warnings": [f"数据已删除，但表格没更新：{exc}"]}
            emit({"ok": True, "intent": "delete", "text": text, "deleted": matches,
                  "count": len(matches), "message": f"删掉了 {len(matches)} 条报销", "exports": exports})
            return 0
        created, warnings = add_expenses_from_text(data, text)
        if not created:
            raise ValidationError("这句话里没识别出报销记录")
        save_expenses(data, data_dir)
        db = load_db(data_dir)
        pricing = load_pricing(data_dir)
        exports: dict = {}
        try:
            exports = refresh_exports(
                db, [], export_dir, pricing=pricing, expenses_db=data, skip_master=True
            )
            warnings.extend(exports.get("warnings", []))
        except LessonError as exc:
            warnings.append(f"数据已保存，但表格没更新：{exc}")
        if args.format == "json":
            emit(
                {
                    "ok": True,
                    "action": "say",
                    "text": text,
                    "created": created,
                    "summary": summarize_expenses(data.get("expenses", [])),
                    "warnings": warnings,
                    "exports": exports,
                }
            )
        else:
            print(f"识别到 {len(created)} 条：")
            for exp in created:
                first, last = expense_span(exp)
                span = f"{first.isoformat()} ~ {last.isoformat()}" if exp["kind"] == "travel" else first.isoformat()
                print(
                    f"- {exp['id']} {EXPENSE_LABELS[exp['kind']]} {span} "
                    f"{format_money(exp['amount'])}" + (f"（{exp['note']}）" if exp.get("note") else "")
                )
            for warning in warnings:
                print(f"  ! {warning}")
        return 0

    if action == "add":
        kind = str(args.kind or "").strip()
        if not kind:
            raise ValidationError("请用 --kind travel（路费）或 --kind lodging（住宿）指定类型")
        expense, warnings = add_expense(
            data,
            kind,
            amount=args.amount,
            date_value=args.date,
            from_value=args.date_from,
            to_value=args.date_to,
            note=args.note or "",
        )
    elif action == "edit":
        if not args.id:
            raise ValidationError("edit 需要报销编号，例如 E20261103-01")
        expense, warnings = update_expense(
            data,
            args.id,
            kind=(str(args.kind).strip() if args.kind else None),
            amount=args.amount,
            date_value=args.date,
            from_value=args.date_from,
            to_value=args.date_to,
            note=args.note,
        )
    elif action == "remove":
        if not args.id:
            raise ValidationError("remove 需要报销编号，例如 E20261103-01")
        expense = delete_expense(data, args.id)
        warnings = []
    else:
        expense = None
        warnings = []

    if action in ("add", "edit", "remove"):
        save_expenses(data, data_dir)
        db = load_db(data_dir)
        pricing = load_pricing(data_dir)
        exports: dict = {}
        try:
            exports = refresh_exports(
                db, [], export_dir, pricing=pricing, expenses_db=data, skip_master=True
            )
            warnings.extend(exports.get("warnings", []))
        except LessonError as exc:
            warnings.append(f"数据已保存，但表格没更新：{exc}")
        emit(
            {
                "ok": True,
                "action": action,
                "expense": expense,
                "summary": summarize_expenses(data.get("expenses", [])),
                "warnings": warnings,
                "exports": exports,
            }
        )
        return 0

    if action == "export":
        month = str(args.month).strip() if args.month else None
        if month and not re.fullmatch(r"\d{4}-\d{2}", month):
            raise ValidationError("月份格式应为 YYYY-MM，例如 2026-11")
        target = expense_export_path(export_dir, month)
        try:
            export_expenses_xlsx(data.get("expenses", []), target, month)
        except OSError as exc:
            raise LessonError(f"导出失败（文件可能正被 Excel/WPS 打开）：{exc.strerror or exc}") from exc
        if getattr(args, "open", False):
            open_with_system(target)
        emit({"ok": True, "file": str(target), "month": month})
        return 0

    picked = _pick_expenses(data, args)
    stats = summarize_expenses(picked)
    if args.format == "json":
        emit(
            {
                "ok": True,
                "from": args.date_from,
                "to": args.date_to,
                "month": args.month,
                "expenses": picked,
                "summary": stats,
            }
        )
        return 0

    start = parse_date(args.date_from) if args.date_from else None
    end = parse_date(args.date_to) if args.date_to else None
    print(render_expenses_md(picked, start, end))
    if action == "summary":
        print("")
        print("按月：")
        if not stats["by_month"]:
            print("- （还没有报销记录）")
        for month, bucket in stats["by_month"].items():
            print(
                f"- {month}：路费 {format_money(bucket['travel'])}"
                f" · 住宿 {format_money(bucket['lodging'])}"
                f" · 合计 {format_money(bucket['total'])}"
            )
        print(
            f"总计：路费 {format_money(stats['travel'])} + 住宿 {format_money(stats['lodging'])}"
            f" = {format_money(stats['total'])}"
        )
    return 0


def cmd_serve(args) -> int:
    # 注意：这里给服务器的必须是「根目录默认路径」，不能传当前老师解析后的目录，
    # 否则历史数据老师（base=null）会被映射到当前老师的工作区，统计/页面全串掉。
    data_dir = Path(args.data_dir) if getattr(args, "data_dir", None) else DATA_DIR
    export_dir = Path(args.export_dir) if getattr(args, "export_dir", None) else EXPORT_DIR
    gallery = Path(args.gallery_file) if getattr(args, "gallery_file", None) else GALLERY_FILE
    root = data_dir.resolve().parent
    defaults = (data_dir, export_dir, gallery)
    ensure_legacy_teacher(root, defaults)
    ref = getattr(args, "teacher", None)
    teacher = select_teacher(root, ref) if ref else current_teacher(load_roster(root))
    if teacher is not None:
        teacher_data, teacher_exports, teacher_gallery = teacher_paths(root, teacher, defaults)
        db = load_db(teacher_data)
        refresh_exports(
            db, all_days(db), teacher_exports, teacher_gallery,
            load_pricing(teacher_data), teacher=teacher,
        )
    token = getattr(args, "token", None) or None
    server, port = _make_server(
        data_dir, export_dir, gallery, int(args.port), token=token, root=root
    )
    url = f"http://127.0.0.1:{port}/"
    if getattr(args, "print_ready", False):
        print(json.dumps({"ready": True, "port": port, "token": token or ""}, ensure_ascii=False), flush=True)
    teacher_name = (teacher or {}).get("name")
    print(f"ReLesson 已启动：{url}")
    print(
        f"主页列出所有老师；当前老师：{teacher_name or '（还没有老师）'}。关闭本窗口即停止服务。",
        flush=True,
    )
    if getattr(args, "open", False):
        try:
            webbrowser.open(url)
        except Exception:
            pass
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        pass
    finally:
        server.server_close()
    return 0


def _teacher_root(args) -> tuple[Path, Path, Path, Path, tuple]:
    """teacher / home 命令共用：数据根目录、三个默认路径。"""
    data_dir = Path(args.data_dir) if getattr(args, "data_dir", None) else DATA_DIR
    export_dir = Path(args.export_dir) if getattr(args, "export_dir", None) else EXPORT_DIR
    gallery = Path(args.gallery_file) if getattr(args, "gallery_file", None) else GALLERY_FILE
    root = data_dir.resolve().parent
    return root, data_dir, export_dir, gallery, (data_dir, export_dir, gallery)


def cmd_teacher(args) -> int:
    root, _data_dir, _export_dir, _gallery, defaults = _teacher_root(args)
    ensure_legacy_teacher(root, defaults)
    roster = load_roster(root)
    action = args.action
    payload: dict = {"ok": True}
    if action == "add":
        name = args.name or args.new_name
        if not name:
            raise ValidationError("用法：lesson.py teacher add <名字>")
        created = add_teacher(root, name, template_teacher=current_teacher(roster), defaults=defaults)
        payload.update({"teacher": created, "message": f"已添加「{created['name']}」（id {created['id']}）"})
    elif action == "rename":
        if not args.name or not args.new_name:
            raise ValidationError("用法：lesson.py teacher rename <id|名字> <新名字>")
        created = rename_teacher(root, args.name, args.new_name)
        payload.update({"teacher": created, "message": f"已改名为「{created['name']}」"})
    elif action == "remove":
        if not args.name:
            raise ValidationError("用法：lesson.py teacher remove <id|名字> [--yes]")
        teacher = find_teacher(roster, args.name)
        if teacher is None:
            raise NotFoundError(f"找不到老师：{args.name}")
        stats = teacher_stats(root, teacher, defaults)
        if not args.yes:
            payload.update(
                {
                    "preview": True,
                    "teacher": teacher,
                    "sessions": stats["sessions"],
                    "expense_count": stats["expense_count"],
                    "message": (
                        f"会删除「{teacher['name']}」：{stats['sessions']} 节课 · "
                        f"{stats['expense_count']} 条报销；数据会移到 {TRASH_DIR}/，确认请加 --yes"
                    ),
                }
            )
        else:
            result = delete_teacher(root, teacher["id"], defaults)
            payload.update(
                {
                    "deleted": teacher,
                    "trash": result["trash"],
                    "current": result["current"],
                    "message": f"已删除「{teacher['name']}」",
                }
            )
    elif action == "use":
        if not args.name:
            raise ValidationError("用法：lesson.py teacher use <id|名字>")
        teacher = select_teacher(root, args.name)
        payload.update({"teacher": teacher, "message": f"当前老师：{teacher['name']}"})
    roster = load_roster(root)
    payload.update(
        {
            "root": str(root),
            "current": roster.get("current"),
            "teachers": roster_payload(root, roster, defaults)["teachers"],
        }
    )
    if args.format == "json":
        emit(payload)
        return 0
    if action in {"list", "show"}:
        teachers = payload["teachers"]
        if not teachers:
            print(f"还没有老师。数据根目录：{root}")
            return 0
        current = roster.get("current")
        print(f"老师（数据根目录 {root}）：")
        for item in teachers:
            mark = "*" if item["id"] == current else " "
            print(
                f" {mark} {item['id']:<4} {item['name']}  "
                f"{item['sessions']} 节 · {item['hours']} 小时 · "
                f"课时费 {format_money(item['amount'])} · 报销 {format_money(item['expenses'])}"
            )
        print("（* 是当前老师；命令加 --teacher <id|名字> 可临时切换）")
        return 0
    print(payload.get("message") or "完成")
    if payload.get("trash"):
        print(f"数据已移到：{payload['trash']}")
    return 0


def cmd_home(args) -> int:
    root, _data_dir, _export_dir, _gallery, defaults = _teacher_root(args)
    roster = ensure_legacy_teacher(root, defaults)
    html = build_home_html(root, roster, defaults, token_value="")
    out = Path(args.out).expanduser()
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_text(html, encoding="utf-8")
    emit(
        {
            "ok": True,
            "out": str(out),
            "root": str(root),
            "teachers": [item["name"] for item in roster.get("teachers", [])],
        }
    )
    return 0


def cmd_check(args) -> int:
    root, teacher, data_dir, export_dir, gallery = resolve_workspace(args)
    db = load_db(data_dir)
    pricing = load_pricing(data_dir)
    issues = check_db(db) + check_pricing(db, pricing)
    emit(
        {
            "ok": not issues,
            "teacher": teacher,
            "count": len(db["records"]),
            "pricing": pricing_summary(pricing),
            "issues": issues,
        }
    )
    return 0


def cmd_selftest(_args) -> int:
    try:
        from selftest import run as run_selftest
    except ImportError as exc:
        raise LessonError(f"找不到 selftest.py：{exc}") from exc
    return 0 if run_selftest() else 1


def _apply_gallery_override(args) -> None:
    """把 --gallery-file 应用到全局 GALLERY_FILE（各命令默认路径都读它）。"""
    custom = getattr(args, "gallery_file", None)
    if custom:
        global GALLERY_FILE
        GALLERY_FILE = Path(custom).expanduser()


def main(argv=None) -> int:
    _init_console()
    parser = build_parser()
    args = parser.parse_args(argv)
    _apply_gallery_override(args)
    try:
        if args.command != "pricing":
            _apply_json_file(args)
        handlers = {
            "add": cmd_add,
            "say": cmd_say,
            "list": cmd_list,
            "edit": cmd_edit,
            "remove": cmd_remove,
            "export": cmd_export,
            "gallery": cmd_gallery,
            "pricing": cmd_pricing,
            "expense": cmd_expense,
            "serve": cmd_serve,
            "teacher": cmd_teacher,
            "home": cmd_home,
            "check": cmd_check,
            "selftest": cmd_selftest,
        }
        return handlers[args.command](args)
    except LessonError as exc:
        emit({"ok": False, "error": str(exc)})
        return exc.exit_code


if __name__ == "__main__":
    sys.exit(main())
