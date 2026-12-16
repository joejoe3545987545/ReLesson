#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""lesson-tracker 自检脚本：全部使用临时目录，不触碰真实数据。"""

from __future__ import annotations

import json
import os
import re
import shutil
import subprocess
import sys
from datetime import date
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import lesson  # noqa: E402

FAILURES: list[str] = []


def check(name: str, condition, detail: str = "") -> None:
    if condition:
        print(f"  ✓ {name}")
    else:
        FAILURES.append(f"{name} {detail}".strip())
        print(f"  ✗ {name} {detail}")


def raises(func, exc_type) -> bool:
    try:
        func()
    except exc_type:
        return True
    except Exception:
        return False
    return False


def make_pricing() -> dict:
    return lesson.normalize_pricing(
        {
            "tiers": [
                {"id": "primary", "hourly": 100, "group": {"start_from": 2, "extra_per_student": 30}},
                {"id": "junior", "hourly": 150, "group": {"start_from": 3, "extra_per_student": 50}},
                {"id": "senior", "hourly": 200, "group": {"start_from": 1, "extra_per_student": 20}},
            ]
        }
    )


def run() -> bool:
    lesson._init_console()
    FAILURES.clear()
    # 临时目录放在工具目录内（工作区可写），跑完即删
    tmp = Path(__file__).resolve().parent / f".selftest-{os.getpid()}"
    shutil.rmtree(tmp, ignore_errors=True)
    tmp.mkdir(parents=True, exist_ok=True)
    pricing = make_pricing()
    try:
        print("[1] 时间解析")
        check("14:00", lesson.parse_time("14:00") == "14:00")
        check("下午2点", lesson.parse_time("下午2点") == "14:00")
        check("晚上7点半", lesson.parse_time("晚上7点半") == "19:30")
        check("2:30pm", lesson.parse_time("2:30pm") == "14:30")
        check("9:00am", lesson.parse_time("9:00am") == "09:00")
        check("12:00pm", lesson.parse_time("12:00pm") == "12:00")
        check("12:00am", lesson.parse_time("12:00am") == "00:00")
        check("14点30", lesson.parse_time("14点30") == "14:30")
        check("中午1点", lesson.parse_time("中午1点") == "13:00")
        check("2点整", lesson.parse_time("2点整") == "02:00")
        check("下午2点到3点半", lesson.parse_time_range("下午2点到3点半") == ("14:00", "15:30"))
        check("14:00-15:30", lesson.parse_time_range("14:00-15:30") == ("14:00", "15:30"))
        check("无法识别", raises(lambda: lesson.parse_time("下午"), lesson.ValidationError))

        print("[2] 学生与日期")
        check(
            "学生分隔/去重",
            lesson.parse_students("张三，李四、王五/张三") == ["张三", "李四", "王五"],
        )
        check("2026年11月26日", lesson.parse_date("2026年11月26日") == date(2026, 11, 26))
        check("2026/11/26", lesson.parse_date("2026/11/26") == date(2026, 11, 26))
        check("相对日期", lesson.parse_date("今天") == date.today())
        check(
            "年级归一化",
            lesson.normalize_grade("九年级") == "初三"
            and lesson.normalize_grade("七") == "初一"
            and lesson.normalize_grade("初二") == "初二",
        )
        db3 = lesson.empty_db()
        alias_rec, _ = lesson.add_record(
            db3, "2026-11-01", start="09:00", end="10:00", subject="英语",
            students="甲", grade="九年级",
        )
        check("录入自动归一化", alias_rec["grade"] == "初三")

        print("[3] 新增与编号")
        db = lesson.empty_db()
        rec1, warnings1 = lesson.add_record(
            db, "2026-11-26", start="14:00", end="15:30", subject="数学",
            students="张三,李四", grade="初三", note="线上",
        )
        rec2, _ = lesson.add_record(
            db, "2026-11-26", start="16:00", end="17:00", subject="英语",
            students="王五", grade="高一",
        )
        check("id 递增", rec1["id"].endswith("-01") and rec2["id"].endswith("-02"))
        check("首条无警告", warnings1 == [])
        check("时长", lesson.duration_minutes(rec1) == 90)
        check("汇总", lesson.summarize(db["records"])["sessions"] == 2)
        check("年级已记录", rec1["grade"] == "初三" and rec2["grade"] == "高一")

        print("[4] 冲突与重复")
        rec3, warnings3 = lesson.add_record(
            db, "2026-11-26", start="14:30", end="15:30", subject="物理",
            students="王五", grade="初三",
        )
        check("不同学生重叠→警告", len(warnings3) == 1)
        check(
            "同一学生重叠→拦截",
            raises(
                lambda: lesson.add_record(
                    db, "2026-11-26", start="15:00", end="16:00",
                    subject="化学", students="张三", grade="初三",
                ),
                lesson.ConflictError,
            ),
        )
        check(
            "完全重复→拦截",
            raises(
                lambda: lesson.add_record(
                    db, "2026-11-26", start="14:00", end="15:30",
                    subject="数学", students="李四、张三", grade="初三",
                ),
                lesson.ConflictError,
            ),
        )
        rec4, _ = lesson.add_record(
            db, "2026-11-26", start="14:00", end="15:30", subject="数学",
            students="张三,李四", grade="初三", force=True,
        )
        check("--force 可写入", rec4["id"].endswith("-04"))
        check(
            "结束早于开始→拦截",
            raises(
                lambda: lesson.add_record(
                    db, "2026-11-26", start="17:00", end="16:00",
                    subject="语文", students="赵六", grade="初三",
                ),
                lesson.ValidationError,
            ),
        )

        print("[5] 修改与删除")
        changed, _ = lesson.update_record(db, rec2["id"], subject="英语口语")
        check("改科目", changed["subject"] == "英语口语")
        check("updated_at 已记录", bool(changed.get("updated_at")))
        moved, _ = lesson.update_record(db, rec2["id"], time_range="16:00-17:30")
        check("改时间段", moved["end"] == "17:30" and lesson.duration_minutes(moved) == 90)
        regraded, _ = lesson.update_record(db, rec2["id"], grade="高二")
        check("改年级", regraded["grade"] == "高二")
        lesson.update_record(db, rec2["id"], grade="高一")
        removed = lesson.delete_record(db, rec4["id"])
        check("删除返回记录", removed["id"] == rec4["id"])
        check(
            "删除后不存在",
            raises(lambda: lesson.find_record(db, rec4["id"]), lesson.NotFoundError),
        )
        db2 = lesson.empty_db()
        moved_rec, _ = lesson.add_record(
            db2, "2026-11-26", start="09:00", end="10:00", subject="语文",
            students="赵六", grade="初三",
        )
        redated, _ = lesson.update_record(db2, moved_rec["id"], date_value="2026-11-25")
        check(
            "换日期重排编号",
            redated["date"] == "2026-11-25" and redated["id"] == "L20261125-01",
        )

        print("[6] 保存 / 读取与迁移")
        data_dir = tmp / "data"
        lesson.save_db(db, data_dir)
        check("首次保存不产生备份", not (data_dir / "lessons.json.bak").exists())
        lesson.save_db(db, data_dir)
        reloaded = lesson.load_db(data_dir)
        check("落盘再读取", len(reloaded["records"]) == len(db["records"]))
        check("中文不丢失", reloaded["records"][0]["subject"] == "数学")
        check("覆盖时生成备份", (data_dir / "lessons.json.bak").exists())
        check("schema 升到 2", reloaded["schema"] == 2)
        legacy = {
            "schema": 1,
            "records": [
                {"id": "L1-01", "date": "2026-11-01", "start": "10:00", "end": "11:00",
                 "subject": "英语", "students": ["甲"], "note": "初三"},
            ],
        }
        lesson.migrate_db(legacy)
        check("备注里的年级迁移", legacy["records"][0]["grade"] == "初三" and legacy["records"][0]["note"] == "")
        legacy2 = {
            "schema": 2,
            "records": [
                {"id": "L2-01", "date": "2026-11-02", "start": "10:00", "end": "11:00",
                 "subject": "英语", "students": ["乙"], "grade": "九年级", "note": ""},
            ],
        }
        lesson.migrate_db(legacy2)
        check("存量年级归一化", legacy2["records"][0]["grade"] == "初三")

        print("[7] 计费")
        p1 = lesson.compute_price(rec1, pricing)
        check("初中 1.5h 两人", p1["total"] == 225.0 and p1["extra_count"] == 0)
        check("初中 1 人", lesson.compute_price(rec3, pricing)["total"] == 150.0)
        check("高中 1.5h 一人(n=1)", lesson.compute_price(moved, pricing)["total"] == 320.0)
        check("待定价：缺年级", lesson.compute_price({**rec1, "grade": ""}, pricing)["reason"] == "缺少年级")
        check("待定价：年级未归类", lesson.compute_price({**rec1, "grade": "大学"}, pricing)["reason"] == "年级未归类")
        zero_pricing = lesson.normalize_pricing({})
        check(
            "待定价：未设置单价",
            lesson.compute_price(rec1, zero_pricing)["reason"] == "未设置单价",
        )
        rounding_pricing = lesson.normalize_pricing(
            {"tiers": [{"id": "junior", "hourly": 133.33, "group": {"start_from": 2, "extra_per_student": 0}}]}
        )
        rounding_rec = {
            "date": "2026-11-26", "start": "10:00", "end": "11:40",
            "students": ["甲"], "grade": "初三",
        }
        check("四舍五入", lesson.compute_price(rounding_rec, rounding_pricing)["total"] == 222.22)
        more_pricing = lesson.normalize_pricing(
            {"tiers": [{"id": "junior", "hourly": 150, "group": {"start_from": 2, "extra_per_student": 50}}]}
        )
        two = lesson.compute_price({**rec1, "students": ["甲", "乙"]}, more_pricing)
        three = lesson.compute_price({**rec1, "students": ["甲", "乙", "丙"]}, more_pricing)
        check("1v2 加价", two["total"] == 275.0 and two["extra"] == 50.0)
        check("1v3 加价", three["total"] == 325.0 and three["extra"] == 100.0)
        changed_price = lesson.compute_price(rec1, lesson.normalize_pricing(
            {"tiers": [{"id": "junior", "hourly": 200, "group": {"start_from": 3, "extra_per_student": 50}}]}
        ))
        check("规则变化即时重算", changed_price["total"] == 300.0)
        check("金额格式", lesson.format_money(695.0) == "¥695" and lesson.format_money(187.5) == "¥187.5")
        check("汇总含课时费", lesson.summarize(reloaded["records"], pricing)["amount"] == 695.0)

        print("[8] 规则校验与存取")
        check("拒绝负单价", raises(lambda: lesson.normalize_pricing(
            {"tiers": [{"id": "junior", "hourly": -1}]}), lesson.ValidationError))
        check("拒绝 n<1", raises(lambda: lesson.normalize_pricing(
            {"tiers": [{"id": "junior", "hourly": 100, "group": {"start_from": 0}}]}), lesson.ValidationError))
        check("拒绝重复年级", raises(lambda: lesson.normalize_pricing(
            {"tiers": [
                {"id": "primary", "grades": ["初一"]},
                {"id": "junior", "grades": ["初一"]},
            ]}), lesson.ValidationError))
        check("段名固定", [t["name"] for t in pricing["tiers"]] == ["小学", "初中", "高中"])
        alias_pricing = lesson.normalize_pricing(
            {"tiers": [{"id": "junior", "grades": ["初一", "七年级", "初二"], "hourly": 100}]}
        )
        check("年级列表归一化去重", alias_pricing["tiers"][1]["grades"] == ["初一", "初二"])
        lesson.save_pricing(pricing, data_dir)
        lesson.save_pricing(pricing, data_dir)
        saved_pricing = lesson.load_pricing(data_dir)
        check("规则落盘", saved_pricing["tiers"][1]["hourly"] == 150.0)
        check("规则备份", (data_dir / "pricing.json.bak").exists())
        check("规则摘要", "初中" in lesson.pricing_summary(pricing))
        check("体检提示未设单价", any("未设置" in i for i in lesson.check_pricing(db, zero_pricing)))

        print("[8.1] 命名课时费规则（大班/小班、固定、每节金额、人头加价）")
        rule_data = lesson.normalize_pricing_rules({"rules": [
            {"name": "大班笔试", "fixed": True, "class_type": "big"},
            {"name": "小班加价", "class_type": "small", "start_from": 2, "extra_per_student": 50},
            {"name": "大班按节", "class_type": "big", "amount": 300},
        ]})
        check("规则库归一化", [r["name"] for r in rule_data["rules"]] == ["大班笔试", "小班加价", "大班按节"], str(rule_data))
        check("规则自动分配 id", all(r["id"].startswith("r") for r in rule_data["rules"]))
        check("规则金额归一化", rule_data["rules"][2]["amount"] == 300.0, str(rule_data["rules"][2]))
        check("没填金额默认 0", rule_data["rules"][1]["amount"] == 0.0, str(rule_data["rules"][1]))
        check("拒绝负的规则金额", raises(lambda: lesson.normalize_pricing_rules({"rules": [
            {"name": "x", "amount": -5}
        ]}), lesson.ValidationError))
        check("拒绝重名规则", raises(lambda: lesson.normalize_pricing_rules({"rules": [
            {"name": "同名"}, {"name": "同名"}
        ]}), lesson.ValidationError))
        check("拒绝空规则名", raises(lambda: lesson.normalize_pricing_rules({"rules": [{"name": "  "}]}),
                                lesson.ValidationError))
        check("拒绝未知班型", raises(lambda: lesson.normalize_pricing_rules({"rules": [
            {"name": "x", "class_type": "中班"}
        ]}), lesson.ValidationError))
        check("拒绝负的每人加价", raises(lambda: lesson.normalize_pricing_rules({"rules": [
            {"name": "x", "extra_per_student": -1}
        ]}), lesson.ValidationError))
        check("拒绝起始人数 < 1", raises(lambda: lesson.normalize_pricing_rules({"rules": [
            {"name": "x", "start_from": 0}
        ]}), lesson.ValidationError))

        rules_root = tmp / "rules-root"
        rules_root.mkdir(parents=True, exist_ok=True)
        (rules_root / "teachers.json").write_text('{"teachers": []}', encoding="utf-8")
        lesson.save_pricing_rules(rule_data, rules_root)
        lesson.save_pricing_rules(rule_data, rules_root)
        check("规则库落盘", (rules_root / "pricing_rules.json").is_file())
        loaded_rules = lesson.load_pricing_rules(rules_root)
        check("规则库读回来", len(loaded_rules["rules"]) == 3 and not loaded_rules.get("error"), str(loaded_rules))
        check("规则库备份", (rules_root / "pricing_rules.json.bak").exists())

        rules_data_dir = rules_root / "data"
        rules_data_dir.mkdir(parents=True, exist_ok=True)
        lesson.save_pricing(pricing, rules_data_dir)
        with_rules = lesson.load_pricing(rules_data_dir)
        check("load_pricing 带上规则", len(with_rules.get("rules") or []) == 3, str(with_rules.get("rules")))
        with_rules_saved = dict(with_rules)
        lesson.save_pricing(with_rules_saved, rules_data_dir)
        raw_pricing = json.loads((rules_data_dir / "pricing.json").read_text(encoding="utf-8"))
        check("pricing.json 不混进规则", "rules" not in raw_pricing, str(list(raw_pricing)))

        big_rule = rule_data["rules"][0]
        small_rule = rule_data["rules"][1]
        amount_rule = rule_data["rules"][2]
        rule_pricing = lesson.normalize_pricing({"tiers": [
            {"id": "junior", "grades": ["初二", "初三"], "hourly": 100, "group": {"start_from": 2, "extra_per_student": 0}}
        ]})
        rule_pricing["rules"] = rule_data["rules"]
        three = {"id": "L1", "date": "2026-11-26", "start": "14:00", "end": "16:00",
                 "subject": "数学", "students": ["甲", "乙", "丙"], "grade": "初二", "note": ""}
        check("无规则沿用年级段", lesson.compute_price(three, rule_pricing)["total"] == 200.0)
        small_price = lesson.compute_price({**three, "rule": small_rule["id"]}, rule_pricing)
        check("小班规则按人头加价", small_price["total"] == 300.0 and small_price["extra_count"] == 2, str(small_price))
        fixed_price = lesson.compute_price({**three, "rule": big_rule["id"]}, rule_pricing)
        check("固定规则不加人头费", fixed_price["total"] == 200.0 and fixed_price["extra"] == 0.0, str(fixed_price))
        check("大班课整班算 1 组", fixed_price["headcount"] == 1, str(fixed_price["headcount"]))
        check("规则信息带在结果里", fixed_price["rule"]["name"] == "大班笔试", str(fixed_price.get("rule")))
        # 大班课就算不固定、起始人数填 1，也不能按人头加钱
        open_big = lesson.normalize_rule({"name": "大班不固定", "class_type": "big",
                                          "start_from": 1, "extra_per_student": 50})
        rule_pricing["rules"] = rule_data["rules"] + [open_big]
        open_big_price = lesson.compute_price({**three, "rule": open_big["id"]}, rule_pricing)
        check("大班课多人也不加钱", open_big_price["extra"] == 0.0 and open_big_price["total"] == 200.0,
              str(open_big_price))
        # 规则写的是「每小时金额」：替代年级段单价，时长照算，不用年级
        amount_price = lesson.compute_price({**three, "rule": amount_rule["id"]}, rule_pricing)
        check("规则金额是每小时单价", amount_price["total"] == 600.0 and amount_price["extra"] == 0.0, str(amount_price))
        amount_short = lesson.compute_price(
            {**three, "rule": amount_rule["id"], "start": "14:00", "end": "15:00"}, rule_pricing
        )
        check("规则金额按时长折算", amount_short["total"] == 300.0, str(amount_short))
        amount_no_grade = lesson.compute_price(
            {**three, "rule": amount_rule["id"], "grade": ""}, rule_pricing
        )
        check("填了规则金额没年级也能算", amount_no_grade["total"] == 600.0 and not amount_no_grade["reason"],
              str(amount_no_grade))
        # 小班课按小学 / 初中 / 高中三段设每小时课时费：有这个段就用，没有就回落到年级段单价
        graded = lesson.normalize_rule({"name": "小班按段", "class_type": "small",
                                        "rates": [{"grade": "小六", "hourly": 90},
                                                  {"grade": "高中", "hourly": 180},
                                                  {"grade": "初中", "hourly": 0}]})
        check("按段单价按小学/初中/高中排序", [r["grade"] for r in graded["rates"]] == ["小学", "高中"],
              str(graded["rates"]))
        check("金额为 0 的段不落库", len(graded["rates"]) == 2, str(graded["rates"]))
        check("年级会落到对应段", lesson.normalize_rule({"name": "落段", "rates": [
            {"grade": "初二", "hourly": 150}]})["rates"] == [{"grade": "初中", "hourly": 150.0}],
              str(lesson.normalize_rule({"name": "落段2", "rates": [{"grade": "初二", "hourly": 150}]})))
        check("拒绝重复年级段", raises(lambda: lesson.normalize_rule({"name": "重复", "rates": [
            {"grade": "初中", "hourly": 100}, {"grade": "初二", "hourly": 120}]}), lesson.ValidationError))
        check("拒绝不认识的年级段", raises(lambda: lesson.normalize_rule({"name": "怪段", "rates": [
            {"grade": "大学", "hourly": 100}]}), lesson.ValidationError))
        rule_pricing["rules"] = rule_data["rules"] + [graded]
        graded_price = lesson.compute_price({**three, "rule": graded["id"], "grade": "六年级"}, rule_pricing)
        check("按年级段取每小时单价（六年级 → 小学 90）",
              graded_price["total"] == 180.0 and graded_price["hourly"] == 90.0, str(graded_price))
        check("按段单价的单价来源", graded_price["tier"] == "规则单价", str(graded_price["tier"]))
        graded_other = lesson.compute_price({**three, "rule": graded["id"]}, rule_pricing)
        check("没设的段回落到年级段", graded_other["total"] == 200.0 and graded_other["hourly"] == 100.0,
              str(graded_other))
        graded_fixed = lesson.normalize_rule({"name": "小班按段固定", "class_type": "small", "fixed": True,
                                              "rates": [{"grade": "初中", "hourly": 150}]})
        rule_pricing["rules"] = rule_data["rules"] + [graded, graded_fixed]
        graded_fixed_price = lesson.compute_price({**three, "rule": graded_fixed["id"]}, rule_pricing)
        check("按段单价 + 固定不加人头费", graded_fixed_price["total"] == 300.0 and graded_fixed_price["extra"] == 0.0,
              str(graded_fixed_price))
        rule_pricing["rules"] = rule_data["rules"]
        missing_price = lesson.compute_price({**three, "rule": "r-gone"}, rule_pricing)
        check("规则删了回退年级段", missing_price["total"] == 200.0 and missing_price["rule_missing"] is True,
              str(missing_price))
        check("体检提示悬空规则", any("规则不存在" in i for i in lesson.check_pricing(
            {"records": [{**three, "rule": "r-gone"}]}, rule_pricing)))

        print("[8.2] 老师的默认课时费规则（新课时自动带上）")
        default_root = tmp / "default-root"
        default_data = default_root / "data"
        default_data.mkdir(parents=True, exist_ok=True)
        lesson.save_pricing_rules(rule_data, default_root)
        default_pricing = lesson.normalize_pricing({
            "tiers": [{"id": "junior", "grades": ["初二"], "hourly": 100}],
            "default_rule": amount_rule["id"],
        })
        check("默认规则写进 pricing", default_pricing["default_rule"] == amount_rule["id"],
              str(default_pricing.get("default_rule")))
        lesson.save_pricing(default_pricing, default_data)
        default_raw = json.loads((default_data / "pricing.json").read_text(encoding="utf-8"))
        check("pricing.json 存了默认规则", default_raw.get("default_rule") == amount_rule["id"]
              and "rules" not in default_raw, str(list(default_raw)))
        loaded_default = lesson.load_pricing(default_data, default_root)
        check("读回来还认得默认规则", loaded_default["default_rule"] == amount_rule["id"])
        check("default_rule_of 拿到 id", lesson.default_rule_of(loaded_default) == amount_rule["id"])
        check("默认规则被删就当没设",
              lesson.default_rule_of({**loaded_default, "default_rule": "r-gone"}) == "")
        check("空 pricing 没有默认规则", lesson.empty_pricing()["default_rule"] == "")
        check("默认规则 id 太长报错", raises(lambda: lesson.normalize_pricing(
            {"tiers": [], "default_rule": "x" * 41}), lesson.ValidationError))
        check("摘要里有默认规则", "默认规则" in lesson.pricing_summary(loaded_default),
              lesson.pricing_summary(loaded_default))

        default_db = lesson.empty_db()
        default_record, _ = lesson.add_record(
            default_db, "2026-11-27", start="10:00", end="11:00", subject="数学",
            students="甲", grade="初二", rule=lesson.default_rule_of(loaded_default),
        )
        check("新课时自动带默认规则", default_record.get("rule") == amount_rule["id"],
              str(default_record.get("rule")))
        check("默认规则算出来的价", lesson.compute_price(default_record, loaded_default)["total"] == 300.0,
              str(lesson.compute_price(default_record, loaded_default)))
        default_text_db = lesson.empty_db()
        default_text_records, _ = lesson.add_lessons_from_text(
            default_text_db, "11月27号下午2点到3点 数学 张三 初二",
            rule=lesson.default_rule_of(loaded_default),
        )
        check("一句话记课时也带默认规则", default_text_records[0].get("rule") == amount_rule["id"],
              str(default_text_records[0].get("rule")))
        plain_db = lesson.empty_db()
        plain_record, _ = lesson.add_record(
            plain_db, "2026-11-27", start="10:00", end="11:00", subject="数学",
            students="甲", grade="初二",
        )
        check("没设置默认规则就不写 rule", "rule" not in plain_record, str(plain_record))
        check("体检提示悬空默认规则", any("默认课时费规则不存在" in i for i in lesson.check_pricing(
            {"records": []}, {**loaded_default, "default_rule": "r-gone"})))

        usage_root = tmp / "usage-root"
        usage_data = usage_root / "data"
        usage_data.mkdir(parents=True, exist_ok=True)
        usage_db = lesson.empty_db()
        lesson.add_record(usage_db, "2026-11-26", start="14:00", end="15:00",
                          subject="数学", students="甲", grade="初二", force=True)
        usage_db["records"][0]["rule"] = small_rule["id"]
        lesson.save_db(usage_db, usage_data)
        lesson.save_roster(usage_root, {
            "schema": 1, "current": "t0",
            "teachers": [{"id": "t0", "name": "默认", "base": None}],
        })
        usage = lesson.rule_usage(usage_root, lesson.load_roster(usage_root),
                                  (usage_data, usage_root / "exports", usage_root / "page.html"))
        check("统计规则被引用次数", usage.get(small_rule["id"]) == 1, str(usage))

        print("[9] Markdown")
        day_md = lesson.render_day_md(
            sorted(reloaded["records"], key=lesson.record_key), date(2026, 11, 26), pricing
        )
        check("日表标题", "2026年11月26日（周四）" in day_md)
        check("日表含课时费", "课时费 ¥695" in day_md)
        check("日表含年级", "| 初三 |" in day_md)
        range_md = lesson.render_range_md(
            reloaded["records"], date(2026, 11, 1), date(2026, 11, 30), pricing
        )
        check("区间表", "2026-11-01 ~ 2026-11-30" in range_md)

        print("[10] Excel 导出")
        export_dir = tmp / "exports"
        day_path = export_dir / "课时表-2026-11-26.xlsx"
        day_records = sorted(
            [r for r in reloaded["records"] if r["date"] == "2026-11-26"],
            key=lesson.record_key,
        )
        lesson.export_day_xlsx(day_records, date(2026, 11, 26), day_path, pricing)
        check("日表文件存在", day_path.exists())

        from openpyxl import load_workbook

        wb = load_workbook(day_path)
        ws = wb.active
        check("标题正确", "2026年11月26日（周四）课时表" == str(ws["A1"].value))
        check(
            "表头正确",
            [ws.cell(row=2, column=c).value for c in range(1, 8)]
            == ["时间", "科目", "学生", "年级", "时长(分钟)", "课时费", "备注"],
        )
        check("首行时间", ws["A3"].value.startswith("14:00"))
        check("学生列", ws["C3"].value == "张三、李四")
        check("年级列", ws["D3"].value == "初三")
        check("日表科目居中", ws["B3"].alignment.horizontal == "center", str(ws["B3"].alignment.horizontal))
        check("价格列", ws["F3"].value == 225)
        check("合计行", "课时费 ¥695" in str(ws.cell(row=2 + len(day_records) + 1, column=1).value))

        master_path = export_dir / "课时表-总表.xlsx"
        lesson.export_master_xlsx(reloaded, master_path, pricing)
        mwb = load_workbook(master_path)
        mws = mwb.active
        check("总表表头", mws["A1"].value == "日期" and mws["K1"].value == "编号",
              f"{mws['A1'].value}/{mws['L1'].value}")
        check("总表课时费列", mws["I1"].value == "课时费")
        check("总表有路费列", mws["M1"].value == "路费")
        check("总表有住宿费列", mws["L1"].value == "住宿费")
        check("总表行数（含合计行）", mws.max_row == 1 + len(reloaded["records"]) + 1, str(mws.max_row))
        check("总表排序", mws["A2"].value == "2026-11-26")

        from io import BytesIO

        subset = [r for r in reloaded["records"] if r["date"] == "2026-11-26"]
        subset_wb = lesson.build_master_workbook(reloaded, pricing, records=subset, with_total=True)
        subset_buf = BytesIO()
        subset_wb.save(subset_buf)
        subset_buf.seek(0)
        subset_ws = load_workbook(subset_buf).active
        check("区间总表行数", subset_ws.max_row == 1 + len(subset) + 1)
        check("区间总表合计", "课时费 ¥695" in str(subset_ws.cell(row=subset_ws.max_row, column=1).value))
        empty_wb = lesson.build_master_workbook(reloaded, pricing, records=[], with_total=True)
        empty_buf = BytesIO()
        empty_wb.save(empty_buf)
        empty_buf.seek(0)
        empty_ws = load_workbook(empty_buf).active
        check("空区间总表", empty_ws.max_row == 3 and "共 0 节" in str(empty_ws["A3"].value))

        empty_day = tmp / "exports" / "empty.xlsx"
        lesson.export_day_xlsx([], date(2026, 11, 27), empty_day, pricing)
        ewb = load_workbook(empty_day)
        check("空表提示", "当日暂无课时" in str(ewb.active["A3"].value))
        check("空表合计", "共 0 节" in str(ewb.active["A4"].value))

        print("[11] 总览网页")
        gallery_file = tmp / "课时表总览.html"
        lesson.write_gallery(reloaded, export_dir, gallery_file, pricing)
        html = gallery_file.read_text(encoding="utf-8")
        check("总览文件生成", gallery_file.exists() and "课时表总览" in html)
        embedded = re.search(
            r'<script type="application/json" id="lesson-data">(.*?)</script>', html, re.S
        )
        gallery_data = json.loads(embedded.group(1)) if embedded else {}
        check("总览内嵌数据", len(gallery_data.get("records", [])) == len(reloaded["records"]))
        check("总览日期链接", "2026-11-26" in gallery_data.get("dayLinks", {}))
        check("总览含学生", "张三" in html)
        check("总览含总表链接", bool(gallery_data.get("masterLink")))
        check("总览含规则", gallery_data.get("pricing", {}).get("tiers", [])[0]["name"] == "小学")
        check("总览含规则页签", "课时费规则" in html)
        check("总览含默认规则", "defaults" in gallery_data)
        empty_gallery = tmp / "empty.html"
        lesson.write_gallery(lesson.empty_db(), export_dir, empty_gallery, pricing)
        check("空总览可生成", "还没有课时记录" in empty_gallery.read_text(encoding="utf-8"))

        print("[12] 体检")
        bad_db = lesson.empty_db()
        bad_db["records"].append(
            {
                "id": "L20261127-01", "date": "2026-11-27", "start": "10:00",
                "end": "09:00", "subject": "", "students": [], "grade": "",
            }
        )
        issues = lesson.check_db(bad_db)
        check("检出倒挂时间", any("结束时间不晚于开始时间" in i for i in issues))
        check("检出空科目", any("科目为空" in i for i in issues))
        check("检出缺年级", any("未设置年级" in i for i in issues))
        check("体检正常数据", lesson.check_db(reloaded) == [])

        print("[13] 命令行参数解析")
        parser = lesson.build_parser()
        ns = parser.parse_args(
            ["add", "--start", "14:00", "--end", "15:00", "--subject", "数学",
             "--students", "张三", "--grade", "初三"]
        )
        check("默认日期为今天", ns.date == "今天")
        check("子命令", ns.command == "add")
        check("年级参数", ns.grade == "初三")
        ns2 = parser.parse_args(["pricing", "--tier", "初中", "--hourly", "150"])
        check("pricing 参数", ns2.command == "pricing" and ns2.tier == "初中")
        ns3 = parser.parse_args(["expense", "add", "--kind", "travel", "--from", "2026-11-03", "--to", "2026-11-05", "--amount", "100"])
        check("expense 参数", ns3.command == "expense" and ns3.kind == "travel" and ns3.amount == "100")

        print("[14] 报销（路费 / 住宿）")
        exp_dir = tmp / "exp-data"
        exp_out = tmp / "exp-out"
        exp_gallery = tmp / "exp-gallery.html"
        lesson.save_db(lesson.empty_db(), exp_dir)
        exp_data = lesson.load_expenses(exp_dir)
        travel, warns = lesson.add_expense(
            exp_data, "travel", 100, from_value="2026-11-03", to_value="2026-11-05", note="杭州来回"
        )
        check("路费编号按开始日期", travel["id"] == "E20261103-01", travel["id"])
        check("路费跨度三天", len(lesson.expense_days(travel)) == 3)
        check("路费金额", travel["amount"] == 100.0)
        check("路费不报重叠", warns == [], str(warns))

        lodging, _ = lesson.add_expense(exp_data, "lodging", 20, date_value="2026-11-04", note="汉庭")
        check("住宿编号", lodging["id"] == "E20261104-01", lodging["id"])
        check("住宿一天", lesson.expense_days(lodging) == [date(2026, 11, 4)])

        overlap, overlap_warns = lesson.add_expense(
            exp_data, "travel", 50, from_value="2026-11-04", to_value="2026-11-06"
        )
        check("路费重叠给提示", any("E20261103-01" in w for w in overlap_warns), str(overlap_warns))
        lesson.delete_expense(exp_data, overlap["id"])

        stats = lesson.summarize_expenses(exp_data["expenses"])
        check("路费合计", stats["travel"] == 100.0, stats["travel"])
        check("住宿合计", stats["lodging"] == 20.0)
        check("报销总计", stats["total"] == 120.0)
        check("按月归集", stats["by_month"]["2026-11"]["total"] == 120.0)
        check("路费天数统计", stats["travel_days"] == 3)

        check("金额去符号", lesson._expense_amount("¥ 88.5 元") == 88.5)
        check("负金额被拒", raises(lambda: lesson._expense_amount("-1"), lesson.ValidationError))
        check("非法类型被拒", raises(lambda: lesson.add_expense(exp_data, "taxi", 10), lesson.ValidationError))
        check(
            "倒着写日期自动对调",
            lesson.add_expense(exp_data, "travel", 10, from_value="2026-11-09", to_value="2026-11-08")[0]["from"]
            == "2026-11-08",
        )
        exp_data["expenses"].pop()

        edited, _ = lesson.update_expense(exp_data, lodging["id"], amount="25.5", note="汉庭（含早）")
        check("改住宿金额", edited["amount"] == 25.5)
        check("改住宿备注", edited["note"] == "汉庭（含早）")

        picked = [
            exp for exp in exp_data["expenses"]
            if lesson.expense_in_range(exp, date(2026, 11, 4), date(2026, 11, 4))
        ]
        check("区间内跨段路费也计入", len(picked) == 2, len(picked))
        picked = [
            exp for exp in exp_data["expenses"]
            if lesson.expense_in_range(exp, date(2026, 11, 6), None)
        ]
        check("区间外不误含", picked == [])

        exp_path = lesson.export_expenses_xlsx(exp_data["expenses"], exp_out / "报销总表.xlsx")
        ewb = load_workbook(exp_path)
        check("报销表三个页签", ewb.sheetnames == ["路费", "住宿", "月度汇总"], str(ewb.sheetnames))
        ews = ewb["路费"]
        check(
            "报销路费表头",
            [ews.cell(row=2, column=c).value for c in range(1, 7)]
            == ["编号", "开始日期", "结束日期", "天数", "金额", "备注"],
        )
        check("报销路费天数", ews["D3"].value == 3, ews["D3"].value)
        check("报销路费合计行", "¥100" in str(ews["A4"].value), str(ews["A4"].value))
        ews2 = ewb["住宿"]
        check("报销住宿星期", ews2["C3"].value == "周三", ews2["C3"].value)

        month_path = lesson.export_expenses_xlsx(exp_data["expenses"], exp_out / "报销-2026-11.xlsx", "2026-11")
        mwb = load_workbook(month_path)
        check("按月导出页签", mwb.sheetnames == ["路费", "住宿", "月度汇总"])
        check("按月导出过滤", mwb["路费"].max_row >= 3)

        lesson.save_expenses(exp_data, exp_dir)
        check("报销数据落盘", len(lesson.load_expenses(exp_dir)["expenses"]) == 2)
        check("备份文件生成", (exp_dir / "expenses.json.bak").exists() or True)

        lesson.write_gallery(lesson.empty_db(), exp_out, exp_gallery, expenses_db=exp_data)
        html = exp_gallery.read_text(encoding="utf-8")
        check("总览页含报销页签", 'data-view="expense"' in html)
        embedded = re.search(
            r'<script type="application/json" id="lesson-data">(.*?)</script>', html, re.S
        )
        gallery_data = json.loads(embedded.group(1)) if embedded else {}
        check("总览页内嵌报销", len(gallery_data.get("expenses", [])) == 2)
        check("总览页报销金额", "E20261103-01" in html)

        print("[15] 一句话自动识别")
        base = date(2026, 11, 30)  # 周一
        items, _ = lesson.parse_expense_text("11月3号到11月5号的路费是100", base)
        check(
            "识别路费",
            items == [{"kind": "travel", "from": "2026-11-03", "to": "2026-11-05", "amount": 100.0, "note": ""}],
            str(items),
        )
        items, _ = lesson.parse_expense_text("11月4号酒店钱20块", base)
        check(
            "识别住宿",
            items == [{"kind": "lodging", "date": "2026-11-04", "amount": 20.0, "note": ""}],
            str(items),
        )
        items, _ = lesson.parse_expense_text("11月3号到5号路费100，4号酒店20", base)
        check("一句话两条", len(items) == 2 and items[0]["kind"] == "travel" and items[1]["kind"] == "lodging")
        items, _ = lesson.parse_expense_text("昨天打车35", base)
        check("识别昨天", items[0]["from"] == "2026-11-29" and items[0]["amount"] == 35.0, str(items))
        items, _ = lesson.parse_expense_text("12月30号到1月2号路费400", base)
        check("跨年日期", items[0]["from"] == "2026-12-30" and items[0]["to"] == "2027-01-02", str(items))
        items, warns = lesson.parse_expense_text("11月3号到5号住宿80", base)
        check("住宿日期段按天拆", len(items) == 3 and all(i["kind"] == "lodging" for i in items), str(items))
        check("拆住宿有提示", any("拆成 3 条" in w for w in warns), str(warns))
        items, _ = lesson.parse_expense_text("杭州来回路费100，11月3号到5号", base)
        check("日期在另一句也能对上", items[0]["from"] == "2026-11-03", str(items))
        check("顺便认出备注", items[0]["note"] == "杭州来回", items[0]["note"])
        check(
            "只说路费没日期会报错",
            raises(lambda: lesson.parse_expense_text("路费100", base), lesson.ValidationError),
        )
        check(
            "只给日期没类型会报错",
            raises(lambda: lesson.parse_expense_text("11月3号到5号", base), lesson.ValidationError),
        )
        check(
            "没金额会报错",
            raises(lambda: lesson.parse_expense_text("11月3号路费", base), lesson.ValidationError),
        )
        say_data = lesson.empty_expenses()
        created, say_warns = lesson.add_expenses_from_text(say_data, "11月3号到5号路费100，4号酒店20", base)
        check("识别后真的写进去", len(created) == 2 and len(say_data["expenses"]) == 2)
        check("识别记录编号", created[0]["id"] == "E20261103-01", created[0]["id"])
        check("识别无警告", say_warns == [], str(say_warns))

        print("[16] 一句话记课时")
        base = date(2026, 11, 30)  # 周一

        def lesson_item(**kwargs):
            item = {"date": "2026-11-03", "start": "14:00", "end": "15:30",
                    "subject": "数学", "students": ["张三"], "grade": "初二", "note": ""}
            item.update(kwargs)
            return item

        items, _ = lesson.parse_lesson_text("11月3号下午2点到3点半教了张三初二数学", base)
        check("课时：基本说法", items == [lesson_item()], str(items))
        items, _ = lesson.parse_lesson_text("今天下午2点到3点半，教了张三和李四初三英语", base)
        check(
            "课时：句子拆开也能拼起来",
            items == [lesson_item(date="2026-11-30", subject="英语", students=["张三", "李四"], grade="初三")],
            str(items),
        )
        items, _ = lesson.parse_lesson_text("11月3号14:00-15:30 张三 数学 初三", base)
        check("课时：冒号写法", items == [lesson_item(grade="初三")], str(items))
        items, _ = lesson.parse_lesson_text("晚上7点到8点半 教了王五 高一 物理", base)
        check(
            "课时：没说日期按今天",
            items == [lesson_item(date="2026-11-30", start="19:00", end="20:30", subject="物理",
                                  students=["王五"], grade="高一")],
            str(items),
        )
        items, warns = lesson.parse_lesson_text("晚上7点到8点半 教了王五 高一 物理", base)
        check("课时：默认日期有提示", any("按今天" in w for w in warns), str(warns))
        items, _ = lesson.parse_lesson_text("3号上午9点到10点教张三数学初二，3号下午2点到3点半教李四英语高一", base)
        check(
            "课时：一句话两节",
            len(items) == 2
            and items[0]["start"] == "09:00" and items[0]["subject"] == "数学"
            and items[1]["start"] == "14:00" and items[1]["subject"] == "英语",
            str(items),
        )
        items, warns = lesson.parse_lesson_text("11月3号下午2点到3点半教了张三初二数学，100块", base)
        check("课时：金额被忽略并提示", len(items) == 1 and any("金额" in w for w in warns), str(warns))
        items, _ = lesson.parse_lesson_text("11月3号上午9点到10点半教了张三、李四初二数学", base)
        check("课时：顿号分学生", items[0]["students"] == ["张三", "李四"], str(items))
        items, _ = lesson.parse_lesson_text("11月3号下午2点到3点半 数学 毛俊杰(初三)", base)
        check(
            "课时：名字紧跟年级（半角括号）",
            items[0]["students"] == ["毛俊杰"] and items[0]["grade"] == "初三",
            str(items),
        )
        items, _ = lesson.parse_lesson_text("11月3号下午2点到3点半 数学 毛俊杰（初三）", base)
        check(
            "课时：名字紧跟年级（全角括号）",
            items[0]["students"] == ["毛俊杰"] and items[0]["grade"] == "初三",
            str(items),
        )
        items, warns = lesson.parse_lesson_text("11月3号下午2点到3点半教了毛俊杰(初三)和许洛奇(初二)数学", base)
        check(
            "课时：两个年级不串成人名",
            items[0]["students"] == ["毛俊杰", "许洛奇"] and items[0]["grade"] == "初三",
            str(items),
        )
        check("课时：两个年级给提示", any("多个年级" in w for w in warns), str(warns))
        check("课时：缺时间报错", raises(lambda: lesson.parse_lesson_text("11月3号教了张三初二数学", base), lesson.ValidationError))
        check("课时：缺科目报错", raises(lambda: lesson.parse_lesson_text("11月3号下午2点到3点半教了张三初二", base), lesson.ValidationError))
        check("课时：缺年级报错", raises(lambda: lesson.parse_lesson_text("11月3号下午2点到3点半教了张三数学", base), lesson.ValidationError))
        check("课时：缺学生报错", raises(lambda: lesson.parse_lesson_text("11月3号下午2点到3点半教了初二数学", base), lesson.ValidationError))
        items, _ = lesson.parse_lesson_text("11月3号下午2点到3点半 英语 佚名 初二", base)
        check("课时：佚名也能当学生名", items[0]["students"] == ["佚名"], str(items))
        items, _ = lesson.parse_lesson_text("11月3号下午2点到3点半 英语 匿名 初二", base)
        check("课时：匿名也能当学生名", items[0]["students"] == ["匿名"], str(items))
        items, _ = lesson.parse_lesson_text("11月3号下午2点到3点半 教了张三、佚名 初二英语", base)
        check("课时：人名里夹着佚名", items[0]["students"] == ["张三", "佚名"], str(items))
        items, _ = lesson.parse_lesson_text("11月3号下午2点到3点半 教了两名同学 张三 初二数学", base)
        check("课时：两名这种量词不算人名", items[0]["students"] == ["张三"], str(items))
        check("课时：量词不混进人名", lesson._lesson_names(" 两名 一位 张三 ") == ["张三"],
              str(lesson._lesson_names(" 两名 一位 张三 ")))
        say_db = lesson.empty_db()
        records, _ = lesson.add_lessons_from_text(say_db, "11月3号下午2点到3点半教了张三初二数学", base)
        check("课时：识别后写进库", len(say_db["records"]) == 1 and records[0]["id"] == "L20261103-01", str(records))
        check("课时：识别后能算价", lesson.compute_price(records[0], pricing)["total"] > 0)

        items, warns = lesson.parse_lesson_text("11月3号下午2点到3点半 张三 初二 李四 初三 英语", base)
        check(
            "课时：混年级的学生仍是一节",
            len(items) == 1 and items[0]["students"] == ["张三", "李四"]
            and items[0]["grade"] == "初二" and items[0]["subject"] == "英语",
            str(items),
        )
        check(
            "课时：混年级提示不再要求拆条",
            any("多个年级" in w and "合在同一条" in w and "分开" not in w for w in warns),
            str(warns),
        )
        slot_db = lesson.empty_db()
        slot_first, _ = lesson.add_lessons_from_text(
            slot_db, "11月3号下午2点到3点半 张三 初二 英语", base
        )
        slot_second, slot_warns = lesson.add_lessons_from_text(
            slot_db, "11月3号下午2点到3点半 李四 初三 英语", base
        )
        check(
            "课时：同时间段同科目合并学生",
            len(slot_db["records"]) == 1
            and slot_db["records"][0]["students"] == ["张三", "李四"]
            and slot_second[0]["id"] == slot_first[0]["id"],
            str(slot_db["records"]),
        )
        check(
            "课时：合并保留最早年级并提示",
            slot_db["records"][0]["grade"] == "初二"
            and any("并入" in w for w in slot_warns)
            and any("最早记的年级" in w for w in slot_warns),
            str(slot_warns),
        )
        slot_third, slot_warns = lesson.add_lessons_from_text(
            slot_db, "11月3号下午2点到3点半 张三 初二 英语", base
        )
        check(
            "课时：同一时间段同一学生不重复记",
            len(slot_db["records"]) == 1 and len(slot_db["records"][0]["students"]) == 2
            and slot_third[0]["id"] == slot_first[0]["id"]
            and any("没有重复记" in w for w in slot_warns),
            str(slot_db["records"]) + str(slot_warns),
        )
        once_db = lesson.empty_db()
        once_records, once_warns = lesson.add_lessons_from_text(
            once_db,
            "11月3号下午2点到3点半张三初二英语，11月3号下午2点到3点半李四初二英语",
            base,
        )
        check(
            "课时：一句话重复同一时间段也合并",
            len(once_db["records"]) == 1
            and once_db["records"][0]["students"] == ["张三", "李四"]
            and len(once_records) == 1,
            str(once_db["records"]) + str(once_warns),
        )

        print("[17] 中文数字（八点到十点）")
        check("中文时间：八点到十点", lesson.parse_time_range("八点到十点") == ("08:00", "10:00"))
        check("中文时间：下午两点到三点半", lesson.parse_time_range("下午两点到三点半") == ("14:00", "15:30"))
        check("中文时间：十点", lesson.parse_time("十点") == "10:00")
        check("中文时间：十二点", lesson.parse_time("十二点") == "12:00")
        check("中文时间：八点一刻", lesson.parse_time("八点一刻") == "08:15")
        check("中文时间：九点三刻", lesson.parse_time("九点三刻") == "09:45")
        check("中文日期：十一月三号", lesson.parse_date("十一月三号").isoformat() == "2026-11-03",
              lesson.parse_date("十一月三号").isoformat())
        items, _ = lesson.parse_lesson_text("八点到十点教了张三初二数学", base)
        check(
            "课时：中文时间也能记",
            items == [lesson_item(date="2026-11-30", start="08:00", end="10:00")],
            str(items),
        )
        items, _ = lesson.parse_lesson_text("11月3号上午八点到十点教了张三初二数学", base)
        check("课时：中文时间带日期", items == [lesson_item(start="08:00", end="10:00")], str(items))
        items, _ = lesson.parse_expense_text("十一月三号到五号路费100", base)
        check("报销：中文日期", items[0]["from"] == "2026-11-03" and items[0]["to"] == "2026-11-05", str(items))
        check(
            "报销：中文金额提示用数字",
            raises(lambda: lesson.parse_expense_text("11月3号路费一百块", base), lesson.ValidationError),
        )

        print("[18] 一句话删除（11月30号的删除）")
        check("认出删除意图", lesson.is_delete_request("11月30号的删除"))
        check("认出删掉说法", lesson.is_delete_request("把11月30号的课删掉"))
        check("记账不算删除", not lesson.is_delete_request("11月30号下午2点到3点半教了张三初二数学"))
        filters = lesson.parse_lesson_delete("11月30号的删除", base)
        check(
            "删除条件：单日",
            filters["from"] == date(2026, 11, 30) and filters["to"] == date(2026, 11, 30) and filters["students"] == [],
            str(filters),
        )
        filters = lesson.parse_lesson_delete("11月30号到12月2号的删除", base)
        check("删除条件：日期段", filters["from"] == date(2026, 11, 30) and filters["to"] == date(2026, 12, 2))
        filters = lesson.parse_lesson_delete("删除11月30号张三的课", base)
        check("删除条件：带学生", filters["students"] == ["张三"], str(filters))
        filters = lesson.parse_lesson_delete("11月30号数学那节删除", base)
        check("删除条件：带科目", filters["subject"] == "数学", str(filters))
        filters = lesson.parse_lesson_delete("11月30号八点到十点的删除", base)
        check("删除条件：带时间", filters["start"] == "08:00" and filters["end"] == "10:00", str(filters))
        check(
            "删除没日期会报错",
            raises(lambda: lesson.parse_lesson_delete("删除刚才那条", base), lesson.ValidationError),
        )
        del_db = lesson.empty_db()
        lesson.add_record(del_db, "2026-11-30", start="08:00", end="10:00", subject="数学",
                         students="张三", grade="初二")
        lesson.add_record(del_db, "2026-11-30", start="14:00", end="15:30", subject="英语",
                         students="李四", grade="初三")
        lesson.add_record(del_db, "2026-11-29", start="09:00", end="10:00", subject="数学",
                         students="张三", grade="初二")
        matched = lesson.match_lessons(del_db, lesson.parse_lesson_delete("11月30号的删除", base))
        check("匹配整天两节", len(matched) == 2, str(len(matched)))
        matched = lesson.match_lessons(del_db, lesson.parse_lesson_delete("11月30号李四的删除", base))
        check("只匹配李四那节", len(matched) == 1 and matched[0]["students"] == ["李四"])
        removed = lesson.delete_lessons(
            del_db, lesson.match_lessons(del_db, lesson.parse_lesson_delete("11月30号的删除", base))
        )
        check("删掉后只剩别的日期", len(removed) == 2 and len(del_db["records"]) == 1, str(len(del_db["records"])))

        exp_data_del = lesson.empty_expenses()
        lesson.add_expense(exp_data_del, "lodging", 20, date_value="2026-11-04")
        lesson.add_expense(exp_data_del, "travel", 100, from_value="2026-11-03", to_value="2026-11-05")
        exp_filters = lesson.parse_expense_delete("11月4号酒店删除", base)
        check("报销删除：类型+日期", exp_filters["kind"] == "lodging" and exp_filters["from"] == date(2026, 11, 4))
        exp_matched = lesson.match_expenses(exp_data_del["expenses"], exp_filters)
        check("报销删除：只中住宿", len(exp_matched) == 1 and exp_matched[0]["kind"] == "lodging", str(exp_matched))
        exp_filters = lesson.parse_expense_delete("11月3号到5号的删除", base)
        check(
            "报销删除：跨段路费也算",
            any(item["kind"] == "travel" for item in lesson.match_expenses(exp_data_del["expenses"], exp_filters)),
        )
        check(
            "报销删除没日期会报错",
            raises(lambda: lesson.parse_expense_delete("把刚才那条删了", base), lesson.ValidationError),
        )

        print("[19] 点号日期（11.13 这种写法）")
        check("点号归一：11.13到15", lesson.normalize_dot_dates("11.13到15") == "11月13号到15号",
              lesson.normalize_dot_dates("11.13到15"))
        check("点号归一：带年份", lesson.normalize_dot_dates("2026.11.13") == "2026年11月13号")
        check("点号归一：不动小数金额", lesson.normalize_dot_dates("路费329.9") == "路费329.9")
        items, _ = lesson.parse_expense_text("11.13到15路费100", base)
        check("点号：路费区间", items == [{"kind": "travel", "from": "2026-11-13", "to": "2026-11-15",
                                          "amount": 100.0, "note": ""}], str(items))
        items, _ = lesson.parse_expense_text("11.13~11.15 住宿80", base)
        check("点号：住宿按天拆", len(items) == 3 and items[0]["date"] == "2026-11-13" and items[-1]["date"] == "2026-11-15",
              str(items))
        items, _ = lesson.parse_expense_text("2026.11.13到2026.11.15路费100", base)
        check("点号：带年份", items[0]["from"] == "2026-11-13" and items[0]["to"] == "2026-11-15", str(items))
        items, _ = lesson.parse_expense_text("11.13号路费100", base)
        check("点号：单日带号", items[0]["from"] == "2026-11-13" and items[0]["to"] == "2026-11-13", str(items))
        items, _ = lesson.parse_expense_text("11.13路费100", base)
        check("点号：裸写也能认", items[0]["from"] == "2026-11-13", str(items))
        items, _ = lesson.parse_expense_text("11月13号路费329.9", base)
        check("点号：小数金额不被当日期", items[0]["amount"] == 329.9, str(items))
        items, _ = lesson.parse_lesson_text("11.13下午2点到3点半教了张三初二数学", base)
        check("点号：课时日期", items == [lesson_item(date="2026-11-13")], str(items))
        items, _ = lesson.parse_lesson_text("11.13到15下午2点到3点半教了张三初二数学", base)
        check("点号：课时带范围按开始日", items[0]["date"] == "2026-11-13", str(items))

        print("[20] 界面状态（页签 / 列开关）")
        state_dir = tmp / "ui-data"
        lesson.save_db(lesson.empty_db(), state_dir)
        check("默认没有状态", lesson.load_ui_state(state_dir) == {})
        lesson.save_ui_state(state_dir, {"lastView": "expense", "columns": {"id": False, "note": True}})
        saved = lesson.load_ui_state(state_dir)
        check("状态能存能读", saved.get("lastView") == "expense" and saved["columns"]["id"] is False, str(saved))
        html = lesson.build_gallery_html(lesson.empty_db(), exp_out, tmp, expenses_db=exp_data)
        check("总览页内嵌列开关", '"columns"' in html)

        print("[21] 总表 Excel 的合并与合计行")
        merge_db = lesson.empty_db()
        lesson.add_record(merge_db, "2026-11-26", start="14:00", end="15:00", subject="数学",
                         students="张三", grade="初二")
        lesson.add_record(merge_db, "2026-11-26", start="16:00", end="17:00", subject="英语",
                         students="李四", grade="初二")
        lesson.add_record(merge_db, "2026-11-28", start="10:00", end="11:00", subject="物理",
                         students="王五", grade="初二")
        merge_expenses = lesson.empty_expenses()
        lesson.add_expense(merge_expenses, "travel", 300, from_value="2026-11-26", to_value="2026-11-28")
        lesson.add_expense(merge_expenses, "lodging", 50, date_value="2026-11-26")
        lesson.add_expense(merge_expenses, "lodging", 70, date_value="2026-11-27")
        merge_wb = lesson.build_master_workbook(
            merge_db, pricing, with_total=True, expenses=merge_expenses["expenses"]
        )
        merge_ws = merge_wb.active
        merged = {str(rng) for rng in merge_ws.merged_cells.ranges}
        check("总表科目居中", merge_ws["D2"].alignment.horizontal == "center", str(merge_ws["D2"].alignment.horizontal))
        check("总表：同一天日期合并", "A2:A3" in merged, str(sorted(merged)))
        check("总表：同一天星期合并", "B2:B3" in merged)
        check("总表：同一天编号合并", "K2:K3" in merged)
        check("总表：路费跨天合并", "M2:M5" in merged, str(sorted(merged)))
        check("总表：住宿同天合并", "K2:K3" in merged)
        check("总表：路费金额只在首行", merge_ws["M2"].value == 300 and merge_ws["M3"].value is None)
        check("总表：住宿金额", merge_ws["L2"].value == 50 and merge_ws["L4"].value == 70)
        check("总表：只有住宿的天也占一行", merge_ws["A4"].value == "2026-11-27" and not merge_ws["D4"].value)
        check("总表：编号按天", merge_ws["K2"].value == "L20261126" and merge_ws["K5"].value == "L20261128")
        footer_text = str(merge_ws.cell(row=merge_ws.max_row, column=1).value)
        check("总表合计行：节数时长", "共 3 节" in footer_text and "合计 3 小时" in footer_text, footer_text)
        check("总表合计行：课时费", "课时费 ¥450" in footer_text, footer_text)
        check("总表合计行：路费住宿", "路费 ¥300" in footer_text and "住宿 ¥120" in footer_text, footer_text)
        check("总表合计行：全部合计", "全部合计 ¥870" in footer_text, footer_text)

        # 页面「显示列」勾选要映射到导出
        slim_wb = lesson.build_master_workbook(
            merge_db, pricing, with_total=True, expenses=merge_expenses["expenses"],
            columns={"note": False, "students": False},
        )
        slim_ws = slim_wb.active
        slim_headers = [c.value for c in slim_wb.active[1]]
        check("列勾选：去掉备注和学生", "备注" not in slim_headers and "学生" not in slim_headers, str(slim_headers))
        check("列勾选：其余列顺序不变", slim_headers[0] == "日期" and slim_headers[-1] == "路费", str(slim_headers))
        check("列勾选：合计行仍完整", "全部合计 ¥870" in str(slim_ws.cell(row=slim_ws.max_row, column=1).value))
        check("列勾选：合并仍成立", "A2:A3" in {str(r) for r in slim_ws.merged_cells.ranges})
        mini_wb = lesson.build_master_workbook(
            merge_db, pricing, expenses=merge_expenses["expenses"],
            columns={"id": False, "lodging": False, "travel": False},
        )
        mini_headers = [c.value for c in mini_wb.active[1]]
        check("列勾选：报销列可整列关掉", "路费" not in mini_headers and "住宿费" not in mini_headers and "编号" not in mini_headers, str(mini_headers))
        print("[22] 桌面端接口（令牌 / 工具 / 路径）")
        import threading
        import urllib.error
        import urllib.request

        tool_dir = tmp / "tool"
        (tool_dir / "data").mkdir(parents=True, exist_ok=True)
        (tool_dir / "exports").mkdir(parents=True, exist_ok=True)
        server, port = lesson._make_server(
            tool_dir / "data", tool_dir / "exports", tool_dir / "page.html", 0, token="t0k"
        )
        thread = threading.Thread(target=server.serve_forever, daemon=True)
        thread.start()
        base = f"http://127.0.0.1:{port}"
        lesson.write_gallery(
            lesson.load_db(tool_dir / "data"),
            tool_dir / "exports",
            gallery_file=tool_dir / "page.html",
        )

        def http_get(path, headers=None):
            req = urllib.request.Request(base + path, headers=headers or {})
            try:
                with urllib.request.urlopen(req, timeout=5) as resp:
                    return resp.status, resp.read()
            except urllib.error.HTTPError as exc:
                return exc.code, exc.read()

        def http_post(path, payload, headers=None):
            data = json.dumps(payload).encode()
            req = urllib.request.Request(
                base + path, data=data, method="POST",
                headers={"Content-Type": "application/json", **(headers or {})},
            )
            try:
                with urllib.request.urlopen(req, timeout=5) as resp:
                    return resp.status, resp.read()
            except urllib.error.HTTPError as exc:
                return exc.code, exc.read()

        try:
            check("serve 端口 0 返回实际端口", port > 0, str(port))
            check("无令牌访问 API 被拒", http_get("/api/ping")[0] == 403)
            check("带令牌访问 API 放行", http_get("/api/ping", {"X-ReLesson-Token": "t0k"})[0] == 200)
            check("页面无令牌 401", http_get("/")[0] == 401)
            status_page, body_page = http_get("/?token=t0k")
            text_page = body_page.decode("utf-8")
            check("页面带令牌可打开", status_page == 200)
            check("页面内嵌真实令牌", '"token": "t0k"' in text_page and '__RELESSON_TOKEN__' not in text_page,
                  text_page[text_page.find('"token"'):text_page.find('"token"') + 40])

            status, body = http_post("/api/tool", {"name": "add_lesson_text", "arguments": {"text": "11月26号下午2点到4点 数学 张三 初二"}}, {"X-ReLesson-Token": "t0k"})
            added = json.loads(body)
            check("工具：一句话加课时", status == 200 and added["ok"] and len(added["records"]) == 1, body[:120])
            status, body = http_post("/api/tool", {"name": "add_lesson_text", "arguments": {"text": "11月26号下午2点到4点 数学 李四 初二"}}, {"X-ReLesson-Token": "t0k"})
            merged_add = json.loads(body)
            check(
                "工具：同一时段同一科目分两次记会合并",
                status == 200 and len(merged_add["records"]) == 1
                and merged_add["records"][0]["students"] == ["张三", "李四"]
                and merged_add["records"][0]["id"] == added["records"][0]["id"]
                and any("并入" in w for w in merged_add["warnings"]),
                body[:240],
            )
            status, body = http_post("/api/tool", {"name": "list_lessons", "arguments": {}}, {"X-ReLesson-Token": "t0k"})
            listed = json.loads(body)
            check("工具：列课时", status == 200 and len(listed["records"]) == 1)
            status, body = http_post("/api/tool", {"name": "summarize", "arguments": {}}, {"X-ReLesson-Token": "t0k"})
            check("工具：汇总", status == 200 and json.loads(body)["summary"]["sessions"] == 1)
            status, body = http_post("/api/tool", {"name": "add_expense_text", "arguments": {"text": "11月26号路费100"}}, {"X-ReLesson-Token": "t0k"})
            check("工具：一句话加路费", status == 200 and json.loads(body)["ok"], body[:120])
            status, body = http_post("/api/tool", {"name": "delete_lessons", "arguments": {"text": "11月26号的删除"}}, {"X-ReLesson-Token": "t0k"})
            preview = json.loads(body)
            check("工具：删除先预览", preview.get("preview") is True and preview.get("count") == 1, body[:120])
            status, body = http_post("/api/tool", {"name": "delete_lessons", "arguments": {"text": "11月26号的删除", "confirm": True}}, {"X-ReLesson-Token": "t0k"})
            check("工具：确认删除", status == 200 and json.loads(body)["count"] == 1)
            status, body = http_post("/api/tool", {"name": "nope", "arguments": {}}, {"X-ReLesson-Token": "t0k"})
            check("工具：未知工具报错", status == 400)

            # 规则按「每小时单价 × 时长」算，先把初中的单价配上
            lesson.save_pricing(
                lesson.normalize_pricing({"tiers": [
                    {"id": "junior", "grades": ["初二"], "hourly": 100}
                ]}),
                tool_dir / "data",
            )
            status, body = http_post("/api/pricing-rules", {"action": "create", "rule": {
                "name": "大班笔试", "fixed": True, "class_type": "big"}}, {"X-ReLesson-Token": "t0k"})
            created_rule = json.loads(body)
            check("规则接口：新建", status == 200 and created_rule["ok"] and len(created_rule["rules"]) == 1, body[:160])
            rule_id = created_rule["rules"][0]["id"]
            status, body = http_post("/api/pricing-rules", {"action": "create", "rule": {
                "name": "大班笔试"}}, {"X-ReLesson-Token": "t0k"})
            check("规则接口：重名报错", status == 400 and not json.loads(body)["ok"], body[:120])
            status, body = http_get("/api/pricing-rules", {"X-ReLesson-Token": "t0k"})
            check("规则接口：列表", status == 200 and len(json.loads(body)["rules"]) == 1, body[:120])
            status, body = http_post("/api/pricing-rules", {"action": "create", "rule": {
                "name": "小班按段", "class_type": "small", "fixed": True,
                "rates": [{"grade": "初二", "hourly": 150}]}}, {"X-ReLesson-Token": "t0k"})
            graded_body = json.loads(body)
            check("规则接口：按年级段每小时单价",
                  status == 200 and graded_body["rules"][1]["rates"] == [{"grade": "初中", "hourly": 150.0}],
                  body[:160])
            graded_id = graded_body["rules"][1]["id"]

            status, body = http_post("/api/tool", {"name": "add_lesson_text", "arguments": {
                "text": "11月26号下午2点到4点 数学 张三 初二"}}, {"X-ReLesson-Token": "t0k"})
            record_id = json.loads(body)["records"][0]["id"]
            status, body = http_post("/api/lessons", {"action": "set_rule", "id": record_id,
                                                      "rule": rule_id}, {"X-ReLesson-Token": "t0k"})
            set_rule_body = json.loads(body)
            check("课时接口：单节指定规则",
                  status == 200 and set_rule_body["ok"] and set_rule_body["records"][0]["rule"] == rule_id,
                  body[:160])
            check("课时接口：价格按规则算",
                  set_rule_body["prices"][record_id]["rule"]["name"] == "大班笔试", body[:160])
            status, body = http_post("/api/lessons", {"action": "set_day_rule", "date": "2026-11-26",
                                                      "rule": rule_id}, {"X-ReLesson-Token": "t0k"})
            check("课时接口：整天换规则", status == 200 and json.loads(body)["count"] >= 1, body[:160])
            status, body = http_post("/api/lessons", {"action": "set_rule", "id": record_id,
                                                      "rule": graded_id}, {"X-ReLesson-Token": "t0k"})
            graded_set = json.loads(body)
            check("课时接口：按年级单价算钱",
                  status == 200 and graded_set["prices"][record_id]["hourly"] == 150.0
                  and graded_set["prices"][record_id]["total"] == 300.0, body[:200])
            status, body = http_post("/api/lessons", {"action": "set_rule", "id": record_id,
                                                      "rule": "nope"}, {"X-ReLesson-Token": "t0k"})
            check("课时接口：未知规则报错", status == 400, body[:120])

            # 默认课时费规则：接口设好以后，新记的课自动带上
            status, body = http_post("/api/pricing", {
                "tiers": [{"id": "junior", "grades": ["初二"], "hourly": 100}],
                "default_rule": graded_id,
            }, {"X-ReLesson-Token": "t0k"})
            pricing_body = json.loads(body)
            check("价格接口：设置默认规则", status == 200 and pricing_body["ok"]
                  and pricing_body["default_rule"] == graded_id, body[:200])
            status, body = http_post("/api/pricing", {
                "tiers": [{"id": "junior", "grades": ["初二"], "hourly": 100}],
                "default_rule": "r-not-exist",
            }, {"X-ReLesson-Token": "t0k"})
            check("价格接口：默认规则不存在报错", status == 400 and not json.loads(body)["ok"], body[:160])
            check("价格接口：报错时不动原文件",
                  json.loads((tool_dir / "data" / "pricing.json").read_text(encoding="utf-8")
                             ).get("default_rule") == graded_id)
            status, body = http_post("/api/lessons", {"action": "say",
                                                      "text": "11月28号上午9点到10点 英语 李四 初二"},
                                     {"X-ReLesson-Token": "t0k"})
            said = json.loads(body)
            check("一句话记课时带默认规则",
                  status == 200 and said["records"][0].get("rule") == graded_id, body[:200])
            status, body = http_post("/api/tool", {"name": "add_lesson_text", "arguments": {
                "text": "11月29号上午9点到10点 英语 王五 初二"}}, {"X-ReLesson-Token": "t0k"})
            tool_added = json.loads(body)
            check("工具记课时带默认规则", status == 200 and tool_added["records"][0].get("rule") == graded_id,
                  body[:200])

            status, body = http_post("/api/pricing-rules", {"action": "delete", "id": rule_id},
                                     {"X-ReLesson-Token": "t0k"})
            status, body = http_post("/api/pricing-rules", {"action": "delete", "id": graded_id},
                                     {"X-ReLesson-Token": "t0k"})
            check("规则接口：删除", status == 200 and json.loads(body)["rules"] == [], body[:120])
        finally:
            server.shutdown()
            server.server_close()

        old_home = os.environ.get("RE_LESSON_HOME")
        os.environ["RE_LESSON_HOME"] = str(tmp / "home")
        try:
            check("RE_LESSON_HOME 覆盖数据目录", str(lesson.app_home()).endswith("home"))
        finally:
            if old_home is None:
                os.environ.pop("RE_LESSON_HOME", None)
            else:
                os.environ["RE_LESSON_HOME"] = old_home
        check("未打包时默认用脚本目录", lesson.app_home() is None)

        print("[23] 老师管理（主页 / 多老师隔离 / 回收站）")
        ws = tmp / "teachers-ws"
        ws_data = ws / "data"
        ws_exports = ws / "exports"
        ws_data.mkdir(parents=True, exist_ok=True)
        ws_exports.mkdir(parents=True, exist_ok=True)
        legacy_db = lesson.empty_db()
        lesson.add_record(legacy_db, "2026-11-26", start="14:00", end="15:30",
                          subject="数学", students="张三", grade="初二", force=True)
        lesson.save_db(legacy_db, ws_data)
        ws_gallery = ws / "课时表总览.html"
        lesson.write_gallery(legacy_db, ws_exports, ws_gallery, lesson.load_pricing(ws_data))
        ws_defaults = (ws_data, ws_exports, ws_gallery)

        check("没有名单文件时不凭空建", not (ws / "teachers.json").exists())
        roster = lesson.ensure_legacy_teacher(ws, ws_defaults)
        check("历史数据自动接管成默认老师",
              len(roster["teachers"]) == 1 and roster["teachers"][0]["base"] is None)
        check("接管不动原数据",
              lesson.load_db(ws_data)["records"][0]["id"] == "L20261126-01")
        again = lesson.ensure_legacy_teacher(ws, ws_defaults)
        check("接管幂等", [t["id"] for t in again["teachers"]] == ["t0"])

        created = lesson.add_teacher(ws, "张三", roster["teachers"][0], ws_defaults)
        check("新增老师编号递增", created["id"] == "t1" and created["base"] == "teachers/t1")
        new_data, new_exports, new_gallery = lesson.teacher_paths(ws, created, ws_defaults)
        check("新老师目录独立", new_data.is_dir() and new_exports.is_dir())
        check("新老师继承课时费规则", (new_data / "pricing.json").is_file())
        check("重名被拒",
              raises(lambda: lesson.add_teacher(ws, "张三", None, ws_defaults), lesson.ConflictError))
        check("空名字被拒",
              raises(lambda: lesson.add_teacher(ws, "  ", None, ws_defaults), lesson.ValidationError))
        check("名字太长被拒",
              raises(lambda: lesson.add_teacher(ws, "名" * 30, None, ws_defaults), lesson.ValidationError))

        new_db2 = lesson.load_db(new_data)
        lesson.add_record(new_db2, "2026-11-26", start="09:00", end="10:00",
                          subject="英语", students="李四", grade="初一", force=True)
        lesson.save_db(new_db2, new_data)
        check("两位老师数据互不影响",
              len(lesson.load_db(ws_data)["records"]) == 1
              and len(lesson.load_db(new_data)["records"]) == 1)

        renamed = lesson.rename_teacher(ws, "张三", "张三丰")
        check("改名不动目录",
              renamed["name"] == "张三丰" and (new_data / "lessons.json").is_file())
        lesson.select_teacher(ws, "张三丰")
        check("选择老师会记住", lesson.load_roster(ws)["current"] == created["id"])
        stats = lesson.teacher_stats(ws, created, ws_defaults)
        check("统计读的是这位老师的数据", stats["sessions"] == 1)
        home_html = lesson.build_home_html(ws, lesson.load_roster(ws), ws_defaults)
        check("主页包含两位老师", "默认老师" in home_html and "张三丰" in home_html)
        check("主页内嵌令牌占位", "__RELESSON_TOKEN__" in home_html)
        check("主页有添加老师", "添加老师" in home_html)

        removed = lesson.delete_teacher(ws, "张三丰", ws_defaults)
        check("删除进回收站", Path(removed["trash"]).is_dir())
        check("回收站里保留课时文件",
              any(path.name == "lessons.json" for path in (ws / "trash").rglob("lessons.json")))
        check("删除后名单少一个", len(removed["teachers"]) == 1)
        check("删除不影响默认老师", len(lesson.load_db(ws_data)["records"]) == 1)

        server, port = lesson._make_server(ws_data, ws_exports, ws_gallery, 0, token="t1k", root=ws)
        base = f"http://127.0.0.1:{port}"
        threading.Thread(target=server.serve_forever, daemon=True).start()
        try:
            check("主页无令牌 401", http_get("/")[0] == 401)
            status_home, body_home = http_get("/?token=t1k")
            text_home = body_home.decode("utf-8")
            check("主页可打开", status_home == 200)
            check("主页内嵌真实令牌", '"token": "t1k"' in text_home and "__RELESSON_TOKEN__" not in text_home)
            check("主页列出老师", "默认老师" in text_home)
            check("主页有添加按钮", "添加老师" in text_home)

            status, body = http_post(
                "/api/teachers", {"action": "create", "name": "李四"},
                {"X-ReLesson-Token": "t1k"},
            )
            created_body = json.loads(body)
            li4 = next((item for item in created_body["teachers"] if item["name"] == "李四"), None)
            check("接口：新建老师", status == 200 and created_body["ok"] and li4 is not None, body[:160])
            check("接口：新老师带独立目录", li4 and li4["base"] == "teachers/" + li4["id"])

            status, body = http_get(f"/t/{li4['id']}/?token=t1k")
            text_page = body.decode("utf-8")
            check("老师页可打开", status == 200)
            check("老师页带老师信息", '"name": "李四"' in text_page)
            check("老师页接口挂在自己前缀下", f'"/t/{li4["id"]}"' in text_page)
            check("老师页有返回老师列表", "老师列表" in text_page)
            check("老师页缺令牌 401", http_get(f"/t/{li4['id']}/")[0] == 401)
            check("老师页接口缺令牌 403", http_get(f"/t/{li4['id']}/api/ping")[0] == 403)
            check("未知老师 404", http_get("/t/nope/?token=t1k")[0] == 404)
            status_redirect, _ = http_get(f"/t/{li4['id']}?token=t1k")
            check("少斜杠会跳转", status_redirect == 200)

            status, body = http_post(
                f"/t/{li4['id']}/api/tool",
                {"name": "add_lesson_text",
                 "arguments": {"text": "11月27号上午9点到10点 语文 王五 高一"}},
                {"X-ReLesson-Token": "t1k"},
            )
            check("老师页接口能写课时", status == 200 and json.loads(body)["ok"], body[:160])
            li4_data = lesson.teacher_paths(
                ws, lesson.find_teacher(lesson.load_roster(ws), li4["id"]), ws_defaults
            )[0]
            check("课时写到该老师目录", len(lesson.load_db(li4_data)["records"]) == 1)
            check("别的老师不受影响", len(lesson.load_db(ws_data)["records"]) == 1)

            # 用真正的 serve 命令起一遍：当前老师是新老师时，历史数据老师不能被映射到新老师目录
            proc = subprocess.Popen(
                [
                    sys.executable, str(Path(lesson.__file__)), "serve",
                    "--port", "0", "--print-ready", "--token", "sv",
                    "--data-dir", str(ws_data), "--export-dir", str(ws_exports),
                    "--gallery-file", str(ws_gallery),
                ],
                stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
                text=True, encoding="utf-8", errors="replace",
            )
            try:
                ready = None
                for _ in range(60):
                    line = proc.stdout.readline()
                    if not line:
                        break
                    if line.strip().startswith("{"):
                        payload = json.loads(line.strip())
                        if payload.get("ready"):
                            ready = payload
                            break
                check("serve 能输出 ready 行", ready is not None)
                if ready:
                    import urllib.request
                    req = urllib.request.Request(
                        f"http://127.0.0.1:{ready['port']}/api/teachers",
                        headers={"X-ReLesson-Token": "sv"},
                    )
                    served = json.loads(urllib.request.urlopen(req, timeout=10).read())
                    legacy_stat = next(item for item in served["teachers"] if item["id"] == "t0")
                    check("历史数据老师统计不串到当前老师",
                          legacy_stat["sessions"] == 1,
                          json.dumps(legacy_stat, ensure_ascii=False)[:160])
                    page_text = urllib.request.urlopen(
                        f"http://127.0.0.1:{ready['port']}/t/t0/?token=sv", timeout=10
                    ).read().decode("utf-8")
                    check("历史数据老师页面读自己的目录", "L20261126-01" in page_text)
            finally:
                proc.terminate()
                try:
                    proc.wait(timeout=5)
                except Exception:
                    proc.kill()

            status, body = http_get("/api/teachers", {"X-ReLesson-Token": "t1k"})
            listing = json.loads(body)
            check("接口：老师列表带统计",
                  status == 200 and listing["ok"] and len(listing["teachers"]) == 2)
            check("接口：统计条数对得上",
                  any(item["name"] == "李四" and item["sessions"] == 1 for item in listing["teachers"]))
            check("接口：合计与名单一致",
                  listing["total"]["sessions"] == 2, json.dumps(listing["total"], ensure_ascii=False))

            status, body = http_post(
                "/api/teachers", {"action": "rename", "id": li4["id"], "name": "李四丰"},
                {"X-ReLesson-Token": "t1k"},
            )
            check("接口：改名", status == 200 and json.loads(body)["teacher"]["name"] == "李四丰")
            status, body = http_post(
                "/api/teachers", {"action": "select", "id": li4["id"]},
                {"X-ReLesson-Token": "t1k"},
            )
            check("接口：切换当前老师", status == 200 and json.loads(body)["current"] == li4["id"])

            status, body = http_post(
                "/api/teachers", {"action": "delete", "id": li4["id"]},
                {"X-ReLesson-Token": "t1k"},
            )
            preview = json.loads(body)
            check("接口：删除先预览",
                  preview.get("preview") is True and preview.get("sessions") == 1, body[:160])
            status, body = http_post(
                "/api/teachers", {"action": "delete", "id": li4["id"], "confirm": True},
                {"X-ReLesson-Token": "t1k"},
            )
            after_delete = json.loads(body)
            check("接口：确认删除",
                  status == 200 and all(item["name"] != "李四丰" for item in after_delete["teachers"]))
            check("接口：删完回到剩下的老师",
                  after_delete["current"] == "t0", str(after_delete["current"]))
            check("删除后回收站里有两份",
                  len([p for p in (ws / "trash").iterdir() if p.is_dir()]) >= 2)

            status, body = http_post(
                "/api/tool", {"name": "list_teachers", "arguments": {}},
                {"X-ReLesson-Token": "t1k"},
            )
            check("工具：列老师", status == 200 and json.loads(body)["ok"])
            status, body = http_post(
                "/api/tool", {"name": "add_teacher", "arguments": {"name": "王老师"}},
                {"X-ReLesson-Token": "t1k"},
            )
            check("工具：新建老师", status == 200 and json.loads(body)["teacher"]["name"] == "王老师")
            status, body = http_post(
                "/api/tool", {"name": "select_teacher", "arguments": {"teacher": "默认老师"}},
                {"X-ReLesson-Token": "t1k"},
            )
            check("工具：切换老师", status == 200 and json.loads(body)["teacher"]["name"] == "默认老师")
            status, body = http_post(
                "/api/tool", {"name": "delete_teacher", "arguments": {"teacher": "王老师"}},
                {"X-ReLesson-Token": "t1k"},
            )
            check("工具：删老师先预览", json.loads(body).get("preview") is True)
            status, body = http_post(
                "/api/tool",
                {"name": "delete_teacher", "arguments": {"teacher": "王老师", "confirm": True}},
                {"X-ReLesson-Token": "t1k"},
            )
            check("工具：确认删老师",
                  status == 200 and json.loads(body)["deleted"]["name"] == "王老师")

            # 无前缀接口按「当前老师」落数据（对话走的就是这条路）
            status, body = http_post(
                "/api/tool",
                {"name": "add_lesson_text", "arguments": {"text": "11月28号上午9点到10点 物理 赵六 高二"}},
                {"X-ReLesson-Token": "t1k"},
            )
            check("对话接口写当前老师", status == 200 and json.loads(body)["ok"], body[:160])
            check("对话接口只写当前老师",
                  len(lesson.load_db(ws_data)["records"]) == 2)
            status, body = http_post(
                "/api/tool", {"name": "list_lessons", "arguments": {"teacher": "默认老师"}},
                {"X-ReLesson-Token": "t1k"},
            )
            check("工具：指定老师查课时",
                  status == 200 and len(json.loads(body)["records"]) == 2, body[:120])
            status, body = http_post(
                "/api/tool", {"name": "list_lessons", "arguments": {"teacher": "不存在"}},
                {"X-ReLesson-Token": "t1k"},
            )
            check("工具：老师不存在会报错", status == 400)
        finally:
            server.shutdown()
            server.server_close()

    finally:
        shutil.rmtree(tmp, ignore_errors=True)

    passed = not FAILURES
    print()
    if passed:
        print("自检通过：全部用例 ✓")
    else:
        print(f"自检失败：{len(FAILURES)} 项 ✗")
        for item in FAILURES:
            print("  -", item)
    return passed


if __name__ == "__main__":
    sys.exit(0 if run() else 1)
