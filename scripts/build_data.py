# -*- coding: utf-8 -*-
"""
从浙江全量、贵州历史、贵州物理三张表生成 ai-web/data.js。

运行方式：
  python scripts/build_data.py

说明：
- 只保留江浙沪（上海、江苏、浙江）的本科院校。
- 专业只保留浙江考生可报考且贵州考生至少一个首选科类可报考的重叠专业。
- 如果贵州物理文件尚未提供正确版本，物理列会输出 null，页面显示为“暂无”。
"""

import glob
import json
import os
import re
import sys

import openpyxl
import xlrd


BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DATA_FILE = os.path.join(BASE_DIR, "data.js")
OUTPUT_FILE = os.environ.get("DATA_OUT", DATA_FILE)
TARGET_REGIONS = ("上海", "江苏", "浙江")
REGION_ORDER = {"上海": 0, "浙江": 1, "江苏": 2}
TYPE_ORDER = {
    "双一流": 0,
    "普通本科": 1,
    "中外合作": 2,
    "职业本科": 3,
    "民办": 4,
}

SHANGHAI_META = {
    "复旦大学": {"region": "上海", "city": "上海", "type": "双一流", "tags": "985/211"},
    "复旦大学医学院": {"region": "上海", "city": "上海", "type": "双一流", "tags": "985/211"},
    "上海交通大学": {"region": "上海", "city": "上海", "type": "双一流", "tags": "985/211"},
    "上海交通大学医学院": {"region": "上海", "city": "上海", "type": "双一流", "tags": "985/211"},
    "同济大学": {"region": "上海", "city": "上海", "type": "双一流", "tags": "985/211"},
    "华东师范大学": {"region": "上海", "city": "上海", "type": "双一流", "tags": "985/211"},
    "华东理工大学": {"region": "上海", "city": "上海", "type": "双一流", "tags": "211"},
    "华东政法大学": {"region": "上海", "city": "上海", "type": "普通本科", "tags": ""},
    "东华大学": {"region": "上海", "city": "上海", "type": "双一流", "tags": "211"},
    "上海财经大学": {"region": "上海", "city": "上海", "type": "双一流", "tags": "211"},
    "上海外国语大学": {"region": "上海", "city": "上海", "type": "双一流", "tags": "211"},
    "上海大学": {"region": "上海", "city": "上海", "type": "双一流", "tags": "211"},
    "上海科技大学": {"region": "上海", "city": "上海", "type": "双一流", "tags": "双一流"},
    "上海纽约大学": {"region": "上海", "city": "上海", "type": "中外合作", "tags": "中外合作"},
    "上海中医药大学": {"region": "上海", "city": "上海", "type": "双一流", "tags": "双一流"},
    "上海音乐学院": {"region": "上海", "city": "上海", "type": "双一流", "tags": "双一流"},
    "上海体育大学": {"region": "上海", "city": "上海", "type": "双一流", "tags": "双一流"},
    "海军军医大学": {"region": "上海", "city": "上海", "type": "双一流", "tags": "211/双一流"},
    "上海师范大学": {"region": "上海", "city": "上海", "type": "普通本科", "tags": ""},
    "上海理工大学": {"region": "上海", "city": "上海", "type": "普通本科", "tags": ""},
    "上海海事大学": {"region": "上海", "city": "上海", "type": "普通本科", "tags": ""},
    "上海海洋大学": {"region": "上海", "city": "上海", "type": "双一流", "tags": "双一流"},
    "上海电力大学": {"region": "上海", "city": "上海", "type": "普通本科", "tags": ""},
    "上海应用技术大学": {"region": "上海", "city": "上海", "type": "普通本科", "tags": ""},
    "上海工程技术大学": {"region": "上海", "city": "上海", "type": "普通本科", "tags": ""},
    "上海立信会计金融学院": {"region": "上海", "city": "上海", "type": "普通本科", "tags": ""},
    "上海对外经贸大学": {"region": "上海", "city": "上海", "type": "普通本科", "tags": ""},
    "上海戏剧学院": {"region": "上海", "city": "上海", "type": "普通本科", "tags": ""},
    "上海视觉艺术学院": {"region": "上海", "city": "上海", "type": "民办", "tags": "民办"},
    "上海健康医学院": {"region": "上海", "city": "上海", "type": "普通本科", "tags": ""},
    "上海第二工业大学": {"region": "上海", "city": "上海", "type": "普通本科", "tags": ""},
    "上海电机学院": {"region": "上海", "city": "上海", "type": "普通本科", "tags": ""},
    "上海政法学院": {"region": "上海", "city": "上海", "type": "普通本科", "tags": ""},
    "上海公安学院": {"region": "上海", "city": "上海", "type": "普通本科", "tags": ""},
    "上海海关学院": {"region": "上海", "city": "上海", "type": "普通本科", "tags": ""},
    "上海商学院": {"region": "上海", "city": "上海", "type": "普通本科", "tags": ""},
    "上海建桥学院": {"region": "上海", "city": "上海", "type": "民办", "tags": "民办"},
    "上海杉达学院": {"region": "上海", "city": "上海", "type": "民办", "tags": "民办"},
    "上海兴伟学院": {"region": "上海", "city": "上海", "type": "民办", "tags": "民办"},
    "上海立达学院": {"region": "上海", "city": "上海", "type": "民办", "tags": "民办"},
    "上海中侨职业技术大学": {"region": "上海", "city": "上海", "type": "职业本科", "tags": "民办/职业本科"},
    "上海外国语大学贤达经济人文学院": {"region": "上海", "city": "上海", "type": "民办", "tags": "民办"},
    "上海师范大学天华学院": {"region": "上海", "city": "上海", "type": "民办", "tags": "民办"},
}


def fullwidth_to_halfwidth(text):
    result = []
    for ch in text:
        code = ord(ch)
        if code == 0x3000:
            code = 32
        elif 0xFF01 <= code <= 0xFF5E:
            code -= 0xFEE0
        result.append(chr(code))
    return "".join(result)


def norm_name(name):
    if not name:
        return ""
    text = fullwidth_to_halfwidth(str(name))
    text = re.sub(r"\s+", "", text)
    text = text.replace("（", "(").replace("）", ")")
    return text


def strip_parens(name):
    text = norm_name(name)
    return re.sub(r"\([^()]*\)", "", text)


def major_key(name):
    return strip_parens(name)


def as_int(value):
    if value is None or value == "":
        return None
    try:
        return int(float(value))
    except (TypeError, ValueError):
        return None


def load_school_meta(data_file):
    text = open(data_file, encoding="utf-8").read()
    pattern = re.compile(
        r"\{ name: '([^']+)', region: '([^']+)', city: '([^']+)', type: '([^']+)', "
        r"tags: '([^']*)'"
    )
    meta = {}
    for match in pattern.finditer(text):
        name, region, city, school_type, tags = match.groups()
        if region in TARGET_REGIONS:
            meta[name] = {
                "name": name,
                "region": region,
                "city": city,
                "type": school_type,
                "tags": tags,
            }

    marker = "const SCHOOLS = "
    start = text.find(marker)
    if start >= 0:
        payload = text[start + len(marker):]
        payload = payload.rstrip().rstrip(";").strip()
        try:
            schools = json.loads(payload)
        except json.JSONDecodeError:
            schools = []
        for item in schools:
            region = item.get("region")
            if region in TARGET_REGIONS:
                name = item.get("name")
                meta[name] = {
                    "name": name,
                    "region": region,
                    "city": item.get("city", ""),
                    "type": item.get("type", ""),
                    "tags": item.get("tags", ""),
                }

    for name, info in SHANGHAI_META.items():
        meta[name] = dict(info)
    return meta


def read_zj_rows(path):
    workbook = xlrd.open_workbook(path, on_demand=True)
    sheet = workbook.sheet_by_index(0)
    rows = {}
    for index in range(1, sheet.nrows):
        values = sheet.row_values(index)
        if len(values) < 7 or not values[1]:
            continue
        school = str(values[1]).strip()
        score = as_int(values[5])
        rank = as_int(values[6])
        if score is None:
            continue
        rows.setdefault(school, []).append(
            {
                "name": str(values[3]).strip(),
                "score": score,
                "rank": rank,
            }
        )
    return rows


def read_gz_rows(path):
    workbook = openpyxl.load_workbook(path, read_only=True, data_only=True)
    sheet = workbook.worksheets[0]
    rows = {}
    first_row = None
    for index, values in enumerate(sheet.iter_rows(values_only=True)):
        if index == 0:
            first_row = values
            continue
        if index == 1 or not values or len(values) < 9 or not values[2]:
            continue
        school = str(values[2]).strip()
        score = as_int(values[7])
        rank = as_int(values[8])
        if score is None:
            continue
        rows.setdefault(school, []).append(
            {
                "name": str(values[4]).strip(),
                "score": score,
                "rank": rank,
            }
        )
    return rows, first_row


def build_school_records(zj_rows, gz_history, gz_physics, meta):
    norm_to_meta = {}
    for name in meta:
        norm_to_meta.setdefault(norm_name(name), name)

    zj_by_meta = {}
    for school, rows in zj_rows.items():
        canonical = norm_to_meta.get(norm_name(school))
        if canonical:
            zj_by_meta.setdefault(canonical, []).extend(rows)

    def map_gz(school_rows):
        result = {}
        for school, rows in school_rows.items():
            canonical = norm_to_meta.get(norm_name(school))
            if canonical:
                result.setdefault(canonical, []).extend(rows)
        return result

    gz_history_by_meta = map_gz(gz_history)
    gz_physics_by_meta = map_gz(gz_physics)

    records = []
    for name, info in meta.items():
        zj_majors = zj_by_meta.get(name, [])
        history_majors = gz_history_by_meta.get(name, [])
        physics_majors = gz_physics_by_meta.get(name, [])
        if not zj_majors:
            continue

        history_index = {}
        for major in history_majors:
            history_index.setdefault(major_key(major["name"]), []).append(major)

        physics_index = {}
        for major in physics_majors:
            physics_index.setdefault(major_key(major["name"]), []).append(major)

        majors = []
        for major in zj_majors:
            key = major_key(major["name"])
            history_candidates = history_index.get(key, [])
            physics_candidates = physics_index.get(key, [])
            if not history_candidates and not physics_candidates:
                continue

            history_best = min(history_candidates, key=lambda x: x["score"], default=None)
            physics_best = min(physics_candidates, key=lambda x: x["score"], default=None)
            majors.append(
                {
                    "name": major["name"],
                    "zjScore": major["score"],
                    "zjRank": major["rank"],
                    "gzHistoryScore": history_best["score"] if history_best else None,
                    "gzHistoryRank": history_best["rank"] if history_best else None,
                    "gzPhysicsScore": physics_best["score"] if physics_best else None,
                    "gzPhysicsRank": physics_best["rank"] if physics_best else None,
                }
            )

        if not majors:
            continue

        zj_min = min(m["zjScore"] for m in majors)
        history_scores = [m["gzHistoryScore"] for m in majors if m["gzHistoryScore"] is not None]
        physics_scores = [m["gzPhysicsScore"] for m in majors if m["gzPhysicsScore"] is not None]

        zj_min_row = next(m for m in majors if m["zjScore"] == zj_min)
        records.append(
            {
                "name": name,
                "region": info["region"],
                "city": info["city"],
                "type": info["type"],
                "tags": info["tags"],
                "zj": zj_min,
                "zjRank": zj_min_row["zjRank"],
                "gzHistory": min(history_scores) if history_scores else None,
                "gzHistoryRank": next(
                    (m["gzHistoryRank"] for m in majors if m["gzHistoryScore"] == min(history_scores)),
                    None,
                )
                if history_scores
                else None,
                "gzPhysics": min(physics_scores) if physics_scores else None,
                "gzPhysicsRank": next(
                    (m["gzPhysicsRank"] for m in majors if m["gzPhysicsScore"] == min(physics_scores)),
                    None,
                )
                if physics_scores
                else None,
                "majors": majors,
            }
        )

    records.sort(
        key=lambda item: (
            REGION_ORDER.get(item["region"], 9),
            TYPE_ORDER.get(item["type"], 9),
            item["city"],
            item["name"],
        )
    )
    return records


def write_data_file(records, physics_missing):
    lines = [
        "/*",
        " * 由 scripts/build_data.py 从 2026 年浙江、贵州投档表生成",
        " * 仅保留江苏、浙江院校；专业为浙江与贵州考生可报考的重叠专业",
        " * 手工修改会被重新生成覆盖，请优先修改 Excel 后重新运行脚本",
        " */",
        "",
        "const DATA_NOTICE = '真实数据：由 2026 年浙江全量、贵州首选历史/首选物理投档表生成；仅保留江浙沪院校的重叠专业。';",
        "",
        "const SCHOOLS = ",
        json.dumps(records, ensure_ascii=False, indent=2),
        ";",
    ]
    with open(OUTPUT_FILE, "w", encoding="utf-8") as handle:
        handle.write("\n".join(lines))


def main():
    xls_files = glob.glob(os.path.join(BASE_DIR, "*.xls"))
    xlsx_files = glob.glob(os.path.join(BASE_DIR, "*.xlsx"))
    zj_file = next((p for p in xls_files if "一段线" in p or "浙江" in p), None)
    history_file = next(
        (p for p in xlsx_files if "贵州" in p and "历史" in p and "vs" not in p.lower()),
        None,
    )
    physics_file = next(
        (p for p in xlsx_files if "贵州" in p and "物理" in p and "vs" not in p.lower()),
        None,
    )

    if not zj_file or not history_file:
        print("缺少浙江全量表或贵州历史表")
        sys.exit(1)

    meta = load_school_meta(DATA_FILE)
    print("目标院校（江浙沪）：", len(meta))

    zj_rows = read_zj_rows(zj_file)
    gz_history, history_title = read_gz_rows(history_file)
    gz_physics, physics_title = ({}, None)
    physics_missing = False

    if physics_file:
        gz_physics, physics_title = read_gz_rows(physics_file)
        title_text = str(physics_title[0]) if physics_title else ""
        if "历史" in title_text:
            print("警告：贵州物理文件的内容其实是首选历史数据，已忽略物理列")
            gz_physics = {}
            physics_missing = True
    else:
        print("警告：未找到贵州物理文件")
        physics_missing = True

    records = build_school_records(zj_rows, gz_history, gz_physics, meta)
    write_data_file(records, physics_missing)

    total_majors = sum(len(item["majors"]) for item in records)
    print("生成院校：", len(records))
    print("生成重叠专业：", total_majors)
    print("物理数据缺失：", physics_missing)
    print("输出：", OUTPUT_FILE)


if __name__ == "__main__":
    main()
