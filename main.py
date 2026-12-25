#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
工程建设标准服务平台 标准清单采集程序
============================================================
数据来源：工程建设标准服务平台（北京建科研软件技术有限公司）
          http://www.bzfw.cn

可采集的类别（可单选、多选或全选）
    国家标准 / 行业标准 / 地方标准 / 团体标准 / 建标 / 国际标准

输出 Excel（17 列，列名与结构参照模板文件）
    标准号 标准名称 标准层级 状态 性质 标准类别 发布日期 实施日期
    归口单位 执行单位 主管部门 全部代替标准 被代替标准
    中国标准分类号 国际标准分类号 来源 详情链接

用法示例
    python main.py                        交互式选择要采集的类别
    python main.py --all                  采集全部 6 个类别
    python main.py --levels gb,hy         只采 国家标准 + 行业标准
    python main.py --levels db --pages 2  只采前 2 页（快速测试）
    python main.py --all --fresh          忽略缓存，重新采集

说明
    1. 程序直接调用平台的标准查询接口，每页最多取 200 条，自动翻页到最后一页。
    2. 采集进度缓存到 output/.cache/，中断后再次运行会续采，加 --fresh 可从头重采。
    3. 已内置随机延时与失败重试，请勿把延时调得过小，以免给站点带来压力。
"""

from __future__ import annotations

import argparse
import json
import random
import re
import sys
import time
from datetime import date, datetime
from pathlib import Path

import requests
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

# ------------------------------------------------------------------
# 基础配置
# ------------------------------------------------------------------
BASE_URL = "http://www.bzfw.cn"
LIST_API = BASE_URL + "/api/StandV2/GetStandardList"
DETAIL_URL = BASE_URL + "/search/searchDetail?id={}"
SOURCE_NAME = "工程建设标准服务平台"

OUT_DIR = Path(__file__).resolve().parent / "output"
CACHE_DIR = OUT_DIR / ".cache"
XLSX_NAME = "工程建设标准服务平台标准清单.xlsx"

# (内部代号, 层级名称, 站点 LevelId)
CATEGORIES = [
    ("gb", "国家标准", 1),
    ("hy", "行业标准", 2),
    ("db", "地方标准", 3),
    ("tt", "团体标准", 5),
    ("jb", "建标", 8),
    ("gj", "国际标准", 6),
]
CAT_BY_KEY = {k: (name, lid) for k, name, lid in CATEGORIES}
CAT_BY_NAME = {name: k for k, name, _ in CATEGORIES}
KEY_ORDER = [k for k, _, _ in CATEGORIES]

COLUMNS = [
    "标准号", "标准名称", "标准层级", "状态", "性质", "标准类别",
    "发布日期", "实施日期", "归口单位", "执行单位", "主管部门",
    "全部代替标准", "被代替标准", "中国标准分类号", "国际标准分类号",
    "来源", "详情链接",
]

STATE_MAP = {0: "现行", 1: "废止", 2: "即将实施"}

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
        "(KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36"
    ),
    "Referer": BASE_URL + "/search",
    "X-Requested-With": "XMLHttpRequest",
    "Content-Type": "application/x-www-form-urlencoded; charset=UTF-8",
}

PAGE_SIZE = 200            # 站点单页可返回条数
DELAY_MIN, DELAY_MAX = 0.4, 1.0
MAX_RETRY = 4


def log(msg: str = "") -> None:
    print(msg, flush=True)


# ------------------------------------------------------------------
# 网络请求
# ------------------------------------------------------------------
def fetch_page(session: requests.Session, level_id: int, page_index: int,
               page_size: int = PAGE_SIZE) -> dict:
    """取某一页的列表数据（站点返回 JSON）。"""
    payload = {
        "ProjectTypeId": "0",
        "ServiceObj": "0",
        "StandStatus": "-1",
        "SpecialSubjectId": "0",
        "LevelId": str(level_id),
        "OrderType": "0",
        "OrderBy": "0",
        "SearchType": "1",
        "PageSize": str(page_size),
        "PageIndex": str(page_index),
        "AreaId": "0",
    }
    last_err = None
    for attempt in range(1, MAX_RETRY + 1):
        try:
            resp = session.post(LIST_API, data=payload, headers=HEADERS, timeout=30)
            if resp.status_code == 200:
                data = resp.json()
                if isinstance(data, dict) and "Items" in data:
                    return data
                last_err = "返回内容异常"
            else:
                last_err = "HTTP %s" % resp.status_code
        except Exception as exc:                       # noqa: BLE001
            last_err = str(exc)
        if attempt < MAX_RETRY:
            time.sleep(1.0 + attempt)
    raise RuntimeError("请求失败：%s" % last_err)


# ------------------------------------------------------------------
# 采集
# ------------------------------------------------------------------
def collect_category(session: requests.Session, key: str, fresh: bool = False,
                     max_pages: int | None = None,
                     page_size: int = PAGE_SIZE) -> list[dict]:
    """采集一个类别的全部列表数据，返回去重后的条目列表。"""
    name, level_id = CAT_BY_KEY[key]
    cache_file = CACHE_DIR / ("%s.json" % key)
    CACHE_DIR.mkdir(parents=True, exist_ok=True)

    if fresh and cache_file.exists():
        cache_file.unlink()

    cache: dict = {"name": name, "level": level_id, "total": None,
                   "total_pages": None, "pages": {}}
    if cache_file.exists():
        try:
            loaded = json.loads(cache_file.read_text(encoding="utf-8"))
            if isinstance(loaded, dict) and "pages" in loaded:
                cache = loaded
        except Exception:                              # noqa: BLE001
            pass

    def save():
        cache_file.write_text(json.dumps(cache, ensure_ascii=False),
                              encoding="utf-8")

    if not cache.get("total_pages"):
        first = fetch_page(session, level_id, 1, page_size)
        cache["total"] = first.get("TotalCount")
        cache["total_pages"] = first.get("TotalPages")
        cache["pages"]["1"] = first.get("Items") or []
        save()
        log("  [%s] 共 %s 条 / %s 页" % (name, cache["total"], cache["total_pages"]))

    total_pages = int(cache["total_pages"] or 0)
    if max_pages:
        total_pages = min(total_pages, int(max_pages))

    for page in range(2, total_pages + 1):
        if str(page) in cache["pages"]:
            continue
        data = fetch_page(session, level_id, page, page_size)
        cache["pages"][str(page)] = data.get("Items") or []
        save()
        got = sum(len(cache["pages"][str(p)]) for p in range(1, page + 1)
                  if str(p) in cache["pages"])
        log("  [%s] 第 %d/%d 页完成，累计 %d 条" % (name, page, total_pages, got))
        time.sleep(random.uniform(DELAY_MIN, DELAY_MAX))

    items: list[dict] = []
    for page in range(1, total_pages + 1):
        items.extend(cache["pages"].get(str(page), []))

    # 按标准记录 Id 去重
    seen, unique = set(), []
    for it in items:
        rid = it.get("Id")
        if rid and rid in seen:
            continue
        if rid:
            seen.add(rid)
        unique.append(it)
    return unique


# ------------------------------------------------------------------
# 字段转换
# ------------------------------------------------------------------
def _as_int(v):
    if isinstance(v, bool):
        return None
    if isinstance(v, int):
        return v
    if isinstance(v, str) and v.strip().lstrip("-").isdigit():
        return int(v.strip())
    return None


def _fmt_date(v):
    """把接口里的日期字符串转成 date 对象，便于在 Excel 中按日期显示。"""
    if not v or not isinstance(v, str):
        return None
    v = v.strip()
    for fmt in ("%Y-%m-%d", "%Y/%m/%d", "%Y-%m-%d %H:%M:%S", "%Y/%m/%d %H:%M:%S"):
        try:
            return datetime.strptime(v, fmt).date()
        except ValueError:
            continue
    return None


def infer_nature(level_name: str, serial: str) -> str:
    """按标准编号推断「性质」。

    规则：
      国家标准 —— GB/… 为强制性标准，GB/T… 为推荐性标准，GB/Z… 为指导性技术文件；
      行业标准 / 地方标准 / 团体标准 —— 按现行标准化法为推荐性标准；
      建标、国际标准 —— 平台未给出性质，留空。
    """
    s = re.sub(r"\s+", "", serial or "").upper()
    if level_name == "国家标准":
        if "/Z" in s:
            return "指导性技术文件"
        if "/T" in s:
            return "推荐性标准"
        if s.startswith("GB"):
            return "强制性标准"
        return "推荐性标准"
    if level_name in ("行业标准", "地方标准", "团体标准"):
        return "推荐性标准"
    return ""


def split_serial(serial: str):
    """把标准号拆成 (编号主体, 年份)。

    GB/T 228.1-2021 -> ("GB/T228.1", 2021)
    建标156-2011    -> ("建标156", 2011)
    UIC 993         -> (None, None)        无年份，跳过
    """
    s = re.sub(r"\s+", "", serial or "")
    if not s:
        return None, None
    m = re.search(r"[-—–]\s*(\d{4})$", s)
    if not m:
        return None, None
    year = int(m.group(1))
    code = re.sub(r"[-—–]\s*\d{4}$", "", s).upper()
    if not code:
        return None, None
    return code, year


def _append(old: str, extra: str) -> str:
    if not old:
        return extra
    if extra in old.split("、"):        # 防止重复
        return old
    return old + "、" + extra


def fill_replace_relations(rows: list[dict]) -> int:
    """按「同一编号、相邻年份逐代相接」填写两列代替关系。

    新版本写入旧版本的「被代替标准」，旧版本写入新版本的「全部代替标准」。
    仅在同一采集批次内、且标准层级相同的记录之间建立关系。
    """
    groups: dict = {}
    for row in rows:
        code, year = split_serial(row["标准号"])
        if not code or year is None:
            continue
        groups.setdefault((row["标准层级"], code), []).append((year, row))

    pairs = 0
    for (_level, _code), group in groups.items():
        if len(group) < 2:
            continue
        group.sort(key=lambda x: x[0])
        # 去掉同年份的重复记录，避免自己连自己
        dedup: list = []
        for year, row in group:
            if dedup and dedup[-1][0] == year:
                continue
            dedup.append((year, row))
        for i in range(1, len(dedup)):
            prev_year, prev_row = dedup[i - 1]
            cur_year, cur_row = dedup[i]
            if prev_row["标准号"] == cur_row["标准号"]:
                continue
            prev_row["被代替标准"] = _append(prev_row["被代替标准"], cur_row["标准号"])
            cur_row["全部代替标准"] = _append(cur_row["全部代替标准"], prev_row["标准号"])
            pairs += 1
    return pairs


def build_rows(items: list[dict], key: str) -> list[dict]:
    name, _level_id = CAT_BY_KEY[key]
    rows = []
    for it in items:
        serial = (it.get("SerialNumber") or "").strip()
        rid = it.get("Id")
        rows.append({
            "标准号": serial,
            "标准名称": (it.get("Name") or "").strip(),
            "标准层级": name,
            "状态": STATE_MAP.get(_as_int(it.get("State")), ""),
            "性质": infer_nature(name, serial),
            "标准类别": "",
            "发布日期": _fmt_date(it.get("ReleaseDate")),
            "实施日期": _fmt_date(it.get("ActualReleaseDate")),
            "归口单位": "",
            "执行单位": "",
            "主管部门": "",
            "全部代替标准": "",
            "被代替标准": "",
            "中国标准分类号": "",
            "国际标准分类号": "",
            "来源": SOURCE_NAME,
            "详情链接": DETAIL_URL.format(rid) if rid else "",
        })
    return rows


# ------------------------------------------------------------------
# 输出 Excel
# ------------------------------------------------------------------
def write_excel(rows: list[dict], out_path: Path) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "标准清单"

    header_font = Font(bold=True, color="FFFFFF")
    header_fill = PatternFill("solid", fgColor="305496")
    link_font = Font(color="0563C1", underline="single")

    for col, title in enumerate(COLUMNS, start=1):
        cell = ws.cell(row=1, column=col, value=title)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center")

    link_col = COLUMNS.index("详情链接") + 1
    name_col = COLUMNS.index("标准名称") + 1

    for row_idx, row in enumerate(rows, start=2):
        for col, title in enumerate(COLUMNS, start=1):
            cell = ws.cell(row=row_idx, column=col, value=row.get(title, ""))
            if isinstance(row.get(title), date):
                cell.number_format = "yyyy-mm-dd"
        url = row.get("详情链接") or ""
        if url:
            for col in (name_col, link_col):
                cell = ws.cell(row=row_idx, column=col)
                cell.hyperlink = url
                cell.font = link_font

    widths = {"标准号": 22, "标准名称": 46, "标准层级": 10, "状态": 10,
              "性质": 14, "标准类别": 10, "发布日期": 12, "实施日期": 12,
              "归口单位": 26, "执行单位": 26, "主管部门": 26,
              "全部代替标准": 24, "被代替标准": 24,
              "中国标准分类号": 14, "国际标准分类号": 14,
              "来源": 22, "详情链接": 52}
    for col, title in enumerate(COLUMNS, start=1):
        ws.column_dimensions[get_column_letter(col)].width = widths.get(title, 14)

    ws.freeze_panes = "A2"
    wb.save(out_path)


# ------------------------------------------------------------------
# 交互
# ------------------------------------------------------------------
def interactive_select() -> list[str]:
    log("可采集的类别：")
    for i, key in enumerate(KEY_ORDER, start=1):
        log("  %d. %s（代号 %s）" % (i, CAT_BY_KEY[key][0], key))
    log("")
    log("请输入要采集的类别序号，多个用逗号隔开（如 1,3,5）；")
    log("直接回车 = 采集全部 6 个类别。")
    raw = input("请选择 > ").strip()
    if not raw:
        return list(KEY_ORDER)
    picked = []
    for part in re.split(r"[,，、\s]+", raw):
        if not part:
            continue
        key = None
        if part.isdigit() and 1 <= int(part) <= len(KEY_ORDER):
            key = KEY_ORDER[int(part) - 1]
        elif part.lower() in CAT_BY_KEY:
            key = part.lower()
        elif part in CAT_BY_NAME:
            key = CAT_BY_NAME[part]
        if key and key not in picked:
            picked.append(key)
    return picked or list(KEY_ORDER)


# ------------------------------------------------------------------
# 主流程
# ------------------------------------------------------------------
def main() -> int:
    parser = argparse.ArgumentParser(description="工程建设标准服务平台 标准清单采集程序")
    parser.add_argument("--all", action="store_true", help="采集全部 6 个类别")
    parser.add_argument("--levels", type=str, default=None,
                        help="类别代号，逗号分隔：gb,hy,db,tt,jb,gj")
    parser.add_argument("--pages", type=int, default=None, help="每类最多采集的页数（测试用）")
    parser.add_argument("--page-size", type=int, default=PAGE_SIZE, help="每页条数，默认 200")
    parser.add_argument("--fresh", action="store_true", help="忽略缓存，从头重新采集")
    parser.add_argument("--no-replace", action="store_true",
                        help="不推断「全部代替标准 / 被代替标准」两列")
    args = parser.parse_args()

    if args.all:
        keys = list(KEY_ORDER)
    elif args.levels:
        keys = []
        for part in re.split(r"[,，、\s]+", args.levels):
            part = part.lower()
            if part in CAT_BY_KEY and part not in keys:
                keys.append(part)
            elif part in CAT_BY_NAME and CAT_BY_NAME[part] not in keys:
                keys.append(CAT_BY_NAME[part])
        if not keys:
            log("未识别到有效的类别代号，可用：%s" % ", ".join(KEY_ORDER))
            return 1
    else:
        keys = interactive_select()

    log("")
    log("即将采集：%s" % "、".join(CAT_BY_KEY[k][0] for k in keys))
    if args.pages:
        log("（每个类别只采前 %d 页）" % args.pages)
    log("")

    session = requests.Session()
    rows: list[dict] = []
    for key in keys:
        name = CAT_BY_KEY[key][0]
        log("开始采集【%s】…" % name)
        try:
            items = collect_category(session, key, fresh=args.fresh,
                                     max_pages=args.pages, page_size=args.page_size)
        except Exception as exc:                       # noqa: BLE001
            log("  [%s] 采集失败：%s" % (name, exc))
            continue
        rows.extend(build_rows(items, key))
        log("  [%s] 采集完成，共 %d 条" % (name, len(items)))
        log("")

    if not rows:
        log("没有采集到任何数据，请检查网络后重试。")
        return 1

    pairs = 0
    if not args.no_replace:
        pairs = fill_replace_relations(rows)

    OUT_DIR.mkdir(parents=True, exist_ok=True)
    out_path = OUT_DIR / XLSX_NAME
    write_excel(rows, out_path)

    log("=" * 56)
    log("采集完成，共 %d 条记录" % len(rows))
    for key in keys:
        name = CAT_BY_KEY[key][0]
        log("  %s：%d 条" % (name, sum(1 for r in rows if r["标准层级"] == name)))
    if pairs:
        log("按同编号相邻年份推得代替关系 %d 对" % pairs)
    log("文件已保存：%s" % out_path)
    log("=" * 56)
    return 0


if __name__ == "__main__":
    try:
        sys.exit(main())
    except KeyboardInterrupt:
        log("")
        log("已中断。再次运行同一命令会从已完成的页继续采集。")
        sys.exit(130)
