#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
工标库标准清单采集程序
============================================================
数据来源：工标库   https://www.gongbiaoku.com/search

采集范围（可自由勾选，也可一次采全部）
    国家标准 / 行业标准 / 团体标准 / 地方标准 / 建标

输出 Excel（17 列，列名与结构参照模板文件）
    标准号 标准名称 标准层级 状态 性质 标准类别 发布日期 实施日期
    归口单位 执行单位 主管部门 全部代替标准 被代替标准
    中国标准分类号 国际标准分类号 来源 详情链接

用法示例
    python main.py                        交互式选择要采集的类别
    python main.py --all                  采集全部分类
    python main.py --cats gb,tb           只采集 国家标准 + 团体标准
    python main.py --cats gb --pages 2    只采集前 2 页（快速测试）
    python main.py --all --fresh          忽略缓存，从头重新采集
    python main.py --all --detail         额外进入详情页补采字段（实验性）

说明
    1. 站点固定每页 10 条；程序自动翻页直到该分类最后一页。
    2. 采集进度会自动缓存到 output/.cache/，中断后再次运行可续采。
    3. 已内置随机延时与失败重试，请不要把延时改得过小，以免被站点限流。
"""

from __future__ import annotations

import argparse
import json
import random
import re
import sys
import time
from datetime import datetime
from pathlib import Path

# ----------------------------- 基础配置 -----------------------------

BASE_URL = "https://www.gongbiaoku.com"
SEARCH_PATH = "/search"
DETAIL_PATH = "/book/"

# (内部键, 显示的层级名称, 站点分类编号 itemCatIds)
CATEGORIES = [
    ("gb", "国家标准", 1191),
    ("hb", "行业标准", 1244),
    ("tb", "团体标准", 1252),
    ("db", "地方标准", 1255),
    ("jb", "建标", 2260),
]
CAT_MAP = {key: (name, cid) for key, name, cid in CATEGORIES}
CAT_ORDER = [key for key, _, _ in CATEGORIES]

# 输出列（顺序与模板一致）
COLUMNS = [
    "标准号", "标准名称", "标准层级", "状态", "性质", "标准类别",
    "发布日期", "实施日期", "归口单位", "执行单位", "主管部门",
    "全部代替标准", "被代替标准", "中国标准分类号", "国际标准分类号",
    "来源", "详情链接",
]

# 详情页补充字段（仅 --detail 时使用，实验性）
DETAIL_FIELDS = [
    ("归口单位", ["归口单位", "归口部门", "归口管理单位"]),
    ("执行单位", ["执行单位", "主要起草单位"]),
    ("主管部门", ["主管部门", "主管单位", "批准部门"]),
    ("标准类别", ["标准类别", "标准分类"]),
    ("性质", ["标准性质", "性质"]),
    ("中国标准分类号", ["中国标准分类号", "中标分类号", "CCS"]),
    ("国际标准分类号", ["国际标准分类号", "ICS 分类号", "ICS"]),
    ("被代替标准", ["被代替标准", "替代情况", "被以下标准替代", "被替代标准"]),
]

USER_AGENT = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
    "(KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36"
)
WAF_MARKS = ("slg-box", "/.safeline/", "Security Detection")

ROOT = Path(__file__).resolve().parent
OUTPUT_DIR = ROOT / "output"
CACHE_DIR = OUTPUT_DIR / ".cache"

PER_PAGE = 10          # 站点固定每页条数
MIN_DELAY = 1.2        # 翻页最小延时（秒）
MAX_DELAY = 2.6        # 翻页最大延时（秒）

TAG_RE = re.compile(r"<[^>]+>")


# ----------------------------- 工具函数 -----------------------------

def log(msg: str) -> None:
    print(msg, flush=True)


def build_session():
    import requests

    session = requests.Session()
    session.headers.update({
        "User-Agent": USER_AGENT,
        "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,image/webp,*/*;q=0.8",
        "Accept-Language": "zh-CN,zh;q=0.9",
        "Connection": "keep-alive",
    })
    return session


def clean(text: str) -> str:
    """去掉 HTML 标签与实体，压缩空白。"""
    if not text:
        return ""
    text = (text.replace("&nbsp;", " ").replace("&amp;", "&")
                .replace("&lt;", "<").replace("&gt;", ">").replace("&quot;", '"'))
    text = TAG_RE.sub("", text)
    return re.sub(r"\s+", " ", text).strip()


def is_waf_page(html: str) -> bool:
    """判断是否为 WAF 人机校验页（正常结果页一定含 name-intr）。"""
    if not html:
        return True
    if "name-intr" in html:
        return False
    return any(mark in html for mark in WAF_MARKS)


def fetch_html(session, url: str, tries: int = 4):
    """带重试的页面获取，命中人机校验或网络异常时退避重试。"""
    delay = 2.0
    for attempt in range(1, tries + 1):
        try:
            resp = session.get(url, timeout=30)
            if resp.status_code == 200 and not is_waf_page(resp.text):
                return resp.text
            log(f"    [重试 {attempt}/{tries}] 状态码 {resp.status_code} 或命中人机校验页")
        except Exception as exc:  # 网络异常统一退避重试
            log(f"    [重试 {attempt}/{tries}] 请求异常：{exc}")
        time.sleep(delay + random.uniform(0, 1.2))
        delay = min(delay * 1.6, 15.0)
    return None


def build_url(cid: int, page_no: int, query: str = "") -> str:
    url = f"{BASE_URL}{SEARCH_PATH}?itemCatIds={cid}&pageNo={page_no}"
    if query:
        url += "&query=" + query
    return url


def to_date(text: str):
    """把 '2019-04-09' 转成 datetime；解析失败则原样返回。"""
    text = (text or "").strip()
    m = re.match(r"(\d{4})-(\d{1,2})-(\d{1,2})", text)
    if not m:
        return text or None
    try:
        return datetime(int(m.group(1)), int(m.group(2)), int(m.group(3)))
    except ValueError:
        return text or None


def norm_key(text: str) -> str:
    """标准号归一化：去空白、全角转半角、统一大写。"""
    text = (text or "").strip()
    text = text.replace("　", " ").replace("／", "/")
    return re.sub(r"\s+", "", text).upper()


# ----------------------------- 列表页解析 -----------------------------

def parse_meta(html: str):
    """返回 (总页数, 总条数)。"""
    pc = re.search(r"pageCount:\s*(\d+)", html)
    td = re.search(r"totalData:\s*(\d+)", html)
    return (int(pc.group(1)) if pc else 0, int(td.group(1)) if td else 0)


def parse_items(html: str):
    """解析搜索结果列表，返回条目列表。"""
    items = []
    for block in re.split(r'<li class="clearfix">', html)[1:]:
        if "name-intr" not in block:
            continue

        m_uuid = re.search(r'href="/book/(\w+)', block)
        item = {"uuid": m_uuid.group(1) if m_uuid else ""}

        for col, label in (
            ("标准名称", "标准名称"),
            ("标准号", "标准编号"),
            ("发布日期", "发布日期"),
            ("实施日期", "实施日期"),
        ):
            m = re.search(r"<span>%s：</span>(.*?)</li>" % label, block, re.S)
            item[col] = clean(m.group(1)) if m else ""

        # 现行用 label-xx、废止用 label-fz，均以 label- 开头
        m = re.search(r'<span class="label-[^"]*">(.*?)</span>', block, re.S)
        item["状态"] = clean(m.group(1)) if m else ""

        m = re.search(r"替代以下标准：</font>(.*?)</p>", block, re.S)
        item["全部代替标准"] = clean(m.group(1)) if m else ""

        if item["标准号"] or item["标准名称"]:
            items.append(item)
    return items


def _pick_detail(text: str, keys) -> str:
    """从详情页纯文本里按标签取值（实验性，取不到返回空）。"""
    stops = ["标准号：", "标准名称：", "发布日期：", "实施日期：",
             "归口单位：", "主管部门：", "标准状态：", "实施日期："]
    for key in keys:
        m = re.search(key + r"\s*[：:]\s*(.{1,80})", text)
        if not m:
            continue
        val = m.group(1)
        for stop in stops:
            idx = val.find(stop)
            if idx > 0:
                val = val[:idx]
        val = val.strip()
        if val:
            return val[:60]
    return ""


def enrich_detail(session, item: dict, key: str) -> None:
    """访问详情页补采字段（实验性：网络能正常打开详情页时才有效）。"""
    url = BASE_URL + DETAIL_PATH + item["uuid"]
    html = fetch_html(session, url, tries=2)
    if not html:
        return
    text = clean(html)
    for col, keys in DETAIL_FIELDS:
        if item.get(col):
            continue
        val = _pick_detail(text, keys)
        if val:
            item[col] = val


# ----------------------------- 采集主流程 -----------------------------

def load_cache(data_path: Path):
    rows = []
    if data_path.exists():
        with data_path.open("r", encoding="utf-8") as fp:
            for line in fp:
                line = line.strip()
                if not line:
                    continue
                try:
                    rows.append(json.loads(line))
                except json.JSONDecodeError:
                    continue
    return rows


def crawl_category(key: str, session, query: str = "", page_limit=None,
                   use_detail: bool = False, fresh: bool = False):
    """采集单个分类，返回条目列表。"""
    name, cid = CAT_MAP[key]
    CACHE_DIR.mkdir(parents=True, exist_ok=True)
    data_path = CACHE_DIR / f"{key}.jsonl"
    state_path = CACHE_DIR / f"{key}.state.json"

    if fresh:
        for p in (data_path, state_path):
            if p.exists():
                p.unlink()

    pages_done = 0
    if state_path.exists():
        try:
            pages_done = int(json.loads(state_path.read_text(encoding="utf-8")).get("pages_done", 0))
        except Exception:
            pages_done = 0

    log(f"\n[{name}] 开始采集 ...")
    first_html = fetch_html(session, build_url(cid, 1, query))
    if first_html is None:
        log(f"[{name}] 首页获取失败，跳过该分类")
        return load_cache(data_path)

    total_pages, total_items = parse_meta(first_html)
    log(f"[{name}] 站点返回：共 {total_items} 条 / {total_pages} 页（每页 {PER_PAGE} 条）")

    if page_limit:
        total_pages = min(total_pages, int(page_limit))
        log(f"[{name}] 已限制只采集前 {total_pages} 页")

    if not fresh and pages_done >= total_pages:
        log(f"[{name}] 缓存已覆盖全部 {total_pages} 页，直接读取缓存")
        return load_cache(data_path)

    start_page = 1 if fresh else pages_done + 1
    log(f"[{name}] 从第 {start_page} 页继续")

    with data_path.open("a", encoding="utf-8") as fp:
        for page_no in range(start_page, total_pages + 1):
            if page_no == 1:
                page_html = first_html
            else:
                page_html = fetch_html(session, build_url(cid, page_no, query))
                if page_html is None:
                    log(f"  第 {page_no} 页采集失败，跳过")
                    continue

            items = parse_items(page_html)
            for item in items:
                item["标准层级"] = name
                item["来源"] = "工标库"
                item["详情链接"] = (BASE_URL + DETAIL_PATH + item["uuid"]) if item.get("uuid") else ""
                if use_detail and item.get("uuid"):
                    enrich_detail(session, item, key)
                fp.write(json.dumps(item, ensure_ascii=False) + "\n")
            fp.flush()

            state_path.write_text(
                json.dumps({"pages_done": page_no, "total_pages": total_pages}, ensure_ascii=False),
                encoding="utf-8")
            log(f"  第 {page_no}/{total_pages} 页完成，累计约 {page_no * PER_PAGE} 条")

            if page_no < total_pages:
                time.sleep(random.uniform(MIN_DELAY, MAX_DELAY))

    return load_cache(data_path)


def dedupe(rows):
    """按详情链接（uuid）去重。"""
    seen, out = set(), []
    for r in rows:
        k = r.get("详情链接") or (r.get("标准层级", "") + norm_key(r.get("标准号", "")))
        if k in seen:
            continue
        seen.add(k)
        out.append(r)
    return out


def fill_back_replaced(rows):
    """把「全部代替标准」反向补到被替标准那一行的「被代替标准」。"""
    index = {}
    for r in rows:
        k = norm_key(r.get("标准号", ""))
        if k and k not in index:
            index[k] = r

    for r in rows:
        old_text = r.get("全部代替标准", "")
        if not old_text:
            continue
        for old in re.split(r"[,，、;；]", old_text):
            old = old.strip()
            if not old:
                continue
            target = index.get(norm_key(old))
            if target is not None and not target.get("被代替标准"):
                target["被代替标准"] = r.get("标准号", "")


# ----------------------------- 写出 Excel -----------------------------

def write_excel(rows, out_path: Path) -> None:
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    wb = Workbook()
    ws = wb.active
    ws.title = "标准清单"
    ws.append(COLUMNS)

    for r in rows:
        ws.append([r.get(col) for col in COLUMNS])

    # 表头样式
    head_font = Font(bold=True, color="FFFFFF")
    head_fill = PatternFill("solid", fgColor="2F5597")
    for col_idx in range(1, len(COLUMNS) + 1):
        cell = ws.cell(1, col_idx)
        cell.font = head_font
        cell.fill = head_fill
        cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.freeze_panes = "A2"

    # 日期列格式
    for col_idx, col_name in enumerate(COLUMNS, 1):
        if col_name in ("发布日期", "实施日期"):
            for row_idx in range(2, ws.max_row + 1):
                c = ws.cell(row_idx, col_idx)
                if isinstance(c.value, datetime):
                    c.number_format = "yyyy-mm-dd"
                    c.alignment = Alignment(horizontal="left")

    # 详情链接设为可点击超链接
    link_col = COLUMNS.index("详情链接") + 1
    for row_idx in range(2, ws.max_row + 1):
        cell = ws.cell(row_idx, link_col)
        url = cell.value
        if url:
            cell.hyperlink = url
            cell.font = Font(color="0563C1", underline="single")

    # 列宽
    widths = {"标准号": 20, "标准名称": 38, "标准层级": 12, "状态": 10, "性质": 12,
              "标准类别": 14, "发布日期": 12, "实施日期": 12, "归口单位": 20,
              "执行单位": 20, "主管部门": 20, "全部代替标准": 26, "被代替标准": 26,
              "中国标准分类号": 16, "国际标准分类号": 16, "来源": 12, "详情链接": 46}
    for i, col_name in enumerate(COLUMNS, 1):
        ws.column_dimensions[get_column_letter(i)].width = widths.get(col_name, 16)

    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)


# ----------------------------- 入口 -----------------------------

def parse_args():
    ap = argparse.ArgumentParser(
        description="工标库标准清单采集程序（国家标准/行业标准/团体标准/地方标准/建标）")
    ap.add_argument("--cats", default="",
                    help="要采集的分类，逗号分隔：gb=国家标准, hb=行业标准, tb=团体标准, db=地方标准, jb=建标")
    ap.add_argument("--all", action="store_true", help="采集全部分类")
    ap.add_argument("--query", default="", help="附加关键词（默认不限，采集该分类全部）")
    ap.add_argument("--pages", type=int, default=0, help="只采集每个分类的前 N 页（测试用，0 表示全部）")
    ap.add_argument("--detail", action="store_true", help="额外进入详情页补采字段（实验性，逐条访问较慢）")
    ap.add_argument("--fresh", action="store_true", help="忽略缓存重新采集")
    ap.add_argument("--out", default="", help="输出 Excel 的文件名或完整路径")
    return ap.parse_args()


def choose_categories_interactive():
    log("")
    log("=" * 56)
    log("  工标库标准清单采集 —— 请选择要采集的类别")
    log("=" * 56)
    for i, (key, name, cid) in enumerate(CATEGORIES, 1):
        log(f"   {i}. {name}")
    log("   a. 全部采集")
    log("=" * 56)
    raw = input("请输入序号（可多选，如 1,3,5；直接回车或输入 a 表示全部）：").strip().lower()

    if raw in ("", "a", "all", "全部"):
        return CAT_ORDER[:]
    keys = []
    for part in re.split(r"[,，、 ]+", raw):
        if not part:
            continue
        if part.isdigit() and 1 <= int(part) <= len(CATEGORIES):
            keys.append(CATEGORIES[int(part) - 1][0])
        elif part in CAT_MAP:
            keys.append(part)
    if not keys:
        log("未识别到有效输入，默认采集全部分类。")
        return CAT_ORDER[:]
    return sorted(set(keys), key=lambda k: CAT_ORDER.index(k))


def main():
    args = parse_args()

    if args.all:
        cats = CAT_ORDER[:]
    elif args.cats:
        cats = [c.strip().lower() for c in re.split(r"[,，、 ]+", args.cats) if c.strip()]
        bad = [c for c in cats if c not in CAT_MAP]
        if bad:
            log(f"[错误] 无法识别的分类：{bad}；可选：{CAT_ORDER}")
            sys.exit(1)
        cats = sorted(set(cats), key=lambda k: CAT_ORDER.index(k))
    else:
        cats = choose_categories_interactive()

    session = build_session()

    rows = []
    for key in cats:
        rows += crawl_category(key, session, query=args.query,
                               page_limit=(args.pages or None),
                               use_detail=args.detail, fresh=args.fresh)

    rows = dedupe(rows)
    fill_back_replaced(rows)

    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    if args.out:
        out_path = Path(args.out)
        if not out_path.is_absolute():
            out_path = ROOT / out_path
    else:
        out_path = OUTPUT_DIR / f"工标库标准清单_{stamp}.xlsx"

    write_excel(rows, out_path)

    log("")
    log("=" * 56)
    log(f"采集完成：共 {len(rows)} 条标准")
    for key in cats:
        n = sum(1 for r in rows if r.get("标准层级") == CAT_MAP[key][0])
        log(f"   {CAT_MAP[key][0]}: {n} 条")
    log(f"文件已生成：{out_path}")
    log("=" * 56)


if __name__ == "__main__":
    main()
