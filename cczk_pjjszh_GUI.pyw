# -*- coding: utf-8 -*-
"""
中考阅卷账号拆分工具 —— 窗口版

【为什么是 .pyw】
    Windows 下 .py 双击由 python.exe 运行，会带出一个命令行黑框；
    .pyw 双击由 pythonw.exe 运行，只有窗口、没有黑框。
    所以直接双击本文件即可，不要再双击旧的 .py。

【流程】
    ① 选择全部科目 PDF  → 提取「评卷题块 → 小题名称」并规范成阅卷系统口径
    ② 选择全部科目 Excel → 替换「所阅题号」列的题号
    ③ 按「地区」列拆分，导出到 <输出目录>\<地区码><县区名称>\<地区码><科目>.xlsx
    ④ 再调用本机 Excel 把每份 xlsx 另存一份同名 PDF

【输出示例】
    按地区拆分后的表\002北湖区\002化学.xlsx
    按地区拆分后的表\002北湖区\002化学.pdf

【可调参数】全部集中在下面「固定配置」区，改完保存重开即可。
    常用开关：ROW3_ACCOUNT_PAD（第3行账号补几位）、STRIP_SUBJECT_CODE（账号首位换1）、
    EXPORT_PDF（是否出 PDF）、COUNTY_NAMES（地区码 → 县区名称）
"""

import logging
import numbers
import os
import queue
import re
import sys
import threading
import traceback
from pathlib import Path

import tkinter as tk
from tkinter import filedialog, messagebox, ttk

# ===================== 依赖检查（不再依赖控制台提示） =====================
_missing = []
try:
    import pandas as pd
except Exception:
    pd = None
    _missing.append("pandas")
try:
    import openpyxl  # noqa: F401  (to_excel / read_excel 引擎)
except Exception:
    openpyxl = None
    _missing.append("openpyxl")
try:
    import pdfplumber
except Exception:
    pdfplumber = None
    _missing.append("pdfplumber")
try:
    import xlrd  # noqa: F401  仅 .xls 需要，可选
except Exception:
    xlrd = None

# ===================== 固定配置 =====================
BASE_DIR = Path(__file__).resolve().parent          # 以脚本所在目录为基准，避免工作目录不确定
DEFAULT_OUT_DIR = "按地区拆分后的表"

# 科目字典：长词在前，避免「生物学」被「生物」抢先匹配
SUBJECT_LIST = ["生物学", "道德与法治", "语文", "数学", "英语", "地理",
                "生物", "道法", "历史", "化学", "物理"]

# 同义科目归一化（只用于 PDF 与 Excel 的配对，导出标题仍用文件名里的原词）
SUBJECT_ALIASES = {
    "生物学": "生物",
    "道德与法治": "道法",
}

COLUMN_RENAME_MAP = {"教师号": "阅卷账号"}
LEADER_ROW_START = 0
LEADER_ROW_END = 10
IDENTITY_COL = "身份"
AREA_COL = "地区"
PASSWORD_COL = "密码"
ACCOUNT_COL = "阅卷账号"
TARGET_COL = "所阅题号"
NAME_COL = "姓名"
ADDRESS_COL = "阅卷地址"
REPLACE_START_ROW = 13          # 仅第 13 行起替换

ROW3_QUESTION = "所有题"
ROW3_IDENTITY = "题组长"
ROW3_ADDRESS = "http://10.206.0.13"
ACCOUNT_FIX_LEN = 6             # 兼容旧配置，实际取 ROW3_ACCOUNT_PAD

# ---------- 输出命名（对齐「阅卷账号-xlsx-终 / -PDF-终」标准文件夹） ----------
# 地区码 → 县区名称：输出文件夹为「地区码+县区名称」，如 002北湖区
COUNTY_NAMES = {
    "002": "北湖区", "003": "苏仙区", "021": "桂阳县", "022": "宜章县",
    "023": "永兴县", "024": "嘉禾县", "025": "临武县", "026": "汝城县",
    "027": "桂东县", "028": "安仁县", "081": "资兴县",
}
AREA_UNKNOWN_SUFFIX = ""        # 地区码不在 COUNTY_NAMES 里时文件夹的兜底后缀
XLSX_DIR_NAME = "阅卷账号-xlsx-终"   # 标准文件夹名（仅作参考，输出仍用界面上选的目录）
PDF_DIR_NAME = "阅卷账号-PDF-终"
# 输出文件名 = 地区码 + 科目，如 002化学.xlsx / 002化学.pdf
OUT_FILE_FMT = "{area}{subject}"
# 第 1 行标题里的科目写法（文件名和文件夹仍用识别到的短名，如 002道法.xlsx）
SUBJECT_TITLE_NAMES = {"道法": "道德与法治"}

# ---------- 账号口径 ----------
# 第 3 行账号 = 该地区题组长的教师号，不足 5 位前面补 0（2000 → 02000，81000 不变）
ROW3_ACCOUNT_PAD = 5
# 数据行账号：源表「教师号」首位是科目代码（语文1 数学2 英语3 化学4 物理5
# 历史6 道法7 地理8 生物9），标准表里统一换成 1。改成 False 就原样保留。
STRIP_SUBJECT_CODE = True
ACCOUNT_HEAD = "1"

# ---------- 导出格式（对齐标准表的排版） ----------
STD_COL_WIDTHS = {              # 标准列宽，内容更长时自动加宽
    ACCOUNT_COL: 13.86, TARGET_COL: 14.27, NAME_COL: 14.40,
    IDENTITY_COL: 11.53, AREA_COL: 8.86, ADDRESS_COL: 19.73,
}
TITLE_FONT_SIZE = 12            # 第 1 行标题字号
BODY_FONT_SIZE = 10             # 其余字号
ROW_HEIGHT = 15.75              # 默认行高（与标准表一致，PDF 分页才对得上）
EXPORT_PDF = True               # 每份 xlsx 再导出一份同名 PDF
PDF_PAPER_A4 = 9                # Excel PageSetup.PaperSize：9 = A4
PDF_HCENTER = True              # 打印时表格在页面上水平居中（原来靠左边）
PDF_REPEAT_TITLE_ROWS = True    # 每页重复打印标题行
PDF_TITLE_ROWS = 2              # 重复第 1~2 行（科目标题 + 列名）
# 导出 PDF 时优先用的打印机（会临时设为默认，导完还原）
PDF_PRINTER_CANDIDATES = ("Microsoft Print to PDF", "Microsoft XPS Document Writer",
                          "Adobe PDF")

# ---------- 界面（2K/高分屏适配） ----------
# 字号用「磅」，Tk 会随系统 DPI 自动放大；窗口和间距按 DPI 倍数放大（sp 函数）
UI_FONT_FAMILY = "Microsoft YaHei UI"    # 界面字体：高分屏下比默认宋体清晰
UI_FONT_SIZE = 10                        # 界面字号（磅）
LOG_FONT_FAMILY = "Consolas"             # 日志等宽字体，对齐更整齐
LOG_FONT_SIZE = 10
UI_BASE_W, UI_BASE_H = 1040, 700         # 96 DPI（100% 缩放）下的基准窗口尺寸

# 小题名称标签：按需自行增删关键词
ITEM_LABEL_PATTERN = r"(?:小题名称|题目名称|题名称|小题名)"
# 名称截断词：碰到这些词就认为名称结束
ITEM_STOP_PATTERN = r"(?:满分|终评|双评|分值)"
LABEL_RE = re.compile(ITEM_LABEL_PATTERN + r"\s*[:：]?\s*")
STOP_RE = re.compile(r"\s*" + ITEM_STOP_PATTERN)
# 题块号所在行：本套 PDF 里题块号出现在「异常双评差值」这一行的行首
# 注意题块号可能是 1 位（语文 1~15、数学 1~11、英语 1~4），所以是 \d{1,6}
BLOCK_NUM_LINE = re.compile(r"^\s*(\d{1,6})\b[^\n]*异常双评差值")
# 表格兜底时用来判断「这一格是表头而不是值」
HEADER_WORDS = {"满分", "类型", "复评频度", "组员人数", "小组长人数", "名称", "分值",
                "默认分", "给分模式", "多选题", "备注", "评卷题块", "题块名称",
                "控制参数", "给分点", "审核误差值(>=)", "异常双评差值(>)",
                "满分处理规则", "出分非零含零规则"}
# =====================================================


# --------------------------------------------------------------------------
# 一、纯逻辑函数（不依赖界面，可单独测试）
# --------------------------------------------------------------------------
def get_subject(filename):
    """从文件名中识别科目；识别不到返回 None。"""
    if not filename:
        return None
    for sub in SUBJECT_LIST:
        if sub in filename:
            return sub
    return None


def canonical_subject(subject):
    """把同义科目归一到同一个 key，用于 PDF 与 Excel 配对。"""
    if not subject:
        return subject
    return SUBJECT_ALIASES.get(subject, subject)


def subject_candidates(filename):
    """文件名命中的全部科目词，用来提醒「一个文件名里出现多个科目」的歧义。"""
    return [s for s in SUBJECT_LIST if s in (filename or "")]


def _clean_item(text):
    """清掉名称后面的多余内容：截断词、换行、首尾标点。"""
    if not text:
        return ""
    text = text.replace("\u3000", " ").split("\n")[0]
    m = STOP_RE.search(text)
    if m:
        text = text[:m.start()]
    return text.strip(" \t:：,，;；、。")


def _pick_next_line(lines, idx):
    """标签独占一行时，向下找一行「像名称」的短行；像数据行的不要。"""
    for nxt in lines[idx + 1: idx + 4]:
        s = nxt.strip()
        if not s:
            continue
        if LABEL_RE.search(s):
            return ""                     # 下一行又是标签，说明本项没值
        if len(s) > 30 or len(s.split()) > 2:
            return ""                     # 更像一行数据，不敢当名称
        return _clean_item(s)
    return ""


def _iter_text_items(lines):
    """按行逐个产出 (小题名称, 所属评卷题块号或 None)。"""
    for idx, line in enumerate(lines):
        pos = 0
        while True:
            m = LABEL_RE.search(line, pos)
            if not m:
                break
            rest_raw = line[m.end():]
            if rest_raw.strip() == "":
                name = _pick_next_line(lines, idx)
            else:
                name = _clean_item(rest_raw)
            if name:
                block = None
                for nxt in lines[idx + 1: idx + 6]:
                    bm = BLOCK_NUM_LINE.search(nxt)
                    if bm:
                        block = bm.group(1)
                        break
                yield name, block
            pos = m.end() if m.end() > pos else pos + 1
            if pos >= len(line):
                break


def parse_items_from_text(full_text):
    """按行提取小题名称（核心识别逻辑）。

    与原版正则的区别：
      * 原版用了 re.DOTALL 的 `.*?` + 结尾 lookahead，一旦某个名称后面没有
        「满分/终评/双评/分值」，它就会一路吃到整份文档结尾，把后面的
        「小题名称 xx」一起吞进来，导致名称错位。这里改成「只在本行内取」，
        跨行只在标签后面为空（标签独占一行）时才向下看一行。
      * 一行里出现多个标签时逐个提取（原来只能取到第一个）。
      * 标签后面紧跟「满分/终评…」时视为表头，本项不产出，
        留给 parse_items_by_columns 按列取值。
    """
    return [name for name, _ in _iter_text_items(full_text.splitlines())]


def parse_items_with_blocks(full_text):
    """提取小题名称，并配出它所属的「评卷题块」号。

    本套《评卷结构和参数定义表》每个评卷题块固定 4 行表头：
        小题名称 16 满分 6 双评差值阈限(<=) 0
        评卷题块 终评评次 4 类型 评卷 复评频度 198
        审核误差值(>=) 满分处理规则 满分正常出分 组员人数
        101 异常双评差值(>) 出分非零含零规则 正常出分 小组长人数
    题块号出现在第 4 行的行首（与「异常双评差值」同行），
    所以从「小题名称」那一行往下找 5 行就能配对出 {题块号: 小题名称}。
    返回 (名称列表, {题块号: 名称})。
    """
    pairs = list(_iter_text_items(full_text.splitlines()))
    names = [n for n, _ in pairs]
    block_map = {}
    for name, block in pairs:
        if block and block not in block_map:
            block_map[block] = name
    return names, block_map


# --------------------------------------------------------------------------
# 小题名称规范化：把 PDF 里的写法整成阅卷系统的口径
#   全角括号 → 半角     17（1）        → 17(1)
#   区间展开            22(1)-(4)      → 22(1)(2)(3)(4)
#   给分点合并          21（1）（2）＋21（3）（4） → 21(1)(2)(3)(4)
#   英语顿号            46.48.50.52.54 → 46,48,50,52,54
#   语文去「作文」       20作文          → 20
# --------------------------------------------------------------------------
# 给分点行：101.1 22(1)-(4) 8 序列 0,1,2, 正常模式
GIVE_POINT_LINE = re.compile(
    r"^\s*(\d{1,6})\.(\d+)\s+(.+?)\s+(\d+(?:\.\d+)?)\s+"
    r"(?:序列|固定|单选|多选|判断|等级|分数|正常模式|单选\()")


def parse_give_points(full_text):
    """提取每个评卷题块下的「给分点」名称，返回 {题块号: [名称, ...]}。

    本套 PDF 的「小题名称」只给到合并写法（如物理 21），真正的分小题
    结构写在给分点行里（207.1 21（1）（2）、207.2 21（3）（4））。
    """
    out = {}
    for ln in full_text.splitlines():
        m = GIVE_POINT_LINE.match(ln)
        if not m:
            continue
        block, name = m.group(1), m.group(3).strip()
        if not name or name in HEADER_WORDS:
            continue
        lst = out.setdefault(block, [])
        if name not in lst:
            lst.append(name)
    return out


def to_half_width(s):
    """全角括号/逗号/顿号 → 半角，去掉首尾空白。"""
    if not s:
        return s
    return (str(s).replace("\u3000", " ").replace("（", "(").replace("）", ")")
            .replace("，", ",").replace("、", ",").replace("．", ".").strip())


def expand_sub_ranges(s):
    """22(1)-(4) → 22(1)(2)(3)(4)；22(5)-(6) → 22(5)(6)。

    只在区间两端都带括号时展开（语文「1-3」、数学「11-12」、英语「56-60」
    这类不带括号的保持原样）。
    """
    def _rep(m):
        a, b = int(m.group(1)), int(m.group(2))
        if 0 <= b - a <= 30:
            return "".join(f"({i})" for i in range(a, b + 1))
        return m.group(0)

    return re.sub(r"\((\d+)\)\s*[-—~－]\s*\((\d+)\)", _rep, s or "")


def merge_give_points(names):
    """['21（1）（2）', '21（3）（4）'] → '21(1)(2)(3)(4)'；合不了返回 None。

    只有每个给分点名称都带括号分小题时才合并，避免把数学的
    ['11', '12']（小题名称本来就是 11-12）拼成 1112。
    """
    if not names or len(names) < 2:
        return None
    names = [to_half_width(n) for n in names]
    m = re.match(r"^(\d+)", names[0])
    if not m:
        return None
    prefix = m.group(1)
    tails = []
    for n in names:
        if not n.startswith(prefix):
            return None
        tails.append(n[len(prefix):])
    if not all("(" in t for t in tails):
        return None
    return prefix + "".join(tails)


def normalize_item_name(name, subject, gps=None):
    """按标准表口径规范化一个小题名称。"""
    if not name:
        return name
    s = merge_give_points(gps) or name
    s = to_half_width(s)
    s = expand_sub_ranges(s)
    if subject == "语文":
        s = re.sub(r"作文$", "", s)          # 20作文 → 20（英语 61写作 保留）
    if re.fullmatch(r"\d+(\.\d+)+", s):      # 英语 46.48.50.52.54 → 46,48,50,52,54
        s = s.replace(".", ",")
    return s.strip()


def _join_words(ws):
    """把同一单元格里的若干词拼回文本（按间隙决定要不要补空格）。"""
    out, prev = "", None
    for w in ws:
        if prev is not None and float(w["x0"]) - float(prev["x1"]) > 2.0:
            out += " "
        out += str(w.get("text", ""))
        prev = w
    return out


def parse_items_by_columns(pages_words, tol=3.0):
    """按列位置取值：适用于「小题名称」只是表头、值在下面各行的有框/无框表格。"""
    items = []
    for words in pages_words or []:
        if not words:
            continue
        # 按纵向位置聚成行（3pt 容差）
        lines = {}
        for w in words:
            key = round(float(w.get("top", 0)) / 3.0)
            lines.setdefault(key, []).append(w)
        keys = sorted(lines)

        head = None
        for i, k in enumerate(keys):
            ws = sorted(lines[k], key=lambda w: float(w["x0"]))
            for j, w in enumerate(ws):
                if LABEL_RE.search(str(w.get("text", ""))):
                    head = (i, j, ws)
                    break
            if head:
                break
        if not head:
            continue

        i, j, hws = head
        col_x0 = float(hws[j]["x0"]) - tol
        col_x1 = float(hws[j + 1]["x0"]) - tol if j + 1 < len(hws) else float("inf")
        col_center = (float(hws[j]["x0"]) + float(hws[j]["x1"])) / 2.0

        for k in keys[i + 1:]:
            ws = sorted(lines[k], key=lambda w: float(w["x0"]))
            if any(LABEL_RE.search(str(w.get("text", ""))) for w in ws):
                break                          # 又见表头 → 本表结束
            picked = [w for w in ws if col_x0 <= float(w["x0"]) < col_x1]
            if not picked:                     # 列有偏移时，取离表头最近的那个词
                near = min(ws, key=lambda w: abs(float(w["x0"]) - col_x0))
                if abs(float(near["x0"]) - col_x0) <= 20:
                    picked = [near]
            if not picked:
                continue
            val = _clean_item(_join_words(picked))
            if val:
                items.append(val)
    return items


def parse_items_from_tables(tables):
    """兜底：文本层取不到时，从 PDF 表格里找「小题名称」列。"""
    items = []
    for table in tables or []:
        if not table:
            continue
        header_row, col_idx = -1, -1
        for ri, row in enumerate(table):
            if not row:
                continue
            for ci, cell in enumerate(row):
                txt = (cell or "").replace("\n", " ").strip()
                m = LABEL_RE.match(txt)
                if not m:
                    continue
                rest = _clean_item(txt[m.end():])
                if rest:                       # 标签和值挤在同一格
                    items.append(rest)
                else:                          # 这一格是表头
                    header_row, col_idx = ri, ci
                break
            if header_row >= 0:
                break
        if header_row < 0:
            continue
        for row in table[header_row + 1:]:
            if not row or col_idx >= len(row):
                continue
            txt = (row[col_idx] or "").replace("\n", " ").strip()
            if not txt or LABEL_RE.match(txt):
                continue
            val = _clean_item(txt)
            if val:
                items.append(val)
    return items


def read_pdf(pdf_path, log, dedup=True):
    """读取单个 PDF，返回 (小题名称列表, {评卷题块号: 小题名称})。"""
    name = os.path.basename(pdf_path)
    subject = get_subject(name)
    page_count = 0

    try:
        with pdfplumber.open(pdf_path) as pdf:
            page_count = len(pdf.pages)
            parts, words_pages = [], []
            for i, page in enumerate(pdf.pages, 1):
                try:
                    parts.append(page.extract_text() or "")
                except Exception as e:               # 单页失败不影响其它页
                    log(f"      ⚠ 第 {i} 页文本提取失败：{e}")
                    parts.append("")
                try:
                    words_pages.append(page.extract_words() or [])
                except Exception:
                    words_pages.append([])
            full_text = "\n".join(parts)
    except Exception as e:
        log(f"    × PDF 打开失败：{e}")
        return [], {}

    # 策略一：文本行里「小题名称 xxx」，并配出所属评卷题块号
    pairs = list(_iter_text_items(full_text.splitlines()))
    items = [n for n, _ in pairs]
    block_map = {}
    for _name, _block in pairs:
        if _block and _block not in block_map:
            block_map[_block] = _name
    give_points = parse_give_points(full_text)
    source = "文本行"
    # 策略二：小题名称只是表头，按列位置取值
    if not items:
        items = parse_items_by_columns(words_pages)
        if items:
            source = "表格列位置"
    # 策略三：pdfplumber 认出的表格结构
    if not items:
        try:
            with pdfplumber.open(pdf_path) as pdf:
                tables = []
                for page in pdf.pages:
                    tables.extend(page.extract_tables() or [])
            items = parse_items_from_tables(tables)
            if items:
                source = "表格结构"
        except Exception as e:
            log(f"      ⚠ 表格兜底解析失败：{e}")

    items = [i for i in items if i]

    if dedup:                                         # 去掉连续重复（页眉页脚常见）
        out, removed = [], 0
        for it in items:
            if out and out[-1] == it:
                removed += 1
                continue
            out.append(it)
        if removed:
            log(f"      · 去掉连续重复名称 {removed} 个")
        items = out

    # 语文：作文题后面常带多余说明，只取第一段
    if subject == "语文":
        for i, it in enumerate(items):
            if "作文" in it and " " in it:
                items[i] = it.split(" ")[0]

    # 规范化成阅卷系统口径（全角括号 / 区间展开 / 给分点合并 / 英语顿号 / 语文作文）
    if block_map:
        for b in list(block_map):
            block_map[b] = normalize_item_name(block_map[b], subject, give_points.get(b))
        items = ([normalize_item_name(n, subject, give_points.get(b) if b else None)
                  for n, b in pairs] or list(block_map.values()))
    else:
        items = [normalize_item_name(n, subject) for n in items]
    if give_points:
        n_gp = sum(len(v) for v in give_points.values())
        log(f"      · 读到给分点 {n_gp} 条，覆盖 {len(give_points)} 个题块")

    for it in items:                                  # 过长名称给个提醒
        if len(it) > 40:
            log(f"      ⚠ 名称异常偏长，请人工确认：{it[:60]}")

    log(f"      · {page_count} 页，来源：{source}")
    if block_map:
        pairs = "，".join(f"{b}→{n}" for b, n in block_map.items())
        log(f"      · 评卷题块对应（{len(block_map)} 个）：{pairs}")
    else:
        log("      · 未取到评卷题块号，替换时将按出现顺序配对")
    return items, block_map


def normalize_area(v):
    """地区码统一成 3 位：1 / 1.0 / '1' → '001'；空值 → ''。"""
    if v is None:
        return ""
    try:
        if pd.isna(v):
            return ""
    except (TypeError, ValueError):
        pass
    if isinstance(v, bool):
        return ""
    if isinstance(v, numbers.Number):
        f = float(v)
        return str(int(f)).zfill(3) if f.is_integer() else str(f)
    s = str(v).replace("\u3000", " ").strip()
    if s == "" or s.lower() in ("nan", "none", "nat"):
        return ""
    if re.fullmatch(r"\d+(\.0+)?", s):
        s = s.split(".")[0]
    return s.zfill(3) if s.isdigit() else s


def _as_number(s):
    """纯数字且无前导零时写成数字，与标准表的单元格类型一致。"""
    if isinstance(s, str) and s.isdigit() and (len(s) == 1 or s[0] != "0"):
        return int(s)
    return s


def normalize_account(v, pad=None):
    """阅卷账号转成字符串。

    pad=None 时按 ROW3_ACCOUNT_PAD 补齐，默认 5 位：
    教师号 2000 → 02000，3000 → 03000，21000 / 81000 已是 5 位保持不变。
    补出来的前导 0 会保留成文本（不会变成数字 2000）。
    """
    if pad is None:
        pad = ROW3_ACCOUNT_PAD
    blank = "0" * pad if pad else ""
    if v is None:
        return blank
    try:
        if pd.isna(v):
            return blank
    except (TypeError, ValueError):
        pass
    if isinstance(v, numbers.Number) and not isinstance(v, bool):
        f = float(v)
        if f.is_integer():
            return _as_number(str(int(f)).zfill(pad) if pad else str(int(f)))
        return str(f)
    s = str(v).strip()
    if re.fullmatch(r"\d+(\.0+)?", s):
        s = s.split(".")[0]
    return _as_number(s.zfill(pad) if (pad and s.isdigit()) else s)


def fix_data_account(v):
    """数据行账号：源表「教师号」首位是科目代码，标准表里统一换成 1。

    语文 100201100 → 100201100（本来就是 1）
    数学 200201100 → 100201100
    化学 4002101100 → 1002101100
    英语 30811100  → 10811100
    STRIP_SUBJECT_CODE = False 可关掉，改为原样保留。
    """
    s = str(normalize_account(v, pad=0))
    if STRIP_SUBJECT_CODE and ACCOUNT_HEAD and len(s) > 1 and s.isdigit():
        return _as_number(ACCOUNT_HEAD + s[1:])
    return _as_number(s)


def normalize_qnum(v):
    """题号转成比较用字符串；空值/NaN 返回 None。"""
    if v is None:
        return None
    try:
        if pd.isna(v):
            return None
    except (TypeError, ValueError):
        pass
    s = str(v).strip()
    if s == "" or s.lower() in ("nan", "none", "nat", "null"):
        return None
    if re.fullmatch(r"\d+\.0+", s):        # 1.0 → 1（Excel 读到浮点时的常见形态）
        s = s.split(".")[0]
    return s


def qnum_sort_key(s):
    """题号排序：数字优先按数值大小，否则按字符串。"""
    m = re.search(r"\d+", str(s))
    if m:
        return (0, int(m.group()), str(s))
    return (1, 0, str(s))


def replace_question(df, subject_items, log, sort_numeric=True, block_map=None):
    """把「所阅题号」替换成小题名称（仅第 REPLACE_START_ROW 行及以后）。

    优先按「评卷题块号」精确配对：Excel 的所阅题号若是 101/102… 这类题块号，
    就直接查 PDF 里 101→16 的对应关系，与顺序、数量无关，绝不会整体错位；
    只有当题号跟题块号对不上时，才退回原来的「按出现顺序配对」。
    """
    if TARGET_COL not in df.columns:
        log(f"    ⚠ 表格无「{TARGET_COL}」列，跳过题号替换")
        return df, 0
    if not subject_items:
        log("    ⚠ 没有可用的小题名称，跳过题号替换")
        return df, 0

    df_new = df.copy()
    start_idx = REPLACE_START_ROW - 1
    if start_idx >= len(df_new):
        log(f"    ⚠ 表格只有 {len(df_new)} 行，不足第 {REPLACE_START_ROW} 行，跳过题号替换")
        return df_new, 0

    df_new[TARGET_COL] = df_new[TARGET_COL].astype(object)
    # 空值统一成 ""，避免 pandas 把 None 变回 NaN 混进配对队列
    # 重要：norm 是「原始题号」的快照，只用来匹配，任何时候都不能改写。
    # 否则当「小题名称」和「题块号」重名时（如语文题块 2 的名称就是「5」，
    # 而题块 5 也存在）会连锁替换：2→5 之后轮到 5，又把刚写成 5 的行改成 7。
    norm = df_new[TARGET_COL].map(lambda v: normalize_qnum(v) or "")
    tail = pd.Series(range(len(df_new)), index=df_new.index) >= start_idx

    appear = []
    for v in norm[tail].tolist():
        if not isinstance(v, str) or v == "":
            continue
        if v not in appear:
            appear.append(v)

    numbers = sorted(appear, key=qnum_sort_key) if sort_numeric else list(appear)
    if sort_numeric and appear != numbers:
        log(f"    · 题号在表中出现顺序为 {appear}，已按数值顺序匹配：{numbers}")
    log(f"    · Excel 待替换题号（{len(numbers)} 个）：{numbers}")
    log(f"    · PDF 小题名称（{len(subject_items)} 个）：{subject_items}")

    # 先看能不能按「评卷题块号」精确配对
    block_map = block_map or {}
    hit = {q: block_map[q] for q in numbers if q in block_map}
    if hit:
        log(f"    · 按评卷题块号精确配对："
            f"{'，'.join(f'{k}→{v}' for k, v in hit.items())}")
        miss = [q for q in numbers if q not in hit]
        if miss:
            log(f"    ⚠ 这些题号在 PDF 里找不到对应评卷题块，保持原样：{miss}")
            log(f"       PDF 里可用的题块号：{sorted(block_map, key=qnum_sort_key)}")
        total = 0
        for old, new in hit.items():
            mask = norm.eq(old) & tail
            cnt = int(mask.sum())
            if cnt:
                df_new.loc[mask, TARGET_COL] = new
                total += cnt
                log(f"      ✔ 题块 {old} → 小题名称「{new}」，{cnt} 行")
        log(f"    · 共替换 {total} 行（仅第 {REPLACE_START_ROW} 行及以后）")
        return df_new, total

    if block_map:
        log(f"    ⚠ Excel 的题号与 PDF 题块号（{sorted(block_map, key=qnum_sort_key)}）"
            f"都对不上，退回按出现顺序配对")

    n = min(len(numbers), len(subject_items))
    if len(numbers) != len(subject_items):
        log(f"    ⚠ 数量不一致：题号 {len(numbers)} 个 / 名称 {len(subject_items)} 个，"
            f"只按顺序配对前 {n} 个")
        if len(subject_items) > n:
            log(f"      未用到的名称：{subject_items[n:]}")
        if len(numbers) > n:
            log(f"      未替换的题号：{numbers[n:]}")

    total = 0
    for i in range(n):
        old, new = numbers[i], subject_items[i]
        mask = norm.eq(old) & tail
        cnt = int(mask.sum())
        if cnt:
            df_new.loc[mask, TARGET_COL] = new
            total += cnt
            log(f"      ✔ 题号「{old}」→「{new}」，{cnt} 行")
    log(f"    · 共替换 {total} 行（仅第 {REPLACE_START_ROW} 行及以后）")
    return df_new, total


def process_excel_raw(file_path, items_map, log, sort_numeric=True):
    """读取并预处理单个 Excel，返回 (df, 科目) 或 None。"""
    fname = os.path.basename(file_path)
    subject = get_subject(fname)
    if not subject:
        log(f"  × 无法从文件名识别科目，跳过：{fname}")
        return None
    log(f"\n  ── {fname}（科目：{subject}）")
    cands = subject_candidates(fname)
    if len(cands) > 1:
        log(f"    ⚠ 文件名里有多个科目词 {cands}，按「{subject}」处理，请确认")

    lower = file_path.lower()
    try:
        if lower.endswith(".xlsx") or lower.endswith(".xlsm"):
            df = pd.read_excel(file_path, engine="openpyxl")
        elif lower.endswith(".xls"):
            if xlrd is None:
                log("    × 缺少 xlrd 库，读不了 .xls：请另存为 .xlsx，或安装 xlrd")
                return None
            df = pd.read_excel(file_path, engine="xlrd")
        else:
            log("    × 不是 Excel 文件，跳过")
            return None
    except Exception as e:
        log(f"    × Excel 读取失败：{e}")
        return None

    df.rename(columns=COLUMN_RENAME_MAP, inplace=True)
    log(f"    · {len(df)} 行，列：{list(df.columns)}")

    if AREA_COL in df.columns:
        df[AREA_COL] = df[AREA_COL].map(normalize_area)
    else:
        log(f"    ⚠ 无「{AREA_COL}」列，导出时会失败")

    if IDENTITY_COL in df.columns:
        end = min(LEADER_ROW_END, len(df) - 1)
        if end >= LEADER_ROW_START:
            df.loc[LEADER_ROW_START:end, IDENTITY_COL] = "题组长"
    else:
        log(f"    ⚠ 无「{IDENTITY_COL}」列，跳过题组长赋值")

    if PASSWORD_COL in df.columns:
        df = df.drop(columns=[PASSWORD_COL])
        log(f"    · 已删除「{PASSWORD_COL}」列")

    entry = items_map.get(canonical_subject(subject))
    if entry and entry[1]:
        block_map = entry[2] if len(entry) > 2 else {}
        df, _ = replace_question(df, entry[1], log, sort_numeric, block_map)
    else:
        log(f"    ⚠ 没找到「{subject}」的小题名称，跳过题号替换")

    return df, subject


def split_export(df_raw, subject, fname, out_root, log):
    """按地区拆分导出，返回写出的文件数。"""
    cols = [ACCOUNT_COL, TARGET_COL, NAME_COL, IDENTITY_COL, AREA_COL, ADDRESS_COL]
    exist_cols = [c for c in cols if c in df_raw.columns]
    if not exist_cols:
        log(f"  × {fname} 没有可用导出列，跳过")
        return 0
    if AREA_COL not in df_raw.columns:
        log(f"  × {fname} 没有「{AREA_COL}」列，无法拆分")
        return 0

    data = df_raw.copy()
    data["__area__"] = data[AREA_COL].map(normalize_area)
    bad = int((data["__area__"] == "").sum())
    if bad:
        log(f"  ⚠ {fname}：{bad} 行地区为空，已跳过（避免生成 nan 目录）")
    data = data[data["__area__"] != ""]
    if data.empty:
        log(f"  × {fname} 没有可导出的数据行")
        return 0

    # .xls 源文件也必须写成 .xlsx，否则 Excel 打开会报格式不符
    written_paths = []
    for area_str, area_df in data.groupby("__area__", sort=True):
        area_str = str(area_str).zfill(3)
        # 文件夹：地区码 + 县区名称（如 002北湖区）；文件名：地区码 + 科目（如 002化学）
        county = COUNTY_NAMES.get(area_str, AREA_UNKNOWN_SUFFIX)
        folder = Path(out_root) / f"{area_str}{county}"
        try:
            folder.mkdir(parents=True, exist_ok=True)
        except Exception as e:
            log(f"  × 目录创建失败 {folder}：{e}")
            continue
        out_stem = OUT_FILE_FMT.format(area=area_str, subject=subject)
        save_path = folder / f"{out_stem}.xlsx"

        rows_out = []
        rows_out.append([f"{SUBJECT_TITLE_NAMES.get(subject, subject)}学科阅卷账号"]
                        + [""] * (len(exist_cols) - 1))
        rows_out.append(list(exist_cols))

        acc_fix = ""
        if ACCOUNT_COL in area_df.columns and len(area_df) > 0:
            acc_fix = normalize_account(area_df.iloc[0][ACCOUNT_COL])
        row3_map = {
            ACCOUNT_COL: acc_fix,
            TARGET_COL: ROW3_QUESTION,
            IDENTITY_COL: ROW3_IDENTITY,
            AREA_COL: area_str,
            ADDRESS_COL: ROW3_ADDRESS,
        }
        rows_out.append([row3_map.get(c, "") for c in exist_cols])

        for idx, (_, r) in enumerate(area_df.iterrows()):
            if idx == 0:                       # 原逻辑：跳过分组第一行
                continue
            row = []
            for c in exist_cols:
                if c not in r.index:
                    row.append("")
                elif c == ACCOUNT_COL:
                    row.append(fix_data_account(r[c]))   # 首位科目代码 → 1
                else:
                    row.append(r[c])
            rows_out.append(row)

        # 固定需求：第 4 行第 2 列 = 第 5 行第 2 列（按真实列位置定位）
        if len(rows_out) >= 5 and TARGET_COL in exist_cols:
            qi = exist_cols.index(TARGET_COL)
            rows_out[3][qi] = rows_out[4][qi]

        try:
            write_sheet(rows_out, exist_cols, save_path)
            written_paths.append(save_path)
            log(f"    ✔ 地区 {area_str} → {save_path}（{len(rows_out)} 行）")
        except Exception as e:
            log(f"    × 地区 {area_str} 导出失败：{e}")
    return written_paths


def _disp_width(value):
    """按「中文占 2 个字符」估算显示宽度。"""
    return sum(2 if ord(ch) > 0x2E80 else 1 for ch in str(value))


def write_sheet(rows_out, headers, save_path):
    """写出 xlsx：标题行合并居中、正文居中、字号与列宽对齐标准表。

    列宽以标准表宽度（STD_COL_WIDTHS）为基准，某个单元格内容更长时
    自动加宽，保证「所阅题号」这类长文本能完整显示。
    边框：第 2 行起每个单元格四边实线（thin），第 1 行标题不画框——与标准表一致。
    """
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, Side
    from openpyxl.utils import get_column_letter

    thin = Side(style="thin")
    box = Border(left=thin, right=thin, top=thin, bottom=thin)

    ncol = max(len(headers), 1)
    wb = Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    ws.sheet_format.defaultRowHeight = ROW_HEIGHT

    for r, row in enumerate(rows_out, start=1):
        for c in range(1, ncol + 1):
            v = row[c - 1] if (c - 1) < len(row) else None
            if isinstance(v, float) and v != v:            # NaN → 空单元格
                v = None
            cell = ws.cell(row=r, column=c, value=v)
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.font = Font(size=TITLE_FONT_SIZE if r == 1 else BODY_FONT_SIZE)
            if r >= 2:                                     # 标题行不画框
                cell.border = box
    if ncol > 1:
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncol)

    for i, h in enumerate(headers, start=1):
        widest = _disp_width(h)
        for row in rows_out[1:]:
            if (i - 1) < len(row):
                v = row[i - 1]
                if v is None or (isinstance(v, float) and v != v):
                    continue
                widest = max(widest, _disp_width(v))
        ws.column_dimensions[get_column_letter(i)].width = max(
            STD_COL_WIDTHS.get(h, 9.0), float(widest))

    # 空列沿用标准表默认宽度 9
    ws.sheet_format.defaultColWidth = 9.0
    ws.column_dimensions[get_column_letter(ncol + 1)].width = 9.0

    # 打印页面设置（导出 PDF 用）：A4 纵向、按宽度缩放到 1 页、水平居中、窄边距
    # 注意：必须在文件里写好，不能用 Excel COM 设（无默认打印机时报错）
    from openpyxl.worksheet.page import PageMargins
    from openpyxl.worksheet.properties import PageSetupProperties
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    ws.page_setup.orientation = "portrait"
    ws.page_setup.paperSize = PDF_PAPER_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.page_margins = PageMargins(left=0.1181, right=0.1181, top=0.1181, bottom=0.1181,
                                  header=0.2, footer=0.2)
    ws.print_options.horizontalCentered = PDF_HCENTER   # 表格在页面上水平居中
    # 每页都重复表头：第 1、2 行（标题行 + 列名行）作为打印标题行
    if PDF_REPEAT_TITLE_ROWS and len(rows_out) >= 2:
        ws.print_title_rows = f"1:{min(PDF_TITLE_ROWS, len(rows_out))}"

    wb.save(save_path)


def _pick_pdf_printer():
    """挑一个支持 A4 的 PDF 打印机，返回 (目标打印机, 原默认打印机)。"""
    try:
        import win32print
    except Exception:
        return None, None
    try:
        flags = win32print.PRINTER_ENUM_LOCAL | win32print.PRINTER_ENUM_CONNECTIONS
        names = [p[2] for p in win32print.EnumPrinters(flags)]
    except Exception:
        return None, None
    old = None
    try:
        old = win32print.GetDefaultPrinter()
    except Exception:
        pass
    for cand in PDF_PRINTER_CANDIDATES:
        if cand in names:
            return cand, old
    return None, old


def export_pdf_via_excel(xlsx_paths, log):
    """用本机 Excel 把每份 xlsx 另存为同名 PDF（标准 PDF 就是这么来的）。

    页面设置（A4 纵向、按宽度缩放到 1 页、窄边距）写在 xlsx 里，
    COM 只负责打开 → 导出。若本机默认打印机是标签机之类的小幅面设备，
    会盖掉纸张大小，所以导出期间临时改成 PDF 打印机，导完立刻还原。
    """
    if not xlsx_paths:
        return 0
    try:
        import win32com.client as win32
    except Exception as e:
        log(f"  ⚠ 未安装 pywin32，跳过 PDF 输出：{e}")
        return 0

    # 本函数跑在工作线程里，必须先初始化 COM，否则 Excel 调用会报
    # 「尚未调用 CoInitialize」
    pythoncom = None
    try:
        import pythoncom
        pythoncom.CoInitialize()
    except Exception as e:
        log(f"  ⚠ COM 初始化失败，跳过 PDF 输出：{e}")
        pythoncom = None

    app = None
    for pid in ("Excel.Application", "KWPS.Application"):
        try:
            app = win32.gencache.EnsureDispatch(pid)
            break
        except Exception:
            try:
                app = win32.Dispatch(pid)
                break
            except Exception:
                app = None
    if app is None:
        log("  ⚠ 本机没有可用的 Excel/WPS，跳过 PDF 输出（xlsx 已正常导出）")
        if pythoncom is not None:
            try:
                pythoncom.CoUninitialize()
            except Exception:
                pass
        return 0

    switched_from = None
    target, old = _pick_pdf_printer()
    if target and old and target != old:
        try:
            import win32print
            win32print.SetDefaultPrinter(target)
            switched_from = old
            log(f"    · 导出期间临时默认打印机：「{old}」→「{target}」（导完还原）")
        except Exception as e:
            log(f"    · 默认打印机切换失败，纸张可能不对：{e}")

    try:
        app.Visible = False
        app.DisplayAlerts = False
    except Exception:
        pass

    done = 0
    try:
        for i, p in enumerate(xlsx_paths, 1):
            src = os.path.abspath(str(p))
            dst = os.path.splitext(src)[0] + ".pdf"
            wb = None
            try:
                wb = app.Workbooks.Open(src)
                # 页面设置已在 xlsx 里写好，这里不再碰 PageSetup
                # （本机无默认打印机时，COM 设 PaperSize 会直接报错）
                wb.ExportAsFixedFormat(0, dst)          # 0 = xlTypePDF
                done += 1
                if i % 10 == 0 or i == len(xlsx_paths):
                    log(f"    · PDF 进度 {i}/{len(xlsx_paths)}")
            except Exception as e:
                log(f"    × PDF 输出失败 {os.path.basename(src)}：{type(e).__name__} {e}")
            finally:
                if wb is not None:
                    try:
                        wb.Close(SaveChanges=False)
                    except Exception:
                        pass
    finally:
        try:
            app.Quit()
        except Exception:
            pass
        if switched_from:
            try:
                import win32print
                win32print.SetDefaultPrinter(switched_from)
                log(f"    · 默认打印机已还原：「{switched_from}」")
            except Exception as e:
                log(f"    ⚠ 默认打印机还原失败，请手动改回「{switched_from}」：{e}")
        if pythoncom is not None:
            try:
                pythoncom.CoUninitialize()
            except Exception:
                pass
    return done


# --------------------------------------------------------------------------
# 二、界面
# --------------------------------------------------------------------------

# ---------------- 高分屏（2K/4K）适配 ----------------
UI_SCALE = 1.0          # 相对 96 DPI 的缩放倍数，main() 里按实际 DPI 计算


def enable_dpi_awareness():
    """声明本进程支持高 DPI。

    不声明的话，Windows 会把窗口当位图整体拉伸（2K 200% 缩放下字会发虚），
    声明后由 Tk 自己按 DPI 渲染，界面才是高清的。
    返回相对 96 DPI 的缩放倍数。
    """
    global UI_SCALE
    scale = 1.0
    if sys.platform != "win32":
        UI_SCALE = scale
        return scale
    try:
        import ctypes
        try:
            # 首选：每显示器 DPI 感知（Win10 1703+），多屏不同缩放也不会糊
            ctypes.windll.user32.SetProcessDpiAwarenessContext(ctypes.c_void_p(-4))
        except Exception:
            try:
                ctypes.windll.shcore.SetProcessDpiAwareness(2)      # PER_MONITOR
            except Exception:
                ctypes.windll.user32.SetProcessDPIAware()           # 老系统兜底
    except Exception:
        pass
    # 声明之后读 DPI 才是真实值（96 → 100%，192 → 200%）
    try:
        import ctypes
        dpi = 0
        try:
            dpi = ctypes.windll.user32.GetDpiForSystem()
        except Exception:
            dpi = 0
        if not dpi:
            hdc = ctypes.windll.user32.GetDC(0)
            dpi = ctypes.windll.gdi32.GetDeviceCaps(hdc, 88)        # LOGPIXELSX
            ctypes.windll.user32.ReleaseDC(0, hdc)
        if dpi:
            scale = dpi / 96.0
    except Exception:
        pass
    UI_SCALE = scale
    return scale


def sp(n):
    """把 96 DPI 下的像素尺寸换算成当前缩放下的尺寸（用于窗口/间距）。"""
    return int(round(n * UI_SCALE))


def _install_fonts(root):
    """统一界面字体：微软雅黑（中文清晰）+ Consolas（日志等宽）。

    字号用磅，Tk 会随 DPI 自动换算，所以这里不用手动乘缩放倍数。
    """
    import tkinter.font as tkfont
    for name, family, size in (
        ("TkDefaultFont", UI_FONT_FAMILY, UI_FONT_SIZE),
        ("TkTextFont", UI_FONT_FAMILY, UI_FONT_SIZE),
        ("TkMenuFont", UI_FONT_FAMILY, UI_FONT_SIZE),
        ("TkHeadingFont", UI_FONT_FAMILY, UI_FONT_SIZE),
        ("TkTooltipFont", UI_FONT_FAMILY, UI_FONT_SIZE),
    ):
        try:
            tkfont.nametofont(name).configure(family=family, size=size)
        except Exception:
            pass
    try:
        tkfont.nametofont("TkFixedFont").configure(family=LOG_FONT_FAMILY,
                                                   size=LOG_FONT_SIZE)
    except Exception:
        pass
    try:
        root.option_add("*TCombobox*Listbox.font", (UI_FONT_FAMILY, UI_FONT_SIZE))
    except Exception:
        pass
    # 让 ttk 控件也用上设定好的字体，并按缩放给足行高
    # 注意：Treeview 的行高只能通过 style.configure 设置，
    #       option_add("*Treeview*rowheight") 是无效的（会让文字被上下切掉）
    try:
        from tkinter import ttk
        style = ttk.Style(root)
        base = (UI_FONT_FAMILY, UI_FONT_SIZE)
        for cls in ("TLabel", "TButton", "TCheckbutton", "TRadiobutton",
                    "TLabelframe.Label", "TNotebook.Tab", "TEntry",
                    "TCombobox", "Treeview", "Treeview.Heading", "TProgressbar"):
            try:
                style.configure(cls, font=base)
            except Exception:
                pass
        style.configure("Treeview", rowheight=sp(26))
        style.configure("Treeview.Heading", font=base)
    except Exception:
        pass



def _preview_rows(items_map):
    """预览用的数据结构：{科目名: [(题块号或None, 小题名称), ...]}"""
    out = {}
    for sub, items, block_map in items_map.values():
        if block_map:
            rows = list(block_map.items())
            used = set(block_map.values())
            rows += [(None, n) for n in items if n not in used]
        else:
            rows = [(None, n) for n in items]
        out[sub] = rows
    return out


class _QueueWriter:
    """把 print 的输出也送进界面日志（pythonw 下 sys.stdout 本来是 None）。"""

    def __init__(self, q):
        self.q = q

    def write(self, s):
        if s:
            self.q.put(("log", s))

    def flush(self):
        pass


class CzzkApp:
    def __init__(self, root):
        self.root = root
        self.q = queue.Queue()
        self.pdf_files = []
        self.excel_files = []
        self.items_map = {}
        self.cancel = threading.Event()
        self.busy = False

        root.title("中考阅卷账号拆分工具（窗口版）")
        # 窗口尺寸按 DPI 缩放（2K 200% 下窗口和控件同步放大，不会挤成一小条）
        root.geometry(f"{sp(UI_BASE_W)}x{sp(UI_BASE_H)}")
        root.minsize(sp(880), sp(580))
        # 居中显示，高分屏下不会贴在左上角
        try:
            root.update_idletasks()
            sw, sh = root.winfo_screenwidth(), root.winfo_screenheight()
            w, h = sp(UI_BASE_W), sp(UI_BASE_H)
            root.geometry(f"{w}x{h}+{max(0, (sw - w) // 2)}+{max(0, (sh - h) // 3)}")
        except Exception:
            pass
        self.out_dir = tk.StringVar(value=str(BASE_DIR / DEFAULT_OUT_DIR))
        self.opt_dedup = tk.BooleanVar(value=True)
        self.opt_sort = tk.BooleanVar(value=True)

        self._build()
        root.protocol("WM_DELETE_WINDOW", self._on_close)
        root.report_callback_exception = self._tk_error
        self._attach_logging()
        self.root.after(80, self._drain)

    # ---------------- 界面搭建 ----------------
    def _build(self):
        root = self.root
        root.columnconfigure(0, weight=1)
        root.rowconfigure(1, weight=1)

        top = ttk.Frame(root, padding=(sp(10), sp(8), sp(10), sp(4)))
        top.grid(row=0, column=0, sticky="ew")
        top.columnconfigure(1, weight=1)

        ttk.Label(top, text="① 科目 PDF：").grid(row=0, column=0, sticky="w")
        self.lbl_pdf = ttk.Label(top, text="未选择", foreground="#888888")
        self.lbl_pdf.grid(row=0, column=1, sticky="w", padx=(0, sp(8)))
        ttk.Button(top, text="选择 PDF 文件", width=16,
                   command=self.choose_pdf).grid(row=0, column=2, sticky="e")

        ttk.Label(top, text="② 科目 Excel：").grid(row=1, column=0, sticky="w",
                                                   pady=(sp(4), 0))
        self.lbl_xls = ttk.Label(top, text="未选择", foreground="#888888")
        self.lbl_xls.grid(row=1, column=1, sticky="w", padx=(0, sp(8)), pady=(sp(4), 0))
        ttk.Button(top, text="选择 Excel 文件", width=16,
                   command=self.choose_excel).grid(row=1, column=2, sticky="e",
                                                   pady=(sp(4), 0))

        ttk.Label(top, text="③ 输出目录：").grid(row=2, column=0, sticky="w",
                                                 pady=(sp(4), 0))
        ttk.Entry(top, textvariable=self.out_dir).grid(row=2, column=1, sticky="ew",
                                                       padx=(0, sp(8)), pady=(sp(4), 0))
        ttk.Button(top, text="浏览…", width=16,
                   command=self.choose_dir).grid(row=2, column=2, sticky="e",
                                                 pady=(sp(4), 0))

        opt = ttk.Frame(top)
        opt.grid(row=3, column=0, columnspan=3, sticky="w", pady=(sp(6), 0))
        ttk.Checkbutton(opt, text="去掉连续重复的小题名称",
                        variable=self.opt_dedup).grid(row=0, column=0, sticky="w")
        ttk.Checkbutton(opt, text="题号按数值顺序配对（推荐）",
                        variable=self.opt_sort).grid(row=0, column=1, sticky="w",
                                                     padx=(sp(16), 0))

        paned = ttk.Panedwindow(root, orient="horizontal")
        paned.grid(row=1, column=0, sticky="nsew", padx=sp(10), pady=(0, sp(4)))

        left = ttk.Labelframe(paned, text="识别结果预览（小题名称）", padding=sp(4))
        left.columnconfigure(0, weight=1)
        left.rowconfigure(0, weight=1)
        self.tree = ttk.Treeview(left, show="tree", selectmode="browse")
        self.tree.grid(row=0, column=0, sticky="nsew")
        tsb = ttk.Scrollbar(left, orient="vertical", command=self.tree.yview)
        tsb.grid(row=0, column=1, sticky="ns")
        self.tree.configure(yscrollcommand=tsb.set)
        # 高分行高在 _install_fonts 里按缩放设置；这里给预览列留足宽度
        self.tree.column("#0", width=sp(300), minwidth=sp(200), stretch=True)
        paned.add(left, weight=2)

        right = ttk.Labelframe(paned, text="运行日志", padding=sp(4))
        right.columnconfigure(0, weight=1)
        right.rowconfigure(0, weight=1)
        self.txt = tk.Text(right, wrap="word", height=10, state="disabled",
                           font=(LOG_FONT_FAMILY, LOG_FONT_SIZE), background="#FBFBFB")
        self.txt.grid(row=0, column=0, sticky="nsew")
        lsb = ttk.Scrollbar(right, orient="vertical", command=self.txt.yview)
        lsb.grid(row=0, column=1, sticky="ns")
        self.txt.configure(yscrollcommand=lsb.set)
        self.txt.tag_configure("ok", foreground="#0A7A0A")
        self.txt.tag_configure("warn", foreground="#B07000")
        self.txt.tag_configure("err", foreground="#C00000")
        paned.add(right, weight=3)

        bottom = ttk.Frame(root, padding=(sp(10), 0, sp(10), sp(8)))
        bottom.grid(row=2, column=0, sticky="ew")
        bottom.columnconfigure(5, weight=1)

        self.btn_prev = ttk.Button(bottom, text="① 仅识别 PDF（先核对）", width=22,
                                   command=self.preview_only)
        self.btn_prev.grid(row=0, column=0)
        self.btn_run = ttk.Button(bottom, text="② 开始处理并导出", width=18,
                                  command=self.start)
        self.btn_run.grid(row=0, column=1, padx=(sp(6), 0))
        self.btn_stop = ttk.Button(bottom, text="停止", width=8,
                                   command=self.stop, state="disabled")
        self.btn_stop.grid(row=0, column=2, padx=(sp(6), 0))
        ttk.Button(bottom, text="打开输出目录", width=14,
                   command=self.open_out).grid(row=0, column=3, padx=(sp(6), 0))
        ttk.Button(bottom, text="清空日志", width=10,
                   command=self.clear_log).grid(row=0, column=4, padx=(sp(6), 0))

        self.pb = ttk.Progressbar(bottom, mode="indeterminate", length=sp(130))
        self.pb.grid(row=0, column=5, sticky="e", padx=(sp(10), sp(10)))
        self.status = ttk.Label(bottom, text="就绪", foreground="#444444")
        self.status.grid(row=0, column=6, sticky="e")

    def _attach_logging(self):
        class Handler(logging.Handler):
            def __init__(self, q):
                super().__init__(logging.WARNING)
                self.q = q

            def emit(self, record):
                try:
                    self.q.put(("log", "      ⚠ " + self.format(record) + "\n"))
                except Exception:
                    pass

        h = Handler(self.q)
        h.setFormatter(logging.Formatter("%(name)s: %(message)s"))
        for name in ("pdfminer", "pdfplumber", "pypdfium2"):
            lg = logging.getLogger(name)
            lg.addHandler(h)
            lg.setLevel(logging.WARNING)

    # ---------------- 选择文件 ----------------
    def _ask(self, title, filetypes):
        return list(filedialog.askopenfilenames(parent=self.root, title=title,
                                                filetypes=filetypes))

    def choose_pdf(self):
        fs = self._ask("第一步：选择全部科目 PDF", [("PDF 文件", "*.pdf"), ("所有文件", "*.*")])
        if not fs:
            return
        self.pdf_files = fs
        subs = []
        for f in fs:
            s = get_subject(os.path.basename(f))
            subs.append(s or "?" + os.path.basename(f))
        self.lbl_pdf.configure(text=f"{len(fs)} 个：{', '.join(subs)}", foreground="#000000")

    def choose_excel(self):
        fs = self._ask("第二步：选择全部科目 Excel",
                       [("Excel 文件", "*.xls *.xlsx *.xlsm"), ("所有文件", "*.*")])
        if not fs:
            return
        self.excel_files = fs
        self.lbl_xls.configure(text=f"{len(fs)} 个：{', '.join(os.path.basename(f) for f in fs)}",
                               foreground="#000000")

    def choose_dir(self):
        d = filedialog.askdirectory(parent=self.root, title="选择输出目录",
                                    initialdir=self.out_dir.get() or str(BASE_DIR))
        if d:
            self.out_dir.set(d)

    def open_out(self):
        p = Path(self.out_dir.get().strip() or DEFAULT_OUT_DIR)
        if not p.is_absolute():
            p = BASE_DIR / p
        try:
            p.mkdir(parents=True, exist_ok=True)
            os.startfile(str(p))          # noqa: S606
        except Exception as e:
            messagebox.showerror("打开失败", f"{p}\n{e}", parent=self.root)

    # ---------------- 日志 ----------------
    def log(self, msg=""):
        self.q.put(("log", str(msg) + "\n"))

    def _append_log(self, s):
        t = self.txt
        t.configure(state="normal")
        if "✔" in s:
            t.insert("end", s, "ok")
        elif "⚠" in s:
            t.insert("end", s, "warn")
        elif s.lstrip().startswith("×"):
            t.insert("end", s, "err")
        else:
            t.insert("end", s)
        if int(t.index("end-1c").split(".")[0]) > 4000:   # 日志别无限涨
            t.delete("1.0", "500.0")
        t.see("end")
        t.configure(state="disabled")

    def clear_log(self):
        self.txt.configure(state="normal")
        self.txt.delete("1.0", "end")
        self.txt.configure(state="disabled")

    def _fill_tree(self, items_map):
        """预览：科目 → 「评卷题块 → 小题名称」"""
        self.tree.delete(*self.tree.get_children())
        for sub, rows in items_map.items():
            node = self.tree.insert("", "end", text=f"{sub}（{len(rows)} 个）", open=True)
            for i, row in enumerate(rows, 1):
                if isinstance(row, (tuple, list)) and len(row) == 2:
                    block, name = row
                else:
                    block, name = None, row
                text = f"    {block} → {name}" if block else f"    [{i}] {name}"
                self.tree.insert(node, "end", text=text)
        if not items_map:
            self.tree.insert("", "end", text="（无识别结果）")

    # ---------------- 线程 ↔ 界面 ----------------
    def _drain(self):
        try:
            while True:
                kind, payload = self.q.get_nowait()
                if kind == "log":
                    self._append_log(payload)
                elif kind == "items":
                    self._fill_tree(payload)
                elif kind == "done":
                    self._on_done(*payload)
                elif kind == "preview_done":
                    self._set_busy(False)
                    self.status.configure(text=f"识别完成：{payload} 个科目，请核对左侧预览")
                elif kind == "error":
                    self._set_busy(False)
                    self.status.configure(text="出错")
                    messagebox.showerror("运行错误",
                                         f"程序出错：\n\n{payload}", parent=self.root)
        except queue.Empty:
            pass
        self.root.after(80, self._drain)

    def _set_busy(self, busy):
        self.busy = busy
        for b in (self.btn_run, self.btn_prev):
            b.configure(state="disabled" if busy else "normal")
        self.btn_stop.configure(state="normal" if busy else "disabled")
        if busy:
            self.pb.start(60)
        else:
            self.pb.stop()

    def _on_done(self, ok_files, out_files):
        self._set_busy(False)
        self.status.configure(text=f"完成：处理 {ok_files} 个文件，导出 {out_files} 个")
        p = Path(self.out_dir.get().strip() or DEFAULT_OUT_DIR)
        if not p.is_absolute():
            p = BASE_DIR / p
        messagebox.showinfo("完成",
                            f"处理完成。\n\n成功处理 {ok_files} 个 Excel\n"
                            f"共导出 {out_files} 个文件\n输出目录：{p}",
                            parent=self.root)

    def _tk_error(self, exc, val, tb):
        msg = "".join(traceback.format_exception(exc, val, tb))
        self._append_log("\n界面异常：\n" + msg)
        messagebox.showerror("界面异常", msg, parent=self.root)

    # ---------------- 运行 ----------------
    def start(self):
        if self.busy:
            return
        if _missing:
            messagebox.showerror("缺少依赖",
                                 "缺少库：" + "、".join(_missing) +
                                 "\n\n请在命令行执行：\n"
                                 "py -3.11 -m pip install pandas openpyxl xlrd pdfplumber",
                                 parent=self.root)
            return
        if not self.pdf_files:
            messagebox.showwarning("提示", "请先选择科目 PDF 文件", parent=self.root)
            return
        if not self.excel_files:
            messagebox.showwarning("提示", "请先选择科目 Excel 文件", parent=self.root)
            return
        out_raw = self.out_dir.get().strip() or DEFAULT_OUT_DIR
        out_root = Path(out_raw)
        if not out_root.is_absolute():
            out_root = BASE_DIR / out_root
        opts = {
            "pdfs": list(self.pdf_files),
            "excels": list(self.excel_files),
            "out_root": out_root,
            "dedup": bool(self.opt_dedup.get()),
            "sort_numeric": bool(self.opt_sort.get()),
        }
        self.cancel.clear()
        self.clear_log()
        self._set_busy(True)
        self.status.configure(text="处理中…")
        threading.Thread(target=self._worker, args=(opts,), daemon=True).start()

    def stop(self):
        if self.busy:
            self.cancel.set()
            self.log("…已请求停止，正在收尾")

    # ---- 只识别 PDF，先核对 ----
    def preview_only(self):
        if self.busy:
            return
        if _missing:
            messagebox.showerror("缺少依赖",
                                 "缺少库：" + "、".join(_missing) +
                                 "\n\n请在命令行执行：\n"
                                 "py -3.11 -m pip install pandas openpyxl xlrd pdfplumber",
                                 parent=self.root)
            return
        if not self.pdf_files:
            messagebox.showwarning("提示", "请先选择科目 PDF 文件", parent=self.root)
            return
        self.cancel.clear()
        self.clear_log()
        self._set_busy(True)
        self.status.configure(text="识别 PDF 中…")
        threading.Thread(target=self._preview_worker,
                         args=(list(self.pdf_files), bool(self.opt_dedup.get())),
                         daemon=True).start()

    def _preview_worker(self, pdfs, dedup):
        try:
            log = self.log
            log("=" * 66 + "\n【只识别】读取 PDF，提取「评卷题块 → 小题名称」")
            items_map = self._read_all_pdfs(pdfs, dedup, log)
            self.q.put(("items", _preview_rows(items_map)))
            self.q.put(("preview_done", len(items_map)))
        except Exception:
            self.q.put(("error", traceback.format_exc()))

    def _read_all_pdfs(self, pdfs, dedup, log):
        """读取全部 PDF，返回 {科目key: (科目名, [名称], {题块号: 名称})}。"""
        items_map = {}
        for p in pdfs:
            if self.cancel.is_set():
                break
            base = os.path.basename(p)
            sub = get_subject(base)
            if not sub:
                log(f"  × 无法从文件名识别科目，跳过：{base}")
                continue
            cands = subject_candidates(base)
            if len(cands) > 1:
                log(f"    ⚠ 文件名里有多个科目词 {cands}，按「{sub}」处理，请确认")
            key = canonical_subject(sub)
            if key != sub:
                log(f"  · 科目归一化：「{sub}」→「{key}」")
            log(f"  · 读取 {base}")
            items, block_map = read_pdf(p, log, dedup)
            if not items:
                log("    ⚠ 没提取到小题名称，该科目将不做替换")
                continue
            log(f"    ✔ {sub}：{len(items)} 个 → {items}")
            if key in items_map:
                log(f"    ⚠ 已存在同科目「{key}」的 PDF（{items_map[key][0]}），本次覆盖它")
            items_map[key] = (sub, items, block_map)
            # 读到一个科目就先送预览，能边跑边核对
            self.q.put(("items", _preview_rows(items_map)))
        return items_map

    def _worker(self, opts):
        try:
            self._pipeline(opts)
        except Exception:
            self.q.put(("error", traceback.format_exc()))

    def _pipeline(self, opts):
        log = self.log
        pdfs, excels = opts["pdfs"], opts["excels"]
        out_root, dedup = opts["out_root"], opts["dedup"]
        sort_numeric = opts["sort_numeric"]

        log("=" * 66)
        log(f"PDF {len(pdfs)} 个，Excel {len(excels)} 个")
        log(f"输出目录：{out_root}")

        # ---- 第一步：PDF ----
        log("\n【第一步】读取 PDF，提取「评卷题块 → 小题名称」")
        items_map = self._read_all_pdfs(pdfs, dedup, log)

        log(f"\n  成功加载的科目："
            f"{ {v[0]: len(v[1]) for v in items_map.values()} }")
        if any(v[2] for v in items_map.values()):
            log("  已按「评卷题块 → 小题名称」建立对应关系，题号将按题块号精确替换")
        else:
            log("  ⚠ 没读到评卷题块号，只能按出现顺序配对，请核对预览")
        if not items_map:
            log("\n  × 没有识别到任何科目，停止。")
            self.q.put(("done", (0, 0)))
            return

        # ---- 第二步：Excel ----
        log("\n【第二步】读取 Excel 并替换题号")
        processed = []
        for f in excels:
            if self.cancel.is_set():
                break
            res = process_excel_raw(f, items_map, log, sort_numeric)
            if res:
                processed.append((res[0], res[1], os.path.basename(f)))

        if not processed:
            log("\n没有可导出的文件。")
            self.q.put(("done", (0, 0)))
            return

        # ---- 第三步：拆分导出 ----
        log("\n【第三步】按地区拆分导出")
        written = 0
        all_paths = []
        for df, subj, fname in processed:
            if self.cancel.is_set():
                break
            log(f"\n  ── {fname}")
            paths = split_export(df, subj, fname, out_root, log)
            all_paths.extend(paths)
            written += len(paths)

        # ---- 第四步：PDF ----
        pdf_done = 0
        if EXPORT_PDF and all_paths and not self.cancel.is_set():
            log("\n【第四步】导出 PDF（调用本机 Excel 打印，文件多时会慢一些）")
            pdf_done = export_pdf_via_excel(all_paths, log)
            log(f"  PDF 完成 {pdf_done}/{len(all_paths)} 个")
        elif not EXPORT_PDF:
            log("\n（配置里 EXPORT_PDF = False，本次不输出 PDF）")

        log("\n" + "=" * 66)
        log(("已停止。 " if self.cancel.is_set() else "") +
            f"处理 {len(processed)} 个 Excel，导出 {written} 个 xlsx"
            + (f"、{pdf_done} 个 PDF" if EXPORT_PDF else ""))
        self.q.put(("items", _preview_rows(items_map)))
        self.q.put(("done", (len(processed), written)))

    def _on_close(self):
        if self.busy and not messagebox.askokcancel("退出", "正在处理，确定退出吗？",
                                                    parent=self.root):
            return
        self.cancel.set()
        self.root.destroy()


def main():
    # 必须在创建 Tk 之前声明 DPI 感知，否则 2K/4K 屏下整窗被位图拉伸、字发虚
    global UI_SCALE
    UI_SCALE = enable_dpi_awareness()

    root = tk.Tk()
    try:
        style = ttk.Style()
        if "vista" in style.theme_names():
            style.theme_use("vista")
    except Exception:
        pass
    # 换主题会重置样式，所以字体必须放在 theme_use 之后
    _install_fonts(root)
    app = CzzkApp(root)
    if _missing:
        root.after(300, lambda: messagebox.showerror(
            "缺少依赖",
            "缺少库：" + "、".join(_missing) +
            "\n\n请在命令行执行：\npy -3.11 -m pip install pandas openpyxl xlrd pdfplumber",
            parent=root))
    # pythonw 下 print 没有去处，这里把它接到界面日志
    sink = _QueueWriter(app.q)
    sys.stdout = sink
    sys.stderr = sink
    root.mainloop()


if __name__ == "__main__":
    main()