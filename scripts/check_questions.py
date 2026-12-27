#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
check_questions.py — 评课报告附录 J「教师课堂提问梳理与评价」校验脚本（class-observe-eval 配套）

用途
    对生成的评课报告 Markdown 做结构化校验，共 15 项：
      1  附录 J 区域存在          2  提问可梳理度等级
      3  逐问表序号从 1 连续      4  逐问表列数与表头一致
      5  逐问有建议             6  单元格字数（按列设上限：原问不限、应答 45、建议 75）
      7  原问溯源（需 --source）  8  禁用词（分数/等第排名/否定标签/理想比例）
      9  建议动作取值             10 认知层级取值（全称或简称）
      11 合并行合规（仅非认知短问，≤3 个序号） 12 深评卡数量 2–3 张（甲级）
      13 整体画像存在             14 内部标记泄露（附录 J 区域内）
      15 逐问表只有一个表头（v3.4.1）
      16 ★必改数量 ≤3（v3.7.1，仅 --key）  17 序号引用合规（v3.7.1，仅 --key）
    v3.4.1 起梳理表与评价表合并为一张五列表（序号/教师原问/层级/学生应答→教师接应/可取与可改），
    该表按表头识别为 J-1C；旧格式（J-1 梳理表 + J-2 评价表）仍可校验，用于复核历史报告。
    区域界定与表格定位均容错：附录 J 起始标题支持「### J. …」「### J …」「## 附录 J …」等变体；
    找不到起始标题时退回全文按表头查找。丙级/丁级为降级输出，3–9 项标 SKIP。

用法
    python3 check_questions.py <报告.md> [--source <课堂输入原文.md>] [--whole] [--json] [--selftest]

    --source    提供听课记录/转写原文时，执行「原问溯源」检查
    --whole     禁用词检查扩大到全文（默认只查附录 J 区域）
    --json      输出 JSON 明细：{file, summary{fail,warn}, checks[{id,name,status,message,details[]}]}
    --selftest  运行内置自测（不要求位置参数）

退出码
    0 = 无 FAIL；1 = 有 FAIL（自测失败同为 1）；2 = 用法错误 / 文件不存在 / 无法解析

仅依赖 Python 标准库，兼容 Python 3.8+。
"""

import argparse
import difflib
import json
import os
import re
import shutil
import sys
import tempfile
import unicodedata
from collections import Counter

SCRIPT_VERSION = "1.2"

# ================================================================ 常量与正则

# 每个检查项最多在人类可读输出中展示的明细条数
MAX_DETAILS_SHOWN = 12

# --- 标题 / 表格识别 ---------------------------------------------------------
HEADING_RE = re.compile(r'^(#{1,6})\s*(.*?)\s*#*\s*$')
SEP_RE = re.compile(r'^\s*\|?\s*:?-{3,}:?\s*(?:\|\s*:?-{3,}:?\s*)*\|?\s*$')
FENCE_RE = re.compile(r'^\s*(```|~~~)')

# 附录 J 的子节标题（J-0 … J-9），如「#### J-1 提问梳理表」「### J1」「附录 J-2」
J_SUB_RE = re.compile(r'^(?:附录\s*)?J\s*[-–—_．.]*\s*([0-9０-９])')
# 附录 J 区域起始标题：「J」后不能紧跟字母数字（排除 J-1），允许「附录 J」「J.」「J：」等
J_START_RE = re.compile(r'^(?:附录\s*)?J(?![0-9A-Za-z])')
J_START_BARE_RE = re.compile(r'^(?:附录\s*)?J\s*[\.．、:：]?\s*(?:[（(][^）)]*[）)])?\s*$')
# v3.7.0：报告内附录改功能分组命名、取消字母编号，「教师课堂提问」即原附录 J 区域
J_NEW_START_RE = re.compile(r'^教师课堂提问\s*$')
J_NEW_SUB_RE = re.compile(r'^(?:导读|逐问表|逐问梳理与评价|重点问句深评|提问整体画像)\s*$')

# v3.7.1：关键问句模式（--key）。报告只列 8–12 个关键问句，不要求序号连续、不允许合并行、★必改 ≤3
KEY_MODE = False

# 表头关键字（表格靠表头定位，不依赖标题文字）
J1_HEADER_KEYS = ('序号', '原问')            # 「教师原问」或「原问」
J1C_HEADER_KEYS = ('序号', '原问', '可取')   # v3.4.1 合并表：再加「可取与可改」
J2_HEADER_KEYS = ('序号', '评价', '建议')    # 旧格式评价表「优化建议」含「建议」

# --- 可梳理度等级 -------------------------------------------------------------
LEVEL_INFO = {
    '甲': ('甲级 逐句可还原', False),
    '乙': ('乙级 选择性记录', False),
    '丙': ('丙级 仅概括描述', True),
    '丁': ('丁级 无提问信息', True),
}
# (等级, 正则, 层级)：0 = 显式等级词；1 = 别称；2 = 弱线索
LEVEL_TERMS = [
    ('甲', re.compile(r'甲\s*级'), 0),
    ('乙', re.compile(r'乙\s*级'), 0),
    ('丙', re.compile(r'丙\s*级'), 0),
    ('丁', re.compile(r'丁\s*级'), 0),
    ('甲', re.compile(r'逐句可还原'), 1),
    ('乙', re.compile(r'选择性记录'), 1),
    ('丙', re.compile(r'仅概括描述'), 1),
    ('丁', re.compile(r'无提问信息'), 1),
    ('丁', re.compile(r'未做提问梳理'), 2),
    ('丙', re.compile(r'教师提问补充清单'), 2),
]
# 等级词前若紧邻这些「断言词」，可信度更高；若紧邻否定词则降低
ASSERT_RE = re.compile(r'(?:判定|定为|评为|等级|为|属|是|：|:|（|\()[\s*_]*$')
NEGATE_RE = re.compile(r'(?:不|非|未达|不到|无法|不是|仅|只|难|尚|够不上)[\u4e00-\u9fff]{0,2}$')

# --- 取值白名单 ---------------------------------------------------------------
ALLOWED_ACTIONS = ('保留', '加追问', '改写问句', '调整对象或留白', '合并或删减')
# v3.4.1 表内用短标：改写、留白、合并
ALLOWED_ACTION_SHORT = ('保留', '加追问', '改写', '留白', '合并', '删减')
ALLOWED_ACTION_ALL = ALLOWED_ACTIONS + ALLOWED_ACTION_SHORT
# 非认知问句的全称与简称
NON_COGNITIVE_ALL = ('组织管理', '确认求同', '征询意愿', '管', '确', '愿')
ALLOWED_COG_LEVELS = ('事实复述', '理解解释', '分析评价', '迁移创造', '组织管理', '确认求同', '征询意愿')
# v3.4.1 表内用简称，两套并列识别
ALLOWED_COG_SHORT = ('复述', '理解', '分析', '迁移', '管', '确', '愿')
NON_COGNITIVE = ('组织管理', '确认求同', '征询意愿')

# --- 深评卡 / J-4 --------------------------------------------------------------
# 「深评卡」与「第 X 问」之间允许空格、加粗符号、井号、引用符、间隔号、冒号、括号等变体
CARD_RE = re.compile(
    r'深评卡[\s\*#>·•・:：．.、,，\-—–~～()（）]*第?\s*(\d+)\s*问'   # 旧格式：深评卡 · 第 22 问
    r'|深评卡[^0-9\n]{0,30}?[（(]\s*第\s*(\d+)\s*问'                  # v3.7.1：深评卡 · 「问句缩略」（第 22 问｜环节）
)
J4_RE = re.compile(r'整体画像|结构描述|问题链')

# --- 禁用词 -------------------------------------------------------------------
BANNED_PATTERNS = [
    # 分数：数字 + 可选小数 + 「分」，排除「5 分钟」「3 组」「分层/分工/分析/分布/级别/段落/分歧」等
    ('分数', re.compile(r'(?<![\d.])\d+(?:\.\d+)?\s*分(?!\s*[钟组工析布层别段歧秒批之])')),
    ('得分/评分/打分', re.compile(r'得分|评分|打分')),
    ('等第与排名', re.compile(r'达标率|优秀率|合格率|及格率|理想比例|排名|第几名|优于平均|不合格|等第')),
    ('否定标签', re.compile(r'无效提问|低质|劣质|差评|糟糕')),
    # 理想比例：仅查「3-2-1 比例」及其连接符/后缀变体
    ('理想比例', re.compile(r'3\s*[-—–‑－~～:：至到]\s*2\s*[-—–‑－~～:：至到]\s*1\s*(?:的)?\s*(?:比例|原则|结构|分布|配比|占比)')),
]
# 否定语境（如 J-0 说明里的「不打分、不设等第、不做排名」）不算命中
NEG_WORDS_1 = ('不', '未', '无', '非', '零', '没', '没有', '避免', '禁止', '不得', '严禁', '拒绝', '反对', '勿')
NEG_VERBS_2 = ('据此', '做', '设', '进行', '给', '列', '评', '宜', '应', '用', '以', '据', '出现', '使用', '提倡', '主张')

# --- 内部标记泄露 -------------------------------------------------------------
LEAK_PATTERNS = [
    ('.md 文件名', re.compile(r'\.md(?![A-Za-z0-9])')),
    ('references/ 路径', re.compile(r'references/')),
    ('§ 符号', re.compile(r'§')),
    ('反引号', re.compile(r'`')),
    ('W-数字 编号', re.compile(r'(?<![A-Za-z])W-\d+')),
    ('C-数字 编号', re.compile(r'(?<![A-Za-z])C-\d+')),
    ('表 数字- 表号', re.compile(r'表\s*\d+\s*[-—–‑－]')),
    ('teacher_questioning', re.compile(r'teacher_questioning')),
    ('摘录卡', re.compile(r'摘录卡')),
]

# --- 溯源 ----------------------------------------------------------------------
FRAG_SPLIT_RE = re.compile(r'[/／]|…+|\.{2,}|[？?]|\n')
SEQ_TOKEN_SPLIT_RE = re.compile(r'(?:[、,，;；/／|＆&\s]+|and|or|和|及|与|兼)', re.I)
SEQ_RANGE_RE = re.compile(r'^(\d+)\s*[-–—~～－至到]\s*(\d+)$')


# ================================================================ 通用文本工具

def read_text(path):
    """读取文本文件：优先 UTF-8（兼容 BOM），失败时依次尝试 GB18030 / Latin-1。"""
    with open(path, 'rb') as f:
        raw = f.read()
    for enc in ('utf-8-sig', 'gb18030'):
        try:
            return raw.decode(enc)
        except UnicodeDecodeError:
            continue
    return raw.decode('latin-1')


BR_RE = re.compile(r'<br\s*/?>', re.I)
MD_LINK_RE = re.compile(r'!?\[([^\]]*)\]\([^)]*\)')
HTML_TAG_RE = re.compile(r'<[^>]+>')
MD_EMPH_RE = re.compile(r'(\*\*|__|~~|\*|_)(.+?)\1')


def strip_md(s):
    """去掉单元格里的 Markdown 标记（加粗/斜体/删除线/行内代码/链接/HTML 标签），<br> 视作空格。"""
    s = str(s)
    s = BR_RE.sub(' ', s)
    s = MD_LINK_RE.sub(r'\1', s)
    s = HTML_TAG_RE.sub('', s)
    s = re.sub(r'`([^`]*)`', r'\1', s)
    s = s.replace('`', '')
    s = MD_EMPH_RE.sub(r'\2', s)
    return s


def count_chars(s):
    """去掉 Markdown 标记与空白后的字符数（中文一字计 1）。"""
    return len(re.sub(r'\s+', '', strip_md(s)))


def norm_text(s):
    """溯源归一化：NFKC（全角数字/字母转半角）→ 去括注内容 → 去空白、标点、符号，只留字母/数字/汉字。"""
    s = unicodedata.normalize('NFKC', str(s))
    s = re.sub(r'\([^()]*\)', '', s)
    s = re.sub(r'\[[^\[\]]*\]', '', s)
    s = re.sub(r'【[^【】]*】', '', s)
    out = []
    for ch in s:
        if ch.isspace():
            continue
        cat = unicodedata.category(ch)
        if cat[0] in ('P', 'S', 'Z', 'C'):   # 标点、符号、分隔符、控制/格式字符
            continue
        out.append(ch)
    return ''.join(out)


def snippet(text, start, end, width=30):
    """截取命中位置前后各 width 字的片段。"""
    a, b = max(0, start - width), min(len(text), end + width)
    return ('…' if a > 0 else '') + text[a:b] + ('…' if b < len(text) else '')


def is_negated(line, start):
    """命中词之前 4 字内是否有否定词（不/未/无/非/零/没有/避免/禁止/不得/严禁/拒绝/反对，或「不设/不做/不据此…」）。"""
    pre = line[max(0, start - 4):start]
    if pre.endswith(NEG_WORDS_1):
        return True
    for w in ('不', '未', '无', '非', '零'):
        for v in NEG_VERBS_2:
            if pre.endswith(w + v):
                return True
    return False


# ================================================================ 结构解析

def fence_mask(lines):
    """标记围栏代码块（``` 或 ~~~）内的行，标题与表格解析时跳过。"""
    mask = [False] * len(lines)
    in_fence = False
    for i, line in enumerate(lines):
        if FENCE_RE.match(line):
            mask[i] = True
            in_fence = not in_fence
            continue
        mask[i] = in_fence
    return mask


def is_j_start(text):
    """判断标题文字是否为附录 J 区域起始标题（子节 J-0…J-9 与 v3.7.0 功能名子节不算）。"""
    t = text.strip()
    if J_SUB_RE.match(t) or J_NEW_SUB_RE.match(t):
        return False
    if J_START_RE.match(t):
        return ('提问' in t) or J_START_BARE_RE.match(t) is not None
    if J_NEW_START_RE.match(t):
        return True
    return '教师课堂提问梳理与评价' in t


def find_region(lines, headings):
    """定位附录 J 区域：返回 (起始行索引, 结束行索引(不含), 是否找到, 起始标题文字)。
    结束 = 下一个同级或更高级标题（跳过 J 子节标题），或文件末尾。"""
    for k, (idx, level, text) in enumerate(headings):
        if is_j_start(text):
            end = len(lines)
            for jdx, lv2, t2 in headings[k + 1:]:
                if lv2 <= level and not J_SUB_RE.match(t2) and not J_NEW_SUB_RE.match(t2):
                    end = jdx
                    break
            return idx, end, True, text
    return 0, len(lines), False, ''


def split_row(line):
    """把 Markdown 表格行拆成单元格列表（支持转义的 \\|）。"""
    s = line.strip().replace('\\|', '\x00')
    if s.startswith('|'):
        s = s[1:]
    if s.endswith('|'):
        s = s[:-1]
    return [c.replace('\x00', '|').strip() for c in s.split('|')]


def classify_table(header):
    """按表头关键字判断表格类型：'J-1'（旧梳理表）/ 'J-1C'（v3.4.1 合并表）/ 'J-2' / None。"""
    hs = [strip_md(h).replace(' ', '') for h in header]

    def has(key):
        return any(key in h for h in hs)

    if has('序号') and has('原问'):
        # 同时带评价/建议列 → v3.4.1 合并表
        if has('可取') or has('可改') or has('建议') or has('评价'):
            return 'J-1C'
        return 'J-1'
    # J-2 标准表头含「评价」「优化建议」； tolerate 「可取/可提升」拆列写法
    if has('序号') and has('建议') and (has('评价') or has('可取') or has('可提升')):
        return 'J-2'
    return None


def parse_tables(lines, fence, start, end):
    """解析区域内的所有 Markdown 表格（表头行 + 分隔行 + 数据行）。"""
    tables = []
    i = start
    while i < end - 1:
        if fence[i] or not lines[i].lstrip().startswith('|'):
            i += 1
            continue
        if fence[i + 1] or '|' not in lines[i + 1] or not SEP_RE.match(lines[i + 1]):
            i += 1
            continue
        header = split_row(lines[i])
        rows = []
        j = i + 2
        while j < end and not fence[j] and lines[j].lstrip().startswith('|'):
            rows.append((j + 1, split_row(lines[j])))   # 行号从 1 计
            j += 1
        tables.append({'header_no': i + 1, 'header': header, 'rows': rows, 'kind': classify_table(header)})
        i = j
    return tables


def find_col(header, *keys):
    """按关键字（依次）定位列索引，找不到返回 -1。"""
    hs = [strip_md(h) for h in header]
    for key in keys:
        for i, h in enumerate(hs):
            if key in h:
                return i
    return -1


def table_label(kind, table):
    return '%s（表头第 %d 行）' % (kind, table['header_no'])


def parse_seq_cell(cell):
    """解析序号单元格 → 整数列表。兼容 顿号/逗号/空格/斜杠/and/or/和/及/与 等分隔符，以及 8-14 区间。"""
    s = unicodedata.normalize('NFKC', strip_md(cell))
    s = re.sub(r'[（(][^（）()]*[）)]', '', s)   # 去掉括注，避免括注里的数字被当作序号
    nums = []
    for tok in SEQ_TOKEN_SPLIT_RE.split(s):
        tok = tok.strip()
        if not tok:
            continue
        m = SEQ_RANGE_RE.match(tok)
        if m:
            a, b = int(m.group(1)), int(m.group(2))
            if a <= b and b - a <= 300:
                nums.extend(range(a, b + 1))
            else:
                nums.extend([a, b])
            continue
        nums.extend(int(x) for x in re.findall(r'\d+', tok))
    return nums


# ================================================================ 可梳理度识别

def detect_level(lines):
    """从 J-0 说明文字中识别可梳理度等级。返回 (等级或 None, 证据片段, 说明)。
    打分规则：显式等级词 > 别称 > 弱线索；前接「定为/判定/等级/：」加分，前接否定词减分；
    多个等级同分则视为无法确定。"""
    best = {}   # 等级 -> (得分, 出现顺序, 所在行)
    order = 0
    for text in lines:
        for lvl, rx, tier in LEVEL_TERMS:
            for m in rx.finditer(text):
                pre = text[max(0, m.start() - 4):m.start()]
                score = (2 - tier) * 10
                if ASSERT_RE.search(pre):
                    score += 1
                if NEGATE_RE.search(pre):
                    score -= 3
                cur = best.get(lvl)
                if cur is None or score > cur[0]:
                    best[lvl] = (score, order, strip_md(text).strip())
                order += 1
    if not best:
        return None, '', ''
    top = max(v[0] for v in best.values())
    winners = [l for l, v in best.items() if v[0] == top]
    if len(winners) > 1:
        return None, '', '多个等级得分相同，无法确定：' + '、'.join(LEVEL_INFO[w][0] for w in winners)
    lvl = winners[0]
    return lvl, best[lvl][2], ''


# ================================================================ 原问溯源

def split_fragments(cell):
    """把「教师原问」单元格切成问句片段并归一化；按 ／ / …… ... ？ ? 换行切分，丢弃 <4 字的片段。"""
    text = re.sub(r'<br\s*/?>', '\n', str(cell), flags=re.I)
    text = strip_md(text)
    result = []
    for part in FRAG_SPLIT_RE.split(text):
        n = norm_text(part)
        n = re.sub(r'^(?:教师|老师|说话人\d*|师|T\d?)', '', n)   # 去掉可能残留的说话人标签
        if len(n) >= 4:
            result.append(n)
    return result


def trace_fragments(items, source_text):
    """原问溯源。items: [(序号, 归一化片段)]。
    先在归一化原文中做子串查找；未命中者按句子边界（。！？；换行）切句，
    用 difflib.SequenceMatcher 计算「片段被该句按顺序覆盖的比例」，≥ 0.80 视为模糊命中。"""
    src_norm = norm_text(source_text)
    sentences = []
    for raw in re.split(r'(?<=[。！？；!?;])|\n', source_text):
        n = norm_text(raw)
        if len(n) >= 4:
            sentences.append((raw.strip(), n))
    total, exact, fuzzy = len(items), 0, 0
    misses, fuzzy_hits = [], []
    for seq, frag in items:
        if frag in src_norm:
            exact += 1
            continue
        sm = difflib.SequenceMatcher(None, '', frag, autojunk=False)   # 片段固定为 seq2 以复用缓存
        best_score, best_raw = 0.0, ''
        for raw, n in sentences:
            sm.set_seq1(n)
            matched = sum(b.size for b in sm.get_matching_blocks())
            score = matched / float(len(frag))
            if score > best_score:
                best_score, best_raw = score, raw
        if best_score >= 0.80:
            fuzzy += 1
            fuzzy_hits.append((seq, frag, best_raw, best_score))
        else:
            misses.append((seq, frag, best_score, best_raw))
    return {'total': total, 'exact': exact, 'fuzzy': fuzzy, 'misses': misses, 'fuzzy_hits': fuzzy_hits}


# ================================================================ 主检查流程

def analyze(lines, source_text=None, whole=False):
    """对报告行列表执行全部检查，返回结果字典。"""
    checks = []

    def add(cid, name, status, message, details=None):
        checks.append({'id': cid, 'name': name, 'status': status,
                       'message': message, 'details': list(details or [])})

    fence = fence_mask(lines)
    headings = []
    for i, line in enumerate(lines):
        if fence[i]:
            continue
        m = HEADING_RE.match(line)
        if m and m.group(2).strip():
            headings.append((i, len(m.group(1)), m.group(2).strip()))

    start, end, found, title = find_region(lines, headings)
    tables = parse_tables(lines, fence, start, end)
    j1_tables = [t for t in tables if t['kind'] in ('J-1', 'J-1C')]
    j1c_tables = [t for t in tables if t['kind'] == 'J-1C']
    j2_tables = [t for t in tables if t['kind'] == 'J-2']
    fallback = (not found) and bool(j1_tables or j2_tables)

    # 子节标题（J-0…J-9）位置
    sub_heads = []
    for idx in range(start + 1, end):
        if fence[idx]:
            continue
        m = HEADING_RE.match(lines[idx])
        if m and J_SUB_RE.match(m.group(2).strip()):
            sub_heads.append((idx, m.group(2).strip()))

    # ---------- 1 区域存在 ----------
    if found:
        add(1, '区域存在', 'PASS', '第 %d–%d 行：%s' % (start + 1, end, title[:40]))
    elif fallback:
        add(1, '区域存在', 'FAIL',
            '未找到附录 J 起始标题；已在全文按表头定位到 J-1/J-2 表，后续检查按全文范围执行',
            ['提示：起始标题应形如「### 教师课堂提问」（v3.7.0 功能分组命名）、「### J. 教师课堂提问梳理与评价」或「## 附录 J …」（旧格式）'])
    else:
        add(1, '区域存在', 'FAIL', '未找到附录 J 区域起始标题，也未在全文找到 J-1/J-2 表',
            ['提示：起始标题应形如「### 教师课堂提问」（v3.7.0 功能分组命名）、「### J. 教师课堂提问梳理与评价」或「## 附录 J …」（旧格式）'])

    # ---------- 2 可梳理度（J-0 说明 = 区域内首个表格/首个 J-1+ 子节标题之前） ----------
    limit = end
    if tables:
        limit = min(limit, tables[0]['header_no'] - 1)
    for idx, text in sub_heads:
        m = J_SUB_RE.match(text)
        if m and m.group(1) != '0':
            limit = min(limit, idx)
    j0_lines = [lines[i] for i in range(start, max(start, limit))]
    level, evidence, note = detect_level(j0_lines) if any(l.strip() for l in j0_lines) else (None, '', '')
    if level is None and not note:
        level, evidence, note = detect_level(lines[start:end])
    degraded = LEVEL_INFO.get(level, ('', False))[1]
    if level:
        if degraded:
            msg = '%s：降级输出，无逐问表属正常' % LEVEL_INFO[level][0]
        else:
            msg = '%s：%s' % (LEVEL_INFO[level][0], evidence.strip()[:40])
        add(2, '可梳理度', 'PASS', msg, ['依据：%s' % evidence.strip()[:60]] if evidence.strip() else [])
    elif note:
        add(2, '可梳理度', 'WARN', '无法确定可梳理度等级（%s）' % note)
    elif found:
        add(2, '可梳理度', 'WARN', 'J-0 说明中未识别出可梳理度等级（甲级/乙级/丙级/丁级，或逐句可还原/选择性记录/仅概括描述/无提问信息）')
    else:
        add(2, '可梳理度', 'WARN', '未找到附录 J 区域，且全文未识别出可梳理度等级')

    # ---------- 3 J-1 存在且序号连续 ----------
    j1_rows = []   # (表, 行号, 单元格, 序号列表)
    if degraded:
        add(3, 'J-1 序号连续', 'SKIP', '降级输出（%s），不要求 J-1 逐问表' % LEVEL_INFO[level][0])
    elif not j1_tables:
        add(3, 'J-1 序号连续', 'FAIL', '未找到 J-1 提问梳理表（表头需同时含「序号」「教师原问」）')
    elif KEY_MODE:
        # 关键问句模式：8–12 问；序号沿用全量底稿编号，不要求连续；不允许重复
        seqs, bad_rows = [], []
        for t in j1_tables:
            col = find_col(t['header'], '序号')
            if col < 0:
                bad_rows.append('%s 表头无「序号」列' % table_label('J-1', t))
                continue
            for line_no, cells in t['rows']:
                nums = parse_seq_cell(cells[col]) if col < len(cells) else []
                if not nums:
                    bad_rows.append('第 %d 行序号无法解析：%r' % (line_no, cells[col] if col < len(cells) else cells))
                j1_rows.append((t, line_no, cells, nums))
                seqs.extend(nums)
        dup = sorted(x for x, c in Counter(seqs).items() if c > 1)
        parts = []
        if not (8 <= len(seqs) <= 12):
            parts.append('关键问句 %d 问，应为 8–12 问' % len(seqs))
        if dup:
            parts.append('重复序号 ' + ', '.join(str(x) for x in dup[:30]))
        if bad_rows:
            parts.append('%d 行序号无法解析' % len(bad_rows))
        if parts:
            details = bad_rows[:] + ['序号 %d 重复' % x for x in dup[:30]]
            add(3, '关键问句数量', 'FAIL', '；'.join(parts) + '（共读出 %d 个序号，%d 张表）' % (len(seqs), len(j1_tables)), details)
        else:
            add(3, '关键问句数量', 'PASS', '共 %d 问（关键问句模式：8–12 问，序号沿用全量底稿、不要求连续）' % len(seqs))
    else:
        seqs, bad_rows = [], []
        for t in j1_tables:
            col = find_col(t['header'], '序号')
            if col < 0:
                bad_rows.append('%s 表头无「序号」列' % table_label('J-1', t))
                continue
            for line_no, cells in t['rows']:
                nums = parse_seq_cell(cells[col]) if col < len(cells) else []
                if not nums:
                    bad_rows.append('第 %d 行序号无法解析：%r' % (line_no, cells[col] if col < len(cells) else cells))
                j1_rows.append((t, line_no, cells, nums))
                seqs.extend(nums)
        missing = sorted(set(range(1, max(seqs) + 1)) - set(seqs)) if seqs else []
        dup = sorted(x for x, c in Counter(seqs).items() if c > 1)
        if bad_rows or missing or dup:
            parts = []
            if missing:
                parts.append('缺少序号 ' + ', '.join(str(x) for x in missing[:30]) + ('…' if len(missing) > 30 else ''))
            if dup:
                parts.append('重复序号 ' + ', '.join(str(x) for x in dup[:30]))
            if bad_rows:
                parts.append('%d 行序号无法解析' % len(bad_rows))
            details = bad_rows[:]
            for x in missing[:30]:
                details.append('序号 %d 未出现在 J-1 中' % x)
            for x in dup[:30]:
                details.append('序号 %d 在 J-1 中重复' % x)
            add(3, 'J-1 序号连续', 'FAIL', '；'.join(parts) + '（共读出 %d 个序号，%d 张表）' % (len(seqs), len(j1_tables)), details)
        else:
            add(3, 'J-1 序号连续', 'PASS', '共 %d 问（%d 张表，序号 1–%d 连续）' % (len(seqs), len(j1_tables), len(seqs)))

    # ---------- 4 J-1 列数一致 ----------
    if degraded:
        add(4, 'J-1 列数一致', 'SKIP', '降级输出，不要求 J-1 逐问表')
    elif not j1_tables:
        add(4, 'J-1 列数一致', 'SKIP', '无 J-1 表')
    else:
        bad, nrows = [], 0
        for t in j1_tables:
            k = len(t['header'])
            for line_no, cells in t['rows']:
                nrows += 1
                if len(cells) != k:
                    bad.append('%s 第 %d 行有 %d 列（表头 %d 列）：%s'
                               % (table_label('J-1', t), line_no, len(cells), k, lines[line_no - 1].strip()[:50]))
        if bad:
            add(4, 'J-1 列数一致', 'FAIL', '%d 行列数与表头不一致（共 %d 行数据）' % (len(bad), nrows), bad)
        else:
            add(4, 'J-1 列数一致', 'PASS', '共 %d 行数据，列数均与表头一致' % nrows)

    # ---------- 5 逐问有建议 ----------
    j2_rows = []   # (表, 行号, 单元格, 序号列表)（仅旧格式）
    j2_seq_col = -1
    if degraded:
        add(5, '逐问有建议', 'SKIP', '降级输出，无逐问表')
    elif not j1_tables:
        add(5, '逐问有建议', 'SKIP', '无逐问表，无法核对（见检查 3）')
    elif j1c_tables:
        bad, nrows = [], 0
        for t in j1c_tables:
            acol = find_col(t['header'], '可取', '可改', '建议', '评价')
            scol = find_col(t['header'], '序号')
            if acol < 0:
                bad.append('%s 表头无「可取与可改」列' % table_label('J-1', t))
                continue
            for line_no, cells in t['rows']:
                nrows += 1
                val = strip_md(cells[acol]) if acol < len(cells) else ''
                seq_txt = (cells[scol] if 0 <= scol < len(cells) else str(line_no)) or str(line_no)
                bare = re.sub(r'[\s\-—–－~～…\.。（）()]', '', val)
                if len(bare) < 6:
                    bad.append('%s 第 %s 行「可取与可改」为空或过短：%r'
                               % (table_label('J-1', t), seq_txt, val[:20]))
        if bad:
            add(5, '逐问有建议', 'FAIL', '%d 行缺少评价或建议（共 %d 行）' % (len(bad), nrows), bad)
        else:
            add(5, '逐问有建议', 'PASS', '共 %d 行，每行都有「可取与可改」，未出现只列问句不给建议的行' % nrows)
    elif not j2_tables:
        add(5, '逐问有建议', 'FAIL', '未找到评价列：既没有 v3.4.1 合并表（含「可取与可改」），也没有旧格式 J-2 评价表')
    else:
        for t in j2_tables:
            col = find_col(t['header'], '序号')
            if col < 0:
                continue
            j2_seq_col = col
            for line_no, cells in t['rows']:
                nums = parse_seq_cell(cells[col]) if col < len(cells) else []
                j2_rows.append((t, line_no, cells, nums))
        j1_set = set()
        for _, _, _, nums in j1_rows:
            j1_set.update(nums)
        j2_list = [x for _, _, _, nums in j2_rows for x in nums]
        j2_set = set(j2_list)
        missing = sorted(j1_set - j2_set)
        extra = sorted(j2_set - j1_set)
        dup = sorted(x for x, c in Counter(j2_list).items() if c > 1)
        unparsed = ['第 %d 行序号无法解析：%r' % (ln, cells[j2_seq_col] if j2_seq_col < len(cells) else cells)
                    for _, ln, cells, nums in j2_rows if not nums]
        if missing or extra or dup or unparsed:
            parts = []
            if missing:
                parts.append('缺少序号 ' + ', '.join(str(x) for x in missing[:30]) + ('…' if len(missing) > 30 else ''))
            if extra:
                parts.append('多余序号 ' + ', '.join(str(x) for x in extra[:30]))
            if dup:
                parts.append('重复序号 ' + ', '.join(str(x) for x in dup[:30]))
            if unparsed:
                parts.append('%d 行序号无法解析' % len(unparsed))
            details = unparsed[:]
            for x in missing[:30]:
                details.append('第 %d 问未在 J-2 中评价' % x)
            for x in extra[:30]:
                details.append('J-2 序号 %d 在 J-1 中不存在' % x)
            for x in dup[:30]:
                details.append('序号 %d 在 J-2 中出现 %d 次' % (x, Counter(j2_list)[x]))
            add(5, '逐问有建议', 'FAIL', '；'.join(parts) + '（旧格式 J-2 共 %d 行）' % len(j2_rows), details)
        else:
            add(5, '逐问有建议', 'PASS', '旧格式：J-2 共 %d 行，覆盖 J-1 全部 %d 个序号' % (len(j2_rows), len(j1_set)))

    # ---------- 6 单元格字数（按列设上限） ----------
    def cell_limits(colname):
        c = strip_md(colname).replace(' ', '')
        if '原问' in c:
            return (100, 140)          # 照录，仅防异常长文
        if '可取' in c or '可改' in c:
            return (75, 95)
        if '评价' in c or '建议' in c:
            return (60, 80)
        if '提问对象' in c:
            return (60, 80)        # 旧格式六列
        if '应答' in c:
            return (45, 65)
        if '接应' in c:
            return (30, 45)
        if '层级' in c:
            return (10, 14)
        return (60, 80)

    if degraded:
        add(6, '单元格字数', 'SKIP', '降级输出，无逐问表')
    elif not j1_tables and not j2_tables:
        add(6, '单元格字数', 'SKIP', '无逐问表')
    else:
        over, warn = [], []
        ncells = 0
        for kind, tlist in (('J-1', j1_tables), ('J-2', j2_tables)):
            for t in tlist:
                col = find_col(t['header'], '序号')
                for line_no, cells in t['rows']:
                    seq_txt = cells[col] if 0 <= col < len(cells) else '?'
                    for ci, cell in enumerate(cells):
                        if ci == col:
                            continue
                        n = count_chars(cell)
                        ncells += 1
                        colname = t['header'][ci] if ci < len(t['header']) else ''
                        wlimit, flimit = cell_limits(colname)
                        if n > flimit or n > wlimit:
                            cname = strip_md(colname) if colname else '第 %d 列' % (ci + 1)
                            item = '%s 第 %s 行「%s」%d 字（上限 %d）：%s' % (
                                table_label(kind, t), seq_txt or line_no, cname, n, wlimit,
                                strip_md(cell)[:30] + '…')
                            (over if n > wlimit else warn).append(item)
        if over or warn:
            parts = []
            if over:
                parts.append('%d 格超过所在列上限' % len(over))
            if warn:
                parts.append('%d 格偏长' % len(warn))
            add(6, '单元格字数', 'FAIL' if over else 'WARN', '；'.join(parts) + '（共检查 %d 格）' % ncells, over + warn)
        else:
            add(6, '单元格字数', 'PASS', '共 %d 格，均在所在列的字数上限内（原问照录不限、应答 45、建议 75）' % ncells)

    # ---------- 7 原问溯源 ----------
    if degraded:
        add(7, '原问溯源', 'SKIP', '降级输出，无逐问表')
    elif source_text is None:
        add(7, '原问溯源', 'SKIP', '未提供 --source，跳过溯源')
    elif not j1_rows:
        add(7, '原问溯源', 'SKIP', '无 J-1 表，无法溯源')
    else:
        items = []
        for t, line_no, cells, nums in j1_rows:
            qcol = find_col(t['header'], '教师原问', '原问')
            cell = cells[qcol] if 0 <= qcol < len(cells) else ''
            seq_label = nums[0] if nums else line_no
            for frag in split_fragments(cell):
                items.append((seq_label, frag))
        if not items:
            add(7, '原问溯源', 'WARN', 'J-1「教师原问」列无可溯源片段（归一化后均不足 4 字）')
        else:
            r = trace_fragments(items, source_text)
            rate = (r['exact'] + r['fuzzy']) / float(r['total'])
            pct = '%.1f%%' % (rate * 100)
            details = ['第 %s 问 未命中：「%s」%s' % (s, f, ('（最接近原句「%s」，相似度 %.2f）' % (raw[:40], sc)) if raw else '')
                       for s, f, sc, raw in r['misses']]
            details += ['第 %s 问 模糊命中（相似度 %.2f）：「%s」 ≈ 原句「%s」' % (s, sc, f, raw[:40])
                        for s, f, raw, sc in r['fuzzy_hits']]
            base = '片段 %d，精确命中 %d，模糊命中 %d，未命中 %d，命中率 %s' % (r['total'], r['exact'], r['fuzzy'], len(r['misses']), pct)
            if rate < 0.70:
                add(7, '原问溯源', 'FAIL', base + '（低于 70%）', details)
            elif rate < 1.0:
                add(7, '原问溯源', 'WARN', base + '；未命中片段可能是转写错字还原或删口语赘词所致，需人工复核', details)
            else:
                add(7, '原问溯源', 'PASS', base, details)

    # ---------- 8 禁用词 ----------
    if whole:
        scope, scope_desc = range(0, len(lines)), '全文'
    elif found:
        scope, scope_desc = range(start, end), '附录 J 区域 第 %d–%d 行' % (start + 1, end)
    else:
        scope, scope_desc = range(0, len(lines)), '全文（未找到附录 J 区域，已回退）'
    hits = []
    for i in scope:
        line = lines[i]
        if not line.strip():
            continue
        seen = set()
        for label, rx in BANNED_PATTERNS:
            for m in rx.finditer(line):
                key = (label, m.group(0))
                if key in seen or is_negated(line, m.start()):
                    continue
                seen.add(key)
                hits.append('第 %d 行「%s」（%s）：%s' % (i + 1, m.group(0), label, snippet(line, m.start(), m.end(), 30)))
    if hits:
        add(8, '禁用词', 'FAIL', '命中 %d 处（范围：%s）' % (len(hits), scope_desc), hits)
    elif degraded:
        add(8, '禁用词', 'SKIP', '降级输出，无逐问表（附录 J 区域内未命中禁用词）')
    else:
        add(8, '禁用词', 'PASS', '未命中（范围：%s）' % scope_desc)

    # ---------- 9 建议动作取值 ----------
    if degraded:
        add(9, '建议动作取值', 'SKIP', '降级输出，无逐问表')
    elif j1c_tables:
        bad, n = [], 0
        for t in j1c_tables:
            acol = find_col(t['header'], '可取', '可改', '建议', '评价')
            scol = find_col(t['header'], '序号')
            if acol < 0:
                bad.append('%s 表头无「可取与可改」列' % table_label('J-1', t))
                continue
            for line_no, cells in t['rows']:
                if acol >= len(cells):
                    continue
                n += 1
                val = strip_md(cells[acol])
                if not any(a in val for a in ALLOWED_ACTION_ALL):
                    seq_txt = cells[scol] if 0 <= scol < len(cells) else line_no
                    bad.append('%s 第 %s 行的建议未标动作（五种：保留/加追问/改写问句/调整对象或留白/合并或删减）'
                               % (table_label('J-1', t), seq_txt))
        if bad:
            add(9, '建议动作取值', 'WARN', '%d 行未标五种动作之一' % len(bad), bad)
        else:
            add(9, '建议动作取值', 'PASS', '共 %d 行，建议均标了五种动作之一' % n)
    elif not j2_tables:
        add(9, '建议动作取值', 'SKIP', '无建议列')
    else:
        bad, n = [], 0
        for t in j2_tables:
            acol = find_col(t['header'], '建议动作', '动作')
            scol = find_col(t['header'], '序号')
            if acol < 0:
                bad.append('%s 表头无「建议动作」列' % table_label('J-2', t))
                continue
            for line_no, cells in t['rows']:
                if acol >= len(cells):
                    continue
                n += 1
                val = strip_md(cells[acol])
                if not any(a in val for a in ALLOWED_ACTION_ALL):
                    seq_txt = cells[scol] if 0 <= scol < len(cells) else line_no
                    bad.append('%s 第 %s 行「建议动作」=「%s」，不在五种取值之内' % (table_label('J-2', t), seq_txt, val[:30]))
        if bad:
            add(9, '建议动作取值', 'WARN', '%d 行取值不在五种之内（保留/加追问/改写问句/调整对象或留白/合并或删减）' % len(bad), bad)
        else:
            add(9, '建议动作取值', 'PASS', '旧格式：J-2 共 %d 行，均在五种取值之内' % n)

    # ---------- 10 认知层级取值 ----------
    if degraded:
        add(10, '认知层级取值', 'SKIP', '降级输出，不要求 J-1 逐问表')
    elif not j1_tables:
        add(10, '认知层级取值', 'SKIP', '无 J-1 表')
    else:
        bad, n = [], 0
        for t in j1_tables:
            lcol = find_col(t['header'], '认知层级', '认知水平', '层级')
            if lcol < 0:
                bad.append('%s 表头无「认知层级」列' % table_label('J-1', t))
                continue
            for line_no, cells in t['rows']:
                if lcol >= len(cells):
                    continue
                n += 1
                val = strip_md(cells[lcol])
                if not any(x in val for x in ALLOWED_COG_LEVELS + ALLOWED_COG_SHORT):
                    bad.append('%s 第 %d 行「认知层级」=「%s」，不在七种取值之内' % (table_label('J-1', t), line_no, val[:30] or '（空）'))
        if bad:
            add(10, '认知层级取值', 'WARN', '%d 行取值不在七种之内（全称：事实复述/理解解释/分析评价/迁移创造/组织管理/确认求同/征询意愿；简称：复述/理解/分析/迁移/管/确/愿）' % len(bad), bad)
        else:
            add(10, '认知层级取值', 'PASS', 'J-1 共 %d 行，均在七种取值之内' % n)

    # ---------- 11 合并行合规（甲级；v3.4.1：逐问保留，合并仅限同环节连续确认短问） ----------
    if KEY_MODE:
        nmerge_k = sum(1 for _t, _ln, _c, nums in j1_rows if len(nums) > 1)
        if nmerge_k:
            add(11, '合并行合规', 'FAIL', '关键问句模式不合并行，发现 %d 个合并行' % nmerge_k)
        else:
            add(11, '合并行合规', 'PASS', '关键问句模式，无合并行')
    elif level != '甲':
        reason = '降级输出，不检查' if degraded else ('仅甲级检查' if level else '未识别可梳理度等级，不检查')
        add(11, '合并行合规', 'SKIP', reason)
    elif not j1_rows:
        add(11, '合并行合规', 'SKIP', '无逐问表')
    else:
        warns = []
        nmerge = 0
        for t, line_no, cells, nums in j1_rows:
            if len(nums) <= 1:
                continue
            nmerge += 1
            lcol = find_col(t['header'], '认知层级', '层级')
            val = strip_md(cells[lcol]) if 0 <= lcol < len(cells) else ''
            if not any(k in val for k in NON_COGNITIVE_ALL):
                warns.append('第 %d 行合并了 %d 个序号（%s），层级为「%s」；认知性问句应各自成行'
                             % (line_no, len(nums), '、'.join(str(x) for x in nums), val or '未填'))
            if len(nums) > 3:
                warns.append('第 %d 行合并了 %d 个序号，超过 3 个，应拆行' % (line_no, len(nums)))
        if warns:
            add(11, '合并行合规', 'WARN', '%d 个合并行中 %d 处需关注' % (nmerge, len(warns)), warns)
        else:
            add(11, '合并行合规', 'PASS', '共 %d 个合并行，均为同环节连续的非认知短问，且不超过 3 个序号' % nmerge)

    # ---------- 12 深评卡数量（甲级期望 2–3 张） ----------
    if level != '甲':
        if level == '乙':
            reason = '乙级不出深评卡，不检查'
        elif degraded:
            reason = '降级输出，不检查'
        else:
            reason = '未识别可梳理度等级，不检查'
        add(12, '深评卡数量', 'SKIP', reason)
    else:
        card_nums = []
        for i in range(start, end):
            m = CARD_RE.search(lines[i])
            if m:
                num = int(unicodedata.normalize('NFKC', m.group(1) or m.group(2)))
                if num not in card_nums:
                    card_nums.append(num)
        n = len(card_nums)
        msg = '%d 张（第 %s 问；期望 2–3 张）' % (n, '、'.join(str(x) for x in card_nums) if card_nums else '无')
        if n < 2 or n > 3:
            add(12, '深评卡数量', 'WARN', msg)
        else:
            add(12, '深评卡数量', 'PASS', msg)

    # ---------- 13 整体画像存在 ----------
    if degraded:
        add(13, '整体画像存在', 'SKIP', '降级输出，不要求整体画像')
    else:
        boundary = start
        if KEY_MODE:
            boundary = start   # v3.7.1：关键问句模式下「整体画像」在逐问表之前，全区域内查找
        elif j2_rows:
            boundary = max(r[1] - 1 for r in j2_rows)
        elif j1_rows:
            boundary = max(r[1] - 1 for r in j1_rows)
        elif tables:
            boundary = max(t['header_no'] - 1 for t in tables)
        found_line, kw = None, ''
        for i in range(boundary, end):
            if fence[i]:
                continue
            m = J4_RE.search(lines[i])
            if m:
                found_line, kw = i, m.group(0)
                break
        if found_line is None:
            for idx, text in sub_heads:
                if idx >= boundary and ('整体画像' in text or '提问整体' in text):
                    found_line, kw = idx, '整体画像小标题'
                    break
        if found_line is None:
            add(13, '整体画像存在', 'WARN', '逐问表之后未见「整体画像」「结构描述」「问题链」字样')
        else:
            add(13, '整体画像存在', 'PASS', '第 %d 行含「%s」' % (found_line + 1, kw))

    # ---------- 14 内部标记泄露（附录 J 区域内） ----------
    if found:
        lscope, ldesc = range(start, end), '附录 J 区域 第 %d–%d 行' % (start + 1, end)
    else:
        lscope, ldesc = range(0, len(lines)), '全文（未找到附录 J 区域，已回退）'
    leaks = []
    for i in lscope:
        line = lines[i]
        if not line.strip():
            continue
        for label, rx in LEAK_PATTERNS:
            m = rx.search(line)
            if m:
                leaks.append('第 %d 行「%s」（%s）：%s' % (i + 1, m.group(0), label, snippet(line, m.start(), m.end(), 30)))
    if leaks:
        add(14, '内部标记泄露', 'FAIL', '附录 J 区域内发现 %d 处内部标记（范围：%s）' % (len(leaks), ldesc), leaks)
    else:
        add(14, '内部标记泄露', 'PASS', '范围内未发现内部标记（范围：%s）' % ldesc)

    # ---------- 15 单一表头（v3.4.1） ----------
    if degraded:
        add(15, '单一表头', 'SKIP', '降级输出，无逐问表')
    elif not j1_tables:
        add(15, '单一表头', 'SKIP', '无逐问表')
    elif len(j1_tables) > 1:
        add(15, '单一表头', 'WARN', '发现 %d 张逐问表（表头在第 %s 行），已按环节分组；v3.4.1 要求全表只一个表头'
            % (len(j1_tables), '、'.join(str(t['header_no']) for t in j1_tables)))
    else:
        add(15, '单一表头', 'PASS', '逐问表 1 张（表头第 %d 行），未按环节重复表头' % j1_tables[0]['header_no'])

    # ---------- 16 ★必改数量（v3.7.1，仅 --key 关键问句模式） ----------
    if KEY_MODE:
        if not j1_rows:
            add(16, '★必改数量', 'SKIP', '无关键问句表')
        else:
            star = 0
            for _t, _line_no, cells, _nums in j1_rows:
                c = find_col(_t['header'], '可取与可改')
                if 0 <= c < len(cells) and '★' in cells[c]:
                    star += 1
            if star > 3:
                add(16, '★必改数量', 'FAIL', '★必改 %d 问，应 ≤3 问' % star)
            elif star == 0:
                add(16, '★必改数量', 'WARN', '未标 ★必改（关键问句表应有 1–3 个必改）')
            else:
                add(16, '★必改数量', 'PASS', '★必改 %d 问（≤3）' % star)

    # ---------- 17 序号引用合规（v3.7.1，仅 --key 报告模式） ----------
    if not KEY_MODE:
        add(17, '序号引用合规', 'SKIP', '全量底稿为取证文件，不作序号引用要求')
    else:
        ARROW_RE = re.compile(r'\d+\s*[→➔]\s*\d+')
        NUMQ_RE = re.compile(r'第\s*\d+(?:\s*[–\-—]\s*\d+)?\s*问')

        def _in_paren(line, pos):
            depth = 0
            for ch in line[:pos]:
                if ch in '（(':
                    depth += 1
                elif ch in '）)':
                    depth = max(0, depth - 1)
            return depth > 0

        bad_arrow, bad_num = [], []
        for i in range(start, min(end, len(lines))):
            if fence[i]:
                continue
            line = lines[i]
            if line.lstrip().startswith('|') or '表前环节对照' in line:
                continue
            for m in ARROW_RE.finditer(line):
                if not _in_paren(line, m.start()):
                    bad_arrow.append((i + 1, line[max(0, m.start() - 10):m.end() + 6]))
            for m in NUMQ_RE.finditer(line):
                if '「' not in line[max(0, m.start() - 25):m.start()]:
                    bad_num.append((i + 1, line[max(0, m.start() - 10):m.end() + 8]))
        if not bad_arrow and not bad_num:
            add(17, '序号引用合规', 'PASS',
                '画像与发现中未见裸序号指代（箭头串均已括注、第 N 问前均有问句缩略）')
        else:
            parts = []
            if bad_arrow:
                parts.append('裸箭头串 %d 处（如第 %d 行「%s」）'
                             % (len(bad_arrow), bad_arrow[0][0], bad_arrow[0][1]))
            if bad_num:
                parts.append('裸序号指代 %d 处（如第 %d 行「%s」）'
                             % (len(bad_num), bad_num[0][0], bad_num[0][1]))
            add(17, '序号引用合规', 'FAIL', '；'.join(parts)
                + ' —— 画像与发现须写问句缩略，序号只作括注（见 teacher_questioning.md 第 9 节）')

    checks.sort(key=lambda c: c['id'])
    n_fail = sum(1 for c in checks if c['status'] == 'FAIL')
    n_warn = sum(1 for c in checks if c['status'] == 'WARN')
    return {
        'file': '',
        'script_version': SCRIPT_VERSION,
        'region': {'found': found, 'fallback': fallback, 'start': start + 1 if found else None,
                   'end': end if found else None, 'title': title if found else ''},
        'level': LEVEL_INFO[level][0] if level else None,
        'checks': checks,
        'summary': {'fail': n_fail, 'warn': n_warn,
                    'pass': sum(1 for c in checks if c['status'] == 'PASS'),
                    'skip': sum(1 for c in checks if c['status'] == 'SKIP')},
    }


def exit_code_of(result):
    return 1 if result['summary']['fail'] > 0 else 0


def check_file(path, source_path=None, whole=False):
    """读取报告（与可选原文）并执行检查，返回结果字典；报告为空时抛 ValueError。"""
    text = read_text(path)
    if not text.strip():
        raise ValueError('报告文件为空，无法解析')
    lines = text.splitlines()
    source_text = read_text(source_path) if source_path else None
    result = analyze(lines, source_text, whole)
    result['file'] = os.path.abspath(path)
    if source_path:
        result['source'] = os.path.abspath(source_path)
    return result


def print_human(result):
    """默认人类可读输出。"""
    reg = result['region']
    print('文件：%s' % result['file'])
    if reg['found']:
        print('附录 J 区域：第 %d–%d 行  %s' % (reg['start'], reg['end'], reg['title'][:50]))
    elif reg['fallback']:
        print('附录 J 区域：未找到起始标题（已退回全文定位 J-1/J-2 表）')
    else:
        print('附录 J 区域：未找到')
    if result.get('level'):
        print('可梳理度：%s' % result['level'])
    print()
    for c in result['checks']:
        print('[%s] %d  %s：%s' % (c['status'], c['id'], c['name'], c['message']))
        for d in c['details'][:MAX_DETAILS_SHOWN]:
            print('        - %s' % d)
        if len(c['details']) > MAX_DETAILS_SHOWN:
            print('        …（另 %d 条，见 --json）' % (len(c['details']) - MAX_DETAILS_SHOWN))
    print()
    print('汇总：FAIL %d 项，WARN %d 项' % (result['summary']['fail'], result['summary']['warn']))


# ================================================================ 内置自测样例

SAMPLE_A = '''# 课堂观察评课报告

## 一、这节课是怎么走的

略。

### J. 教师课堂提问梳理与评价

#### J-0 说明

提问可梳理度：甲级（逐句可还原）。本附录只梳理教师提问，学生提问见附录 A；不打分、不设等第、不做排名。

#### J-1 逐问梳理与评价

| 序号 | 教师原问 | 层级 | 应答 → 接应 | 可取与可改 |
|:---:|---|:---:|---|---|
| 1 | 这幅图上画了什么？ | 复述 | 齐答"鸡和兔" → 肯定 | 可取：激活旧知。可改：仅齐答，未追问。加追问："你怎么看出来的？" |
| 2、4 | 准备好了吗？／明白了吗？ | 确 | 齐答"好了" → 推进 | 可改：确认性问句未等应答。改写："要研究哪两个问题？" |
| 3 | 来解释一下这段话？ | 理解 | 点名·学生A"就是问鸡和兔各有几只" → 肯定后追问 | 可取：学生转述题意。可改：一人说完即过。加追问："他抓住了哪两个信息？" |
| 5 | 怎么加的？ | 理解 | 点名·学生B"一只鸡加了两条腿" → 追问（探因） | 可取：把操作引向算理。加追问："加两条腿是把鸡变成什么？" |
| 6 | 这节课你学到了什么？ | 分析 | 自请·学生C"画图法" → 复述采纳 | 可取：开放总结。可改：答后即下课。加追问："为什么用画图法？" |

#### J-2 重点问句深评

> **深评卡 · 第 5 问**（探究）
> **三句话**：教师"怎么加的？" → 学生B"一只鸡加了两条腿" → 教师"为什么？"
> **看什么**：探因追问把操作引向算理，是本课的关键一步。
> **我会怎么改**：保留探因问，追加转问"谁能用自己的话说说他为什么先全画成鸡"。
> **留给您**：你更想让学生说清"步骤"还是"道理"？

> **深评卡 · 第 6 问**（总结）
> **三句话**：教师"这节课你学到了什么？" → 学生C"画图法" → （随即下课）
> **看什么**：总结问开放，但答后即下课，没有跟进。
> **我会怎么改**：提前两分钟抛出，让学生写一句话再离开。
> **留给您**：总结环节你希望留几分钟？

#### J-3 提问整体画像

**结构**：共 6 问；复述 1 问、理解 2 问、分析 1 问、确 2 问。
**主线**：3 → 5 → 6，由审题到探究到总结，中间没有断点。
**发现**：确认求同 2 问均未等应答（第 2、4 问）。
**可取**：第 5 问的探因追问。

### K. 其他附录

略。
'''

# 样例 A 对应的课堂输入原文（含口语赘词，用于验证溯源 100% 命中）
SAMPLE_A_SOURCE = '''师：同学们，这幅图上画了什么？
生（齐）：鸡和兔。
师：嗯，那那准备好了吗？
生（齐）：好了。
师：来解释一下这段话？
学生A：就是问鸡和兔各有几只。
师：明白了吗？
师：怎么加的？
学生B：一只鸡加了两条腿。
师：这节课你学到了什么？
学生C：画图法。
'''

_LONG_CELL = ('这一问的评价文字刻意写得很长很长，' * 6)[:90]   # 90 字，超过 80 字上限

SAMPLE_B = '''### J 教师课堂提问梳理与评价

#### J-0 说明

提问可梳理度：甲级。

#### J-1 提问梳理表

| 序号 | 环节 | 教师原问 | 认知层级 | 提问对象与学生应答 | 教师接应 |
|:----:|------|----------|----------|--------------------|----------|
| 1 | 导入 | 这幅图上画了什么？ | 事实复述 | 齐答 | 肯定 |
| 2 | 导入 | 准备好了吗？ | 确认求同 | 齐答 | 转入 |
| 4 | 审题 | 来解释一下这段话？ | 理解解释 | 点名·学生A | 追问 |

#### J-2 逐问评价与优化建议表

| 序号 | 评价 | 优化建议 | 建议动作 |
|:----:|------|----------|:--------:|
| 1 | 本问得 4.5 分，属无效提问。 | 改写 | 优秀 |
| 2 | ''' + _LONG_CELL + ''' | 追问 | 加追问 |
| 9 | 多余的一行 | 追问 | 保留 |
'''

SAMPLE_C = '''## 附录 J 教师课堂提问梳理与评价

**J-0 说明**

提问可梳理度：丙级（仅概括描述）。输入只有"教师提问后学生回答"之类的概述，没有原话，未做逐问梳理。

**教师提问补充清单**

1. 导入环节教师提出了什么问题？
2. ……
'''

# 找不到 J 起始标题、但全文有 J-1/J-2 表 → 回退模式
SAMPLE_D = '''# 报告

| 序号 | 环节 | 教师原问 | 认知层级 | 提问对象与学生应答 | 教师接应 |
|---|---|---|---|---|---|
| 1 | 导入 | 图上画了什么？ | 事实复述 | 齐答 | 肯定 |
| 2 | 导入 | 准备好了吗？ | 确认求同 | 齐答 | 转入 |

| 序号 | 评价 | 优化建议 | 建议动作 |
|---|---|---|---|
| 1 | 可取：激活旧知。 | 追问 | 加追问 |
| 2 | 确认性问句。 | 改写 | 改写问句 |
'''

# 溯源小样例：原问含「（推定）」并删了口语赘词；原文有转写错字
TRACE_SOURCE = '''师：嗯，那那大家看一下这个图，上面画了些什么东西？
生：鸡和兔。
师：一只鸡加了两条腿，为十么呢，说说你的想法？
'''
TRACE_QUESTION = '大家看一下这个图，上面画了些什么东西？（推定）／一只鸡加了两条腿，为什么？（推定）'


def selftest():
    """内置自测：样例 A/B/C、回退模式、溯源小样例。全部通过返回 0，否则打印失败详情并返回 1。"""
    failures = []

    def expect(cond, msg):
        if not cond:
            failures.append(msg)

    def status_of(result):
        return {c['id']: c['status'] for c in result['checks']}

    # ---- 样例 A：甲级，完全合规（附带原文，验证溯源 100%）
    res_a = analyze(SAMPLE_A.splitlines(), source_text=SAMPLE_A_SOURCE)
    st = status_of(res_a)
    bad = [(i, s) for i, s in st.items() if s in ('FAIL', 'WARN')]
    expect(not bad, '样例 A 应无 FAIL/WARN，实际：%s' % bad)
    expect(all(st.get(i) == 'PASS' for i in range(1, 16)), '样例 A 全部 15 项应为 PASS，实际：%s' % st)
    expect(st.get(7) == 'PASS' and '命中率 100.0%' in res_a['checks'][6]['message'], '样例 A 溯源应 100% 命中')
    expect(res_a['level'] == '甲级 逐句可还原', '样例 A 等级应为甲级，实际：%s' % res_a['level'])
    expect(exit_code_of(res_a) == 0, '样例 A 退出码应为 0')

    # ---- 样例 B：甲级，多处问题
    res_b = analyze(SAMPLE_B.splitlines())
    st = status_of(res_b)
    fail_set = sorted(i for i, s in st.items() if s == 'FAIL')
    expect(fail_set == [3, 5, 6, 8], '样例 B 的 FAIL 集合应为 [3, 5, 6, 8]，实际：%s' % fail_set)
    expect(st.get(9) == 'WARN', '样例 B 检查 9 应为 WARN，实际：%s' % st.get(9))
    expect(exit_code_of(res_b) == 1, '样例 B 退出码应为 1')

    # ---- 样例 C：丙级降级（经文件路径执行，覆盖读文件链路）
    tmpdir = tempfile.mkdtemp(prefix='check_questions_selftest_')
    path_c = os.path.join(tmpdir, 'report_c.md')
    with open(path_c, 'w', encoding='utf-8') as f:
        f.write(SAMPLE_C.replace('\n', '\r\n'))   # 顺便验证 CRLF 兼容
    res_c = check_file(path_c)
    shutil.rmtree(tmpdir, ignore_errors=True)
    st = status_of(res_c)
    expect(all(s != 'FAIL' for s in st.values()), '样例 C 应无 FAIL，实际：%s' % st)
    expect(all(st.get(i) == 'SKIP' for i in range(3, 9)), '样例 C 检查 3–8 应为 SKIP，实际：%s' % st)
    expect(res_c['level'] == '丙级 仅概括描述', '样例 C 等级应为丙级，实际：%s' % res_c['level'])
    expect(exit_code_of(res_c) == 0, '样例 C 退出码应为 0')

    # ---- 样例 D：无 J 起始标题 → 回退全文定位表格
    res_d = analyze(SAMPLE_D.splitlines())
    st = status_of(res_d)
    expect(st.get(1) == 'FAIL' and st.get(3) == 'PASS' and st.get(5) == 'PASS',
            '样例 D 应为 区域 FAIL、序号 PASS、覆盖 PASS，实际：%s' % st)

    # ---- 溯源小样例：删赘词 + （推定）+ 转写错字
    frags = split_fragments(TRACE_QUESTION)
    expect(len(frags) == 2, '溯源小样例应切出 2 个片段，实际：%s' % frags)
    r = trace_fragments([(1, f) for f in frags], TRACE_SOURCE)
    expect(r['exact'] == 1 and r['fuzzy'] == 1 and not r['misses'],
            '溯源小样例应 1 精确 + 1 模糊命中，实际：%s' % r)

    # ---- 输出
    print('自测：样例 A（甲级合规）      FAIL=%d WARN=%d 退出码=%d' % (res_a['summary']['fail'], res_a['summary']['warn'], exit_code_of(res_a)))
    print('自测：样例 B（甲级多处问题）  FAIL=%d WARN=%d 退出码=%d  FAIL 项=%s' % (res_b['summary']['fail'], res_b['summary']['warn'], exit_code_of(res_b), fail_set))
    print('自测：样例 C（丙级降级）      FAIL=%d WARN=%d 退出码=%d  等级=%s' % (res_c['summary']['fail'], res_c['summary']['warn'], exit_code_of(res_c), res_c['level']))
    print('自测：样例 D（无标题回退）    检查1=%s 检查3=%s 检查5=%s' % (status_of(res_d).get(1), status_of(res_d).get(3), status_of(res_d).get(5)))
    print('自测：溯源小样例              片段=%d 精确=%d 模糊=%d 未命中=%d' % (r['total'], r['exact'], r['fuzzy'], len(r['misses'])))
    if failures:
        print()
        for msg in failures:
            print('失败：' + msg)
        print('自测失败')
        return 1
    print()
    print('自测通过')
    return 0


# ================================================================ 命令行入口

def main(argv=None):
    parser = argparse.ArgumentParser(
        prog='check_questions.py',
        description='评课报告附录 J「教师课堂提问梳理与评价」校验脚本（退出码：0 无 FAIL；1 有 FAIL；2 用法错误/文件不存在/无法解析）')
    parser.add_argument('report', nargs='?', help='评课报告 Markdown 路径')
    parser.add_argument('--source', help='课堂输入原文（听课记录/转写），用于原问溯源检查')
    parser.add_argument('--whole', action='store_true', help='禁用词检查扩大到全文（默认只查附录 J 区域）')
    parser.add_argument('--key', action='store_true', help='关键问句模式（v3.7.1）：报告只列 8–12 个关键问句，序号不要求连续、不允许合并行、★必改 ≤3')
    parser.add_argument('--json', action='store_true', help='输出 JSON 明细')
    parser.add_argument('--selftest', action='store_true', help='运行内置自测，不要求位置参数')
    args = parser.parse_args(argv)

    if args.selftest:
        return selftest()
    if not args.report:
        parser.error('缺少报告路径（或使用 --selftest 运行内置自测）')

    for p in (args.report, args.source):
        if p and not os.path.isfile(p):
            print('错误：文件不存在或不是普通文件：%s' % p, file=sys.stderr)
            return 2
    try:
        global KEY_MODE
        KEY_MODE = bool(getattr(args, 'key', False))
        result = check_file(args.report, args.source, args.whole)
    except ValueError as e:
        print('错误：%s' % e, file=sys.stderr)
        return 2
    except (OSError, UnicodeDecodeError) as e:
        print('错误：无法读取/解析文件：%s' % e, file=sys.stderr)
        return 2

    if args.json:
        print(json.dumps(result, ensure_ascii=False, indent=2))
    else:
        print_human(result)
    return exit_code_of(result)


if __name__ == '__main__':
    sys.exit(main())
