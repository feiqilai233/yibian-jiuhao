# -*- coding: utf-8 -*-
"""
一遍就好 · 模板注册表（声明式）
================================
每一种「重复性工作」都在这里用一份 dict 声明：

    id         —— 模板唯一标识（前端 tab / 后端分发用它）
    name       —— 显示名称
    desc       —— 一句话说明
    inputHint  —— 输入区提示（教用户怎么贴数据）
    signatures —— 自动识别特征：regex 命中 / keyword 命中，带权重
                  「自动识别模板」= 对每份模板按 text 算总分，取最高者
    fields     —— 该模板的配置字段（左侧表单），可带 extract 从文本抽取
    parse      —— 文本 → 结构化数据 的解析函数名（见下方 PARSE_FUNCS）
    builder    —— 结构化数据 → docx 的生成函数名（见 docgen.py）

新增模板三步（GPT 生成内容后也照这个来）：
    1. 在 TEMPLATES 加一个 dict；
    2. 在 PARSE_FUNCS 加一个解析函数；
    3. 在 docgen.py 加一个 build_xxx 生成函数。
server.py 无需改动。
"""
import re
import datetime

TEMPLATES = [
    # ---------------- 普通综测 ----------------
    {
        "id": "normal",
        "name": "普通综测证明",
        "desc": "姓名 + 学号名单，双栏参赛/综测证明",
        "inputHint": "每行一个：学号 姓名（或 姓名 学号）。10 位数字自动识别为学号，可从 Excel 复制两列粘贴。",
        "signatures": [
            {"type": "regex", "value": r"\d{10}", "weight": 3},
            {"type": "keyword", "value": ["学号", "综测", "参赛证明", "名单"], "weight": 1},
        ],
        "fields": [
            {"key": "学年", "label": "学年", "default": "2026-2027学年"},
            {"key": "协会", "label": "主办方 / 协会", "default": "会计协会"},
            {"key": "上级单位", "label": "上级单位（落款）", "default": "共青团广州软件学院委员会"},
            {"key": "母活动", "label": "母活动 / 嘉年华", "default": "广州软件学院第五届社团嘉年华活动"},
            {"key": "比赛名", "label": "比赛名称", "default": "第十一届会计基础知识竞赛"},
            {"key": "发证日期", "label": "发证日期", "default": "2026年11月22日"},
            {"key": "标题", "label": "证明标题", "default": "会计基础知识竞赛（初赛基础题）参赛证明"},
            {"key": "说明", "label": "说明文字", "type": "textarea",
             "default": "兹证明以下同学为2026-2027学年参加了广州软件学院第五届社团嘉年华活动——会计协会第十一届会计基础知识竞赛初赛（基础题）。"},
        ],
        "parse": "parse_people",
        "builder": "build_cert",
    },
    # ---------------- 队伍排名 ----------------
    {
        "id": "team",
        "name": "队伍排名",
        "desc": "#队伍名 + 总分 + 成员名单（如科云杯）",
        "inputHint": "以 # 开头写队伍名和总分，随后每行写成员（姓名 学号）。例：#黄队 5629 → 下一行：吴嘉怡 2521151238",
        "signatures": [
            {"type": "regex", "value": r"(?m)^\s*#", "weight": 5},
            {"type": "keyword", "value": ["总分", "队伍", "科云杯"], "weight": 2},
        ],
        "fields": [
            {"key": "学年", "label": "学年", "default": "2026-2027学年"},
            {"key": "协会", "label": "主办方 / 协会", "default": "会计协会"},
            {"key": "上级单位", "label": "上级单位（落款）", "default": "共青团广州软件学院委员会"},
            {"key": "母活动", "label": "母活动 / 嘉年华", "default": "广州软件学院第五届社团嘉年华活动"},
            {"key": "比赛名", "label": "比赛名称", "default": "第十一届会计基础知识竞赛"},
            {"key": "发证日期", "label": "发证日期", "default": "2026年11月22日"},
            {"key": "标题", "label": "证明标题", "default": "会计基础知识竞赛（科云杯）参赛证明"},
            {"key": "说明", "label": "说明文字", "type": "textarea",
             "default": "兹证明以下队伍为2026-2027学年参加了广州软件学院第五届社团嘉年华活动——会计协会第十一届会计基础知识竞赛（科云杯）。"},
        ],
        "parse": "parse_teams",
        "builder": "build_cert",
    },
    # ---------------- 个人排名 ----------------
    {
        "id": "rank",
        "name": "个人排名",
        "desc": "名次 + 姓名 + 学号 + 分数（如基础会计决赛）",
        "inputHint": "每行：姓名 学号 分数（分数可省略）。名次按行号自动生成第1名、第2名…",
        "signatures": [
            {"type": "regex", "value": r"\d{10}[ \t]+\d{3,}", "weight": 5},
            {"type": "keyword", "value": ["名次", "排名", "决赛", "第1名", "分数"], "weight": 2},
        ],
        "fields": [
            {"key": "学年", "label": "学年", "default": "2026-2027学年"},
            {"key": "协会", "label": "主办方 / 协会", "default": "会计协会"},
            {"key": "上级单位", "label": "上级单位（落款）", "default": "共青团广州软件学院委员会"},
            {"key": "母活动", "label": "母活动 / 嘉年华", "default": "广州软件学院第五届社团嘉年华活动"},
            {"key": "比赛名", "label": "比赛名称", "default": "第十一届会计基础知识竞赛"},
            {"key": "发证日期", "label": "发证日期", "default": "2026年11月22日"},
            {"key": "标题", "label": "证明标题", "default": "会计基础知识竞赛（基础会计决赛）获奖证明"},
            {"key": "说明", "label": "说明文字", "type": "textarea",
             "default": "兹证明以下同学为2026-2027学年参加了广州软件学院第五届社团嘉年华活动——会计协会第十一届会计基础知识竞赛（基础会计决赛），并获得相应名次。具体名单如下："},
        ],
        "parse": "parse_rank",
        "builder": "build_cert",
    },
    # ---------------- 自定义表格 ----------------
    {
        "id": "custom",
        "name": "自定义表格",
        "desc": "自己定表头与数据，逗号/制表符分隔，适配任意表格型证明",
        "inputHint": "第一行写表头，其后每行写数据，用逗号或制表符分隔。例：名次,姓名,学号,分数",
        "signatures": [],  # 无强特征，作为兜底模板，可手动选择
        "fields": [
            {"key": "学年", "label": "学年", "default": "2026-2027学年"},
            {"key": "协会", "label": "主办方 / 协会", "default": "会计协会"},
            {"key": "上级单位", "label": "上级单位（落款）", "default": "共青团广州软件学院委员会"},
            {"key": "母活动", "label": "母活动 / 嘉年华", "default": "广州软件学院第五届社团嘉年华活动"},
            {"key": "比赛名", "label": "比赛名称", "default": ""},
            {"key": "发证日期", "label": "发证日期", "default": "2026年11月22日"},
            {"key": "标题", "label": "证明标题", "default": "活动证明"},
            {"key": "说明", "label": "说明文字", "type": "textarea", "default": ""},
        ],
        "parse": "parse_custom",
        "builder": "build_cert",
    },
    # ---------------- 发票报销 ----------------
    {
        "id": "invoice",
        "name": "发票报销单",
        "desc": "识别发票文本/图片，抽取开票方、号码、金额、日期，生成报销登记表",
        "inputHint": "粘贴发票文本，或点「上传图片」用 OCR 识别。支持多张发票（按「销售方」分块）。",
        "signatures": [
            {"type": "regex", "value": r"发票号码|发票代码|价税合计", "weight": 4},
            {"type": "keyword", "value": ["发票", "销售方", "购买方", "开票日期", "国家税务总局", "¥", "￥", "税率"], "weight": 3},
        ],
        "fields": [
            {"key": "标题", "label": "表格标题", "default": "发票报销登记表"},
            {"key": "报销人", "label": "报销人", "extract": [r"报销人\s*[:：]\s*([\u4e00-\u9fa5]{2,6})"], "default": ""},
            {"key": "部门", "label": "部门", "default": ""},
            {"key": "日期", "label": "报销日期", "default": ""},
        ],
        "parse": "parse_invoice",
        "builder": "build_invoice",
    },
]

# ------------------------- 通用工具 -------------------------

def get_template(tpl_id):
    for t in TEMPLATES:
        if t["id"] == tpl_id:
            return t
    return None


def default_fields(tpl_id):
    """返回该模板配置字段的默认值 dict（可被抽取结果覆盖）。"""
    t = get_template(tpl_id)
    out = {}
    if t:
        for f in t.get("fields", []):
            out[f["key"]] = f.get("default", "")
    return out


# ------------------------- 自动识别模板 -------------------------

def recognize(text):
    """按 signatures 给每份模板打分，返回 (模板id, 得分, 各模板得分)。"""
    scores = {}
    for t in TEMPLATES:
        s = 0
        for sig in t.get("signatures", []):
            if sig["type"] == "regex":
                if re.search(sig["value"], text):
                    s += sig.get("weight", 1)
            elif sig["type"] == "keyword":
                for kw in sig["value"]:
                    if kw in text:
                        s += sig.get("weight", 1)
        scores[t["id"]] = s
    best = max(scores, key=scores.get)
    return best, scores[best], scores


# ------------------------- 字段抽取（规则） -------------------------

def extract_values(text, rules):
    """rules: [(key, [pattern, ...]), ...]，取每个 key 第一个命中的 group(1) 或整段匹配。"""
    out = {}
    for key, patterns in rules:
        val = ""
        for p in patterns:
            m = re.search(p, text)
            if m:
                val = m.group(1) if m.groups() else m.group(0)
                val = re.sub(r"\s+", "", val)
                break
        out[key] = val
    return out


def extract_fields(text, tpl_id):
    """把模板 fields 里带 extract 规则的字段从 text 抽取出来，覆盖默认值。"""
    cfg = default_fields(tpl_id)
    t = get_template(tpl_id)
    if not t:
        return cfg
    rules = [(f["key"], f["extract"]) for f in t.get("fields", []) if f.get("extract")]
    if rules:
        cfg.update(extract_values(text, rules))
    return cfg


# ------------------------- 文本 → 结构化数据 -------------------------

def _parse_pairs(text):
    """每行一个「学号+姓名」或「姓名+学号」，返回 [[姓名, 学号], ...]。"""
    out = []
    for line in (text or "").splitlines():
        line = line.strip()
        if not line:
            continue
        ids = re.findall(r"\d{10}", line)
        sid = ids[0] if ids else ""
        name = re.sub(r"\d{10}", "", line)
        name = re.sub(r"[\s,，、;；:：\-—]+", " ", name).strip()
        if name:
            out.append([name, sid])
    return out


def parse_people(text):
    return {"people": _parse_pairs(text)}


def parse_teams(text):
    teams, cur = [], None
    for line in (text or "").splitlines():
        line = line.strip()
        if not line:
            continue
        if line.startswith("#"):
            head = line[1:].strip()
            parts = re.split(r"[,，\s]+", head)
            name = parts[0] or ""
            score = ""
            if len(parts) > 1:
                n = re.search(r"[\d,]+", " ".join(parts[1:]))
                score = n.group(0) if n else " ".join(parts[1:])
            cur = {"name": name, "score": score, "members": []}
            teams.append(cur)
        else:
            if cur is None:
                cur = {"name": "队伍", "score": "", "members": []}
                teams.append(cur)
            cur["members"].extend(_parse_pairs(line))
    return {"teams": teams}


def parse_rank(text):
    ranked = []
    for line in (text or "").splitlines():
        line = line.strip()
        if not line:
            continue
        ids = re.findall(r"\d{10}", line)
        sid = ids[0] if ids else ""
        rest = re.sub(r"\d{10}", "", line)
        m = re.match(r"^\s*([\u4e00-\u9fa5·]{2,8})", rest)
        name = m.group(1) if m else (rest.strip().split()[0] if rest.strip() else "")
        after = rest[m.end():] if m else ""
        nums = re.findall(r"\d[\d,]*", after)
        score = nums[0] if nums else ""
        if name:
            ranked.append([name, sid, score])
    return {"ranked": ranked}


def parse_custom(text):
    """第一行是表头，其余为数据行，逗号/制表符分隔。"""
    lines = [l.strip() for l in (text or "").splitlines() if l.strip()]
    headers, rows = [], []
    if lines:
        headers = [c.strip() for c in re.split(r"[,，\t]", lines[0]) if c.strip()]
        for line in lines[1:]:
            rows.append([c.strip() for c in re.split(r"[,，\t]", line)])
    return {"headers": headers, "rows": rows}


def parse_invoice(text):
    """按「销售方/开票方」分块，每块抽一行发票要素。"""
    headers = ["序号", "开票方", "发票号码", "开票日期", "价税合计(元)"]
    rows = []
    segs = re.split(r"(?=销\s*售\s*方|开票方)", text or "")
    for seg in segs:
        item = extract_values(seg, [
            ("seller", [r"(?:销\s*售\s*方|开票方)\s*[:：]?\s*([^\n\r]+)"]),
            ("num", [r"发票号码\s*[:：]?\s*(\d{6,20})"]),
            ("date", [r"(?:开票日期|开票时间)\s*[:：]?\s*(\d{4}[-年/.]\d{1,2}[-月/.]\d{1,2}日?)"]),
            ("amount", [r"价税合计[^\d]{0,10}([0-9][0-9,.]*\.?\d*)",
                        r"\(小写\)\s*[¥￥]\s*([0-9][0-9,.]*\.?\d*)",
                        r"[¥￥]\s*([0-9][0-9,.]*\.?\d*)"]),
        ])
        seller = re.sub(r"(纳税人识别号|税号|统一社会信用代码|地址|电话|开户行).*", "", item["seller"]).strip()
        if seller or item["num"] or item["amount"]:
            rows.append([len(rows) + 1, seller, item["num"], item["date"], item["amount"]])
    return {"headers": headers, "rows": rows}


PARSE_FUNCS = {
    "normal": parse_people,
    "team": parse_teams,
    "rank": parse_rank,
    "custom": parse_custom,
    "invoice": parse_invoice,
}

# ------------------------- 结构化数据 → 预览表格 -------------------------

def flatten(tpl_id, parsed):
    """把结构化数据展平成 {headers, rows} 供前端预览。"""
    if tpl_id == "normal":
        headers = ["姓名", "学号", "姓名", "学号"]
        rows = []
        people = parsed.get("people", [])
        for i in range(0, len(people), 2):
            p = people[i:i + 2]
            row = []
            row += p[0] if len(p) > 0 else ["", ""]
            row += p[1] if len(p) > 1 else ["", ""]
            rows.append(row)
        return headers, rows
    if tpl_id == "team":
        headers = ["队伍", "总分", "成员", "学号"]
        rows = []
        for t in parsed.get("teams", []):
            rows.append([t.get("name", ""), t.get("score", ""), "", ""])
            for m in t.get("members", []):
                rows.append(["", "", m[0], m[1]])
        return headers, rows
    if tpl_id == "rank":
        headers = ["名次", "姓名", "学号", "分数"]
        rows = [["第%d名" % i, r[0], r[1], r[2]] for i, r in enumerate(parsed.get("ranked", []), 1)]
        return headers, rows
    return parsed.get("headers", []), parsed.get("rows", [])


def record_count(tpl_id, parsed):
    if tpl_id == "normal":
        return len(parsed.get("people", []))
    if tpl_id == "team":
        return len(parsed.get("teams", []))
    if tpl_id == "rank":
        return len(parsed.get("ranked", []))
    return len(parsed.get("rows", []))
