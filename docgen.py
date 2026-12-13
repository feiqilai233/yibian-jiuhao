# -*- coding: utf-8 -*-
"""
一遍就好 · docx 生成器
=====================
把结构化数据 + 配置字段渲染成 Word。
build_xxx(cfg, data) 返回 bytes。
新增模板的 builder 在这里加一个 build_xxx，并在 templates.py 里登记。
"""
from io import BytesIO
from docx import Document
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.oxml.ns import qn

C = WD_ALIGN_PARAGRAPH.CENTER


def set_run(r, size=10.5, bold=False, font="微软雅黑"):
    r.font.name = font
    r.font.size = Pt(size)
    r.bold = bold
    r._element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), font)


def add_para(doc, text, size=10.5, bold=False, align=None):
    p = doc.add_paragraph()
    if align is not None:
        p.alignment = align
    if text:
        set_run(p.add_run(str(text)), size, bold)
    return p


def make_table(doc, headers, rows, font=9):
    t = doc.add_table(rows=1, cols=len(headers))
    t.style = "Table Grid"
    for i, h in enumerate(headers):
        set_run(t.rows[0].cells[i].paragraphs[0].add_run(str(h)), 10, True)
    for row in rows:
        cells = t.add_row().cells
        for i in range(len(cells)):
            cells[i].text = ""
            v = row[i] if i < len(row) else ""
            set_run(cells[i].paragraphs[0].add_run(str(v)), font)
    return t


def pairs_to_rows(people):
    rows = []
    for i in range(0, len(people), 2):
        p = people[i:i + 2]
        row = []
        row += [str(p[0][0]), str(p[0][1])] if len(p) > 0 else ["", ""]
        row += [str(p[1][0]), str(p[1][1])] if len(p) > 1 else ["", ""]
        rows.append(row)
    return rows


def new_doc(cfg):
    doc = Document()
    for s in doc.sections:
        s.top_margin = Cm(2.54)
        s.bottom_margin = Cm(2.54)
        s.left_margin = Cm(3.17)
        s.right_margin = Cm(3.17)
    return doc


def add_cert_head(doc, cfg):
    add_para(doc, cfg.get("学年", ""), 18, True, C)
    add_para(doc, cfg.get("标题", ""), 18, True, C)
    if cfg.get("说明"):
        add_para(doc, cfg.get("说明", ""), 10.5, False, None)
    add_para(doc, "")
    add_para(doc, "具体名单如下", 10.5)
    add_para(doc, "")


def add_cert_foot(doc, cfg):
    add_para(doc, "")
    add_para(doc, cfg.get("上级单位", "") + "（盖章）", 10.5, False, C)
    add_para(doc, cfg.get("协会", "") + "（盖章）", 10.5, False, C)
    add_para(doc, cfg.get("发证日期", ""), 10.5, False, C)


def build_cert(cfg, data):
    """通用证明：normal / team / rank / custom 共用，按 data 里的键分发。"""
    doc = new_doc(cfg)
    add_cert_head(doc, cfg)

    if "people" in data:
        make_table(doc, ["姓名", "学号", "姓名", "学号"], pairs_to_rows(data.get("people", [])))
    elif "teams" in data:
        t = doc.add_table(rows=1, cols=4)
        t.style = "Table Grid"
        for i, h in enumerate(["姓名", "学号", "姓名", "学号"]):
            set_run(t.rows[0].cells[i].paragraphs[0].add_run(h), 10, True)
        for team in data.get("teams", []):
            head = str(team.get("name", ""))
            if team.get("score"):
                head += " 总分：" + str(team["score"])
            hrow = t.add_row()
            merged = hrow.cells[0].merge(hrow.cells[3])
            set_run(merged.paragraphs[0].add_run(head), 10, True)
            for row in pairs_to_rows(team.get("members", [])):
                cells = t.add_row().cells
                for i, v in enumerate(row):
                    cells[i].text = ""
                    set_run(cells[i].paragraphs[0].add_run(str(v)), 9)
    elif "ranked" in data:
        rows = []
        for i, item in enumerate(data.get("ranked", []), 1):
            rows.append(["第%d名" % i, item[0], item[1], item[2]])
        make_table(doc, ["名次", "姓名", "学号", "分数"], rows)
    else:
        make_table(doc, data.get("headers", []), data.get("rows", []))

    add_cert_foot(doc, cfg)

    # 裁判页
    if cfg.get("_add_ref") and cfg.get("_refs"):
        p = doc.add_paragraph()
        p.add_run().add_break(WD_BREAK.PAGE)
        add_cert_head(doc, cfg)
        make_table(doc, ["姓名", "学号", "姓名", "学号"], pairs_to_rows(cfg["_refs"]))
        add_cert_foot(doc, cfg)

    return save_bytes(doc)


def build_invoice(cfg, data):
    """报销登记表：标题 + 摘要行 + 明细表。"""
    doc = new_doc(cfg)
    add_para(doc, cfg.get("标题", "发票报销登记表"), 18, True, C)
    add_para(doc, "")
    summary = []
    for k, label in (("报销人", "报销人"), ("部门", "部门"), ("日期", "报销日期")):
        v = cfg.get(k, "")
        summary.append("%s：%s" % (label, v if v else "　"))
    add_para(doc, "　　".join(summary), 10.5)
    add_para(doc, "")
    make_table(doc, data.get("headers", []), data.get("rows", []), font=9)
    add_para(doc, "")
    add_para(doc, "合计金额：¥　", 10.5, True)
    add_para(doc, "")
    add_para(doc, "经办人（签字）：　　　　　　　审批人（签字）：　　　　　　　", 10.5)
    return save_bytes(doc)


def save_bytes(doc):
    buf = BytesIO()
    doc.save(buf)
    return buf.getvalue()


BUILDERS = {
    "normal": build_cert,
    "team": build_cert,
    "rank": build_cert,
    "custom": build_cert,
    "invoice": build_invoice,
}
