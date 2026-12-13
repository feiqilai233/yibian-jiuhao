"""General template detection and local, reviewable document generation."""

import hashlib
import re
from io import BytesIO
from zipfile import ZipFile

from formfill import ADVISOR, EMPTY, MAX_MEMBERS, MIME, SKIP, TOKEN, FormError, Scan, identify, process


LABEL = re.compile(r'^[\w\u3400-\u9fff][\w\u3400-\u9fff /／（）()·.%-]{0,29}$')
BLANK = re.compile(r'([\w\u3400-\u9fff（）()·/ ]{1,30}?)[：:][ \u3000]*([_＿]{2,}|(?=$))')
BOUNDARY = re.compile(r'^(?:合计|总计|小计|填表说明|说明[：:]|注[：:]|注意事项|以下空白|制表人|经办人[：:])')
INDEX = re.compile(r'^(?:序号|行号|No\.?)$', re.I)


def name_of(text):
    return text.strip(' \t\u3000:：*＊')


def valid_label(text):
    label = name_of(text)
    return bool(LABEL.fullmatch(label) and not label.isdigit() and not BOUNDARY.match(label))


class GeneralScan(Scan):
    numeric_labels = frozenset(('数量', '领用数量', '件数', '单价', '金额', '预算金额', '总金额', '人数', '工时', '天数', '分数'))

    def add(self, cell, label, member=None, bounds=None, group=None, advisor=False):
        if SKIP.search(cell.text) and bounds and TOKEN.search(cell.text):
            prefix = cell.text[:bounds[0]].rstrip(' ：:')
            if SKIP.search(prefix[-5:]):
                return
        count = len(self.fields)
        super().add(cell, label, member, bounds, group)
        if len(self.fields) > count:
            self.fields[-1]['member'] = member

    def inline(self, cell, member=None, group=None, advisor=False):
        if not cell.write:
            return
        first = len(self.fields)
        matches = [(match.span(), name_of(match[1])) for match in TOKEN.finditer(cell.text)]
        for match in BLANK.finditer(cell.text):
            label = name_of(match[1]).lstrip('_＿ ')
            if valid_label(label) and not re.match(r'^(各位|尊敬的|亲爱的|致全体)', label):
                matches.append((match.span(2), label))
        for bounds, label in sorted(matches, reverse=True):
            self.add(cell, label, member, bounds, group)
        self.fields[first:] = reversed(self.fields[first:])

    def grid(self, rows, get_cell, title, extend=False, advisor_section=False):
        consumed = set()
        for number, cells in sorted(rows.items()):
            if number in consumed:
                continue
            labels = [cell for cell in cells if not EMPTY.fullmatch(cell.text)]
            if not labels:
                continue
            adjacent = all(left.col + left.span == right.col for left, right in zip(labels, labels[1:]))
            header = (len(labels) >= 2 and adjacent and all(valid_label(cell.text) for cell in labels)
                      and len({name_of(cell.text) for cell in labels}) == len(labels))
            if header and self.detail_rows(rows, get_cell, title, number, labels, extend, consumed):
                continue
            teacher = advisor_section
            for position, cell in enumerate(labels):
                label = name_of(cell.text)
                if ADVISOR.search(label):
                    teacher = True
                elif re.search('学生|参赛者|队长|负责人|申请人', label):
                    teacher = False
                if position and SKIP.search(labels[position-1].text) and TOKEN.search(cell.text):
                    continue
                if len(labels) == 1 and re.search(r'(?:登记表|明细表|汇总表|申请表|工作表|统计表|审批表|台账|清单)$', label):
                    continue
                if not valid_label(label) or SKIP.search(label) or INDEX.fullmatch(label):
                    self.inline(cell)
                    continue
                neighbor = get_cell(number, cell.col + cell.span)
                if neighbor and neighbor.empty() and not (len(labels) == 1 and cell.span > 1
                                                         and cell.col + cell.span > max(item.col for item in cells)):
                    if teacher and identify(label)[0] in ('name','phone','email'):
                        label = '指导教师' + label
                    self.add(neighbor, label)
                elif not neighbor or not neighbor.text.strip():
                    self.inline(cell)

    def detail_rows(self, rows, get_cell, title, number, labels, extend, consumed):
        group = len(self.lists)
        capacity = 0
        explicit = number + 1 in rows
        for offset in range(MAX_MEMBERS):
            target = number + offset + 1
            if target not in rows and (not extend or explicit):
                break
            row = rows.get(target, [])
            if any(BOUNDARY.search(cell.text.strip()) or SKIP.search(cell.text) for cell in row):
                break
            pairs = [(cell, get_cell(target, cell.col)) for cell in labels if not SKIP.search(cell.text)]
            useful = [dest for cell, dest in pairs if not INDEX.fullmatch(name_of(cell.text))]
            if not any(dest and (dest.empty() or TOKEN.search(dest.text)) for dest in useful):
                break
            if any(dest and dest.write and not dest.empty() and not TOKEN.search(dest.text) for dest in useful):
                break
            if any(dest and dest.span > cell.span for cell, dest in pairs):
                break
            capacity += 1
            consumed.add(target)
            for cell, dest in pairs:
                if dest and dest.empty():
                    self.add(dest, name_of(cell.text), offset, group=group)
                elif dest and TOKEN.search(dest.text):
                    self.inline(dest, offset, group)
        if capacity:
            self.lists.append(dict(where=f'{title} 第 {number} 行表头', capacity=capacity))
        return capacity


def fill(payload, export):
    if export and payload.get('reviewed') is not True:
        raise FormError('请先核对本次内容。')
    result = process(payload, export, GeneralScan)
    if not export:
        raw = payload['raw']
        result['fingerprint'] = hashlib.sha256(raw.encode('ascii') if isinstance(raw, str) else raw).hexdigest()
    return result


def batch(payload):
    jobs = payload.get('jobs')
    kind = payload.get('kind')
    if not isinstance(jobs, list) or not 1 <= len(jobs) <= 30 or kind not in MIME:
        raise FormError('每批可生成 1–30 份副本。')
    if len(payload['raw']) * len(jobs) > 52 * 1024**2:
        raise FormError('本批文件过大，请精简模板或分批生成。')
    output = BytesIO()
    with ZipFile(output, 'w') as archive:
        for index, values in enumerate(jobs, 1):
            content = fill({**payload, 'values': values}, True)
            archive.writestr(f'{index:02d}_已填写.{kind}', content)
            if output.tell() > 40 * 1024**2:
                raise FormError('本批文件超过 40 MB，请分批生成。')
    return output.getvalue()


def demo(kind):
    output = BytesIO()
    if kind == 'docx':
        from docx import Document
        document = Document()
        document.add_heading('会议通知', 0)
        document.add_paragraph('各位同事：')
        document.add_paragraph('本次会议的主题为“{{会议主题}}”，由{{主持人}}主持。请提前安排好时间。')
        document.add_paragraph('会议时间：____________________')
        document.add_paragraph('会议地点：____________________')
        table = document.add_table(rows=2, cols=2)
        table.style = 'Table Grid'
        table.cell(0, 0).text = '参会人员'
        table.cell(1, 0).text = '准备事项'
        document.save(output)
    else:
        from openpyxl import Workbook
        from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
        book = Workbook()
        sheet = book.active
        sheet.title = '领用清单'
        sheet.merge_cells('A1:F1')
        sheet['A1'] = '物资领用登记表'
        sheet.append(['领用部门', None, '领用日期', None, '经办人', None])
        sheet.append(['序号', '物品名称', '规格型号', '数量', '单位', '用途'])
        sheet.merge_cells('A10:F10')
        sheet['A10'] = '审核签字：'
        for column, width in zip('ABCDEF', [14, 24, 23, 18, 14, 27]):
            sheet.column_dimensions[column].width = width
        line = Side(style='thin', color='C7CFE1')
        for row in sheet.iter_rows(min_row=1, max_row=9, max_col=6):
            sheet.row_dimensions[row[0].row].height = 26
            for cell in row:
                cell.alignment = Alignment(vertical='center', horizontal='center')
                cell.border = Border(left=line, right=line, top=line, bottom=line)
                if cell.row in (1, 3):
                    cell.font = Font(bold=True, color='233C73')
                    cell.fill = PatternFill('solid', fgColor='E6EBFA')
        book.save(output)
    return output.getvalue()
