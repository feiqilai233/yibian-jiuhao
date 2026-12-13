"""Identify writable spaces in an Office form and patch only confirmed values."""

import base64
import posixpath
import re
from dataclasses import dataclass
from io import BytesIO
from zipfile import ZipFile

from lxml import etree
from openpyxl.utils import column_index_from_string, get_column_letter, range_boundaries


WORD = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
SHEET = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
REL = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'
SPACE = '{http://www.w3.org/XML/1998/namespace}space'
MIME = {
    'docx': 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    'xlsx': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
}
ALIASES = {
    'name': '姓名|名字|学生姓名|参赛者姓名|参赛人姓名|参赛选手姓名|参赛学生姓名|选手姓名|成员姓名|队员姓名|队员名字|参赛队员姓名|报名人姓名|申请人姓名|联系人姓名|name',
    'sid': '学号|学生学号|学生编号|学籍号|学生证号|学号/工号|studentid',
    'cls': '班级|所在班级|专业班级|班级名称|行政班级|班别|班级全称|class',
    'phone': '手机|电话|联系电话|联系方式|手机号|手机号码|联系电话号码|联系手机|移动电话|电话号码|本人手机|常用电话|phone|mobile',
    'email': '邮箱|电子邮箱|电子邮件|电子邮件地址|邮箱地址|联系邮箱|常用邮箱|email|e-mail',
    'gender': '性别', 'school': '学校|学校名称|所在学校|院校|所在院校|高校名称|参赛学校|院校名称',
    'college': '学院|院系|所在学院|所属学院|二级学院|所在院系|学院名称|系别|学院/系',
    'major': '专业|所学专业|专业名称|所在专业', 'grade': '年级|所在年级',
    'serial': '序号|编号|no.|no', 'role': '角色|队内职务|成员身份|队内角色|队内身份|身份|职务',
    'team': '队名|队伍名称|队伍名|团队名称|团队名|参赛队名称|参赛队伍名称|参赛队名|参赛团队名称|组名',
    'event': '赛事|赛事名称|竞赛名称|比赛名称|活动名称|竞赛项目|比赛项目|参赛项目|赛项名称',
    'teacher': '指导教师|指导老师|指导老师姓名|指导教师姓名|指导教师名字|指导教师信息姓名|导师姓名|指导导师',
    'captain': '队长|负责人|团队负责人|项目负责人|队伍负责人|队长姓名|负责人姓名|领队姓名|联系人',
}
KEYS = {alias: key for key, aliases in ALIASES.items() for alias in aliases.split('|')}
SHARED = {'team', 'event', 'teacher', 'captain'}
PRIVATE = set(ALIASES) - SHARED
SKIP = re.compile('签字|签名|签章|盖章|公章|审核|审批|意见|身份证|证件号|密码|承诺书')
STOP = re.compile(r'^(注[：:]|说明|填表|备注|合计|总计|指导|教师|老师|导师|评委|单位|学校推荐|承诺|请填写|以下)')
EMPTY = re.compile(r'^[\s_＿﹍…]*$')
TOKEN = re.compile(r'\{\{\s*([^{}\n]{1,35}?)\s*\}\}')
LINE = re.compile(r'([姓学班性电手专年][ \u3000]+[名号级别话机业院校]|[\u4e00-\u9fffA-Za-z*＊-]{1,18})'
                  r'[ \u3000]*[：:][ \u3000]*([_＿]{2,}|(?=$))')
ADVISOR = re.compile(r'指导(?:教师|老师|导师)|导师|教师信息|老师信息|职称')
MEMBER_TAG = re.compile(r'^(?:队员|成员|选手|参赛人|参赛者)\s*(\d{1,2})[：:]?$')
MAX_MEMBERS = 50


class FormError(ValueError):
    pass


def identify(label):
    clean = re.sub(r'[\s:：*＊]|[（(](?:必填|选填|全称|必选|11位|可选)[）)]', '', label).lower()
    if clean in KEYS:
        return KEYS[clean], None
    match = re.fullmatch(r'(队长|负责人|联系人|队员|成员|选手|学生|参赛者|参赛人|参赛队员)(\d{0,2})[.、-]?(.*)', clean)
    if match:
        prefix, number, rest = match.groups()
        key = KEYS.get(rest)
        if key in PRIVATE:
            if number:
                return key, max(0, int(number) - 1)
            return key, 0 if prefix in ('队长', '负责人', '联系人') else None
    return '', None


@dataclass
class Cell:
    col: int
    text: str
    where: str
    write: object
    span: int = 1

    def empty(self):
        return self.write is not None and bool(EMPTY.fullmatch(self.text))


class Scan:
    numeric_labels = frozenset()

    def __init__(self, values):
        self.values = values
        self.fields = []
        self.warnings = []
        self.lists = []
        self.assigned = set()
        self.written = 0

    def warn(self, message):
        if message not in self.warnings and len(self.warnings) < 20:
            self.warnings.append(message)

    def add(self, cell, label, member=None, bounds=None, group=None, advisor=False):
        if not cell.write or SKIP.search(label) or (cell.where, bounds) in self.assigned:
            return
        if len(self.fields) >= 3000:
            raise FormError('可填位置过多，请只保留需要的报名表后重试。')
        self.assigned.add((cell.where, bounds))
        key, fixed = identify(label)
        if advisor and key in PRIVATE:
            key = 'teacher' if key == 'name' else ''
            label = '教师 · ' + label
            member = fixed = None
        if fixed is not None:
            member = fixed
        if key in SHARED:
            member = None
        elif member is None and key in PRIVATE:
            member = 0
        field_id = str(len(self.fields))
        self.fields.append(dict(id=field_id, where=cell.where, label=label, key=key,
                                member=member, group=group))
        value = self.values.get(field_id, '')
        if not isinstance(value, str) or len(value) > 500 or re.search(r'[\x00-\x1f]', value):
            raise FormError('每格请填写不超过 500 字的单行文字。')
        if value.strip():
            cell.write(*(bounds or (0, len(cell.text))), value.strip(), label)
            self.written += 1

    def inline(self, cell, member=None, group=None, advisor=False):
        if not cell.write:
            return
        matches = [(match.span(), match[1].strip()) for match in TOKEN.finditer(cell.text)]
        matches.extend((match.span(2), match[1]) for match in LINE.finditer(cell.text)
                       if identify(match[1])[0] or match[2])
        for bounds, label in sorted(matches, reverse=True):
            prefix = cell.text[:bounds[0]]
            teacher = advisor or bool(ADVISOR.search(prefix) and not re.search(r'队长|队员|参赛者', prefix))
            self.add(cell, label, member, bounds, group, teacher)

    def grid(self, rows, get_cell, title, extend=False, advisor_section=False):
        consumed = set()
        for number, cells in sorted(rows.items()):
            if number in consumed:
                continue
            nonempty = [cell for cell in cells if not EMPTY.fullmatch(cell.text)]
            if not nonempty:
                continue
            lead = nonempty[0].text.strip()
            if len(nonempty) == 1 and not identify(lead)[0]:
                if ADVISOR.search(lead):
                    advisor_section = True
                elif re.search('学生|成员|队员|参赛人|选手', lead):
                    advisor_section = False
            if re.search('队长|队员|参赛人|成员|选手', lead):
                advisor_section = False
            header = [cell for cell in nonempty if identify(cell.text)[0] in PRIVATE]
            adjacent = any(first.col + first.span == second.col for first, second in zip(header, header[1:]))
            keys = {identify(cell.text)[0] for cell in header}
            advisor_row = advisor_section or any(ADVISOR.search(cell.text) for cell in nonempty)
            if advisor_row and adjacent and len(keys) >= 2 and 'sid' not in keys:
                for label in header:
                    dest = get_cell(number + 1, label.col)
                    if dest and dest.empty():
                        self.add(dest, label.text.strip(), advisor=True)
                continue
            if adjacent and len(keys) >= 2 and keys & {'name', 'sid', 'phone', 'email'}:
                group = len(self.lists)
                capacity = 0
                explicit_rows = number + 1 in rows
                for offset in range(MAX_MEMBERS):
                    target = number + offset + 1
                    if target not in rows and (not extend or explicit_rows):
                        break
                    row = rows.get(target, [])
                    if any(SKIP.search(cell.text) or STOP.search(cell.text.strip()) for cell in row):
                        break
                    pairs = [(label, get_cell(target, label.col)) for label in nonempty
                             if len(label.text.strip()) <= 30 and not SKIP.search(label.text)]
                    main = [(label, dest) for label, dest in pairs if label in header and
                            identify(label.text)[0] not in ('serial', 'role')]
                    if not any(dest and (dest.empty() or TOKEN.search(dest.text)) for label, dest in main):
                        break
                    if any(dest and not dest.empty() and not TOKEN.search(dest.text) for label, dest in main):
                        self.warn(f'{title} 第 {target} 行已有内容或受保护，名单回填在此停止。')
                        break
                    consumed.add(target)
                    capacity += 1
                    for label, dest in pairs:
                        if dest and dest.empty():
                            self.add(dest, label.text.strip(), offset, group=group)
                        elif dest and TOKEN.search(dest.text):
                            self.inline(dest, offset, group)
                self.lists.append(dict(where=f'{title} 第 {number} 行表头', capacity=capacity))
                continue
            member_tag = MEMBER_TAG.fullmatch(lead)
            row_member = max(0, int(member_tag[1]) - 1) if member_tag else None
            for cell in nonempty:
                label = cell.text.strip()
                key, fixed = identify(label)
                if ADVISOR.search(label):
                    advisor_row = True
                elif key == 'captain' or MEMBER_TAG.fullmatch(label):
                    advisor_row = False
                if key in ('serial', 'role'):
                    continue
                if SKIP.search(label):
                    self.inline(cell, row_member, advisor=advisor_row)
                    continue
                neighbor = get_cell(number, cell.col + cell.span)
                if neighbor and neighbor.empty() and (key or (
                        len(nonempty) >= 2 and len(label) <= 12 and re.fullmatch(r'[\u4e00-\u9fff]+[：:]?', label)
                        and not STOP.search(label))):
                    self.add(neighbor, label, fixed if fixed is not None else row_member, advisor=advisor_row)
                else:
                    self.inline(cell, row_member, advisor=advisor_row)


def change_runs(nodes, start, end, value):
    position = 0
    inserted = False
    for node in nodes:
        text = node.text or ''
        after = position + len(text)
        if (after > start and position < end) or (start == end and not inserted and position <= start <= after):
            node.text = text[:max(0, start - position)] + ('' if inserted else value) + text[max(0, end - position):]
            node.set(SPACE, 'preserve')
            inserted = True
        position = after
    if not inserted:
        nodes[0].text = value


def word_cell(element, col, where, span=1):
    nodes = list(element.iter(WORD + 't'))
    text = ''.join(node.text or '' for node in nodes)
    def write(start, end, value, label):
        if not nodes:
            paragraph = element if element.tag == WORD + 'p' else element.find(WORD + 'p')
            if paragraph is None:
                paragraph = etree.SubElement(element, WORD + 'p')
            run = paragraph.find(WORD + 'r')
            if run is None:
                run = etree.SubElement(paragraph, WORD + 'r')
            nodes.append(etree.SubElement(run, WORD + 't'))
        change_runs(nodes, start, end, value)
    blocked = any(element.find('.//' + WORD + tag) is not None for tag in
                  ('drawing', 'pict', 'tbl', 'fldChar', 'fldSimple', 'sdt', 'object', 'del', 'ins'))
    return Cell(col, text, where, None if blocked else write, span)


def scan_word(read, scan):
    path = 'word/document.xml'
    root = read(path)
    body = root.find(WORD + 'body')
    if body is None:
        raise FormError('无法识别 Word 正文，请另存为普通 .docx。')
    for index, paragraph in enumerate(body.findall(WORD + 'p'), 1):
        scan.inline(word_cell(paragraph, 1, f'正文 · 第 {index} 段'))
    for index, table in enumerate(body.findall(WORD + 'tbl'), 1):
        title = f'表 {index}'
        rows, positions = {}, {}
        for number, row in enumerate(table.findall(WORD + 'tr'), 1):
            before = row.find(f'{WORD}trPr/{WORD}gridBefore')
            col = 1 + (int(before.get(WORD + 'val')) if before is not None else 0)
            rows[number] = []
            for element in row.findall(WORD + 'tc'):
                width = element.find(f'{WORD}tcPr/{WORD}gridSpan')
                span = int(width.get(WORD + 'val')) if width is not None else 1
                merge = element.find(f'{WORD}tcPr/{WORD}vMerge')
                if merge is None or merge.get(WORD + 'val') == 'restart':
                    cell = word_cell(element, col, f'{title} · {number} 行 {col} 列', span)
                    positions[number, col] = cell
                    rows[number].append(cell)
                col += span
        previous = table.getprevious()
        heading = ''
        if previous is not None and previous.tag == WORD + 'p':
            heading = ''.join(node.text or '' for node in previous.iter(WORD + 't')).strip()
        advisor = bool(ADVISOR.search(heading) and not re.search(r'[：:{}_＿]', heading))
        scan.grid(rows, lambda number, col: positions.get((number, col)), title, advisor_section=advisor)
    return {path: root}


def text_nodes(element):
    return ''.join(node.text or '' for node in element.iter(SHEET + 't'))


def scan_sheet(root, title, shared, scan):
    data = root.find(SHEET + 'sheetData')
    protection = root.find(SHEET + 'sheetProtection')
    if data is None or (protection is not None and protection.get('sheet') in ('1', 'true')):
        scan.warn(f'已跳过无法读取或受保护的工作表：{title}')
        return
    row_nodes, elements, spans, covered = {}, {}, {}, set()
    for merged in root.iter(SHEET + 'mergeCell'):
        left, top, right, bottom = range_boundaries(merged.get('ref'))
        if len(covered) + (bottom - top + 1) * (right - left + 1) > 100000:
            raise FormError('合并范围过大，请只保留报名表区域。')
        spans[top, left] = right - left + 1
        covered.update((number, col) for number in range(top, bottom + 1)
                       for col in range(left, right + 1) if (number, col) != (top, left))
    for row in data.findall(SHEET + 'row'):
        number = int(row.get('r'))
        row_nodes[number] = row
        for element in row.findall(SHEET + 'c'):
            col = column_index_from_string(re.sub(r'\d+', '', element.get('r')))
            elements[number, col] = element
    if len(elements) > 100000 or len(row_nodes) > 20000:
        raise FormError('工作表过大，请只保留报名表区域。')
    hidden = set()
    for column in root.iter(SHEET + 'col'):
        if column.get('hidden') in ('1', 'true'):
            hidden.update(range(int(column.get('min')), min(16384, int(column.get('max'))) + 1))

    def make_cell(number, col):
        if (number, col) in covered or col in hidden or col > 16384 or number > 1048576:
            return None
        row = row_nodes.get(number)
        if row is not None and row.get('hidden') in ('1', 'true'):
            return None
        address = get_column_letter(col) + str(number)
        element = elements.get((number, col))
        text, locked = '', False
        if element is not None:
            text = element.findtext(SHEET + 'v', '')
            if element.get('t') == 's':
                text = shared[int(text)]
            elif element.get('t') == 'inlineStr':
                text = text_nodes(element)
            locked = element.find(SHEET + 'f') is not None

        def write(start, end, value, label):
            nonlocal text, element
            target = row_nodes.get(number)
            if target is None:
                target = etree.Element(SHEET + 'row', r=str(number))
                next_row = min((index for index in row_nodes if index > number), default=None)
                data.insert(data.index(row_nodes[next_row]) if next_row else len(data), target)
                row_nodes[number] = target
            if element is None:
                element = etree.Element(SHEET + 'c', r=address)
                for index, sibling in enumerate(target):
                    if sibling.tag != SHEET + 'c' or column_index_from_string(re.sub(r'\d+', '', sibling.get('r'))) > col:
                        target.insert(index, element)
                        break
                else:
                    target.append(element)
                elements[number, col] = element
            text = text[:start] + value + text[end:]
            for child in list(element):
                if child.tag in (SHEET + 'v', SHEET + 'is'):
                    element.remove(child)
            if (label in scan.numeric_labels and text == value and len(text) <= 15 and
                    re.fullmatch(r'-?(?:0|[1-9]\d*)(?:\.\d+)?', text, re.ASCII)):
                element.set('t', 'n')
                number_node = etree.Element(SHEET + 'v')
                number_node.text = text
                element.insert(0, number_node)
                return
            element.set('t', 'inlineStr')
            inline = etree.Element(SHEET + 'is')
            element.insert(0, inline)
            node = etree.SubElement(inline, SHEET + 't')
            node.set(SPACE, 'preserve')
            node.text = text
        return Cell(col, text, f'{title} · {address}', None if locked else write, spans.get((number, col), 1))

    rows = {number: [] for number in row_nodes}
    for number, col in sorted(elements):
        cell = make_cell(number, col)
        if cell:
            rows[number].append(cell)
    scan.grid(rows, make_cell, title, extend=True)
    dimension = root.find(SHEET + 'dimension')
    if dimension is not None and elements:
        left, top, right, bottom = range_boundaries(dimension.get('ref'))
        for number, col in elements:
            left, top, right, bottom = min(left, col), min(top, number), max(right, col), max(bottom, number)
        dimension.set('ref', f'{get_column_letter(left)}{top}:{get_column_letter(right)}{bottom}')


def scan_excel(read, names, scan):
    workbook = read('xl/workbook.xml')
    rels = read('xl/_rels/workbook.xml.rels')
    paths = {link.get('Id'): posixpath.normpath(posixpath.join('xl', link.get('Target'))).lstrip('/')
             for link in rels if link.get('Type', '').endswith('/worksheet') and not link.get('TargetMode')}
    shared = []
    if 'xl/sharedStrings.xml' in names:
        shared = [text_nodes(item) for item in read('xl/sharedStrings.xml').findall(SHEET + 'si')]
    results = {}
    for sheet in workbook.iter(SHEET + 'sheet'):
        path = paths.get(sheet.get(REL + 'id'))
        if not path or not path.startswith('xl/worksheets/') or sheet.get('state', 'visible') != 'visible':
            continue
        root = read(path)
        previous = scan.written
        scan_sheet(root, sheet.get('name'), shared, scan)
        if scan.written > previous:
            results[path] = root
    return results


def decode_file(payload):
    source = base64.b64decode(payload['raw'], validate=True)
    if len(source) > 10 * 1024 * 1024:
        raise FormError('文件请控制在 10 MB 以内。')
    return source


def check_archive(archive):
    entries = archive.infolist()
    names = set(archive.namelist())
    if len(entries) > 1500 or len(entries) != len(names) or sum(item.file_size for item in entries) > 48 * 1024**2:
        raise FormError('文件结构过大或有重复项，请精简后重试。')
    if any(name.lower().endswith('vbaproject.bin') or name.startswith('_xmlsignatures/') for name in names):
        raise FormError('不处理带宏或已数字签名的文件。')
    return names


def read_xml(archive, path):
    parser = etree.XMLParser(resolve_entities=False, no_network=True, load_dtd=False)
    root = etree.fromstring(archive.read(path), parser)
    if root.getroottree().docinfo.doctype:
        raise FormError('不支持含 DTD 的表格。')
    return root


def process(payload, export=False, scanner=Scan):
    kind = payload.get('kind')
    if kind not in MIME:
        raise FormError('请选择 .docx 或 .xlsx 文件。旧版 .doc / .xls 请先另存为新版格式。')
    source = decode_file(payload)
    values = payload.get('values', {}) if export else {}
    if not isinstance(values, dict):
        raise FormError('请重新识别模板。')
    scan = scanner(values)
    with ZipFile(BytesIO(source)) as archive:
        names = check_archive(archive)
        def read(path):
            return read_xml(archive, path)
        if kind == 'docx' and 'word/settings.xml' in names:
            protection = read('word/settings.xml').find(WORD + 'documentProtection')
            if protection is not None and protection.get(WORD + 'enforcement') in ('1', 'true', 'on'):
                raise FormError('此 Word 限制编辑，请使用可编辑的空白原表。')
        changes = scan_word(read, scan) if kind == 'docx' else scan_excel(read, names, scan)
        if not export:
            return dict(fields=scan.fields, warnings=scan.warnings, lists=scan.lists)
        if not scan.written or set(values) - {field['id'] for field in scan.fields}:
            raise FormError('没有有效的回填位置，请重新识别并核对。')
        output = BytesIO()
        with ZipFile(output, 'w') as result:
            for item in archive.infolist():
                if item.filename in changes:
                    content = etree.tostring(changes[item.filename], encoding='UTF-8',
                                             xml_declaration=True, standalone=True)
                else:
                    content = archive.read(item)
                result.writestr(item, content)
        return output.getvalue()


def example(kind):
    title = '校园创意挑战赛 · 团队报名表（示例）'
    header = ['序号', '姓名', '学号', '班级', '联系电话', '电子邮箱']
    note = '注：请核对成员顺序和联系方式，第一位为队长。'
    output = BytesIO()
    if kind == 'docx':
        from docx import Document
        from docx.shared import Cm, Pt
        document = Document()
        section = document.sections[0]
        section.left_margin = section.right_margin = Cm(1.5)
        document.styles['Normal'].font.size = Pt(10)
        document.add_heading(title, level=1)
        document.add_paragraph('队伍名称：__________     指导老师：__________')
        table = document.add_table(rows=4, cols=len(header))
        table.style = 'Table Grid'
        for index, width in enumerate([1.2, 2.1, 3, 3, 3.2, 5.5]):
            table.columns[index].width = Cm(width)
            for cell in table.columns[index].cells:
                cell.width = Cm(width)
            table.cell(0, index).text = header[index]
        for row in table.rows:
            row.height = Cm(1.0)
        document.add_paragraph(note)
        document.save(output)
    else:
        from openpyxl import Workbook
        from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
        book = Workbook()
        sheet = book.active
        sheet.title = '团队报名'
        sheet.merge_cells('A1:F1')
        sheet['A1'] = title
        sheet['A1'].font = Font(size=15, bold=True, color='33447A')
        sheet.merge_cells('A2:B2')
        sheet['A2'] = '队伍名称'
        sheet.merge_cells('C2:D2')
        sheet['E2'] = '指导老师'
        sheet.append(header)
        sheet.merge_cells('A7:F7')
        sheet['A7'] = note
        line = Side(style='thin', color='B8C2D6')
        for index, width in enumerate([9, 14, 18, 18, 19, 32], 1):
            sheet.column_dimensions[get_column_letter(index)].width = width
        for row in sheet.iter_rows(min_row=1, max_row=6, max_col=6):
            sheet.row_dimensions[row[0].row].height = 30
            for cell in row:
                cell.alignment = Alignment(horizontal='center', vertical='center')
                cell.border = Border(left=line, right=line, top=line, bottom=line)
                if cell.row == 3:
                    cell.fill = PatternFill('solid', fgColor='E7EAFB')
        book.save(output)
    return output.getvalue()
