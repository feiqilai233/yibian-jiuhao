"""Read briefings and tabular sources, keeping every match traceable to its input line."""

import csv
import re
import unicodedata
from datetime import datetime
from io import BytesIO, StringIO
from zipfile import ZipFile

from openpyxl import load_workbook
from openpyxl.utils import column_index_from_string

from formfill import FormError, SHEET, SKIP, WORD, check_archive, decode_file, read_xml


MAX_TEXT = 80000
GROUPS = (
    '手机|电话|手机号|手机号码|联系电话|电话号码|联系手机|联系方式|phone|mobile',
    '姓名|名字|人员姓名|员工姓名|学生姓名|name', '邮箱|电子邮箱|邮件地址|email|e-mail',
    '部门|部门名称|所属部门|所在部门', '员工编号|工号|员工工号', '班级|所在班级',
    '会议主题|会议名称|议题|主题', '会议时间|开会时间|时间', '会议地点|开会地点|地点|会议室',
    '参会人员|参会人|与会人员|参加人员', '主持人|会议主持人|主持',
    '物品名称|物资名称|品名|商品名称', '规格|型号|规格型号', '数量|领用数量|件数',
    '计量单位|单位', '用途|领用用途', '总金额|合计金额|金额合计', '项目名|项目名称',
    '活动名|活动名称', '申请人姓名|申请人', '公司名称|企业名称|公司全称',
    '住址|居住地址', '通讯地址|通信地址', '经办人|经办人姓名', '负责人|负责人姓名',
    '订单号|订单编号', '发票号码|发票号', '填表日期|填写日期', '学号|学生学号|studentid',
)
ALIASES = {word: names.split('|')[0] for names in GROUPS for word in names.split('|')}
PAIR = re.compile(r'(?:^|[\s,，;；、。])([^\s:：=，,;；。]{1,30})\s*[:：=]\s*')
JOIN_WORDS = r'(?:安排在|定于|定在|位于|为|是|在)'


def normalized(name):
    name = unicodedata.normalize('NFKC', name).lower()
    return re.sub(r'\s+|[＊*:]|[(](?:必填|选填|可选)[)]', '', name)


def key(name):
    clean = normalized(name)
    return ALIASES.get(clean, clean)


def clean_cell(value):
    if value is None:
        return ''
    if isinstance(value, datetime):
        return value.isoformat(sep=' ', timespec='minutes') if value.time() != datetime.min.time() else value.date().isoformat()
    return re.sub(r'[\t\r\n]+', ' ', str(value)).strip()


def word_text(archive):
    body = read_xml(archive, 'word/document.xml').find(WORD + 'body')
    lines = []
    for item in body:
        if item.tag == WORD + 'p':
            separators = {WORD + 'br':'\n', WORD + 'tab':'\t', WORD + 'cr':'\n'}
            lines.append(''.join((node.text or '') if node.tag == WORD + 't'
                                 else separators.get(node.tag, '') for node in item.iter()))
        if item.tag == WORD + 'tbl':
            lines.append('')
            for row in item.findall(WORD + 'tr'):
                values = [''.join(node.text or '' for node in cell.iter(WORD + 't')) for cell in row.findall(WORD + 'tc')]
                lines.append('\t'.join(clean_cell(value) for value in values))
            lines.append('')
    return '\n'.join(lines)


def excel_text(data, archive):
    for path in archive.namelist():
        if not re.fullmatch(r'xl/worksheets/[^/]+\.xml', path):
            continue
        sheet_xml = read_xml(archive, path)
        for cell in sheet_xml.iter(SHEET + 'c'):
            address = cell.get('r', '')
            match = re.fullmatch(r'([A-Z]+)(\d+)', address)
            if not match or int(match[2]) > 3000 or column_index_from_string(match[1]) > 100:
                raise FormError('资料区域超过 3000 行或 100 列，请只复制所需区域。')
    book = load_workbook(BytesIO(data), read_only=True, data_only=True, keep_links=False)
    lines = []
    try:
        for sheet in book.worksheets:
            if sheet.sheet_state != 'visible':
                continue
            sheet.reset_dimensions()
            for row in sheet.iter_rows():
                cells = []
                for cell in row:
                    value = clean_cell(cell.value)
                    style = cell.number_format or ''
                    if isinstance(cell.value, int) and re.fullmatch('0{2,30}', style):
                        value = value.zfill(len(style))
                    cells.append(value)
                lines.append('\t'.join(cells).rstrip('\t'))
            lines.append('')
    finally:
        book.close()
    return '\n'.join(lines)


def extract(payload, ocr):
    data = decode_file(payload)
    kind = payload.get('kind')
    notice = ''
    if kind in ('docx', 'xlsx'):
        with ZipFile(BytesIO(data)) as archive:
            check_archive(archive)
            if kind == 'docx':
                text = word_text(archive)
            else:
                text = excel_text(data, archive)
                notice = 'Excel 读取可见工作表的已保存值。请核对公式结果、日期与前导零。'
    elif kind in ('csv', 'txt'):
        try:
            text = data.decode('utf-8-sig')
        except UnicodeDecodeError:
            text = data.decode('gb18030')
        if kind == 'csv':
            delimiter = '\t' if '\t' in text.partition('\n')[0] else ','
            rows = csv.reader(StringIO(text), delimiter=delimiter)
            text = '\n'.join('\t'.join(clean_cell(value) for value in row) for row in rows)
    elif kind in ('png', 'jpg', 'jpeg'):
        from PIL import Image
        with Image.open(BytesIO(data)) as image:
            if image.width * image.height > 16000000 or image.format not in ('PNG', 'JPEG'):
                raise FormError('请用不超过 1600 万像素的 PNG 或 JPEG 图片。')
        text = ocr(data)
        notice = '图片使用本机 OCR 转文字，请逐项核对，特别是数字和姓名。'
    else:
        raise FormError('不支持这种资料，请用 Word、Excel、CSV、TXT、PNG 或 JPG。')
    if not text.strip() or '\x00' in text:
        raise FormError('未读到可用文字，请粘贴文字或更换资料。')
    if len(text) > MAX_TEXT:
        raise FormError('资料过长，请只导入需要的部分（最多 8 万字）。')
    return dict(text=text.strip('\r\n'), notice=notice)


def split_line(line, matches):
    if '\t' in line:
        return [value.strip() for value in line.split('\t')]
    if re.search('[,，]', line) and not matches:
        return [value.strip() for value in next(csv.reader([line.replace('，', ',')]))]
    return None


def match(payload):
    text = payload.get('text', '')
    labels = payload.get('labels', [])
    if not isinstance(text, str) or len(text) > MAX_TEXT or not isinstance(labels, list) or len(labels) > 3000:
        raise FormError('请将资料控制在 8 万字以内。')
    targets = {key(label) for label in labels}
    known = {label for label in labels if 1 < len(label) <= 30}
    known.update(alias for alias in ALIASES if key(alias) in targets)
    phrases = '|'.join(re.escape(label) for label in sorted(known, key=len, reverse=True))
    sentence = re.compile(r'(?:^|[\s,，;；、。])(' + phrases + r')\s*' + JOIN_WORDS + r'\s*') if phrases else None
    choices, warnings, rows = [], [], []
    headers, records, numbers = [], [], []

    def add(label, value, line, inferred=False):
        label = label.strip(' *＊:：')
        if not value or not label or SKIP.search(label):
            return
        if len(value) > 500 or len(label) > 40:
            raise FormError(f'第 {line} 行字段太长，请精简（字段名 40 字、内容 500 字以内）。')
        choices.append(dict(label=label, values=[value], lines=[line], column=False, inferred=inferred))

    def flush():
        if not rows:
            return
        first = rows[0][1]
        across = sum(key(name) in targets for name in first if name)
        down = sum(key(parts[0]) in targets for line, parts in rows if parts[0])
        is_pairs = (len(rows) == 1 or (len(first) % 2 == 0 and (
            (down > across and across < 2) or all(name.endswith(('：', ':')) for name in first[::2])
            or (len(first) >= 4 and all(key(name) in targets for name in first[::2])
                and not any(key(name) in targets for name in first[1::2])))))
        if is_pairs:
            for line, parts in rows:
                for col in range(0, len(parts) - 1, 2):
                    add(parts[col], parts[col + 1], line)
                if len(parts) % 2:
                    warnings.append(f'第 {line} 行最后一项没有配对。')
        elif headers and headers != first:
            raise FormError(f'第 {rows[0][0]} 行出现不同表头。请每次只使用一种明细表，其他资料写成“字段：内容”。')
        else:
            headers[:] = first
            if len(first) > 100 or any(len(name) > 40 for name in first):
                raise FormError('表头过长或超过 100 列，请检查第一行是否为字段名。')
            for line, parts in rows[1:]:
                if len(parts) > len(headers) and any(parts[len(headers):]):
                    raise FormError(f'第 {line} 行比表头多出数据，请核对列数。')
                if any(len(value) > 500 for value in parts):
                    raise FormError(f'第 {line} 行有内容超过 500 字，请精简。')
                records.append(parts + [''] * (len(first) - len(parts)))
                numbers.append(line)
        rows.clear()

    ignored = []
    for number, line in enumerate(text.splitlines(), 1):
        if '\t' not in line:
            line = re.sub(r'(?:^|(?<=[，,；;。]))\s*((?:[\u4e00-\u9fff] +){1,6}[\u4e00-\u9fff])(?=\s*[:：])',
                          lambda match: normalized(match[1]), line)
        matches = [item for item in PAIR.finditer(line) if not item[1].isdigit()]
        if sentence and '\t' not in line:
            found = list(sentence.finditer(line))
            if found:
                starts = {item.start() for item in found}
                matches = sorted(found + [item for item in matches if item.start() not in starts],
                                 key=lambda item: item.start())
        parts = split_line(line, matches)
        if parts and any(parts):
            rows.append((number, parts))
            continue
        flush()
        if not line.strip():
            continue
        if not matches:
            pair = line.strip().split(None, 1)
            if len(pair) == 2 and key(pair[0]) in targets:
                add(pair[0], pair[1], number)
            else:
                ignored.append(number)
        for index, item in enumerate(matches):
            end = matches[index+1].start() if index + 1 < len(matches) else len(line)
            value = line[item.end():end].strip(' \t;；，,')
            inferred = item.re is sentence
            add(item[1], value.rstrip('。') if inferred else value, number, inferred)
    flush()
    if len(records) > 200 or len(choices) + len(headers) > 150:
        raise FormError('一次最多解析 200 行明细、150 个资料字段，请分批处理。')
    if ignored:
        warnings.append('未拆分资料第 ' + '、'.join(map(str, ignored[:6])) + ' 行，请检查或改成“字段：内容”。')
    for index, label in enumerate(headers):
        if label and not SKIP.search(label):
            choices.append(dict(label=label, values=[record[index] for record in records], lines=numbers, column=True))
    matches = {}
    for label in set(labels):
        matches[label] = [index for index, choice in enumerate(choices) if key(choice['label']) == key(label)]
    return dict(choices=choices, matches=matches, count=len(records), warnings=warnings[:8])
