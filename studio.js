'use strict';

const ui = id => document.getElementById(id);
const demos = {
  docx: {
    name:'会议通知.docx',
    text:'主题：校园创意市集筹备会\n时间：12 月 18 日 14:00\n地点：综合楼 302 室\n主持人：陈一\n参会人员：各组负责人\n准备事项：请带上摊位图和物料预算。'
  },
  xlsx: {
    name:'物资领用登记表.xlsx',
    text:'领用部门：活动策划组\n领用日期：2026-12-18\n经办人：周宁\n\n品名\t规格\t领用数量\t计量单位\t用途\n记录本\tA5\t12\t本\t现场登记\n白板笔\t黑色\t6\t支\t活动签到\n桌牌\t竖版\t8\t个\t摊位指引'
  }
};
let template = null;
let revision = 0;
let timer;
let reading = false;
let exporting = false;
let example = false;
let sourceFiles = [];
let notices = [];
let items = [];
let jobs = 1;
let onlyPending = false;
let choices = [];
let rules = new Map();
let newRules = new Map();
let omitted = false;

function node(tag, text, className) {
  const element = document.createElement(tag);
  if (text !== undefined) element.textContent = text;
  if (className) element.className = className;
  return element;
}

function show(id, value) {
  ui(id).textContent = value;
}

function suffix(file) {
  return file.name.split('.').pop().toLowerCase();
}

function encode(file) {
  if (file.size > 10 * 1024 * 1024) throw Error(file.name + ' 超过 10 MB，请精简后再放入。');
  return new Promise((resolve,reject) => {
    const reader = new FileReader();
    reader.onload = () => resolve(reader.result.split(',')[1]);
    reader.onerror = () => reject(Error('读取失败，请确认文件未被占用。'));
    reader.readAsDataURL(file);
  });
}

async function post(route, payload, binary = false) {
  const response = await fetch('/api/' + route, {
    method:'POST', headers:{'Content-Type':'application/json'}, body:JSON.stringify(payload)
  });
  if (!response.ok) {
    const data = await response.json().catch(() => ({}));
    throw Error(data.error || '请求失败，请确认已启动新版工作台。');
  }
  return binary ? response.blob() : response.json();
}

function clearPreview() {
  revision++;
  clearTimeout(timer);
  items = [];
  choices = [];
  omitted = false;
  rules.clear();
  newRules.clear();
  jobs = 1;
  onlyPending = false;
  ui('pending').setAttribute('aria-pressed','false');
  show('pending','只看待核对');
  ui('approved').checked = false;
  ui('download').disabled = true;
  ui('rows').replaceChildren();
  ui('preview').hidden = ui('filters').hidden = true;
  ui('method').hidden = true;
  for (const id of ['result','error','warnings','mode']) show(id,'');
}

function inputs() {
  const hasText = Boolean(ui('text').value.trim());
  ui('remove').hidden = !template;
  ui('removeText').hidden = !hasText;
  show('fileName', template ? template.name : '拖入模板，或点击选择');
  show('fileHint',template ? '已读取 · 点击可替换模板' : 'Word .docx / Excel .xlsx · 单个文件 ≤ 10 MB');
  show('sourceName',example ? '演示资料 · 仅用于试填' : sourceFiles.join('、') ||
    (hasText ? '已粘贴 ' + ui('text').value.length + ' 字' : '支持 Word、Excel、CSV、TXT 和图片（本机 OCR）'));
  show('status',[...new Set(notices)].join('\n'));
}

function clearText() {
  ui('text').value = '';
  sourceFiles = [];
  notices = [];
  example = false;
}

async function ingest(blank, files = [], demoKind = '') {
  if (reading || exporting) return;
  reading = true;
  clearPreview();
  ui('text').readOnly = true;
  for (const button of document.querySelectorAll('main button')) button.disabled = true;
  show('status','正在本机读取文件…');
  show('summary','正在识别，请稍候。');
  try {
    if (demoKind) {
      const response = await fetch('/api/demo.' + demoKind);
      if (!response.ok) throw Error('示例暂时不可用，请重新启动工作台。');
      blank = new File([await response.blob()],demos[demoKind].name);
    }
    let target = template;
    if (blank) {
      const kind = suffix(blank);
      if (!['docx','xlsx'].includes(kind)) throw Error('请把可编辑的 .docx 或 .xlsx 放在模板区，其他文件放在资料区。');
      const payload = {mode:'general', kind, raw:await encode(blank)};
      const analysis = await post('inspect',payload);
      target = {name:blank.name, payload, ...analysis};
    }
    if (files.length > 8) throw Error('每次最多添加 8 份资料。');
    const additions = [];
    const hints = [];
    for (const file of files) {
      const data = await post('material',{kind:suffix(file),raw:await encode(file)});
      additions.push(data.text);
      if (data.notice) hints.push(data.notice);
    }
    const oldText = example ? '' : ui('text').value;
    const content = [oldText,...additions].filter(Boolean).join('\n\n');
    if (content.length > 80000 && !demoKind) throw Error('资料总长度超过 8 万字，请分批处理。');
    template = target;
    ui('layout').value = 'list';
    if (demoKind || example) clearText();
    example = Boolean(demoKind);
    ui('text').value = example ? demos[demoKind].text : content;
    sourceFiles.push(...files.map(file => file.name));
    notices.push(...hints);
    schedule();
  } catch (error) {
    inputs();
    show('error',error.message);
    show('summary','本次读取未完成，已暂停导出。请重新添加文件或编辑资料后再核对。');
  } finally {
    reading = false;
    ui('text').readOnly = false;
    for (const button of document.querySelectorAll('main button:not(#download)')) button.disabled = false;
  }
}

function schedule(delay = 0) {
  clearPreview();
  inputs();
  if (!template) {
    show('summary',ui('text').value.trim() ? '资料已就绪，请放入空模板。' : '模板和资料都可以先放。两者齐备后，会在这里列出填写建议和资料来源。');
    return;
  }
  if (!template.fields.length) {
    show('summary','未找到可填写的位置。请检查是否为图片，或在空白副本中加入 {{字段名}}。');
    show('warnings',template.warnings.join('\n'));
    return;
  }
  show('summary','正在匹配字段…');
  const current = revision;
  timer = setTimeout(async () => {
    try {
      const labels = [...new Set(template.fields.map(field => field.label))];
      const data = await post('match',{text:ui('text').value,labels});
      if (revision === current) buildReview(data);
    } catch (error) {
      if (revision !== current) return;
      const allowChange = !ui('method').hidden;
      clearPreview();
      ui('method').hidden = !allowChange;
      show('summary','暂时无法生成，请检查资料。');
      show('error',error.message);
    }
  },delay);
}

function valueAt(source, index) {
  return (source.values[source.column ? index : 0] || '').trim();
}

function lineAt(source, index) {
  return source.lines[source.column ? index : 0];
}

function ruleKey() {
  return 'yibian.rules.' + template.fingerprint;
}

function showRules() {
  ui('binding').hidden = !rules.size && !newRules.size;
  ui('saveRules').hidden = !newRules.size;
  ui('forget').hidden = !rules.size;
  const pairs = [...newRules].map(([label,source]) => label + ' ← ' + source);
  show('bindingHint',newRules.size ? pairs.join('；') + '。只保存字段名，不存填写值。' :
    '此模板已记住 ' + rules.size + ' 组字段对应。找不到同名字段时尝试使用。');
}

ui('saveRules').onclick = () => {
  try {
    const next = new Map([...rules,...newRules]);
    localStorage.setItem(ruleKey(),JSON.stringify([...next]));
    rules = next;
    newRules.clear();
    showRules();
  } catch {
    show('error','浏览器没有保存对应关系，请检查本地存储权限。');
  }
};
ui('forget').onclick = () => {
  try {
    localStorage.removeItem(ruleKey());
    rules.clear();
    showRules();
    show('status','已清除对应关系。本次审核内容不变，重新放入模板后生效。');
  } catch {
    show('error','未能清除对应关系，请检查本地存储权限。');
  }
};

function suggest(field, index, matches, inList) {
  const possible = (matches[field.label] || []).filter(id => valueAt(choices[id],index));
  const learned = !possible.length && rules.has(field.label);
  if (learned) {
    choices.forEach((choice,id) => {
      if (choice.label === rules.get(field.label) && valueAt(choice,index)) possible.push(id);
    });
  }
  const unique = new Set(possible.map(id => valueAt(choices[id],index)));
  if (unique.size > 1) return {source:'',value:'',conflict:true};
  if (possible.length) return {source:String(possible[0]),value:valueAt(choices[possible[0]],index),learned};
  if (inList && /^(序号|行号|no\.?)$/i.test(field.label)) return {source:'index',value:String(index+1)};
  return {source:'',value:''};
}

function buildReview(data) {
  choices = data.choices;
  try {
    rules = new Map(JSON.parse(localStorage.getItem(ruleKey()) || '[]'));
  } catch {
    rules = new Map();
  }
  showRules();
  const canChoose = template.lists.length > 0 && data.count > 1;
  ui('method').hidden = !canChoose;
  const hasList = template.lists.length > 0 && !(canChoose && ui('layout').value === 'batch');
  const warnings = [...template.warnings,...data.warnings];
  jobs = hasList ? 1 : Math.max(1,data.count);
  if (jobs > 30) throw Error('单份模板最多批量生成 30 份，请将资料拆成几批。');
  if (jobs * template.payload.raw.length > 52 * 1024**2) throw Error('预计文件较大，请精简模板或减少每批份数。');
  show('mode',hasList ? '明细填入同一份表' : jobs > 1 ? '每行一份 · 共 ' + jobs + ' 份' : '单份副本');
  if (!ui('text').value.trim()) warnings.push('已定位空位，添加资料即可自动填写，也可以直接在下方输入。');
  if (hasList) {
    for (const list of template.lists) {
      if (data.count > list.capacity) {
        omitted = true;
        warnings.push(list.where + ' 只能容纳 ' + list.capacity + ' 行，剩余 ' + (data.count-list.capacity) + ' 行不会写入，请分批填写或改为每条一份。');
      }
    }
    if (template.lists.length > 1 && data.count) warnings.push('发现多处明细区，将分别从第一条资料开始匹配，请检查是否有重复。');
  }
  const fields = template.fields.filter(field => field.group === null || field.member < (hasList ? Math.max(1,data.count) : 1));
  if (fields.length * jobs > 1500 || fields.length * jobs * choices.length > 80000) {
    throw Error('审核内容过多，请精简模板或分批导入资料。');
  }
  const used = new Set();
  for (let job = 0; job < jobs; job++) {
    for (const field of fields) {
      const inList = field.group !== null;
      const index = inList && hasList ? field.member : job;
      const auto = suggest(field,index,data.matches,inList);
      if (hasList && !inList && data.count > 1 && auto.source !== '' && choices[auto.source]?.column) {
        auto.source = '';
        auto.value = '';
        auto.conflict = true;
        warnings.push('“' + field.label + '”在明细区外，不能确定应使用哪行资料，请手动填写。');
      }
      if (auto.source !== '' && auto.source !== 'index') used.add(Number(auto.source));
      items.push({job,field,index,auto,...auto,manual:false});
    }
  }
  const unused = choices.filter((choice,id) => !used.has(id)).map(choice => choice.label);
  if (unused.length) warnings.push('未自动采用的资料字段：' + [...new Set(unused)].slice(0,8).join('、') + '。可在“资料来源”中指定。');
  show('warnings',[...new Set(warnings)].join('\n'));
  ui('preview').hidden = ui('filters').hidden = !items.length;
  render();
}

function pending(item) {
  return !item.value.trim();
}

function describe(item) {
  const row = item.row;
  const empty = pending(item);
  row.classList.toggle('needs',empty);
  item.input.classList.toggle('manual',item.manual);
  item.flag.className = empty ? 'flag' : item.manual ? 'changed' : 'ok';
  item.flag.textContent = empty ? (item.conflict ? '值冲突 · 请选择' : '待核对 · 将留空') :
    item.manual ? '已修改' : item.source === 'index' ? '自动编号' :
      item.learned ? '已记对应' : choices[item.source]?.inferred ? '语句提取' :
      choices[item.source]?.label === item.field.label ? '同名匹配' : '别名匹配';
}

function applyColumn(item) {
  const choice = choices[item.source];
  const label = item.field.label;
  if (!choice || item.auto.conflict || item.auto.source !== '' ||
      choices.filter(other => other.label === choice.label).length !== 1) {
    newRules.delete(label);
    showRules();
    return;
  }
  if (choice.column) {
    for (const other of items) {
      if (other === item || other.manual || other.auto.conflict || other.field.label !== label ||
          other.field.group !== item.field.group || other.auto.source !== '') continue;
      other.value = valueAt(choice,other.index);
      other.source = other.value ? item.source : '';
      if (other.row?.isConnected) {
        other.row.querySelector('select').value = other.source;
        other.input.value = other.value;
        describe(other);
      }
    }
  }
  newRules.set(label,choice.label);
  showRules();
}

function render() {
  const rows = ui('rows');
  rows.replaceChildren();
  let lastJob = -1;
  for (const item of items) {
    if (onlyPending && !pending(item)) continue;
    if (jobs > 1 && item.job !== lastJob) {
      lastJob = item.job;
      rows.append(node('div','第 ' + (lastJob+1) + ' 份','sheetTitle'));
    }
    const {field,index} = item;
    const row = node('div',undefined,'entry');
    const caption = node('div');
    const flag = node('small');
    caption.append(node('b',field.label),flag);
    const select = node('select');
    const desc = field.where + ' · ' + field.label;
    select.setAttribute('aria-label',desc + '的来源');
    select.add(new Option(item.conflict ? '多个值，请选择' : '手动填写',''));
    if (item.auto.source === 'index') select.add(new Option('按行编号','index'));
    choices.forEach((choice,id) => {
      const value = valueAt(choice,index);
      if (!value) return;
      const label = '第 ' + lineAt(choice,index) + ' 行 · ' + choice.label;
      const option = new Option(label + '：' + value.slice(0,40),String(id));
      option.title = label + '：' + value;
      select.add(option);
    });
    select.value = item.source;
    const input = node('input');
    input.value = item.value;
    input.maxLength = 500;
    input.placeholder = '留空不写入';
    input.setAttribute('aria-label',desc);
    input.autocomplete = 'off';
    Object.assign(item,{row,input,flag});
    select.onchange = () => {
      item.source = select.value;
      item.manual = true;
      item.value = item.source === 'index' ? String(index+1) : item.source === '' ? '' : valueAt(choices[item.source],index);
      input.value = item.value;
      applyColumn(item);
      if (!item.source) input.focus();
      describe(item);
      update();
    };
    input.oninput = () => {
      item.value = input.value;
      item.manual = true;
      describe(item);
      update();
    };
    row.append(node('small',field.where),caption,select,input);
    rows.append(row);
    describe(item);
  }
  ui('allClear').hidden = Boolean(rows.childElementCount);
  update();
}

function update() {
  ui('approved').checked = false;
  const missing = items.filter(pending).length;
  const filled = items.length - missing;
  const conflicts = items.filter(item => item.conflict && pending(item)).length;
  const completed = new Set(items.filter(item => !pending(item) && item.source !== 'index').map(item => item.job)).size;
  show('summary','已填 ' + filled + ' / ' + items.length + ' 处，' + missing + ' 处待核对' +
    (conflicts ? '（含 ' + conflicts + ' 处冲突）' : '') + '。' +
    (jobs > 1 && completed < jobs ? '存在完全空白的副本，请先补充内容。' : ''));
  show('result','');
  ui('approved').disabled = completed !== jobs || exporting || onlyPending;
  show('download',jobs > 1 ? '下载 ' + jobs + ' 份 ZIP ↓' : '下载已填副本 ↓');
  ui('download').disabled = true;
}

ui('approved').onchange = () => {
  ui('download').disabled = !ui('approved').checked || exporting;
};
ui('pending').onclick = () => {
  onlyPending = !onlyPending;
  ui('pending').setAttribute('aria-pressed',String(onlyPending));
  show('pending',onlyPending ? '返回全部审核' : '只看待核对');
  render();
};
ui('reset').onclick = () => {
  for (const item of items) Object.assign(item,item.auto,{manual:false});
  newRules.clear();
  showRules();
  render();
};
ui('download').onclick = async () => {
  if (!template || exporting || !ui('approved').checked || ui('approved').disabled) return;
  if (omitted && !confirm('有部分明细超出原表可填行数，不能全部写入。确定只导出当前预览中的内容吗？')) return;
  const documents = Array.from({length:jobs},() => ({}));
  for (const item of items) if (!pending(item)) documents[item.job][item.field.id] = item.value.trim();
  const payload = {...template.payload,reviewed:true};
  if (jobs > 1) payload.jobs = documents;
  else payload.values = documents[0];
  const current = revision;
  exporting = true;
  ui('download').disabled = true;
  ui('approved').disabled = true;
  ui('preview').inert = true;
  ui('filters').inert = true;
  ui('layout').disabled = true;
  show('result','正在本机生成副本…');
  try {
    const blob = await post(jobs > 1 ? 'pack' : 'fill',payload,true);
    if (current !== revision) return;
    const link = node('a');
    link.href = URL.createObjectURL(blob);
    link.download = template.name.replace(/\.[^.]+$/,'') + '_已填写.' + (jobs > 1 ? 'zip' : payload.kind);
    document.body.append(link);
    link.click();
    link.remove();
    setTimeout(() => URL.revokeObjectURL(link.href),30000);
    show('result','已开始下载 ' + link.download + '。请打开检查排版和打印范围，原件未修改。');
  } catch (error) {
    if (current === revision) show('result',error.message);
  } finally {
    exporting = false;
    ui('preview').inert = false;
    ui('filters').inert = false;
    ui('layout').disabled = false;
    if (current !== revision) schedule();
    else {
      ui('approved').disabled = false;
      ui('download').disabled = !ui('approved').checked;
    }
  }
};

for (const [button, input] of [['drop','file'],['import','sources']]) {
  ui(button).onclick = () => ui(input).click();
  ui(input).onchange = event => {
    const files = [...event.target.files];
    if (files.length) ingest(input === 'file' ? files[0] : null, input === 'sources' ? files : []);
    event.target.value = '';
  };
}
ui('text').oninput = () => {
  if (!ui('text').value.trim()) clearText();
  schedule(300);
};
ui('layout').onchange = () => schedule();
ui('removeText').onclick = () => { clearText(); schedule(); };
ui('remove').onclick = () => { template = null; if (example) clearText(); schedule(); };
ui('clear').onclick = () => { template = null; clearText(); schedule(); };
function tryDemo(kind) {
  if (!example && (template || ui('text').value.trim()) && !confirm('试用示例会替换本次模板和资料，是否继续？')) return;
  ingest(null,[],kind);
}
ui('meeting').onclick = () => tryDemo('docx');
ui('stock').onclick = () => tryDemo('xlsx');

document.ondragover = event => {
  if (!event.dataTransfer.types.includes('Files')) return;
  event.preventDefault();
  for (const zone of document.querySelectorAll('.zone')) zone.classList.toggle('over',zone.contains(event.target));
};
document.ondragleave = event => {
  if (!event.relatedTarget) for (const zone of document.querySelectorAll('.zone')) zone.classList.remove('over');
};
document.ondrop = event => {
  const files = [...event.dataTransfer.files];
  if (!files.length) return;
  event.preventDefault();
  for (const zone of document.querySelectorAll('.zone')) zone.classList.remove('over');
  const office = files.filter(file => ['docx','xlsx'].includes(suffix(file)));
  if (ui('info').contains(event.target) || !office.length) return ingest(null,files);
  const named = office.filter(file => /模板|空表|空白|template/i.test(file.name));
  let blank = named.length === 1 ? named[0] : office.length === 1 ? office[0] : null;
  if (template && !ui('drop').contains(event.target) && !named.length) return ingest(null,files);
  if (!blank) return show('error','有多份 Office 文件，无法确定哪份是模板。请把空表单独拖到左侧，资料拖到右侧。');
  ingest(blank,files.filter(file => file !== blank));
};
