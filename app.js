'use strict';

const byId = id => document.getElementById(id);
const personal = {
  name:'姓名', sid:'学号', cls:'班级', phone:'手机', email:'邮箱',
  school:'学校', college:'学院', major:'专业', grade:'年级', gender:'性别'
};
const sources = {
  ...personal, team:'队伍名称', event:'比赛名称', teacher:'指导老师', captain:'队长姓名',
  role:'角色', serial:'序号', '':'手动填写'
};
const sample = [
  {name:'示例甲', sid:'0000000001', cls:'创意一班', phone:'00000000001', email:'a@example.invalid'},
  {name:'示例乙', sid:'0000000002', cls:'创意二班', phone:'00000000002', email:'b@example.invalid'}
];
const exampleTeam = {team:'拾光队', teacher:'示例老师', event:'校园创意挑战赛'};
const shared = Object.keys(exampleTeam);
const edits = new Map();
let members = [];
let selected = [];
let storageReady = true;
let editing = '';
let template = null;
let demo = false;
let originalTeam = {};
let request = 0;
let exporting = false;

function element(tag, text, className) {
  const node = document.createElement(tag);
  if (text !== undefined) node.textContent = text;
  if (className) node.className = className;
  return node;
}

function message(id, text, error = false) {
  byId(id).textContent = text;
  byId(id).classList.toggle('error', error);
}

function loadRoster() {
  try {
    const data = JSON.parse(localStorage.getItem('recreat.members') || '[]');
    const ids = JSON.parse(localStorage.getItem('recreat.selected') || '[]');
    if (!Array.isArray(data) || !Array.isArray(ids) || !data.every(person => person.id && person.name)) throw Error();
    members = data;
    selected = ids.filter(id => members.some(person => person.id === id));
  } catch {
    storageReady = false;
    message('status','无法读取本机成员库。请检查浏览器存储设置；本次不会覆盖原数据。',true);
  }
}

function saveRoster(nextMembers, nextIds, feedback = 'status') {
  try {
    if (!storageReady) throw Error();
    localStorage.setItem('recreat.members', JSON.stringify(nextMembers));
    localStorage.setItem('recreat.selected', JSON.stringify(nextIds));
  } catch {
    message(feedback,'保存失败，请检查浏览器是否允许本地存储，或空间是否充足。',true);
    renderRoster();
    return false;
  }
  members = nextMembers;
  selected = nextIds;
  renderRoster();
  review();
  return true;
}

function participants() {
  return demo ? sample : selected.map(id => members.find(person => person.id === id)).filter(Boolean);
}

function action(text, handler) {
  const button = element('button',text,'link');
  button.onclick = handler;
  return button;
}

function renderRoster() {
  const list = byId('roster');
  list.replaceChildren();
  const chosen = participants();
  byId('count').textContent = demo ? '示例 2 人' : '已选 ' + chosen.length + ' / ' + members.length;
  byId('empty').hidden = demo || !!members.length;
  byId('proof').hidden = demo || !chosen.length;
  byId('rosterTools').hidden = demo;
  byId('demoBar').hidden = !demo;
  byId('selectAll').hidden = demo || !members.length;
  byId('selectAll').textContent = selected.length === members.length ? '取消全选' : '全选';
  const people = [...chosen, ...members.filter(person => !demo && !selected.includes(person.id))];
  for (const person of people) {
    const order = chosen.indexOf(person);
    const item = element('div', undefined, 'person');
    const label = element('label');
    const check = element('input');
    check.type = 'checkbox';
    check.checked = order >= 0;
    check.disabled = demo;
    check.onchange = () => saveRoster(members, check.checked ?
      [...selected,person.id] : selected.filter(id => id !== person.id));
    const detail = element('div');
    detail.append(element('b',person.name),element('small',[person.sid || '缺学号',person.cls].filter(Boolean).join(' · ')));
    label.append(check,detail);
    item.append(label);
    if (order >= 0) item.append(element('span',order ? '第 ' + (order+1) + ' 位' : '队长'));
    if (!demo) {
      if (order > 0) item.append(action('设为队长', () => saveRoster(members,[person.id,...selected.filter(id => id !== person.id)])));
      item.append(action('编辑', () => editMember(person)));
    }
    list.append(item);
  }
}

byId('selectAll').onclick = () => saveRoster(members, selected.length === members.length ?
  [] : [...selected,...members.map(person => person.id).filter(id => !selected.includes(id))]);

for (const [key,title] of Object.entries(personal)) {
  const label = element('label',title + (key === 'name' ? ' *' : ''));
  const input = element('input');
  input.name = key;
  input.maxLength = 120;
  input.required = key === 'name';
  label.append(input);
  byId('inputs').append(label);
}

function editMember(person = {}) {
  editing = person.id || '';
  byId('deleteMember').hidden = !editing;
  byId('dialogTitle').textContent = editing ? '编辑成员' : '添加成员';
  for (const key of Object.keys(personal)) byId('memberForm').elements.namedItem(key).value = person[key] || '';
  message('editError','');
  byId('editor').showModal();
  byId('memberForm').elements.namedItem('name').focus();
}

byId('newMember').onclick = () => editMember();
byId('memberForm').onsubmit = event => {
  event.preventDefault();
  const person = {id:editing || crypto.randomUUID()};
  for (const [key,value] of new FormData(event.target)) person[key] = value.trim();
  if (!person.name) return message('editError','请填写姓名。');
  if (person.sid && members.some(item => item.sid === person.sid && item.id !== editing)) {
    return message('editError','该学号已在成员库中，请编辑原成员。');
  }
  if (!person.sid && !confirm('学号为空，仍要保存吗？')) return;
  const data = editing ? members.map(item => item.id === editing ? person : item) : [...members,person];
  if (saveRoster(data, [...new Set([...selected,person.id])], 'editError')) byId('editor').close();
};
byId('deleteMember').onclick = () => {
  if (!confirm('从本机成员库删除此人？已经下载的副本不会改变。')) return;
  if (saveRoster(members.filter(item => item.id !== editing),selected.filter(id => id !== editing),'editError')) {
    byId('editor').close();
  }
};
document.querySelectorAll('[data-close]').forEach(button => button.onclick = () => button.closest('dialog').close());
byId('paste').onclick = () => {
  message('batchError','');
  byId('pasted').value = '';
  byId('batch').showModal();
  byId('pasted').focus();
};

function parseRoster(text) {
  const rows = text.split(/\r?\n/).filter(line => line.trim()).map(line => {
    const separator = line.includes('\t') ? /\t/ : /[,，]/.test(line) ? /[,，]/ : /\s+/;
    return (line.includes('\t') ? line : line.trim()).split(separator).map(value => value.trim());
  });
  const aliases = {联系电话:'phone',手机号:'phone',手机号码:'phone',联系方式:'phone',电子邮箱:'email',
    参赛者姓名:'name',成员姓名:'name',队员姓名:'name',专业班级:'cls',院系:'college'};
  const header = (rows[0] || []).map(value => aliases[value] || Object.keys(personal).find(key => personal[key] === value));
  const withHeader = header.includes('name') && header.includes('sid');
  if (withHeader) rows.shift();
  if (!rows.length) throw Error('请粘贴至少一行姓名和学号。');
  const used = new Set(members.map(person => person.sid));
  return rows.map((row,index) => {
    const where = '第 ' + (index + (withHeader ? 2 : 1)) + ' 行：';
    if (!withHeader && row.length > 5) throw Error(where + '列数超过 5 列，请从 Excel 连表头一起复制。');
    const reversed = /^[a-zA-Z]*\d{3,}[\da-zA-Z-]*$/.test(row[0]);
    const keys = withHeader ? header : [...(reversed ? ['sid','name'] : ['name','sid']),'cls','phone','email'];
    const person = {id:crypto.randomUUID()};
    keys.forEach((key,position) => {
      if (Object.hasOwn(personal,key)) person[key] = row[position] || '';
    });
    if (!person.name || !person.sid || (!withHeader && !/\d/.test(person.sid))) {
      throw Error(where + '请核对姓名和学号；缺学号可单独添加。');
    }
    if (Object.values(person).some(value => value.length > 120)) throw Error(where + '单项内容超过 120 字。');
    if (used.has(person.sid)) throw Error(where + '学号 ' + person.sid + ' 重复，请删除重复行再导入。');
    used.add(person.sid);
    return person;
  });
}

byId('batchForm').onsubmit = event => {
  event.preventDefault();
  try {
    const added = parseRoster(byId('pasted').value);
    if (saveRoster([...members,...added], [...selected,...added.map(person => person.id)], 'batchError')) {
      byId('pasted').value = '';
      byId('batch').close();
    }
  } catch (error) { message('batchError',error.message); }
};

function useDemo(active) {
  if (active === demo) return;
  demo = active;
  for (const key of shared) {
    if (active) originalTeam[key] = byId(key).value;
    byId(key).value = active ? exampleTeam[key] : originalTeam[key];
  }
  edits.clear();
  renderRoster();
}
byId('stopDemo').onclick = () => {useDemo(false); review();};

function clearForm() {
  request++;
  template = null;
  useDemo(false);
  edits.clear();
  byId('removeFile').hidden = true;
  byId('fileName').textContent = '拖入报名表，或点击选择文件';
  byId('fileHint').textContent = 'Word .docx / Excel .xlsx · 不超过 10 MB';
  message('status','');
  review();
}

async function api(path, data) {
  const response = await fetch('/api/' + path, {
    method:'POST', headers:{'Content-Type':'application/json'}, body:JSON.stringify(data)
  });
  if (!response.ok) {
    const info = await response.json().catch(() => ({}));
    throw Error(info.error || '服务不可用，请重新启动工作台。');
  }
  return response;
}

function encode(blob) {
  return new Promise((resolve,reject) => {
    const reader = new FileReader();
    reader.onload = () => resolve(reader.result.split(',')[1]);
    reader.onerror = () => reject(Error('读取失败，请检查文件权限。'));
    reader.readAsDataURL(blob);
  });
}

async function inspect(file, exampleKind) {
  clearForm();
  const version = request;
  try {
    const kind = exampleKind || file.name.split('.').pop().toLowerCase();
    if (!['docx','xlsx'].includes(kind)) throw Error('只支持 .docx 和 .xlsx。旧版文件请先另存为新版格式。');
    message('status','正在本机识别表格…');
    if (exampleKind) file = await (await fetch('/api/example.' + kind)).blob();
    if (file.size > 10 * 1024 * 1024) throw Error('文件超过 10 MB，请精简后再试。');
    const raw = await encode(file);
    const data = await (await api('inspect',{kind,raw})).json();
    if (version !== request) return;
    const name = exampleKind ? '团队报名表示例.' + kind : file.name;
    template = {kind,name,raw,...data};
    if (exampleKind && !selected.length) useDemo(true);
    byId('fileName').textContent = name;
    byId('fileHint').textContent = '已识别 · 点击或拖入其他文件可替换';
    byId('removeFile').hidden = false;
    message('status',data.fields.length ? '已完成识别，请在下方核对写入内容 ↓' : '没有找到可填位置，请检查是否为图片或特殊版式。',!data.fields.length);
    review();
  } catch (error) {
    if (version === request) message('status',error.message,true);
  }
}

byId('removeFile').onclick = clearForm;
byId('word').onclick = () => inspect(null,'docx');
byId('excel').onclick = () => inspect(null,'xlsx');
byId('drop').onclick = () => byId('file').click();
byId('file').onchange = event => {
  if (event.target.files.length) inspect(event.target.files[0]);
  event.target.value = '';
};
byId('drop').ondragover = event => {event.preventDefault();byId('drop').classList.add('over');};
byId('drop').ondragleave = () => byId('drop').classList.remove('over');
document.ondragover = event => event.preventDefault();
document.ondrop = event => {
  event.preventDefault();
  byId('drop').classList.remove('over');
  const files = event.dataTransfer.files;
  if (files.length === 1) inspect(files[0]);
  else message('status','请一次拖入一个文件。',true);
};

function suggested(key, index, people) {
  if (shared.includes(key)) return byId(key).value;
  if (key === 'captain') return people[0]?.name || '';
  if (!people[index]) return '';
  if (key === 'role') return index ? '队员' : '队长';
  if (key === 'serial') return String(index + 1);
  return people[index][key] || '';
}

function values() {
  const result = {};
  for (const input of byId('rows').querySelectorAll('input')) {
    if (input.value.trim()) result[input.dataset.id] = input.value.trim();
  }
  return result;
}

function updateCount() {
  const total = byId('rows').childElementCount;
  const count = Object.keys(values()).length;
  byId('download').disabled = exporting || !count;
  message('result','');
  if (!template) return message('summary','导入空表后，这里会列出识别到的位置和建议填入的内容。');
  message('summary',total ? '已填 ' + count + ' / ' + total + ' 处，另有 ' + (total - count) + ' 处留空。可改资料来源，也可直接修改内容。' :
    '可尝试带有姓名、学号表头的空表，或在可编辑位置写入 {{姓名}} 等标记。');
}

function review() {
  const rows = byId('rows');
  rows.replaceChildren();
  const people = participants();
  const warnings = [...(template?.warnings || [])];
  for (const group of template?.lists || []) {
    if (people.length > group.capacity) warnings.push(group.where + '：可识别 ' + group.capacity + ' 个位置，已选 ' + people.length + ' 人。其余成员不会写入该名单。');
  }
  const fields = template?.fields || [];
  if (people.length > 1 && !template?.lists.length && fields.some(field => field.member === 0) &&
      !fields.some(field => field.member > 0)) warnings.push('这是单人表，默认只填第一位成员。');
  for (const field of fields) {
    if (field.group !== null && field.member >= Math.max(1,people.length)) continue;
    const index = field.member ?? 0;
    const identity = people[index]?.id || (demo ? 'demo' : 'blank');
    const editId = field.id + ':' + identity;
    const edit = edits.get(editId) || {};
    const key = edit.key ?? field.key;
    const entry = element('div',undefined,'entry');
    const select = element('select');
    const input = element('input');
    const desc = field.where + ' ' + field.label;
    select.setAttribute('aria-label',desc + '的资料来源');
    for (const [value,title] of Object.entries(sources)) {
      const prefix = Object.hasOwn(personal,value) ? (people[index]?.name || ('第' + (index+1) + '人')) + ' · ' : '';
      select.add(new Option(prefix + title,value));
    }
    select.value = key;
    input.dataset.id = field.id;
    input.dataset.key = key;
    input.placeholder = '留空不写入';
    input.maxLength = 500;
    input.setAttribute('aria-label',desc);
    input.value = edit.value ?? suggested(key,index,people);
    input.classList.toggle('manual',edit.value !== undefined);
    select.onchange = () => {
      edits.set(editId,{key:select.value});
      input.dataset.key = select.value;
      input.classList.remove('manual');
      input.value = suggested(select.value,index,people);
      if (!select.value) input.focus();
      updateCount();
    };
    input.oninput = () => {
      edits.set(editId,{key:select.value,value:input.value});
      input.classList.add('manual');
      updateCount();
    };
    entry.append(element('small',field.where),element('b',field.label),select,input);
    rows.append(entry);
  }
  byId('preview').hidden = !rows.childElementCount;
  message('warnings',warnings.join('\n'));
  updateCount();
}

for (const key of shared) byId(key).oninput = () => {
  for (const input of byId('rows').querySelectorAll('input:not(.manual)')) {
    if (input.dataset.key === key) input.value = byId(key).value;
  }
  updateCount();
};
byId('reset').onclick = () => { edits.clear();review(); };

byId('download').onclick = async () => {
  if (!template || exporting) return;
  if (byId('warnings').textContent && !confirm(byId('warnings').textContent + '\n仍要下载当前核对的内容吗？')) return;
  const current = template;
  const {kind,raw,name} = current;
  exporting = true;
  byId('download').disabled = true;
  message('result','正在生成副本…');
  try {
    const response = await api('fill',{kind,raw,values:values()});
    const blob = await response.blob();
    if (template !== current) return;
    const link = element('a');
    link.href = URL.createObjectURL(blob);
    link.download = name.replace(/\.[^.]+$/,'') + '_已填写.' + kind;
    document.body.append(link);
    link.click();
    link.remove();
    setTimeout(() => URL.revokeObjectURL(link.href),30000);
    message('result','已开始下载 ' + link.download + '，原文件未修改。');
  } catch (error) {
    if (template === current) message('result',error.message,true);
  } finally {
    exporting = false;
    byId('download').disabled = !Object.keys(values()).length;
  }
};

window.addEventListener('storage', event => {
  if (!event.key || event.key.startsWith('recreat.')) {loadRoster();renderRoster();review();}
});
loadRoster();
renderRoster();
