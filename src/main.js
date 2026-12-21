import { TYPES, typeNames, today, isDate, planImport, promptFor, contentKey } from './records.js';
import { createWordBlob } from './exportWord.js';
import { icon } from './icons.js';
import './styles.css';

const desktop = window.kkDesktop;
const $ = selector => document.querySelector(selector);
const app = $('#app');
const esc = v => String(v ?? '').replace(/[&<>"']/g, ch => ({ '&':'&amp;', '<':'&lt;', '>':'&gt;', '"':'&quot;', "'":'&#39;' }[ch]));
const pages = { write: '写记录', book: '记录库', review: '阶段复盘' };
let page = 'write', type = typeNames[0], records = [], editing = null, busy = false;
let month = new Date(), filter = {}, shown = 20, status, database, returnTo = 'write';
const dialog = document.createElement('dialog');
const toast = document.createElement('div');
toast.setAttribute('role', 'status');
toast.className = 'toast';
document.body.append(dialog, toast);
let timer;

function message(text, error = false) {
  clearTimeout(timer);
  toast.className = 'toast visible' + (error ? ' error' : '');
  toast.textContent = text;
  (dialog.open ? dialog : document.body).append(toast);
  timer = setTimeout(() => toast.classList.remove('visible'), error ? 10000 : 2300);
}
function onError(e) {
  message(String(e.message || e).replace(/^Error invoking remote method .*?: Error: /, ''), true);
}
function openDb() {
  return new Promise((resolve, reject) => {
    const req = indexedDB.open('kk-growth-record', 1);
    req.onupgradeneeded = () => {
      const store = req.result.createObjectStore('records', { keyPath: 'id' });
      store.createIndex('type', 'type');
      store.createIndex('date', 'date');
    };
    req.onsuccess = () => resolve(req.result);
    req.onerror = () => reject(req.error);
  });
}
function transact(mode, apply) {
  return new Promise((resolve, reject) => {
    const tx = database.transaction('records', mode);
    tx.oncomplete = () => resolve(request?.result);
    tx.onabort = () => reject(tx.error || new Error('本机存储不可用，请检查剩余空间。'));
    let request;
    try { request = apply(tx.objectStore('records')); }
    catch (e) { tx.abort(); reject(e); }
  });
}
async function refresh() {
  records = (await transact('readonly', s => s.getAll())).sort((a, b) =>
    b.date.localeCompare(a.date) || b.updatedAt.localeCompare(a.updatedAt));
}
async function commit(changes, result) {
  const merged = new Map(result?.merged?.map(r => [r.id, r]));
  const accepted = changes.filter(r => !result?.duplicateIds?.includes(r.id));
  await transact('readwrite', store => {
    for (const r of accepted) store.put(merged.get(r.id) ?? r);
  });
  await refresh();
  return accepted.length;
}
function button(action, symbol, text, cls = '', extra = '') {
  return `<button class="${cls}" type="button" data-action="${action}" ${extra}>${symbol ? icon(symbol) : ''}${text}</button>`;
}
function small(action, symbol, label, extra = '') {
  return button(action, symbol, '', 'icon-btn', `title="${label}" aria-label="${label}" ${extra}`);
}
function modal(title, content, footer = '') {
  dialog.innerHTML = `<div class="modal-head"><h2 id="modal-title">${esc(title)}</h2>${small('close','close','关闭')}</div>
    <div class="modal-body">${content}</div>${footer ? `<div class="modal-foot">${footer}</div>` : ''}`;
  dialog.setAttribute('aria-labelledby','modal-title');
  if (!dialog.open) dialog.showModal();
  $('.modal-body').scrollTop = 0;
}
function render() {
  const tools = desktop ? (status?.exists ? '已连接 Word' : '选择 Word') : '本机存储';
  app.innerHTML = `<header class="bar"><div class="wrap">
    <div class="brand"><img src="./icon.svg" width="36" height="36" alt="">KK 成长记录</div>
    <nav>${Object.entries(pages).map(([key, label]) => button('page',key,label, key === page ? 'active' : '', `data-view="${key}" ${key === page ? 'aria-current="page"' : ''}`)).join('')}</nav>
    <div class="tools">${button('tools', '', `<i></i>${tools}`, 'status' + (desktop && !status?.exists ? ' warn' : ''))}
    ${button('tools','database','数据管理','outline')}</div>
    </div></header><main class="wrap">${page === 'write' ? editor() : library()}</main>`;
  if (page === 'write') {
    showCalendar();
    updateDraftStatus();
    document.querySelectorAll('#record-form textarea').forEach(grow);
  } else showRecords();
}
function draftKey() { return 'kk:writing:' + (editing ? 'edit:' + editing.id : type); }
function readDraft() {
  try { return JSON.parse(localStorage.getItem(draftKey())); } catch { return null; }
}
function values() {
  return Object.fromEntries([...document.querySelectorAll('[data-label]')].map(el => [el.dataset.label, el.value]));
}
function saveDraft() {
  const data = values();
  const previous = readDraft();
  try {
    if (editing && previous && previous.base !== editing.updatedAt) {
      localStorage.setItem(draftKey() + ':previous', JSON.stringify(previous));
    }
    localStorage.setItem(draftKey(), JSON.stringify({ values: data, base: editing?.updatedAt }));
    updateDraftStatus();
  } catch { message('无法保存草稿，请及时保存记录或复制文字。', true); }
}
function updateDraftStatus() {
  const count = [...document.querySelectorAll('textarea[data-label]')].reduce((n, el) => n + el.value.trim().length, 0);
  const draft = readDraft();
  $('#draft').textContent = (draft ? '草稿已存本机' : editing ? '编辑中' : '自动存草稿') + ' · ' + count + ' 字';
}
function grow(el) {
  el.style.height = 'auto';
  el.style.height = Math.min(el.scrollHeight + 2, 350) + 'px';
}
function editor() {
  const def = TYPES[type], draft = readDraft();
  const stale = editing && draft && draft.base !== editing.updatedAt;
  const data = (!stale && draft?.values) || editing?.values || {};
  const date = data.日期 || today();
  const selection = def.choices && [...new Set([...def.choices, data[def.headers[1]]].filter(Boolean))];
  const hintStart = def.choices ? 2 : 1;
  const tabs = typeNames.map(name => button('type', TYPES[name].icon,TYPES[name].name,'tab ' + (type === name ? 'active' : ''), `data-type="${name}" aria-pressed="${type === name}"`)).join('');
  return `<div class="workspace">
    <section class="paper editor">
      <div class="landscape">
        <div class="eyebrow">${editing ? '正在编辑' : '成长手记'}<span> / </span>${def.name}</div>
        <h1 id="display-date">${dateText(date)}</h1>
        ${small('focus','expand','专注书写')}
      </div>
      <div class="editor-in">
      ${editing ? `<div class="edit-note">${icon('write')} ${type} · 正在修改已保存的记录</div>` : `<div class="tabs">${tabs}</div>`}
      ${stale || (editing && localStorage.getItem(draftKey() + ':previous')) ? '<p class="warning">该记录已更新。<button type="button" data-action="old-draft">查看之前的草稿</button></p>' : ''}
      <form id="record-form" autocomplete="off">
      <div class="metadata">
        <label>日期<input type="${isDate(date) ? 'date' : 'text'}" data-label="日期" value="${esc(date)}"></label>
        ${def.choices ? `<label>${def.headers[1]}<select data-label="${def.headers[1]}">${selection.map(o => `<option ${o === data[def.headers[1]] ? 'selected' : ''}>${esc(o)}</option>`).join('')}</select></label>` : ''}
      </div>
      <div class="fields">
        ${def.headers.slice(hintStart).map((label, i) => {
          const wide = def.choices ? i === 0 : i === 0 || i === 5;
          return `<label class="field ${wide ? 'wide' : ''}"><span>${label}</span>
            <textarea rows="${i === 0 && def.choices ? 3 : 2}" data-label="${label}" placeholder="${def.hints[i]}">${esc(data[label])}</textarea></label>`;
        }).join('')}
      </div></form>
      </div>
      <div class="actions"><span id="draft"></span>${button('prompt', 'sparkle', 'AI 复盘', 'ai')}
        ${button('clear', '', editing ? '取消编辑' : '清空', 'outline','id="clear"')}
        ${button('save', 'check', editing ? '保存修改' : '保存记录', 'primary', 'id="save" title="Ctrl + Enter"')}
      </div>
    </section>
    <aside><section class="paper calendar" id="calendar"></section>
      <section class="paper recent"><div class="row"><h2>已保存记录</h2>${button('page','', '全部 ' + records.length + icon('arrow'), 'link', 'data-view="book"')}</div>
      ${records.length ? records.slice(0, 5).map(r => row(r,true)).join('') : empty()}</section>
    </aside>
  </div>`;
}
function dateText(date) {
  if (!isDate(date)) return esc(date || '选择日期');
  const d = new Date(date + 'T12:00:00');
  return `${d.getMonth()+1}月${d.getDate()}日 <span>${d.getFullYear()} 年 · 星期${'日一二三四五六'[d.getDay()]}</span>`;
}
function showCalendar() {
  const year = month.getFullYear(), m = month.getMonth();
  const start = (new Date(year, m, 1).getDay() + 6) % 7;
  const total = new Date(year, m + 1, 0).getDate();
  const counts = new Map();
  for (const r of records) counts.set(r.date, (counts.get(r.date) || 0) + 1);
  const current = today();
  let days = '<span></span>'.repeat(start);
  let entries = 0, active = 0;
  for (let i = 1; i <= total; i++) {
    const day = today(new Date(year, m, i));
    const n = counts.get(day) || 0;
    entries += n;
    if (n) active++;
    days += button('day','',String(i), (day === current ? 'today ' : '') + (n ? 'has' : ''), `data-day="${day}" aria-label="${day}，${n} 条记录" title="${n ? '查看当天的 ' + n + ' 条记录' : '补写当天记录'}"`);
  }
  $('#calendar').innerHTML = `<div class="row"><h2>${year} 年 ${m+1} 月</h2><div>${small('prev','prev','上个月')}${button('today','','今天','link')}${small('next','next','下个月')}</div></div>
    <div class="days">${[...'一二三四五六日'].map(s => '<span>' + s + '</span>').join('')}${days}</div>
    <div class="cal-bottom"><i></i>本月记录了 <b>${active}</b> 天<span>共 ${entries} 条</span></div>`;
}
function labelFor(r) {
  const def = TYPES[r.type];
  return (def.choices && r.values[def.headers[1]]) || def.name;
}
function summary(r) {
  const def = TYPES[r.type];
  return def.headers.slice(def.choices ? 2 : 1).map(k => r.values[k]?.trim()).filter(Boolean).join('　') || r.type;
}
function row(r, compact = false) {
  const id = esc(r.id), def = TYPES[r.type];
  return `<article class="entry ${def.color}">
    <button type="button" class="read" data-action="detail" data-id="${id}">
      <span class="entry-meta"><b>${icon(def.icon)}${esc(labelFor(r))}</b><time>${esc(compact && isDate(r.date) && r.date.startsWith(today().slice(0,4)) ? r.date.slice(5).replace('-', '/') : r.date)}</time></span>
      <span class="summary">${esc(summary(r))}</span>
    </button>
    <div class="edit-set">${button('edit','write','编辑','link',`data-edit="${id}" data-id="${id}"`)}
    ${compact ? '' : small('delete','clear','移出本机记录库',`data-id="${id}"`)}</div>
    </article>`;
}
function empty() {
  return `<div class="empty"><img src="./sprout.svg" alt="" width="100" height="72">
    <strong>${records.length ? '没有匹配的记录' : '从第一条笔记开始'}</strong>
    ${records.length ? button('reset','','清除筛选','link') :
      (desktop ? button('restore','history','从 Word 找回记录','link') : page !== 'write' ? button('page','write','写记录','link','data-view="write"') : '写下的每一条记录都会出现在这里。')}</div>`;
}
function library() {
  const review = page === 'review';
  return `<section class="paper library">
    <div class="landscape"><h1>${review ? '阶段复盘' : '已保存记录'}</h1>
      <p>${review ? '回看一段时间内的判断和结果' : '按关键词、类型或日期查找'}</p></div>
    <div class="filters">
      <label class="query">搜索<span>${icon('search')}<input type="search" placeholder="搜索正文、领域或客户阶段" id="query" value="${esc(filter.query)}"></span></label>
      <label>记录类型<select id="category"><option value="">全部类型</option>${typeNames.map(t => `<option value="${t}" ${filter.category === t ? 'selected' : ''}>${TYPES[t].name}</option>`).join('')}</select></label>
      <label>开始日期<input id="from" type="date" value="${filter.from || ''}"></label>
      <label>结束日期<input id="to" type="date" value="${filter.to || ''}"></label>
      ${button('reset','','重置','link')}
    </div>
    ${review ? '<label class="follow-up"><input type="checkbox" id="pending" ' + (filter.pending ? 'checked' : '') + '>只看待补结果、待校正或待复盘的记录</label>' : ''}
    <div id="record-list"></div></section>`;
}
function filtered() {
  const {query, category, from, to} = filter;
  return records.filter(r => (!category || r.type === category)
    && (!filter.pending || needsReview(r))
    && ((!from && !to) || (isDate(r.date) && (!from || r.date >= from) && (!to || r.date <= to)))
    && (!query || [r.type, ...Object.values(r.values)].join(' ').toLowerCase().includes(query.trim().toLowerCase())));
}
function needsReview(r) {
  return !r.values[(['结果','AI校正后的表述','复盘结论'])[typeNames.indexOf(r.type)]]?.trim();
}
function showRecords() {
  const list = filtered();
  const review = page === 'review';
  const counts = typeNames.map(t => list.filter(r => r.type === t).length);
  const conflict = filter.from && filter.to && filter.from > filter.to;
  $('#record-list').innerHTML = `${conflict ? '<p class="warning">结束日期应晚于或等于开始日期。</p>' : ''}
    ${review ? `<section class="stats">${typeNames.map((t,i) => `<div class="${TYPES[t].color}">${icon(TYPES[t].icon)}${TYPES[t].name}<b>${counts[i]}</b></div>`).join('')}</section>` : ''}
    <div class="list-head row"><h2>${review ? '复盘范围' : '记录库'} <span>${list.length} 条</span></h2>
    ${review ? button('recap','sparkle','生成复盘提问','primary', list.length ? '' : 'disabled') : button('page','plus','写记录','primary','data-view="write"')}</div>
    ${list.length ? list.slice(0,shown).map(r => row(r)).join('') : empty()}
    ${shown < list.length ? button('more','','查看更多','outline') : ''}`;
}
function detail(r) {
  modal(r.date + ' · ' + r.type, `<dl>${Object.entries(r.values).filter(([key,v]) => key !== '日期' && v).map(([k,v]) => `<dt>${esc(k)}</dt><dd>${esc(v)}</dd>`).join('')}</dl>`,
    button('delete','clear','删除','danger',`data-id="${esc(r.id)}"`) +
    button('prompt','sparkle','AI 复盘','outline',`data-id="${esc(r.id)}"`) +
    button('edit','write','编辑','primary',`data-id="${esc(r.id)}"`));
}
function showPrompt(list, review = false) {
  if (!list.length) return;
  modal('复盘提问', `<p>${list.length} 条记录已整理好。复制前可以删去姓名、联系方式等内容，再粘贴给 AI。这里的修改不会改动原记录。</p>
    <textarea class="prompt" aria-label="复盘提问内容">${esc(promptFor(list,review))}</textarea>`,
    button('close','','返回','outline') + button('copy','copy','复制提问','primary'));
}
function showTools() {
  const item = (action, symbol, text) => button(action, symbol, text + icon('next'),'tool');
  modal('数据管理', `<h3>${desktop ? 'Word 主文档' : '本机存储'}</h3>
    ${desktop ? `<p>${esc(status?.path || '尚未选择文档')}<br>保存时先备份，再按日期写入对应表格。</p>
      ${item('word','doc','打开 Word 主文档')}${item('choose','folder','选择 Word 文档')}
      ${item('restore','history','从 Word 找回记录')}${item('backups','folder','打开备份文件夹')}`
      : `<p>记录保存在这个浏览器中。清除网站数据或换设备前，请先导出 JSON 备份。</p>
      ${item('word','doc','导出 Word 阅读版')}`}
    <h3>设备间传输</h3><p>本机共有 ${records.length} 条记录。在原设备导出 JSON，传到另一台设备后导入。导入前可以预览变化。</p>
    ${item('export','export','导出记录 JSON')}${item('import','swap','导入记录 JSON')}
    <input type="file" id="file" accept=".json,application/json" hidden>`);
}
function download(blob, ext) {
  const link = document.createElement('a');
  link.href = URL.createObjectURL(blob);
  link.download = 'KK成长记录_' + today() + '.' + ext;
  document.body.append(link);
  link.click();
  link.remove();
  setTimeout(() => URL.revokeObjectURL(link.href), 30000);
}
let plan;
function preview(raw, restore) {
  plan = { ...planImport(raw, records, restore), restore };
  const { changes, added, updated, invalid, skipped, older } = plan;
  const items = changes.map(r => `<li><b>${esc(r.date)} · ${TYPES[r.type].name} · ${records.some(x => x.id === r.id) ? '更新' : '新增'}</b>${esc(summary(r).slice(0,70))}</li>`).join('');
  modal(restore ? '找回 Word 中的记录' : '导入预览', `<p>${restore ? '只将缺失的记录补到本机。Word 文件和已有记录保持原样。' : desktop ? '确认后将合并到本机，并同步写入 Word 主文档。' : '确认后将合并到本机记录库。'}</p>
    <h3>新增 ${added} 条　更新 ${updated} 条</h3>
    <p>跳过重复 ${skipped} 条，较旧或同时间版本 ${older} 条，格式异常 ${invalid} 条。</p>
    <ol>${items}</ol>`, button('close','','取消','outline') + button('accept','check','确认导入','primary', changes.length ? '' : 'disabled'));
}
async function accept() {
  const { changes, restore } = plan;
  const result = !restore && desktop ? await desktop.mergeRecords(changes.map(r => ({
    ...r, previousValues: records.find(x => x.id === r.id)?.values
  }))) : null;
  const n = await commit(changes,result);
  dialog.close();
  go('book', {});
  message(result?.warning || `已合并 ${n} 条记录${result ? '，Word 新增 ' + result.added + ' 条，更新 ' + result.updated + ' 条' : ''}。`, !!result?.warning);
}
function go(next, criteria) {
  if (page === 'write' && next !== 'write') editing = null;
  if (next === 'write' && page !== 'write') {
    editing = null;
    returnTo = 'write';
  }
  page = next;
  if (criteria) { filter = criteria; shown = 20; }
  app.classList.remove('focused');
  render();
  window.scrollTo(0,0);
}
function finish() {
  localStorage.removeItem(draftKey());
  localStorage.removeItem(draftKey() + ':previous');
  const next = editing ? returnTo : 'write';
  editing = null;
  go(next);
}
function formRecord() {
  const data = values();
  if (!isDate(data.日期) && (!editing || data.日期 !== editing.date)) {
    $('[data-label="日期"]').focus();
    throw new Error('请选择有效的日期。');
  }
  if (![...document.querySelectorAll('textarea[data-label]')].some(el => el.value.trim())) {
    $('#record-form textarea').focus();
    throw new Error('先写下一点内容，再继续。');
  }
  const id = editing?.id || crypto.randomUUID?.() || Date.now() + '-' + Math.random();
  return { id, type, date: data.日期, values: data, updatedAt: new Date().toISOString() };
}
async function save() {
  const r = formRecord();
  if (records.some(x => x.id !== r.id && contentKey(x) === contentKey(r))) throw new Error('已有一条内容相同的记录，请在记录库中编辑。');
  if (desktop && !status?.exists) throw new Error('请打开数据管理，选择 Word 主文档后再保存。');
  const result = desktop ? await desktop.saveRecord(editing ? { ...r, previousValues: editing.values } : r) : null;
  if (result?.duplicateIds?.length) throw new Error('Word 里已有相同内容。可从数据管理找回这条记录。');
  const action = editing ? '已更新' : '已保存';
  try { await commit([r],result); }
  catch (e) {
    if (result) throw new Error('已写入 Word，但本机存储失败。请检查空间后从 Word 找回记录。');
    throw e;
  }
  if (isDate(r.date)) month = new Date(r.date + 'T12:00:00');
  finish();
  message(result?.warning || (result?.merged?.length ? '已保留 Word 中的改动，请核对更新后的记录。' : action + (desktop ? '，已同步到 Word。' : '到本机。')), !!result?.warning);
}
async function handle(b) {
  const { action, id, view, day } = b.dataset;
  const r = id ? records.find(item => item.id === id) : null;
  switch (action) {
    case 'page': go(view, view === 'write' ? null : {}); break;
    case 'type':
      if (type !== b.dataset.type) { type = b.dataset.type; render(); }
      break;
    case 'focus': {
      const focus = app.classList.toggle('focused');
      b.innerHTML = icon(focus ? 'shrink' : 'expand');
      b.title = focus ? '退出专注' : '专注书写';
      b.setAttribute('aria-label',b.title);
      document.querySelectorAll('#record-form textarea').forEach(grow);
      break;
    }
    case 'prev': case 'next': case 'today':
      month = action === 'today' ? new Date() : new Date(month.getFullYear(), month.getMonth() + (action === 'prev' ? -1 : 1),1);
      showCalendar(); break;
    case 'day':
      if (records.some(x => x.date === day)) go('book', {from: day, to: day});
      else if (editing) message('正在编辑历史记录，请在表单中调整日期。');
      else {
        $('[data-label="日期"]').value = day;
        saveDraft();
        $('#display-date').innerHTML = dateText(day);
        $('#record-form textarea').focus();
      }
      break;
    case 'detail': detail(r); break;
    case 'edit':
      dialog.close();
      if (page !== 'write' || !editing) returnTo = page;
      type = r.type;
      editing = r;
      page = 'write';
      go('write');
      break;
    case 'save': await save(); break;
    case 'clear':
      if (!readDraft() || confirm(editing ? '放弃未保存的修改？' : '清空这份草稿？')) finish();
      break;
    case 'delete':
      modal('从本机删除这条记录？', `<p>${esc(r.date)} · ${r.type}</p><p>${esc(summary(r).slice(0,140))}</p><p>仅移出本机记录库，已写入 Word 的原文仍会保留。</p>`,
        button('close','','取消','outline') + button('remove','clear','确认删除','danger',`data-id="${esc(id)}"`));
      break;
    case 'remove':
      await transact('readwrite', store => store.delete(id));
      await refresh();
      localStorage.removeItem('kk:writing:edit:' + id);
      if (editing?.id === id) editing = null;
      dialog.close(); render(); message('已从本机移除。'); break;
    case 'more': shown += 20; showRecords(); break;
    case 'reset': go(page,{}); break;
    case 'prompt': showPrompt([r || formRecord()]); break;
    case 'recap': showPrompt(filtered().reverse(), true); break;
    case 'old-draft': {
      const draft = readDraft();
      const old = draft.base !== editing.updatedAt ? draft : JSON.parse(localStorage.getItem(draftKey() + ':previous'));
      showPrompt([{type, values: old.values}]); break;
    }
    case 'copy':
      try { await navigator.clipboard.writeText($('.prompt').value); dialog.close(); message('已复制，可以粘贴给 AI。'); }
      catch { $('.prompt').select(); message('文字已选中，请手动复制。'); }
      break;
    case 'tools': showTools(); break;
    case 'choose': {
      const selected = await desktop.chooseWord();
      if (!selected.canceled) { status = selected; render(); showTools(); }
      break;
    }
    case 'word':
      if (desktop) await desktop.openWord();
      else download(await createWordBlob(records,TYPES,today()),'docx');
      break;
    case 'backups': await desktop.openBackups(); break;
    case 'restore': preview(await desktop.readWord(),true); break;
    case 'export': download(new Blob([JSON.stringify(records,null,2)], { type:'application/json' }),'json'); break;
    case 'import': $('#file').click(); break;
    case 'accept': await accept(); break;
    case 'close': dialog.close(); break;
  }
}
async function perform(task) {
  if (busy) return;
  busy = true;
  app.inert = true;
  dialog.inert = true;
  try { await task(); }
  catch(e) { onError(e); }
  finally { busy = false; app.inert = false; dialog.inert = false; }
}
document.addEventListener('click', e => {
  const b = e.target.closest('[data-action]');
  if (!b || busy) return;
  if (['save','accept','restore','remove','choose','word'].includes(b.dataset.action)) perform(() => handle(b));
  else handle(b).catch(onError);
});
document.addEventListener('change', async e => {
  if (e.target.id !== 'file') return;
  const file = e.target.files[0];
  e.target.value = '';
  if (!file) return;
  await perform(async () => {
    let raw;
    try { raw = JSON.parse((await file.text()).replace(/^\uFEFF/,'')); }
    catch { throw new Error('无法读取文件，请检查是否为成长记录导出的 JSON。'); }
    preview(raw,false);
  });
});
app.addEventListener('input', e => {
  const el = e.target;
  if (el.dataset.label) {
    if (el.tagName === 'TEXTAREA') grow(el);
    if (el.dataset.label === '日期') $('#display-date').innerHTML = dateText(el.value);
    saveDraft();
  } else if (el.closest('.filters, .follow-up')) {
    filter[el.id] = el.type === 'checkbox' ? el.checked : el.value;
    shown = 20;
    showRecords();
  }
});
app.addEventListener('submit', e => e.preventDefault());
document.addEventListener('keydown', e => {
  if (dialog.open || busy || page !== 'write') return;
  if ((e.ctrlKey || e.metaKey) && e.key === 'Enter' && !e.isComposing) { e.preventDefault(); perform(save); }
  if (e.key === 'Escape' && app.classList.contains('focused')) $('[data-action="focus"]').click();
});
async function start() {
  database = await openDb();
  await refresh();
  if (desktop) status = await desktop.getWordStatus();
  render();
}
if ('serviceWorker' in navigator && location.protocol.startsWith('http') && import.meta.env.PROD) {
  navigator.serviceWorker.register('./sw.js').catch(() => message('离线缓存暂不可用，请联网后重新打开。',true));
}
start().catch(e => { app.textContent = '无法读取本地记录，请检查浏览器存储权限后重新打开。'; onError(e); });
