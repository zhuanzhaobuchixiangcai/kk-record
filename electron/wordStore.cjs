const fs = require('fs');
const fsp = fs.promises;
const path = require('path');
const crypto = require('crypto');
const JSZip = require('jszip');
const { DOMParser, XMLSerializer } = require('@xmldom/xmldom');
const WORD_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

const TABLES = {
  '每日或事件记录': ['日期', '领域', '发生了什么', '我的判断', '证据/原话', '下一步', '结果'],
  '金融认知记录': ['日期', '主题/材料', '我认为的核心机制', '事实依据', '我的推论', '反例或不确定性', 'AI校正后的表述'],
  '外贸案例记录': ['日期', '客户阶段', '需求与证据', '我的动作', '客户反应', '复盘结论', '下次实验']
};

const q = (name) => `w:${name}`;
function textOf(node) {
  const parts = [];
  let seenParagraph = false;
  const visit = (current) => Array.from(current.childNodes || []).forEach((child) => {
    if (child.nodeType !== 1) return;
    if (child.nodeName === q('p')) {
      if (seenParagraph) parts.push('\n');
      seenParagraph = true;
      visit(child);
    } else if (child.nodeName === q('t')) parts.push(child.textContent || '');
    else if ([q('br'), q('cr')].includes(child.nodeName)) parts.push('\n');
    else if (child.nodeName === q('tab')) parts.push('\t');
    else if ([q('pPr'), q('rPr'), q('tcPr')].includes(child.nodeName)) return;
    else visit(child);
  });
  visit(node);
  return parts.join('');
}
const rowCells = (row) => Array.from(row.childNodes || []).filter((node) => node.nodeType === 1 && node.nodeName === q('tc'));
const rowValues = (row) => rowCells(row).map(textOf);
const isPlaceholder = (values) => values.every((value) =>
  /^(?:_*|\[(?:填写|事实|判断|数据、原文或材料|一个动作|待补)\]|工作\/英语\/金融\/认知\/逻辑\/审美\/健身)$/.test(value.trim()));
const canonical = (record) => JSON.stringify({ type: record.type, values: record.values });
const signature = (record) => crypto.createHash('sha256').update(canonical(record)).digest('hex');

function clone(node) {
  return node.cloneNode(true);
}

function bookmarkName(id) {
  if (/^word-kk_[a-f0-9]{32}$/.test(id)) return id.slice(5);
  return `kk_${crypto.createHash('sha256').update(String(id)).digest('hex').slice(0, 32)}`;
}

function rowHasRecordId(row, id) {
  const name = bookmarkName(id);
  return Array.from(row.getElementsByTagName(q('bookmarkStart'))).some((node) => node.getAttribute(q('name')) === name);
}

function newDataRow(template) {
  const row = clone(template);
  for (const tag of ['bookmarkStart', 'bookmarkEnd']) {
    for (const node of Array.from(row.getElementsByTagName(q(tag)))) node.parentNode.removeChild(node);
  }
  for (const node of [row, ...Array.from(row.getElementsByTagName('*'))]) {
    node.removeAttribute('w14:paraId');
    node.removeAttribute('w14:textId');
  }
  clearRowFlag(row, 'tblHeader');
  return row;
}

function ensureRecordBookmark(document, row, id, nextId) {
  if (rowHasRecordId(row, id)) return;
  const paragraph = firstChild(rowCells(row)[0], 'p');
  if (!paragraph) return;
  const start = document.createElement(q('bookmarkStart'));
  start.setAttribute(q('id'), String(nextId));
  start.setAttribute(q('name'), bookmarkName(id));
  const end = document.createElement(q('bookmarkEnd'));
  end.setAttribute(q('id'), String(nextId));
  const properties = firstChild(paragraph, 'pPr');
  paragraph.insertBefore(start, properties ? properties.nextSibling : paragraph.firstChild);
  paragraph.appendChild(end);
}

function firstChild(node, name) {
  return Array.from(node.childNodes || []).find((child) => child.nodeType === 1 && child.nodeName === q(name));
}

function clearRowFlag(row, name) {
  const trPr = firstChild(row, 'trPr');
  const flag = trPr && firstChild(trPr, name);
  if (flag) trPr.removeChild(flag);
  if (trPr && !Array.from(trPr.childNodes || []).some((node) => node.nodeType === 1)) row.removeChild(trPr);
}

function wordWidth(node) {
  return Number(node?.getAttributeNS(WORD_NS, 'w') || node?.getAttribute(q('w')) || 0);
}

function setWidth(node, width, withType = true) {
  node.setAttribute(q('w'), String(width));
  if (withType) node.setAttribute(q('type'), 'dxa');
}

function normalizeTableOrder(table) {
  const properties = firstChild(table, 'tblPr');
  const grid = firstChild(table, 'tblGrid');
  if (properties && table.firstChild !== properties) table.insertBefore(properties, table.firstChild);
  if (grid) {
    const following = properties ? properties.nextSibling : table.firstChild;
    if (following !== grid) table.insertBefore(grid, following || null);
  }
}

function setFixedTableLayout(table) {
  const rows = Array.from(table.childNodes || []).filter((node) => node.nodeType === 1 && node.nodeName === q('tr'));
  const count = rowCells(rows[0] || {}).length;
  if (!count) return;

  let properties = firstChild(table, 'tblPr');
  if (!properties) { properties = table.ownerDocument.createElement(q('tblPr')); table.insertBefore(properties, table.firstChild); }
  let layout = firstChild(properties, 'tblLayout');
  if (!layout) {
    layout = table.ownerDocument.createElement(q('tblLayout'));
    const following = Array.from(properties.childNodes || []).find((node) => node.nodeType === 1 && ['tblCellMar', 'tblLook', 'tblCaption', 'tblDescription', 'tblPrChange'].includes(node.localName));
    if (following) properties.insertBefore(layout, following);
    else properties.appendChild(layout);
  }
  layout.setAttribute(q('type'), 'fixed');

  let grid = firstChild(table, 'tblGrid');
  if (!grid) { grid = table.ownerDocument.createElement(q('tblGrid')); table.insertBefore(grid, rows[0]); }
  let columns = Array.from(grid.childNodes || []).filter((node) => node.nodeType === 1 && node.nodeName === q('gridCol'));
  let widths = columns.map(wordWidth);
  if (widths.length !== count || widths.some((width) => !width)) {
    widths = rowCells(rows[0]).map((cell) => wordWidth(firstChild(firstChild(cell, 'tcPr') || {}, 'tcW')));
  }
  if (widths.length !== count || widths.some((width) => !width)) {
    const base = Math.floor(10000 / count);
    widths = Array.from({ length: count }, (_, index) => index === count - 1 ? 10000 - base * (count - 1) : base);
  }
  if (columns.length !== count) {
    columns.forEach((column) => grid.removeChild(column));
    columns = widths.map(() => grid.appendChild(table.ownerDocument.createElement(q('gridCol'))));
  }
  columns.forEach((column, index) => setWidth(column, widths[index], false));

  let tableWidth = firstChild(properties, 'tblW');
  if (!tableWidth) {
    tableWidth = table.ownerDocument.createElement(q('tblW'));
    const following = Array.from(properties.childNodes || []).find((node) => node.nodeType === 1 && ['jc', 'tblCellSpacing', 'tblInd', 'tblBorders', 'shd', 'tblLayout', 'tblCellMar', 'tblLook', 'tblPrChange'].includes(node.localName));
    if (following) properties.insertBefore(tableWidth, following);
    else properties.appendChild(tableWidth);
  }
  setWidth(tableWidth, widths.reduce((sum, width) => sum + width, 0));

  rows.forEach((row) => rowCells(row).forEach((cell, index) => {
    const width = widths[index];
    if (!width) return;
    let cellProperties = firstChild(cell, 'tcPr');
    if (!cellProperties) { cellProperties = table.ownerDocument.createElement(q('tcPr')); cell.insertBefore(cellProperties, cell.firstChild); }
    let cellWidth = firstChild(cellProperties, 'tcW');
    if (!cellWidth) { cellWidth = table.ownerDocument.createElement(q('tcW')); cellProperties.insertBefore(cellWidth, cellProperties.firstChild); }
    setWidth(cellWidth, width);
  }));
}

function setCellText(cell, value) {
  const document = cell.ownerDocument;
  let paragraph = firstChild(cell, 'p');
  if (!paragraph) { paragraph = document.createElement(q('p')); cell.appendChild(paragraph); }
  const paragraphProperties = firstChild(paragraph, 'pPr');
  const bookmarks = Array.from(paragraph.childNodes || []).filter((node) => node.nodeType === 1 && [q('bookmarkStart'), q('bookmarkEnd')].includes(node.nodeName));
  // An empty cell has no run yet. Its paragraph mark carries the template font.
  const styleRunProperties = firstChild(firstChild(paragraph, 'r') || {}, 'rPr')
    || firstChild(paragraphProperties || {}, 'rPr');
  Array.from(paragraph.childNodes || []).forEach((child) => {
    if (child !== paragraphProperties && !bookmarks.includes(child)) paragraph.removeChild(child);
  });
  const run = document.createElement(q('r'));
  if (styleRunProperties) run.appendChild(clone(styleRunProperties));
  String(value || '').split(/([\n\t])/).forEach((line) => {
    if (line === '\n' || line === '\t') {
      run.appendChild(document.createElement(q(line === '\t' ? 'tab' : 'br')));
      return;
    }
    const t = document.createElement(q('t'));
    if (/^\s|\s$/.test(line)) t.setAttribute('xml:space', 'preserve');
    t.appendChild(document.createTextNode(line));
    run.appendChild(t);
  });
  paragraph.insertBefore(run, bookmarks.find((node) => node.nodeName === q('bookmarkEnd')) || null);
  Array.from(cell.childNodes || []).forEach((child) => {
    if (child !== firstChild(cell, 'tcPr') && child !== paragraph) cell.removeChild(child);
  });
}

function findTable(document, headers) {
  return Array.from(document.getElementsByTagName(q('tbl'))).find((table) => {
    const firstRow = Array.from(table.childNodes || []).find((node) => node.nodeType === 1 && node.nodeName === q('tr'));
    return firstRow && JSON.stringify(rowValues(firstRow)) === JSON.stringify(headers);
  });
}

function prepareTable(table) {
  const rows = Array.from(table.childNodes || []).filter((node) => node.nodeType === 1 && node.nodeName === q('tr'));
  if (rows[0]) {
    let trPr = firstChild(rows[0], 'trPr');
    if (!trPr) { trPr = table.ownerDocument.createElement(q('trPr')); rows[0].insertBefore(trPr, rows[0].firstChild); }
    let header = firstChild(trPr, 'tblHeader');
    if (!header) {
      header = table.ownerDocument.createElement(q('tblHeader'));
      trPr.insertBefore(header, firstChild(trPr, 'jc') || null);
    }
    header.setAttribute(q('val'), '1');
  }
  rows.slice(1).forEach((row) => clearRowFlag(row, 'cantSplit'));
  setFixedTableLayout(table);
}

function replaceRows(table, rows) {
  Array.from(table.childNodes || []).filter((node) => node.nodeType === 1 && node.nodeName === q('tr')).forEach((row) => table.removeChild(row));
  const properties = firstChild(table, 'tblPr');
  const grid = firstChild(table, 'tblGrid');
  const anchor = grid || properties;
  table.insertBefore(rows[0], anchor?.nextSibling || null);
  const journal = firstChild(properties || {}, 'tblStyle')?.getAttribute(q('val')) === 'KKJournal';
  rows.slice(1).forEach((row) => {
    table.appendChild(row);
    // Keep short journal entries together, but let longer notes span pages.
    if (!journal || rowValues(row).some(value => value.length > 115 || value.split('\n').length > 7)) return;
    let props = firstChild(row, 'trPr');
    if (!props) {
      props = table.ownerDocument.createElement(q('trPr'));
      row.insertBefore(props, row.firstChild);
    }
    const afterSplit = Array.from(props.childNodes).find(node =>
      ['trHeight', 'tblHeader', 'tblCellSpacing', 'jc', 'hidden', 'ins', 'del', 'trPrChange'].includes(node.localName));
    props.insertBefore(table.ownerDocument.createElement(q('cantSplit')), afterSplit || null);
  });
  normalizeTableOrder(table);
}

async function readWord(docPath) {
  if (!docPath) throw new Error('请先选择 KK个人成长系统.docx');
  const [original, rawIndex, stat] = await Promise.all([
    fsp.readFile(docPath),
    fsp.readFile(`${docPath}.kk-index.json`, 'utf8').catch((error) => {
      if (error.code !== 'ENOENT') throw error;
      return null;
    }),
    fsp.stat(docPath)
  ]);
  let index;
  try {
    index = rawIndex === null ? { ids: {}, signatures: {} } : JSON.parse(rawIndex);
    if (!index?.ids || !index.signatures || Object.getPrototypeOf(index.ids) !== Object.prototype ||
        Object.getPrototypeOf(index.signatures) !== Object.prototype) throw new Error();
  } catch {
    throw new Error('Word 记录索引损坏，请从备份恢复对应的 .kk-index.json 文件。');
  }
  const zip = await JSZip.loadAsync(original, { checkCRC32: true });
  const part = zip.file('word/document.xml');
  if (!part) throw new Error('所选文件不是有效的 Word 文档。');
  let invalid = false;
  const document = new DOMParser({ errorHandler: () => { invalid = true; } })
    .parseFromString(await part.async('string'), 'application/xml');
  if (invalid || document?.documentElement?.localName !== 'document') throw new Error('Word 文件结构异常，请在 Word 中检查文档。');
  return { index, rawIndex, original, zip, document, modified: stat.mtime.toISOString() };
}

async function writeAtomic(filePath, data, original) {
  const temp = `${filePath}.${process.pid}.${crypto.randomUUID()}.tmp`;
  let dataWritten = false;
  try {
    await fsp.writeFile(temp, data, { flag: 'wx' });
    dataWritten = true;
    for (let attempt = 0; ; attempt += 1) {
      try {
        if (original && !(await fsp.readFile(filePath)).equals(original)) {
          throw new Error('保存期间 Word 文档发生了变化。请确认最新内容后重试。');
        }
        await fsp.rename(temp, filePath);
        return;
      } catch (error) {
        if (!['EPERM', 'EACCES', 'EBUSY'].includes(error.code) || attempt === 4) throw error;
        await new Promise((resolve) => setTimeout(resolve, 150 * (2 ** attempt)));
      }
    }
  } catch (error) {
    if (dataWritten && original && ['EPERM', 'EACCES', 'EBUSY'].includes(error.code)) {
      let recoveryPath = temp;
      const pending = `${filePath}.${process.pid}.${crypto.randomUUID()}.pending.docx`;
      try {
        await fsp.rename(temp, pending);
        recoveryPath = pending;
      } catch {}
      throw new Error(`无法替换文件：${filePath}。文件可能正被 Word、文件预览或云盘同步占用。请关闭它们后重试。原文档未被替换，备份保留在同目录的 backups 文件夹；本次待保存的文档保留在：${recoveryPath}`, { cause: error });
    }
    await fsp.rm(temp, { force: true }).catch(() => {});
    throw error;
  }
}

async function findDefaultDocument() {
  const candidates = [
    path.resolve(process.cwd(), '..', 'KK个人成长系统.docx'),
    path.resolve(process.cwd(), '..', '..', 'KK个人成长系统.docx'),
    path.resolve(__dirname, '..', '..', 'KK个人成长系统.docx'),
    path.resolve(process.execPath, '..', '..', '..', 'KK个人成长系统.docx'),
    path.resolve(process.execPath, '..', '..', '..', '..', 'KK个人成长系统.docx'),
    path.resolve(process.execPath, '..', '..', 'KK个人成长系统.docx')
  ];
  for (const candidate of candidates) if (fs.existsSync(candidate)) return candidate;
  return null;
}

function readRows(table, type, index) {
  const [header, ...rows] = Array.from(table.childNodes).filter(node => node.nodeName === q('tr'));
  const byBookmark = new Map(Object.keys(index.ids).map(id => [bookmarkName(id), id]));
  const entries = [];
  const placeholders = [];
  const ids = new Set();
  const headers = TABLES[type];
  for (const row of rows) {
    const contents = rowValues(row);
    if (contents.length !== headers.length) throw new Error(`${type}表格存在合并或缺失的单元格，请先检查 Word。`);
    if (isPlaceholder(contents)) { placeholders.push(row); continue; }
    const values = Object.fromEntries(headers.map((field, i) => [field, contents[i]]));
    const sig = signature({ type, values });
    const mark = Array.from(row.getElementsByTagName(q('bookmarkStart')))
      .map(node => node.getAttribute(q('name'))).find(name => /^kk_[a-f0-9]{32}$/.test(name));
    // Older documents may have an index but no bookmarks, or vice versa.
    let id = mark ? byBookmark.get(mark) || `word-${mark}` : index.signatures[sig];
    if (id && ids.has(id) && mark) throw new Error(`${type}中有重复的记录书签，请检查 Word。`);
    if (!id || ids.has(id)) {
      id = `word-${sig}`;
      for (let i = 2; ids.has(id); i++) id = `word-${sig}-${i}`;
    }
    ids.add(id);
    entries.push({ row, mark, values, sig, id });
  }
  return { header, placeholders, entries };
}

async function readWordRecords(docPath) {
  const { document, index, modified } = await readWord(docPath);
  const records = [];
  let found = false;
  for (const [type, headers] of Object.entries(TABLES)) {
    const table = findTable(document, headers);
    if (!table) continue;
    found = true;
    for (const { id, values, sig } of readRows(table, type, index).entries) {
      const old = index.ids[id];
      const updatedAt = (old?.signature === sig && old.updatedAt) || modified;
      records.push({ id, type, date: values.日期, values, updatedAt });
    }
  }
  if (!found) throw new Error('没有找到成长记录表格，请检查所选文档。');
  return records;
}

function normalizeValues(type, values) {
  return Object.fromEntries(TABLES[type].map(field => {
    const value = values[field] ?? '';
    if (typeof value !== 'string' || /[^\x09\x0a\x0d\x20-\uD7FF\uE000-\uFFFD\u{10000}-\u{10FFFF}]/u.test(value)) {
      throw new Error(`“${field}”包含 Word 无法显示的字符，请检查后重试。`);
    }
    return [field, value.replace(/\r\n?/g, '\n')];
  }));
}

// Move dated entries only. Handwritten dates such as 10.12.2026 are ambiguous.
function sortedRows(entries) {
  const dated = entry => /^\d{4}-\d{2}-\d{2}$/.test(entry.values.日期);
  const sorted = entries.filter(dated).sort((a, b) => a.values.日期.localeCompare(b.values.日期));
  let i = 0;
  return entries.map(entry => (dated(entry) ? sorted[i++] : entry).row);
}

async function updateDocument(docPath, records) {
  if (!docPath) throw new Error('请先选择 KK个人成长系统.docx');
  const resolved = path.resolve(docPath);
  const { index, rawIndex, original, zip, document } = await readWord(resolved);
  const grouped = new Map();
  for (const record of records) {
    if (!Object.hasOwn(TABLES, record?.type) || !record.values?.日期 ||
        typeof record.id !== 'string' || !record.id || Object.hasOwn(Object.prototype, record.id)) {
      throw new Error('记录类型、日期或编号有误，未修改文档。');
    }
    if (!grouped.has(record.type)) grouped.set(record.type, []);
    grouped.get(record.type).push(record);
  }
  const starts = Array.from(document.getElementsByTagName(q('bookmarkStart')));
  let nextId = starts.reduce((max, node) => Math.max(max, Number(node.getAttribute(q('id'))) || 0), 0);
  const result = { added: 0, updated: 0, skipped: 0, merged: [], duplicateIds: [], backup: null, path: resolved };
  for (const [type, incoming] of grouped) {
    const headers = TABLES[type];
    const table = findTable(document, headers);
    if (!table) throw new Error(`找不到 Word 表格：${type}`);
    const { header, placeholders, entries } = readRows(table, type, index);
    prepareTable(table);
    for (const record of incoming) {
      const { id, updatedAt = new Date().toISOString() } = record;
      const existing = index.ids[id];
      if (existing && existing.type !== type) throw new Error('不能修改已保存记录的类型');
      const values = normalizeValues(type, record.values);
      const previous = record.previousValues && normalizeValues(type, record.previousValues);
      const previousSig = previous && signature({ type, values: previous });
      const name = bookmarkName(id);
      let entry = entries.find(item => item.mark === name) || entries.find(item => item.id === id);
      if (!entry && (existing || previous)) {
        // Only match an unmarked legacy row when there is one unambiguous candidate.
        const matches = entries.filter(item => !item.mark && (item.sig === existing?.signature || item.sig === previousSig));
        if (matches.length === 1 && !index.ids[matches[0].id]) entry = matches[0];
      }
      if (!entry && (existing || previous)) throw new Error(`找不到 Word 中原有的记录（${values.日期}），未修改文档。`);
      let sig = signature({ type, values });
      const age = Date.parse(existing?.updatedAt) - Date.parse(record.updatedAt);
      if (entry && entry.sig === existing?.signature && age >= 0) {
        if (entry.sig !== sig && age === 0) {
          throw new Error(`${values.日期} 的记录有相同的修改时间但内容不同，未修改文档。`);
        }
        result.merged.push({ id, type, date: entry.values.日期, values: entry.values, updatedAt: existing.updatedAt });
        result.skipped++;
        continue;
      }
      if (entry?.sig === sig) { result.skipped++; continue; }
      if (entry && (previous ? previousSig !== entry.sig : entry.sig !== existing?.signature)) {
        // Apply independent Word and app edits, never silently overwrite a shared field.
        for (const field of headers) {
          const current = entry.values[field];
          if (values[field] === current || current === previous?.[field]) continue;
          if (!previous || values[field] !== previous[field]) {
            throw new Error(`${values.日期} 的“${field}”与 Word 中的内容有冲突。请先核对文档，本次未写入。`);
          }
          values[field] = current;
        }
        sig = signature({ type, values });
        result.merged.push({ id, type, date: values.日期, values, updatedAt });
        if (entry.sig === sig) { result.skipped++; continue; }
      }
      if (entries.some(item => item.sig === sig)) {
        if (entry) throw new Error('修改后的内容与另一条记录完全相同，未修改文档。');
        result.duplicateIds.push(id);
        result.skipped++;
        continue;
      }
      const row = entry?.row || placeholders.shift() || newDataRow(entries.at(-1)?.row || header);
      const cells = rowCells(row);
      headers.forEach((field, i) => {
        if (entry?.values[field] !== values[field]) setCellText(cells[i], values[field]);
      });
      clearRowFlag(row, 'cantSplit');
      ensureRecordBookmark(document, row, id, ++nextId);
      if (entry) {
        Object.assign(entry, { mark: name, id, values, sig });
        result.updated++;
      } else {
        entries.push({ row, mark: name, id, values, sig });
        result.added++;
      }
      if (existing && index.signatures[existing.signature] === id) delete index.signatures[existing.signature];
      index.ids[id] = { type, signature: sig, updatedAt };
      index.signatures[sig] = id;
    }
    replaceRows(table, [header, ...sortedRows(entries), ...placeholders]);
  }
  if (!result.added && !result.updated) return result;
  Array.from(document.getElementsByTagName(q('tbl'))).forEach(normalizeTableOrder);
  zip.file('word/document.xml', new XMLSerializer().serializeToString(document));
  const output = await zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
  const backupDir = path.join(path.dirname(resolved), 'backups');
  await fsp.mkdir(backupDir, { recursive: true });
  const stamp = new Date().toISOString().replace(/[:.]/g, '-');
  result.backup = path.join(backupDir, `${path.basename(resolved, '.docx')}_${stamp}.docx`);
  await fsp.writeFile(result.backup, original, { flag: 'wx' });
  if (rawIndex !== null) await fsp.writeFile(`${result.backup}.kk-index.json`, rawIndex, { flag: 'wx' });
  await writeAtomic(resolved, output, original);
  try {
    await writeAtomic(`${resolved}.kk-index.json`, JSON.stringify(index, null, 2));
  } catch {
    result.warning = '记录已写入 Word，但索引更新失败。请检查 .kk-index.json 文件的写入权限。';
  }
  return result;
}

// The desktop app has one active document. Serialize saves through its main process.
let writeQueue = Promise.resolve();
function saveRecords(docPath, records) {
  const task = writeQueue.then(() => updateDocument(docPath, records));
  writeQueue = task.catch(() => {});
  return task;
}

async function saveRecord(docPath, record) { return saveRecords(docPath, [record]); }

module.exports = { TABLES, findDefaultDocument, readWordRecords, saveRecord, saveRecords };
