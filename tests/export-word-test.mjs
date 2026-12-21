import assert from 'node:assert/strict';
import { DOMParser } from '@xmldom/xmldom';
import JSZip from 'jszip';
import { createWordBlob } from '../src/exportWord.js';

const types = {
  每日或事件记录: { headers: ['日期', '领域', '发生了什么', '结果'] },
  金融认知记录: { headers: ['日期', '主题/材料'] }
};
const records = [
  { type: '金融认知记录', values: { 日期: '2026-10-01', '主题/材料': '认知笔记' } },
  { type: '每日或事件记录', values: { 日期: '2026-10-03', 领域: '工作', 发生了什么: '报价 <550 & >500\r\n对方回复\n\n补充', 结果: '' } },
  { type: '每日或事件记录', values: { 日期: '2026-10-02', 领域: '英语', 旧栏目: '跟读' } }
];
const blob = await createWordBlob(records, types, '2026-10-04');
const zip = await JSZip.loadAsync(await blob.arrayBuffer());
const doc = new DOMParser().parseFromString(await zip.file('word/document.xml').async('string'), 'application/xml');
const ns = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const text = Array.from(doc.getElementsByTagNameNS(ns, 'p'), node => node.textContent);
assert.deepEqual(text.slice(2), [
  '每日或事件记录', '2026-10-02', '领域英语', '旧栏目跟读',
  '2026-10-03', '领域工作', '发生了什么报价 <550 & >500对方回复补充',
  '金融认知记录', '2026-10-01', '主题/材料认知笔记'
]);
assert.equal(doc.getElementsByTagNameNS(ns, 'br').length, 3);
console.log('Word export preserved content, grouping, dates and line breaks.');
