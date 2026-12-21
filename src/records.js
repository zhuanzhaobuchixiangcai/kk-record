export const TYPES = {
  每日或事件记录: {
    name: '日常随记', icon: 'leaf', color: 'pine',
    headers: ['日期', '领域', '发生了什么', '我的判断', '证据/原话', '下一步', '结果'],
    choices: ['工作', '英语', '金融', '认知', '逻辑', '审美', '穿搭', '摄影', '健身', '其他'],
    hints: ['今天有什么值得记下来？从一件具体的事写起。', '我怎么理解这件事？', '写下原话、数据或观察到的细节', '下次准备做什么？', '后来发生了什么？可以回头补写。'],
    prompt: '请区分我的观察和推测，找出最值得验证的判断。指出缺少的证据，给出另一种解释和一个能在现实中验证的行动。'
  },
  金融认知记录: {
    name: '金融认知', icon: 'trend', color: 'blue',
    headers: ['日期', '主题/材料', '我认为的核心机制', '事实依据', '我的推论', '反例或不确定性', 'AI校正后的表述'],
    hints: ['书名、章节、新闻或今天的学习主题', '这件事如何一步步产生影响？', '可查证的事实、数据与来源', '我从中推导出了什么结论？', '哪些条件变化后，结论可能失效？', '复核后，用自己的话重写这条认知'],
    prompt: '我在学习金融，希望校正自己的理解。请逐条检查事实、因果链和前提，区分正确、部分成立和待验证的结论。给一个反例、一句可写回笔记的修正表述和一道自测题。缺少来源的地方请说明，不提供交易建议。'
  },
  外贸案例记录: {
    name: '外贸案例', icon: 'globe', color: 'clay',
    headers: ['日期', '客户阶段', '需求与证据', '我的动作', '客户反应', '复盘结论', '下次实验'],
    choices: ['首次询盘', '已报价', '价格异议', '沉默', '样品', '谈判', '成交', '其他'],
    hints: ['客户要解决什么问题？记录用途、需求和客户原话。', '我问了什么，提供了哪些方案？', '对方如何回应？保留关键原话。', '哪些判断得到验证，哪些需要调整？', '下次换一种什么问法？怎么验证？'],
    prompt: '我做新能源逆变器、储能和 UPS 外贸。请站在采购方角度复盘，区分明确需求和我的假设，指出沟通中缺失的信息。给两种不同的跟进思路、对应的简短英文表达和判断效果的方法。不要虚构参数或承诺。'
  }
};

export const typeNames = Object.keys(TYPES);
export function today(d = new Date()) {
  return [d.getFullYear(), String(d.getMonth() + 1).padStart(2, '0'), String(d.getDate()).padStart(2, '0')].join('-');
}
export function isDate(s) {
  return /^\d{4}-\d{2}-\d{2}$/.test(s) && today(new Date(s + 'T12:00:00')) === s;
}

export function contentKey(record) {
  return JSON.stringify([record.type, ...TYPES[record.type].headers.map(k => record.values[k] || '')]);
}

export function planImport(raw, records, restore = false) {
  if (!Array.isArray(raw)) throw new Error('请选择从成长记录导出的 JSON 数组文件。');
  const existing = new Map(records.map(r => [r.id, r]));
  const seen = new Set(records.map(contentKey));
  const pending = new Map();
  let invalid = 0, skipped = 0, older = 0;
  for (const item of raw) {
    const { id, type, values, updatedAt } = item ?? {};
    if (typeof id !== 'string' || !id.trim() || Object.hasOwn(Object.prototype, id) ||
        !Object.hasOwn(TYPES, type) || !values || typeof values.日期 !== 'string' ||
        !(isDate(values.日期) || (id.startsWith('word-') && values.日期.trim())) ||
        Object.entries(values).some(([k, v]) => !TYPES[type].headers.includes(k) || typeof v !== 'string') ||
        !Number.isFinite(Date.parse(updatedAt)) || (existing.has(id) && existing.get(id).type !== type)) {
      invalid++; continue;
    }
    const prev = pending.get(id);
    if (prev) {
      if (prev.type !== type || (Date.parse(prev.updatedAt) === Date.parse(updatedAt) && contentKey(prev) !== contentKey(item))) {
        throw new Error('文件中同一编号有两份冲突的内容，请核对后再导入。');
      }
      skipped++;
      if (Date.parse(prev.updatedAt) >= Date.parse(updatedAt)) continue;
    }
    pending.set(id, { id, type, values, date: values.日期, updatedAt });
  }
  const changes = [];
  for (const r of pending.values()) {
    const prev = existing.get(r.id);
    const key = contentKey(r);
    if ((restore && prev) || seen.has(key)) { skipped++; continue; }
    if (prev && Date.parse(prev.updatedAt) >= Date.parse(r.updatedAt)) { older++; continue; }
    seen.add(key);
    changes.push(r);
  }
  const updated = changes.filter(r => existing.has(r.id)).length;
  return { changes, updated, added: changes.length - updated, invalid, skipped, older };
}

export function promptFor(records, review = false) {
  const goal = review
    ? '请根据这段时间的记录做一次阶段复盘。按主题归纳反复出现的问题，引用日期和原话，比较我的判断、行动和实际结果。指出认知变化、尚未验证的假设，最后选出一件值得继续做的事和一件值得调整的事。'
    : TYPES[records[0].type].prompt;
  const notes = records.map(({ type, values }) => [
    '【' + type + '】',
    ...TYPES[type].headers.filter(k => values[k]?.trim()).map(k => k + '　' + values[k])
  ].join('\n'));
  return [goal, '只根据我提供的记录分析。信息不足时先提出关键问题，不要把猜测当成事实。', ...notes].join('\n\n');
}
