import {
  AlignmentType, Document, Footer, HeadingLevel, Packer, PageNumber, Paragraph,
  Tab, TabStopType, TextRun
} from 'docx';

const green = '1B655F';
const font = { ascii: 'Calibri', hAnsi: 'Calibri', eastAsia: 'Microsoft YaHei' };

function headingStyle(size, before, after, outlineLevel) {
  return {
    run: { font, color: '000000', size, bold: true },
    paragraph: { outlineLevel, keepNext: true, keepLines: true, spacing: { before, after } }
  };
}

function field(label, value, keepNext) {
  const offset = 1900;
  // A hanging indent keeps long entries aligned without confining them to a table row.
  const runs = String(value).replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF]/g, '')
    .split(/\r\n?|\n/).map((text, i) => new TextRun({ text, break: i ? 1 : 0 }));
  return new Paragraph({
    indent: { left: offset, hanging: offset },
    tabStops: [{ type: TabStopType.LEFT, position: offset }],
    spacing: { line: 340, after: 100 },
    keepNext: keepNext && value.length <= 30, widowControl: true,
    children: [new TextRun({ text: label, color: green, size: 20, bold: true }), new TextRun({ children: [new Tab()] }), ...runs]
  });
}

export async function createWordBlob(records, types, date) {
  const title = 'KK 个人成长记录';
  const children = [
    new Paragraph({ text: title, heading: HeadingLevel.TITLE }),
    new Paragraph({
      children: [new TextRun({ text: '导出于 ' + date + '　　共 ' + records.length + ' 条记录', color: green, size: 20 })]
    })
  ];
  const groups = new Set([...Object.keys(types), ...records.map(record => record.type)]);
  for (const type of groups) {
    const entries = records.filter(record => record.type === type)
      .sort((a, b) => a.values['日期'].localeCompare(b.values['日期']));
    if (!entries.length) continue;
    children.push(new Paragraph({ text: type, heading: HeadingLevel.HEADING_1 }));
    for (const { values } of entries) {
      children.push(new Paragraph({ text: values['日期'], heading: HeadingLevel.HEADING_2 }));
      const names = new Set([...(types[type]?.headers ?? []), ...Object.keys(values)]);
      const filled = [...names].filter(label => label !== '日期' && String(values[label] ?? '').trim());
      filled.forEach((label, i) => children.push(field(label, values[label], i === 0 && filled.length > 1)));
    }
  }
  const footer = new Footer({ children: [new Paragraph({
    alignment: AlignmentType.RIGHT,
    children: [new TextRun({ color: green, size: 18, children: [title + '　　', PageNumber.CURRENT, ' / ', PageNumber.TOTAL_PAGES] })]
  })] });
  return Packer.toBlob(new Document({
    title,
    styles: { default: {
      document: { run: { font, size: 22, color: '243647' } },
      title: headingStyle(44, 0, 100),
      heading1: headingStyle(32, 340, 20, 0),
      heading2: headingStyle(26, 200, 100, 1)
    } },
    sections: [{
      properties: { page: {
        size: { width: 11906, height: 16838 },
        margin: { top: 1140, bottom: 1140, left: 1240, right: 1240, footer: 620 }
      } },
      children, footers: { default: footer }
    }]
  }));
}
