const test = require('node:test');
const assert = require('node:assert');
const fs = require('fs');
const os = require('os');
const path = require('path');
const docx = require('docx');
const kit = require('..')(docx);

test('evenWidths: 合計が本文幅に一致し、端数は最終列に入る', () => {
  const w = kit.evenWidths(3, 10000);
  assert.deepStrictEqual(w, [3333, 3333, 3334]);
  assert.strictEqual(w.reduce((a, c) => a + c, 0), 10000);
});

test('pngSize: PNG ヘッダから縦横を読む', () => {
  const b = Buffer.alloc(24);
  b.writeUInt32BE(640, 16); b.writeUInt32BE(480, 20);
  const f = path.join(fs.mkdtempSync(path.join(os.tmpdir(), 'kit-')), 'a.png');
  fs.writeFileSync(f, b);
  assert.deepStrictEqual(kit.pngSize(f), { w: 640, h: 480 });
});

test('headingStyle: 見出し階層が outlineLevel に出る。color は指定時のみ', () => {
  const a = kit.headingStyle({ level: 2, name: 'heading 2', font: 'F', size: 24, before: 1, after: 2 });
  assert.strictEqual(a.id, 'Heading2');
  assert.strictEqual(a.paragraph.outlineLevel, 1);
  assert.ok(!('color' in a.run));
  assert.strictEqual(kit.headingStyle({ level: 1, name: 'n', font: 'F', size: 1, before: 0, after: 0, color: '000000' }).run.color, '000000');
});

test('table: 表を含む文書が Word として書き出せる', async () => {
  const bd = kit.borders('000000');
  const cell = (t) => kit.tableCell({ width: 1000, borders: bd, fill: 'E8EEF4',
    children: [new docx.Paragraph({ children: [new docx.TextRun('x')] })] });
  const t = kit.table({ widths: [1000, 1000], rows: [{ header: true, cells: [cell(), cell()] }] });
  const doc = new docx.Document({ sections: [{ children: [t], footers: { default: kit.pageNumberFooter('F') } }] });
  const buf = await docx.Packer.toBuffer(doc);
  assert.strictEqual(buf.slice(0, 2).toString(), 'PK');
});
