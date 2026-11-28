// Word（docx）生成の共通部品。
// docx ライブラリは require せず、呼び出し側から受け取る（file: 依存はシンボリックリンクになり、
// 部品側で require すると別コピーの docx を読み込んで instanceof が食い違うため）。
//   const kit = require('docx-kit')(require('docx'));
const fs = require('fs');

// A4（DXA。1440 = 1インチ）
const A4 = { width: 11906, height: 16838 };

// PNG のヘッダから画像サイズ(px)を読む。ImageRun に縦横比を渡すために使う
function pngSize(file) {
  const b = fs.readFileSync(file);
  return { w: b.readUInt32BE(16), h: b.readUInt32BE(20) };
}

module.exports = function docxKit(docx) {
  const {
    Paragraph, TextRun, Table, TableRow, TableCell, ImageRun, Footer, PageNumber,
    AlignmentType, WidthType, BorderStyle, ShadingType,
  } = docx;

  // 四辺同じ罫線
  function borders(color, size = 4) {
    const b = { style: BorderStyle.SINGLE, size, color };
    return { top: b, bottom: b, left: b, right: b };
  }

  // 表のセル。children は Paragraph の配列。fill は網掛け色（省略可）
  function tableCell({ width, children, borders: bd, margins, fill }) {
    return new TableCell({
      width: { size: width, type: WidthType.DXA },
      borders: bd,
      margins,
      shading: fill ? { type: ShadingType.CLEAR, fill, color: 'auto' } : undefined,
      children,
    });
  }

  // 表。rows は { cells, header, cantSplit } の配列。表幅は列幅の合計
  function table({ widths, rows }) {
    const total = widths.reduce((a, c) => a + c, 0);
    return new Table({
      width: { size: total, type: WidthType.DXA },
      columnWidths: widths,
      rows: rows.map((r) => new TableRow({
        tableHeader: !!r.header, cantSplit: !!r.cantSplit, children: r.cells,
      })),
    });
  }

  // 本文幅を n 列に等分する。端数は最終列へ入れ、合計を本文幅に一致させる
  function evenWidths(n, total) {
    const w = Math.floor(total / n);
    const widths = Array(n).fill(w);
    widths[n - 1] += total - w * n;
    return widths;
  }

  // 中央寄せの PNG 画像の段落。pxW/pxH は元画像の画素数、width は表示幅(px)
  function pngParagraph({ file, width, pxW, pxH, alt, spacing }) {
    return new Paragraph({
      alignment: AlignmentType.CENTER, spacing,
      children: [new ImageRun({
        type: 'png', data: fs.readFileSync(file),
        transformation: { width, height: Math.round(width * pxH / pxW) },
        altText: alt,
      })],
    });
  }

  // 中央にページ番号を出すフッター
  function pageNumberFooter(font, size = 18) {
    return new Footer({
      children: [new Paragraph({
        alignment: AlignmentType.CENTER,
        children: [new TextRun({ children: [PageNumber.CURRENT], font, size })],
      })],
    });
  }

  // 見出しの段落スタイル（level は 1 始まり）
  function headingStyle({ level, name, font, size, before, after, color }) {
    return {
      id: `Heading${level}`, name, basedOn: 'Normal', next: 'Normal', quickFormat: true,
      run: { font, size, bold: true, ...(color ? { color } : {}) },
      paragraph: { spacing: { before, after }, outlineLevel: level - 1, keepNext: true },
    };
  }

  return { A4, pngSize, borders, tableCell, table, evenWidths, pngParagraph, pageNumberFooter, headingStyle };
};
module.exports.A4 = A4;
module.exports.pngSize = pngSize;
