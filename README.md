# docx-kit

Word（docx）生成の共通部品。capture2doc と ProcurementEvaluation が `file:../docx-kit` で使う。

## 使い方

```js
const kit = require('docx-kit')(require('docx'));   // docx は呼び出し側から渡す
```

`docx` を部品側で `require` しないのは、`file:` 依存がシンボリックリンクになり、別コピーの `docx` が読まれて `instanceof` が食い違うため。

## 提供する部品

`A4` / `pngSize` / `borders` / `tableCell` / `table` / `evenWidths` / `pngParagraph` / `pageNumberFooter` / `headingStyle`

文書の構成（入力 JSON の形、フォント、向き、強調記法）は各プロジェクトに残し、ここには置かない。

## 変更するとき

```bash
npm test
```

そのうえで、capture2doc と ProcurementEvaluation の docx を変更前後で作り、`word/` 配下を展開して差がないことを確認する。
