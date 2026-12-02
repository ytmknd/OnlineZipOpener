# 同梱ライブラリ

Office 文書ビュアーで使うライブラリです。外部 CDN に頼らないよう、配布ファイルをそのまま置いています（改変なし）。
Office 文書を開いたときにだけ読み込みます。

| ライブラリ | バージョン | 用途 | 入手元 | ライセンス |
|---|---|---|---|---|
| [JSZip](https://github.com/Stuk/jszip) | 3.10.2 | docx-preview の依存、PowerPoint (.pptx) の読み取り | npm `jszip@3.10.2` `dist/jszip.min.js` | MIT または GPLv3（MIT を選択）: [jszip/LICENSE.markdown](jszip/LICENSE.markdown) |
| [docx-preview](https://github.com/VolodymyrBaydalka/docxjs) | 0.4.1 | Word (.docx) の表示 | npm `docx-preview@0.4.1` `dist/docx-preview.min.js` | Apache-2.0: [docx-preview/LICENSE](docx-preview/LICENSE) |
| [SheetJS Community Edition](https://sheetjs.com/) | 0.20.3 | Excel (.xlsx / .xls / .ods など) の表示 | 公式 CDN `https://cdn.sheetjs.com/xlsx-0.20.3/xlsx-0.20.3.tgz` `package/dist/xlsx.full.min.js` | Apache-2.0: [xlsx/LICENSE](xlsx/LICENSE) |

SheetJS は npm 上の `xlsx` パッケージが 0.18.5 で更新停止しており既知の脆弱性があるため、公式 CDN 配布の版を使っています。

## SHA-256

```
7f839b2d4688b845c105ebf5d2f9803075f91ea0fe72bdaac176c3a04dd3d2c1  jszip/jszip.min.js
c4a133c65a112799e35b143c572dfff9e923a3bf39b5fd3b07a06aa0f8f530c2  docx-preview/docx-preview.min.js
cc015130aa8521e7f088f88898eba949ccdcbfb38df0bd129b44b7273c3a6f41  xlsx/xlsx.full.min.js
```
