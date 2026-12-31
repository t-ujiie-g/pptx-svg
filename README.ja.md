# pptx-svg

[![npm version](https://img.shields.io/npm/v/pptx-svg.svg)](https://www.npmjs.com/package/pptx-svg)
[![npm downloads](https://img.shields.io/npm/dm/pptx-svg.svg)](https://www.npmjs.com/package/pptx-svg)
[![CI](https://github.com/t-ujiie-g/pptx-svg/actions/workflows/ci.yml/badge.svg)](https://github.com/t-ujiie-g/pptx-svg/actions/workflows/ci.yml)
[![License: MIT](https://img.shields.io/npm/l/pptx-svg.svg)](LICENSE)
[![TypeScript](https://img.shields.io/npm/types/pptx-svg.svg)](https://www.typescriptlang.org/)
[![Node.js](https://img.shields.io/node/v/pptx-svg.svg)](https://nodejs.org/)

PPTX と SVG の双方向変換ライブラリ。外部依存なし、ブラウザと Node.js で動作します。
- [ビューアーデモ (Vanilla JS)](https://t-ujiie-g.github.io/pptx-svg/)
- [エディターデモ (React)](https://t-ujiie-g.github.io/pptx-svg/react/)

[English](README.md)

## 特徴

- **PPTX → SVG**: PowerPoint スライドを高品質な SVG に変換
- **SVG → PPTX**: SVG を編集して有効な .pptx ファイルにエクスポート（ロスレス往復）
- **ブラウザ & Node.js**: サーバー不要でクライアント側実行（WebAssembly GC 対応ブラウザ: Chrome/Edge 119+、Firefox 120+、Safari 18.2+）、または Node.js 22+ でサーバー側実行
- **外部依存なし**: Wasm バイナリ約 400KB（gzip 後 約 145KB）、npm 依存パッケージなし
- **フレームワーク非依存**: React、Vue、Svelte、バニラ JS、Express など何でも利用可能

## インストール

```bash
npm install pptx-svg
```

## クイックスタート

```ts
import { PptxRenderer } from 'pptx-svg';

const renderer = new PptxRenderer();
await renderer.init();                        // Wasm は自動で読み込まれます

const file = await fetch('presentation.pptx');
await renderer.loadPptx(await file.arrayBuffer());

const svgString = renderer.renderSlideSvg(0); // スライド1を SVG に変換
document.getElementById('viewer').innerHTML = svgString;
```

### Node.js

```ts
import { readFileSync } from 'node:fs';
import { PptxRenderer } from 'pptx-svg';

const renderer = new PptxRenderer();
const wasmBytes = readFileSync('node_modules/pptx-svg/dist/main.wasm');
await renderer.init(wasmBytes);  // Buffer / Uint8Array をそのまま渡せます

const pptxBytes = readFileSync('presentation.pptx');
const pptxBuffer = pptxBytes.buffer.slice(
  pptxBytes.byteOffset, pptxBytes.byteOffset + pptxBytes.byteLength
);
await renderer.loadPptx(pptxBuffer);

const svgString = renderer.renderSlideSvg(0);
```

### React

```tsx
import { useEffect, useRef, useState } from 'react';
import { PptxRenderer } from 'pptx-svg';

function SlideViewer({ pptxBuffer }: { pptxBuffer: ArrayBuffer }) {
  const [svg, setSvg] = useState('');
  const rendererRef = useRef<PptxRenderer | null>(null);

  useEffect(() => {
    const renderer = new PptxRenderer();
    rendererRef.current = renderer;
    renderer.init()
      .then(() => renderer.loadPptx(pptxBuffer))
      .then(() => setSvg(renderer.renderSlideSvg(0)));
  }, [pptxBuffer]);

  return <div dangerouslySetInnerHTML={{ __html: svg }} />;
}
```

### バニラ JS（バンドラなし）

```html
<script type="importmap">
{ "imports": { "pptx-svg": "https://cdn.jsdelivr.net/npm/pptx-svg/dist/index.js" } }
</script>
<script type="module">
  import { PptxRenderer } from 'pptx-svg';
  const renderer = new PptxRenderer();
  await renderer.init();
  // ...
</script>
```

完全なサンプルは [`examples/`](examples/) を参照してください。  
- [ビューアーデモ (Vanilla JS)](https://t-ujiie-g.github.io/pptx-svg/)
- [エディターデモ (React)](https://t-ujiie-g.github.io/pptx-svg/react/)

## API リファレンス

### `PptxRenderer`

```ts
import { PptxRenderer } from 'pptx-svg';

const renderer = new PptxRenderer(options?);
```

**オプション:**

| オプション | 型 | デフォルト | 説明 |
|-----------|------|-----------|------|
| `measureText` | `(text, fontFace, fontSizePx) => number` | Canvas 2D | テキスト幅計測のカスタム関数。 |
| `fontFallbacks` | `Record<string, string[]>` | (組み込み) | フォントフォールバックマッピング。組み込みデフォルトとマージされます。 |
| `logLevel` | `'silent' \| 'error' \| 'warn' \| 'info' \| 'debug'` | `'error'` | コンソール出力の詳細度。 |
| `currentDate` | `Date \| string \| () => Date \| string` | `toLocaleDateString()` | 自動更新の日付プレースホルダ（`<a:fld type="datetime1">`）に使う値。固定値を渡すと出力が決定的になります。 |

**メソッド:**

| メソッド | 戻り値 | 説明 |
|--------|---------|------|
| `init(wasmSource?)` | `Promise<void>` | Wasm モジュールを読み込み。ブラウザでは引数なしで自動解決。URL、ArrayBuffer、Uint8Array/Buffer (Node.js) で上書き可能。 |
| `loadPptx(buffer)` | `Promise<{ slideCount }>` | ArrayBuffer から PPTX を読み込み。 |
| `getSlideCount()` | `number` | スライド数。 |
| `isSlideHidden(idx)` | `boolean` | スライドが非表示（`show="0"`）かどうか。 |
| `renderSlideSvg(idx, options?)` | `string` | スライドを SVG 文字列として描画（0始まり）。`{ dataAttributes: false }` で `data-ooxml-*` 属性を省く（大幅に小さくなる。表示専用）。 |
| `updateSlideFromSvg(idx, svg)` | `string` | 編集済み SVG からスライドデータを更新。`"OK"` または `"ERROR:..."` を返す。 |
| `getSlideOoxml(idx)` | `string` | スライドの OOXML XML を取得。 |
| `exportPptx()` | `Promise<ArrayBuffer>` | 変更を反映した .pptx ファイルとしてエクスポート。 |
| `getSlideXmlRaw(idx)` | `string` | 生のスライド XML（デバッグ用）。 |
| `getEntryList()` | `string[]` | 全 ZIP エントリパス（デバッグ用）。 |

**シェイプ単位の編集メソッド:**

| メソッド | 戻り値 | 説明 |
|--------|---------|------|
| `renderShapeSvg(slideIdx, shapeIdx)` | `string` | 単一シェイプを SVG フラグメントとして描画。 |
| `updateShapeTransform(slideIdx, shapeIdx, x, y, cx, cy, rot)` | `string` | 位置/サイズ/回転を更新（EMU単位）。再描画SVGを返す。 |
| `updateShapesTransform(slideIdx, items)` | `string` | 複数シェイプの transform を原子的に一括更新（1 undo 単位）。`OK:<count>` を返す。 |
| `updateShapeText(slideIdx, shapeIdx, paraIdx, runIdx, text)` | `string` | テキスト内容を更新。再描画SVGを返す。 |
| `updateShapeFill(slideIdx, shapeIdx, r, g, b)` | `string` | 塗りつぶし色を更新（0-255）。再描画SVGを返す。 |
| `deleteShape(slideIdx, shapeIdx)` | `string` | シェイプを削除。グループの子のインデックスは `(グループ + 1) * 1000 + 子`。 |
| `addShape(slideIdx, geomType, x, y, cx, cy, fillR, fillG, fillB)` | `string` | シェイプを追加（`rect`/`ellipse`/`roundRect`/`line`）。`OK:<index>` を返す。fill -1 = 塗りなし。 |
| `duplicateShape(slideIdx, shapeIdx, dxEmu?, dyEmu?)` | `string` | シェイプをオフセット付きで複製。`OK:<index>` を返す。 |
| `updateShapeGradientFill(slideIdx, shapeIdx, angle, stops)` | `string` | 線形グラデーション適用。`angle`: 6万分の1度単位。`stops`: `[{pos,r,g,b}]`。 |
| `addShapeText(slideIdx, shapeIdx, text, fontSize?, colorR?, colorG?, colorB?)` | `string` | シェイプにテキスト段落を追加。`fontSize`: 1/100ポイント単位（例: 1800 = 18pt）。`OK:<paraIndex>` を返す。 |
| `updateShapeStroke(slideIdx, shapeIdx, r, g, b, widthEmu?, dash?)` | `string` | ストローク設定。color -1 = 削除。`dash`: `dash`/`dot` 等。 |

**テキスト編集メソッド:**

| メソッド | 返り値 | 説明 |
|----------|--------|------|
| `addParagraph(slideIdx, shapeIdx, text, align?)` | `string` | 段落追加。`align`: `l`/`ctr`/`r`/`just`/`""`。`OK:<paraIndex>` を返す。 |
| `deleteParagraph(slideIdx, shapeIdx, paraIdx)` | `string` | 段落削除。`OK` を返す。 |
| `addRun(slideIdx, shapeIdx, paraIdx, text)` | `string` | テキストラン追加。`OK:<runIndex>` を返す。 |
| `deleteRun(slideIdx, shapeIdx, paraIdx, runIdx)` | `string` | テキストラン削除。`OK` を返す。 |
| `updateTextRunStyle(slideIdx, shapeIdx, paraIdx, runIdx, bold?, italic?)` | `string` | 太字/斜体 (1=有効, 0=無効, -1=変更なし)。再描画SVGを返す。 |
| `updateTextRunFontSize(slideIdx, shapeIdx, paraIdx, runIdx, fontSize)` | `string` | フォントサイズ (1/100pt単位、1800=18pt、0=継承)。再描画SVGを返す。 |
| `updateTextRunColor(slideIdx, shapeIdx, paraIdx, runIdx, r, g, b)` | `string` | テキスト色 (0-255、r=-1で継承)。再描画SVGを返す。 |
| `updateTextRunFont(slideIdx, shapeIdx, paraIdx, runIdx, fontFace?, eaFont?, csFont?)` | `string` | フォントファミリ (""=変更なし)。再描画SVGを返す。 |
| `updateParagraphAlign(slideIdx, shapeIdx, paraIdx, align)` | `string` | 段落配置変更。再描画SVGを返す。 |
| `updateTextRunDecoration(slideIdx, shapeIdx, paraIdx, runIdx, underline?, strike?, baseline?)` | `string` | 下線/取消線/上付き・下付き。再描画SVGを返す。 |

`update*` メソッドはキャッシュされた SlideData を直接更新し、エクスポート用にスライドを変更済みとしてマークし、再描画されたシェイプSVGを返します。使用パターンは [`docs/editing-guide.md`](docs/editing-guide.md) を参照。

**スライド管理:**

| メソッド | 戻り値 | 説明 |
|--------|---------|------|
| `addSlide(afterIdx?, sourceSlideIdx?)` | `Promise<{ slideCount, insertedIdx }>` | ブランクスライドを追加。`afterIdx`: この位置の後に挿入（-1=先頭、省略=末尾）。`sourceSlideIdx`: レイアウトのコピー元（デフォルト: 最後のスライド）。 |
| `deleteSlide(slideIdx)` | `Promise<{ slideCount }>` | スライドを削除（最低1枚は残す必要あり）。 |
| `reorderSlides(newOrder)` | `Promise<{ slideCount }>` | スライド順序を変更。`newOrder[i]` = 新しい位置 `i` に置く旧インデックス。有効な順列が必要。 |

スライド管理メソッドは `presentation.xml`・`.rels`・`[Content_Types].xml` を自動更新します。変更は `exportPptx()` に反映されます。

**画像操作:**

| メソッド | 戻り値 | 説明 |
|--------|---------|------|
| `addImage(slideIdx, imageData, mimeType, x, y, cx, cy)` | `string` | 画像シェイプを追加。メディア/rels/Content-Types を自動管理。`OK:<shapeIdx>` を返す。 |
| `replaceImage(slideIdx, shapeIdx, imageData, mimeType)` | `string` | 既存画像シェイプの画像を差し替え。再レンダリング SVG を返す。 |
| `deleteImage(slideIdx, shapeIdx)` | `string` | 画像シェイプを削除し、孤立メディアをクリーンアップ。`OK` を返す。 |

対応 MIME タイプ: `image/png`, `image/jpeg`, `image/gif`, `image/bmp`, `image/tiff`, `image/svg+xml`, `image/x-emf`, `image/x-wmf`。

**Undo / Redo（編集履歴）:**

| メソッド | 戻り値 | 説明 |
|--------|---------|------|
| `undo()` | `string` | 直近の編集（またはバッチ）を取り消す。JSON `{ slides, slideCount }`、または `ERROR:nothing to undo`。 |
| `redo()` | `string` | 直近に取り消した編集をやり直す。JSON `{ slides, slideCount }`、または `ERROR:nothing to redo`。 |
| `canUndo()` / `canRedo()` | `boolean` | undo / redo 可能かどうか。 |
| `beginBatch()` / `endBatch()` | `void` | 複数編集を 1 つの undo 単位にまとめる（ネスト可）。 |
| `clearHistory()` | `void` | 履歴を全消去（`loadPptx` 時にも自動クリア）。 |

すべてのミューテーション編集メソッドが自動でチェックポイントを記録する。深さは `new PptxRenderer({ maxHistory: 50 })` で設定。詳細は [docs/editing-guide.md](docs/editing-guide.md#undo--redo)。

**インライン文字編集:**

| メソッド | 戻り値 | 説明 |
|--------|---------|------|
| `getTextLayout(slideIdx, shapeIdx)` | `string` | テキスト幾何の JSON（EMU）: box + 行 → run ボックス → 文字ボックス。キャレット/選択描画用。 |
| `hitTestText(slideIdx, shapeIdx, xEmu, yEmu)` | `string` | クリック座標（EMU）→ JSON `{ paraIdx, runIdx, charOffset, paraOffset }`。 |
| `replaceTextRange(slideIdx, shapeIdx, startPara, startChar, endPara, endChar, newText)` | `string` | テキスト範囲を置換（段落レベルオフセット）。境界 run の書式を保持。`\n` は段落分割。undo 可能。 |

ダブルクリックで直接タイプする `contentEditable` オーバーレイ向け。詳細は [docs/editing-guide.md](docs/editing-guide.md#inline-text-editing)。

**Z-order（重なり順）:**

| メソッド | 戻り値 | 説明 |
|--------|---------|------|
| `bringToFront(slideIdx, shapeIdx)` / `sendToBack(...)` | `string` | シェイプを最前面 / 最背面へ。`OK:<newShapeIdx>` を返す。 |
| `bringForward(slideIdx, shapeIdx)` / `sendBackward(...)` | `string` | シェイプを1つ前面 / 背面へ（端では no-op）。`OK:<newShapeIdx>` を返す。 |

z-order はシェイプ配列順（末尾＝最前面）。4つとも undo 可能。

**コピー / ペースト（スライド跨ぎ）:**

| メソッド | 戻り値 | 説明 |
|--------|---------|------|
| `getShapeSpec(slideIdx, shapeIdx)` | `string` | シェイプを移植可能な JSON スペックにコピー（画像は base64 で内包）。 |
| `insertShapeSpec(slideIdx, spec, dxEmu?, dyEmu?)` | `string` | スペックをスライドに貼り付け（メディアを新 rId に再リンク）。`OK:<index>` を返す。undo 可能。 |

別スライド/別プレゼンテーションへの貼り付けに対応。詳細は [docs/editing-guide.md](docs/editing-guide.md#copy--paste-cross-slide)。

**テーブル編集:**

| メソッド | 戻り値 | 説明 |
|--------|---------|------|
| `updateTableCellText(slideIdx, shapeIdx, row, col, text)` | `string` | テーブルセルのテキストを設定。再描画 SVG を返す。 |
| `addTableRow(slideIdx, shapeIdx, afterRow?)` / `deleteTableRow(slideIdx, shapeIdx, row)` | `string` | 行の追加 / 削除。 |
| `addTableColumn(slideIdx, shapeIdx, afterCol?, widthEmu?)` / `deleteTableColumn(slideIdx, shapeIdx, col)` | `string` | 列の追加 / 削除。 |

すべて undo 可能。結合セルは行・列の追加・削除に合わせて伸縮・移動する。詳細は [docs/editing-guide.md](docs/editing-guide.md#table-editing)。

**ノート・コメント:**

| メソッド | 戻り値 | 説明 |
|--------|---------|------|
| `getSlideNotes(idx)` | `string[]` | スピーカーノートを段落文字列の配列で取得。 |
| `getSlideComments(idx)` | `SlideComment[]` | コメント一覧（テキスト・著者ID・日時・位置）。 |
| `getCommentAuthors()` | `CommentAuthor[]` | コメント著者一覧（ID・名前・イニシャル）。 |

ノートとコメントは round-trip エクスポート時に自動的に保持されます。

**単位変換ヘルパー:**

```ts
import { pxToEmu, emuToPx, ptToHundredths, hundredthsToPt, degreesToOoxml, ooxmlToDegrees } from 'pptx-svg';

pxToEmu(100)          // 952500 EMU
emuToPx(914400)       // 96 px
ptToHundredths(18)    // 1800
hundredthsToPt(1800)  // 18
degreesToOoxml(90)    // 5400000
ooxmlToDegrees(5400000) // 90
```

**SVG DOM ヘルパー:**

```ts
import { findShapeElement, getShapeTransform, getAllShapes, getSlideScale } from 'pptx-svg';

const shapes = getAllShapes(svgElement);           // 全シェイプ <g> 要素
const g = findShapeElement(svgElement, 0);         // インデックスでシェイプ取得
const transform = getShapeTransform(g);            // { x, y, cx, cy, rot } EMU単位
const scale = getSlideScale(svgElement);           // SVGピクセルあたりのEMU
```

## 対応機能

### 完全対応

- **シェイプ**: AutoShape (rect/ellipse/roundRect/line/ECMA-376 全187種のプリセット), カスタムジオメトリ (`a:custGeom`), コネクタ (直線/折れ線/曲線)
- **テキスト**: 段落, ラン, バレット (文字/自動/画像), フォント (Latin/EA/CS/Symbol), 太字/斜体/下線/取消線, 上付き/下付き, 文字間隔, カーニング, 大文字化, ハイパーリンク, タブ, RTL, 均等割り付け (word-spacing 分配)
- **テキストボディ**: 縦方向整列, 余白, 自動調整, フォントスケール, 回転, 縦書き, 多段組, テキストワープ (prstTxWarp)
- **塗りつぶし**: 単色, グラデーション (線形/放射 + ストップ), パターン (48プリセット), 画像フィル (stretch/tile/crop)
- **線/ストローク**: 破線11種, 矢印5種, 線端/結合, 複合線, グラデーション/パターンストローク
- **エフェクト**: 外部シャドウ, 内部シャドウ, プリセットシャドウ, グロー, ソフトエッジ, リフレクション, ブラー, フィルオーバーレイ (全て SVG フィルタ)
- **画像**: PNG/JPEG/GIF/SVG, クロップ, アルファ, 明るさ/コントラスト, デュオトーン, カラーチェンジ
- **テーブル**: セル結合, ボーダー (対角線含む), マージン, アンカー, テーブルスタイル, 条件書式
- **チャート**: 棒 (集合/積み上げ/100%積み上げ)/折れ線/円/ドーナツ/散布/面/レーダー/バブル/株価/等高線/ofPie (13種) + ウォーターフォール/ツリーマップ/サンバースト/ヒストグラム/箱ひげ図/ファネル (Office 2016+ cx:chart 6種), データラベル, トレンドライン, エラーバー, 複合チャート
- **グループシェイプ**: 再帰ネスト + 座標変換
- **アクセシビリティ**: シェイプの代替テキスト (`descr`/`title`) を SVG の `<title>` として出力、シェイプの id・名前をエクスポートで保持
- **テーマ**: 12テーマカラー, フォントスキーム, 全カラー修飾子
- **マスター/レイアウト継承**: プレースホルダ継承, `p:clrMapOvr`
- **背景**: 単色, グラデーション, 画像, パターン
- **3D**: Round-trip 用データ保持 (ベベル, 押し出し, 輪郭, マテリアル, カメラ, ライティング)
- **プレースホルダ自動内容**: スライド番号, 日付, フッター
- **スピーカーノート**: `getSlideNotes()` で取得可能、round-trip エクスポートで保持
- **コメント**: `getSlideComments()` / `getCommentAuthors()` で取得可能、round-trip エクスポートで保持
- **SmartArt**: `mc:AlternateContent` のフォールバックシェイプで描画、`mc:Choice` (DiagramML) は round-trip 保持
- **OLE / 埋め込みオブジェクト**: `p:oleObj` のフォールバック画像で描画、原 XML は round-trip 保持
- **メディア** (動画/音声): ポスターフレーム画像で描画、原 XML は round-trip 保持
- **EMF / WMF 画像**: 内蔵コンバータで SVG に変換（EMF+ を含む）
- **数式** (OMML `m:oMath`): 分数・根号・積分・行列・アクセント・大型演算子の SVG レンダリング、原 XML は round-trip 保持

### 制限付き対応
- **TIFF 画像** — バイナリ round-trip 保持、一部ブラウザで `<img>` 非対応
- **埋め込みフォント** — バイナリ round-trip 保持、描画はシステムフォントフォールバック

### データ保持（描画なし）

- **アニメーション** (`p:timing`) — round-trip エクスポートで保持、静的レンダリングのみ
- **トランジション** (`p:transition`) — round-trip エクスポートで保持、静的レンダリングのみ
- **非表示スライド** — `isSlideHidden()` API で検出可能、`show="0"` は round-trip エクスポートで保持

### スコープ外

- **マクロ / VBA** — セキュリティ上の理由で非対応

## SVG 出力フォーマット

生成される SVG には `data-ooxml-*` 属性が埋め込まれ、OOXML メタデータを保持します。属性の完全なリファレンスは [`docs/svg-specification.md`](docs/svg-specification.md) を参照してください。

## アーキテクチャ

```
[ブラウザ / Node.js 22+]
  PptxRenderer (TypeScript)
    ├── ZIP 解凍 (DecompressionStream)
    ├── ZIP 構築 (CompressionStream + CRC-32)
    └── FFI ─── WebAssembly GC (MoonBit)
                  ├── XML パーサー
                  ├── OOXML パーサー (型定義, テーマ, テキスト, シェイプ, チャート)
                  ├── SVG レンダラー (シェイプ, テキスト, フィル, ジオメトリ, チャート)
                  ├── SVG パーサー (data-ooxml-* → SlideData)
                  └── OOXML シリアライザー (SlideData → XML)
```

## 開発

### 前提条件

- [MoonBit ツールチェイン](https://moonbitlang.com/download/)
- Node.js 22+

### ビルド

```bash
npm run build          # Wasm + TypeScript + wasm を dist/ にコピー
```

### テスト

```bash
npm test               # 全テスト (MoonBit ユニット + Node.js 統合)
npm run test:moon      # MoonBit ユニットテストのみ
npm run test:node      # Node.js 統合テストのみ
```

### ブラウザテスト

```bash
python3 -m http.server 8765 --directory .
# http://localhost:8765/web/index.html を開く
```

## リリース

バージョンタグを push すると GitHub Actions が [trusted publishing](https://docs.npmjs.com/trusted-publishers/)（OIDC、npm トークン不要）で npm にリリースをステージングします:

```bash
# package.json のバージョンを更新後:
git tag v0.1.0
git push origin v0.1.0
```

Trusted publisher は stage のみ許可しているため、workflow は `npm stage publish` を実行し、メンテナが 2FA で承認するまで公開されません。承認は npmjs.com（パッケージ → **Staged Packages** → Approve）または `npm stage approve <stage-id>` で行います。詳細は [staged publishing](https://docs.npmjs.com/staged-publishing/) を参照。

## コントリビュート

1. リポジトリをフォーク
2. フィーチャーブランチを作成
3. 既存のコードスタイルに従って変更
4. `src/*/..._test.mbt` に MoonBit ユニットテスト、または `test_fixtures/` に統合テストを追加
5. `npm run build && npm test` で検証
6. プルリクエストを提出

## ライセンス

[MIT](LICENSE)
