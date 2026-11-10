# jp-consulting-pptx

**A Claude skill that builds Japanese consulting-style PowerPoint decks that don't read as AI-generated.**
日本語のコンサル風パワポを、AI臭さなしで作る Claude 用スキルです。

![sample](docs/sample-grid.jpg)

## What it does / 何をするか

| Layer | What it fixes | Where |
|---|---|---|
| 文体 Writing | です・ます混在、ぼかし表現、空疎語、翻訳調、無生物主語。アクションタイトルと要素別の文末ルール、NG→OK カタログ約40項目 | `references/writing-style.md` |
| 配置 Layout | 固定ゾーン（タイトル／リード／本文／出所）、内容→パターンの選び方、「AIっぽい配置」の回避 | `references/layout-and-patterns.md`, `scripts/jp_deck_lib.js` |
| 仕上げ Polish | 配色・書体・余白。pptxgenjs が空のままにする東アジアフォント（PowerPoint では「游ゴシック Light」になる）、言語タグ、禁則処理を固定 | `references/beautify.md`, `scripts/postprocess_jp.py` |
| 検査 Lint | 約30規則の自動チェック（AI臭い表現、表記、はみ出し、重なり、余白、タイトル位置ずれ） | `scripts/lint_jp_deck.py` |

Why a catalogue *and* a linter: banning words alone makes a model swap in synonyms. The guide explains the causes (missing specifics, hedging, explanatory register, translationese), gives rewrite pairs, and the linter enforces what can be checked mechanically.

## Install / インストール

Requirements: Node.js 18+ and Python 3.9+. Optional: LibreOffice + Poppler (`pdftoppm`) to render slides to images for visual QA.

### Claude Code

```bash
# personal skill (all projects)
git clone https://github.com/Brian-LEE0/jp-consulting-pptx.git ~/.claude/skills/jp-consulting-pptx
cd ~/.claude/skills/jp-consulting-pptx
npm install && pip install -r requirements.txt
```

Project-only: clone into `<your-project>/.claude/skills/jp-consulting-pptx` instead. On Windows the personal folder is `%USERPROFILE%\.claude\skills\`. The folder name must be `jp-consulting-pptx`. Restart Claude Code after installing.

### claude.ai / Claude Desktop

1. Settings → Capabilities → turn on **Code execution and file creation**.
2. Settings → Capabilities → Skills (or Customize → Skills) → **Upload skill**.
3. Upload `jp-consulting-pptx.skill` from the [Releases](../../releases) page, or a zip whose **root is the `jp-consulting-pptx` folder** (`zip -r jp-consulting-pptx.zip jp-consulting-pptx`).

Do not use GitHub's "Download ZIP" button: it wraps the files in `jp-consulting-pptx-main/`, which the uploader does not accept as the skill folder. The UI wording may change; see Anthropic's Skills help article for the current flow.

This skill is designed to run next to Anthropic's `pptx` skill (built in on claude.ai). Its own scripts only need `pptxgenjs` and `python-pptx`.

## Usage / 使い方

Just ask in Japanese (or Korean/English):

- 「この内容で、日本語のコンサル風パワポを作って。アクションタイトルで、AIっぽくない文体で」
- 「この日本語スライドをAI臭くないように直して」
- 한국어 초안을 일본어 컨설팅 스타일 PPT로 만들어 줘

Use the pieces on their own:

```bash
node scripts/sample_deck.js out.pptx          # 8-slide reference deck (dummy data)
python3 scripts/lint_jp_deck.py deck.pptx     # exit 1 on any ERROR; --strict also fails on WARN
python3 scripts/lint_jp_deck.py deck.pptx --json --ignore REGISTER
```

Build your own deck with the helper library:

```js
const { createDeck } = require("./scripts/jp_deck_lib.js");
const d = createDeck({ font: "biz-ud", palette: "ink" });   // fonts: biz-ud | yu-gothic | meiryo | noto-sans-jp
const s = d.content({ title: "依存関係の可視化から着手し、解析工数を約40%削減する", lead: "現行プログラム約3,200本の試算" });
d.takeaway(s, "解析の優先順位は、複雑度の高い上位10%から付ける");
await d.finish("out.pptx");   // writes the file, then fixes theme fonts / language / kinsoku
```

## Customize / カスタマイズ

- Fonts and palettes: `FONTS` and `PALETTES` at the top of `scripts/jp_deck_lib.js`. Use fonts installed on the readers' PCs (default: BIZ UDPゴシック).
- Phrase catalogue: `AI_PHRASES` in `scripts/lint_jp_deck.py`, mirrored in `references/writing-style.md` §3. Pull requests with real-world phrases that read as "AI-written" are very welcome.
- Sizes follow the "read-it-as-a-document" convention (title 24pt, body 14pt, notes 10pt). Raise body to 18pt+ for projected decks.

## Known limits

- The linter cannot judge whether a title is a good claim; read the titles in order.
- LibreOffice renders a thin gap between Latin text and Japanese; PowerPoint does not.
- Text-fit is estimated with conservative character widths; leave ~10% slack in boxes.
- All numbers in the sample deck are dummy data.

## License

MIT
