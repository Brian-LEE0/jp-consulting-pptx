#!/usr/bin/env python3
"""Lint a Japanese .pptx for AI-smell text, notation errors and layout defects.

Usage: lint_jp_deck.py deck.pptx [--strict] [--json] [--ignore RULE ...]
Exit code 1 if any ERROR (or any WARN with --strict). Rule ids are printed in brackets.
The phrase catalogue mirrors references/writing-style.md section 3 (items marked with a star).
"""
import argparse, json, math, re, sys, zipfile
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE, PP_PLACEHOLDER
from pptx.enum.text import PP_ALIGN

EMU = 914400.0
A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
CJK = re.compile(r"[\u3040-\u30ff\u3400-\u9fff]")

# (rule, regex, min_count_per_slide, severity, message)
AI_PHRASES = [
    ("AI-HEDGE", r"と言えるでしょう|と言えます|と言える|と考えられ(?:ます|る)|と思われ(?:ます|る)|ではないでしょうか", 1, "WARN", "ぼかし表現。断定するか『仮説：〜』と明示する"),
    ("AI-CAN", r"ことができ(?:ます|る)|が可能(?:です|だ|となる)", 1, "WARN", "『〜できる』または動詞の言い切りへ。根拠を添える"),
    ("AI-IMPORTANT", r"が重要(?:です|だ|である)|が求められ(?:ます|る)|が不可欠|ことが大切", 1, "WARN", "何を・誰が・いつまでにへ書き換える"),
    ("AI-VAGUE", r"さまざまな|様々な|多様な|幅広い|多岐にわたる|あらゆる", 1, "WARN", "数・種類・名前で具体化する（例：5部門）"),
    ("AI-ADVERB", r"適切に|効果的に|効率的に|最大限|最適な|包括的|総合的|抜本的|戦略的|持続可能な|シームレス|シナジー", 1, "WARN", "基準や数値を足す。足せないなら削除"),
    ("AI-DEGREE", r"大幅に|著しく|飛躍的|劇的|格段に|着実に", 1, "WARN", "数値で書く（約30%減、前年比+12pt）"),
    ("AI-BUZZ", r"革新的|画期的|最先端|次世代|ゲームチェンジャー", 1, "WARN", "何がどう新しいかを事実で書く"),
    ("AI-STIFF", r"において|に際して|を通じて|を踏まえ|の観点から", 2, "WARN", "硬い接続の反復。助詞・動詞で短く"),
    ("AI-CHAIN", r"することで.{0,20}?(?:実現|可能|達成)|を可能にし", 1, "WARN", "手段→成果の連鎖は1段まで"),
    ("AI-NOTONLY", r"だけでなく.{0,20}?も|単なる.{0,12}?ではなく|のみならず", 1, "WARN", "対比は数値で示す"),
    ("AI-PASSIVE", r"(?:実現|提供|促進|加速|強化|向上|推進|最適化|効率化)(?:され|さ)(?:ます|る|れる)", 1, "WARN", "無生物主語の受身。主語を人・組織に戻す"),
    ("AI-LITERAL", r"に焦点を当て|に対処し|を活用し(?:て|、)|重要な役割を果た", 1, "WARN", "直訳調。重点を置く／解決する／使う／主導する"),
    ("AI-META", r"本資料では|以下の(?:通り|とおり)|次の(?:通り|とおり)|ご覧ください|まとめると", 1, "WARN", "メタ表現。内容そのものを書く"),
    ("AI-CONJ", r"^(?:また|さらに|加えて|そのため|したがって)[、,]", 1, "WARN", "接続詞は削り、見出し構造で論理を示す"),
]
VAGUE_END = re.compile(r"(検討|確認|対応|実施|推進|強化|向上|最適化|効率化)$")
TOPIC_TITLE_END = re.compile(r"(について|の件|概要|まとめ|一覧|とは|の紹介|のご紹介)$")
POLITE_END = re.compile(r"(です|ます|ました|ません|でした|でしょう|ください|ましょう)[。]?$")
FULLWIDTH_ALNUM = re.compile(r"[\uff10-\uff19\uff21-\uff3a\uff41-\uff5a]")
HALFWIDTH_KANA = re.compile(r"[\uff61-\uff9f]")
EMOJI = re.compile("[\U0001F000-\U0001FAFF\u2705\u274C\u2728\u26A0\u2B50\u2714\u2716]")
NUM_CLAIM = re.compile(r"\d[\d,\.]*\s?(?:%|％|億|万|兆|円|ドル|倍|pt|ポイント|件|本|名|人|社)")
LONG_NUM = re.compile(r"(?<![\d,\.\-/:A-Za-z])\d{5,}(?![\d,])")
SOURCE_START = re.compile(r"^\s*(?:出所|出典|注|Source|Note|※)")


def em_width(s):
    w = 0.0
    for ch in s:
        c = ord(ch)
        if c == 0x20: w += 0.3
        elif c < 0x80: w += 0.55 if ch.isalnum() else 0.5
        elif 0xFF61 <= c <= 0xFF9F: w += 0.5
        else: w += 1.0
    return w


class Findings:
    def __init__(self, ignore):
        self.items, self.ignore = [], set(ignore or [])

    def add(self, slide, sev, rule, msg):
        if rule in self.ignore: return
        self.items.append({"slide": slide, "severity": sev, "rule": rule, "message": msg})


def walk(shapes):
    for sh in shapes:
        if sh.shape_type == MSO_SHAPE_TYPE.GROUP:
            yield from walk(sh.shapes)
        else:
            yield sh


def box(sh):
    return (sh.left / EMU, sh.top / EMU, (sh.left + sh.width) / EMU, (sh.top + sh.height) / EMU)


def layout_ph_size(slide, sh):
    try:
        idx = sh.placeholder_format.idx
        for ph in slide.slide_layout.placeholders:
            if ph.placeholder_format.idx == idx:
                v = ph._element.xpath(".//a:lvl1pPr/a:defRPr/@sz") or ph._element.xpath(".//a:rPr/@sz")
                if v: return int(v[0]) / 100.0
    except Exception:
        pass
    return None


def para_size(slide, sh, p):
    sizes = [r.font.size.pt for r in p.runs if r.font.size]
    if sizes: return max(sizes)
    if sh.is_placeholder: return layout_ph_size(slide, sh)
    return None


def is_title(sh):
    try:
        return sh.is_placeholder and sh.placeholder_format.type in (PP_PLACEHOLDER.TITLE, PP_PLACEHOLDER.CENTER_TITLE)
    except Exception:
        return False


def is_visible_block(sh):
    """A shape whose edges the reader can see: chart, table, picture, or a filled / outlined autoshape."""
    try:
        if getattr(sh, "has_chart", False) and sh.has_chart: return True
        if getattr(sh, "has_table", False) and sh.has_table: return True
        if sh.shape_type == MSO_SHAPE_TYPE.PICTURE: return True
        if sh.is_placeholder: return False
        from pptx.enum.dml import MSO_FILL
        if sh.fill.type == MSO_FILL.SOLID: return True
        if sh.line.fill.type == MSO_FILL.SOLID and sh.height > 9144 and sh.width > 9144: return True
    except Exception:
        pass
    return False


def ending_kind(t):
    t = t.rstrip()
    if t.endswith("。"): return "period"
    if re.search(r"(する|できる|なる|ある|いる|れる|せる|める|げる|ける|べき|ない|必要|占める|超える|[うくすつぬむぶぐる])$", t): return "verb"
    return "noun"


def lint(path, ignore=None):
    prs = Presentation(path)
    F = Findings(ignore)
    SW, SH = prs.slide_width / EMU, prs.slide_height / EMU
    title_pos, sigs = [], []

    for n, slide in enumerate(prs.slides, 1):
        lname = (slide.slide_layout.name or "").upper()
        special = any(k in lname for k in ("COVER", "SECTION", "表紙", "扉"))
        shapes = list(walk(slide.shapes))
        all_text, bullets_by_frame, has_number_claim, has_source = [], [], False, False
        slide_text_blob = ""

        for sh in shapes:
            if not (sh.has_text_frame and sh.text_frame.text.strip()):
                continue
            title = is_title(sh)
            name = (sh.name or "").lower()
            tf = sh.text_frame
            paras = [p for p in tf.paragraphs if p.text.strip()]
            for p in paras:
                t = p.text.replace("\x0b", "")
                slide_text_blob += t + "\n"
                note_like = bool(SOURCE_START.match(t)) or name in ("source", "unit")
                if SOURCE_START.match(t): has_source = True
                if NUM_CLAIM.search(t) and not note_like: has_number_claim = True
                # notation
                if FULLWIDTH_ALNUM.search(t): F.add(n, "ERROR", "WIDTH-CHAR", f"全角英数字を半角へ: 「{t[:30]}」")
                if HALFWIDTH_KANA.search(t): F.add(n, "ERROR", "WIDTH-CHAR", f"半角カナを全角へ: 「{t[:30]}」")
                if EMOJI.search(t): F.add(n, "ERROR", "EMOJI", f"絵文字・装飾記号は使わない: 「{t[:30]}」")
                if "％" in t: F.add(n, "WARN", "PCT-WIDTH", f"％は半角%へ: 「{t[:30]}」")
                if "..." in t: F.add(n, "WARN", "ELLIPSIS", "ASCIIの「...」は使わない（必要なら「…」）")
                if re.search(r"\d\s?~\s?\d", t): F.add(n, "WARN", "RANGE-TILDE", "範囲は「〜」または「–」で書く")
                if re.search(r"[!！]", t) and not special: F.add(n, "WARN", "EXCLAIM", "感嘆符は使わない")
                if re.search(r"[\u3040-\u9fff][，．]|[，．][\u3040-\u9fff]", t): F.add(n, "WARN", "PUNCT-MIX", "読点・句点は「、」「。」に統一")
                if LONG_NUM.search(t) and not note_like: F.add(n, "WARN", "NUM-COMMA", f"5桁以上は桁区切りのカンマを付ける: 「{LONG_NUM.search(t).group(0)}」")
                if special or note_like: continue
                if POLITE_END.search(t): F.add(n, "WARN", "REGISTER", f"です・ます調は使わない（常体・体言止めへ）: 「{t[:30]}」")
                if VAGUE_END.search(t.rstrip("。")) and not re.search(r"\d", t) and not title:
                    F.add(n, "WARN", "VAGUE-END", f"動作名詞止めで対象・数値がない: 「{t[:30]}」")

            # title rules
            if title and not special:
                tt = tf.text.replace("\x0b", "\n")
                flat = tt.replace("\n", "")
                if flat.endswith("。"): F.add(n, "WARN", "TITLE-PERIOD", "タイトルに句点を付けない")
                if TOPIC_TITLE_END.search(flat) or em_width(flat) < 10:
                    F.add(n, "WARN", "TITLE-TOPIC", f"ラベル型タイトル。結論を言い切る形へ: 「{flat}」")
                size = para_size(slide, sh, tf.paragraphs[0]) or 24
                cap = (sh.width / EMU * 72 - (tf.margin_left + tf.margin_right) / 12700.0) / size
                lines = tt.split("\n")
                total_lines = sum(max(1, math.ceil(em_width(l) / cap)) for l in lines)
                if total_lines > 2: F.add(n, "ERROR", "TITLE-LEN", f"タイトルが{total_lines}行（最大2行）: 「{flat[:30]}…」")
                if len(lines) == 1 and total_lines == 2:
                    last = em_width(flat) - cap * 1
                    if last < cap * 0.25: F.add(n, "WARN", "TITLE-ORPHAN", f"タイトル2行目が短い孤立行（約{last:.0f}字）: 「{flat}」")
                title_pos.append((n, round(box(sh)[0], 2), round(box(sh)[1], 2), round(sh.width / EMU, 2), round(sh.height / EMU, 2)))

            # bullet frame stats
            if not title and not special and name not in ("source", "unit"):
                bl = [p for p in paras if p._p.xpath("./a:pPr/a:buChar")]
                lvl0 = [p for p in bl if (p.level or 0) == 0]
                if lvl0:
                    bullets_by_frame.append((sh, lvl0))

        # phrase catalogue (per slide text, excluding notes/sources)
        body_text = "\n".join(l for l in slide_text_blob.split("\n") if l and not SOURCE_START.match(l))
        if not special:
            for rule, rx, minc, sev, msg in AI_PHRASES:
                ms = re.findall(rx, body_text, flags=re.M)
                if len(ms) >= minc:
                    hit = re.search(rx, body_text, flags=re.M).group(0)
                    F.add(n, sev, rule, f"「{hit}」{'が' + str(len(ms)) + '回' if minc > 1 else ''} → {msg}")

        # bullet consistency
        for sh, lvl0 in bullets_by_frame:
            texts = [p.text.strip() for p in lvl0]
            if len(texts) > 6: F.add(n, "WARN", "MANY-BULLETS", f"1ブロックの箇条書きが{len(texts)}行。図・表へ変える（{sh.name}）")
            per = [t.endswith("。") for t in texts]
            if any(per) and not all(per): F.add(n, "WARN", "BULLET-PERIOD", f"句点の有無が混在（{sh.name}）")
            if len(texts) >= 3:
                kinds = {ending_kind(t) for t in texts} - {"period"}
                if len(kinds) > 1: F.add(n, "INFO", "BULLET-ENDING", f"文末の型が混在（体言止め／動詞）: {sh.name}")

        if not special and has_number_claim and not has_source:
            F.add(n, "WARN", "NO-SOURCE", "数値を含む主張があるが「出所：」「注：」がない")

        # fonts & size & overflow & alignment
        for sh in shapes:
            if not (sh.has_text_frame and sh.text_frame.text.strip()): continue
            name = (sh.name or "").lower()
            tf = sh.text_frame
            note_like = name in ("source", "unit")
            for p in tf.paragraphs:
                if not p.text.strip(): continue
                sz = para_size(slide, sh, p)
                if sz is not None:
                    if sz < 9: F.add(n, "ERROR", "FONT-SIZE", f"{sz:g}pt は小さすぎる（{sh.name}）")
                    elif sz < 10 and note_like: F.add(n, "WARN", "FONT-SIZE", f"注記は10pt以上（{sh.name}）")
                    elif sz < 12 and not note_like and not name.startswith(("takeaway-label", "kpi-label", "step-out")) and not is_title(sh):
                        if sz < 10: F.add(n, "WARN", "FONT-SIZE", f"本文は12pt以上（{sh.name}: {sz:g}pt）")
                if p.alignment == PP_ALIGN.CENTER and sz and em_width(p.text) * sz > 0.6 * (sh.width / 12700.0) and not is_title(sh) and not special:
                    F.add(n, "WARN", "CENTERED", f"長めの本文が中央揃え（{sh.name}）")
            # overflow estimate (skip chevron heads: their text area is narrower than the box)
            if re.match(r"^step-\d+$", name) or special: continue
            width_pt = sh.width / 12700.0 - (tf.margin_left + tf.margin_right) / 12700.0
            height_pt = sh.height / 12700.0 - (tf.margin_top + tf.margin_bottom) / 12700.0
            total, ok = 0.0, True
            for p in tf.paragraphs:
                sz = para_size(slide, sh, p)
                if sz is None: ok = False; break
                indent = 16 if p._p.xpath("./a:pPr/a:buChar") else 0
                lines = 0
                for seg in p.text.replace("\x0b", "\n").split("\n"):
                    lines += max(1, math.ceil(em_width(seg) * sz / max(1.0, width_pt - indent)))
                ls = p.line_spacing if isinstance(p.line_spacing, float) else 1.15
                total += lines * sz * 1.2 * ls + (p.space_after.pt if p.space_after else 0)
            if ok and total > height_pt * 1.03 and height_pt > 0:
                F.add(n, "ERROR", "OVERFLOW", f"文字がはみ出す見込み（推定{total:.0f}pt > 枠{height_pt:.0f}pt）: {sh.name}")

        # geometry
        blocks = []
        for sh in shapes:
            try:
                x0, y0, x1, y1 = box(sh)
            except Exception:
                continue
            has_t = sh.has_text_frame and bool(sh.text_frame.text.strip())
            kind = "chart" if getattr(sh, "has_chart", False) and sh.has_chart else "table" if getattr(sh, "has_table", False) and sh.has_table else "pic" if sh.shape_type == MSO_SHAPE_TYPE.PICTURE else None
            if x0 < -0.01 or y0 < -0.01 or x1 > SW + 0.01 or y1 > SH + 0.01:
                F.add(n, "ERROR", "OFF-SLIDE", f"スライド外にはみ出す: {sh.name}")
            if not special and (has_t or kind) and (x0 < 0.5 or x1 > SW - 0.5) and (x1 - x0) < SW * 0.9:
                F.add(n, "WARN", "MARGIN", f"左右余白0.5in未満: {sh.name}（{x0:.2f}〜{x1:.2f}in）")
            blocks.append((sh, (x0, y0, x1, y1), has_t or bool(kind), is_visible_block(sh)))
        if not special:
            for i in range(len(blocks)):
                for j in range(i + 1, len(blocks)):
                    (a, ra, ta, va), (b, rb, tb, vb) = blocks[i], blocks[j]
                    if re.match(r"^step-\d+$", a.name or "") and re.match(r"^step-\d+$", b.name or ""): continue  # chevrons overlap by design
                    ix = min(ra[2], rb[2]) - max(ra[0], rb[0]); iy = min(ra[3], rb[3]) - max(ra[1], rb[1])
                    area_a = (ra[2] - ra[0]) * (ra[3] - ra[1]); area_b = (rb[2] - rb[0]) * (rb[3] - rb[1])
                    if ta and tb and ix > 0 and iy > 0 and ix * iy > 0.03 and ix * iy > 0.03 * min(area_a, area_b):
                        F.add(n, "ERROR", "OVERLAP", f"重なり: {a.name} × {b.name}")
                    elif va and vb and ix > 0.3 and area_a > 1.5 and area_b > 1.5:
                        gap = max(rb[1] - ra[3], ra[1] - rb[3])
                        if 0.001 < gap < 0.15:
                            F.add(n, "WARN", "TIGHT-GAP", f"ブロック間が{gap:.2f}in（0.3in以上を推奨）: {a.name} / {b.name}")
        kinds = sorted({("chart" if getattr(s, "has_chart", False) and s.has_chart else "table" if getattr(s, "has_table", False) and s.has_table else (s.name or "").split("-")[0]) for s in shapes if not is_title(s)})
        sigs.append((n, special, tuple(kinds)))
        if not special and not any(k in ("chart", "table", "col", "step", "kpi", "takeaway", "row") for k in kinds) and len([1 for s in shapes if s.has_text_frame]) > 3:
            F.add(n, "INFO", "TEXT-ONLY", "文字中心のスライド。図・表・カラムでの構造化を検討")

    # deck-level
    if title_pos:
        base = title_pos[0]
        for (n, x, y, w, h) in title_pos[1:]:
            if abs(x - base[1]) > 0.02 or abs(y - base[2]) > 0.02 or abs(w - base[3]) > 0.02 or abs(h - base[4]) > 0.02:
                F.add(n, "WARN", "TITLE-POS", f"タイトルの位置・サイズが{base[0]}枚目と異なる")
    for (a, sa, ka), (b, sb, kb) in zip(sigs, sigs[1:]):
        if not sa and not sb and ka == kb and len(ka) > 1:
            F.add(b, "INFO", "REPEAT-LAYOUT", f"{a}枚目と同じ構成パターン。変化をつける")

    with zipfile.ZipFile(path) as z:
        names = z.namelist()
        if "ppt/theme/theme1.xml" in names:
            th = z.read("ppt/theme/theme1.xml").decode("utf8")
            for tag in ("majorFont", "minorFont"):
                m = re.search(rf"<a:{tag}>(.*?)</a:{tag}>", th, re.S)
                if not m: continue
                ea = re.search(r'<a:ea typeface="([^"]*)"', m.group(1))
                jp = re.search(r'<a:font script="Jpan" typeface="([^"]*)"', m.group(1))
                if not ea or not ea.group(1): F.add(0, "ERROR", "FONT-THEME", f"{tag}: 東アジアフォントが空。postprocess_jp.py を実行する")
                if jp and "Light" in jp.group(1): F.add(0, "ERROR", "FONT-THEME", f"{tag}: Jpanフォントが「{jp.group(1)}」（細字）。postprocess_jp.py を実行する")
        langs = 0
        for nm in names:
            if re.match(r"ppt/slides/slide\d+\.xml$", nm):
                x = z.read(nm).decode("utf8")
                if CJK.search(x) and 'lang="en-US"' in x: langs += 1
        if langs: F.add(0, "WARN", "LANG", f"{langs}枚のスライドに lang=en-US の日本語が残る。postprocess_jp.py を実行する")
        colors = set()
        for nm in names:
            if re.match(r"ppt/(slides|charts)/[^/]+\.xml$", nm):
                for v in re.findall(r'<a:srgbClr val="([0-9A-Fa-f]{6})"', z.read(nm).decode("utf8")):
                    r, g, b = (int(v[i:i + 2], 16) for i in (0, 2, 4))
                    if max(r, g, b) - min(r, g, b) > 24: colors.add(v.upper())
        if len(colors) > 6: F.add(0, "WARN", "COLOR-COUNT", f"有彩色が{len(colors)}色。3色＋灰色に絞る: {sorted(colors)}")
    return F.items


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("deck"); ap.add_argument("--strict", action="store_true")
    ap.add_argument("--json", action="store_true"); ap.add_argument("--ignore", nargs="*", default=[])
    a = ap.parse_args()
    items = lint(a.deck, a.ignore)
    cnt = {s: sum(1 for i in items if i["severity"] == s) for s in ("ERROR", "WARN", "INFO")}
    if a.json:
        print(json.dumps({"summary": cnt, "findings": items}, ensure_ascii=False, indent=2))
    else:
        for i in sorted(items, key=lambda x: (x["slide"], x["severity"])):
            loc = "deck " if i["slide"] == 0 else f"slide {i['slide']}"
            print(f"{loc:8s} [{i['severity']}] {i['rule']}: {i['message']}")
        print(f"\nlint_jp_deck: ERROR={cnt['ERROR']} WARN={cnt['WARN']} INFO={cnt['INFO']}")
    sys.exit(1 if cnt["ERROR"] or (a.strict and cnt["WARN"]) else 0)


if __name__ == "__main__":
    main()
