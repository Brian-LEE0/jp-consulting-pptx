#!/usr/bin/env python3
"""Post-process a pptxgenjs deck for Japanese typography.

What pptxgenjs leaves wrong for Japanese, and what this fixes
-------------------------------------------------------------
1. Theme East Asian font: pptxgenjs writes <a:ea typeface=""/> and a Jpan script font of
   "游ゴシック Light" (thin). PowerPoint then renders all Japanese text in that Light face no
   matter what the Latin font is. -> write the chosen Japanese font into ea + Jpan, major + minor.
2. Theme colours: pptxgenjs hard-codes Office's palette. -> write the deck's palette.
3. Language tag: runs are tagged en-US, so PowerPoint spell-checks Japanese as English and may
   pick Latin line-breaking. -> ja-JP (altLang en-US).
4. Line-breaking: set eaLnBrk (kinsoku rules on), latinLnBrk off (never split a Latin word
   mid-way), hangingPunct on, for every paragraph.
5. Chart text: chart XML names only a Latin font. -> add an <a:ea> sibling so Japanese labels
   follow the theme's East Asian font.
6. Guard: any <a:srgbClr val="…"> that is not six hex digits (a scheme colour handed to a
   hex-only option) makes PowerPoint reject the file -> fail loudly here instead.

Usage: postprocess_jp.py deck.pptx --config '{"ea":"BIZ UDPゴシック","latin":"Arial","theme":{"name":"X","colors":{…}}}'
       postprocess_jp.py deck.pptx --config config.json
"""
import argparse, json, os, re, shutil, sys, tempfile, zipfile

SLOTS = ["dk1", "lt1", "dk2", "lt2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "hlink", "folHlink"]
HEX6 = re.compile(r"^[0-9A-Fa-f]{6}$")


def esc_attr(s: str) -> str:
    return (s.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;").replace('"', "&quot;"))


def fix_theme(xml: str, cfg: dict) -> str:
    ea, latin = esc_attr(cfg["ea"]), esc_attr(cfg.get("latin", "Arial"))
    theme = cfg.get("theme")
    if theme:
        colors = theme["colors"]
        for k in SLOTS:
            if not HEX6.match(str(colors.get(k, ""))):
                raise SystemExit(f"theme colour {k}={colors.get(k)!r} is not six hex digits")
        scheme = '<a:clrScheme name="%s">' % esc_attr(theme["name"]) + "".join(
            f'<a:{k}><a:srgbClr val="{colors[k].upper()}"/></a:{k}>' for k in SLOTS) + "</a:clrScheme>"
        xml = re.sub(r"<a:clrScheme\b.*?</a:clrScheme>", lambda m: scheme, xml, count=1, flags=re.S)
        name = esc_attr(theme["name"])
        xml = re.sub(r'(<a:(?:theme|fontScheme)\b[^>]*?\bname=")[^"]*"', lambda m: f'{m.group(1)}{name}"', xml)

    def fix_font_block(m):
        blk = m.group(0)
        blk = re.sub(r'<a:latin typeface="[^"]*"', f'<a:latin typeface="{latin}"', blk, count=1)
        blk = re.sub(r'<a:ea typeface="[^"]*"', f'<a:ea typeface="{ea}"', blk, count=1)
        blk = re.sub(r'(<a:font script="Jpan" typeface=")[^"]*"', lambda mm: f'{mm.group(1)}{ea}"', blk, count=1)
        return blk

    xml = re.sub(r"<a:majorFont>.*?</a:majorFont>", fix_font_block, xml, flags=re.S)
    xml = re.sub(r"<a:minorFont>.*?</a:minorFont>", fix_font_block, xml, flags=re.S)
    return xml


KINSOKU = 'eaLnBrk="1" latinLnBrk="0" hangingPunct="1"'


def fix_text_part(xml: str) -> str:
    # language: en-US -> ja-JP (altLang en-US), on runs and end-of-paragraph props
    def lang(m):
        tag, attrs = m.group(1), m.group(2)
        attrs = re.sub(r'\saltLang="[^"]*"', "", attrs)
        attrs = attrs.replace('lang="en-US"', 'lang="ja-JP" altLang="en-US"')
        return f"<a:{tag}{attrs}"
    xml = re.sub(r'<a:(rPr|endParaRPr|defRPr)((?:\s[^>]*?)?\slang="en-US"[^>]*?)(?=/?>)', lang, xml)
    # paragraph props: add kinsoku/line-break attributes where absent
    xml = re.sub(r"<a:pPr(?![^>]*\beaLnBrk)((?:\s[^>]*?)?)(/?)>", lambda m: f"<a:pPr{m.group(1)} {KINSOKU}{m.group(2)}>", xml)
    xml = re.sub(r"<a:p>(?!<a:pPr)", f"<a:p><a:pPr {KINSOKU}/>", xml)
    return xml


def fix_chart(xml: str) -> str:
    return re.sub(r'(<a:latin typeface="[^"]*"[^>]*/>)(?!<a:ea\b)', r'\1<a:ea typeface="+mn-ea"/>', xml)


def check_colors(name: str, xml: str):
    for v in re.findall(r'<a:srgbClr val="([^"]*)"', xml):
        if not HEX6.match(v):
            raise SystemExit(f'{name}: <a:srgbClr val="{v}"> is not a hex colour — a scheme colour was passed to a hex-only option (line/table/chart/shadow). Use the hex from THEME.colors there.')


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("deck")
    ap.add_argument("--config", required=True, help="JSON string or path to JSON file")
    a = ap.parse_args()
    cfg = json.loads(open(a.config, encoding="utf8").read()) if os.path.isfile(a.config) else json.loads(a.config)
    if not cfg.get("ea"):
        raise SystemExit("config.ea (East Asian font name) is required")

    tmp = tempfile.mktemp(suffix=".pptx")
    stats = {"theme": 0, "text_parts": 0, "charts": 0}
    with zipfile.ZipFile(a.deck) as zin, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            n = item.filename
            if n.endswith(".xml") and n.startswith("ppt/"):
                xml = data.decode("utf8")
                if n == "ppt/theme/theme1.xml":
                    xml = fix_theme(xml, cfg); stats["theme"] += 1
                elif re.match(r"ppt/(slides|slideLayouts|slideMasters)/[^/]+\.xml$", n):
                    xml = fix_text_part(xml); stats["text_parts"] += 1
                elif n.startswith("ppt/charts/") and n.endswith(".xml") and "/_rels/" not in n:
                    xml = fix_chart(xml); stats["charts"] += 1
                check_colors(n, xml)
                data = xml.encode("utf8")
            zout.writestr(item, data)
    shutil.move(tmp, a.deck)
    print(f"postprocess_jp: {a.deck}  ea={cfg['ea']!r} latin={cfg.get('latin','Arial')!r}  " + ", ".join(f"{k}={v}" for k, v in stats.items()))


if __name__ == "__main__":
    main()
